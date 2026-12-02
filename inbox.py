"""Фоновый наблюдатель за каталогом входящих xlsx (без GUI).

Модуль реализует «этап 2»: приложение больше не требует, чтобы оператор
нажимал кнопки. Достаточно положить файл в каталог ``inbox`` — наблюдатель
сам его найдёт, определит формат (задания или ручное копирование) и выполнит
полный цикл через :mod:`tasks_runner` / :mod:`manual_runner`.

Схема работы::

    inbox\\*.xlsx  --(стабильность)-->  queue.Queue  -->  один воркер
                                                        |
                        +-------------------------------+
                        |
                        v
        inbox\\results\\<имя>_<YYYYMMDD_HHMMSS>\\  (отчёты + summary.txt)
        inbox\\processed\\<имя>_<YYYYMMDD_HHMMSS>.xlsx   (ok/partial)
        inbox\\failed\\<имя>_<YYYYMMDD_HHMMSS>.xlsx      (error / unknown)

Особенности:

* только stdlib (``os``/``pathlib``, ``time``, ``queue``, ``threading``,
  ``shutil``, ``datetime``) — никакого watchdog;
* строго последовательная обработка: один файл за раз, один воркер;
* :meth:`InboxWatcher.stop` дожидается текущего файла и не начинает новый;
* модуль НЕ импортирует tkinter, поэтому пригоден для трей-режима без окна.

Настройки берутся из секции ``[inbox]`` файла ``settings.ini`` и разбираются
модулем :mod:`config` в :class:`config.InboxConfig` (``config.inbox``)::

    [inbox]
    enabled=true
    path=D:\\FuelVideo\\inbox
    poll_sec=30
    stable_sec=5
    processed_dir=D:\\FuelVideo\\inbox\\processed
    failed_dir=D:\\FuelVideo\\inbox\\failed
    results_dir=D:\\FuelVideo\\inbox\\results

Основной путь — использовать готовый ``config.inbox``. Если его нет
(например, модуль вызывают со «старой» конфигурацией), :class:`InboxSettings`
читает секцию ``[inbox]`` напрямую и подставляет значения по умолчанию.
"""

from __future__ import annotations

import configparser
import logging
import queue
import shutil
import threading
import time
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Callable, Dict, Optional, Set

import expiry
from config import AppConfig
from manual_runner import run_manual_xlsx
from manual_xlsx import detect_xlsx_format
from tasks_runner import (
    STATUS_ERROR,
    STATUS_OK,
    STATUS_PARTIAL,
    RunSummary,
    run_tasks,
)
from xlsx_reader import XlsxError

LOGGER = logging.getLogger(__name__)

__all__ = ["InboxSettings", "InboxWatcher", "expiry_block_reason"]

#: Суффикс времени, добавляемый к именам файлов и каталогов.
TIMESTAMP_FORMAT = "%Y%m%d_%H%M%S"
#: Формат даты-времени для summary.txt.
DISPLAY_DATETIME_FORMAT = "%d.%m.%Y %H:%M:%S"

#: Соответствие «формат из manual_xlsx» -> «метка в логе/сводке».
FORMAT_LABELS = {"jobs": "tasks", "manual": "manual", "unknown": "unknown"}

DEFAULT_POLL_SEC = 5.0
DEFAULT_STABLE_SEC = 3.0

#: Префикс временных файлов, которые создаёт сам Excel.
EXCEL_TEMP_PREFIX = "~$"

#: Сигнатура фабрики runner'ов: ``(xlsx_path, config, azs_number, on_log=...)``.
RunnerFactory = Callable[..., RunSummary]

#: Запрещённые в именах Windows-файлов символы (заменяются на «_»).
INVALID_NAME_CHARS = '\\/:*?"<>|'


def sanitize_name(name: str) -> str:
    """Привести имя к безопасному виду для Windows-каталога.

    Запрещённые символы ``\\ / : * ? " < > |`` и управляющие символы
    заменяются на «_»; отбрасываются ведущие/замыкающие пробелы и точки
    (Windows не допускает точку в конце имени). Пустой результат -> ``file``.
    """
    cleaned = []
    for char in str(name):
        if char in INVALID_NAME_CHARS or ord(char) < 32:
            cleaned.append("_")
        else:
            cleaned.append(char)
    text = "".join(cleaned).strip(" .")
    return text or "file"


# --------------------------------------------------------------------------- #
# Срок действия
# --------------------------------------------------------------------------- #
def expiry_block_reason() -> str:
    """Причина блокировки по сроку действия (пустая строка — можно работать).

    Трей-режим подчиняется тому же предохранителю, что и кнопки в GUI: после
    даты окончания контракта (или при откате часов, сделанном уже после неё)
    наблюдение за ``inbox`` не запускается, а работающее — останавливается.
    Причина возвращается готовой строкой для лога и статуса.
    """
    try:
        rollback, saved = expiry.check_clock_rollback()
        if expiry.should_block(rollback, saved):
            return f"истёк срок действия ({expiry.expiry_text()})"
    except Exception as exc:  # pragma: no cover - сбой чтения last_seen.dat
        LOGGER.exception("inbox: ошибка проверки срока действия: %s", exc)
    return ""


# --------------------------------------------------------------------------- #
# Настройки
# --------------------------------------------------------------------------- #
def _read_inbox_section(settings_path: Optional[Path]) -> Dict[str, str]:
    """Прочитать секцию ``[inbox]`` из settings.ini (без падения на ошибках)."""
    if not settings_path:
        return {}
    path = Path(settings_path)
    if not path.is_file():
        return {}
    parser = configparser.ConfigParser(interpolation=None)
    try:
        parser.read(path, encoding="utf-8")
    except (OSError, configparser.Error) as exc:
        LOGGER.warning("inbox: не удалось прочитать %s: %s", path, exc)
        return {}
    if not parser.has_section("inbox"):
        return {}
    return {
        str(key).strip().lower(): str(value).strip()
        for key, value in parser.items("inbox")
    }


def _resolve_path(base_dir: Path, text: str, default: Path) -> Path:
    """Относительный путь считается от ``base_dir``."""
    text = (text or "").strip()
    if not text:
        return default
    path = Path(text)
    if not path.is_absolute():
        path = base_dir / path
    return path


def _float_setting(text: str, default: float) -> float:
    """Разобрать неотрицательное число секунд; при ошибке — значение по умолчанию."""
    text = (text or "").strip().replace(",", ".")
    if not text:
        return default
    try:
        value = float(text)
    except ValueError:
        LOGGER.warning(
            "inbox: не удалось разобрать значение «%s», использую %s с", text, default
        )
        return default
    if value < 0:
        LOGGER.warning("inbox: отрицательное значение «%s» заменено на 0", text)
        return 0.0
    return value


def _bool_setting(text: str, default: bool) -> bool:
    """Разобрать флаг true/false; пустое или непонятное значение — по умолчанию."""
    text = (text or "").strip().lower()
    if not text:
        return default
    if text in ("1", "true", "yes", "on", "да"):
        return True
    if text in ("0", "false", "no", "off", "нет"):
        return False
    LOGGER.warning(
        "inbox: не удалось разобрать флаг «%s», использую %s", text, default
    )
    return default


@dataclass(frozen=True)
class InboxSettings:
    """Параметры наблюдателя: каталоги, тайминги и флаги режима."""

    inbox_path: Path
    processed_dir: Path
    failed_dir: Path
    results_dir: Path
    poll_sec: float = DEFAULT_POLL_SEC
    stable_sec: float = DEFAULT_STABLE_SEC
    enabled: bool = True
    #: Каждый входящий файл — в свой подкаталог ``output_root``.
    per_file_output: bool = True
    #: Рядом с xlsx искать одноимённый pdf и прикладывать его к результату.
    attach_pdf: bool = True

    @classmethod
    def from_config(
        cls, config: AppConfig, settings_path: Optional[Path] = None
    ) -> "InboxSettings":
        """Собрать настройки из ``config.inbox`` (секция ``[inbox]`` settings.ini)."""
        base_dir = Path(getattr(config, "base_dir", Path.cwd()))
        inbox_obj = getattr(config, "inbox", None)
        section: Dict[str, str] = {}
        if inbox_obj is None:
            path = settings_path
            if path is None:
                path = getattr(config, "settings_path", None)
            section = _read_inbox_section(path)

        def raw(*names: str) -> str:
            """Первое непустое значение: поле ``config.inbox`` или ключ секции."""
            if inbox_obj is not None:
                for name in names:
                    value = getattr(inbox_obj, name, None)
                    if value is not None:
                        return str(value).strip()
                return ""
            for name in names:
                value = (section.get(name) or "").strip()
                if value:
                    return value
            return ""

        inbox_path = _resolve_path(
            base_dir, raw("path", "inbox_path"), base_dir / "inbox"
        )
        return cls(
            inbox_path=inbox_path,
            processed_dir=_resolve_path(
                base_dir,
                raw("processed_dir", "inbox_processed_dir"),
                inbox_path / "processed",
            ),
            failed_dir=_resolve_path(
                base_dir,
                raw("failed_dir", "inbox_failed_dir"),
                inbox_path / "failed",
            ),
            results_dir=_resolve_path(
                base_dir,
                raw("results_dir", "inbox_results_dir"),
                inbox_path / "results",
            ),
            poll_sec=_float_setting(raw("poll_sec", "inbox_poll_sec"), DEFAULT_POLL_SEC),
            stable_sec=_float_setting(
                raw("stable_sec", "inbox_stable_sec"), DEFAULT_STABLE_SEC
            ),
            enabled=_bool_setting(raw("enabled"), True),
            per_file_output=_bool_setting(raw("per_file_output"), True),
            attach_pdf=_bool_setting(raw("attach_pdf"), True),
        )


# --------------------------------------------------------------------------- #
# Наблюдатель
# --------------------------------------------------------------------------- #
class InboxWatcher:
    """Фоновое слежение за каталогом xlsx и последовательная обработка.

    :param config: текущие настройки приложения (:class:`config.AppConfig`)
    :param azs_number: номер текущей АЗС; ``None`` — наблюдатель не запустится
    :param tasks_runner: фабрика для формата «задания»
        (по умолчанию :func:`tasks_runner.run_tasks`)
    :param manual_runner: фабрика для ручного формата
        (по умолчанию :func:`manual_runner.run_manual_xlsx`)
    :param on_log: колбэк для строк лога (для GUI/консоли)
    :param on_status: колбэк для коротких сообщений о состоянии
    :param on_stopped: колбэк ``(reason: str)`` — вызывается, когда watcher
        останавливается САМ (истёк срок действия, непредвиденная ошибка в
        потоке опроса). При ручном ``stop()`` НЕ вызывается.
    :param stop_event: внешний :class:`threading.Event` для остановки
    :param settings: готовые настройки (для тестов); по умолчанию из settings.ini
    """

    def __init__(
        self,
        config: AppConfig,
        azs_number: Optional[int],
        tasks_runner: Optional[RunnerFactory] = None,
        manual_runner: Optional[RunnerFactory] = None,
        on_log: Optional[Callable[[str], None]] = None,
        on_status: Optional[Callable[[str], None]] = None,
        on_stopped: Optional[Callable[[str], None]] = None,
        stop_event: Optional[threading.Event] = None,
        settings: Optional[InboxSettings] = None,
    ) -> None:
        self.config = config
        self._azs_number: Optional[int] = (
            None if azs_number is None else int(azs_number)
        )
        self._tasks_runner: RunnerFactory = tasks_runner or run_tasks
        self._manual_runner: RunnerFactory = manual_runner or run_manual_xlsx
        self._on_log = on_log
        self._on_status = on_status
        self._on_stopped = on_stopped
        #: Защита от повторного вызова on_stopped (expiry + ошибка и т.п.).
        self._stopped_notified = False
        self._stop_event = stop_event if stop_event is not None else threading.Event()
        self._settings = (
            settings if settings is not None else InboxSettings.from_config(config)
        )

        self._queue: "queue.Queue[Optional[Path]]" = queue.Queue()
        #: Файлы, которые уже лежат в очереди (защита от дублей на каждом тике).
        self._queued: Set[str] = set()
        #: Файлы, о которых уже написали в лог (не спамим про .xls и ~$).
        self._noted: Set[str] = set()
        self._lock = threading.Lock()
        self._poller: Optional[threading.Thread] = None
        self._worker: Optional[threading.Thread] = None
        self._started = False

    # ------------------------------------------------------------------ #
    # Публичный интерфейс
    # ------------------------------------------------------------------ #
    @property
    def settings(self) -> InboxSettings:
        """Действующие настройки наблюдателя."""
        return self._settings

    @property
    def azs_number(self) -> Optional[int]:
        """Номер АЗС, за которой наблюдает watcher (для подсказки в трее)."""
        return self._azs_number

    def is_running(self) -> bool:
        """Работает ли наблюдение прямо сейчас.

        ``True`` — только если остановка не запрошена (``_stop_event`` не
        установлен) и поток опроса жив. Используется треем для птички в меню
        и текста подсказки.
        """
        if self._stop_event.is_set():
            return False
        if not self._started:
            return False
        poller = self._poller
        if poller is None or not poller.is_alive():
            return False
        worker = self._worker
        return worker is None or worker.is_alive()

    @property
    def running(self) -> bool:
        """Запущен ли наблюдатель (совместимый синоним :meth:`is_running`)."""
        return self.is_running()

    def start(self) -> bool:
        """Запустить фоновые потоки.

        :return: ``True``, если наблюдение запущено; ``False`` — причина в логе
        """
        with self._lock:
            if self._started and self.running:
                self._log("inbox: наблюдатель уже запущен")
                return True
            if self._stop_event.is_set():
                self._log("inbox: запуск отменён — stop_event уже установлен")
                return False
            if not self._settings.enabled:
                self._log(
                    "inbox: наблюдатель не запущен — в settings.ini "
                    "[inbox].enabled=false"
                )
                return False
            blocked = expiry_block_reason()
            if blocked:
                self._log(f"inbox: наблюдатель не запущен — {blocked}")
                self._emit_status("наблюдение заблокировано: срок действия")
                return False
            if self._azs_number is None:
                self._log(
                    "inbox: наблюдатель не запущен — текущая АЗС не задана "
                    "(выберите АЗС или укажите [general].current_azs в settings.ini)"
                )
                return False
            azs = self.config.find_azs(self._azs_number)
            if azs is None:
                self._log(
                    f"inbox: наблюдатель не запущен — в azs.ini нет секции "
                    f"[AZS_{self._azs_number}]"
                )
                return False

            # Без output_root писать результаты некуда — не запускаемся.
            output_root = getattr(azs, "output_root", None)
            if output_root is None or str(output_root).strip() in ("", "."):
                self._log(
                    f"inbox: у АЗС {azs.number} не задан output_root — "
                    "наблюдение не запущено"
                )
                self._emit_status("наблюдение не запущено: нет output_root")
                return False

            inbox_dir = self._settings.inbox_path
            try:
                inbox_dir.mkdir(parents=True, exist_ok=True)
            except OSError as exc:
                LOGGER.exception(
                    "inbox: не удалось создать каталог входящих %s: %s", inbox_dir, exc
                )
                self._log(
                    f"inbox: наблюдатель не запущен — не удалось создать каталог "
                    f"{inbox_dir}"
                )
                return False
            if not inbox_dir.is_dir():
                self._log(
                    f"inbox: наблюдатель не запущен — {inbox_dir} не является каталогом"
                )
                return False

            self._poller = threading.Thread(
                target=self._poll_loop, name="FuelVideoInboxPoller", daemon=True
            )
            self._worker = threading.Thread(
                target=self._worker_loop, name="FuelVideoInboxWorker", daemon=True
            )
            self._started = True
            self._stopped_notified = False
            self._poller.start()
            self._worker.start()

        self._log(
            f"inbox: наблюдение за {inbox_dir} запущено "
            f"(АЗС {azs.number}, опрос {self._settings.poll_sec:g} с, "
            f"стабильность {self._settings.stable_sec:g} с)"
        )
        self._emit_status("наблюдение запущено")
        return True

    def stop(self, timeout: Optional[float] = 30.0) -> None:
        """Остановить наблюдатель, дождавшись обработки текущего файла.

        Новые файлы после вызова не начинаются. ``timeout=None`` — ждать
        бесконечно, ``timeout=0`` — не ждать вовсе.
        """
        with self._lock:
            if not self._started:
                return
            self._started = False

        self._stop_event.set()
        # Разбудить воркер, если он ждёт файл в очереди.
        try:
            self._queue.put_nowait(None)
        except queue.Full:  # pragma: no cover - очередь не ограничена
            pass

        threads = [t for t in (self._poller, self._worker) if t is not None]
        deadline = None if timeout is None else time.monotonic() + timeout
        for thread in threads:
            if not thread.is_alive():
                continue
            if deadline is None:
                thread.join()
            else:
                thread.join(max(0.0, deadline - time.monotonic()))

        self._log("inbox: наблюдение остановлено")
        self._emit_status("наблюдение остановлено")

    def _request_stop(self) -> None:
        """Остановить потоки изнутри наблюдателя (например, при окончании срока).

        Новые файлы не начинаются, текущий дорабатывается; повторный ``start()``
        после этого невозможен (``stop_event`` установлен).
        """
        with self._lock:
            self._started = False
        self._stop_event.set()
        try:
            self._queue.put_nowait(None)  # разбудить воркер
        except queue.Full:  # pragma: no cover - очередь не ограничена
            pass

    def _notify_stopped(self, reason: str) -> None:
        """Сообщить наружу, что watcher остановился сам (ровно один раз)."""
        callback = self._on_stopped
        if callback is None:
            return
        with self._lock:
            if self._stopped_notified:
                return
            self._stopped_notified = True
        try:
            callback(reason)
        except Exception:  # защита от ошибок чужого колбэка
            LOGGER.exception("inbox: ошибка callback on_stopped")

    def __enter__(self) -> "InboxWatcher":
        self.start()
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        self.stop()

    # ------------------------------------------------------------------ #
    # Поток опроса
    # ------------------------------------------------------------------ #
    def _poll_loop(self) -> None:
        """Сканировать каталог раз в ``poll_sec`` секунд до остановки."""
        try:
            while not self._stop_event.is_set():
                # Срок действия проверяем каждый тик: если он истёк во время
                # работы — наблюдение останавливается (текущий файл дорабатывается).
                blocked = expiry_block_reason()
                if blocked:
                    self._log(f"inbox: наблюдение остановлено — {blocked}")
                    self._emit_status("наблюдение остановлено: срок действия")
                    self._request_stop()
                    self._notify_stopped(f"expiry: {blocked}")
                    break
                try:
                    self._scan_once()
                except Exception as exc:  # защита от падения потока опроса
                    LOGGER.exception("inbox: ошибка сканирования каталога: %s", exc)
                if self._stop_event.wait(self._settings.poll_sec):
                    break
        except Exception as exc:  # непредвиденный сбой самого потока опроса
            LOGGER.exception("inbox: поток опроса остановлен из-за ошибки: %s", exc)
            self._emit_status(f"наблюдение остановлено из-за ошибки: {exc}")
            self._request_stop()
            self._notify_stopped(f"error: {exc}")
        finally:
            LOGGER.info("inbox: поток опроса завершён")

    def _scan_once(self) -> None:
        """Один проход по каталогу: стабильные .xlsx попадают в очередь."""
        inbox_dir = self._settings.inbox_path
        try:
            entries = sorted(inbox_dir.iterdir())
        except OSError as exc:
            LOGGER.exception("inbox: не удалось прочитать каталог %s: %s", inbox_dir, exc)
            return

        for path in entries:
            if self._stop_event.is_set():
                return
            try:
                if not path.is_file():
                    continue
            except OSError:
                continue

            if not self._is_candidate(path):
                continue

            key = str(path).lower()
            if key in self._queued:
                continue
            if not self._is_stable(path):
                # Не стабилен — просто подождём следующего тика.
                continue

            self._queued.add(key)
            self._queue.put(path)
            self._log(f"inbox: файл {path.name} поставлен в очередь")

    def _is_candidate(self, path: Path) -> bool:
        """Проверить расширение и отсеять временные/неподдерживаемые файлы."""
        name = path.name
        if name.startswith(EXCEL_TEMP_PREFIX):
            self._note_once(path, "временный файл Excel — пропущен")
            return False

        suffix = path.suffix.lower()
        if suffix == ".xls":
            self._note_once(path, "формат .xls не поддерживается, нужен .xlsx")
            return False
        if suffix != ".xlsx":
            self._note_once(path, "не .xlsx — пропущен")
            return False
        return True

    def _is_stable(self, path: Path) -> bool:
        """Два замера размера с интервалом + проверка, что файл открывается."""
        try:
            first_size = path.stat().st_size
        except OSError:
            return False
        if self._stop_event.wait(self._settings.stable_sec):
            return False
        try:
            second_size = path.stat().st_size
        except OSError:
            return False
        if first_size != second_size:
            return False
        try:
            with open(path, "rb") as handle:
                handle.read(1)
        except OSError:
            return False
        return True

    def _note_once(self, path: Path, reason: str) -> None:
        """Записать в лог причину пропуска один раз на файл."""
        key = str(path).lower()
        if key in self._noted:
            return
        self._noted.add(key)
        self._log(f"inbox: {path.name} — {reason}")

    # ------------------------------------------------------------------ #
    # Воркер: строго последовательная обработка
    # ------------------------------------------------------------------ #
    def _worker_loop(self) -> None:
        """Брать файлы из очереди по одному до остановки."""
        while not self._stop_event.is_set():
            try:
                item = self._queue.get(timeout=0.5)
            except queue.Empty:
                continue
            key = None if item is None else str(item).lower()
            try:
                if item is None:
                    break
                if self._stop_event.is_set():
                    # Остановка запрошена — новые файлы не начинаем.
                    continue
                # Ключ остаётся в _queued до конца обработки: иначе поток
                # опроса успеет поставить тот же файл в очередь второй раз
                # (файл ещё лежит в inbox, пока его обрабатывают).
                self._process(item)
            except Exception as exc:  # защита от падения воркера
                LOGGER.exception("inbox: непредвиденная ошибка обработки: %s", exc)
                self._emit_status(f"ошибка обработки: {exc}")
            finally:
                if key is not None:
                    self._queued.discard(key)
                self._queue.task_done()
        LOGGER.info("inbox: воркер завершён")

    def _process(self, path: Path) -> None:
        """Обработать один xlsx: определить формат, выполнить, разложить итоги."""
        name = path.name
        started_at = datetime.now()
        stamp = started_at.strftime(TIMESTAMP_FORMAT)

        format_key = "unknown"
        try:
            format_key = detect_xlsx_format(path)
        except XlsxError as exc:
            LOGGER.error("inbox: не удалось определить формат %s: %s", name, exc)
        except Exception as exc:  # openpyxl может бросить что угодно
            LOGGER.exception("inbox: ошибка определения формата %s: %s", name, exc)

        label = FORMAT_LABELS.get(str(format_key), "unknown")
        self._log(f"inbox: получен {name}, формат={label}")

        if label == "unknown":
            moved = self._move_to(path, self._settings.failed_dir, stamp)
            if moved is not None:
                self._log(f"inbox: {name} перемещён в failed ({moved.name})")
            self._emit_status(f"{name}: формат не распознан")
            return

        self._log(f"inbox: обработка {name} начата")
        self._emit_status(f"{name}: обработка…")

        # Подкаталог результата на каждый входящий файл (inbox-режим).
        output_root_override: Optional[Path] = None
        if self._settings.per_file_output:
            override_dir = self._make_per_file_output(path.stem, stamp)
            if override_dir is not None:
                output_root_override = override_dir
                self._log(f"inbox: вывод для {name} -> {override_dir}")

        runner = self._tasks_runner if label == "tasks" else self._manual_runner
        summary: Optional[RunSummary] = None
        try:
            run_kwargs: Dict[str, object] = {"on_log": self._forward_log}
            if output_root_override is not None:
                run_kwargs["output_root_override"] = output_root_override
            summary = runner(
                path,
                self.config,
                self._azs_number,
                **run_kwargs,
            )
        except Exception as exc:
            LOGGER.exception("inbox: ошибка обработки %s: %s", name, exc)
            summary = RunSummary(status=STATUS_ERROR, error_message=str(exc))
        if summary is None:
            summary = RunSummary(
                status=STATUS_ERROR, error_message="runner не вернул результат"
            )

        status = str(getattr(summary, "status", STATUS_ERROR) or STATUS_ERROR)
        if status not in (STATUS_OK, STATUS_PARTIAL, STATUS_ERROR):
            status = STATUS_ERROR
        success = status in (STATUS_OK, STATUS_PARTIAL)

        total_rows = int(getattr(summary, "total_rows", 0) or 0)
        copied = int(getattr(summary, "copied", 0) or 0)
        already = int(getattr(summary, "already_exists", 0) or 0)
        overwritten = int(getattr(summary, "size_mismatch_overwritten", 0) or 0)
        not_found = int(getattr(summary, "not_found", 0) or 0)
        errors = int(getattr(summary, "errors", 0) or 0)
        skipped = int(getattr(summary, "skipped_other_azs", 0) or 0)
        error_message = str(getattr(summary, "error_message", "") or "")
        finished_at = datetime.now()

        self._log(
            f"inbox: обработка {name} завершена, статус={status}, "
            f"строк={total_rows}, скопировано={copied}, уже было={already}, "
            f"перезаписано={overwritten}, не найдено={not_found}, "
            f"ошибок={errors}, пропущено (другая АЗС)={skipped}"
        )
        if error_message:
            self._log(f"inbox: {name}: {error_message}")

        # Вспомогательный pdf с тем же basename — только после успеха runner'а.
        if success and self._settings.attach_pdf:
            self._attach_pdf(path, output_root_override, stamp, success)

        results_dir = self._settings.results_dir / f"{path.stem}_{stamp}"
        reports = self._collect_reports(summary, results_dir)
        moved = self._move_to(
            path, self._settings.processed_dir if success else self._settings.failed_dir, stamp
        )
        if moved is not None:
            self._log(
                f"inbox: {name} перемещён в {'processed' if success else 'failed'} "
                f"({moved.name})"
            )

        actual_output_root = (
            output_root_override
            if output_root_override is not None
            else self._computed_output_root()
        )
        self._write_summary(
            results_dir=results_dir,
            file_name=name,
            label=label,
            started_at=started_at,
            finished_at=finished_at,
            status=status,
            summary=summary,
            total_rows=total_rows,
            copied=copied,
            already=already,
            overwritten=overwritten,
            not_found=not_found,
            errors=errors,
            skipped=skipped,
            error_message=error_message,
            reports=reports,
            moved_to=moved,
            output_root=actual_output_root,
        )

        if success:
            self._emit_status(
                f"{name}: {status}, скопировано {copied}, ошибок {errors}"
            )
        else:
            self._emit_status(f"{name}: ошибка — см. лог")

    # ------------------------------------------------------------------ #
    # Размещение результатов
    # ------------------------------------------------------------------ #
    def _computed_output_root(self) -> Optional[Path]:
        """Каталог результата по умолчанию (``azs.output_root``), если известен."""
        if self._azs_number is None:
            return None
        azs = self.config.find_azs(self._azs_number)
        return None if azs is None else Path(azs.output_root)

    def _make_per_file_output(self, stem: str, stamp: str) -> Optional[Path]:
        """Создать подкаталог результата для одного входящего файла.

        Имя: ``<санитизированный_basename>_<штамп>`` в ``output_root`` АЗС.
        Если такой каталог уже существует — добавляется суффикс ``_2``,
        ``_3`` и т.д. (существующие данные не перезаписываются).
        """
        base = self._computed_output_root()
        if base is None:
            self._log(
                "inbox: не удалось определить output_root АЗС — "
                "использую вывод по умолчанию"
            )
            return None
        safe = sanitize_name(stem)
        candidate = base / f"{safe}_{stamp}"
        counter = 1
        while candidate.exists():
            counter += 1
            candidate = base / f"{safe}_{stamp}_{counter}"
        try:
            candidate.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            LOGGER.exception(
                "inbox: не удалось создать каталог результата %s: %s", candidate, exc
            )
            self._log(
                f"inbox: не удалось создать каталог результата {candidate}: {exc}"
            )
            return None
        return candidate

    def _find_companion_pdf(self, xlsx_path: Path) -> Optional[Path]:
        """Найти рядом с xlsx pdf с тем же basename.

        Расширение сравнивается без учёта регистра (``.pdf``/``.PDF``), а
        basename — с учётом регистра, как есть.
        """
        source = Path(xlsx_path)
        folder = source.parent
        stem = source.stem
        try:
            entries = list(folder.iterdir())
        except OSError as exc:
            LOGGER.warning(
                "inbox: не удалось прочитать каталог %s для поиска pdf: %s",
                folder,
                exc,
            )
            return None
        for entry in entries:
            try:
                if not entry.is_file():
                    continue
            except OSError:
                continue
            if entry.stem == stem and entry.suffix.lower() == ".pdf":
                return entry
        return None

    def _attach_pdf(
        self,
        xlsx_path: Path,
        output_root_override: Optional[Path],
        stamp: str,
        success: bool,
    ) -> None:
        """Скопировать одноимённый pdf в папку результата и убрать из inbox.

        Ошибки копирования/перемещения только пишутся в лог — обработка xlsx
        к этому моменту уже завершена. Если pdf не найден — ничего не делаем.
        """
        pdf = self._find_companion_pdf(xlsx_path)
        if pdf is None:
            return
        if output_root_override is None:
            if not self._settings.per_file_output:
                self._log(f"inbox: pdf {pdf.name} не скопирован (per_file_output=false)")
            else:
                self._log(
                    f"inbox: pdf {pdf.name} не скопирован (каталог результата не создан)"
                )
            return
        target = Path(output_root_override) / pdf.name
        try:
            Path(output_root_override).mkdir(parents=True, exist_ok=True)
            shutil.copy2(pdf, target)
        except OSError as exc:
            LOGGER.exception(
                "inbox: не удалось скопировать pdf %s в %s: %s",
                pdf,
                output_root_override,
                exc,
            )
            self._log(
                f"inbox: pdf {pdf.name} не удалось скопировать в "
                f"{output_root_override}: {exc}"
            )
            return
        self._log(f"inbox: pdf {pdf.name} скопирован в {target}")

        target_dir = (
            self._settings.processed_dir if success else self._settings.failed_dir
        )
        moved = self._move_to(pdf, target_dir, stamp)
        if moved is not None:
            self._log(
                f"inbox: pdf {pdf.name} перемещён в "
                f"{'processed' if success else 'failed'} ({moved.name})"
            )

    def _collect_reports(self, summary: RunSummary, results_dir: Path) -> list:
        """Скопировать отчёты runner'а в каталог результатов."""
        paths = []
        for attribute in ("report_csv_path", "summary_csv_path"):
            report = getattr(summary, attribute, None)
            if report is None:
                continue
            source = Path(report)
            if not source.is_file():
                LOGGER.warning(
                    "inbox: отчёт %s не найден, копирование пропущено", source
                )
                continue
            try:
                results_dir.mkdir(parents=True, exist_ok=True)
                target = results_dir / source.name
                shutil.copy2(source, target)
            except OSError as exc:
                LOGGER.exception(
                    "inbox: не удалось скопировать отчёт %s в %s: %s",
                    source,
                    results_dir,
                    exc,
                )
                continue
            paths.append(target)
        return paths

    def _move_to(self, path: Path, target_dir: Path, stamp: str) -> Optional[Path]:
        """Переместить файл в ``target_dir`` с суффиксом времени перед расширением."""
        try:
            target_dir.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            LOGGER.exception(
                "inbox: не удалось создать каталог %s: %s", target_dir, exc
            )
            self._note_once(path, f"не удалось создать каталог {target_dir} — пропущен")
            return None

        target = target_dir / f"{path.stem}_{stamp}{path.suffix}"
        counter = 1
        while target.exists():
            counter += 1
            target = target_dir / f"{path.stem}_{stamp}_{counter}{path.suffix}"
        try:
            shutil.move(str(path), str(target))
        except OSError as exc:
            LOGGER.exception(
                "inbox: не удалось переместить %s в %s: %s", path.name, target_dir, exc
            )
            self._note_once(
                path, f"не удалось переместить в {target_dir} — пропущен до перезапуска"
            )
            return None
        return target

    def _write_summary(
        self,
        results_dir: Path,
        file_name: str,
        label: str,
        started_at: datetime,
        finished_at: datetime,
        status: str,
        summary: RunSummary,
        total_rows: int,
        copied: int,
        already: int,
        overwritten: int,
        not_found: int,
        errors: int,
        skipped: int,
        error_message: str,
        reports: list,
        moved_to: Optional[Path],
        output_root: Optional[Path] = None,
    ) -> None:
        """Записать ``summary.txt`` (один экран) в каталог результатов."""
        lines = [
            f"Файл:            {file_name}",
            f"Формат:          {label}",
            f"output_root:     {output_root if output_root is not None else '—'}",
            f"Начало:          {started_at.strftime(DISPLAY_DATETIME_FORMAT)}",
            f"Конец:           {finished_at.strftime(DISPLAY_DATETIME_FORMAT)}",
            f"Всего строк:     {total_rows}",
            f"Скопировано:     {copied}",
            f"Уже было:        {already}",
            f"Перезаписано:    {overwritten}",
            f"Не найдено:      {not_found}",
            f"Ошибок:          {errors}",
            f"Пропущено (другая АЗС): {skipped}",
            f"Итоговый статус: {status}",
        ]
        if error_message:
            lines.append(f"Сообщение:       {error_message}")
        if moved_to is not None:
            lines.append(f"Исходный файл:   {moved_to}")
        if reports:
            lines.append("Отчёты:          " + ", ".join(item.name for item in reports))

        target = results_dir / "summary.txt"
        try:
            results_dir.mkdir(parents=True, exist_ok=True)
            target.write_text("\n".join(lines) + "\n", encoding="utf-8")
        except OSError as exc:
            LOGGER.exception(
                "inbox: не удалось записать %s: %s", target, exc
            )

    # ------------------------------------------------------------------ #
    # Колбэки и логирование
    # ------------------------------------------------------------------ #
    def _log(self, message: str) -> None:
        """Записать строку в файловый лог и передать в GUI-колбэк."""
        LOGGER.info(message)
        if self._on_log is None:
            return
        try:
            self._on_log(message)
        except Exception:  # защита от ошибок чужого колбэка
            LOGGER.exception("inbox: ошибка callback лога")

    def _forward_log(self, message: str) -> None:
        """Прокинуть сообщение runner'а в GUI (в файл его пишет сам runner)."""
        if self._on_log is None:
            return
        try:
            self._on_log(message)
        except Exception:
            LOGGER.exception("inbox: ошибка callback лога")

    def _emit_status(self, message: str) -> None:
        """Сообщить короткий статус в GUI."""
        if self._on_status is None:
            return
        try:
            self._on_status(message)
        except Exception:
            LOGGER.exception("inbox: ошибка callback статуса")
