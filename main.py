"""Точка входа приложения FuelVideo.

Режимы запуска::

    python main.py                 # обычный запуск: трей + inbox + single instance
    python main.py --no-tray       # отладка: окно сразу, без значка в трее
    python main.py --selftest      # самотестирование без копирования
    python main.py --selftest --xlsx "C:\\path\\to\\report.xlsx"
    python main.py --xlsx report.xlsx   # GUI сразу с загруженным файлом

Обычный режим держит именованный мьютекс ``Global\\FuelVideo_SingleInstance``:
второй запуск показывает ``MessageBoxW`` «FuelVideo уже запущена» и выходит
с кодом 0 (никаких диалогов внутри GUI). Мьютекс живёт до конца процесса.

Режимы ``--selftest`` и ``--no-tray`` мьютекс НЕ используют: отладку можно
вести параллельно с рабочим экземпляром. В ``--no-tray`` окно показывается
сразу, значок в трее не создаётся, но наблюдение за ``inbox`` работает.

В режиме ``--selftest`` программа проверяет настройки, показывает найденные
каталоги ``X:\\VIDEO`` и по каждой строке xlsx печатает список камер и
количество найденных файлов, ничего не копируя.
"""

from __future__ import annotations

import argparse
import ctypes
import logging
import queue
import sys
from pathlib import Path
from typing import Callable, List, Optional, Sequence

import drives
import expiry
from config import (
    AppConfig,
    ConfigError,
    get_base_dir,
    load_config,
    parse_current_azs,
    setup_logging,
)
from copier import STATUS_ERROR, STATUS_SKIPPED_OTHER_AZS, JobRunner, status_label
from xlsx_reader import RowData, XlsxError, read_rows

LOGGER = logging.getLogger("main")

#: Имя именованного мьютекса: один рабочий экземпляр на всю систему.
SINGLE_INSTANCE_MUTEX_NAME = "Global\\FuelVideo_SingleInstance"
#: Код ошибки Windows «объект с таким именем уже существует».
ERROR_ALREADY_EXISTS = 183

#: Флаги MessageBoxW.
MB_ICONERROR = 0x00000010
MB_ICONINFORMATION = 0x00000040
MB_SETFOREGROUND = 0x00010000

BUILD_DATE = "2026-12-02 11:13"  # обновлять при сборке
LOGGER.info("main: сборка от %s", BUILD_DATE)

# --------------------------------------------------------------------------- #
# Единственный экземпляр и системные сообщения
# --------------------------------------------------------------------------- #
def show_message_box(title: str, message: str, *, error: bool = False) -> bool:
    """Показать системное окно сообщения ``MessageBoxW`` (без tkinter).

    Используется до создания главного окна (второй экземпляр, ошибки старта).

    :param title: заголовок окна
    :param message: текст сообщения
    :param error: ``True`` — иконка ошибки вместо информационной
    :return: ``True``, если окно удалось показать средствами Windows
    """
    LOGGER.info("MessageBox: %s — %s", title, message.replace("\n", " | "))
    print(f"{title}: {message}", file=sys.stderr)
    if sys.platform != "win32":
        return False
    flags = MB_SETFOREGROUND | (MB_ICONERROR if error else MB_ICONINFORMATION)
    try:
        ctypes.windll.user32.MessageBoxW(None, message, title, flags)
        return True
    except Exception:  # pragma: no cover - сбой user32
        LOGGER.exception("Не удалось показать MessageBoxW: %s", title)
        return False


class SingleInstanceLock:
    """Именованный мьютекс Windows: защита от второго экземпляра.

    Мьютекс создаётся с именем :data:`SINGLE_INSTANCE_MUTEX_NAME` и живёт до
    выхода из программы. Если объект уже существует
    (``GetLastError() == ERROR_ALREADY_EXISTS``), значит рабочий экземпляр
    уже запущен.

    На не-Windows системах и при любой ошибке WinAPI блокировка считается
    успешной (программа работает как обычно, причина пишется в лог):
    отказ в доступе не должен мешать запуску.
    """

    def __init__(self, name: str = SINGLE_INSTANCE_MUTEX_NAME) -> None:
        self.name = name
        self._handle: Optional[int] = None
        self._error: int = 0

    @property
    def already_running(self) -> bool:
        """Мьютекс уже существовал — работает другой экземпляр."""
        return self._error == ERROR_ALREADY_EXISTS and self._handle is not None

    def acquire(self) -> bool:
        """Захватить мьютекс.

        :return: ``True`` — это первый экземпляр (работаем);
            ``False`` — уже запущен другой экземпляр
        """
        if sys.platform != "win32":
            LOGGER.info(
                "single instance: платформа %s — блокировка пропущена", sys.platform
            )
            return True
        try:
            kernel32 = ctypes.windll.kernel32
            handle = kernel32.CreateMutexW(None, False, self.name)
            error = kernel32.GetLastError()
        except Exception as exc:
            LOGGER.exception("single instance: ошибка CreateMutexW: %s", exc)
            return True
        if not handle:
            LOGGER.warning(
                "single instance: CreateMutexW не вернул handle "
                "(GetLastError=%s) — блокировка пропущена",
                error,
            )
            return True
        self._handle = handle
        self._error = int(error)
        if error == ERROR_ALREADY_EXISTS:
            LOGGER.info("single instance: мьютекс %s уже существует", self.name)
            return False
        LOGGER.info("single instance: мьютекс %s создан", self.name)
        return True

    def release(self) -> None:
        """Закрыть мьютекс (ОС сделала бы это и сама при выходе процесса)."""
        handle = self._handle
        self._handle = None
        if not handle or sys.platform != "win32":
            return
        try:
            ctypes.windll.kernel32.CloseHandle(handle)
            LOGGER.info("single instance: мьютекс %s закрыт", self.name)
        except Exception as exc:  # pragma: no cover - сбой WinAPI
            LOGGER.warning("single instance: ошибка CloseHandle: %s", exc)


# --------------------------------------------------------------------------- #
# Разбор аргументов командной строки
# --------------------------------------------------------------------------- #
def build_arg_parser() -> argparse.ArgumentParser:
    """Создать парсер аргументов командной строки."""
    parser = argparse.ArgumentParser(
        prog="FuelVideo",
        description="Копирование видео и звука из СВН «Интеллект» по данным из Excel.",
    )
    parser.add_argument(
        "--selftest",
        action="store_true",
        help="выполнить самотестирование (поиск файлов без копирования) и выйти",
    )
    parser.add_argument(
        "--no-tray",
        action="store_true",
        help=(
            "отладочный режим: окно сразу, без значка в трее и без блокировки "
            "single instance (наблюдение за inbox при этом работает)"
        ),
    )
    parser.add_argument(
        "--xlsx",
        metavar="FILE",
        default=None,
        help="путь к файлу xlsx со списком заправок",
    )
    parser.add_argument(
        "--config-dir",
        metavar="DIR",
        default=None,
        help="каталог, где лежат settings.ini и azs.ini (по умолчанию рядом с exe)",
    )
    return parser


def find_default_xlsx(base_dir: Path) -> Optional[Path]:
    """Найти первый xlsx рядом с программой или в текущем каталоге."""
    candidates: List[Path] = []
    for folder in (base_dir, Path.cwd()):
        try:
            candidates.extend(sorted(folder.glob("*.xlsx")))
        except OSError:
            continue
    for candidate in candidates:
        if not candidate.name.startswith("~$"):
            return candidate
    return None


# --------------------------------------------------------------------------- #
# Самотестирование
# --------------------------------------------------------------------------- #
def print_config_summary(config: AppConfig) -> None:
    """Напечатать сводку по настройкам."""
    general = config.general
    finder = config.finder
    print("=== Настройки ===")
    print(f"Каталог программы : {config.base_dir}")
    print(f"settings.ini      : {config.settings_path}")
    print(f"azs.ini           : {config.azs_path}")
    print(f"current_azs       : {general.current_azs}")
    print(f"output_root общий : {general.output_root}")
    print(f"Интервал          : -{general.minutes_before} / +{general.minutes_after} мин")
    print(f"copy_mode/threads : {general.copy_mode} / {general.threads}")
    print(f"include_audio     : {general.include_audio}")
    print(f"video_roots       : {general.video_roots_raw}")
    print(f"video_root_subdir : {general.video_root_subdir}")
    print(
        "Поиск             : time_source={}, segment={} c, margin={} ч, mtime_fix={} c".format(
            finder.time_source,
            finder.segment_duration_sec,
            finder.path_date_margin_hours,
            finder.mtime_fix_sec,
        )
    )
    drift = float(getattr(finder, "clock_drift_minutes", 0.0) or 0.0)
    if abs(drift) < 1e-9:
        drift_text = "без сдвига"
    elif drift > 0:
        drift_text = f"часы видео-сервера отстают на {drift:g} мин (к mtime прибавляется сдвиг)"
    else:
        drift_text = (
            f"часы видео-сервера спешат на {abs(drift):g} мин (из mtime вычитается сдвиг)"
        )
    print(f"clock_drift       : {drift:g} мин ({drift_text})")
    print(f"skip_dirs         : {', '.join(finder.skip_dirs)}")
    print()


def print_azs_summary(config: AppConfig) -> None:
    """Напечатать секции АЗС и реальные корни видеоархива."""
    print("=== Секции АЗС ===")
    for azs in config.azs_list:
        roots = drives.resolve_video_roots(config, azs)
        roots_text = ", ".join(str(item) for item in roots) or "нет"
        print(f"AZS_{azs.number}: output_root={azs.output_root}")
        print(f"    video_roots: {roots_text}")
        for root in roots:
            state = "есть" if Path(root).is_dir() else "НЕТ"
            print(f"      {root} — {state}")
        for trk, cameras in sorted(azs.trk_map.items()):
            print(f"    ТРК {trk}: {', '.join(cameras)}")
    print()


def run_selftest(config: AppConfig, xlsx_path: Optional[Path]) -> int:
    """Выполнить самотестирование и вернуть код возврата.

    :param config: прочитанные настройки
    :param xlsx_path: путь к xlsx (может быть ``None``)
    :return: 0, если хотя бы одна строка обработана без ошибок, иначе 1
    """
    print("=== FuelVideo: самотестирование ===")
    print()
    rollback, saved_date = expiry.check_clock_rollback()
    print(f"Срок действия: {expiry.expiry_text()}", end="")
    if expiry.is_expired():
        print(" (ИСТЁК)")
    else:
        print()
    if rollback:
        if saved_date is not None:
            print(f"Обнаружен откат часов: до отката была дата {saved_date:%d.%m.%Y}")
        else:
            print("Обнаружен откат часов.")
    print()

    parsed_current = parse_current_azs(config.general.current_azs)
    print_config_summary(config)

    print("=== Обнаружение дисков ===")
    discovered = drives.discover_video_roots(subdir=config.general.video_root_subdir)
    if discovered:
        print("Найдены каталоги VIDEO:")
        for root in discovered:
            print(f"  {root}")
    else:
        print(
            f"Каталоги {config.general.video_root_subdir} не найдены ни на одном диске "
            "(это предупреждение, не ошибка)."
        )
    print()

    print_azs_summary(config)

    if parsed_current is not None:
        print(f"Режим current_azs: работа без диалога с АЗС {parsed_current}.")
    elif len(config.azs_list) == 1:
        print(f"Режим current_azs=auto: в azs.ini одна секция — АЗС {config.azs_list[0].number}.")
    else:
        print("Режим current_azs=auto: секций несколько — при запуске GUI будет диалог выбора.")
    print()

    if xlsx_path is None:
        print("Файл xlsx не указан (--xlsx) и не найден рядом с программой.")
        print("Проверка строк невозможна: код возврата 1.")
        return 1

    try:
        rows = read_rows(xlsx_path)
    except XlsxError as exc:
        print(f"Ошибка чтения xlsx: {exc}")
        return 1

    print(f"=== Строки xlsx ({xlsx_path.name}): {len(rows)} ===")
    if not rows:
        print("В файле нет строк с данными.")
        return 1

    known_numbers = set(config.azs_numbers)
    success_rows = 0
    processed_rows = 0

    for azs in config.azs_list:
        azs_rows = [row for row in rows if row.azs == azs.number]
        if not azs_rows:
            continue
        print(f"--- АЗС {azs.number}: строк {len(azs_rows)} ---")
        runner = JobRunner(config, azs)
        results = runner.run(azs_rows, scan_only=True)
        for result in results:
            row = result.row
            processed_rows += 1
            if result.status not in (STATUS_ERROR, STATUS_SKIPPED_OTHER_AZS):
                success_rows += 1
            print(
                "Строка {index}: АЗС={azs} ТРК={trk} docdate={docdate} "
                "интервал={start}..{end} камеры=[{cameras}] видео={video} аудио={audio} — {status}".format(
                    index=row.index,
                    azs=row.azs,
                    trk=row.trk,
                    docdate=row.docdate_text,
                    start=result.start_text,
                    end=result.end_text,
                    cameras=result.cameras_text or "—",
                    video=result.found_video,
                    audio=result.found_audio,
                    status=status_label(result.status),
                )
            )
            if result.error:
                print(f"    Причина: {result.error}")
        print()

    unknown_rows = [
        row for row in rows if row.azs is not None and row.azs not in known_numbers
    ]
    if unknown_rows:
        numbers = sorted({row.azs for row in unknown_rows})
        print(
            "Строки с АЗС без секции в azs.ini: "
            f"{', '.join(str(number) for number in numbers if number is not None)} "
            f"(строк {len(unknown_rows)})."
        )
        for row in unknown_rows[:5]:
            print(f"    строка {row.index}: azscode={row.azs}")
        if len(unknown_rows) > 5:
            print(f"    ... и ещё {len(unknown_rows) - 5} строк")

    print()
    print(f"Обработано строк: {processed_rows}, без ошибок: {success_rows}")
    if success_rows:
        print("Код возврата 0.")
        return 0
    print("Ни одна строка не обработана без ошибок. Код возврата 1.")
    return 1


# --------------------------------------------------------------------------- #
# Запуск GUI
# --------------------------------------------------------------------------- #
def show_error_dialog(title: str, message: str) -> None:
    """Показать ошибку: ``MessageBoxW``, при недоступности — tkinter/консоль.

    Все ошибки старта обязаны быть видны пользователю (не только в логе).
    """
    LOGGER.error("%s: %s", title, message)
    print(f"{title}: {message}", file=sys.stderr)
    if show_message_box(title, message, error=True):
        return
    try:
        import tkinter as tk
        from tkinter import messagebox
    except Exception:  # pragma: no cover - окружение без tkinter
        return
    try:
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror(title, message)
        root.destroy()
    except Exception:  # pragma: no cover
        pass


def resolve_azs_or_none(root: "tk.Misc", config: AppConfig) -> Optional[int]:
    """Определить АЗС для работы.

    Правила:

    * ``current_azs=<число>`` — секция должна существовать, диалог не показывается;
    * ``current_azs=auto`` и одна секция — возвращается её номер;
    * ``current_azs=auto`` и ни одной секции — сообщение об ошибке и ``None``;
    * ``current_azs=auto`` и несколько секций — модальный диалог выбора.

    :param root: уже созданное (скрытое) главное окно — родитель для диалога
    :param config: прочитанные настройки
    :return: номер АЗС или ``None``, если работать не с чем
    """
    import gui  # импорт внутри функции: --selftest работает и без дисплея

    try:
        try:
            current = parse_current_azs(config.general.current_azs)
        except ConfigError as exc:
            gui.show_error(root, "Ошибка настроек", str(exc))
            return None

        if current is not None:
            if config.find_azs(current) is None:
                available = (
                    ", ".join(f"AZS_{number}" for number in config.azs_numbers) or "нет ни одной"
                )
                gui.show_error(
                    root,
                    "Секция АЗС не найдена",
                    f"В azs.ini нет секции [AZS_{current}] (current_azs={current}).\n"
                    f"Доступные секции: {available}.",
                )
                return None
            LOGGER.info("current_azs=%s: диалог выбора АЗС не требуется.", current)
            gui.log_startup(f"startup: current_azs={current}, dialog skipped")
            return current

        sections = list(config.azs_list)
        if len(sections) == 1:
            only = sections[0].number
            LOGGER.info("current_azs=auto: в azs.ini одна секция — АЗС %s.", only)
            gui.log_startup(f"startup: auto with a single section -> AZS {only}")
            return only

        if not sections:
            gui.show_error(
                root,
                "Нет секций АЗС",
                "В azs.ini нет ни одной секции вида [AZS_<номер>].\n"
                "Добавьте секцию своей АЗС и запустите программу снова.",
            )
            return None

        options = [(azs.number, gui.azs_option_label(azs)) for azs in sections]
        chosen = gui.ask_azs_dialog(root, options)
        if chosen is None:
            LOGGER.info("Диалог выбора АЗС закрыт без выбора, выход.")
            gui.log_startup("startup: AZS dialog cancelled, exit")
            return None
        gui.log_startup(f"startup: AZS dialog result {chosen}")
        return chosen
    except Exception as exc:  # любая неожиданная ошибка не должна вешать процесс
        LOGGER.exception("Ошибка выбора АЗС: %s", exc)
        gui.log_startup_exception("startup: exception in resolve_azs_or_none")
        gui.show_error(
            root,
            "Ошибка выбора АЗС",
            f"{exc}\n\nПодробности записаны в startup_debug.log.",
        )
        return None


def _post_to_gui(root: "tk.Misc", callback: Callable[..., None], *args: object) -> None:
    """Вызвать GUI-колбэк в главном потоке (не падать после ``destroy``)."""
    try:
        root.after(0, callback, *args)
    except Exception:  # окно уже уничтожено — колбэк больше не нужен
        return


def _shutdown_services(
    watcher: Optional[object],
    tray: Optional[object],
    root: "tk.Misc",
) -> None:
    """Остановить watcher и трей, уничтожить окно (идемпотентно).

    Вызывается из ``finally`` после ``mainloop()``: даже если окно закрыли
    не через меню трея, фоновые сервисы не останутся висеть.
    """
    if watcher is not None:
        try:
            # Дождаться текущего файла; новый после stop() не начнётся.
            watcher.stop(timeout=30.0)
        except Exception as exc:
            LOGGER.exception("Не удалось остановить наблюдение за inbox: %s", exc)
    if tray is not None:
        try:
            tray.stop()
        except Exception as exc:
            LOGGER.exception("Не удалось остановить значок в трее: %s", exc)
    try:
        root.destroy()
    except Exception:  # окно уже уничтожено
        pass
    LOGGER.info("Приложение завершено, фоновые сервисы остановлены.")


def run_gui(
    config: AppConfig,
    ui_queue: "queue.Queue[str]",
    xlsx_path: Optional[Path],
    no_tray: bool = False,
) -> int:
    """Запустить графический интерфейс.

    Порядок строго фиксирован:

    1. ``root`` создаётся и сразу прячется (АЗС ещё не выбрана);
    2. выбирается АЗС (диалог / auto / номер из настроек);
    3. к ``root`` применяется АЗС и собирается главное окно;
    4. создаётся :class:`inbox.InboxWatcher`, если ``[inbox].enabled=true``;
    5. создаётся :class:`tray.TrayApp` (кроме режима ``--no-tray``);
    6. окно показывается или прячется (``[tray].start_minimized``);
    7. единственный ``mainloop()``;
    8. после выхода — остановка watcher/трея и ``root.destroy()``.

    :param config: настройки
    :param ui_queue: очередь для строк лога
    :param xlsx_path: заранее выбранный файл xlsx (может быть ``None``)
    :param no_tray: отладочный режим без значка в трее (окно сразу)
    """
    import tkinter as tk

    import gui  # импорт внутри функции: --selftest работает и без дисплея

    tray_cfg = getattr(config, "tray", None)
    inbox_cfg = getattr(config, "inbox", None)
    # Трей нужен, если он включён настройками: иначе окно просто работает
    # как раньше (закрытие = выход), даже если start_minimized=true.
    want_tray = (not no_tray) and tray_cfg is not None and (
        bool(getattr(tray_cfg, "start_minimized", False))
        or bool(getattr(tray_cfg, "close_to_tray", False))
    )
    start_minimized = want_tray and bool(getattr(tray_cfg, "start_minimized", False))

    root = tk.Tk()
    root.withdraw()  # прячем ГЛАВНОЕ окно, пока выбираем АЗС
    clock_rollback, saved_date = expiry.check_clock_rollback()
    expired = expiry.is_expired()
    log_expiry = LOGGER.warning if expired else LOGGER.info
    log_expiry(
        "expiry: %s, expired=%s, clock_rollback=%s (saved=%s)",
        expiry.expiry_text(),
        expired,
        clock_rollback,
        saved_date,
    )
    # Трей-режим подчиняется тому же предохранителю, что и кнопки в окне:
    # при истёкшем сроке наблюдение за inbox не запускается (см. inbox.py).
    if expiry.should_block(clock_rollback, saved_date):
        LOGGER.warning(
            "expiry: срок действия %s истёк — копирование и наблюдение за inbox "
            "заблокированы",
            expiry.expiry_text(),
        )
        gui.log_startup("startup: expiry blocked, inbox watcher will not start")
    log_path = gui._startup_debug_path()
    gui.log_startup(
        f"startup: app launch, current_azs={config.general.current_azs!r}, "
        f"sections={config.azs_numbers}, debug_log={log_path}"
    )

    azs_number = resolve_azs_or_none(root, config)  # см. п.2
    if azs_number is None:
        LOGGER.info("АЗС не выбрана, выход.")
        gui.log_startup("startup: no AZS selected, exit")
        root.destroy()
        return 0

    try:
        azs = config.get_azs(azs_number)
    except ConfigError as exc:
        gui.show_error(root, "Ошибка настроек", str(exc))
        root.destroy()
        return 2

    gui.apply_azs(root, azs)  # загрузить video_roots/output_root/trk_N
    app = gui.build_main_window(root, config, ui_queue)  # собрать главное окно

    if xlsx_path is not None:
        app.load_xlsx(xlsx_path)

    # --- Фоновое наблюдение за inbox ------------------------------------ #
    # Наблюдатель создаётся только при [inbox].enabled=true и работает и в
    # обычном режиме, и в отладочном --no-tray (без значка в трее).
    inbox_enabled = bool(getattr(inbox_cfg, "enabled", False))
    # Значок создаётся ниже, но watcher может остановиться сам (expiry/ошибка)
    # в любой момент — переменную объявляем заранее, чтобы колбэк её видел.
    tray_app: Optional[object] = None

    def watcher_stopped(reason: str) -> None:
        """Watcher остановился сам — обновить подсказку в трее (только title)."""
        LOGGER.info("inbox: наблюдение остановлено автоматически (%s)", reason)
        target = tray_app
        if target is None:
            return
        try:
            # update_status не трогает меню (безопасно вне потока pystray);
            # птичка пересчитается callable ``checked`` при открытии меню.
            target.update_status()
        except Exception as exc:  # pragma: no cover - защита от сбоев трея
            LOGGER.exception("tray: не удалось обновить статус: %s", exc)

    def build_watcher() -> Optional[object]:
        """Создать новый наблюдатель за inbox (``None`` — выключен или ошибка)."""
        if not inbox_enabled:
            return None
        try:
            import inbox as inbox_module

            return inbox_module.InboxWatcher(
                config=config,
                azs_number=azs_number,
                on_status=lambda text: _post_to_gui(root, app.status_var.set, text),
                on_stopped=watcher_stopped,
            )
        except Exception as exc:
            LOGGER.exception("Не удалось создать наблюдатель за inbox: %s", exc)
            return None

    watcher = build_watcher()

    def toggle_watch() -> bool:
        """Включить/выключить наблюдение за inbox (пункт меню трея).

        После ``stop()`` экземпляр не переиспользуется (``stop_event`` остаётся
        установленным), поэтому при включении создаётся новый наблюдатель, и
        трей с окном начинают ссылаться именно на него.
        """
        nonlocal watcher
        if not inbox_enabled:
            return False
        try:
            if watcher is not None and watcher.running:
                watcher.stop(timeout=5.0)
                return False
            watcher = build_watcher()
            if watcher is None:
                return False
            if not bool(watcher.start()):
                return False
            if tray_app is not None:
                tray_app.set_watcher(watcher)
            app.attach_tray(tray_app, watcher)
            return True
        except Exception as exc:
            LOGGER.exception("Не удалось переключить наблюдение за inbox: %s", exc)
            try:
                return bool(watcher.running) if watcher is not None else False
            except Exception:
                return False

    if want_tray:
        try:
            import tray as tray_module

            tray_app = tray_module.TrayApp(
                open_window=lambda: _post_to_gui(root, app.show_window),
                quit_app=lambda: _post_to_gui(root, app.request_quit),
                toggle_watch=toggle_watch,
                watcher=watcher,
                azs_number=azs_number,
            )
            tray_app.run_detached()
        except Exception as exc:
            LOGGER.exception("Не удалось запустить значок в трее: %s", exc)
            tray_app = None
            show_message_box(
                "Значок в трее",
                "Не удалось запустить значок в трее.\n\n"
                f"{exc}\n\n"
                "Установите зависимости командой: pip install -r requirements.txt",
                error=True,
            )
    elif no_tray:
        LOGGER.info("tray: режим --no-tray, значок в трее не создаётся.")
        gui.log_startup("startup: tray disabled by --no-tray")

    # Наблюдение включаем, если оно разрешено в [inbox].enabled — независимо
    # от наличия значка в трее (в --no-tray его тоже нужно отлаживать).
    if watcher is not None and inbox_enabled:
        try:
            watcher.start()
        except Exception as exc:
            LOGGER.exception("Не удалось запустить наблюдение за inbox: %s", exc)
        if tray_app is not None:
            # Значок создан раньше старта и показывал «выкл» — приводим
            # подсказку к фактическому состоянию.
            try:
                tray_app.update_status()
            except Exception as exc:  # pragma: no cover - защита от сбоев трея
                LOGGER.exception("tray: не удалось обновить статус: %s", exc)

    app.attach_tray(tray_app, watcher)

    def log_resolution() -> None:
        """Записать в лог итоговые корни видеоархива (может опрашивать диски)."""
        try:
            roots = drives.resolve_video_roots(config, app.azs)
            roots_text = ", ".join(str(item) for item in roots) or "нет"
            LOGGER.info(
                "Старт. current_azs=%s; выбрана АЗС: %s; video_roots=%s; output_root=%s; интервал: %s",
                config.general.current_azs,
                app.azs.number,
                roots_text,
                app.azs.output_root,
                config.general.interval_text,
            )
            gui.log_startup(f"startup: video_roots for AZS {app.azs.number}: {roots_text}")
        except Exception:
            LOGGER.exception("Не удалось определить корни видеоархива.")
            gui.log_startup_exception("startup: failed to resolve video_roots")

    minimized = start_minimized and tray_app is not None
    if start_minimized and tray_app is None:
        # start_minimized=true, но значка нет — иначе окно было бы невидимым.
        LOGGER.warning("tray: значок не создан, окно показывается принудительно.")
        show_message_box(
            "FuelVideo",
            "Значок в трее не создан, поэтому окно будет показано сразу.\n"
            "Проверьте установку зависимостей: pip install -r requirements.txt",
            error=True,
        )
    if minimized:
        root.withdraw()
        LOGGER.info("tray: запуск свёрнутым в трей, окно не показывается.")
        gui.log_startup("startup: main window stays hidden (start_minimized)")
    else:
        root.deiconify()  # ПОКАЗАТЬ главное окно
        LOGGER.info(
            "startup: окно показано при старте (no_tray=%s, tray=%s)",
            no_tray,
            tray_app is not None,
        )
        gui.log_startup("startup: main window shown at start")
    root.after(100, log_resolution)
    gui.log_startup("startup: main window ready, entering mainloop")
    try:
        root.mainloop()  # единственный mainloop в программе
    finally:
        _shutdown_services(watcher, tray_app, root)
    return 0


# --------------------------------------------------------------------------- #
# Точка входа
# --------------------------------------------------------------------------- #
def main(argv: Optional[Sequence[str]] = None) -> int:
    """Главная функция приложения."""
    parser = build_arg_parser()
    args = parser.parse_args(argv)

    base_dir = Path(args.config_dir).resolve() if args.config_dir else get_base_dir()
    ui_queue: "queue.Queue[str]" = queue.Queue()
    log_path = setup_logging(base_dir, ui_queue=None if args.selftest else ui_queue)
    LOGGER.info("Лог файла: %s", log_path)
    LOGGER.info(
        "Запуск: selftest=%s, no_tray=%s, xlsx=%s",
        args.selftest,
        args.no_tray,
        args.xlsx,
    )

    # Single instance — только для обычного (рабочего) режима. Отладочные
    # режимы --selftest и --no-tray запускаются параллельно без мьютекса.
    normal_mode = not args.selftest and not args.no_tray
    lock: Optional[SingleInstanceLock] = None
    if normal_mode:
        lock = SingleInstanceLock()
        if not lock.acquire():
            LOGGER.warning("Второй экземпляр программы: выход.")
            show_message_box(
                "FuelVideo",
                "FuelVideo уже запущена.\n\n"
                "Значок программы находится в области уведомлений (рядом с часами). "
                "Если значка не видно — разверните «Скрытые иконки» на панели задач.",
            )
            lock.release()
            return 0

    try:
        try:
            config = load_config(base_dir)
        except ConfigError as exc:
            LOGGER.error("Ошибка настроек: %s", exc)
            if args.selftest:
                print(f"Ошибка настроек: {exc}", file=sys.stderr)
            else:
                show_error_dialog("Ошибка настроек", str(exc))
            return 2

        xlsx_path: Optional[Path] = None
        if args.xlsx:
            xlsx_path = Path(args.xlsx).expanduser()
            if not xlsx_path.is_absolute():
                xlsx_path = (Path.cwd() / xlsx_path).resolve()
            if not xlsx_path.exists() and args.selftest:
                print(f"Файл xlsx не найден: {xlsx_path}", file=sys.stderr)
                return 1
        elif args.selftest:
            xlsx_path = find_default_xlsx(base_dir)
            if xlsx_path is not None:
                print(f"Автоматически найден файл xlsx: {xlsx_path}")

        if args.selftest:
            return run_selftest(config, xlsx_path)

        return run_gui(config, ui_queue, xlsx_path, no_tray=args.no_tray)
    except Exception as exc:
        LOGGER.exception("Критическая ошибка при запуске: %s", exc)
        if not args.selftest:
            show_error_dialog(
                "Ошибка запуска FuelVideo",
                f"{exc}\n\nПодробности записаны в лог: {log_path}",
            )
        return 3
    finally:
        # Мьютекс держим до выхода из программы; здесь — для чистоты.
        if lock is not None:
            lock.release()


if __name__ == "__main__":
    sys.exit(main())
