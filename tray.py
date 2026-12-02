"""Значок FuelVideo в системном трее (``pystray`` + ``Pillow``).

Модуль создаёт иконку в области уведомлений Windows с контекстным меню:

* «Открыть окно» — развернуть главное окно (двойной клик по значку);
* «Наблюдение: Вкл/Выкл» — включить или выключить слежение за каталогом
  входящих xlsx (:class:`inbox.InboxWatcher`);
* «Выход» — полностью закрыть приложение.

Иконка рисуется программно (:func:`PIL.ImageDraw`), внешние ``.ico`` не нужны.

Модуль НЕ импортирует tkinter: всё общение с окном идёт через колбэки,
которые передаёт вызывающая сторона. Колбэки вызываются в потоке значка,
поэтому GUI-код обязан сам перебрасывать их в главный поток
(``root.after(0, ...)``).

Если ``pystray`` или ``Pillow`` не установлены, :meth:`TrayApp.run_detached`
поднимает ``RuntimeError`` с подсказкой ``pip install -r requirements.txt``;
импорт самого модуля при этом не падает.
"""

from __future__ import annotations

import logging
import threading
from typing import Callable, Optional

LOGGER = logging.getLogger(__name__)

__all__ = ["TrayApp"]

#: Ошибка импорта зависимостей (``None``, если всё установлено).
_DEPENDENCY_ERROR: Optional[BaseException] = None
try:  # pragma: no cover - зависит от окружения
    import pystray
    from PIL import Image, ImageDraw, ImageFont
except Exception as exc:  # ImportError и сбои загрузки бинарников Pillow
    _DEPENDENCY_ERROR = exc
    pystray = None  # type: ignore[assignment]
    Image = ImageDraw = ImageFont = None  # type: ignore[assignment]

#: Подсказка для пользователя при отсутствии зависимостей.
DEPENDENCY_HINT = (
    "Для значка в трее нужны библиотеки pystray и Pillow. "
    "Установите зависимости командой: pip install -r requirements.txt "
    "(нужны pystray>=0.19 и Pillow>=10.0)."
)

ICON_SIZE = 64
ICON_BACKGROUND = (22, 120, 55, 255)
ICON_FOREGROUND = (255, 255, 255, 255)
ICON_LETTER = "F"
FONT_SIZE = 40
FONT_CANDIDATES = ("arialbd.ttf", "arial.ttf", "segoeuib.ttf", "DejaVuSans-Bold.ttf")

WINDOW_MENU_TEXT = "Открыть окно"
QUIT_MENU_TEXT = "Выход"


class TrayApp:
    """Значок в трее с меню «Открыть окно» / «Наблюдение» / «Выход».

    :param open_window: показать главное окно
    :param quit_app: полный выход из приложения
    :param toggle_watch: включить/выключить наблюдение; возвращает новое
        состояние (``True`` — наблюдение включено) либо ``None``, если
        состояние нужно прочитать у ``watcher``
    :param watcher: :class:`inbox.InboxWatcher` — источник статуса
        «вкл/выкл» (может быть ``None``)
    :param is_watching: необязательный callable без аргументов, возвращающий
        фактическое состояние наблюдения (если удобнее не передавать весь
        ``watcher``). Имеет приоритет над ``watcher``.
    :param on_log: колбэк для строк лога (для GUI/консоли)
    :param azs_number: номер АЗС для подсказки (если ``watcher`` не задан)
    """

    def __init__(
        self,
        open_window: Callable[[], None],
        quit_app: Callable[[], None],
        toggle_watch: Optional[Callable[[], Optional[bool]]] = None,
        watcher: Optional[object] = None,
        is_watching: Optional[Callable[[], bool]] = None,
        on_log: Optional[Callable[[str], None]] = None,
        azs_number: Optional[int] = None,
    ) -> None:
        self._open_window = open_window
        self._quit_app = quit_app
        self._toggle_watch = toggle_watch
        self._watcher = watcher
        self._is_watching_cb = is_watching
        self._on_log = on_log
        self._azs_number = None if azs_number is None else int(azs_number)

        self._watching = False
        self._icon: Optional["pystray.Icon"] = None
        self._lock = threading.Lock()

    # ------------------------------------------------------------------ #
    # Публичный интерфейс
    # ------------------------------------------------------------------ #
    @staticmethod
    def dependencies_available() -> bool:
        """Установлены ли ``pystray`` и ``Pillow``."""
        return _DEPENDENCY_ERROR is None

    @property
    def is_running(self) -> bool:
        """Показан ли значок в трее."""
        icon = self._icon
        if icon is None:
            return False
        try:
            return bool(icon.visible)
        except Exception:  # pragma: no cover - защита от сбоев бэкенда
            return False

    def run_detached(self) -> bool:
        """Запустить значок в отдельном потоке (не блокирует вызывающий).

        :raises RuntimeError: если ``pystray``/``Pillow`` не установлены
        """
        if pystray is None or Image is None:
            raise RuntimeError(f"{DEPENDENCY_HINT} Причина: {_DEPENDENCY_ERROR}")

        with self._lock:
            if self._icon is not None and self.is_running:
                self._log("tray: иконка уже создана")
                return True

            menu = pystray.Menu(
                pystray.MenuItem(WINDOW_MENU_TEXT, self._on_open, default=True),
                # ``checked`` — callable: pystray пересчитывает птичку при каждом
                # открытии меню по фактическому состоянию watcher'а (а не по
                # settings.ini) и не требует update_menu() при переключении.
                pystray.MenuItem(
                    self._watch_label,
                    self._on_toggle,
                    checked=self._checked_state,
                    enabled=self._watch_available,
                ),
                pystray.Menu.SEPARATOR,
                pystray.MenuItem(QUIT_MENU_TEXT, self._on_quit),
            )
            icon = pystray.Icon(
                "FuelVideo", self._build_image(), self._tooltip_text(), menu
            )
            self._icon = icon
            try:
                icon.run_detached()
            except Exception:
                self._icon = None
                raise

        self._log("tray: иконка создана")
        return True

    def stop(self) -> None:
        """Корректно убрать значок из трея."""
        with self._lock:
            icon = self._icon
            self._icon = None
        if icon is None:
            return
        try:
            icon.stop()
        except Exception as exc:  # pragma: no cover - защита от сбоев бэкенда
            LOGGER.exception("tray: ошибка остановки значка: %s", exc)
            return
        self._log("tray: иконка остановлена")

    def update_status(self) -> None:
        """Обновить только подсказку (``icon.title``).

        Безопасно вызывать из любого потока (в том числе из колбэка
        ``InboxWatcher.on_stopped``): здесь намеренно НЕ вызывается
        ``icon.update_menu()`` — на Windows это допустимо только из потока
        pystray. Птичку меню пересчитает callable ``checked`` при следующем
        открытии меню.
        """
        self._update_title()

    def refresh(self) -> None:
        """Обновить подсказку и меню (например, после смены статуса)."""
        self._update_title()
        icon = self._icon
        if icon is None:
            return
        try:
            icon.update_menu()
        except Exception as exc:  # pragma: no cover
            LOGGER.exception("tray: не удалось обновить меню: %s", exc)

    def _update_title(self) -> None:
        """Записать в подсказку фактическое состояние наблюдения."""
        icon = self._icon
        if icon is None:
            return
        try:
            icon.title = self._tooltip_text()
        except Exception as exc:  # pragma: no cover
            LOGGER.exception("tray: не удалось обновить подсказку: %s", exc)

    def set_watching(self, enabled: bool) -> None:
        """Задать состояние наблюдения и обновить значок."""
        self._watching = bool(enabled)
        self.refresh()

    def set_watcher(self, watcher: Optional[object]) -> None:
        """Заменить наблюдатель за inbox (возобновление создаёт новый экземпляр)."""
        self._watcher = watcher
        self._watching = self._is_watching()
        self.refresh()

    # ------------------------------------------------------------------ #
    # Состояние
    # ------------------------------------------------------------------ #
    def _is_watching(self) -> bool:
        """Фактическое состояние наблюдения (``True`` — watcher работает)."""
        callback = self._is_watching_cb
        if callback is not None:
            try:
                return bool(callback())
            except Exception as exc:  # pragma: no cover - защита от чужого кода
                LOGGER.exception("tray: ошибка is_watching callback: %s", exc)
                return False

        watcher = self._watcher
        if watcher is not None:
            is_running = getattr(watcher, "is_running", None)
            if callable(is_running):
                try:
                    return bool(is_running())
                except Exception as exc:  # pragma: no cover
                    LOGGER.exception("tray: ошибка watcher.is_running: %s", exc)
                    return False
            try:
                return bool(getattr(watcher, "running", False))
            except Exception as exc:  # pragma: no cover
                LOGGER.exception("tray: ошибка чтения watcher.running: %s", exc)
                return False
        return self._watching

    def _read_watching(self) -> bool:
        """Текущее состояние наблюдения (совместимый синоним)."""
        return self._is_watching()

    def _resolve_azs(self) -> Optional[int]:
        """Номер АЗС для подсказки."""
        if self._azs_number is not None:
            return self._azs_number
        watcher = self._watcher
        if watcher is None:
            return None
        value = getattr(watcher, "azs_number", None)
        return None if value is None else int(value)

    def _tooltip_text(self) -> str:
        """Подсказка: «FuelVideo — наблюдение: вкл (АЗС 75)»."""
        state = "вкл" if self._read_watching() else "выкл"
        text = f"FuelVideo — наблюдение: {state}"
        azs = self._resolve_azs()
        return text if azs is None else f"{text} (АЗС {azs})"

    def _watch_available(self, _item: object = None) -> bool:
        """Есть ли чем переключать наблюдение."""
        return (
            self._watcher is not None
            or self._toggle_watch is not None
            or self._is_watching_cb is not None
        )

    def _checked_state(self, _item: object = None) -> bool:
        """Callable для ``pystray.MenuItem(checked=...)``.

        pystray вызывает его при каждом открытии меню, поэтому птичка всегда
        соответствует фактическому состоянию watcher'а.
        """
        return self._is_watching()

    def _watch_label(self, _item: object = None) -> str:
        """Динамический текст пункта меню."""
        if not self._watch_available():
            return "Наблюдение: недоступно"
        return "Наблюдение: Вкл" if self._read_watching() else "Наблюдение: Выкл"

    # ------------------------------------------------------------------ #
    # Действия меню
    # ------------------------------------------------------------------ #
    def _on_open(self, _icon: object = None, _item: object = None) -> None:
        try:
            self._log("tray: открытие окна")
            self._open_window()
        except Exception as exc:
            LOGGER.exception("tray: ошибка открытия окна: %s", exc)

    def _on_quit(self, _icon: object = None, _item: object = None) -> None:
        try:
            self._log("tray: запрошен выход")
            self._quit_app()
        except Exception as exc:
            LOGGER.exception("tray: ошибка выхода: %s", exc)

    def _on_toggle(self, _icon: object = None, _item: object = None) -> None:
        try:
            enabled = self._toggle_watching()
        except Exception as exc:
            LOGGER.exception("tray: ошибка переключения наблюдения: %s", exc)
            enabled = self._read_watching()
        self._watching = enabled
        self._log(
            "tray: наблюдение включено" if enabled else "tray: наблюдение выключено"
        )
        self.refresh()

    def _toggle_watching(self) -> bool:
        """Переключить наблюдение: через колбэк или напрямую у watcher."""
        if self._toggle_watch is not None:
            result = self._toggle_watch()
            # После start()/stop() подсказка должна отражать новое состояние.
            self._update_title()
            if result is not None:
                return bool(result)
            return self._is_watching()

        watcher = self._watcher
        if watcher is None:
            return self._is_watching()
        if self._is_watching():
            watcher.stop()
            self._update_title()
        else:
            watcher.start()
            self._update_title()
        return self._is_watching()

    # ------------------------------------------------------------------ #
    # Иконка
    # ------------------------------------------------------------------ #
    def _build_image(self):
        """Нарисовать иконку: зелёный круг с белой буквой «F»."""
        image = Image.new("RGBA", (ICON_SIZE, ICON_SIZE), (0, 0, 0, 0))
        draw = ImageDraw.Draw(image)
        margin = 3
        draw.ellipse(
            (margin, margin, ICON_SIZE - margin, ICON_SIZE - margin),
            fill=ICON_BACKGROUND,
        )
        font = self._build_font()
        try:
            draw.text(
                (ICON_SIZE / 2, ICON_SIZE / 2 - 1),
                ICON_LETTER,
                font=font,
                fill=ICON_FOREGROUND,
                anchor="mm",
            )
        except TypeError:  # старый Pillow без поддержки anchor
            draw.text(
                (ICON_SIZE // 2 - 10, ICON_SIZE // 2 - 16),
                ICON_LETTER,
                font=font,
                fill=ICON_FOREGROUND,
            )
        return image

    def _build_font(self):
        """Крупный шрифт для буквы; при отсутствии шрифтов — встроенный."""
        for name in FONT_CANDIDATES:
            try:
                return ImageFont.truetype(name, FONT_SIZE)
            except Exception:
                continue
        try:
            return ImageFont.load_default()
        except Exception:  # pragma: no cover
            return None

    # ------------------------------------------------------------------ #
    # Логирование
    # ------------------------------------------------------------------ #
    def _log(self, message: str) -> None:
        """Записать строку в лог и передать в GUI-колбэк."""
        LOGGER.info(message)
        if self._on_log is None:
            return
        try:
            self._on_log(message)
        except Exception:  # защита от ошибок чужого колбэка
            LOGGER.exception("tray: ошибка callback лога")
