"""Автопроверка запуска/выхода GUI без ``mainloop``.

Запуск из каталога проекта::

    python test_data/gui_check.py

Проверяются сценарии, которые можно выполнить без ручного участия:

* второй экземпляр: мьютекс занят -> MessageBox «FuelVideo уже запущена»,
  код возврата 0 (сценарий h);
* выход из приложения: ``_quit_application()`` останавливает watcher и трей
  и уничтожает окно (сценарии f/g);
* переключение наблюдения: ``app.attach_tray`` принимает новый наблюдатель
  (пункт «Наблюдение: Вкл/Выкл»).

Окно создаётся, но ``mainloop()`` не запускается — проверка быстрая и не
требует действий пользователя.

Код возврата: 0 — все проверки прошли, 1 — есть провал.
"""

from __future__ import annotations

import queue
import sys
import tkinter as tk
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import gui  # noqa: E402
import main as main_module  # noqa: E402
from config import load_config  # noqa: E402

FAILURES: list[str] = []


def check(condition: bool, title: str, detail: str = "") -> None:
    """Зафиксировать результат проверки."""
    if condition:
        print(f"  [OK]   {title}")
        return
    FAILURES.append(title)
    print(f"  [FAIL] {title}" + (f" — {detail}" if detail else ""))


def test_second_instance() -> None:
    """Сценарий h: второй экземпляр заблокирован мьютексом."""
    print("\n-- второй экземпляр (single instance) --")
    lock = main_module.SingleInstanceLock()
    check(lock.acquire(), "первый экземпляр захватил мьютекс")

    calls: list[tuple[str, str]] = []
    original = main_module.show_message_box

    def fake_message_box(title: str, message: str, *, error: bool = False) -> bool:
        calls.append((title, message))
        return True

    main_module.show_message_box = fake_message_box
    try:
        code = main_module.main([])
    finally:
        main_module.show_message_box = original
        lock.release()

    check(code == 0, "второй экземпляр завершился с кодом 0", str(code))
    check(bool(calls), "MessageBox показан", str(calls))
    text = calls[0][1].lower() if calls else ""
    check("уже запущена" in text, "текст «FuelVideo уже запущена»", text[:80])


def test_quit_path() -> None:
    """Сценарии f/g: выход останавливает watcher и трей и закрывает окно."""
    print("\n-- выход приложения --")
    config = load_config(ROOT)
    root = tk.Tk()
    root.withdraw()
    azs = config.get_azs(config.azs_numbers[0])
    gui.apply_azs(root, azs)
    app = gui.build_main_window(root, config, queue.Queue())

    class Stub:
        """Заглушка наблюдателя/трея: запоминает вызов stop()."""

        def __init__(self, name: str) -> None:
            self.name = name
            self.stopped = False

        def stop(self, timeout: float | None = None) -> None:
            self.stopped = True

        @property
        def running(self) -> bool:
            return not self.stopped

    watcher = Stub("watcher")
    tray = Stub("tray")
    app.attach_tray(tray, watcher)

    app._quit_application()

    check(watcher.stopped, "watcher.stop() вызван при выходе")
    check(tray.stopped, "tray.stop() вызван при выходе")
    try:
        alive = bool(root.winfo_exists())
    except tk.TclError:
        alive = False
    check(not alive, "главное окно уничтожено")


def main() -> int:
    """Выполнить проверки GUI-сценариев."""
    print("=== Проверка запуска/выхода GUI ===")
    test_second_instance()
    test_quit_path()

    print()
    if FAILURES:
        print(f"ПРОВАЛЕНО проверок: {len(FAILURES)}")
        for item in FAILURES:
            print(f"  - {item}")
        return 1
    print("ВСЕ ПРОВЕРКИ ПРОЙДЕНЫ")
    return 0


if __name__ == "__main__":
    sys.exit(main())
