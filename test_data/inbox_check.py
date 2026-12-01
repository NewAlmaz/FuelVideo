"""Автопроверка трей-режима (наблюдатель за ``inbox``) без GUI.

Запуск из каталога проекта::

    python test_data/inbox_check.py

Скрипт проверяет трей-режим на временном каталоге ``logs\\inbox_check``
и реальном ``settings.ini``/``azs.ini``:

* валидный файл заданий -> ``processed`` + отчёты и ``summary.txt`` в ``results``;
* ручная таблица -> ``processed`` + ``manual_*.csv`` и ``summary.txt``;
* битый xlsx -> ``failed``, понятная ошибка в логе;
* не-xlsx файл -> остаётся в ``inbox`` и отмечается в логе как пропущенный;
* два файла подряд -> обрабатываются последовательно (один воркер);
* повторная обработка того же файла не начинается, пока идёт первая.

Обработка идёт **реальными** runner'ами (``tasks_runner`` / ``manual_runner``),
но ``output_root`` АЗС подменяется на временный каталог ``logs\\inbox_check\\output``,
поэтому архив ``X:\\VIDEO`` только читается, а результаты не засоряют
рабочий каталог ``results``.

Код возврата: 0 — все проверки прошли, 1 — есть провал (подробности в stdout).
"""

from __future__ import annotations

import shutil
import sys
import time
from dataclasses import replace
from datetime import datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from openpyxl import Workbook  # noqa: E402

import inbox as inbox_module  # noqa: E402
from config import load_config, setup_logging  # noqa: E402
from manual_xlsx import MANUAL_COLUMNS  # noqa: E402

WORK = ROOT / "logs" / "inbox_check"
INBOX = WORK / "inbox"
PROCESSED = WORK / "processed"
FAILED = WORK / "failed"
RESULTS = WORK / "results"
OUTPUT = WORK / "output"
SOURCE_JOBS = ROOT / "test_data" / "Test.xlsx"
AZS = 75
#: Интервал ручной строки, для которого в тестовом архиве есть файлы.
MANUAL_START = "2026-08-01 01:08"
MANUAL_END = "2026-08-01 01:20"
MANUAL_TRK = "1"

FAILURES: list[str] = []
#: Смещение в файле лога на момент старта проверки (журнал дописывается между
#: запусками, поэтому проверяем только строки текущего прогона).
LOG_OFFSET = 0
LOG_PATH: Path | None = None


def check(condition: bool, title: str, detail: str = "") -> None:
    """Зафиксировать результат проверки."""
    if condition:
        print(f"  [OK]   {title}")
        return
    FAILURES.append(title)
    print(f"  [FAIL] {title}" + (f" — {detail}" if detail else ""))


def wait_for(predicate, timeout: float = 300.0, step: float = 0.5) -> bool:
    """Ждать выполнения условия (не дольше ``timeout`` секунд)."""
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        if predicate():
            return True
        time.sleep(step)
    return False


def make_manual_xlsx(path: Path) -> None:
    """Создать ручную таблицу с интервалом, где в архиве есть файлы."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "manual"
    sheet.append(list(MANUAL_COLUMNS))
    sheet.append([AZS, MANUAL_START, MANUAL_END, MANUAL_TRK])
    workbook.save(path)


def subdirs_for(name: str) -> list[Path]:
    """Подкаталоги результатов, начинающиеся с ``<name>_``."""
    if not RESULTS.is_dir():
        return []
    return sorted(
        p for p in RESULTS.iterdir() if p.is_dir() and p.name.startswith(f"{name}_")
    )


def moved_to(directory: Path, name: str) -> bool:
    """Есть ли в каталоге файл с префиксом ``<name>_`` (переименован при переносе)."""
    if not directory.is_dir():
        return False
    return any(p.name.startswith(f"{name}_") for p in directory.iterdir())


def files_with_prefix(directory: Path, prefix: str) -> list[Path]:
    """Файлы в каталоге, имя которых начинается с ``prefix``."""
    if not directory.is_dir():
        return []
    return sorted(p for p in directory.iterdir() if p.is_file() and p.name.startswith(prefix))


def log_tail() -> str:
    """Строки лога, добавленные текущим прогоном проверки."""
    if LOG_PATH is None or not LOG_PATH.is_file():
        return ""
    try:
        data = LOG_PATH.read_bytes()[LOG_OFFSET:]
    except OSError:
        return ""
    return data.decode("utf-8", errors="replace")


def main() -> int:
    """Выполнить все проверки наблюдателя."""
    global LOG_OFFSET, LOG_PATH

    print("=== Проверка трей-режима (inbox) ===")
    log_path = setup_logging(ROOT, ui_queue=None)
    LOG_PATH = Path(log_path)
    LOG_OFFSET = LOG_PATH.stat().st_size if LOG_PATH.is_file() else 0
    print(f"Лог: {log_path} (смещение старта: {LOG_OFFSET})")

    if not SOURCE_JOBS.is_file():
        print(f"Нет файла заданий: {SOURCE_JOBS}")
        return 1

    shutil.rmtree(WORK, ignore_errors=True)
    for folder in (INBOX, PROCESSED, FAILED, RESULTS, OUTPUT):
        folder.mkdir(parents=True, exist_ok=True)

    config = load_config(ROOT)
    azs = config.find_azs(AZS)
    if azs is None:
        print(f"В azs.ini нет секции [AZS_{AZS}]")
        return 1
    # Результаты копирования — во временный каталог, архив только читаем.
    config = replace(
        config,
        azs_list=[
            replace(item, output_root=OUTPUT) if item.number == AZS else item
            for item in config.azs_list
        ],
    )
    print(f"АЗС: {AZS}, output_root (временно) = {OUTPUT}")
    print(f"video_roots: {azs.video_roots or 'auto'}")

    settings = inbox_module.InboxSettings(
        inbox_path=INBOX,
        processed_dir=PROCESSED,
        failed_dir=FAILED,
        results_dir=RESULTS,
        poll_sec=1.0,
        stable_sec=0.5,
        enabled=True,
    )
    watcher = inbox_module.InboxWatcher(
        config=config,
        azs_number=AZS,
        on_log=print,
        settings=settings,
    )

    print("\n-- запуск наблюдателя --")
    check(bool(watcher.start()), "watcher.start()")
    check(bool(watcher.running), "watcher.running")

    try:
        # 1. Валидный файл заданий (реальное копирование) ------------------ #
        print("\n-- 1. файл заданий (копирование) --")
        shutil.copy2(SOURCE_JOBS, INBOX / "jobs1.xlsx")
        started = datetime.now()
        check(
            wait_for(lambda: moved_to(PROCESSED, "jobs1")),
            "jobs1.xlsx перемещён в processed",
        )
        print(f"  (заняло {datetime.now() - started})")
        dirs = subdirs_for("jobs1")
        check(len(dirs) == 1, "создан подкаталог results", str(dirs))
        if dirs:
            folder = dirs[0]
            summary = folder / "summary.txt"
            check(summary.is_file(), "summary.txt создан")
            if summary.is_file():
                text = summary.read_text(encoding="utf-8", errors="replace")
                check("Итоговый статус:" in text, "в summary.txt есть итоговый статус")
                check("Формат:" in text and "tasks" in text, "формат = tasks")
                check("Скопировано:" in text, "в summary.txt есть число скопированных")
            check(bool(files_with_prefix(folder, "report_")), "есть report_*.csv")
            check(
                any(p.name.endswith("_summary.csv") for p in folder.iterdir()),
                "есть report_*_summary.csv",
                ", ".join(p.name for p in folder.iterdir()),
            )
        copied_files = list(OUTPUT.rglob("*"))
        copied_files = [p for p in copied_files if p.is_file()]
        check(bool(copied_files), "файлы скопированы в output_root", str(len(copied_files)))

        # 2. Ручная таблица (реальное копирование) ------------------------ #
        print("\n-- 2. ручная таблица (копирование) --")
        make_manual_xlsx(INBOX / "manual1.xlsx")
        check(
            wait_for(lambda: moved_to(PROCESSED, "manual1"), timeout=240),
            "manual1.xlsx перемещён в processed",
        )
        dirs = subdirs_for("manual1")
        check(len(dirs) == 1, "создан подкаталог results (manual)", str(dirs))
        if dirs:
            folder = dirs[0]
            check((folder / "summary.txt").is_file(), "summary.txt (manual) создан")
            check(
                bool(files_with_prefix(folder, "manual_")),
                "есть manual_*.csv",
                ", ".join(p.name for p in folder.iterdir()),
            )
            summary_text = (folder / "summary.txt").read_text(encoding="utf-8")
            check("manual" in summary_text, "в summary.txt формат = manual")

        # 3. Битый xlsx --------------------------------------------------- #
        print("\n-- 3. битый xlsx --")
        broken = INBOX / "broken.xlsx"
        broken.write_bytes(b"this is definitely not an xlsx")
        check(
            wait_for(lambda: moved_to(FAILED, "broken"), timeout=120),
            "broken.xlsx перемещён в failed",
        )
        check(not broken.exists(), "broken.xlsx убран из inbox")

        # 4. Не-xlsx файл -------------------------------------------------- #
        print("\n-- 4. не-xlsx файл --")
        other = INBOX / "readme.txt"
        other.write_text("не xlsx", encoding="utf-8")
        wait_for(lambda: "readme.txt" in log_tail(), timeout=30)
        check(other.exists(), "readme.txt остался в inbox (не .xlsx)")
        check(
            "readme.txt — не .xlsx — пропущен" in log_tail(),
            "в логе есть строка о пропуске readme.txt",
        )

        # 5. Два файла подряд ---------------------------------------------- #
        print("\n-- 5. два файла подряд --")
        shutil.copy2(SOURCE_JOBS, INBOX / "jobs2.xlsx")
        make_manual_xlsx(INBOX / "manual2.xlsx")
        check(
            wait_for(
                lambda: moved_to(PROCESSED, "jobs2")
                and moved_to(PROCESSED, "manual2"),
                timeout=300,
            ),
            "оба файла обработаны и перемещены в processed",
        )
        text = log_tail()
        jobs2_at = text.find("получен jobs2.xlsx")
        manual2_at = text.find("получен manual2.xlsx")
        check(
            0 <= jobs2_at < manual2_at,
            "порядок последовательный: jobs2 -> manual2",
            f"jobs2@{jobs2_at}, manual2@{manual2_at}",
        )
        check(
            "не удалось определить формат jobs2.xlsx" not in text
            and "не удалось определить формат jobs1.xlsx" not in text,
            "нет повторной обработки уже обработанного файла",
        )

        # 6. Логи ----------------------------------------------------------- #
        print("\n-- 6. лог --")
        text = log_tail()
        for needle in (
            "inbox: файл jobs1.xlsx поставлен в очередь",
            "inbox: получен jobs1.xlsx, формат=tasks",
            "inbox: получен manual1.xlsx, формат=manual",
            "inbox: получен broken.xlsx, формат=unknown",
            "inbox: broken.xlsx перемещён в failed",
            "inbox: обработка jobs1.xlsx завершена, статус=ok",
        ):
            check(needle in text, f"лог: «{needle}»")

        # 7. Возобновление после остановки (меню трея «Наблюдение: Вкл») --- #
        print("\n-- 7. возобновление наблюдения --")
        watcher.stop(timeout=10.0)
        check(not watcher.running, "наблюдатель остановлен")
        resumed = inbox_module.InboxWatcher(
            config=config, azs_number=AZS, on_log=print, settings=settings
        )
        check(bool(resumed.start()), "новый наблюдатель запущен после stop()")
        check(bool(resumed.running), "новый наблюдатель работает")
        resumed.stop(timeout=10.0)
        check(not resumed.running, "новый наблюдатель остановлен")

        # 8. Блокировка по сроку действия ---------------------------------- #
        print("\n-- 8. блокировка по сроку действия --")
        import expiry as expiry_module

        original_should_block = expiry_module.should_block
        state = {"blocked": False}
        expiry_module.should_block = lambda _rollback, _saved: state["blocked"]
        try:
            check(
                inbox_module.expiry_block_reason() == "",
                "срок действует — блокировки нет",
            )
            auto = inbox_module.InboxWatcher(
                config=config, azs_number=AZS, on_log=print, settings=settings
            )
            check(bool(auto.start()), "watcher запущен до истечения срока")
            state["blocked"] = True
            check(
                inbox_module.expiry_block_reason() != "",
                "причина блокировки возвращается",
            )
            check(
                wait_for(lambda: not auto.running, timeout=30),
                "работающий watcher сам останавливается при истечении срока",
            )
            check(
                "наблюдение остановлено — истёк срок действия"
                in log_tail(),
                "в логе строка об остановке по сроку",
            )
            blocked = inbox_module.InboxWatcher(
                config=config, azs_number=AZS, on_log=print, settings=settings
            )
            check(
                not blocked.start(),
                "watcher не запускается при истёкшем сроке",
            )
            check(not blocked.running, "watcher не работает при истёкшем сроке")
        finally:
            expiry_module.should_block = original_should_block
    finally:
        watcher.stop(timeout=30.0)
        check(not watcher.running, "watcher остановлен")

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
