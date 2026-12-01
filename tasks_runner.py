"""Оркестрация полного цикла вкладки «Задания» без tkinter.

Модуль выполняет тот же цикл, что и кнопки «Сканировать»/«Копировать»:

1. чтение xlsx со списком заправок (:mod:`xlsx_reader`);
2. обработка строк по текущей АЗС и поиск файлов через
   :class:`copier.JobRunner` (внутри — :mod:`video_finder`);
3. копирование найденных файлов (:mod:`copier`);
4. запись CSV-отчётов (:func:`copier.write_reports`).

Результат возвращается в виде :class:`RunSummary`, отмена поддерживается через
:class:`threading.Event`.

Модуль НЕ импортирует tkinter, поэтому пригоден для вызова из фонового
(трей) режима без создания окна.
"""

from __future__ import annotations

import logging
import threading
from dataclasses import dataclass, field, replace
from pathlib import Path
from typing import Callable, List, Optional

from config import AppConfig
from copier import (
    STATUS_ERROR,
    STATUS_SKIPPED_OTHER_AZS,
    JobRunner,
    RowResult,
    write_reports,
)
from xlsx_reader import XlsxError, read_rows

LOGGER = logging.getLogger(__name__)

#: Итоговый статус прогона (не путать со статусами отдельных строк).
STATUS_OK = "ok"
STATUS_PARTIAL = "partial"
STATUS_ERROR = "error"


@dataclass
class RunSummary:
    """Структурированный результат прогона.

    Общая структура для вкладок «Задания» (:mod:`tasks_runner`) и
    «Ручное копирование» (:mod:`manual_runner`).
    """

    total_rows: int = 0
    copied: int = 0
    already_exists: int = 0
    size_mismatch_overwritten: int = 0
    not_found: int = 0
    errors: int = 0
    skipped_other_azs: int = 0
    report_csv_path: Optional[Path] = None
    summary_csv_path: Optional[Path] = None
    status: str = STATUS_OK
    error_message: str = ""
    #: Дополнительные поля для GUI (не входят в обязательный контракт).
    found: int = 0
    stopped: bool = False
    scan_only: bool = False
    results: List[object] = field(default_factory=list)


def run_tasks(
    xlsx_path: Path,
    config: AppConfig,
    azs_number: int,
    scan_only: bool = False,
    stop_event: Optional[threading.Event] = None,
    on_log: Optional[Callable[[str], None]] = None,
    on_row: Optional[Callable[[RowResult], None]] = None,
    on_progress: Optional[Callable[[int, int], None]] = None,
    output_root_override: Optional[Path] = None,
) -> RunSummary:
    """Выполнить полный цикл «Сканировать»/«Копировать» по файлу xlsx.

    :param xlsx_path: путь к xlsx со списком заправок
    :param config: текущие настройки приложения
    :param azs_number: номер текущей АЗС
    :param scan_only: только поиск файлов без копирования
    :param stop_event: объект с методом ``is_set()`` для отмены
    :param on_log: колбэк для человекочитаемых сообщений лога
    :param on_row: колбэк после каждой строки (получает :class:`RowResult`)
    :param on_progress: колбэк ``(обработано, всего)`` по строкам
    :param output_root_override: необязательный каталог результата; если задан,
        используется вместо вычисленного ``azs.output_root`` (inbox-режим).
        ``None`` — поведение по умолчанию не меняется.
    :return: :class:`RunSummary` с итогами и путями отчётов
    """
    summary = RunSummary(scan_only=scan_only)

    def log(message: str) -> None:
        LOGGER.info(message)
        if on_log is not None:
            on_log(message)

    azs = config.find_azs(azs_number)
    if azs is None:
        message = f"В azs.ini нет секции [AZS_{azs_number}]."
        LOGGER.error("Задания: %s", message)
        summary.status = STATUS_ERROR
        summary.error_message = message
        return summary

    # Подмена каталога результата (inbox: подкаталог на каждый входящий файл).
    # Логика вычисления output_root по умолчанию не меняется — только итог.
    if output_root_override is not None:
        azs = replace(azs, output_root=Path(output_root_override))

    try:
        rows = read_rows(Path(xlsx_path))
    except XlsxError as exc:
        LOGGER.error("Не удалось прочитать xlsx: %s", exc)
        summary.status = STATUS_ERROR
        summary.error_message = str(exc)
        return summary

    summary.total_rows = len(rows)
    mode_text = "Сканирование" if scan_only else "Копирование"
    log(
        f"{mode_text}: АЗС {azs.number}, строк {len(rows)}, "
        f"output_root={azs.output_root}, интервал {config.general.interval_text}"
    )

    runner = JobRunner(config, azs)
    results = runner.run(
        rows,
        scan_only=scan_only,
        stop_event=stop_event,
        on_row=on_row,
        on_progress=on_progress,
    )
    summary.results = list(results)

    summary.copied = sum(item.copied for item in results)
    summary.already_exists = sum(item.already_exists for item in results)
    summary.size_mismatch_overwritten = sum(item.overwritten for item in results)
    summary.not_found = sum(item.not_found for item in results)
    summary.found = sum(item.found_video + item.found_audio for item in results)
    summary.errors = sum(1 for item in results if item.status == STATUS_ERROR)
    summary.skipped_other_azs = sum(
        1 for item in results if item.status == STATUS_SKIPPED_OTHER_AZS
    )
    summary.stopped = bool(
        stop_event is not None and getattr(stop_event, "is_set", lambda: False)()
    )

    records_path, summary_path = write_reports(azs.output_root, results)
    summary.report_csv_path = records_path
    summary.summary_csv_path = summary_path

    if summary.errors or summary.stopped:
        summary.status = STATUS_PARTIAL
    else:
        summary.status = STATUS_OK
    return summary
