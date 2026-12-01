"""Оркестрация вкладки «Ручное копирование» без tkinter.

Модуль выполняет ту же логику, что и кнопки «Найти все»/«Копировать все»:

1. приём готового списка строк :class:`manual_xlsx.ManualRow` (или чтение из
   xlsx ручного формата через :func:`run_manual_xlsx`);
2. поиск файлов по каждому ТРК строки (:func:`copier.find_files_for_cameras`);
3. копирование найденных файлов (:func:`copier.copy_found_files`);
4. запись отчёта ``manual_*.csv``.

Логика поиска/копирования НЕ дублируется — используются общие функции
:mod:`copier` (те же, что и на вкладке «Задания»). Результат возвращается в
виде :class:`tasks_runner.RunSummary`, отмена поддерживается через
:class:`threading.Event`.

Модуль НЕ импортирует tkinter и пригоден для вызова в фоновом режиме.
"""

from __future__ import annotations

import csv
import logging
import threading
from dataclasses import replace
from datetime import datetime
from pathlib import Path
from typing import Callable, Dict, List, Optional, Sequence

import drives
from config import AppConfig
from copier import (
    STATUS_ALREADY_EXISTS,
    STATUS_COPIED,
    STATUS_ERROR,
    STATUS_SIZE_MISMATCH,
    CopyRecord,
    copy_found_files,
    destination_for,
    find_files_for_cameras,
)
from manual_xlsx import ManualRow, read_manual_xlsx
from tasks_runner import (
    STATUS_ERROR as RUN_STATUS_ERROR,
    STATUS_OK as RUN_STATUS_OK,
    STATUS_PARTIAL as RUN_STATUS_PARTIAL,
    RunSummary,
)
from video_finder import FoundFile
from xlsx_reader import XlsxError

LOGGER = logging.getLogger(__name__)

#: Служебный статус «найдено, но не скопировано» (только для этой вкладки).
STATUS_WILL_COPY = "will_copy"
WILL_COPY_LABEL = "будет скопировано"

#: Колонки CSV-отчёта ручного копирования.
MANUAL_REPORT_COLUMNS = ["row_index", "kind", "camera", "src", "dst", "status", "error"]


def format_minutes(value: float) -> str:
    """Число минут без лишних нулей: ``5.0`` -> «5», ``7.50`` -> «7.5»."""
    if float(value).is_integer():
        return str(int(value))
    return f"{value:.2f}".rstrip("0").rstrip(".")


def write_manual_report(
    output_root: Path, records: Sequence[CopyRecord]
) -> Optional[Path]:
    """Записать отчёт ``manual_YYYYMMDD_HHMMSS.csv`` в ``output_root``."""
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    path = Path(output_root) / f"manual_{stamp}.csv"
    try:
        Path(output_root).mkdir(parents=True, exist_ok=True)
        with path.open("w", encoding="utf-8-sig", newline="") as handle:
            writer = csv.writer(handle, delimiter=";")
            writer.writerow(MANUAL_REPORT_COLUMNS)
            for record in records:
                writer.writerow(
                    [
                        record.row_index,
                        record.kind,
                        record.camera,
                        "" if record.src is None else str(record.src),
                        "" if record.dst is None else str(record.dst),
                        record.status,
                        record.error,
                    ]
                )
    except OSError as exc:
        LOGGER.error(
            "Ручное копирование: не удалось записать отчёт %s: %s", path, exc
        )
        return None
    LOGGER.info("Ручное копирование: отчёт %s", path)
    return path


def run_manual_xlsx(
    xlsx_path: Path,
    config: AppConfig,
    azs_number: int,
    **kwargs: object,
) -> RunSummary:
    """Прочитать xlsx ручного формата и выполнить поиск/копирование.

    Обёртка над :func:`run_manual` для случая, когда строки берутся из файла.
    Параметры ``kwargs`` (``scan_only``, ``stop_event``, колбэки) передаются в
    :func:`run_manual` без изменений.
    """
    try:
        rows = read_manual_xlsx(Path(xlsx_path))
    except XlsxError as exc:
        LOGGER.error("Ручное копирование: не удалось прочитать xlsx: %s", exc)
        summary = RunSummary(scan_only=bool(kwargs.get("scan_only", False)))
        summary.status = RUN_STATUS_ERROR
        summary.error_message = str(exc)
        return summary
    return run_manual(rows, config, azs_number, **kwargs)  # type: ignore[arg-type]


def run_manual(
    rows: Sequence[ManualRow],
    config: AppConfig,
    azs_number: int,
    scan_only: bool = False,
    stop_event: Optional[threading.Event] = None,
    on_log: Optional[Callable[[str], None]] = None,
    on_record: Optional[Callable[[CopyRecord, str], None]] = None,
    on_row_status: Optional[Callable[[int, str], None]] = None,
    on_progress: Optional[Callable[[int, int], None]] = None,
    output_root_override: Optional[Path] = None,
) -> RunSummary:
    """Выполнить поиск/копирование по готовому списку ручных строк.

    :param rows: строки ручной таблицы
    :param config: текущие настройки приложения
    :param azs_number: номер текущей АЗС
    :param scan_only: только поиск файлов без копирования («Найти все»)
    :param stop_event: объект с методом ``is_set()`` для отмены
    :param on_log: колбэк для человекочитаемых сообщений лога
    :param on_record: колбэк ``(record, mtime_text)`` после каждой записи
    :param on_row_status: колбэк ``(номер_строки, текст_статуса)``
    :param on_progress: колбэк ``(обработано_ячеек, всего_ячеек)``
    :param output_root_override: необязательный каталог результата; если задан,
        используется вместо вычисленного ``azs.output_root`` (inbox-режим).
        ``None`` — поведение по умолчанию не меняется.
    :return: :class:`RunSummary` с итогами и путём к отчёту
    """

    def log(message: str) -> None:
        LOGGER.info(message)
        if on_log is not None:
            on_log(message)

    summary = RunSummary(scan_only=scan_only)

    azs = config.find_azs(azs_number)
    if azs is None:
        message = f"В azs.ini нет секции [AZS_{azs_number}]."
        LOGGER.error("Ручное копирование: %s", message)
        summary.status = RUN_STATUS_ERROR
        summary.error_message = message
        return summary

    # Подмена каталога результата (inbox: подкаталог на каждый входящий файл).
    # Логика вычисления output_root по умолчанию не меняется — только итог.
    if output_root_override is not None:
        azs = replace(azs, output_root=Path(output_root_override))

    rows = list(rows)
    summary.total_rows = len(rows)

    # Сдвиг часов берётся из settings.ini (редактируется на вкладке «Настройки»).
    drift = float(getattr(config.finder, "clock_drift_minutes", 0.0) or 0.0)
    finder_cfg = replace(config.finder, clock_drift_minutes=drift)

    def stopped() -> bool:
        return stop_event is not None and bool(
            getattr(stop_event, "is_set", lambda: False)()
        )

    def resolved_trks(row: ManualRow) -> List[int]:
        """ТРК строки; пустой список = все ТРК текущей АЗС."""
        return row.trks or sorted(azs.trk_map.keys())

    def emit_record(record: CopyRecord, mtime_text: str) -> None:
        if on_record is not None:
            on_record(record, mtime_text)

    def emit_row_status(position: int, text: str) -> None:
        if on_row_status is not None:
            on_row_status(position, text)

    def emit_progress(done: int, total: int) -> None:
        if on_progress is not None:
            on_progress(done, total)

    log(
        "manual: run() entered, rows=%s, scan_only=%s" % (len(rows), scan_only)
    )

    video_roots = drives.resolve_video_roots(config, azs)
    include_audio = config.general.include_audio
    done_cells = 0
    total_cells = max(1, sum(len(resolved_trks(row)) for row in rows))
    total_found = 0
    total_copied = 0
    total_already = 0
    total_overwritten = 0
    total_errors = 0
    skipped_other = 0
    all_records: List[CopyRecord] = []

    for position, row in enumerate(rows, start=1):
        if stopped():
            for rest in range(position, len(rows) + 1):
                emit_row_status(rest, "пропущено")
            break

        if row.error:
            emit_row_status(position, f"ошибка: {row.error}")
            done_cells += max(1, len(resolved_trks(row)))
            emit_progress(done_cells, total_cells)
            continue

        if row.azscode is not None and row.azscode != azs.number:
            skipped_other += 1
            emit_row_status(position, "пропущено (другая АЗС)")
            done_cells += max(1, len(resolved_trks(row)))
            emit_progress(done_cells, total_cells)
            continue

        row_found = 0
        row_records: List[CopyRecord] = []

        for trk in resolved_trks(row):
            if stopped():
                break
            cameras = azs.cameras_for_trk(trk)
            if not cameras:
                continue

            files: List[FoundFile] = list(
                find_files_for_cameras(
                    azs=azs,
                    cameras=cameras,
                    start=row.start,
                    end=row.end,
                    finder_cfg=finder_cfg,
                    video_roots=video_roots,
                    include_audio=include_audio,
                )
            )
            row_found += len(files)
            total_found += len(files)

            if files and scan_only:
                for item in files:
                    record = CopyRecord(
                        row_index=position,
                        azs=azs.number,
                        docdate=row.start,
                        trk=trk,
                        camera=item.camera,
                        kind=item.kind,
                        src=item.src,
                        dst=destination_for(
                            item.src, item.video_root, azs.output_root
                        ),
                        status=STATUS_WILL_COPY,
                    )
                    row_records.append(record)
                    all_records.append(record)
                    emit_record(record, item.mtime_text)
            elif files:
                mtime_by_src = {
                    str(item.src).lower(): item.mtime_text for item in files
                }

                def on_file(
                    record: CopyRecord,
                    mapping: Dict[str, str] = mtime_by_src,
                ) -> None:
                    key = str(record.src).lower() if record.src else ""
                    emit_record(record, mapping.get(key, "—"))

                copied = copy_found_files(
                    files=files,
                    azs=azs,
                    general_cfg=config.general,
                    stop_event=stop_event,
                    on_file=on_file,
                    row_index=position,
                    trk=trk,
                    docdate=row.start,
                )
                row_records.extend(copied)
                all_records.extend(copied)

            done_cells += 1
            emit_progress(done_cells, total_cells)

        if scan_only:
            status_text = f"найдено {row_found}" if row_found else "пропущено"
        else:
            copied_n = sum(
                1 for rec in row_records if rec.status == STATUS_COPIED
            )
            overwritten_n = sum(
                1 for rec in row_records if rec.status == STATUS_SIZE_MISMATCH
            )
            already_n = sum(
                1 for rec in row_records if rec.status == STATUS_ALREADY_EXISTS
            )
            errors_n = sum(1 for rec in row_records if rec.status == STATUS_ERROR)
            total_copied += copied_n
            total_overwritten += overwritten_n
            total_already += already_n
            total_errors += errors_n
            if errors_n:
                status_text = "ошибка"
            elif copied_n or overwritten_n or already_n:
                status_text = f"скопировано {copied_n + overwritten_n + already_n}"
            else:
                status_text = "пропущено"
        emit_row_status(position, status_text)

    report_path: Optional[Path] = None
    if all_records:
        report_path = write_manual_report(azs.output_root, all_records)

    log(
        "manual: run() finished, found=%s, copied=%s, errors=%s"
        % (total_found, total_copied, total_errors)
    )

    summary.copied = total_copied
    summary.already_exists = total_already
    summary.size_mismatch_overwritten = total_overwritten
    summary.errors = total_errors
    summary.not_found = 0
    summary.skipped_other_azs = skipped_other
    summary.found = total_found
    summary.stopped = stopped()
    summary.report_csv_path = report_path
    summary.summary_csv_path = None
    summary.results = list(all_records)

    if summary.errors or summary.stopped:
        summary.status = RUN_STATUS_PARTIAL
    else:
        summary.status = RUN_STATUS_OK
    return summary
