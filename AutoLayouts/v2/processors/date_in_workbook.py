"""Detect which layout workbooks belong to the reference day."""

from __future__ import annotations

from pathlib import Path

import openpyxl

from AutoLayouts.v2.utils.dates import normalize_date


def find_today_layout_files(
    file_paths: list[str | Path],
    today_date: str,
) -> list[Path]:
    """
    Keep only workbooks whose date cell matches ``today_date`` (dd-mm-YYYY).

    The date is read from the first sheet, cells H2:J6 (same quadrant as legacy).
    """
    today_normalized = normalize_date(today_date) or today_date
    today_files: list[Path] = []

    for file_path in file_paths:
        workbook = openpyxl.load_workbook(file_path, data_only=True)
        try:
            sheet = workbook[workbook.sheetnames[0]]
            found_date = _find_date_in_quadrant(sheet)
            if found_date == today_normalized:
                today_files.append(Path(file_path))
        finally:
            workbook.close()

    return today_files


def _find_date_in_quadrant(
    sheet,
    start_row: int = 2,
    end_row: int = 6,
    start_col: int = 8,
    end_col: int = 10,
) -> str | None:
    for row in range(start_row, end_row + 1):
        for col in range(start_col, end_col + 1):
            found_date = normalize_date(sheet.cell(row=row, column=col).value)
            if found_date:
                return found_date
    return None
