"""Date helpers shared across layout date detection and sheet naming."""

from __future__ import annotations

import re
from datetime import date, datetime


_MONTH_NAMES_ES = {
    "January": "ENERO",
    "February": "FEBRERO",
    "March": "MARZO",
    "April": "ABRIL",
    "May": "MAYO",
    "June": "JUNIO",
    "July": "JULIO",
    "August": "AGOSTO",
    "September": "SEPTIEMBRE",
    "October": "OCTUBRE",
    "November": "NOVIEMBRE",
    "December": "DICIEMBRE",
}


def normalize_date(value: object) -> str | None:
    """
    Return dd-mm-YYYY for comparisons with the daily layout search date.

    Accepts datetime/date or text that contains a dd/mm/yyyy or dd-mm-yyyy
    fragment (e.g. ``FECHA 24/09/2026``). Returns None only for empty values.
    """
    if value is None:
        return None

    if isinstance(value, datetime):
        return value.strftime("%d-%m-%Y")

    if isinstance(value, date):
        return value.strftime("%d-%m-%Y")

    if isinstance(value, str):
        text = value.strip()
        if not text:
            return None
        # Searches for a date format in dd-mm-yyyy or dd/mm/yyyy
        match = re.search(r"\d{1,2}[-/]\d{1,2}[-/]\d{4}", text)
        if match:
            fragment = match.group(0).replace("/", "-")
            day, month, year = fragment.split("-")
            return format_as_dd_mm_yyyy(day, month, year)

    return None


def format_as_dd_mm_yyyy(
    day: str | int,
    month: str | int,
    year: str | int,
) -> str:
    """
    Build ``dd-mm-YYYY`` with a leading zero on day and month when needed.

    Example: ``5, 3, 2026`` → ``05-03-2026``.
    """
    return f"{int(day):02d}-{int(month):02d}-{year}"


def concentrado_sheet_name_for(reference_date: date) -> str:
    """Build sheet name like ``OCTUBRE 2026`` for the concentrado workbook."""
    month_en = reference_date.strftime("%B")
    year = reference_date.strftime("%Y")
    return f"{_MONTH_NAMES_ES[month_en]} {year}"
