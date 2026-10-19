"""Excel side effects for concentrado anual (xlwings + macros)."""

from __future__ import annotations

from pathlib import Path

import pandas as pd
import xlwings as xw

from AutoLayouts.v2.config.settings import Settings
from AutoLayouts.v2.exceptions.automation_errors import (
    ConcentradoSheetNotFoundError,
    EmptyConcentradoDataError,
)
from AutoLayouts.v2.utils.dates import concentrado_sheet_name_for


class ExcelService:
    """Writes cleaned layout rows into the monthly sheet of concentrado anual."""

    def __init__(self, app_settings: Settings) -> None:
        self._settings = app_settings

    def append_rows_to_concentrado(self, dataframe: pd.DataFrame) -> bool:
        """
        Append DataFrame rows to today's month sheet.

        Returns True when rows were written and the workbook was saved.
        """
        if dataframe.empty:
            raise EmptyConcentradoDataError()

        for index, column_name in enumerate(dataframe.columns):
            print(f"Column: {index}, {column_name}")

        sheet_name = concentrado_sheet_name_for(self._settings.reference_date)
        print(f"Target concentrado sheet: {sheet_name}")

        workbook_path = self._settings.concentrado_anual_path
        return self._write_dataframe_to_sheet(dataframe, workbook_path, sheet_name)

    def _write_dataframe_to_sheet(
        self,
        dataframe: pd.DataFrame,
        workbook_path: Path,
        sheet_name: str,
    ) -> bool:
        app = None
        workbook = None

        try:
            app = xw.App(visible=True)
            workbook = app.books.open(str(workbook_path))
            app.api.EnableEvents = False

            sheet_names = [sheet.name.strip().upper() for sheet in workbook.sheets]

            if sheet_name not in sheet_names:
                raise ConcentradoSheetNotFoundError(sheet_name, workbook_path)

            sheet = workbook.sheets[sheet_name]
            print(f"Rows to export: {len(dataframe)}")

            header_row = self._settings.concentrado_header_row
            header_range = sheet.range(f"A{header_row}").expand("right")
            headers = [header for header in header_range.value if header]
            print(f"Headers found: {headers}")

            # Active filters can hide rows and make last_row point to the wrong place.
            self._clear_autofilter_if_active(sheet)

            last_row = sheet.range(
                "AD" + str(sheet.cells.last_cell.row)
            ).end("up").row
            print(f"Last table row: {last_row}")

            for row_offset, row_data in enumerate(
                dataframe.to_dict(orient="records"),
                start=last_row + 1,
            ):
                self._write_row(sheet, headers, row_offset, row_data)

            workbook.save()
            print(f"Data saved to concentrado: {workbook_path}")
            return True
        finally:
            if app is not None:
                try:
                    app.api.EnableEvents = True
                except Exception:
                    pass
            if workbook is not None:
                workbook.close()
            if app is not None:
                app.quit()

    @staticmethod
    def _clear_autofilter_if_active(sheet) -> None:
        """
        Turn off AutoFilter when present (same idea as Ctrl+Shift+L).

        Only acts if the sheet already has a filter; otherwise leaves it alone.
        """
        if sheet.api.AutoFilterMode:
            sheet.api.AutoFilterMode = False
            print("AutoFilter cleared on sheet before locating last row.")

    @staticmethod
    def _write_row(
        sheet,
        headers: list,
        row_index: int,
        row_data: dict,
    ) -> None:
        for column_name, value in row_data.items():
            if column_name == "C.P.":
                continue

            try:
                column_index = headers.index(column_name) + 1
            except ValueError:
                print(f'Column "{column_name}" not in Excel headers. Skipped.')
                continue

            if value is None:
                continue
            if isinstance(value, float) and pd.isna(value):
                continue
            if isinstance(value, str) and value.strip() == "":
                continue

            sheet.cells(row_index, column_index).value = value
