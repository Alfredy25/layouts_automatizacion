"""Central configuration for the layout automation pipeline (v2)."""

from __future__ import annotations

import os
from datetime import date
from pathlib import Path
from dotenv import load_dotenv

load_dotenv()


class Settings:
    """
    Holds paths, Outlook account, and workbook metadata used across the daily flow.

    Values mirror the legacy ``Guardar_Archivos.py`` defaults. Override roots or
    dates with environment variables without changing business logic.
    """

    _ONEDRIVE_FOLDER = "OneDrive - FGC"
    _AUTOFILLING_FOLDER = "Archivos de Stefano Mendoza - AutoFilling"
    _CONCENTRADO_FOLDER = "Archivos de Stefano Mendoza - Concentrado"
    _CONCENTRADO_TEST_FOLDER = "Documentos\\AHH_SIS_DOCUMENT´S\\PAD\\Carpeta prueba Macros"

    def __init__(self) -> None:
        self.campaign_year = int(
            os.getenv("AUTOLAYOUTS_CAMPAIGN_YEAR", "2026")
        )
        self.outlook_account = os.getenv(
            "AUTOLAYOUTS_OUTLOOK_ACCOUNT",
            "layouts@feuh.com.mx",
        )
        self.outlook_inbox_folder = os.getenv(
            "AUTOLAYOUTS_OUTLOOK_INBOX",
            "Inbox",
        )
        self.state_directory = Path(
            os.getenv("AUTOLAYOUTS_STATE_DIR", r"C:\ArchivosTemporales")
        )
        self.directorio_workbook_name = os.getenv(
            "AUTOLAYOUTS_DIRECTORIO_FILE",
            "Directorio_Nacional_2025.xlsx",
        )
        self.concentrado_workbook_name = os.getenv(
            "AUTOLAYOUTS_CONCENTRADO_FILE",
            "CONCENTRADO ANUAL MENSAJERIA ASF 2026.xlsm",
        )
        self.email_subject_coyoacan_prefix = "Coyoacan - "
        self.email_subject_ajusco_prefix = "Ajusco - "
        self.directorio_sheet_name = "Directorio"
        self.directorio_table_name = "Directorio"
        self.directorio_pandas_header_row = 1
        self.directorio_xlwings_header_row = 2
        self.concentrado_header_row = 4
        self.coyoacan_consolidated_sheet = "consolidado_Coyoacan"
        self.ajusco_consolidated_sheet = "consolidado_Ajusco"
        self.coyoacan_consolidated_filename = "Consolidado_Coyoacan.xlsx"
        self.ajusco_consolidated_filename = "Consolidado_Layouts_Ajusco.xlsx"

    @property
    def reference_date(self) -> date:
        """Production uses today; set AUTOLAYOUTS_REFERENCE_DATE=YYYY-MM-DD for replay."""
        override = os.getenv("AUTOLAYOUTS_REFERENCE_DATE")
        if override:
            return date.fromisoformat(override)
        return date.today()

    @property
    def today_json_date(self) -> str:
        """State JSON filename and ``fecha`` field (dd-mm-YYYY)."""
        return self.reference_date.strftime("%d-%m-%Y")

    @property
    def today_layout_search_date(self) -> str:
        """Match layout file dates inside workbooks (dd-mm-YYYY)."""
        return self.reference_date.strftime("%d-%m-%Y")

    @property
    def today_email_subject_date(self) -> str:
        """Outlook subject suffix (dd/mm/YYYY)."""
        return self.reference_date.strftime("%d/%m/%Y")

    def email_subject_for_coyoacan(self, formatted_date: str | None = None) -> str:
        date_part = formatted_date or self.today_email_subject_date
        return f"{self.email_subject_coyoacan_prefix}{date_part}"

    def email_subject_for_ajusco(self, formatted_date: str | None = None) -> str:
        date_part = formatted_date or self.today_email_subject_date
        return f"{self.email_subject_ajusco_prefix}{date_part}"

    @property
    def autofilling_root(self) -> Path:
        default = (
            Path.home()
            / self._ONEDRIVE_FOLDER
            / self._AUTOFILLING_FOLDER
        )
        return self._path_from_env("AUTOLAYOUTS_AUTOFILLING_ROOT", default)

    @property
    def concentrado_root(self) -> Path:
        default = (
            Path.home()
            / self._ONEDRIVE_FOLDER
            / self._CONCENTRADO_TEST_FOLDER    # self._CONCENTRADO_FOLDER
        )
        return self._path_from_env("AUTOLAYOUTS_CONCENTRADO_ROOT", default)

    @property
    def layouts_nacional_root(self) -> Path:
        return self.autofilling_root / "LayoutsNacional" / str(self.campaign_year)

    @property
    def coyoacan_download_dir(self) -> Path:
        return self.layouts_nacional_root / "COYOACAN"

    @property
    def ajusco_download_dir(self) -> Path:
        return self.layouts_nacional_root / "AJUSCO"

    @property
    def coyoacan_consolidated_path(self) -> Path:
        return (
            self.layouts_nacional_root
            / "Coyoacan_layouts_concat"
            / self.coyoacan_consolidated_filename
        )

    @property
    def ajusco_consolidated_path(self) -> Path:
        return (
            self.layouts_nacional_root
            / "Ajusco_layouts_concat"
            / self.ajusco_consolidated_filename
        )

    @property
    def directorio_nacional_path(self) -> Path:
        return self.autofilling_root / self.directorio_workbook_name

    @property
    def concentrado_anual_path(self) -> Path:
        return self.concentrado_root / self.concentrado_workbook_name

    @property
    def daily_state_path(self) -> Path:
        return self.state_directory / f"estado_{self.today_json_date}.json"

    @staticmethod
    def _path_from_env(env_name: str, default: Path) -> Path:
        override = os.getenv(env_name)
        if not override:
            return default
        return Path(override).expanduser().resolve()


settings = Settings()
