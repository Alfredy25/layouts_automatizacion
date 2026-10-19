"""Schema for the daily JSON state file (download + concentrado only)."""

from __future__ import annotations

from dataclasses import asdict, dataclass, field
from pathlib import Path


@dataclass
class DailyState:
    """
    Tracks incremental progress for one calendar day.

    Directorio nacional is intentionally excluded: recipients live in a
    database outside this automation.
    """

    fecha: str
    descarga_completa: bool = False
    archivos_descargados: list[str] = field(default_factory=list)
    archivos_procesados_concentrado: list[str] = field(default_factory=list)

    def to_dict(self) -> dict:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: dict) -> DailyState:
        """Load state; migrate legacy ``archivos_procesados_trimestre`` key."""
        processed = data.get("archivos_procesados_concentrado")
        if processed is None:
            processed = data.get("archivos_procesados_trimestre", [])

        return cls(
            fecha=data["fecha"],
            descarga_completa=bool(data.get("descarga_completa", False)),
            archivos_descargados=list(data.get("archivos_descargados", [])),
            archivos_procesados_concentrado=list(processed),
        )

    def mark_download_complete(self) -> None:
        self.descarga_completa = True

    def add_downloaded_files(self, file_paths: list[str]) -> int:
        """Append new downloads by file name; return how many were added."""
        existing_names = {
            _file_name(path) for path in self.archivos_descargados
        }
        added = 0

        for path in file_paths:
            if _file_name(path) in existing_names:
                continue
            self.archivos_descargados.append(path)
            existing_names.add(_file_name(path))
            added += 1

        return added

    def add_processed_concentrado_files(self, file_paths: list[str]) -> None:
        for path in file_paths:
            if path not in self.archivos_procesados_concentrado:
                self.archivos_procesados_concentrado.append(path)

    def are_all_today_files_already_processed(
        self,
        today_file_paths: list[str]
    ) -> bool:

        if not today_file_paths:
            return False

        processed_paths = set(self.archivos_procesados_concentrado)
        return all(
            today_path in processed_paths 
            for today_path in today_file_paths
        )


def _file_name(path: str) -> str:
    return Path(path).name
