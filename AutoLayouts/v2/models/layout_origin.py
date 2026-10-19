"""Layout origin (sede) detection from file names."""

from __future__ import annotations

from enum import Enum
from pathlib import Path


class LayoutOrigin(str, Enum):
    AJUSCO = "ajusco"
    COYOACAN = "coyoacan"


def detect_layout_origin(file_path: str | Path) -> LayoutOrigin | None:
    """
    Classify a layout file by its file name.

    Ajusco files start with ``LAYOUT_NACIONAL_``.
    Coyoacan files contain ``NACIONAL`` but do not use that Ajusco prefix.
    """
    file_name = Path(file_path).name.upper()

    if file_name.startswith("LAYOUT_NACIONAL_"):
        return LayoutOrigin.AJUSCO

    if "NACIONAL" in file_name:
        return LayoutOrigin.COYOACAN

    return None


def validate_today_origins(file_paths: list[str | Path]) -> dict[str, bool]:
    """Return whether today's file list includes Ajusco and Coyoacan."""
    origins = {
        LayoutOrigin.AJUSCO.value: False,
        LayoutOrigin.COYOACAN.value: False,
    }

    for file_path in file_paths:
        origin = detect_layout_origin(file_path)
        if origin is not None:
            origins[origin.value] = True

    return origins
