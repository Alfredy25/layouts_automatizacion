"""File-system access for layout workbooks under sede folders."""

from __future__ import annotations

from pathlib import Path

from AutoLayouts.v2.config.settings import Settings


def list_downloaded_layout_files(app_settings: Settings) -> list[Path]:
    """
    List ``.xlsx`` files already saved in Ajusco and Coyoacan folders.

    Used when the daily state has no downloads yet but files exist on disk
    (for example after a previous run that did not persist state).
    """
    folders = [
        app_settings.ajusco_download_dir,
        app_settings.coyoacan_download_dir,
    ]
    files: list[Path] = []

    for folder in folders:
        if not folder.exists():
            continue
        files.extend(sorted(folder.glob("*.xlsx")))

    return files
