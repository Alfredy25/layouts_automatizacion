"""
Step 2: export today's layout rows into concentrado anual.

Order matters for operations: Ajusco first, then Coyoacan (same as legacy).
Directorio nacional is out of scope for v2.
"""

from __future__ import annotations

from pathlib import Path

from AutoLayouts.v2.config.settings import Settings, settings
from AutoLayouts.v2.models.daily_state import DailyState
from AutoLayouts.v2.models.layout_origin import (
    LayoutOrigin,
    detect_layout_origin,
    validate_today_origins,
)
from AutoLayouts.v2.processors.date_in_workbook import find_today_layout_files
from AutoLayouts.v2.processors.trim_transform import build_concentrado_dataframe
from AutoLayouts.v2.repositories.layout_files import list_downloaded_layout_files
from AutoLayouts.v2.services.excel_service import ExcelService
from AutoLayouts.v2.services.state_manager import StateManager


def run_export_concentrado_step(
    app_settings: Settings | None = None,
    state: DailyState | None = None,
) -> DailyState:
    """
    Find today's layouts and append them to concentrado anual.

    Uses daily state so re-runs only process files not yet exported.
    """
    active_settings = app_settings or settings
    state_manager = StateManager(active_settings)
    excel_service = ExcelService(active_settings)

    active_state = state or state_manager.ensure_today_state()
    candidate_files = _resolve_candidate_files(
        active_settings,
        active_state,
        state_manager,
    )

    today_files = find_today_layout_files(
        candidate_files,
        active_settings.today_layout_search_date,
    )
    today_file_strings = [str(path) for path in today_files]

    print(f"Today layout files found: {len(today_files)}")
    for path in today_files:
        print(f"  - {path}")

    _update_download_complete_flag(
        active_state,
        today_files,
        state_manager,
    )

    if active_state.are_all_today_files_already_processed(today_file_strings):
        print("Concentrado export already completed for today's files.")
        return active_state

    pending_ajusco = _pending_files_for_origin(
        today_files,
        LayoutOrigin.AJUSCO,
        active_state,
    )
    pending_coyoacan = _pending_files_for_origin(
        today_files,
        LayoutOrigin.COYOACAN,
        active_state,
    )

    if pending_ajusco:
        print("Exporting Ajusco layouts to concentrado anual...")
        _export_files_to_concentrado(
            pending_ajusco,
            excel_service,
            active_state,
            state_manager,
        )

    ajusco_already_processed = _has_processed_origin(
        active_state,
        LayoutOrigin.AJUSCO,
    )

    if pending_coyoacan and ajusco_already_processed:
        print("Exporting Coyoacan layouts to concentrado anual...")
        _export_files_to_concentrado(
            pending_coyoacan,
            excel_service,
            active_state,
            state_manager,
        )
    elif pending_coyoacan and not ajusco_already_processed:
        print("Waiting for Ajusco before exporting Coyoacan.")

    return active_state


def _resolve_candidate_files(
    app_settings: Settings,
    state: DailyState,
    state_manager: StateManager,
) -> list[str | Path]:
    if state.archivos_descargados:
        return list(state.archivos_descargados)

    disk_files = list_downloaded_layout_files(app_settings)
    print(
        "State has no downloaded files; scanning sede folders instead "
        f"({len(disk_files)} found)."
    )
    if disk_files:
        state.add_downloaded_files([str(path) for path in disk_files])
        state_manager.save(state)
    return disk_files


def _update_download_complete_flag(
    state: DailyState,
    today_files: list[Path],
    state_manager: StateManager,
) -> None:
    origins = validate_today_origins(today_files)

    if origins[LayoutOrigin.AJUSCO.value] and origins[LayoutOrigin.COYOACAN.value]:
        if not state.descarga_completa:
            state.mark_download_complete()
            state_manager.save(state)
        print("Both expected sede layouts for today are present.")
    else:
        print(
            "Missing expected sede layouts. "
            f"Ajusco: {origins[LayoutOrigin.AJUSCO.value]} | "
            f"Coyoacan: {origins[LayoutOrigin.COYOACAN.value]}"
        )


def _pending_files_for_origin(
    today_files: list[Path],
    origin: LayoutOrigin,
    state: DailyState,
) -> list[Path]:
    processed = set(state.archivos_procesados_concentrado)
    pending: list[Path] = []

    for file_path in today_files:
        if detect_layout_origin(file_path) is not origin:
            continue
        if str(file_path) in processed:
            continue
        pending.append(file_path)

    return pending


def _has_processed_origin(state: DailyState, origin: LayoutOrigin) -> bool:
    return any(
        detect_layout_origin(path) is origin
        for path in state.archivos_procesados_concentrado
    )


def _export_files_to_concentrado(
    file_paths: list[Path],
    excel_service: ExcelService,
    state: DailyState,
    state_manager: StateManager,
) -> None:
    dataframe = build_concentrado_dataframe(file_paths)
    if excel_service.append_rows_to_concentrado(dataframe):
        state.add_processed_concentrado_files(
            [str(path) for path in file_paths]
        )
        state_manager.save(state)
