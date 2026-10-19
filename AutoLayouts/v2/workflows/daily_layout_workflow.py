"""
Daily orchestration: download layouts, then export today's rows to concentrado.

Directorio nacional is intentionally not part of this workflow.
"""

from __future__ import annotations

from AutoLayouts.v2.config.settings import Settings, settings
from AutoLayouts.v2.services.state_manager import StateManager
from AutoLayouts.v2.workflows.download_layouts_workflow import (
    run_download_layouts_step,
)
from AutoLayouts.v2.workflows.export_concentrado_workflow import (
    run_export_concentrado_step,
)


def run_daily_layout_workflow(app_settings: Settings | None = None) -> None:
    """
    Run step 1 (Outlook download) then step 2 (concentrado anual export).

    Safe to re-run: state JSON tracks downloads and concentrado progress.
    """
    active_settings = app_settings or settings
    state_manager = StateManager(active_settings)
    state = state_manager.ensure_today_state()

    if (
        state.descarga_completa
        and len(state.archivos_procesados_concentrado) > 1
    ):
        print("Daily flow already completed for today (download + concentrado).")
        return

    print("=== Step 1: Download layouts from Outlook ===")
    _, state = run_download_layouts_step(active_settings, state)

    print("\n=== Step 2: Export today's layouts to concentrado anual ===")
    state = run_export_concentrado_step(active_settings, state)

    if state.descarga_completa and state.archivos_procesados_concentrado:
        print("\nDaily flow iteration finished.")
    else:
        print(
            "\nDaily flow iteration finished "
            "(waiting for missing sede layouts or pending export)."
        )
