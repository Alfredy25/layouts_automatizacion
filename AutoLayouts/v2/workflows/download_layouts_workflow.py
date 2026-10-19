from pathlib import Path

from AutoLayouts.v2.config.settings import Settings, settings
from AutoLayouts.v2.models.daily_state import DailyState
from AutoLayouts.v2.services.email_service import EmailService
from AutoLayouts.v2.services.state_manager import StateManager


def run_download_layouts_step(
    app_settings: Settings | None = None,
    state: DailyState | None = None,
) -> tuple[list[Path], DailyState]:
    """
    Step 1: download Ajusco and Coyoacan layout files from Outlook.

    Persists new paths in the daily state so step 2 can find today's files
    even when Outlook has nothing new on a later re-run.
    """
    active_settings = app_settings or settings
    state_manager = StateManager(active_settings)
    email_service = EmailService(active_settings)

    active_state = state or state_manager.ensure_today_state()

    print(
        f"Downloading layouts for email date "
        f"{active_settings.today_email_subject_date}..."
    )
    saved_files = email_service.download_today_layout_attachments()

    if saved_files:
        added = active_state.add_downloaded_files(
            [str(path) for path in saved_files]
        )
        state_manager.save(active_state)
        print(f"New files saved: {len(saved_files)} (added to state: {added})")
        for file_path in saved_files:
            print(f"  - {file_path}")
    else:
        print("No new attachments were saved (inbox already up to date or no mail).")

    return saved_files, active_state
