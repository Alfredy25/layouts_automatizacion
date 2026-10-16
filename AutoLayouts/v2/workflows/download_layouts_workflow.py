from pathlib import Path

from v2.config.settings import Settings, settings
from v2.services.email_service import EmailService


def run_download_layouts_step(
    app_settings: Settings | None = None,
) -> list[Path]:
    """
    Step 1: download Ajusco and Coyoacan layout files from Outlook.

    Directorio nacional and concentrado steps are handled in other workflows.
    """
    active_settings = app_settings or settings
    email_service = EmailService(active_settings)

    print(
        f"Downloading layouts for email date "
        f"{active_settings.today_email_subject_date}..."
    )
    saved_files = email_service.download_today_layout_attachments()

    if saved_files:
        print(f"New files saved: {len(saved_files)}")
        for file_path in saved_files:
            print(f"  - {file_path}")
    else:
        print("No new attachments were saved (inbox already up to date or no mail).")

    return saved_files
