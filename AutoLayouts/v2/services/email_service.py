import gc
from pathlib import Path

import win32com.client as win32

from AutoLayouts.v2.config.settings import Settings
from AutoLayouts.v2.exceptions.automation_errors import (
    OutlookAccountNotFoundError,
    OutlookInboxNotFoundError,
)


class EmailService:
    """Downloads daily layout attachments from Outlook into sede folders."""

    def __init__(self, app_settings: Settings) -> None:
        self._settings = app_settings

    def download_today_layout_attachments(self) -> list[Path]:
        return self.download_layout_attachments(
            self._settings.today_email_subject_date
        )

    def download_layout_attachments(self, email_subject_date: str) -> list[Path]:
        outlook_namespace = None
        saved_files: list[Path] = []

        coyoacan_subject = self._settings.email_subject_for_coyoacan(
            email_subject_date
        )
        ajusco_subject = self._settings.email_subject_for_ajusco(
            email_subject_date
        )
        print(coyoacan_subject)
        print(ajusco_subject)

        try:
            outlook_namespace = win32.Dispatch(
                "Outlook.Application"
            ).GetNamespace("MAPI")
            inbox = self._find_inbox(outlook_namespace)
            messages = inbox.Items
            messages.Sort("[ReceivedTime]", True)
            print(f"Total messages in inbox: {messages.Count}")

            for message in messages:
                subject_email = str(message.Subject)
                subject_email_lower = subject_email.lower()

                if coyoacan_subject.lower() in subject_email_lower:
                    print(f"Found Coyoacan email: {subject_email}")
                    saved_files.extend(
                        self._save_coyoacan_attachments(message)
                    )
                elif ajusco_subject.lower() in subject_email_lower:
                    print(f"Found Ajusco email: {subject_email}")
                    saved_files.extend(
                        self._save_ajusco_attachments(message)
                    )

            return saved_files
        finally:
            if outlook_namespace is not None:
                del outlook_namespace
                gc.collect()

    def _find_inbox(self, outlook_namespace):
        for folder in outlook_namespace.Folders:
            if folder.Name != self._settings.outlook_account:
                continue

            print(f"Account found: {folder.Name}")
            try:
                return folder.Folders[self._settings.outlook_inbox_folder]
            except Exception as exc:
                raise OutlookInboxNotFoundError(
                    self._settings.outlook_account,
                    self._settings.outlook_inbox_folder,
                ) from exc

        raise OutlookAccountNotFoundError(self._settings.outlook_account)

    def _save_coyoacan_attachments(self, message) -> list[Path]:
        destination_dir = self._settings.coyoacan_download_dir
        destination_dir.mkdir(parents=True, exist_ok=True)
        saved_files: list[Path] = []

        for attachment in message.Attachments:
            file_name = str(attachment.FileName)
            print(f"Downloading attachment: {file_name}")

            if 'layout' in file_name.lower():
                print("Invalid attachment (layout placeholder), skipped")
                continue

            if 'nacional' not in file_name.lower():
                print(f"Local attachment skipped: {file_name}")
                continue

            saved_path = self._save_attachment_if_missing(
                attachment,
                destination_dir / file_name,
            )
            if saved_path is not None:
                saved_files.append(saved_path)

        return saved_files

    def _save_ajusco_attachments(self, message) -> list[Path]:
        destination_dir = self._settings.ajusco_download_dir
        destination_dir.mkdir(parents=True, exist_ok=True)
        saved_files: list[Path] = []

        for attachment in message.Attachments:
            file_name = str(attachment.FileName)
            print(f"Downloading attachment: {file_name}")

            if "LayOut_Nacional" not in file_name:
                print(f"Local attachment skipped: {file_name}")
                continue

            saved_path = self._save_attachment_if_missing(
                attachment,
                destination_dir / file_name,
            )
            if saved_path is not None:
                saved_files.append(saved_path)

        return saved_files

    @staticmethod
    def _save_attachment_if_missing(attachment, destination_path: Path) -> Path | None:
        if destination_path.exists():
            print(f"File already exists: {destination_path}")
            return None

        attachment.SaveAsFile(str(destination_path))
        print(f"Saved to: {destination_path}")
        return destination_path
