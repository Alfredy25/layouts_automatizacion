class AutomationError(Exception):
    """Base error for the layout automation domain."""


class OutlookAccountNotFoundError(AutomationError):
    def __init__(self, account_name: str) -> None:
        super().__init__(
            f"Outlook account not found: {account_name}. "
            "Check AUTOLAYOUTS_OUTLOOK_ACCOUNT or your Outlook profile."
        )
        self.account_name = account_name


class OutlookInboxNotFoundError(AutomationError):
    def __init__(self, account_name: str, inbox_folder: str) -> None:
        super().__init__(
            f"Inbox folder '{inbox_folder}' not found under account {account_name}."
        )
        self.account_name = account_name
        self.inbox_folder = inbox_folder


class EmptyConcentradoDataError(AutomationError):
    def __init__(self) -> None:
        super().__init__(
            "No rows to export to concentrado anual after cleaning layouts."
        )


class ConcentradoSheetNotFoundError(AutomationError):
    def __init__(self, sheet_name: str, workbook_path) -> None:
        super().__init__(
            f"Sheet '{sheet_name}' was not found in concentrado workbook: "
            f"{workbook_path}"
        )
        self.sheet_name = sheet_name
        self.workbook_path = workbook_path
