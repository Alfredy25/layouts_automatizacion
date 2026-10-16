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
