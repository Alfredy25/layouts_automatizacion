"""
Entry point for AutoLayouts v2.

Step 1: download layout attachments from Outlook.
Step 2: read today's layouts and export rows to concentrado anual.
Directorio nacional update is intentionally out of v2 scope (lives in a DB).
"""

import traceback

from AutoLayouts.v2.exceptions.automation_errors import AutomationError
from AutoLayouts.v2.workflows.daily_layout_workflow import run_daily_layout_workflow


def main() -> None:
    run_daily_layout_workflow()


if __name__ == "__main__":
    try:
        main()
        input("\nPress Enter to exit: ")
    except AutomationError as error:
        print(f"Automation error: {error}")
        input("\nPress Enter to exit: ")
    except Exception:
        print("Unexpected error:")
        traceback.print_exc()
        input("\nPress Enter to exit: ")
