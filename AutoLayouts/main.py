"""
Entry point for AutoLayouts v2.

Step 1 (implemented): download layout attachments from Outlook.
Step 2 (pending): read layouts and export to concentrado anual.
Directorio nacional update is intentionally out of v2 scope.
"""

import traceback
from v2.exceptions.automation_errors import AutomationError
from v2.workflows.download_layouts_workflow import run_download_layouts_step


def main() -> None:
    run_download_layouts_step()


if __name__ == "__main__":
    try:
        main()
        input("\nPress Enter to exit: ")
    except AutomationError as error:
        print(f"Configuration or Outlook error: {error}")
        input("\nPress Enter to exit: ")
    except Exception:
        print("Unexpected error:")
        traceback.print_exc()
        input("\nPress Enter to exit: ")
