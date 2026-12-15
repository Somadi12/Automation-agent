"""Entry point for the installed desktop app."""
import os
import sys
from pathlib import Path


def main():
    if "--check" in sys.argv:
        import tkinter, openpyxl, pandas, xlrd, sync_actuals, run_college
        if sys.platform == "win32":
            import pyodbc, win32com.client
        print("Python dependencies loaded successfully.")
        return
    os.environ["DEPARTMENT_SYNC_HOME"] = str(Path.home() / "Department Sync")
    import department_launcher


if __name__ == "__main__":
    main()
