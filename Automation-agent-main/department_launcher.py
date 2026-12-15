import csv
import re
import subprocess
import sys
import tkinter as tk
from datetime import datetime
from pathlib import Path
from zipfile import BadZipFile
from tkinter import filedialog, messagebox, simpledialog
from openpyxl import load_workbook


PROJECT = Path(__file__).resolve().parent
CONFIG = PROJECT / ("depts_config.csv" if sys.platform == "win32" else "depts_config_mac_test.csv")
def load_department():
    if not CONFIG.is_file():
        return None
    with CONFIG.open(newline="", encoding="utf-8-sig") as config_file:
        rows = list(csv.DictReader(config_file))
    if sys.platform == "win32":
        return rows[0] if len(rows) == 1 else None
    return next((row for row in rows if row["dept"] == "Philosophy"), None)


def department_ready():
    return bool(
        department
        and all(department.get(key) for key in ("dept", "folder", "workbook", "crosswalk"))
        and (DEPARTMENT_FOLDER / department["workbook"]).is_file()
        and (PROJECT / department["crosswalk"]).is_file()
    )


department = load_department()
DEPARTMENT_NAME = department["dept"] if department else ""
DEPARTMENT_FOLDER = PROJECT / department["folder"] if department else PROJECT
WINDOWS_EXCEL = None


def choose_template():
    global department, DEPARTMENT_NAME, DEPARTMENT_FOLDER, active_review
    name = simpledialog.askstring(
        "Department setup", "Enter the department name.", initialvalue=DEPARTMENT_NAME,
        parent=root,
    )
    if name is None:
        return False
    name = name.strip()
    if not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9 &.'_-]*", name) or name.endswith("."):
        messagebox.showerror(
            "Invalid department name", "Enter a department name such as DiDa.", parent=root,
        )
        return False

    template = filedialog.askopenfilename(
        parent=root,
        title="Choose the shared Financial Planning template",
        filetypes=[("Excel workbooks", ("*.xlsx", "*.xlsm")), ("Macro-enabled workbook", "*.xlsm")],
    )
    if not template:
        return False

    source_template = Path(template).resolve()
    if not source_template.is_file() or source_template.suffix.lower() not in (".xlsx", ".xlsm"):
        messagebox.showerror("Template missing", "Choose an existing .xlsx or .xlsm file.", parent=root)
        return False

    try:
        template_book = load_workbook(source_template, read_only=True)
        try:
            if "GEN PURPOSE - REVENUES-EXPENSES" not in template_book.sheetnames:
                raise ValueError("Choose a template with the General Purpose Revenues-Expenses sheet.")
        finally:
            template_book.close()
        output_folder = PROJECT / "reviews" / name
        output_folder.mkdir(parents=True, exist_ok=True)
        current_crosswalk = (
            PROJECT / department["crosswalk"]
            if department and department.get("dept") == name and department.get("crosswalk")
            else None
        )
        crosswalk = (
            current_crosswalk if current_crosswalk and current_crosswalk.is_file()
            else output_folder / "starter_crosswalk.csv"
        )
        if not crosswalk.exists():
            with crosswalk.open("x", encoding="utf-8", newline="") as file:
                csv.writer(file).writerow(["source", "access_item", "excel_section", "excel_label", "sign"])

        settings = {
            "dept": name,
            "folder": str(output_folder),
            "access_db": "",
            "workbook": str(source_template),
            "crosswalk": str(crosswalk),
        }
        temporary_config = CONFIG.with_suffix(".tmp")
        with temporary_config.open("w", newline="", encoding="utf-8") as file:
            writer = csv.DictWriter(file, fieldnames=settings)
            writer.writeheader()
            writer.writerow(settings)
        temporary_config.replace(CONFIG)
    except Exception as exc:
        messagebox.showerror("Could not save setup", str(exc)[:300], parent=root)
        return False

    department = settings
    DEPARTMENT_NAME = name
    DEPARTMENT_FOLDER = output_folder
    active_review = None
    back_button.config(state="disabled")
    final_path.set("")
    open_final_button.config(state="disabled")
    root.title(f"Department Sync — {DEPARTMENT_NAME}")
    status.set("Template saved. Choose Prepare Review to begin.")
    return True


def open_workbook_in_excel(path):
    global WINDOWS_EXCEL
    if sys.platform == "win32":
        from win32com.client import Dispatch

        WINDOWS_EXCEL = Dispatch("Excel.Application")
        WINDOWS_EXCEL.Visible = True
        WINDOWS_EXCEL.Workbooks.Open(str(Path(path).resolve()), UpdateLinks=0)
        return
    subprocess.run(
        ["open", "-a", "Microsoft Excel", str(path)],
        capture_output=True, check=True,
    )


def open_final_workbook():
    try:
        open_workbook_in_excel(final_path.get())
    except Exception as exc:
        messagebox.showerror("Could not open final workbook", str(exc)[:300], parent=root)


def prepare_new_review():
    global active_review, last_review_version
    if not department_ready():
        if sys.platform != "win32":
            messagebox.showerror("Setup missing", f"Check the files in {CONFIG.name}.", parent=root)
            return
        if not choose_template():
            return

    entered_year = simpledialog.askstring(
        "Fiscal year",
        "Enter the fiscal year, for example 25/26 or 27/28.",
        parent=root,
    )
    if entered_year is None:
        return
    year = entered_year.strip()
    match = re.fullmatch(r"([0-9]{2})/([0-9]{2})", year)
    if match is None or (int(match[1]) + 1) % 100 != int(match[2]):
        messagebox.showerror(
            "Enter a fiscal year",
            "Type a fiscal year like 25/26 or 27/28.",
            parent=root,
        )
        return
    access_file = filedialog.askopenfilename(
        parent=root,
        title=f"Choose the {DEPARTMENT_NAME} Access database",
        filetypes=[("Access database", "*.accdb")],
    )
    if not access_file:
        return

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    run_name = f"{year.replace('/', '-')}_{timestamp}"
    review = DEPARTMENT_FOLDER / f"{DEPARTMENT_NAME}_Review_{run_name}.xlsx"
    checklist = DEPARTMENT_FOLDER / f"status_{run_name}.csv"

    result = subprocess.run(
        [
            sys.executable, str(PROJECT / "run_college.py"),
            "--dept", DEPARTMENT_NAME,
            "--access-file", access_file,
            "--config", str(CONFIG),
            "--fiscal-year", year,
            "--through-month", "JUN",
            "--prepare-review", str(review),
            "--checklist", str(checklist),
        ],
        cwd=PROJECT,
        capture_output=True,
        text=True,
    )

    # The college runner can report a department failure in its checklist
    # even when the command itself exits successfully.
    if result.returncode != 0 or not review.is_file():
        output = (result.stderr or result.stdout).strip()
        details = output.splitlines()[-1][:300] if output else ""
        if not result.stderr.strip() and checklist.is_file():
            with checklist.open(newline="", encoding="utf-8-sig") as file:
                row = next(csv.DictReader(file), {})
            details = " — ".join(
                row[key] for key in ("status", "synced") if row.get(key)
            )[:300] or details
        messagebox.showerror(
            "Could not prepare review",
            details or "The Review Workbook was not created.",
            parent=root,
        )
        return

    active_review = (review, year)
    last_review_version = None
    final_path.set("")
    open_final_button.config(state="disabled")
    open_current_review()


def open_current_review():
    if active_review is None:
        prepare_new_review()
        return

    review, year = active_review
    try:
        open_workbook_in_excel(review)
    except Exception as exc:
        messagebox.showerror(
            "Could not open the review",
            f"{str(exc)[:220]}\nReview saved at {review}",
            parent=root,
        )
        back_button.config(state="normal")
        return

    prepare_button.config(state="disabled")
    back_button.config(state="disabled")
    if setup_button is not None:
        setup_button.config(state="disabled")
    status.set(f"FY{year}: Approve and save in Excel. Close the workbook to return.")
    root.after(1000, watch_review, review, year, False)


def review_is_open(review):
    """Ask Excel about this workbook without opening or closing it."""
    if sys.platform == "win32":
        expected = review.resolve()
        try:
            return any(
                Path(book.FullName).resolve() == expected
                for book in WINDOWS_EXCEL.Workbooks
            )
        except Exception as exc:
            # Excel can reject automation temporarily while an edit dialog is open.
            if getattr(exc, "hresult", None) in (-2147417848, -2147023174):
                return False
            return None

    script = """
on run argv
    set reviewName to item 1 of argv
    if application id "com.microsoft.Excel" is not running then return false
    tell application id "com.microsoft.Excel"
        set workbookNames to name of every workbook
        return workbookNames contains reviewName
    end tell
end run
"""
    try:
        result = subprocess.run(
            ["/usr/bin/osascript", "-e", script, review.name],
            capture_output=True,
            text=True,
            timeout=3,
        )
    except (OSError, subprocess.TimeoutExpired):
        return None

    answer = result.stdout.strip().lower()
    if result.returncode != 0 or answer not in ("true", "false"):
        return None
    return answer == "true"


def watch_review(review, year, seen_open):
    """Finalize approved saves and return to the launcher after Excel closes."""
    global last_review_version

    is_open = review_is_open(review)
    if is_open is None:
        status.set("Waiting for Excel to report whether the review is open.")
    seen_open = seen_open or is_open is True

    try:
        info = review.stat()
        version = (info.st_ino, info.st_mtime_ns, info.st_size)
        if version != last_review_version:
            workbook = load_workbook(review, read_only=True)
            try:
                approval = workbook["Review"]["H1"].value
            finally:
                workbook.close()

            last_review_version = version
            if str(approval or "").strip().lower() == "approved":
                status.set("Checking the approved review…")
                root.update_idletasks()
                if create_final_workbook(review, year):
                    status.set("Final workbook updated. Close the review to return.")
                else:
                    status.set("Fix the issue in Excel and save the review again.")
    except (OSError, BadZipFile):
        # Excel may still be replacing the file during a save.
        root.after(1000, watch_review, review, year, seen_open)
        return
    except KeyError:
        status.set("The Review tab is missing. Restore it and save again.")

    if seen_open and is_open is False:
        status.set(f"FY{year} review closed. Prepare Review reopens it, or Back chooses a year.")
        prepare_button.config(state="normal")
        back_button.config(state="normal")
        if setup_button is not None:
            setup_button.config(state="normal")
        return

    root.after(1000, watch_review, review, year, seen_open)


def create_final_workbook(review, year):
    data = review.with_suffix(".data")
    if not data.is_dir():
        messagebox.showerror(
            "Review import missing",
            "The data folder created with this review could not be found.",
            parent=root,
        )
        return False

    year_for_filename = year.replace("/", "-")
    template_suffix = Path(department["workbook"]).suffix.lower()
    final = review.with_name(
        f"Financial Planning - {DEPARTMENT_NAME} ({year_for_filename}){template_suffix}"
    )
    result = subprocess.run(
        [
            sys.executable, str(PROJECT / "sync_actuals.py"),
            "--workbook", str(DEPARTMENT_FOLDER / department["workbook"]),
            "--crosswalk", str(PROJECT / department["crosswalk"]),
            "--data-dir", str(data),
            "--fiscal-year", year,
            "--dept-name", DEPARTMENT_NAME,
            "--review-in", str(review),
            "--out", str(final),
            "--exceptions", str(final.with_suffix(".csv")),
        ],
        cwd=PROJECT,
        capture_output=True,
        text=True,
    )
    if result.returncode != 0 or not final.is_file():
        lines = (result.stderr or result.stdout).strip().splitlines()
        messagebox.showerror(
            "Could not create final workbook",
            lines[-1][:300] if lines else "The final workbook was not created.",
            parent=root,
        )
        return False

    final_path.set(str(final))
    open_final_button.config(state="normal")
    return True

root = tk.Tk()
root.title(f"Department Sync — {DEPARTMENT_NAME}" if DEPARTMENT_NAME else "Department Sync")

status = tk.StringVar(value="Choose Prepare Review to begin.")

final_path = tk.StringVar()
active_review = None
last_review_version = None

prepare_button = tk.Button(root, text="Prepare Review", command=open_current_review)
prepare_button.pack(padx=16, pady=16)

back_button = tk.Button(root, text="Back", state="disabled", command=prepare_new_review)
back_button.pack(padx=16, pady=(0, 12))

setup_button = None
if sys.platform == "win32":
    setup_button = tk.Button(root, text="Choose template…", command=choose_template)
    setup_button.pack(padx=16, pady=(0, 12))

tk.Label(root, textvariable=status, wraplength=360).pack(
    padx=16, pady=(0, 16)
)

open_final_button = tk.Button(
    root,
    text="Open latest final workbook",
    state="disabled",
    command=open_final_workbook,
)
open_final_button.pack(padx=16, pady=(0, 16))

root.mainloop()