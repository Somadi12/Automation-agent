"""
sync_actuals.py
Writes monthly ACTUALS from labeled Access transaction data into the
Financial Planning workbook (GEN PURPOSE - REVENUES-EXPENSES tab).

Data flow:
  Access (labeled by dept support staff)
    Expenditures Current Year        -> IFR & SUTRA input block  (state side)
    Expenditures FDN Current Year    -> BU Foundation input block (Account Usage = GP)
    Revenue Current Year             -> IFR & SUTRA input block  (revenue rows)
    Revenue FDN Current Year         -> BU Foundation input block (Account Usage = GP)
  Crosswalk CSV maps Access "Items" labels -> Excel row labels per section.
  Anything unmapped (or Special Purpose / Account Usage = SP) is written to
  an exceptions report instead of the workbook. Nothing is silently dropped.

On Windows, set MODE = "access" and it reads the .accdb directly via pyodbc
(requires the Microsoft Access Database Engine, usually already present
where Access is installed). MODE = "csv" reads exported CSVs instead.

Usage:
  python sync_actuals.py --workbook <planning.xlsx> --crosswalk <map.csv> \
      --data-dir <csv folder or .accdb path> --fiscal-year 25/26 --out <output.xlsx>
"""
from tempfile import TemporaryDirectory
from expand_planning_template import expand_planning_template
import argparse, csv, sys, re
from save_planning_workbook import save_planning_workbook
from collections import defaultdict
from pathlib import Path
from datetime import datetime
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

SHEET = "GEN PURPOSE - REVENUES-EXPENSES"

# Input block anchor columns (column of JUL). 12 month columns follow.
BLOCKS = {"IFR_SUTRA": 17, "BUF": 32, "RF": 46}   # Q, AF, AT

# Section hea
# der text (col A) -> canonical section key, in sheet order
SECTION_ANCHORS = [
    ("anticipated sources of revenue", "ANTICIPATED_REV"),
    ("swaps - revenue", "SWAP_REV"),
    ("swaps - expense", "SWAP_EXP"),
    ("admin fees and overhead", "ADMIN_FEES"),
    ("general and administrative", "GA"),
    ("dean's commits", "DEANS"),
    ("other expense", "OTHER"),
]

SECTION_DISPLAY = {
    "ANTICIPATED_REV": "Anticipated Sources of Revenue",
    "SWAP_REV": "Swaps - Revenue",
    "SWAP_EXP": "Swaps - Expense",
    "ADMIN_FEES": "Admin Fees and Overhead",
    "GA": "General and Administrative",
    "DEANS": "Dean's Commits",
    "OTHER": "Other Expense",
}

FISCAL_MONTH_NAMES = [
    "July", "August", "September", "October", "November", "December",
    "January", "February", "March", "April", "May", "June",
]

VALID_CROSSWALK_SOURCES = {
    "STATE_EXP",
    "FDN_EXP",
    "STATE_REV",
    "FDN_REV",
}

VALID_CROSSWALK_SIGNS = {
    "any",
    "positive",
    "negative",
}

REVIEW_FUNDING_TO_BLOCK = {
    "ifr / sutra": "IFR_SUTRA",
    "bu foundation": "BUF",
    "research foundation": "RF",
}

REVIEW_SECTION_TO_KEY = {
    display_name.lower(): section_key
    for section_key, display_name in SECTION_DISPLAY.items()
}

REVIEW_MONTH_TO_INDEX = {
    month_name.lower(): month_index
    for month_index, month_name in enumerate(FISCAL_MONTH_NAMES)
}

def norm(s):
    return re.sub(r"\s+", " ", str(s or "")).strip().lower()

def loose(s):
    """Fallback normalization for crosswalk item matching ONLY: norm() plus
    dropping non-ASCII characters (e.g. an encoding-mangled ellipsis) and any
    trailing punctuation/whitespace. Used only when an exact norm() match
    fails, so exact matches are never weakened."""
    s = norm(s).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"[^\w]+$", "", s)

def fiscal_month_index(dt):
    """JUL=0 ... JUN=11"""
    m = dt.month
    return m - 7 if m >= 7 else m + 5

def parse_date(s):
    if isinstance(s, datetime): return s          # pyodbc returns real datetimes
    s = str(s or "").strip()
    for f in ("%m/%d/%y %H:%M:%S", "%m/%d/%Y %H:%M:%S", "%m/%d/%y", "%m/%d/%Y",
              "%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):   # ISO forms from cached CSVs
        try: return datetime.strptime(s, f)
        except ValueError: pass
    raise ValueError(f"Unparseable date: {s!r}")

def read_csv(path):
    with open(path, newline="", encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))

# Some dept dbs only export the "All Years" tables (same columns, plus prior
# years, tagged by the [Year] column). Prefer the fiscal-year-scoped Current
# Year export when present, fall back to the All Years export otherwise, and
# always filter to the run's fiscal year.
CY_TO_AY = {
    "Expenditures Current Year":     "Expenditures All Years",
    "Expenditures FDN Current Year": "Expenditures FDN All Years",
    "Revenue Current Year":          "Revenue All Years",
    "Revenue FDN Current Year":      "Revenue FDN All Years",
}

def read_year_table(data_dir, cy_name, fy):
    """Read one per-fiscal-year input filtered to fy on the [Year] column.
    Raises if the file has rows but none match fy (never silently empty)."""
    d = Path(data_dir)
    cy, ay = d / f"{cy_name}.csv", d / f"{CY_TO_AY[cy_name]}.csv"
    path = cy if cy.exists() else ay
    if not path.exists():
        raise RuntimeError(
            f"no input for {cy_name!r}: looked for '{cy.name}' and '{ay.name}' in {d}")
    rows = read_csv(path)
    fy = str(fy).strip()
    kept = [r for r in rows if str(r.get("Year") or "").strip() == fy]
    if rows and not kept:
        seen = sorted({str(r.get("Year") or "").strip() for r in rows})[:10]
        raise RuntimeError(
            f"{path.name} has {len(rows)} rows but none match fiscal year {fy!r} "
            f"(matched against the [Year] column; values present: {seen}). "
            f"Refusing to return zero rows silently.")
    return kept

# ---------------------------------------------------------------- data pull
def load_transactions(data_dir, fy, sp_accounts=frozenset()):
    """Returns list of dicts: source, item, block, month_idx, amount, desc."""
    d = Path(data_dir)
    tx, skipped, sp_tx = [], [], []

    def add(
        source,
        block,
        item,
        date_s,
        amount,
        desc,
        usage=None,
        account="",
        source_id="",
        document="",
        revenue_transferred_in=None,
        source_expenses=None,
    ):
        acct_prefix = str(account).split("-")[0].strip()

        if usage == "SP" or (acct_prefix and acct_prefix in sp_accounts):
            side = "ADD" if source.endswith("_REV") else "EXP"
            sp_tx.append(dict(
                source=source,
                source_id=str(source_id or ""),
                document=str(document or ""),
                date=str(date_s),
                side=side,
                account=str(account or ""),
                amount=float(amount or 0),
                item=item,
                desc=str(desc)[:60]
            ))
            return

        try:
            mi = fiscal_month_index(parse_date(date_s))
        except ValueError:
            skipped.append((source, item, amount, "bad date", desc))
            return

        tx.append(dict(
            source=source,
            source_id=str(source_id or ""),
            document=str(document or ""),
            block=block,
            item=item,
            date=str(date_s),
            month=mi,
            account=acct_prefix,
            account_raw=str(account or ""),
            amount=float(amount or 0),
            revenue_transferred_in=revenue_transferred_in,
            source_expenses=source_expenses,
            desc=desc
        ))
    for r in read_year_table(data_dir, "Expenditures Current Year", fy):
            add(
                "STATE_EXP",
                "IFR_SUTRA",
                r["Items"],
                r["Transaction Date"],
                r["Amount"],
                r["Transaction Desc"],
                account=r.get("Account", ""),
                source_id=r.get("Unique Exp ID", ""),
                document=r.get("Document Number", "")
            )

    for r in read_year_table(data_dir, "Expenditures FDN Current Year", fy):
        add(
            "FDN_EXP",
            "BUF",
            r["Items"],
            r["Transaction Date"],
            r["Amount"],
            r["Transaction Desc"],
            usage=r.get("Account Usage"),
            account=r.get("Account", ""),
            source_id=r.get("Document Number", ""),
            document=r.get("Document Number", "")
        )

    for r in read_year_table(data_dir, "Revenue Current Year", fy):
        revenue_transferred_in = float(r.get("Revenue Transferred In") or 0)
        source_expenses = float(r.get("Expenses") or 0)
        net = revenue_transferred_in - source_expenses
        add(
            "STATE_REV",
            "IFR_SUTRA",
            r["Items"],
            r["Trans Date"],
            net,
            r["Description"],
            account=r.get("Account", ""),
            source_id=r.get("ID", ""),
            document=r.get("Rev Doc Number", ""),
            revenue_transferred_in=revenue_transferred_in or None,
            source_expenses=source_expenses or None,
        )

    for r in read_year_table(data_dir, "Revenue FDN Current Year", fy):
        add(
            "FDN_REV",
            "BUF",
            r["Items"],
            r["Transaction Date"],
            r["Amount"],
            r["Transaction Desc"],
            usage=r.get("Account Usage"),
            account=r.get("Account", ""),
            source_id=r.get("Document Number", ""),
            document=r.get("Document Number", "")
        )

    return tx, skipped, sp_tx

# ---------------------------------------------------------------- crosswalk
def load_crosswalk(path):
    """Returns (xw, xw_loose). xw is keyed on the exact norm()ed access_item;
    xw_loose on loose() of the same, used only as a fallback when no exact
    match exists (first entry wins on any loose-key collision)."""
    xw, xw_loose = {}, {}
    for line_number, r in enumerate(read_csv(path), start=2):
        source = (r.get("source") or "").strip()
        access_item = (r.get("access_item") or "").strip()
        excel_section = (r.get("excel_section") or "").strip()
        excel_label = (r.get("excel_label") or "").strip()
        sign = (r.get("sign") or "any").strip().lower()

        if source not in VALID_CROSSWALK_SOURCES:
            raise RuntimeError(
                f"invalid crosswalk source on line {line_number}: {source!r}"
            )

        if sign not in VALID_CROSSWALK_SIGNS:
            raise RuntimeError(
                f"invalid crosswalk sign on line {line_number}: {sign!r}"
            )

        if excel_section not in SECTION_DISPLAY:
            raise RuntimeError(
                f"invalid Excel section on line {line_number}: "
                f"{excel_section!r}"
            )

        if not access_item:
            raise RuntimeError(
                f"blank Access label on crosswalk line {line_number}"
            )

        if not excel_label:
            raise RuntimeError(
                f"blank Excel row on crosswalk line {line_number}"
            )

        key = (source, norm(access_item), sign)
        val = (excel_section, norm(excel_label))

        if key in xw:
            problem = "duplicate" if xw[key] == val else "conflicting"
            raise RuntimeError(
                f"{problem} crosswalk rule on line {line_number}: "
                f"{source} / {access_item} / {sign}"
            )

        xw[key] = val
        xw_loose.setdefault(
            (source, loose(access_item), sign),
            val
        )
    return xw, xw_loose

# ---------------------------------------------------------------- overrides
def load_overrides(path):
    """Month-scoped routing for items deliberately left out of the general
    crosswalk (e.g. a catch-all Access label that needs a human call each
    time). Keyed by (source, item, fiscal month) so it only ever fires for
    the specific occurrence it was written for; the dollar amount is still
    pulled live from Access, not hardcoded, so it survives reruns."""
    ov = {}
    if not path or not Path(path).exists():
        return ov
    for line_number, r in enumerate(read_csv(path), start=2):
        ov[(r["source"], norm(r["item"]), int(r["month"]))] = (
            r["excel_section"], norm(r["excel_label"]), r.get("note", ""))
    return ov

def load_department_row_plan(data_dir):
    """Return Excel row names grouped by section, in template section order."""
    folder = Path(data_dir)
    sections = {section: {} for section in SECTION_DISPLAY}

    expense_sections = {
        norm(SECTION_DISPLAY[key]): key
        for key in ("ADMIN_FEES", "GA", "DEANS", "OTHER")
    }
    expense_sections.update({
        "fees": "ADMIN_FEES",
        "deans commits": "DEANS",
        "other": "OTHER",
    })

    def add_row(section, name):
        name = str(name or "").strip()
        if name:
            sections[section].setdefault(norm(name), name)

    for row_number, row in enumerate(
        read_csv(folder / "Items Listing.csv"), start=2
    ):
        name = str(row.get("Items") or "").strip()
        if not name:
            continue

        section = expense_sections.get(norm(row.get("Section")))
        if section is None:
            raise RuntimeError(
                f"Items Listing, row {row_number}: "
                f"{name!r} has an unrecognized section {row.get('Section')!r}"
            )
        add_row(section, name)

    for row in read_csv(folder / "Revenue Items Listing.csv"):
        name = row.get("Items")
        if norm(name) not in ("swap ifr", "swap - ifr", "swap sutra", "swap - sutra"):
            add_row("ANTICIPATED_REV", name)

    for section in ("SWAP_REV", "SWAP_EXP"):
        for name in ("IFR", "SUTRA"):
            add_row(section, name)

    return {section: list(rows.values()) for section, rows in sections.items()}

# ---------------------------------------------------------------- sheet map
def map_sheet(ws):
    """
    Map named Excel destinations and identify internal customizable slots.
    Unnamed slots are never shown as destination choices.
    """
    anchors = []

    for row in range(1, ws.max_row + 1):
        a = norm(ws.cell(row, 1).value)
        b = norm(ws.cell(row, 2).value)

        for prefix, key in SECTION_ANCHORS:
            if a.startswith(prefix) or b.startswith(prefix):
                anchors.append((row, key))

    spans = {}
    available_slots = {}

    for i, (row, key) in enumerate(anchors):
        end = (
            anchors[i + 1][0] - 1
            if i + 1 < len(anchors)
            else ws.max_row
        )

        labels = {}
        section_slots = []

        for excel_row in range(row + 1, end + 1):
            raw_label = ws.cell(excel_row, 2).value
            label = norm(raw_label)
            item_number = ws.cell(excel_row, 1).value

            if label.startswith("total"):
                break

            is_placeholder = label.startswith(
                "other g&a (specify"
            )

            if item_number not in (None, "") and (
                not label or is_placeholder
            ):
                section_slots.append(excel_row)
                continue

            if label:
                labels.setdefault(label, excel_row)

        spans[key] = labels
        available_slots[key] = section_slots

    return spans, available_slots

def place_planned_rows(ws, row_plan, spans, available_slots):
    """Put Access-listed rows into prepared slots in their Excel sections."""
    placements = []

    for section, row_names in row_plan.items():
        existing = spans.get(section, {})
        missing = [name for name in row_names if norm(name) not in existing]
        if not missing:
            continue

        slots = available_slots.get(section, [])
        if len(missing) > len(slots):
            raise RuntimeError(
                f"{SECTION_DISPLAY[section]} needs {len(missing)} more rows, "
                f"but the template has {len(slots)} prepared slots."
            )

        placements.append((section, missing, slots))

    for section, names, slots in placements:
        for name, excel_row in zip(names, slots):
            ws.cell(excel_row, 2, name)
            spans[section][norm(name)] = excel_row

        del slots[:len(names)]

# ---------------------------------------------------------------- balances
def sync_balances(wb, folder, dept, decimals, state_path=None, fdn_path=None, fy=""):
    """Fill DEPT ACCOUNTS column E (YTD Balance) by account number.
    Returns (writes, notes) where notes go to the exceptions report."""
    import pandas as pd
    notes, writes = [], 0
    if "DEPT ACCOUNTS" not in wb.sheetnames:
        return 0, [("BALANCES", "", "", "", "no DEPT ACCOUNTS tab in workbook")]
    ws = wb["DEPT ACCOUNTS"]

    def discover(want_fdn):
        if not folder or not Path(folder).is_dir():
            return None
        for p in sorted(Path(folder).iterdir()):
            n = p.name.lower()
            if p.suffix.lower() not in (".xls", ".xlsx") or "balances" not in n:
                continue
            if ("fdn" in n) == want_fdn:
                return p
        return None
    sp = Path(state_path) if state_path else discover(want_fdn=False)
    fp = Path(fdn_path) if fdn_path else discover(want_fdn=True)
    bal, boy, dates = {}, {}, []
    for path, acct_col, bal_col, boy_col, date_col, kind in (
            (sp, "Account", "Current Balance", "BOY Balance", "Date Ran", "state"),
            (fp, "AccountNum", "Ending Balance for the Month", "Beginning Balance",
             "Month End Date", "FDN")):
        if path is None or not path.exists():
            notes.append(("BALANCE_FILE_MISSING", kind, "", "",
                          f"no {kind} balance file found in {folder} - balances not refreshed"))
            continue
        df = (pd.read_csv(path) if path.suffix.lower() == ".csv"
              else pd.read_excel(path))
        df.columns = [str(c).strip() for c in df.columns]
        # tolerate header drift on the balance column: fall back to column I (index 8)
        bcol = bal_col if bal_col in df.columns else df.columns[8]
        if "Dept" in df.columns:
            depts_in_file = set(df["Dept"].astype(str).str.strip())
            if len(depts_in_file) > 1:                 # multi-dept source: filter
                df = df[df["Dept"].astype(str).str.strip() == dept]
                if df.empty:
                    notes.append(("BALANCE_DEPT_NOT_FOUND", kind, dept, "",
                                  f"{path.name} has no rows for this department name - "
                                  "check name spelling matches the file"))
                    continue
            elif depts_in_file and dept and depts_in_file != {dept}:
                notes.append(("BALANCE_DEPT_NAME_NOTE", kind,
                              f"table says '{next(iter(depts_in_file))}'", "",
                              f"config says '{dept}' - verify the right table is wired"))
        for _, r in df.iterrows():
            acct = str(r.get(acct_col, "")).split(".")[0].strip()
            if not acct or acct.lower() == "nan": continue
            bal[acct] = float(r.get(bcol) or 0)
            if boy_col in df.columns:
                boy[acct] = float(r.get(boy_col) or 0)
            adj = float(r.get("Adjustments to Balance") or 0) if                   "Adjustments to Balance" in df.columns else 0
            if adj:
                notes.append(("BALANCE_HAS_ADJUSTMENT", kind, f"account {acct}",
                              round(adj, 2), "nonzero Adjustments column - verify whether "
                              "it is already inside the ending balance"))
        if date_col in df.columns and len(df):
            raw = df[date_col].iloc[0]
            try: d = parse_date(raw)
            except ValueError: d = None
            if d is None:
                # central IFR "Date Ran" holds just the month number; rebuild
                # the month-end date from it plus the fiscal year (6 + 25/26 -> 6/30/2026)
                try:
                    m = int(float(raw))
                    if 1 <= m <= 12 and "/" in fy:
                        import calendar
                        y1, y2 = fy.split("/")
                        year = 2000 + int(y1 if m >= 7 else y2)
                        d = datetime(year, m, calendar.monthrange(year, m)[1])
                except (TypeError, ValueError):
                    d = None
            if d is not None:
                dates.append((kind, d.date()))

    matched = set()
    for r in range(8, 31):
        v = ws.cell(r, 1).value
        if v in (None, ""): continue
        acct = str(v).split(".")[0].strip()
        if acct in bal:
            ws.cell(r, 5).value = round(bal[acct], decimals)   # col E: YTD Balance
            writes += 1
            matched.add(acct)
            wb_boy = ws.cell(r, 4).value
            if acct in boy and wb_boy not in (None, ""):
                try:
                    if abs(float(wb_boy) - boy[acct]) > 0.01:
                        notes.append(("BOY_MISMATCH", "", f"account {acct}",
                                      round(boy[acct] - float(wb_boy), 2),
                                      f"beginning balance in file ({boy[acct]:.2f}) differs "
                                      f"from workbook col D ({float(wb_boy):.2f}) - upstream restatement?"))
                except (TypeError, ValueError):
                    pass
        else:
            notes.append(("BALANCE_STALE", "", f"account {acct}", "",
                          "account listed in DEPT ACCOUNTS but absent from balance files - "
                          "col E not refreshed"))
    for acct in sorted(set(bal) - matched):
        notes.append(("ACCOUNT_NOT_ON_SHEET", "", f"account {acct}", round(bal[acct], 2),
                      "balance file has this account but DEPT ACCOUNTS does not list it"))
    if dates:
        # E4 carries the state/IFR as-of date; FDN lags by design (external
        # office controls its timing) so it is only a fallback, never a flag.
        by_kind = dict((k, d) for k, d in dates)
        ws.cell(4, 5).value = by_kind.get("state") or by_kind.get("FDN")
    return writes, notes
# ---------------------------------------------------------------- review workbook
def write_review_workbook(
    review_rows,
    destination_rows,
    path,
    fiscal_year,
    department_name
):
    """Create the department-facing transaction review workbook."""
    if not path:
        return

    review_wb = Workbook()
    ws = review_wb.active
    ws.title = "Review"
    ws["A2"] = "Fiscal Year"
    ws["A2"].font = Font(bold=True)
    ws["B2"] = fiscal_year
    ws["D2"] = "Department"
    ws["D2"].font = Font(bold=True)
    ws["E2"] = department_name

    # Overall department approval
    ws["A1"] = "Department Transaction Review"
    ws["A1"].font = Font(bold=True, size=14)

    ws["G1"] = "Department approval"
    ws["G1"].font = Font(bold=True)
    ws["H1"] = "Pending"

    approval_dropdown = DataValidation(
        type="list",
        formula1='"Pending,Approved"',
        allow_blank=False
    )
    ws.add_data_validation(approval_dropdown)
    approval_dropdown.add(ws["H1"])

    headers = [
    "Access transaction ID",
    "Date",
    "Access label",
    "Amount",
    "Account Used",
    "Excel Section",
    "Excel Row",
    "Month",
    "Status",
    "Apply selection to",
    "Notes",
    "Source code",
    "Source record ID",
    "Funding Block",
    "Excel Section Code",
    "Fiscal Month Index",
    "Original Excel Row",
    "Revenue Transferred In",
    "Expenses (Revenue Source)",
]

    header_row = 3
    for column, heading in enumerate(headers, start=1):
        cell = ws.cell(header_row, column, heading)
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="D9EAF7")
    
    revenue_fill = PatternFill("solid", fgColor="CCFF99")
    expenditure_fill = PatternFill("solid", fgColor="FF9999")
    attention_fill = PatternFill("solid", fgColor="FFF2CC")
    # Items needing attention appear first. Ready items appear last.
    sorted_rows = sorted(
        review_rows,
        key=lambda row: (
            row["status"] == "Ready",
            row["status"],
            row["month"],
            row["date"],
            row["review_id"],
        ),
    )

    for row_number, review_row in enumerate(sorted_rows, start=4):
        try:
            date_value = parse_date(review_row["date"]).date()
        except ValueError:
            date_value = review_row["date"]

        values = [
    review_row["review_id"],
    date_value,
    review_row["access_label"],
    review_row["amount"],
    review_row["funding_area"],
    SECTION_DISPLAY.get(
        review_row["excel_section"],
        review_row["excel_section"]
    ),
    review_row["proposed_destination"],
    review_row["fiscal_month"],
    review_row["status"],
    review_row["apply_to"],
    review_row["notes"],
    review_row["source"],
    review_row["source_id"],
    review_row["block"],
    review_row["excel_section"],
    review_row["month"],
    review_row["proposed_destination"],
    review_row["revenue_transferred_in"],
    review_row["source_expenses"],
        ]

        for column, value in enumerate(values, start=1):
            ws.cell(row_number, column, value)
        for column, fill in ((18, revenue_fill), (19, expenditure_fill)):
            cell = ws.cell(row_number, column)
            cell.number_format = '$#,##0.00;($#,##0.00)'
            if cell.value is not None:
                cell.fill = fill
                cell.font = Font(color="000000")

        # Make anything needing attention especially visible.
        if review_row["status"] != "Ready":
            ws.cell(row_number, 9).fill = attention_fill
            ws.cell(row_number, 9).font = Font(
                bold=True,
                color="000000"
            )

      
        ws.cell(row_number, 2).number_format = "mm/dd/yy"
        ws.cell(row_number, 4).number_format = '$#,##0.00;($#,##0.00)'

    last_row = max(ws.max_row, 4)

    lists_ws = review_wb.create_sheet("_Lists")

    section_names = list(SECTION_DISPLAY.values())
    funding_names = [
        "IFR / SUTRA",
        "BU Foundation",
        "Research Foundation",
    ]

    seen_excel_rows = set()
    excel_row_names = []

    for destination in destination_rows:
        row_name = str(
            destination["excel_row"] or ""
        ).strip()
        normalized_row_name = norm(row_name)

        if (
            normalized_row_name
            and normalized_row_name not in seen_excel_rows
        ):
            seen_excel_rows.add(normalized_row_name)
            excel_row_names.append(row_name)

    lists_ws["A1"] = "Excel Sections"
    for row_number, section_name in enumerate(
        section_names,
        start=2
    ):
        lists_ws.cell(row_number, 1, section_name)

    lists_ws["B1"] = "Fiscal Months"
    for row_number, month_name in enumerate(
        FISCAL_MONTH_NAMES,
        start=2
    ):
        lists_ws.cell(row_number, 2, month_name)

    lists_ws["C1"] = "Funding Areas"
    for row_number, funding_name in enumerate(
        funding_names,
        start=2
    ):
        lists_ws.cell(row_number, 3, funding_name)

    lists_ws["D1"] = "Excel Rows"
    for row_number, row_name in enumerate(
        excel_row_names,
        start=2
    ):
        lists_ws.cell(row_number, 4, row_name)

    review_wb.defined_names.add(
        DefinedName(
            "ReviewSections",
            attr_text=(
                f"'_Lists'!$A$2:$A${len(section_names) + 1}"
            )
        )
    )

    review_wb.defined_names.add(
        DefinedName(
            "ReviewMonths",
            attr_text=(
                f"'_Lists'!$B$2:$B${len(FISCAL_MONTH_NAMES) + 1}"
            )
        )
    )

    review_wb.defined_names.add(
        DefinedName(
            "ReviewFundingAreas",
            attr_text=(
                f"'_Lists'!$C$2:$C${len(funding_names) + 1}"
            )
        )
    )

    review_wb.defined_names.add(
        DefinedName(
            "ReviewExcelRows",
            attr_text=(
                f"'_Lists'!$D$2:$D${len(excel_row_names) + 1}"
            )
        )
    )

    lists_ws.sheet_state = "hidden"    

    apply_dropdown = DataValidation(
        type="list",
        formula1='"This transaction,All transactions with this Access label"',
        allow_blank=False
    )
    ws.add_data_validation(apply_dropdown)
    apply_dropdown.add(f"J4:J{last_row}")
    funding_dropdown = DataValidation(
        type="list",
        formula1="=ReviewFundingAreas",
        allow_blank=False
    )
    ws.add_data_validation(funding_dropdown)
    funding_dropdown.add(f"E4:E{last_row}")

    section_dropdown = DataValidation(
        type="list",
        formula1="=ReviewSections",
        allow_blank=True
    )
    excel_row_dropdown = DataValidation(
        type="list",
        formula1="=ReviewExcelRows",
        allow_blank=True
    )
    excel_row_dropdown.showErrorMessage = False

    ws.add_data_validation(excel_row_dropdown)
    excel_row_dropdown.add(f"G4:G{last_row}")

    month_dropdown = DataValidation(
        type="list",
        formula1="=ReviewMonths",
        allow_blank=False
    )
    month_dropdown.showErrorMessage = True
    month_dropdown.errorStyle = "stop"
    month_dropdown.errorTitle = "Invalid fiscal month"
    month_dropdown.error = (
        "Select a month from the dropdown."
    )

    ws.add_data_validation(month_dropdown)
    month_dropdown.add(f"H4:H{last_row}")

    ws.add_data_validation(section_dropdown)
    section_dropdown.add(f"F4:F{last_row}")
    
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:S{last_row}"

    widths = {
        "A": 22,
        "B": 12,
        "C": 30,
        "D": 14,
        "E": 18,
        "F": 42,
        "G": 24,
        "H": 38,
        "I": 32,
        "R": 25,
        "S": 27,
    }
    for column, width in widths.items():
        ws.column_dimensions[column].width = width

    for column_letter in ("L", "M", "N", "O", "P","Q"):
        ws.column_dimensions[column_letter].hidden = True


    
    destination_ws = review_wb.create_sheet("Destination Rows")

    destination_ws["A1"] = "Destination Rows"
    destination_ws["A1"].font = Font(bold=True, size=14)

    destination_ws["A2"] = "Fiscal Year"
    destination_ws["A2"].font = Font(bold=True)
    destination_ws["B2"] = fiscal_year

    destination_ws["D2"] = "Department"
    destination_ws["D2"].font = Font(bold=True)
    destination_ws["E2"] = department_name

    destination_ws["A4"] = "Reference rows"
    destination_ws["A4"].font = Font(bold=True)

    existing_headers = [
        "Excel Section",
        "Excel Row",
    ]

    for column, heading in enumerate(existing_headers, start=1):
        cell = destination_ws.cell(5, column, heading)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(
            fill_type="solid",
            fgColor="D9EAF7"
        )

    existing_row_number = 6

    for destination in destination_rows:
        destination_ws.cell(
            existing_row_number,
            1,
            destination["section_name"]
        )
        destination_ws.cell(
            existing_row_number,
            2,
            destination["excel_row"]
        )
        existing_row_number += 1

    new_rows_title = existing_row_number + 2

    destination_ws.cell(
        new_rows_title,
        1,
        "Add new rows"
    ).font = Font(bold=True)

    new_rows_header = new_rows_title + 1

    new_headers = [
        "Excel Section",
        "New Excel Row",
        "Row lifespan",
        "Notes",
    ]

    for column, heading in enumerate(new_headers, start=1):
        cell = destination_ws.cell(
            new_rows_header,
            column,
            heading
        )
        cell.font = Font(bold=True)
        cell.fill = PatternFill(
            fill_type="solid",
            fgColor="FFF2CC"
        )

    new_input_start = new_rows_header + 1
    new_input_end = new_input_start + 9

    new_section_dropdown = DataValidation(
        type="list",
        formula1="=ReviewSections",
        allow_blank=True
    )
    destination_ws.add_data_validation(
        new_section_dropdown
    )
    new_section_dropdown.add(
        f"A{new_input_start}:A{new_input_end}"
    )

    lifespan_dropdown = DataValidation(
        type="list",
        formula1='"This fiscal year only,All future fiscal years"',
        allow_blank=True
    )
    destination_ws.add_data_validation(
        lifespan_dropdown
    )
    lifespan_dropdown.add(
        f"C{new_input_start}:C{new_input_end}"
    )

    destination_ws.column_dimensions["A"].width = 34
    destination_ws.column_dimensions["B"].width = 34
    destination_ws.column_dimensions["C"].width = 24
    destination_ws.column_dimensions["D"].width = 40

    destination_ws.freeze_panes = "A6"
    
    review_wb.save(path)
# ---------------------------------------------------------------- main

def read_new_destination_rows(review_wb):
    """Read the new-row requests from an approved Review Workbook."""
    if "Destination Rows" not in review_wb.sheetnames:
        return []

    ws = review_wb["Destination Rows"]
    header = ("excel section", "new excel row", "row lifespan", "notes")
    lifespans = {
        "this fiscal year only": "This fiscal year only",
        "all future fiscal years": "All future fiscal years",
    }

    rows = enumerate(ws.iter_rows(max_col=4, values_only=True), start=1)
    for row_number, values in rows:
        if tuple(norm(value) for value in values) == header:
            break
    else:
        raise RuntimeError("Destination Rows: new-row headers were not found")

    requests = []
    seen = set()

    for row_number, (section, row_name, lifespan, notes) in rows:
        if all(value is None or str(value).strip() == ""
               for value in (section, row_name, lifespan, notes)):
            continue

        location = f"Destination Rows, row {row_number}"
        section_key = REVIEW_SECTION_TO_KEY.get(norm(section))
        if section_key is None:
            raise RuntimeError(f"{location}: choose a valid Excel Section")

        if not isinstance(row_name, str) or not row_name.strip():
            raise RuntimeError(f"{location}: enter a New Excel Row name")

        approved_lifespan = lifespans.get(norm(lifespan))
        if approved_lifespan is None:
            raise RuntimeError(f"{location}: choose a valid Row lifespan")

        key = (section_key, norm(row_name))
        if key in seen:
            raise RuntimeError(
                f"{location}: {row_name.strip()!r} is already requested "
                f"in {SECTION_DISPLAY[section_key]}"
            )

        seen.add(key)
        requests.append({
            "section_key": section_key,
            "excel_row": row_name.strip(),
            "lifespan": approved_lifespan,
        })

    return requests
#-------------------------------------------------------------- load review

def load_approved_review(
    path,
    expected_fiscal_year,
    expected_department
):
    """Open a department Review Workbook and verify its approval."""
    review_wb = load_workbook(path, data_only=False)

    if "Review" not in review_wb.sheetnames:
        raise RuntimeError(
            "approved review workbook does not contain a Review sheet"
        )

    
    review_ws = review_wb["Review"]

    review_department = None

    for row in review_ws.iter_rows(min_row=1, max_row=3):
        for cell in row:
            if norm(cell.value) == "department":
                review_department = cell.offset(column=1).value
                break
        if review_department is not None:
            break

    if review_department is None:
        raise RuntimeError(
            "department field was not found in the Review Workbook"
        )

    if norm(review_department) != norm(expected_department):
        raise RuntimeError(
            f"Review Workbook belongs to {review_department!r}, "
            f"but this run requested {expected_department!r}"
        )


    approval_value = None
    for cell in review_ws[1]:
        if norm(cell.value) == "department approval":
            approval_value = cell.offset(column=1).value
            break

    if approval_value is None:
        raise RuntimeError(
            "department approval field was not found in the Review Workbook"
        )

    if norm(approval_value) != "approved":
        raise RuntimeError(
            f"Review Workbook is not approved; current status is "
            f"{approval_value!r}"
        )

    review_fiscal_year = None

    for row in review_ws.iter_rows(min_row=1, max_row=3):
        for cell in row:
            if norm(cell.value) == "fiscal year":
                review_fiscal_year = cell.offset(column=1).value
                break
        if review_fiscal_year is not None:
            break

    if review_fiscal_year is None:
        raise RuntimeError(
            "fiscal year field was not found in the Review Workbook"
        )

    if str(review_fiscal_year).strip() != str(expected_fiscal_year).strip():
        raise RuntimeError(
            f"Review Workbook fiscal year is {review_fiscal_year!r}, "
            f"but this run requested {expected_fiscal_year!r}"
        )

    return review_ws

#--------------------------------------------------------------- review columns
def map_review_columns(review_ws):
    """Locate the required Review Workbook columns by heading."""
    columns = {}

    for cell in review_ws[3]:
        heading = norm(cell.value)
        if heading:
            columns[heading] = cell.column

    required = [
        "access transaction id",
        "access label",
        "amount",
        "account used",
        "excel section",
        "excel row",
        "month",
        "apply selection to",
        "source code",
    ]

    missing = [
        heading
        for heading in required
        if heading not in columns
    ]

    if missing:
        raise RuntimeError(
            "Review Workbook is missing required columns: "
            + ", ".join(missing)
        )

    return columns

#-------------------------------------------------------------- review changes
def review_destination_changed(value):
    """Compare the visible destination with the original proposal."""
    funding_block = REVIEW_FUNDING_TO_BLOCK.get(norm(value("account used")))
    section_key = REVIEW_SECTION_TO_KEY.get(norm(value("excel section")))

    return (
        norm(funding_block) != norm(value("funding block"))
        or norm(section_key) != norm(value("excel section code"))
        or norm(value("excel row")) != norm(value("original excel row"))
    )
#--------------------------------------------------------------- review sums
def build_sums_from_review(review_ws, columns, spans, ws, available_slots):
    """Validate approved Review rows and aggregate their final destinations."""
    sums = defaultdict(float)
    label_wide_choices = collect_label_wide_choices(
        review_ws,
        columns
    )

    for row_number in range(4, review_ws.max_row + 1):
        def value(heading):
            column = columns[heading]
            return review_ws.cell(row_number, column).value

        if all(
            value(heading) is None
            for heading in ("access transaction id", "access label", "amount", "source code")
        ):
            continue

        if not norm(value("excel section")) or not norm(value("excel row")):
            raise RuntimeError(
                f"Review row {row_number}: fill in Excel Section and Excel Row "
                "before creating the final workbook."
            )

        access_label = str(value("access label") or "").strip()
        apply_scope = norm(value("apply selection to"))

        valid_apply_scopes = {
            "this transaction",
            "all transactions with this access label",
        }

        if apply_scope not in valid_apply_scopes:
            raise RuntimeError(
                f"Review row {row_number} has invalid Apply selection to "
                f"{value('apply selection to')!r}"
            )

        # Ignore completely unused rows beneath the review table.
        if not access_label:
            continue

        review_id = str(value("access transaction id") or "").strip()
        source = str(value("source code") or "").strip()
        funding_name = norm(value("account used"))
        section_name = norm(value("excel section"))
        excel_row_name = str(value("excel row") or "").strip()
        excel_label = norm(excel_row_name)
        month_name = norm(value("month"))
        label_choice = label_wide_choices.get(
            (source, norm(access_label))
        )

        is_one_time_exception = (
            apply_scope == "this transaction"
            and "original excel row" in columns
            and review_destination_changed(value)
        )

        if label_choice is not None and not is_one_time_exception:
            funding_name, section_name, excel_row_name = label_choice
            excel_label = norm(excel_row_name)
        if not review_id:
            raise RuntimeError(
                f"Review row {row_number} has no transaction ID"
            )

        if source not in VALID_CROSSWALK_SOURCES:
            raise RuntimeError(
                f"Review row {row_number} has invalid source {source!r}"
            )

        block = REVIEW_FUNDING_TO_BLOCK.get(funding_name)
        if block is None:
            raise RuntimeError(
                f"Review row {row_number} has invalid Account Used "
                f"{value('account used')!r}"
            )

        section = REVIEW_SECTION_TO_KEY.get(section_name)
        if section is None:
            raise RuntimeError(
                f"Review row {row_number} has invalid Excel Section "
                f"{value('excel section')!r}"
            )

        month = REVIEW_MONTH_TO_INDEX.get(month_name)
        if month is None:
            raise RuntimeError(
                f"Review row {row_number} has invalid month "
                f"{value('month')!r}"
            )

        
        if not excel_label or excel_row_name.startswith("="):
            raise RuntimeError(
                f"Review row {row_number}: enter an Excel row name as text"
            )

        if excel_label not in spans.get(section, {}):
            slots = available_slots.get(section, [])
            if not slots:
                raise RuntimeError(
                    f"Review row {row_number}: no prepared row slot for "
                    f"{excel_row_name!r} in {SECTION_DISPLAY[section]!r}"
                )

            slot = slots.pop(0)
            ws.cell(slot, 2, excel_row_name)
            spans[section][excel_label] = slot

        try:
            amount = float(value("amount"))
        except (TypeError, ValueError):
            raise RuntimeError(
                f"Review row {row_number} has invalid amount "
                f"{value('amount')!r}"
            )

        if source in ("STATE_REV", "FDN_REV") and section in (
            "ADMIN_FEES", "GA", "DEANS", "OTHER", "SWAP_EXP"
        ):
            amount = -amount

        sums[(block, section, excel_label, month)] += amount

    return sums

#--------------------------------------------------------------- review choices
def collect_label_wide_choices(review_ws, columns):
    """Collect one approved destination for each source/Access-label pair."""
    choices = {}

    for row_number in range(4, review_ws.max_row + 1):
        def value(heading):
            return review_ws.cell(
                row_number,
                columns[heading]
            ).value

        access_label = str(value("access label") or "").strip()
        if not access_label:
            continue

        apply_scope = norm(value("apply selection to"))
        if apply_scope != "all transactions with this access label":
            continue

        if "original excel row" in columns and not review_destination_changed(value):
            continue
        source = str(value("source code") or "").strip()
        key = (source, norm(access_label))

        destination = (
            norm(value("account used")),
            norm(value("excel section")),
            norm(value("excel row")),
        )

        if key in choices and choices[key] != destination:
            raise RuntimeError(
                f"conflicting Apply-to-all choices for {source} / "
                f"{access_label!r}"
            )

        choices[key] = destination

    return choices

#---------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--workbook", required=True)
    ap.add_argument("--crosswalk", required=True)
    ap.add_argument("--overrides", default="",
                    help="CSV of month-scoped manual routings for items deliberately "
                         "left out of the crosswalk (source,item,month,excel_section,"
                         "excel_label,note)")
    ap.add_argument("--data-dir", required=True)
    ap.add_argument("--fiscal-year", required=True)
    ap.add_argument("--out", default="")
    ap.add_argument("--exceptions", default="exceptions.csv")
    ap.add_argument(
        "--review-out",
        default="",
        help="optional path for the department transaction review workbook"
    )
    ap.add_argument(
        "--review-in",
        default="",
        help="approved department Review Workbook used to create the final workbook"
    )
    ap.add_argument("--decimals", type=int, default=0,
                    help="0 = whole dollars (college convention), 2 = cents")
    ap.add_argument(
        "--dept-name",
        required=True,
        help="department name used to identify and validate this run"
    )
    ap.add_argument("--balances-folder", default="", help="folder holding Balances/Fdn_Balances files")
    ap.add_argument("--state-balances", default=None)
    ap.add_argument("--fdn-balances", default=None)
    args = ap.parse_args()
    if bool(args.review_out) == bool(args.review_in):
        ap.error(
            "provide exactly one of --review-out or --review-in"
        )
    if args.review_in and not args.out:
        ap.error("--out is required when using --review-in")

    approved_review_ws = None
    approved_review_columns = None

    if args.review_in:
        if Path(args.out).resolve() == Path(args.workbook).resolve():
            ap.error("--out must be a different file from --workbook")
        approved_review_ws = load_approved_review(
            args.review_in,
            args.fiscal_year,
            args.dept_name
        )
        approved_review_columns = map_review_columns(
            approved_review_ws
        )

    wb = load_workbook(args.workbook)
    # SP is a property of the account, set when the account was created and
    # pre-coded in Access (tblAccount Types). That coding is the authority.
    sp_accounts, coded_general = set(), set()
    _att = Path(args.data_dir) / "tblAccount Types.csv"
    if _att.exists():
        for _r in read_csv(_att):
            _p = str(_r.get("Account", "")).split("-")[0].strip()
            _t = str(_r.get("Account Type", "")).lower()
            if not _p: continue
            if "special" in _t or _t == "sp":
                sp_accounts.add(_p)
            else:
                coded_general.add(_p)
    tab_accounts = set()
    if "SPECIAL PURPOSE ACCOUNTS" in wb.sheetnames:
        _sp = wb["SPECIAL PURPOSE ACCOUNTS"]
        for _r in range(10, 30):
            _v = _sp.cell(_r, 4).value
            if _v not in (None, ""):
                tab_accounts.add(str(_v).split("-")[0].strip())
    # cross-check: listed on the SP tab but pre-coded General in Access
    tab_conflicts = sorted(tab_accounts & coded_general)
    tx, skipped, sp_tx = load_transactions(args.data_dir, args.fiscal_year, sp_accounts)
    xw, xw_loose = load_crosswalk(args.crosswalk)
    ov = load_overrides(args.overrides)

    # aggregate: (block, section, excel_label, month) -> sum; route unmapped
    sums = defaultdict(float)
    unmapped = defaultdict(float)
    overridden = defaultdict(lambda: [0.0, ""])

    ws = wb[SHEET]
    spans, available_destination_slots = map_sheet(ws)
    data_folder = Path(args.data_dir)
    has_item_listings = (
        (data_folder / "Items Listing.csv").is_file()
        and (data_folder / "Revenue Items Listing.csv").is_file()
    )
    row_plan = load_department_row_plan(data_folder) if has_item_listings else None
    template_for_save = args.workbook
    if args.review_in and row_plan is not None:
        expanded_template_folder = TemporaryDirectory()
        template_for_save = expand_planning_template(
            args.workbook,
            expanded_template_folder.name,
            ws,
            row_plan,
            spans,
            available_destination_slots,
            norm,
            BLOCKS.values(),
        )
        if Path(template_for_save).resolve() != Path(args.workbook).resolve():
            wb.close()
            wb = load_workbook(template_for_save)
            ws = wb[SHEET]
            spans, available_destination_slots = map_sheet(ws)

        place_planned_rows(ws, row_plan, spans, available_destination_slots)

    expense_destinations = defaultdict(list)
    revenue_destinations = set()
    if row_plan is not None:
        for section_key in ("ADMIN_FEES", "GA", "DEANS", "OTHER"):
            for row_name in row_plan[section_key]:
                expense_destinations[norm(row_name)].append((section_key, row_name))

        revenue_destinations = {
            norm(row_name) for row_name in row_plan["ANTICIPATED_REV"]
        }
    destination_rows = []

    for section_key in SECTION_DISPLAY:
        section_labels = spans.get(section_key, {})

        for normalized_label, excel_row_number in sorted(
            section_labels.items(),
            key=lambda item: item[1]
        ):
            destination_rows.append({
                "section_key": section_key,
                "section_name": SECTION_DISPLAY[section_key],
                "excel_row": ws.cell(
                    excel_row_number,
                    2
                ).value,
                "reference_row_number": excel_row_number,
            })

    if row_plan is not None:
        destination_rows = [
            {
                "section_key": section_key,
                "section_name": SECTION_DISPLAY[section_key],
                "excel_row": row_name,
            }
            for section_key, row_names in row_plan.items()
            for row_name in row_names
        ]

    review_rows = []
    for t in tx:
        sign = "negative" if t["amount"] < 0 else "positive"
        ni = norm(t["item"])
        ov_key = (t["source"], ni, t["month"])
        # crosswalk match: exact norm() first (sign-specific, then 'any'); only
        # if that misses, fall back to the loose() ASCII/punctuation-tolerant
        # match, same sign precedence. Sign matching itself is unchanged.
        source_id = str(t.get("source_id") or "").strip()
        review_id = source_id
        funding_area = {
            "IFR_SUTRA": "IFR / SUTRA",
            "BUF": "BU Foundation",
            "RF": "Research Foundation"
        }.get(t["block"], t["block"])
        section = label = None
        for s in (sign, "any"):
            if (t["source"], ni, s) in xw:
                section, label = xw[(t["source"], ni, s)]; break
        if section is None:
            li = loose(t["item"])
            for s in (sign, "any"):
                if (t["source"], li, s) in xw_loose:
                    section, label = xw_loose[(t["source"], li, s)]; break
        matched_xw = section is not None
        if not matched_xw and ov_key in ov:
            section, label, note = ov[ov_key]

        planned_row_name = None
        if row_plan is not None and args.review_out and section not in ("SWAP_REV", "SWAP_EXP"):
            section = label = None

            if t["source"] in ("STATE_EXP", "FDN_EXP"):
                candidates = expense_destinations.get(ni, [])
                if len(candidates) == 1:
                    section, planned_row_name = candidates[0]
            elif ni in revenue_destinations:
                section = "ANTICIPATED_REV"
                planned_row_name = t["item"]

            if planned_row_name is not None:
                label = norm(planned_row_name)
        
        if section is None:
            status = "New label"
            if not review_id:
                status = "Missing ID / New label"

            review_rows.append({
                "review_id": review_id,
                "date": t["date"],
                "access_label": t["item"],
                "amount": t["amount"],
                "revenue_transferred_in": t["revenue_transferred_in"],
                "source_expenses": t["source_expenses"],
                "funding_area": funding_area,
                "block": t["block"],
                "month": t["month"],
                "excel_section": "",
                "proposed_destination": "",
                "status": status,
                "apply_to": "This transaction",
                "fiscal_month": FISCAL_MONTH_NAMES[t["month"]],
                "notes": "",
                "source": t["source"],
                "source_id": source_id,
            })

            unmapped[(t["source"], t["item"], t["month"])] += t["amount"]
            continue
        amt = t["amount"]
        if t["source"] in ("STATE_REV", "FDN_REV") and section in (
                "ADMIN_FEES", "GA", "DEANS", "OTHER", "SWAP_EXP"):
            amt = -amt        # negative revenue placed as expense: flip sign
        status = "Review override" if ov_key in ov and not matched_xw else "Ready"

        excel_row_number = spans.get(section, {}).get(label)
        if planned_row_name is not None:
            official_excel_label = planned_row_name
        elif excel_row_number is not None:
            official_excel_label = ws.cell(excel_row_number, 2).value
        else:
            official_excel_label = label
            status = "Destination row not found"

        if not review_id:
            status = f"Missing ID / {status}"

        review_rows.append({ 
            "review_id": review_id,
            "date": t["date"],
            "access_label": t["item"],
            "amount": t["amount"],
            "revenue_transferred_in": t["revenue_transferred_in"],
            "source_expenses": t["source_expenses"],
            "funding_area": funding_area,
            "block": t["block"],
            "month": t["month"],
            "fiscal_month": FISCAL_MONTH_NAMES[t["month"]],
            "excel_section": section,
            "proposed_destination": official_excel_label,
            "status": status,
            "apply_to": "This transaction",
            "notes": "",
            "source": t["source"],
            "source_id": source_id,
        })
        sums[(t["block"], section, label, t["month"])] += amt
        if ov_key in ov and not matched_xw:
            rec = overridden[(t["source"], t["item"], t["month"])]
            rec[0] += t["amount"]; rec[1] = ov[ov_key][2]


    if approved_review_ws is not None:
        sums = build_sums_from_review(
            approved_review_ws,
            approved_review_columns,
            spans,
            ws,
            available_destination_slots,
        )

    # IFR_SUTRA and BUF are fully Access-derived (RF never gets a transaction
    # from load_transactions, so that block is someone else's manual range
    # and is left alone). Zero every month cell here first so a transaction
    # that disappears, gets voided, or gets recoded to a different label
    # doesn't leave last run's number - or an old pre-automation manual
    # entry - stuck in the sheet forever.
    for labels in spans.values():
        for row in labels.values():
            for block in ("IFR_SUTRA", "BUF"):
                for month in range(12):
                    ws.cell(row, BLOCKS[block] + month).value = 0

    writes, misses = 0, []
    for (block, section, label, month), amt in sorted(sums.items()):
        row = spans.get(section, {}).get(label)
        if row is None:
            misses.append((block, section, label, month, amt, "excel row label not found"))
            continue
        ws.cell(row, BLOCKS[block] + month).value = round(amt, args.decimals)
        writes += 1

    # ---- SPECIAL PURPOSE ACCOUNTS: YTD additions (H) and expenses (L) per account row
    sp_misses = []
    if sp_tx and "SPECIAL PURPOSE ACCOUNTS" in wb.sheetnames:
        sp = wb["SPECIAL PURPOSE ACCOUNTS"]
        acct_row = {}
        for r in range(10, 30):
            v = sp.cell(r, 4).value          # column D: Account #
            if v not in (None, ""):
                acct_row[str(v).split("-")[0].strip()] = r
        agg = defaultdict(float)
        for t in sp_tx:
            agg[(t["account"], t["side"])] += t["amount"]
        placed_accts = set()
        for (acct, side), amt in sorted(agg.items()):
            row = acct_row.get(acct)
            if row is None:
                sp_misses.append((acct, side, round(amt, 2),
                                  "SP activity in Access but account not listed on SPECIAL PURPOSE tab"))
                continue
            col = 8 if side == "ADD" else 12   # H = additions, L = expenses
            sp.cell(row, col).value = round(amt, args.decimals)
            placed_accts.add(acct)
            writes += 1
        # accounts listed on the tab with zero activity keep whatever is typed there

    bal_writes, bal_notes = (0, [])
    if args.balances_folder:
        bal_writes, bal_notes = sync_balances(
            wb, args.balances_folder, args.dept_name, args.decimals,
            args.state_balances, args.fdn_balances, fy=args.fiscal_year)
        writes += bal_writes

    if args.review_in:
        save_planning_workbook(template_for_save, wb, args.out)
    write_review_workbook(
        review_rows,
        destination_rows,
        args.review_out,
        args.fiscal_year,
        args.dept_name
    )

    with open(args.exceptions, "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["type", "source/block", "item/label", "fiscal_month(0=JUL)", "amount", "note"])
        for (src, item, m), amt in sorted(unmapped.items()):
            w.writerow(["UNMAPPED_ITEM", src, item, m, round(amt, 2),
                        "add a crosswalk row for this Access item"])
        for (src, item, m), (amt, note) in sorted(overridden.items()):
            w.writerow(["MANUAL_OVERRIDE_APPLIED", src, item, m, round(amt, 2),
                        note or "routed via manual_overrides.csv, no action needed"])
        for blk, sec, lbl, m, amt, note in misses:
            w.writerow(["LABEL_NOT_IN_SHEET", f"{blk}/{sec}", lbl, m, round(amt, 2), note])
        for tup in bal_notes:
            w.writerow(list(tup[:2]) + [tup[2], "", tup[3], tup[4]] if len(tup) == 5 else tup)
        for acct in tab_conflicts:
            w.writerow(["SP_TAB_CONFLICT", "", f"account {acct}", "", "",
                        "listed on SPECIAL PURPOSE tab but pre-coded General in "
                        "Access tblAccount Types - not routed to SP; verify which is right"])
        for src_, item, amt, note, desc in skipped:
            w.writerow(["SKIPPED", src_, item, "", amt, f"{note}: {str(desc)[:60]}"])

    print(f"review rows prepared: {len(review_rows)}")
    print(f"transactions read: {len(tx)}  cells written: {writes}")
    print(f"unmapped: {len(unmapped)}  label misses: {len(misses)}  skipped: {len(skipped)}  SP placed: {len(sp_tx)} tx  SP unplaced accts: {len(sp_misses)}")
    if args.review_in:
        print(f"output: {args.out}")

    print(f"exceptions: {args.exceptions}")
    if args.review_out:
        print(f"review workbook: {args.review_out}")

if __name__ == "__main__":
    main()
