"""
run_college.py
One command for the whole workflow after labeling:

  python run_college.py --all                  -> status checklist for every dept
                                                  + sync every dept that is fully coded
  python run_college.py --dept "Africana Studies"
                                               -> same, one department (what a
                                                  support staff member runs)
  python run_college.py --all --status-only    -> checklist only, write nothing

Departments are defined in depts_config.csv:
  dept,folder,access_db,workbook,crosswalk

How "done coding" is detected (per month, per department):
  distributed = rows in the dept db staging table "Monthly Spending"
                (the data you pushed out) for that month
  coded       = those rows whose Unique Exp ID now appears in
                "Expenditures Current Year" with a non-blank Items label
  Complete    = every distributed row is coded
  In progress = some coded
  Not started = none coded
A department is synced only when all months to date are Complete
(override with --force).

Windows note: reads .accdb via pyodbc/ACE driver if available, otherwise
falls back to mdb-export (Linux) or pre-exported CSVs in <folder>/export/.
Locked files (.laccdb present, or workbook open in Excel) are reported on
the checklist as FILE IN USE and skipped, never half-written.
"""
import argparse, csv, subprocess, sys
from collections import defaultdict
from datetime import datetime
from pathlib import Path

TABLES = ["Expenditures Current Year", "Expenditures FDN Current Year",
          "Revenue Current Year", "Revenue FDN Current Year", "Monthly Spending",
          "tblAccount Types"]
ITEM_LISTINGS = ["Items Listing", "Revenue Items Listing"]
FISCAL_MONTHS = ["JUL","AUG","SEP","OCT","NOV","DEC","JAN","FEB","MAR","APR","MAY","JUN"]

def parse_date(s):
    if isinstance(s, datetime): return s          # pyodbc returns real datetimes
    s = str(s or "").strip()
    for f in ("%m/%d/%y %H:%M:%S", "%m/%d/%Y %H:%M:%S", "%m/%d/%y", "%m/%d/%Y",
              "%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):   # ISO forms from cached CSVs
        try: return datetime.strptime(s, f)
        except ValueError: pass

def fiscal_idx(dt):
    return dt.month - 7 if dt.month >= 7 else dt.month + 5

# ------------------------------------------------------------- data access
# Some dept dbs (e.g. Philosophy) don't have the per-year "Current Year" tables;
# they only keep the "All Years" tables - same columns, plus prior years, tagged
# by a [Year] column like '25/26'. Read the All Years table and filter to the
# run's fiscal year for every dept: it is equivalent, for the fiscal year, to
# the Current Year table where both exist, and it is the only option where they
# don't. The cache is still written under the requested Current Year name so
# downstream scripts (sync_actuals.py) keep finding 'Expenditures Current Year.csv'.
CURRENT_YEAR_SOURCES = {
    "Expenditures Current Year":     "Expenditures All Years",
    "Expenditures FDN Current Year": "Expenditures FDN All Years",
    "Revenue Current Year":          "Revenue All Years",
    "Revenue FDN Current Year":      "Revenue FDN All Years",
}

def _write_cache(cache_dir, name, cols, rows):
    p = Path(cache_dir) / f"{name}.csv"
    p.parent.mkdir(parents=True, exist_ok=True)
    with open(p, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=cols)
        w.writeheader(); w.writerows(rows)

def _filter_fiscal_year(rows, table, fiscal_year):
    """Keep the selected fiscal year's rows from an Access source."""
    if rows and "Year" not in rows[0]:
        raise RuntimeError(f"[{table}] is missing its Year column")

    year = str(fiscal_year).strip()
    return [row for row in rows if str(row.get("Year") or "").strip() == year]

def _read_whole_table(
    db_path, table, cache_dir, cache_name, *, require_live=False
):
    """Return (cols, list[dict]) for one table. pyodbc on Windows; mdb-export
    fallback; pre-exported CSV fallback. Caches under <cache_name>.csv."""
    try:
        import pyodbc
        cn = pyodbc.connect(
            r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};DBQ=" + str(db_path))
        cur = cn.cursor()
        cur.execute(f"SELECT * FROM [{table}]")
        cols = [c[0] for c in cur.description]
        rows = [dict(zip(cols, row)) for row in cur.fetchall()]
        _write_cache(cache_dir, cache_name, cols, rows)   # cache for the other scripts
        return cols, rows
    except ImportError:
        pass
    csv_path = Path(cache_dir) / f"{cache_name}.csv"
    try:
        out = subprocess.run(["mdb-export", str(db_path), table],
                             capture_output=True, text=True, check=True).stdout
        csv_path.parent.mkdir(parents=True, exist_ok=True)
        csv_path.write_text(out)
    except (FileNotFoundError, subprocess.CalledProcessError) as exc:
        if require_live or not csv_path.exists():
            if isinstance(exc, FileNotFoundError):
                detail = "mdb-export was not found"
            else:
                detail = (exc.stderr or "").strip() or "mdb-export failed"
            raise RuntimeError(
                f"Could not read [{table}] from {db_path.name}: {detail}"
            ) from exc
    with open(csv_path, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        rows = list(reader)
        return (reader.fieldnames or []), rows

def read_table(db_path, table, cache_dir, fiscal_year=None, *, require_live=False):
    """Read a table and cache it under the name the sync script expects."""
    source = CURRENT_YEAR_SOURCES.get(table)
    if source and fiscal_year:
        cols, rows = _read_whole_table(
            db_path, source, cache_dir, cache_name=table,
            require_live=require_live,
        )
        rows = _filter_fiscal_year(rows, source, fiscal_year)
        _write_cache(cache_dir, table, cols, rows)
        return rows

    _, rows = _read_whole_table(
        db_path, table, cache_dir, cache_name=table,
        require_live=require_live,
    )
    return rows

# ------------------------------------------------------------- status
def dept_status(folder, db_file, fy, current_month_idx, *, cache=None):
    db = Path(folder) / db_file
    if not db.exists():
        return {"error": "Access db not found"}, None
    if db.with_suffix(".laccdb").exists():
        return {"error": "FILE IN USE (db open in Access)"}, None
    if cache is None:
        cache = Path(folder) / "export"
    staging = read_table(db, "Monthly Spending", cache)
    def nid(v):                      # normalize IDs: text, no stray whitespace
        return str(v or "").strip()
    coded_ids = set()
    for t in ("Expenditures Current Year", "Revenue Current Year",
              "Revenue FDN Current Year", "Expenditures FDN Current Year"):
        try:
            rows = read_table(db, t, cache, fiscal_year=fy)
        except Exception:
            continue                 # not every dept db has every table
        coded_ids |= {nid(r.get("Unique Exp ID")) for r in rows
                      if nid(r.get("Unique Exp ID"))
                      and str(r.get("Items") or "").strip()}
    
    per_month = defaultdict(lambda: [0, 0])
    for row in staging:
        date = parse_date(row.get("Transaction Date"))
        if date is None:
            return {"error": "Monthly Spending has an unreadable transaction date"}, cache

        end_year = date.year + (date.month >= 7)
        row_year = f"{(end_year - 1) % 100:02d}/{end_year % 100:02d}"
        if row_year != fy:
            continue

        month = fiscal_idx(date)
        per_month[month][0] += 1
        if nid(row.get("Unique Exp ID")) in coded_ids:
            per_month[month][1] += 1
    months, pending = {}, 0
    for i in range(current_month_idx + 1):
        d, c = per_month.get(i, [0, 0])
        if d == 0:          months[i] = "no activity"
        elif c == d:        months[i] = "Complete"
        elif c == 0:        months[i] = f"NOT STARTED ({d} pending)"
        else:               months[i] = f"In progress ({d-c} of {d} pending)"
        pending += d - c
    return {"months": months, "pending": pending,
            "ready": pending == 0}, cache

# ------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser()
    g = ap.add_mutually_exclusive_group(required=True)
    g.add_argument("--all", action="store_true")
    g.add_argument("--dept")
    ap.add_argument("--config", default="depts_config.csv")
    ap.add_argument("--fiscal-year", required=True)          # e.g. 25/26
    ap.add_argument("--through-month", required=True,
                    help="last closed month to expect coding for, e.g. APR")
    ap.add_argument("--status-only", action="store_true")
    ap.add_argument(
        "--prepare-review",
        metavar="PATH",
        help="Create a Review Workbook at PATH for the selected department",
    )
    ap.add_argument(
        "--access-file",
        type=Path,
        help="Access database to use for the selected department",
    )
    ap.add_argument("--force", action="store_true",
                    help="sync even if coding incomplete")
    ap.add_argument("--checklist", default="status_checklist.csv")
    ap.add_argument("--ifr-db", default="", help="central IFR balances .accdb")
    ap.add_argument("--fdn-db", default="", help="central Foundation .accdb")
    args = ap.parse_args()
    if args.access_file is not None:
        if not args.prepare_review or not args.dept:
            ap.error("--access-file requires --dept and --prepare-review")

        args.access_file = args.access_file.resolve()
        if (
            args.access_file.suffix.lower() != ".accdb"
            or not args.access_file.is_file()
        ):
            ap.error("--access-file must point to an existing .accdb file")
    if args.prepare_review and (not args.dept or args.status_only):
        ap.error("--prepare-review requires --dept and cannot be used with --status-only")

    if args.prepare_review and Path(args.prepare_review).exists():
        ap.error("--prepare-review needs a new output filename")

    cur_idx = FISCAL_MONTHS.index(args.through_month.upper())
    depts = list(csv.DictReader(open(args.config, newline="", encoding="utf-8-sig")))
    if args.dept:
        depts = [d for d in depts if d["dept"] == args.dept]
        if not depts:
            sys.exit(f"'{args.dept}' not in {args.config}")

    rows = []
    for d in depts:
        db_file = args.access_file or d["access_db"]
        review_cache = (
            Path(args.prepare_review).with_suffix(".data")
            if args.prepare_review
            else None
        )
        st, cache = dept_status(
            d["folder"], db_file, args.fiscal_year, cur_idx,
            cache=review_cache,
        )
        rec = {"dept": d["dept"]}
        if "error" in st:
            rec.update(status=st["error"], pending="", synced="NO")
            rows.append(rec); continue
        worst = ("Complete" if st["ready"] else
                 "; ".join(f"{FISCAL_MONTHS[i]}: {v}" for i, v in st["months"].items()
                           if v not in ("Complete", "no activity")))
        rec.update(status=worst or "Complete", pending=st["pending"])

        if not args.status_only and (st["ready"] or args.force):
            transaction_count = 0
            tables_to_export = TABLES + (ITEM_LISTINGS if args.prepare_review else [])
            for t in tables_to_export:
                exported = read_table(
                    Path(d["folder"]) / db_file,
                    t,
                    cache,
                    fiscal_year=args.fiscal_year,
                    require_live=bool(args.prepare_review),
                )
                if t in CURRENT_YEAR_SOURCES:
                    transaction_count += len(exported)

            if args.prepare_review and transaction_count == 0:
                sys.exit(
                    f"No Access transactions found for {d['dept']} "
                    f"in FY{args.fiscal_year}."
                )
            bal_args = []
            for flag, dbp, tkey in (("--state-balances", args.ifr_db, "ifr_balance_table"),
                                    ("--fdn-balances", args.fdn_db, "fdn_balance_table")):
                tname = (d.get(tkey) or "").strip()
                if dbp and tname:
                    try:
                        read_table(Path(dbp), tname, cache, require_live=bool(args.prepare_review))
                        bal_args += [flag, str(Path(cache) / f"{tname}.csv")]
                    except Exception as e:
                        print(f"  {d['dept']}: central balance table [{tname}] unreadable: {e}")
            wb = Path(d["folder"]) / d["workbook"]
            if args.prepare_review:
                out = Path(args.prepare_review)
                output_args = ["--review-out", str(out)]
            else:
                out = wb.with_name(wb.stem + "_updated.xlsx")
                output_args = ["--out", str(out)]
            ov_args = []
            ov_path = (d.get("overrides") or "").strip()
            if ov_path and Path(ov_path).exists():
                ov_args = ["--overrides", ov_path]
            r = subprocess.run(
                [sys.executable, str(Path(__file__).resolve().with_name("sync_actuals.py")),
                 "--workbook", str(wb), "--crosswalk", d["crosswalk"],
                 "--data-dir", str(cache), "--fiscal-year", args.fiscal_year,
                 *output_args,
                 "--dept-name", d["dept"], "--balances-folder", d["folder"],
                 *bal_args, *ov_args,
                 "--exceptions", str(Path(d["folder"]) / "exceptions.csv")],
                capture_output=True, text=True)
            rec["synced"] = "YES -> " + out.name if r.returncode == 0 \
                            else "FAILED: " + r.stderr.strip()[-80:]
        else:
            rec["synced"] = "NO" + ("" if args.status_only else " (coding incomplete)")
        rows.append(rec)

    with open(args.checklist, "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=["dept", "status", "pending", "synced"])
        w.writeheader(); w.writerows(rows)
    for r in rows:
        print(f"{r['dept']:<35} {r['status']:<45} synced: {r['synced']}")
    print(f"\nchecklist written: {args.checklist}")

if __name__ == "__main__":
    main()
