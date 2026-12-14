"""Expand a working copy of the Financial Planning template using desktop Excel."""

import re
import shutil
import subprocess
import sys
from pathlib import Path
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.utils.cell import get_column_letter


def plan_expansion(ws, row_plan, spans, slots, normalize, monthly_blocks):
    """Find each short section's insertion point and totals to rebuild."""
    operations = []
    for section, names in row_plan.items():
        existing = spans.get(section, {})
        prepared = slots.get(section, [])
        extra = sum(normalize(name) not in existing for name in names) - len(prepared)
        if extra <= 0:
            continue

        body = sorted(set(existing.values()) | set(prepared))
        if not body:
            raise RuntimeError(f"{section}: no detail row to use as a template")

        first = body[0]
        total = body[-1] + 1
        while total <= ws.max_row:
            label = normalize(ws.cell(total, 2).value)
            if label.startswith("total"):
                break
            if not label or ws.cell(total, 1).value in (None, ""):
                raise RuntimeError(f"{section}: could not identify its section total")
            total += 1
        if total > ws.max_row:
            raise RuntimeError(f"{section}: section total was not found")

        source = prepared[-1] if prepared else total - 1
        if ws.cell(source, 1).value in (None, ""):
            raise RuntimeError(f"{section}: the detail row has no item number")

        last_item = max(
            (int(c.value) for c in (ws.cell(r, 1) for r in range(first, total))
             if isinstance(c.value, (int, float)) and c.value > 0),
            default=0,
        )
        clear_columns = [
            cell.column_letter for cell in ws[source][1:]
            if cell.value is not None and cell.data_type != "f"
        ]
        if "B" not in clear_columns:
            clear_columns.append("B")

        sum_columns = []
        for cell in ws[total]:
            if cell.data_type != "f":
                continue
            col = cell.column_letter
            pattern = rf"=SUM\(\$?{col}\$?([0-9]+):\$?{col}\$?([0-9]+)\)"
            match = re.fullmatch(pattern, cell.value, re.IGNORECASE)
            if match and first <= int(match[1]) <= int(match[2]) < total:
                sum_columns.append(col)

        required = {
            get_column_letter(start + month)
            for start in monthly_blocks for month in range(12)
        }
        if not required.issubset(sum_columns):
            missing = ", ".join(sorted(required.difference(sum_columns)))
            raise RuntimeError(f"{section}: unsupported monthly subtotal formulas in {missing}")

        operations.append((total, extra, first, source, last_item, clear_columns, sum_columns))

    return sorted(operations, reverse=True)


def excel_script(operations):
    # Insert from bottom to top to keep the remaining coordinates stable.
    commands = []
    for total, extra, first, source, last_item, clear_columns, sum_columns in operations:
        end = total + extra - 1
        commands.extend([
            f'insert into range (range "{total}:{end}" of targetSheet) shift shift down',
            f'repeat with targetRow from {total} to {end}',
            f'copy range (range "{source}:{source}" of targetSheet) destination (range ((targetRow as text) & ":" & (targetRow as text)) of targetSheet)',
            f'set value of range ("A" & (targetRow as text)) of targetSheet to ({last_item} + targetRow - {total} + 1)',
        ])
        commands.extend(
            f'clear contents (range ("{col}" & (targetRow as text)) of targetSheet)'
            for col in clear_columns
        )
        commands.append("end repeat")
        commands.extend(
            f'set formula of range "{col}{end + 1}" of targetSheet to "=SUM({col}{first}:{col}{end})"'
            for col in sum_columns
        )

    instructions = "\n".join(commands)
    return f"""
on run argv
    set templatePath to item 1 of argv
    set sheetName to item 2 of argv
    with timeout of 180 seconds
        tell application id "com.microsoft.Excel"
            set planningBook to open workbook workbook file name templatePath update links do not update links
            try
                set targetSheet to worksheet sheetName of planningBook
                {instructions}
                save planningBook
            on error messageText number errorNumber
                close planningBook saving no
                error messageText number errorNumber
            end try
            close planningBook saving no
        end tell
    end timeout
end run
"""


def expand_with_windows_excel(path, sheet_name, operations):
    from win32com.client import DispatchEx

    excel = DispatchEx("Excel.Application")
    book = None
    try:
        excel.DisplayAlerts = False
        # Disable macros for files opened by this dedicated automation instance.
        excel.AutomationSecurity = 3
        book = excel.Workbooks.Open(str(path.resolve()), UpdateLinks=0, ReadOnly=False)
        sheet = book.Worksheets(sheet_name)

        for total, extra, first, source, last_item, clear_columns, sum_columns in operations:
            end = total + extra - 1
            sheet.Rows(f"{total}:{end}").Insert(Shift=-4121)
            for row in range(total, end + 1):
                sheet.Rows(source).Copy(Destination=sheet.Rows(row))
                sheet.Range(f"A{row}").Value = last_item + row - total + 1
                for col in clear_columns:
                    sheet.Range(f"{col}{row}").ClearContents()
            for col in sum_columns:
                sheet.Range(f"{col}{end + 1}").Formula = f"=SUM({col}{first}:{col}{end})"

        book.Save()
    except Exception as exc:
        raise RuntimeError(f"Excel could not expand the template: {exc}") from exc
    finally:
        try:
            if book is not None:
                book.Close(SaveChanges=False)
        finally:
            excel.Quit()


def expand_planning_template(template, temporary_folder, ws, row_plan, spans,
                             slots, normalize, monthly_blocks):
    """Return the original template or an Excel-expanded temporary copy."""
    operations = plan_expansion(ws, row_plan, spans, slots, normalize, monthly_blocks)
    if not operations:
        return Path(template)
    template = Path(template)
    expanded = Path(temporary_folder) / f"Expanded Planning Template{template.suffix.lower()}"
    shutil.copyfile(template, expanded)
    if sys.platform == "win32":
        expand_with_windows_excel(expanded, ws.title, operations)
    elif sys.platform == "darwin":
        result = subprocess.run(
            ["/usr/bin/osascript", "-e", excel_script(operations), str(expanded), ws.title],
            capture_output=True, text=True,
        )
        if result.returncode:
            detail = result.stderr.strip().splitlines()
            raise RuntimeError(
                f"Excel could not expand the template: {detail[-1] if detail else 'unknown error'}"
            )
    else:
        raise RuntimeError("Template expansion requires desktop Excel on Windows or macOS.")

    if template.suffix.lower() == ".xlsm":
        with ZipFile(template) as source, ZipFile(expanded) as copy:
            if "xl/vbaProject.bin" in source.namelist() and "xl/vbaProject.bin" not in copy.namelist():
                raise RuntimeError("Excel removed the VBA project while expanding the template.")

    workbook = load_workbook(expanded, read_only=True)
    try:
        sheet = workbook[ws.title]
        for total, extra, first, _, _, _, sum_columns in operations:
            shift = sum(count for earlier, count, *_ in operations if earlier < total)
            new_total = total + extra + shift
            for row in range(total + shift, new_total):
                if sheet.cell(row, 1).value is None or sheet.cell(row, 2).value not in (None, ""):
                    raise RuntimeError(f"Excel did not prepare the expected detail row {row}.")
            for col in sum_columns:
                target = f"{col}{new_total}"
                expected = f"=SUM({col}{first + shift}:{col}{new_total - 1})"
                if sheet[target].value != expected:
                    raise RuntimeError(f"Excel subtotal {target} should be {expected}.")
    finally:
        workbook.close()
    return expanded
