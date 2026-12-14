"""Write planning values while preserving Excel features in the template."""

from math import isfinite
from pathlib import Path, PurePosixPath
from tempfile import NamedTemporaryFile
from xml.dom import minidom
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.utils.cell import coordinate_from_string, column_index_from_string


SPREADSHEET = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
DOCUMENT_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def children(node, name):
    return [
        child for child in node.childNodes
        if child.nodeType == child.ELEMENT_NODE and child.localName == name
    ]


def cell_column(node):
    column, _ = coordinate_from_string(node.getAttribute("r"))
    return column_index_from_string(column)


def patch_sheet(xml, changes):
    sheet = minidom.parseString(xml)
    sheet_data = children(sheet.documentElement, "sheetData")[0]
    rows = {int(row.getAttribute("r")): row for row in children(sheet_data, "row")}
    for cell in sorted(changes, key=lambda cell: (cell.row, cell.column)):
        row = rows.get(cell.row)
        if row is None:
            raise RuntimeError(f"{cell.parent.title}!{cell.coordinate} has no prepared template row")

        cells = children(row, "c")
        target = next((item for item in cells if item.getAttribute("r") == cell.coordinate), None)
        if target is None:
            target = sheet.createElementNS(SPREADSHEET, "c")
            target.setAttribute("r", cell.coordinate)
            after = next((item for item in cells if cell_column(item) > cell.column), None)
            if after is None:
                after = next(iter(children(row, "extLst")), None)
            row.insertBefore(target, after)
        if children(target, "f"):
            raise RuntimeError(f"{cell.parent.title}!{cell.coordinate} contains a template formula")

        for name in ("v", "is"):
            for item in children(target, name):
                target.removeChild(item)
        if target.hasAttribute("t"):
            target.removeAttribute("t")

        value = cell.value
        if value is None:
            continue
        if isinstance(value, str) and cell.data_type != "f":
            target.setAttribute("t", "inlineStr")
            inline = sheet.createElementNS(SPREADSHEET, "is")
            text = sheet.createElementNS(SPREADSHEET, "t")
            text.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve")
            text.appendChild(sheet.createTextNode(value))
            inline.appendChild(text)
            target.insertBefore(inline, next(iter(children(target, "extLst")), None))
        elif type(value) in (int, float) and isfinite(value):
            number = sheet.createElementNS(SPREADSHEET, "v")
            number.appendChild(sheet.createTextNode(str(value)))
            target.insertBefore(number, next(iter(children(target, "extLst")), None))
        else:
            raise RuntimeError(f"Unsupported value at {cell.parent.title}!{cell.coordinate}")
    return sheet.toxml(encoding="utf-8")


def save_planning_workbook(template_path, updated, output_path):
    """Copy the original package and replace only changed worksheet values."""
    output_path = Path(output_path)
    if output_path.resolve() == Path(template_path).resolve():
        raise RuntimeError("The final workbook must have a different path from the template")
    original = load_workbook(template_path, read_only=True)
    try:
        with ZipFile(template_path) as source:
            workbook = minidom.parseString(source.read("xl/workbook.xml"))
            relations = minidom.parseString(source.read("xl/_rels/workbook.xml.rels"))
            targets = {
                item.getAttribute("Id"): item.getAttribute("Target")
                for item in children(relations.documentElement, "Relationship")
            }
            replacements = {}
            for item in workbook.getElementsByTagNameNS(SPREADSHEET, "sheet"):
                name = item.getAttribute("name")
                sheet = updated[name]
                changes = []
                for row in original[name].iter_rows(
                    max_row=sheet.max_row, max_col=sheet.max_column, values_only=True
                ):
                    # The streamed template rows are compared below by coordinate.
                    changes.append(row)
                edited = [
                    cell for row in sheet.iter_rows() for cell in row
                    if cell.value != changes[cell.row - 1][cell.column - 1]
                ]
                if edited:
                    target = targets[item.getAttributeNS(DOCUMENT_REL, "id")]
                    part = target.lstrip("/") if target.startswith("/") else str(PurePosixPath("xl") / target)
                    replacements[part] = patch_sheet(source.read(part), edited)

            if replacements:
                calculation = children(workbook.documentElement, "calcPr")
                if calculation:
                    calculation[0].setAttribute("fullCalcOnLoad", "1")
                    replacements["xl/workbook.xml"] = workbook.toxml(encoding="utf-8")

            with NamedTemporaryFile(dir=output_path.parent, suffix=".xlsx", delete=False) as temp:
                temporary_path = Path(temp.name)
            try:
                with ZipFile(temporary_path, "w") as output:
                    for entry in source.infolist():
                        contents = replacements.get(entry.filename)
                        if contents is None:
                            contents = source.read(entry)
                        output.writestr(entry, contents)
                temporary_path.replace(output_path)
            finally:
                temporary_path.unlink(missing_ok=True)
    finally:
        original.close()
