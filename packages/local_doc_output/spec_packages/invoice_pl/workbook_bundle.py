"""Join independently verified sheets without a float precision round-trip."""
from copy import copy
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
import xml.etree.ElementTree as ET
from openpyxl import Workbook, load_workbook
from .invoice_workbook import _worksheet_part, _worksheet_cells, _X


def _copy_style(source, target):
    # StyleArray IDs belong to a workbook. Register the actual components in
    # the destination instead of copying source-local IDs.
    for name in ("font", "fill", "border", "alignment", "protection", "number_format"):
        setattr(target, name, copy(getattr(source, name)))


def combine(paths, output):
    book = Workbook(); book.remove(book.active)
    exact = {}
    for path in paths:
        source = load_workbook(path)
        if len(source.worksheets) != 1:
            raise ValueError("source bundle member must contain one worksheet")
        ws = source.active
        target = book.create_sheet(ws.title)
        with ZipFile(path) as archive:
            _, sheet = _worksheet_part(archive, ws.title)
            exact[ws.title] = {coord: ET.tostring(cell) for coord, cell in _worksheet_cells(sheet).items()
                               if cell.get("t", "n") == "n" and cell.find(_X + "v") is not None}
        for row in ws:
            for cell in row:
                dest = target.cell(cell.row, cell.column, cell.value)
                _copy_style(cell, dest); dest.comment = copy(cell.comment)
                if cell.hyperlink: dest._hyperlink = copy(cell.hyperlink)
                dest.data_type = cell.data_type
        for origin, destination in ((ws.row_dimensions, target.row_dimensions), (ws.column_dimensions, target.column_dimensions)):
            for key, value in origin.items():
                dimension = copy(value)
                dimension.parent = target
                dimension._style = None
                if value.has_style: _copy_style(value, dimension)
                destination[key] = dimension
        for area in ws.merged_cells.ranges: target.merge_cells(str(area))
        for key in ("page_setup", "page_margins", "print_options", "sheet_properties", "sheet_format"):
            setattr(target, key, copy(getattr(ws, key)))
        target.print_area = ws.print_area
        target.print_title_rows = ws.print_title_rows
        target.freeze_panes = ws.freeze_panes
        for img in ws._images: target.add_image(img)
        source.close()
    raw = BytesIO(); book.save(raw); book.close(); raw.seek(0)
    replacements = {}
    with ZipFile(raw) as archive:
        for title, numbers in exact.items():
            part, sheet = _worksheet_part(archive, title, expected_titles=tuple(exact))
            for row in sheet.find(_X + "sheetData"):
                for cell in list(row):
                    if cell.get("r") in numbers:
                        original = ET.fromstring(numbers[cell.get("r")])
                        # Preserve the newly assigned style IDs from the combined book.
                        original.attrib.pop("s", None)
                        if cell.get("s") is not None: original.set("s", cell.get("s"))
                        row.remove(cell); row.append(original)
                row[:] = sorted(row, key=lambda c: (len(c.get("r", "").rstrip("0123456789")), c.get("r", "").rstrip("0123456789")))
            replacements[part] = ET.tostring(sheet, encoding="utf-8", xml_declaration=True).replace(b"\r", b"&#13;")
        with output.open("xb") as handle, ZipFile(handle, "w", ZIP_DEFLATED) as result:
            for info in archive.infolist(): result.writestr(info, replacements.get(info.filename, archive.read(info.filename)))


def single_sheet_copy(path, title, output):
    """Losslessly isolate a declared sheet for the existing strict verifier."""
    from .invoice_workbook import _xml, _P, _R
    with ZipFile(path) as archive:
        _worksheet_part(archive, title, expected_titles=("INVOICE", "PACKING LIST"))
        root = _xml(archive.read("xl/workbook.xml"))
        sheets = root.find(_X + "sheets")
        removed_ids = []
        for item in list(sheets):
            if item.get("name") != title:
                removed_ids.append(item.get(_R + "id")); sheets.remove(item)
        # Defined print names retain their selected sheet binding.
        selected_index = 0 if title == "INVOICE" else 1
        definitions = root.find(_X + "definedNames")
        if definitions is not None:
            for item in list(definitions):
                if item.get("localSheetId") is not None and item.get("localSheetId") != str(selected_index):
                    definitions.remove(item)
                elif item.get("localSheetId") is not None: item.set("localSheetId", "0")
        relations = _xml(archive.read("xl/_rels/workbook.xml.rels"))
        for item in list(relations):
            if item.get("Id") in removed_ids: relations.remove(item)
        changes = {"xl/workbook.xml": ET.tostring(root, encoding="utf-8"),
                   "xl/_rels/workbook.xml.rels": ET.tostring(relations, encoding="utf-8")}
        with output.open("xb") as handle, ZipFile(handle, "w", ZIP_DEFLATED) as result:
            for info in archive.infolist(): result.writestr(info, changes.get(info.filename, archive.read(info.filename)))
