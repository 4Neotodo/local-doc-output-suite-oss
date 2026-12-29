"""Extend the validated purpose-three candidate. Preserve unrelated OOXML parts."""

from copy import copy
from decimal import Decimal
from io import BytesIO
from math import ceil
from pathlib import Path
from posixpath import normpath, join
from xml.dom import minidom
from xml.etree import ElementTree as ET
from zipfile import ZipFile, ZIP_DEFLATED

from openpyxl import load_workbook
from openpyxl.utils.cell import get_column_letter, range_boundaries
from .exchange_data import BLUE, DETAIL, DETAIL_SHEET, DETAIL_MAGIC, HEADER_SHEET, HEADER_MAGIC, VISIBLE, customs_rows
from .workbooks import _units

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
DOCREL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKGREL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
SHEET_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
SEMANTIC_KEYS = dict(
    zip(
        VISIBLE,
        (
            "po_number",
            "factory",
            "product_name",
            "customs_unit",
            "customs_amount",
            "customs_currency",
            "supply_place",
            "hs_code",
            "material",
            "use",
            "brand_status",
            "brand",
            "packaging",
            "customs_model",
        ),
    )
)


def elements(parent, tag=None):
    return [
        n for n in parent.childNodes if n.nodeType == n.ELEMENT_NODE and (tag is None or n.localName == tag)
    ]


def child(parent, tag, attrs=()):
    qualified = f"{parent.prefix}:{tag}" if parent.prefix else tag
    node = parent.ownerDocument.createElementNS(parent.namespaceURI, qualified)
    for k, v in dict(attrs).items():
        node.setAttribute(k, str(v))
    parent.appendChild(node)
    return node


def xml_bytes(doc):
    return doc.toxml(encoding="utf-8")


def _exchange_widths(headers):
    if headers == ("字段", "值", "来源"):
        return (22, 60, 72)
    widths = {
        "行ID": 28, "PL行号": 10, "来源引用": 48, "客户产品型号": 26,
        "英文描述": 48, "产品数量": 18, "箱数": 14, "包装组ID": 28,
        "包装组托数": 16, "报关数量": 18, "报关金额": 24,
        "金额作用范围": 48, "共享计价组ID": 28, "报关区块ID": 28,
        "待补与冲突": 72, "字段来源": 60,
    }
    return tuple(widths.get(name, 20) for name in headers)


def matrix_xml(matrix, styles=()):
    # No shared-string table or dependent external parts; all data are literal.
    sheet = ET.Element("worksheet", {"xmlns": MAIN})
    width = max(map(len, matrix))
    ET.SubElement(sheet, "dimension", {"ref": f"A1:{get_column_letter(width)}{len(matrix)}"})
    widths = _exchange_widths(matrix[1])
    columns = ET.SubElement(sheet, "cols")
    for i, size in enumerate(widths, 1):
        ET.SubElement(columns, "col", {"min": str(i), "max": str(i),
                                      "width": str(size), "customWidth": "1"})
    data = ET.SubElement(sheet, "sheetData")
    for i, fields in enumerate(matrix, 1):
        lines = max((sum(max(1, ceil(_units(line) / max(1, (size - 2) * 0.8)))
                         for line in ("" if value is None else str(value)).split("\n"))
                     for value, size in zip(fields, widths)), default=1)
        height = min(400, max(32 if i == 2 else 20, lines * 14 + 6))
        row = ET.SubElement(data, "row", {"r": str(i), "ht": str(height), "customHeight": "1"})
        for j, value in enumerate(fields, 1):
            if value is None or value == "":
                continue
            cell = ET.SubElement(row, "c", {"r": f"{get_column_letter(j)}{i}"})
            if styles:
                cell.set("s", str(styles[1 if i <= 2 else 0]))
            if isinstance(value, (Decimal, int)) and not isinstance(value, bool):
                if isinstance(value, Decimal) and not value.is_finite():
                    raise ValueError("交换表不能输出非有限数值")
                ET.SubElement(cell, "v").text = str(value)
            else:
                string = str(value)
                if len(string) > 32767:
                    raise ValueError("交换表字段超过 Excel 长度")
                cell.set("t", "inlineStr")
                ET.SubElement(ET.SubElement(cell, "is"), "t", {"xml:space": "preserve"}).text = string
    return ET.tostring(sheet, encoding="utf-8", xml_declaration=True)


def _original_right_edge(source, ws):
    # A drawing/control may occupy otherwise empty cells. Retain the original
    # boundary unless its placement is already represented by ordinary cells.
    if ws.title in source.noncell_visual_sheets:
        return ws.max_column
    cells = (cell.column for cell in ws._cells.values()
             if cell.value is not None or cell.comment or cell.hyperlink)
    merges = (area.max_col for area in ws.merged_cells.ranges)
    return max(1, max(cells, default=1), max(merges, default=1))


def _visible_values(member, first):
    for name in VISIBLE:
        if name in {"采购PO", "工厂简称"} and not member.get("_show_procurement", True):
            value = None
        elif name == "报关金额":
            value = first.get("_block_amount") if member is first else None
        else:
            value = member.get(name) if name not in BLUE or member is first else None
        yield name, value


def visible_plan(source, documents, rows, blocks):
    """Use complete_workbook for validated visible field patches, returning merge/style instructions."""
    columns_by_sheet, header_by_sheet, previous_by_sheet = {}, {}, {}
    for doc in documents:
        if doc.get("source_id") != source.source_id or doc.get("role") != "pl" or not doc.get("customs_rows"):
            continue
        for sheet in {r["anchor"]["sheet"] for r in doc["customs_rows"]}:
            ws = source.workbook[sheet]
            header = doc.get("customs_header_row")
            if type(header) is not int or not (1 <= header <= ws.max_row):
                raise ValueError("未确定报关扩展表头行")
            original_edge = _original_right_edge(source, ws)
            print_edge = (
                max((area.max_col for area in ws.print_area.ranges), default=original_edge)
                if hasattr(ws.print_area, "ranges")
                else original_edge
            )
            if isinstance(ws.print_area, str) and ws.print_area:
                from openpyxl.worksheet.print_settings import PrintArea

                print_edge = max(a.max_col for a in PrintArea.from_string(ws.print_area).ranges)
            # If this is a trusted, previously emitted C1 file, the complete fixed
            # visible header sequence outside the print area can be reused on re-entry.
            previous = {}
            if DETAIL_SHEET in source.workbook.sheetnames:
                exchange = source.workbook[DETAIL_SHEET]
                if (
                    exchange["A1"].value == DETAIL_MAGIC
                    and exchange["B1"].value == "v1"
                    and tuple(exchange.cell(2, j).value for j in range(1, exchange.max_column + 1)) == DETAIL
                ):
                    variants = [
                        tuple(k for k in VISIBLE if k not in omitted)
                        for omitted in (set(), {"采购PO"}, {"工厂简称"}, {"采购PO", "工厂简称"})
                    ]
                    matches = []
                    for start in range(print_edge + 1, ws.max_column + 1):
                        for keys in variants:
                            if (
                                start + len(keys) - 1 <= ws.max_column
                                and tuple(ws.cell(header, start + j).value for j in range(len(keys))) == keys
                            ):
                                candidate = dict(zip(keys, range(start, start + len(keys))))
                                if not any(
                                    all(other.get(k) == v for k, v in candidate.items()) for other in matches
                                ):
                                    matches.append(candidate)
                    if len(matches) > 1:
                        raise ValueError("原报关扩展表头重复")
                    previous = matches[0] if matches else {}
                    if previous:
                        _, old_blocks = customs_rows(
                            [dict(zip(DETAIL, values)) for values in exchange.iter_rows(min_row=3, values_only=True)],
                            source.workbook.sheetnames)
                        previous_by_sheet[sheet] = (previous, {
                            (member["PL行号"], field): value
                            for group in old_blocks for member in group if member["PL工作表"] == sheet
                            for field, value in _visible_values(member, group[0])
                        })
            # Original PO/factory/remark text belongs to the customer. When every source
            # row is backed by the very same original column, A3 owns its display.
            owned = set()
            from openpyxl.utils.cell import coordinate_to_tuple

            sheet_rows = [r for r in doc["customs_rows"] if r["anchor"]["sheet"] == sheet]
            for label in ("采购PO", "工厂简称"):
                key = SEMANTIC_KEYS[label]
                declared = (doc.get("customs_columns") or {}).get(key)
                own_columns = []
                for r in sheet_rows:
                    items = r.get("fields", {}).get(key, [])
                    if not isinstance(items, list):
                        items = [items]
                    positions = set()
                    for item in items:
                        if (
                            not isinstance(item, dict)
                            or item.get("confirmed") is False
                            or not item.get("value")
                        ):
                            continue
                        ref = item.get("ref", {})
                        coords = ref.get("cells") or [ref.get("cell")]
                        if ref.get("sheet", sheet) != sheet:
                            continue
                        for coord in coords:
                            if not isinstance(coord, str):
                                continue
                            ri, ci = coordinate_to_tuple(coord)
                            if ri == r["anchor"]["row"]:
                                c = ws._cells.get((ri, ci))
                                if c and str(item["value"]) in str(c.value or ""):
                                    positions.add(ci)
                    own_columns.append(positions)
                common = set.intersection(*own_columns) if own_columns else set()
                if len(common) == 1 and (declared is None or declared in common):
                    owned.add(label)
            cols = {}
            declared = doc.get("customs_columns") or {}
            # An extracted source column name cannot authorize writing into
            # an original column, even beyond the input's print area.
            blank_limit = max(original_edge, print_edge)
            reusable = {name: previous[name] for name in previous if name not in owned}
            for name in VISIBLE:
                column = declared.get(SEMANTIC_KEYS[name])
                if (name not in owned and name not in reusable and type(column) is int
                        and blank_limit < column <= ws.max_column):
                    reusable[name] = column
            reserved = set(reusable.values())
            last = max(original_edge, print_edge)
            for name in VISIBLE:
                if name in owned:
                    continue
                existing = reusable.get(name)
                if (
                    type(existing) is int
                    and print_edge < existing <= ws.max_column
                    and existing not in cols.values()
                ):
                    cols[name] = existing
                else:
                    last += 1
                    while last in reserved:
                        last += 1
                    if last > 16384:
                        raise ValueError("报关扩展超出 Excel 列上限")
                    cols[name] = last
            if sheet in columns_by_sheet and (
                cols != columns_by_sheet[sheet][0] or header != header_by_sheet[sheet]
            ):
                raise ValueError("同一 PL 表头或列含义不唯一")
            columns_by_sheet[sheet] = (cols, print_edge, original_edge)
            header_by_sheet[sheet] = header
    patches, decoration = [], {}

    def write(sheet, row, name, value):
        ws = source.workbook[sheet]
        cols, edge, original_last = columns_by_sheet[sheet]
        if name not in cols:
            return
        column = cols[name]
        cell = f"{get_column_letter(column)}{row}"
        # Do not instantiate cells on the source workbook: max_column controls the print boundary.
        before = ws._cells.get((row, column))
        orig = "" if before is None or before.value is None else str(before.value)
        new = "" if value is None else str(value)
        previous, old_values = previous_by_sheet.get(sheet, ({}, {}))
        if name in previous and previous[name] == column and row != header_by_sheet[sheet]:
            expected = old_values.get((row, name))
            if ((before is not None and (before.comment or before.hyperlink))
                    or (orig != new and orig != ("" if expected is None else str(expected)))):
                raise ValueError(f"已有报关扩展单元格 {sheet}!{cell} 含用户修改，未覆盖")
        if orig != new:
            patches.append(
                dict(
                    source_id=source.source_id,
                    target_file=source.name,
                    sheet=sheet,
                    cell=cell,
                    field=name,
                    old=orig,
                    new=new,
                    sources="C1 原行",
                    status="待写入",
                    reason="报关用途打印区外扩展",
                    _patch=dict(
                        sheet=sheet,
                        cell=cell,
                        before=orig,
                        prefix="",
                        suffix="",
                        replacement=new,
                        protected_ranges=[],
                        party_blocks=[],
                        customs_extension=True,
                        original_max_column=original_last,
                        print_boundary=edge,
                    ),
                )
            )
        decoration.setdefault(sheet, {"cells": {}, "merges": set(), "edge": edge, "columns": cols})["cells"][
            cell
        ] = (name in BLUE, new)

    for sheet, header in header_by_sheet.items():
        for name in VISIBLE:
            write(sheet, header, name, name)
    for group in blocks:
        first, last = group[0], group[-1]
        sheet = first["PL工作表"]
        if sheet not in columns_by_sheet:
            raise ValueError("没有可确定的 PL 报关扩展列位")
        if any(r["PL行号"] == header_by_sheet[sheet] for r in group):
            raise ValueError("货物行与报关扩展表头重叠")
        for member in group:
            for name, value in _visible_values(member, first):
                write(sheet, member["PL行号"], name, value)
        if len(group) > 1:
            for name in BLUE:
                col = get_column_letter(columns_by_sheet[sheet][0][name])
                decoration[sheet]["merges"].add(f"{col}{first['PL行号']}:{col}{last['PL行号']}")
    return patches, decoration


def _styles(raw):
    doc = minidom.parseString(raw)
    fills = elements(doc.documentElement, "fills")[0]
    xfs = elements(doc.documentElement, "cellXfs")[0]
    cache = {}

    def selected(old_style, blue):
        key = (old_style, blue)
        if key in cache:
            return cache[key]
        rgb = "FFDDEBF7" if blue else "FFFFF2CC"
        fill_id = None
        for i, fill in enumerate(elements(fills, "fill")):
            pattern = elements(fill, "patternFill")
            if pattern and pattern[0].getAttribute("patternType") == "solid":
                fg = elements(pattern[0], "fgColor")
                if fg and fg[0].getAttribute("rgb") == rgb:
                    fill_id = i
                    break
        if fill_id is None:
            fill_id = len(elements(fills, "fill"))
            fill = child(fills, "fill")
            child(child(fill, "patternFill", {"patternType": "solid"}), "fgColor", {"rgb": rgb})
            fills.setAttribute("count", str(fill_id + 1))
        bases = elements(xfs, "xf")
        if old_style < 0 or old_style >= len(bases):
            raise ValueError("原扩展单元格样式索引无效")
        new = bases[old_style].cloneNode(True)
        new.setAttribute("fillId", str(fill_id))
        new.setAttribute("applyFill", "1")
        # 扩展列统一：左对齐、垂直居中、自动换行（列宽固定，见 _fix_widths）。
        for old in elements(new, "alignment"):
            new.removeChild(old)
        align = new.ownerDocument.createElement("alignment")
        for key, value in (("horizontal", "left"), ("vertical", "center"), ("wrapText", "1")):
            align.setAttribute(key, value)
        new.insertBefore(align, new.firstChild)
        new.setAttribute("applyAlignment", "1")
        for i, existing in enumerate(bases):
            if existing.toxml() == new.toxml():
                cache[key] = i
                return i
        idx = len(bases)
        xfs.appendChild(new)
        xfs.setAttribute("count", str(idx + 1))
        cache[key] = idx
        return idx

    return doc, selected


def _exchange_styles(doc):
    """Append independent exchange formats; never edit a customer style/font."""
    fonts = elements(doc.documentElement, "fonts")[0]
    xfs = elements(doc.documentElement, "cellXfs")[0]

    def retain_unique(parent, node):
        items = elements(parent, node.localName)
        for index, existing in enumerate(items[:-1]):
            if existing.toxml() == node.toxml():
                parent.removeChild(node)
                return index
        parent.setAttribute("count", str(len(items)))
        return len(items) - 1

    result = []
    for bold in (False, True):
        font = child(fonts, "font")
        if bold:
            child(font, "b")
        child(font, "sz", {"val": 10})
        child(font, "name", {"val": "微软雅黑"})
        child(font, "family", {"val": 2})
        child(font, "charset", {"val": 134})
        font_id = retain_unique(fonts, font)
        xf = child(xfs, "xf", {"numFmtId": 0, "fontId": font_id, "fillId": 0,
                               "borderId": 0, "xfId": 0, "applyFont": 1, "applyAlignment": 1,
                               "applyNumberFormat": 1, "applyFill": 1, "applyBorder": 1})
        child(xf, "alignment", {"vertical": "center" if bold else "top", "wrapText": 1})
        result.append(retain_unique(xfs, xf))
    return tuple(result)


EXTENSION_WIDTHS = {"采购PO": 24, "工厂简称": 11, "报关品名": 16, "报关单位": 9, "报关金额": 14, "币种": 7,
                    "货源地": 11, "海关编码": 13, "材质": 11, "用途": 14, "品牌状态": 10, "品牌名称": 11,
                    "包装方式": 11, "报关型号": 20}


def _fix_widths(doc, root, columns):
    """扩展列固定列宽；原有列的宽度定义不动，只把跨到扩展列的区段拆开。"""
    wanted = {index: EXTENSION_WIDTHS.get(name, 14) for name, index in columns.items()}
    sections = elements(root, "cols")
    if sections:
        cols = sections[0]
    else:
        cols = doc.createElement("cols")
        root.insertBefore(cols, elements(root, "sheetData")[0])
    pieces = []
    for node in elements(cols, "col"):
        low, high = int(node.getAttribute("min")), int(node.getAttribute("max"))
        cols.removeChild(node)
        start = low
        for index in sorted(i for i in wanted if low <= i <= high):
            if start < index:
                pieces.append((start, index - 1, node))
            pieces.append((index, index, node))
            start = index + 1
        if start <= high:
            pieces.append((start, high, node))
    present_columns = {low for low, high, _ in pieces if low == high}
    pieces.extend((index, index, None) for index in wanted if index not in present_columns)
    for low, high, origin in sorted(pieces, key=lambda item: item[0]):
        node = origin.cloneNode(True) if origin is not None else doc.createElement("col")
        node.setAttribute("min", str(low))
        node.setAttribute("max", str(high))
        if low == high and low in wanted:
            node.setAttribute("width", str(wanted[low]))
            node.setAttribute("customWidth", "1")
            for name in ("hidden", "bestFit", "collapsed"):
                if node.hasAttribute(name):
                    node.removeAttribute(name)
        cols.appendChild(node)


def _decorate(raw, spec, style_id):
    # Verify that the earlier patch completed or preserved an equal numeric value.
    doc = minidom.parseString(raw)
    root = doc.documentElement
    from openpyxl.utils.cell import coordinate_to_tuple

    sheet_data = elements(root, "sheetData")[0]
    rows = {int(node.getAttribute("r")): node for node in elements(sheet_data, "row")}
    for coord, (blue, _) in spec["cells"].items():
        ri, ci = coordinate_to_tuple(coord)
        if ci <= spec["edge"] or ri not in rows:
            raise ValueError("报关着色范围越过原打印边界或原行")
        parent = rows[ri]
        existing = elements(parent, "c")
        node = next((c for c in existing if c.getAttribute("r") == coord), None)
        if node is None:
            node = child(parent, "c", {"r": coord})
            later = next((c for c in existing if coordinate_to_tuple(c.getAttribute("r"))[1] > ci), None)
            if later:
                parent.insertBefore(node, later)
        if spec.get("write_visible"):
            if elements(node, "f") or node.getAttribute("t") in {"e", "d", "b"}:
                raise ValueError("原报关扩展含公式、错误值、日期或布尔值，保留原件")
            value = spec["cells"][coord][1]
            if len(value) > 32767:
                raise ValueError("报关扩展文字超过 Excel 长度")
            for content in list(node.childNodes):
                if content.nodeType == content.ELEMENT_NODE and content.localName not in {"v", "is"}:
                    raise ValueError("原报关扩展含无法保真覆盖的附加内容")
                node.removeChild(content)
            if value:
                node.setAttribute("t", "inlineStr")
                literal = child(child(node, "is"), "t", {"xml:space": "preserve"})
                literal.appendChild(doc.createTextNode(value))
            elif node.hasAttribute("t"):
                node.removeAttribute("t")
        node.setAttribute("s", str(style_id(int(node.getAttribute("s") or "0"), blue)))
    if spec.get("old_merges"):
        for old_section in elements(root, "mergeCells"):
            for old in elements(old_section, "mergeCell"):
                if old.getAttribute("ref") in spec["old_merges"] - spec["merges"]:
                    old_section.removeChild(old)
            remaining = elements(old_section, "mergeCell")
            if remaining:
                old_section.setAttribute("count", str(len(remaining)))
            else:
                root.removeChild(old_section)
    if spec["merges"]:
        sections = elements(root, "mergeCells")
        merge = sections[0] if sections else None
        if merge is None:
            merge = child(root, "mergeCells")
            # ECMA-376 worksheet sequence. Keep all original siblings and their precedence.
            before = {
                "phoneticPr",
                "conditionalFormatting",
                "dataValidations",
                "hyperlinks",
                "printOptions",
                "pageMargins",
                "pageSetup",
                "headerFooter",
                "rowBreaks",
                "colBreaks",
                "customProperties",
                "cellWatches",
                "ignoredErrors",
                "smartTags",
                "drawing",
                "legacyDrawing",
                "legacyDrawingHF",
                "picture",
                "oleObjects",
                "controls",
                "webPublishItems",
                "tableParts",
                "extLst",
            }
            later = next((x for x in elements(root) if x.localName in before), None)
            if later:
                root.insertBefore(merge, later)
        current = {n.getAttribute("ref") for n in elements(merge, "mergeCell")}
        for region in sorted(spec["merges"] - current):
            col, lo, right, hi = range_boundaries(region)
            if col != right or col <= spec["edge"]:
                raise ValueError("蓝色区块只能在扩展列纵向合并")
            for old in current:
                left, top, right, bottom = range_boundaries(old)
                if left <= col <= right and lo <= bottom and hi >= top:
                    raise ValueError("新版蓝色区块与已有合并范围重叠")
            child(merge, "mergeCell", {"ref": region})
            current.add(region)
        merge.setAttribute("count", str(len(current)))
    _fix_widths(doc, root, spec["columns"])
    dimensions = elements(root, "dimension")
    if spec.get("write_visible") and dimensions:
        from .workbooks import _expanded_dimension

        dims = dimensions[0]
        dims.setAttribute("ref", _expanded_dimension(dims.getAttribute("ref"), spec["cells"]))
    return xml_bytes(doc)


def _previous_merges(book, title, columns):
    """Only treat the exact blue merges described by a prior v1 row/block map as owned."""
    if DETAIL_SHEET not in book.sheetnames:
        return set()
    sh = book[DETAIL_SHEET]
    if sh["A1"].value != DETAIL_MAGIC or sh["B1"].value != "v1" or tuple(c.value for c in sh[2]) != DETAIL:
        return set()
    groups = {}
    for cells in sh.iter_rows(min_row=3, values_only=True):
        r = dict(zip(DETAIL, cells))
        if r["PL工作表"] == title and r["报关区块ID"] and type(r["PL行号"]) is int:
            groups.setdefault(r["报关区块ID"], []).append(r["PL行号"])
    old = set()
    for numbers in groups.values():
        if len(numbers) > 1 and numbers == list(range(numbers[0], numbers[-1] + 1)):
            for key in BLUE:
                col = get_column_letter(columns[key])
                old.add(f"{col}{numbers[0]}:{col}{numbers[-1]}")
    return old


def _set_print_area(wb, title, sheet_index, bounds):
    from openpyxl.utils.cell import quote_sheetname

    definitions = elements(wb.documentElement, "definedNames")
    if definitions:
        defs = definitions[0]
    else:
        defs = child(wb.documentElement, "definedNames")
        later = next(
            (
                n
                for n in elements(wb.documentElement)
                if n.localName
                in {
                    "calcPr",
                    "oleSize",
                    "customWorkbookViews",
                    "pivotCaches",
                    "smartTagPr",
                    "smartTagTypes",
                    "webPublishing",
                    "fileRecoveryPr",
                    "webPublishObjects",
                    "extLst",
                }
            ),
            None,
        )
        if later:
            wb.documentElement.insertBefore(defs, later)
    for area in elements(defs, "definedName"):
        if area.getAttribute("name") == "_xlnm.Print_Area" and area.getAttribute("localSheetId") == str(sheet_index):
            defs.removeChild(area)
    area = child(defs, "definedName", {"name": "_xlnm.Print_Area", "localSheetId": sheet_index})
    area.appendChild(wb.createTextNode(f"{quote_sheetname(title)}!{bounds}"))


def write_exchange(candidate, rows, header, decoration=None, *, write_visible=False):
    """Take a completed candidate with its header/field patches; replace only after verification."""
    tables = {
        DETAIL_SHEET: [(DETAIL_MAGIC, "v1"), DETAIL, *[tuple(r.get(k) for k in DETAIL) for r in rows]],
        HEADER_SHEET: [(HEADER_MAGIC, "v1"), ("字段", "值", "来源"), *header],
    }
    original = Path(candidate).read_bytes()
    stream = BytesIO()
    with ZipFile(BytesIO(original)) as archive:
        names = set(archive.namelist())
        if len(names) != len(archive.namelist()) or any(n.startswith("_xmlsignatures/") for n in names):
            raise ValueError("原工作簿含重复部件或文档签名，无法安全添加交换表")
        wb = minidom.parseString(archive.read("xl/workbook.xml"))
        rel = minidom.parseString(archive.read("xl/_rels/workbook.xml.rels"))
        ct = minidom.parseString(archive.read("[Content_Types].xml"))
        sheets = elements(wb.documentElement, "sheets")[0]
        existing = elements(sheets, "sheet")
        titles = [n.getAttribute("name") for n in existing]
        rels = {n.getAttribute("Id"): n for n in elements(rel.documentElement, "Relationship")}

        def part(node):
            ref = rels[node.getAttributeNS(DOCREL, "id")]
            target = ref.getAttribute("Target")
            if (
                ref.getAttribute("TargetMode") == "External"
                or ref.getAttribute("Type") != DOCREL + "/worksheet"
            ):
                raise ValueError("交换或扩展目标不是内部工作表")
            path = normpath(target.lstrip("/") if target.startswith("/") else join("xl", target))
            if not path.startswith("xl/") or path not in names:
                raise ValueError("工作表关系越界或不存在")
            return path

        nextid = max((int(n.getAttribute("sheetId")) for n in existing), default=0) + 1
        matrices = {}
        replacements = {}
        append = {}
        st, style_id = _styles(archive.read("xl/styles.xml"))
        exchange_styles = _exchange_styles(st)
        inputbook = load_workbook(BytesIO(original), read_only=False, data_only=False)
        try:
            for title, matrix in tables.items():
                match = [
                    node for node in existing if node.getAttribute("name").casefold() == title.casefold()
                ]
                if match:
                    node = match[0]
                    sheet = inputbook[node.getAttribute("name")]
                    actual = tuple(sheet.cell(2, j).value for j in range(1, sheet.max_column + 1))
                    if (
                        sheet.title != title
                        or sheet["A1"].value != matrix[0][0]
                        or sheet["B1"].value != "v1"
                        or actual != matrix[1]
                    ):
                        raise ValueError("原工作簿同名表未通过 C1 v1 身份核验，保留原表")
                    path = part(node)
                    old = minidom.parseString(archive.read(path))
                    new = minidom.parseString(matrix_xml(matrix, exchange_styles))
                    for tag in ("dimension", "cols", "sheetData"):
                        before = elements(old.documentElement, tag)
                        incoming = old.importNode(elements(new.documentElement, tag)[0], True)
                        if before:
                            old.documentElement.replaceChild(incoming, before[0])
                        elif tag == "cols":
                            old.documentElement.insertBefore(incoming, elements(old.documentElement, "sheetData")[0])
                    replacements[path] = xml_bytes(old)
                else:
                    ridnum = 1
                    while f"rId{ridnum}" in rels:
                        ridnum += 1
                    rid = f"rId{ridnum}"
                    fileno = 1
                    while f"xl/worksheets/sheet{fileno}.xml" in names | set(append):
                        fileno += 1
                    path = f"xl/worksheets/sheet{fileno}.xml"
                    node = child(sheets, "sheet", {"name": title, "sheetId": nextid})
                    nextid += 1
                    node.setAttribute("xmlns:r", DOCREL)
                    node.setAttributeNS(DOCREL, "r:id", rid)
                    rels[rid] = child(
                        rel.documentElement,
                        "Relationship",
                        {"Id": rid, "Type": DOCREL + "/worksheet", "Target": path.removeprefix("xl/")},
                    )
                    child(ct.documentElement, "Override", {"PartName": "/" + path, "ContentType": SHEET_TYPE})
                    append[path] = matrix_xml(matrix, exchange_styles)
                # Exclude exchange data from whole-workbook printing without hiding it in the workbook.
                # The final Excel cell lies outside both fixed-width exchange tables.
                node.setAttribute("state", "visible")
                _set_print_area(wb, title, elements(sheets, "sheet").index(node), "$XFD$1048576")
                matrices[title] = matrix
            replacements["xl/workbook.xml"] = xml_bytes(wb)
            if append:
                replacements.update(
                    {
                        "xl/_rels/workbook.xml.rels": xml_bytes(rel),
                        "[Content_Types].xml": xml_bytes(ct),
                    }
                )
            if decoration:
                for title, spec in decoration.items():
                    ws = inputbook[title]
                    old_merges = _previous_merges(inputbook, title, spec["columns"])
                    # Do not hide original business cells inside an unrelated merge.
                    for match in ws.merged_cells.ranges:
                        if (
                            match.max_col > spec["edge"]
                            and str(match) not in old_merges
                            and str(match) not in spec["merges"]
                            and any(coord in match for coord in spec["cells"])
                        ):
                            raise ValueError("原有合并不属于已校验的报关区块")
                    if not write_visible:
                        for cell, (_, expected) in spec["cells"].items():
                            actual = ws[cell]
                            if (
                                actual.data_type == "f"
                                or ("" if actual.value is None else str(actual.value)) != expected
                            ):
                                raise ValueError(f"报关可见扩展没有完整写入：{title}!{cell}")
                    if write_visible and not ws.print_area:

                        _set_print_area(wb, title, titles.index(title),
                                        f"$A$1:${get_column_letter(spec['edge'])}${ws.max_row}")
                        replacements["xl/workbook.xml"] = xml_bytes(wb)
                    path = part(next(n for n in existing if n.getAttribute("name") == title))
                    replacements[path] = _decorate(
                        archive.read(path),
                        dict(spec, write_visible=write_visible, old_merges=old_merges),
                        style_id,
                    )
            replacements["xl/styles.xml"] = xml_bytes(st)
        finally:
            inputbook.close()
        with ZipFile(stream, "w", ZIP_DEFLATED) as out:
            out.comment = archive.comment
            for info in archive.infolist():
                out.writestr(copy(info), replacements.get(info.filename, archive.read(info.filename)))
            for path, raw in append.items():
                out.writestr(path, raw)
        stream.seek(0)
        with ZipFile(stream) as out:
            if set(out.namelist()) != names | set(append) or any(
                out.read(k) != archive.read(k) for k in names - set(replacements)
            ):
                raise ValueError("C1 新增授权以外的部件发生变化")
    data = stream.getvalue()
    check = load_workbook(BytesIO(data), read_only=True, data_only=False)
    try:
        if check.sheetnames != titles + [name for name in tables if name not in titles]:
            raise ValueError("工作表顺序改变")
        for name, matrix in tables.items():
            for cells, expected in zip(check[name].iter_rows(), matrix, strict=True):
                vals = tuple(c.value for c in cells[: len(expected)])
                for v, e in zip(vals, expected, strict=True):
                    # matrix_xml writes Decimal literals directly; openpyxl's float
                    # conversion cannot verify their original decimal precision.
                    if not isinstance(e, Decimal) and v != (None if e == "" else e):
                        raise ValueError("C1 字段回读不符")
                if any(c.data_type == "f" for c in cells):
                    raise ValueError("C1 交换表不得含公式")
    finally:
        check.close()
    import os, tempfile
    from local_doc_output.phase_b.workspaces import replace_file

    fd, name = tempfile.mkstemp(prefix=".c1-", suffix=".xlsx", dir=Path(candidate).parent)
    try:
        with os.fdopen(fd, "wb") as out:
            out.write(data)
        replace_file(Path(name), Path(candidate))
    finally:
        Path(name).unlink(missing_ok=True)
    import hashlib

    return {"size_bytes": len(data), "sha256": hashlib.sha256(data).hexdigest()}
