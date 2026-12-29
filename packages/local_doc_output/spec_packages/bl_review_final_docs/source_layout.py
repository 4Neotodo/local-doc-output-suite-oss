"""Resolve model-declared PL rows and repeated source positions in their original sheet."""
from copy import deepcopy

from openpyxl.cell.cell import MergedCell
from openpyxl.utils.cell import coordinate_from_string, column_index_from_string, get_column_letter
from openpyxl.utils.exceptions import CellCoordinatesException

PRICING = {"customs_amount", "customs_currency", "pricing_quantity",
           "pricing_unit", "complete_unit_price", "currency_decimals"}


MEASURES = ("pallet_count", "group_net_kg", "group_gross_kg", "group_cbm")
GROUP_BASES = {"carton", "single_product_pallet", "mixed_pallet"}
NOT_CARRIED = PRICING | {"quantity", "cartons", "customs_quantity", *MEASURES}


def present(value):
    return value is not None and value != ""


def _origin(ws, item):
    """The original cell a field cites, normalized to its merge anchor."""
    ref = item.get("ref") if isinstance(item, dict) else None
    try:
        column, row = coordinate_from_string(ref["cell"])
    except (TypeError, KeyError, ValueError, CellCoordinatesException):
        return None
    cell = _cell(ws, row, column)
    return cell.coordinate if cell is not None else None


def _text(ws, line, key):
    fields = line.get("fields") if isinstance(line.get("fields"), dict) else {}
    item = fields.get(key)
    if isinstance(item, dict) and present(item.get("value")):
        return str(item["value"]).strip()
    origin = _origin(ws, item)
    return str(ws[origin].value).strip() if origin and ws[origin].value is not None else None


def _cell(ws, number, column):
    if isinstance(column, str):
        column = column.strip()
        try:
            column = int(column) if column.isdecimal() else column_index_from_string(column)
        except ValueError:
            return None
    if type(column) is not int or not 1 <= column <= ws.max_column:
        return None
    coordinate = f"{get_column_letter(column)}{number}"
    cell = ws[coordinate]
    if isinstance(cell, MergedCell):
        for area in ws.merged_cells.ranges:
            if coordinate in area:
                return area.start_cell
    return cell


def _row_measure(ws, number, spec):
    if not isinstance(spec, dict):
        return None
    cell = _cell(ws, number, spec.get("column"))
    if cell is None or cell.value is None:
        return None
    item = {k: v for k, v in spec.items() if k not in {"column", "divide_by", "part", "separator"}}
    item["ref"] = {"sheet": ws.title, "cell": cell.coordinate}
    if "part" in spec:
        part, separator = spec["part"], spec.get("separator")
        if not isinstance(cell.value, str) or not isinstance(separator, str) or not separator or type(part) is not int:
            return None
        segments = cell.value.split(separator)
        if not 1 <= part <= len(segments):
            return None
        item["value"] = segments[part - 1].strip()
    if "divide_by" in spec:
        count = _cell(ws, number, spec["divide_by"])
        if count is None or count.value is None:
            return None
        item["divide_by"] = {"ref": {"sheet": ws.title, "cell": count.coordinate}}
    return item


def _group_position(ws, item):
    ref = item.get("ref") if isinstance(item, dict) and item.get("confirmed") is not False else None
    if not isinstance(ref, dict):
        return None
    sheet = ref.get("sheet", ws.title)
    if sheet != ws.title:
        return (sheet, ref.get("cell"))
    cell = _origin(ws, item)
    return (sheet, cell) if cell is not None else None


def _existing_group(anchored, row):
    assessment = anchored[row].get("customs_assessment")
    return assessment.get("physical_group") if isinstance(assessment, dict) else None


def _set_group_assessment(result, ws, ref, basis, label):
    claim = {"value": label or f"{ws.title}!{ref['cell']}", "ref": ref}
    if basis not in GROUP_BASES:
        result.setdefault("physical_group", claim)
        return
    existing = result.get("physical_group")
    old_position = _group_position(ws, existing)
    new_position = (ws.title, ref["cell"])
    old_basis = result.get("pack_basis")
    old_kind = old_basis.get("value") if isinstance(old_basis, dict) and old_basis.get("confirmed") is not False else None
    if (isinstance(old_kind, str) and old_kind in GROUP_BASES and old_kind != basis
            or old_position is not None and old_position != new_position):
        # Contradictory structured evidence stays unbound and the existing C1 notice applies.
        result.pop("physical_group", None)
        result.pop("pack_basis", None)
        return
    name = existing.get("value") if isinstance(existing, dict) else None
    if old_position != new_position or name != claim["value"]:
        result["physical_group"] = claim
    result["pack_basis"] = {"value": basis, "ref": ref}


def _bind_rows(doc, layout, ws):
    numbers = layout.get("rows")
    if not isinstance(numbers, list):
        return
    goods = {i for i in numbers if type(i) is int and 1 <= i <= ws.max_row}
    rows = doc.setdefault("customs_rows", [])
    if not isinstance(rows, list):
        return
    anchored = {}
    for row in rows:
        if isinstance(row, dict) and isinstance(row.get("anchor"), dict):
            anchor = row["anchor"]
            if anchor.get("sheet", ws.title) == ws.title and type(anchor.get("row")) is int:
                anchored[anchor["row"]] = row
    for n in sorted(goods):
        if n not in anchored:
            row = {"anchor": {"sheet": ws.title, "row": n}, "fields": {}}
            rows.append(row)
            anchored[n] = row

    columns = layout.get("columns", {})
    for n in sorted(goods):
        line = anchored[n]
        fields = line.setdefault("fields", {})
        if not isinstance(fields, dict) or not isinstance(columns, dict):
            continue
        for key, col in columns.items():
            if not isinstance(key, str):
                continue
            if isinstance(col, dict):
                # A fact stated once for the whole column, e.g. the currency in "Amount(RMB)".
                # Its text is still checked against this cited cell when bound.
                ref = col.get("ref")
                if isinstance(ref, dict) and isinstance(ref.get("cell"), str) and present(col.get("value")):
                    fields[key] = {"value": col["value"], "ref": {"sheet": ws.title, "cell": ref["cell"]}}
                continue
            if col is True:
                prior = doc.get("customs_columns")
                col = prior.get(key) if isinstance(prior, dict) else None
            cell = _cell(ws, n, col)
            if cell is None:
                continue
            # Only explicitly selected layout roles are authoritative on these rows.
            if cell.value is None:
                fields.pop(key, None)
            else:
                item = {"ref": {"sheet": ws.title, "cell": cell.coordinate}}
                if cell.data_type != "f":
                    item["value"] = str(cell.value)
                fields[key] = item

    # A value written once in a vertical merge is the original value of every goods row it covers.
    # Prices, quantities and group totals are counted elsewhere and never repeated this way.
    vertical = {area.start_cell.coordinate: area for area in ws.merged_cells.ranges if area.max_row > area.min_row}
    for n in sorted(goods):
        fields = anchored[n].get("fields")
        for key, item in list(fields.items()) if isinstance(fields, dict) else ():
            ref = item.get("ref") if isinstance(item, dict) else None
            if key in NOT_CARRIED or not isinstance(ref, dict) or ref.get("sheet", ws.title) != ws.title:
                continue
            area = vertical.get(ref.get("cell"))
            for m in range(area.min_row, area.max_row + 1) if area else ():
                other = anchored[m].get("fields") if m in goods else None
                if m != n and isinstance(other, dict) and key not in other:
                    other[key] = deepcopy(item)

    claimed = {}
    group_measures = {}
    conflicts = set()
    members_of = {}
    groups = layout.get("groups")
    for group in groups if isinstance(groups, list) else ():
        if not isinstance(group, dict) or not isinstance(group.get("ref"), dict):
            continue
        ref = group["ref"]
        cell_name = ref.get("cell")
        if ref.get("sheet", ws.title) != ws.title or not isinstance(cell_name, str) or not cell_name:
            continue
        try:
            column_name, n = coordinate_from_string(cell_name)
            col = column_index_from_string(column_name)
        except (ValueError, TypeError, KeyError, CellCoordinatesException):
            continue
        if n < 1 or n > ws.max_row:
            continue
        first = _cell(ws, n, col)
        if first is None or first.value is None:
            continue
        region = next((area for area in ws.merged_cells.ranges if area.start_cell.coordinate == first.coordinate), None)
        # The model chose this physical group anchor. A multi-row merged anchor is the physical
        # group itself; otherwise the anchor row plus explicit rows that carry no other anchor.
        members = group.get("rows")
        if region is not None and region.max_row > region.min_row:
            members = range(region.min_row, region.max_row + 1)
        elif isinstance(members, (list, tuple, range)):
            members = [n, *members]
        else:
            members = (n,)
        for i in members:
            if type(i) is not int or i not in goods:
                continue
            own = _cell(ws, i, col)
            if own is not None and own.value is not None and own.coordinate != first.coordinate:
                continue
            basis = group.get("basis")
            claim = (first.coordinate, basis if isinstance(basis, str) else None)
            if i in claimed and claimed[i] != claim:
                conflicts.add(i)
            claimed[i] = claim
            for key in MEASURES:
                item = group.get(key)
                if isinstance(item, dict) and isinstance(item.get("ref"), dict):
                    group_measures.setdefault(claim, {}).setdefault(key, []).append(item)
    for n, claim in claimed.items():
        if n not in conflicts:
            members_of.setdefault(claim, []).append(n)
        else:
            assessment = anchored[n].get("customs_assessment")
            if isinstance(assessment, dict):
                assessment.pop("physical_group", None)
                assessment.pop("pack_basis", None)
    label_anchors, anchor_labels = {}, {}
    for (anchor, basis), members in members_of.items():
        if basis not in GROUP_BASES:
            continue
        for i in members:
            existing = _existing_group(anchored, i)
            label = existing.get("value") if isinstance(existing, dict) else None
            if isinstance(label, str) and label.strip() and _group_position(ws, existing) == (ws.title, anchor):
                label_anchors.setdefault(label, set()).add(anchor)
                anchor_labels.setdefault(anchor, set()).add(label)
    unique_labels = {}
    for anchor, labels in anchor_labels.items():
        if len(labels) == 1:
            label, = labels
            if len(label_anchors[label]) == 1:
                unique_labels[anchor] = label

    for (anchor, basis), rows in members_of.items():
        ref = {"sheet": ws.title, "cell": anchor}
        if basis == "single_product_pallet" and len({_text(ws, anchored[i], "customer_model") for i in rows}) > 1:
            basis = None  # one product per pallet cannot hold several original models
        # A group total counts once: one shared cell for all members, or the only member's own cell.
        member_fields = [f for i in rows if isinstance(f := anchored[i].get("fields"), dict)]
        # 模型可把组总值直接挂在组声明上；仍只转交其原格引用给既有取值绑定。
        # 03 真实回答把4托引用B18放在group.pallet_count，旧代码丢弃了该引用。
        for key, items in group_measures.get((anchor, basis), {}).items():
            origins = {_origin(ws, item) for item in items}
            if len(origins) == 1 and None not in origins:
                for fields in member_fields:
                    fields.setdefault(key, deepcopy(items[0]))
        for key in MEASURES:
            cells = {_origin(ws, f[key]) for f in member_fields if key in f}
            if len(rows) > 1 and len(cells) > 1:
                for f in member_fields:
                    f.pop(key, None)
        for i in rows:
            result = anchored[i].setdefault("customs_assessment", {})
            if not isinstance(result, dict):
                continue
            _set_group_assessment(result, ws, ref, basis, unique_labels.get(anchor))

    cartons = layout.get("cartons")
    gathered = {}  # 同一行的装量、重量、尺寸可以分几组给出，合成一条单箱观察
    for pattern in cartons if isinstance(cartons, list) else ():
        if not isinstance(pattern, dict) or not isinstance(pattern.get("fields"), dict):
            continue
        applicable = pattern.get("rows", numbers)
        if not isinstance(applicable, list):
            continue
        for n in applicable:
            if type(n) is not int or n not in goods:
                continue
            fields = {k: value for k, spec in pattern["fields"].items()
                      if (value := _row_measure(ws, n, spec)) is not None}
            if not fields:
                continue
            line = anchored[n]
            if n not in gathered:
                existing = line.get("packing_observations") or []
                if isinstance(existing, dict):
                    existing = [existing]
                if not isinstance(existing, list):
                    continue
                cartons_on_row = [o for o in existing if isinstance(o, dict) and o.get("basis") == "carton"]
                if len(cartons_on_row) > 1:
                    continue  # 列声明没有指明属于这一行的哪一种单箱。
                if not cartons_on_row:
                    cartons_on_row = [{"basis": "carton", "fields": {}}]
                    line["packing_observations"] = [*existing, *cartons_on_row]
                gathered[n] = cartons_on_row[0].setdefault("fields", {})
            if isinstance(gathered[n], dict):
                for key, value in fields.items():
                    gathered[n].setdefault(key, value)


def _same_sheet_pl_rows(doc, numbers, sheet, ws):
    goods = {n for n in numbers if type(n) is int and 1 <= n <= ws.max_row}
    rows = []
    for row in doc.get("customs_rows") or ():
        anchor = row.get("anchor") if isinstance(row, dict) else None
        if (not isinstance(anchor, dict) or anchor.get("sheet", sheet) != sheet
                or type(anchor.get("row")) is not int or anchor["row"] not in goods):
            continue
        shared = deepcopy(row)
        shared.pop("id", None)
        shared["fields"] = {key: value for key, value in (shared.get("fields") or {}).items() if key not in PRICING}
        rows.append(shared)
    return rows


def _bind_po_pricing(doc, layout, ws):
    # The PO may declare columns only for its existing, explicitly identified items.
    # A column correction does not add goods or overwrite a separately declared price.
    numbers, columns = layout.get("rows"), layout.get("columns")
    if ws.title != doc.get("sheet") or not isinstance(numbers, list) or not isinstance(columns, dict):
        return
    selected = {n for n in numbers if type(n) is int}
    rows = {}
    duplicates = set()
    for item in doc.get("customs_rows") or ():
        anchor = item.get("anchor") if isinstance(item, dict) else None
        if (not isinstance(anchor, dict) or anchor.get("sheet", ws.title) != ws.title
                or type(n := anchor.get("row")) is not int or n not in selected):
            continue
        if n in rows:
            duplicates.add(n)
        rows[n] = item
    prices = {}
    for key, column in columns.items():
        if key not in PRICING and key not in {'pi_reference', 'pi_ref_header', 'pi_number', 'customer_model'}:
            continue
        if isinstance(column, dict):
            ref = column.get("ref")
            if (column.get("confirmed") is False or not isinstance(ref, dict)
                    or ref.get("sheet", ws.title) != ws.title):
                continue
        prices[key] = column
    eligible = rows.keys() - duplicates
    if not eligible or not prices:
        return
    work = {"customs_columns": doc.get("customs_columns")}
    _bind_rows(work, {"rows": list(eligible), "columns": prices}, ws)
    for pricing in work.get("customs_rows", ()):
        row_number = pricing["anchor"]["row"]
        fields = rows[row_number].get("fields")
        if not isinstance(fields, dict):
            continue
        for key, item in pricing["fields"].items():
            if key == "customs_amount":
                try:
                    _, value_row = coordinate_from_string(item["ref"]["cell"])
                except (TypeError, ValueError, CellCoordinatesException):
                    continue
                if value_row != row_number:
                    # A vertically merged amount must never be repeated.
                    continue
            fields.setdefault(key, item)


def bind_invoice_pricing_columns(doc, layout, source):
    sheet = doc.get('sheet')
    workbook = source.workbook
    columns = layout.get('columns')
    if (workbook is None or sheet not in workbook.sheetnames or layout.get('sheet', sheet) != sheet
            or not isinstance(columns, dict)):
        return
    pricing = {key: value for key, value in columns.items() if key in PRICING or key in {'pi_reference', 'pi_ref_header'}}
    if pricing:
        _bind_rows(doc, {'rows': layout.get('rows'), 'columns': pricing}, workbook[sheet])


def apply_pl_layout(documents, source, *, cargo_aliases=None):
    if source.workbook is None:
        return documents
    fixed = list(documents)
    for invoice_index, doc in enumerate(documents, 1):
        if not isinstance(doc, dict) or not isinstance(doc.get("pl_layout"), dict):
            continue
        layout = doc["pl_layout"]
        sheet = layout.get("sheet", doc.get("sheet"))
        if not isinstance(sheet, str) or sheet not in source.workbook.sheetnames:
            continue
        if doc.get("role") == "purchase_order":
            _bind_po_pricing(doc, layout, source.workbook[sheet])
            continue
        if doc.get("role") == "pl":
            target = doc
        elif doc.get("role") == "invoice":
            # A PL layout explicitly selects the same physical goods for a second role.
            # Shared row facts survive; invoice prices, headers and totals keep their source role.
            columns = layout.get("columns")
            if isinstance(columns, dict) and set(columns) & PRICING:
                layout = {**layout, "columns": {k: v for k, v in columns.items() if k not in PRICING}}
                if sheet == doc.get("sheet"):
                    _bind_rows(doc, {"rows": layout.get("rows"),
                                     "columns": {k: v for k, v in columns.items() if k in PRICING or k in {'pi_reference', 'pi_ref_header'}}},
                               source.workbook[sheet])
            # A new PL derived from another invoice is not an explicit model
            # choice for this invoice, even when both source blocks share a sheet.
            same = [v for v in documents if isinstance(v, dict) and v.get("role") == "pl" and v.get("sheet") == sheet]
            views_on_sheet = sum(
                isinstance(other, dict) and other.get("role") == "invoice"
                and isinstance(other.get("pl_layout"), dict)
                and other["pl_layout"].get("sheet", other.get("sheet")) == sheet
                for other in documents
            ) if same else 0
            if len(same) > 1 or (same and views_on_sheet > 1):
                continue
            numbers = layout.get("rows")
            if not isinstance(numbers, list) or not any(type(i) is int and 1 <= i <= source.workbook[sheet].max_row for i in numbers):
                continue
            shared_rows = (_same_sheet_pl_rows(doc, numbers, sheet, source.workbook[sheet])
                           if sheet == doc.get("sheet") else [])
            if same:
                target = same[0]
                if shared_rows and not target.get("customs_rows"):
                    target["customs_rows"] = shared_rows
            else:
                target = {"role": "pl", "sheet": sheet, "customs_rows": shared_rows, "fields": {},
                          "customs_columns": deepcopy(doc.get("customs_columns", {}))}
                # 同页合一表的物理表头也属于派生PL；不从相邻页或文件名推断。
                if sheet == doc.get("sheet"):
                    target["c1_header"] = deepcopy(doc.get("c1_header", {}))
                    pl_headers = {"pl_date", "port_of_loading", "final_destination", "final_destination_country",
                                  "trade_term", "trade_place", "bottom_marks", "bottom_brand", "container_seal",
                                  "container_type"}
                    target["fields"] = {k: deepcopy(v) for k, v in doc.get("fields", {}).items()
                                        if k in pl_headers}
                # The declared header belongs to this physical table, not its Invoice role.
                if sheet == doc.get("sheet") and "customs_header_row" in doc:
                    target["customs_header_row"] = deepcopy(doc["customs_header_row"])
                fixed.append(target)
                if cargo_aliases is not None and sheet == doc.get("sheet"):
                    cargo_aliases[id(target)] = invoice_index
        else:
            continue
        if "customs_header_row" not in target and "customs_header_row" in layout:
            target["customs_header_row"] = deepcopy(layout["customs_header_row"])
        _bind_rows(target, layout, source.workbook[sheet])
    return fixed


MASTER_ROLES = ("product_master", "packaging_master", "factory_master")
_MASTER_REQUIRED_CONTENT = {
    "product_master": frozenset({
        "product_name", "customs_unit", "hs_code", "material", "use",
        "supply_place", "customer_model", "english_description", "customs_model",
    }),
    "packaging_master": frozenset({"pack_term", "packaging"}),
    "factory_master": frozenset({"factory_code", "factory"}),
}


def _col_index(ws, column):
    if isinstance(column, dict):
        column = column.get("column", column.get("col"))
    if isinstance(column, str):
        column = column.strip()
        try:
            column = int(column) if column.isdecimal() else column_index_from_string(column)
        except ValueError:
            return None
    if type(column) is int and 1 <= column <= ws.max_column:
        return column
    return None


def _expand_row_specs(ws, layout):
    selected = set()
    rows = layout.get("rows")
    if isinstance(rows, list):
        for n in rows:
            if type(n) is int and 1 <= n <= ws.max_row:
                selected.add(n)
    ranges = layout.get("row_ranges")
    if (isinstance(ranges, list) and len(ranges) == 2
            and all(type(x) is int for x in ranges)):
        ranges = [ranges]
    if isinstance(ranges, list):
        for span in ranges:
            if (isinstance(span, list) and len(span) == 2
                    and all(type(x) is int for x in span)):
                lo, hi = max(1, span[0]), min(ws.max_row, span[1])
                if lo <= hi:
                    selected.update(range(lo, hi + 1))
    excluded = set()
    header_row = layout.get("header_row", layout.get("customs_header_row"))
    if type(header_row) is int:
        excluded.add(header_row)
    excl = layout.get("exclude_rows")
    if isinstance(excl, list):
        for item in excl:
            if type(item) is int:
                excluded.add(item)
            elif (isinstance(item, list) and len(item) == 2
                  and all(type(x) is int for x in item)):
                excluded.update(range(item[0], item[1] + 1))
    return sorted(selected - excluded)


def _cell_display_text(source, ws, cell):
    val = cell.value
    if isinstance(val, str) and val.startswith("="):
        fact = getattr(source, "facts", {}).get((ws.title, cell.coordinate))
        if fact is not None and fact.value_text is not None:
            if fact.value_type == "STRING":
                import json
                try:
                    return json.loads(fact.value_text).strip()
                except ValueError:
                    return str(fact.value_text).strip()
            if fact.value_type in {"DATE", "DATETIME"}:
                return fact.value_text[:10]
            return str(fact.value_text).strip()
        return ""
    if val is None:
        return ""
    return str(val).strip()


def _master_layouts(doc):
    layouts = []
    single = doc.get("master_layout")
    if isinstance(single, dict):
        layouts.append(single)
    elif isinstance(single, list):
        layouts.extend(item for item in single if isinstance(item, dict))
    many = doc.get("master_layouts")
    if isinstance(many, list):
        layouts.extend(item for item in many if isinstance(item, dict))
    return layouts


def _shared_factory_columns(ws, layout):
    columns = layout.get('columns')
    if not isinstance(columns, dict):
        return None
    code = _col_index(ws, columns.get('factory_code'))
    return code if code is not None and code == _col_index(ws, columns.get('factory')) else None


def master_layout_feedback(doc, source, index=0):
    role = str(doc.get("role") or "").lower()
    if role not in MASTER_ROLES or source.workbook is None:
        return []
    layouts = _master_layouts(doc)
    if not layouts:
        return []
    errors = []
    for layout in layouts:
        sheet = layout.get("sheet", doc.get("sheet"))
        if not isinstance(sheet, str) or sheet not in source.workbook.sheetnames:
            errors.append(dict(document=index + 1, role=role, master_layout=layout,
                               problem="master_layout.sheet 不存在，请填写当前工作簿实际工作表名。"))
            continue
        ws = source.workbook[sheet]
        cols = layout.get("columns")
        if not isinstance(cols, dict) or not cols:
            errors.append(dict(document=index + 1, role=role, sheet=sheet,
                               problem="master_layout.columns 不能为空，请列出实际业务字段列字母或列号。"))
            continue
        bad_cols = [k for k, spec in cols.items() if _col_index(ws, spec) is None]
        if bad_cols:
            errors.append(dict(document=index + 1, role=role, sheet=sheet, bad_columns=bad_cols,
                               problem="master_layout.columns 存在超出工作表范围或无法解析的列声明，请修正列名与列号。"))
        rows = _expand_row_specs(ws, layout)
        if not rows:
            errors.append(dict(document=index + 1, role=role, sheet=sheet,
                               problem="master_layout 的 rows / row_ranges 未覆盖任何有效数据行，请核对起止行号。"))
        elif (column := _shared_factory_columns(ws, layout)) is not None:
            independently_bound = {}
            for entry in doc.get('customs_rows') or ():
                anchor = entry.get('anchor', {}) if isinstance(entry, dict) else {}
                if anchor.get('sheet') != sheet or anchor.get('row') not in rows:
                    continue
                fields = entry.get('fields') or {}
                try:
                    factory, factory_ref = source.field_value(fields.get('factory'), sheet=sheet)
                    code, code_ref = source.field_value(fields.get('factory_code'), sheet=sheet)
                except (KeyError, TypeError, ValueError):
                    continue
                independently_bound[anchor['row']] = bool(factory and code and (factory_ref != code_ref or factory != code))
            if all(independently_bound.get(row) for row in rows):
                continue
            header = next(({'ref': {'sheet': sheet, 'cell': cell.coordinate}, 'value': cell.value}
                           for row in range(min(rows) - 1, 0, -1)
                           if (cell := ws.cell(row, column)).value not in (None, '')), None)
            errors.append(dict(document=index + 1, role=role, sheet=sheet, master_layout=layout,
                **({'shared_factory_column_header': header} if header else {}),
                problem='基础档把工厂名和工厂代码均按同一整列采用，不能用同一整格值视作两个角色。'
                        '按上面的原表头及实际原格判断；若只有名字，保留名字并在columns撤回factory_code。'
                        '同格确有两份可分别回读的值时，把各自原文和原格分开给在相应customs_rows字段。'))
    return errors


def apply_master_layout(documents, source):
    """A1: 基础档按列回读生成 customs_rows。严禁对非合并普通空白格向下继承，占位空行不产生伪品项。"""
    if source.workbook is None:
        return documents
    fixed = list(documents)
    for doc in fixed:
        if not isinstance(doc, dict):
            continue
        role = str(doc.get("role") or "").lower()
        if role not in MASTER_ROLES:
            continue
        layouts = _master_layouts(doc)
        if not layouts:
            continue
        existing_rows = doc.get("customs_rows") if isinstance(doc.get("customs_rows"), list) else []
        by_anchor = {}
        for row in existing_rows:
            if isinstance(row, dict) and isinstance(row.get("anchor"), dict):
                a = row["anchor"]
                if isinstance(a.get("sheet"), str) and type(a.get("row")) is int:
                    by_anchor[(a["sheet"], a["row"])] = row
        required_keys = _MASTER_REQUIRED_CONTENT[role]
        for layout in layouts:
            sheet = layout.get("sheet", doc.get("sheet"))
            if not isinstance(sheet, str) or sheet not in source.workbook.sheetnames:
                continue
            ws = source.workbook[sheet]
            cols = layout.get("columns")
            if not isinstance(cols, dict) or not cols:
                continue
            resolved_cols = {k: idx for k, spec in cols.items() if isinstance(k, str) and (idx := _col_index(ws, spec)) is not None}
            if _shared_factory_columns(ws, layout) is not None:
                resolved_cols.pop('factory_code', None)
            if not resolved_cols:
                continue
            # 显式声明的组范围：仅针对明确列出的 groups 和列，绝不对普通空白格向下继承。
            group_overrides = {}
            for group in layout.get("groups") or []:
                if not isinstance(group, dict):
                    continue
                ref = group.get("ref")
                g_rows = group.get("rows")
                if not isinstance(ref, dict) or not isinstance(g_rows, list):
                    continue
                try:
                    col_x, anchor_row = coordinate_from_string(ref.get("cell", ""))
                except (TypeError, ValueError, CellCoordinatesException):
                    continue
                anchor_cell = _cell(ws, anchor_row, col_x)
                if anchor_cell is None:
                    continue
                anchor_text = _cell_display_text(source, ws, anchor_cell)
                if not anchor_text:
                    continue
                target_fields = group.get("fields")
                if not isinstance(target_fields, list) or not target_fields:
                    target_fields = [k for k, cidx in resolved_cols.items() if cidx == anchor_cell.column]
                valid_g_rows = [n for n in g_rows if type(n) is int and 1 <= n <= ws.max_row]
                if not valid_g_rows or not target_fields:
                    continue
                span = [min(anchor_cell.row, min(valid_g_rows)), max(anchor_cell.row, max(valid_g_rows))]
                for r in valid_g_rows:
                    for key in target_fields:
                        if isinstance(key, str) and key in resolved_cols:
                            group_overrides[(r, key)] = (anchor_text, anchor_cell.coordinate, span)

            for r in _expand_row_specs(ws, layout):
                row_fields = {}
                for key, col_idx in resolved_cols.items():
                    cell = _cell(ws, r, col_idx)
                    val_txt = _cell_display_text(source, ws, cell) if cell is not None else ""
                    if val_txt and cell is not None:
                        row_fields[key] = {"value": val_txt, "ref": {"sheet": sheet, "cell": cell.coordinate}}
                    elif (r, key) in group_overrides:
                        g_val, g_coord, span = group_overrides[(r, key)]
                        row_fields[key] = {
                            "value": g_val,
                            "ref": {"sheet": sheet, "cell": g_coord},
                            "block_rows": span,
                        }
                if not (required_keys & set(row_fields)):
                    continue  # 只有工厂名/编号而无品项内容的占位行不产生伪品项
                key = (sheet, r)
                if key in by_anchor:
                    merged = by_anchor[key].setdefault("fields", {})
                    for k, v in row_fields.items():
                        merged.setdefault(k, v)
                else:
                    new_row = {"anchor": {"sheet": sheet, "row": r}, "fields": row_fields}
                    existing_rows.append(new_row)
                    by_anchor[key] = new_row
        doc["customs_rows"] = existing_rows
    return fixed
