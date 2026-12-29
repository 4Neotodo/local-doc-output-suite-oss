"""Reconcile confirmed source-owned facts; never parse source cells or identifiers (only read back model-cited cells)."""
from copy import deepcopy
from decimal import Decimal
import json
import re

from local_doc_output.source_materials import validate_cell_coordinate

from .semantic_data import rows, text, number, identity, product, total, decimal_text, size, issue

GROSS_BASES = {"goods_and_pallets":"includes_pallets", "including_pallets":"includes_pallets"}


def normalize_bases(summary):
    if not isinstance(summary, dict):
        return
    for field in ("gross_weight_basis", "cbm_basis"):
        if summary.get(field) is not None and not isinstance(summary[field], str):
            summary.setdefault("source_" + field, deepcopy(summary[field]))
            summary[field] = "unknown"
    basis = summary.get("gross_weight_basis")
    if isinstance(basis, str) and basis in GROSS_BASES:
        summary.setdefault("source_gross_weight_basis", basis)
        summary["gross_weight_basis"] = GROSS_BASES[basis]


def complete_references(package, raw):
    """Fill only a selected PI's references and uniquely confirmed purchase PO."""
    inv, pl = raw.get("invoice", {}), raw.get("packing_list", {})
    if not isinstance(inv, dict) or not isinstance(pl, dict):
        return raw
    selected = raw.get("_header_source_name") or getattr(package, "_shipping_source_name", None)
    lines = [line for line in rows(inv.get("lines")) if isinstance(line, dict)]
    packing = [line for line in rows(pl.get("lines")) if isinstance(line, dict)]
    notices = [n for n in rows(raw.get("notices")) if isinstance(n, dict)]

    def unresolved(paths):
        return any(n.get("status") in {"uncertain", "invalid"} and any(
            path == p or path.startswith(p + "/") for p in rows(n.get("paths")) if isinstance(p, str)
            for path in paths) for n in notices)

    references = []
    existing = text(inv.get("customer_contract_no"))
    if existing:
        references.append(existing)
    known = set(references) | {p for p in rows(inv.get("_customer_contract_parts")) if isinstance(p, str)}
    for i, line in enumerate(lines):
        reference = text(line.get("customer_po_no"))
        owner = line.get("_source_name") or getattr(identity(line.get("source_ref")), "source_name", None) or selected
        if owner != selected or not reference or unresolved({f"/invoice/lines/{i}/customer_po_no"}):
            continue
        if reference not in known:
            references.append(reference); known.add(reference)
    if references and not unresolved({"/invoice/customer_contract_no"}):
        inv["customer_contract_no"] = ", ".join(references)
    ids = [line.get("line_id") for line in lines]
    for i, line in enumerate(lines):
        line_id = line.get("line_id")
        path = f"/invoice/lines/{i}/po_no"
        if text(line.get("po_no")) or not line_id or ids.count(line_id) != 1 or unresolved({path}):
            continue
        linked = [(j, row) for j, row in enumerate(packing) if row.get("matched_invoice_line_id") == line_id]
        if not linked:
            continue
        values, refs, valid = set(), [], True
        for j, row in linked:
            # §4.1：逐行采购号已写明时，不要求另有全表通用号。
            field = 'row_po_no' if text(row.get('row_po_no')) else 'header_po_no'
            value = text(row.get(field))
            ref = identity(row.get('source_pl_ref'))
            paths = {f'/packing_list/lines/{j}/{key}' for key in ('matched_invoice_line_id', field)}
            owner = row.get("_source_name") or getattr(ref, "source_name", None)
            if not value or not ref or ref.source_name != owner or owner == selected or (owner, ref.worksheet_name) not in package._source_sheet_order or unresolved(paths):
                valid = False; break
            values.add(value); refs.append(row["source_pl_ref"])
        if valid and len(values) == 1:
            line["po_no"] = next(iter(values))
            line["po_source_refs"] = list(dict.fromkeys(refs))
    return raw


def cross_role_summaries(raw, data):
    """Compare each PI with its complete, known associated packing scope only."""
    from .summary_feedback import with_details, detail_locations
    inv, pl = data["invoice"], data["packing_list"]
    entries = rows(raw.get("_pi_source_summaries"))
    if not entries and isinstance(raw.get("invoice"), dict):
        entries = [{"source_name":raw.get("_header_source_name") or next((r.get("_source_name") for r in inv["lines"] if r.get("_source_name")), None), "invoice":raw["invoice"]}]
    checks, notices = [], []
    labels = {"total_cartons":"箱数", "total_pallets":"托数", "total_net_weight":"净重", "total_gross_weight":"毛重", "total_cbm":"材积"}
    group_by_id = {g["pallet_group_id"]:g for g in pl["pallet_groups"]}
    for entry in entries:
        source = entry.get("source_name")
        summary = deepcopy(entry.get("invoice", {}).get("source_summary"))
        normalize_bases(summary)
        if not isinstance(summary, dict):
            continue
        original = summary.get("totals")
        if not isinstance(original, dict) or not any(original.get(k) is not None for k in labels):
            continue
        owned = [line for line in inv["lines"] if line.get("_source_name") == source]
        if not owned and len(entries) == 1:
            owned = inv["lines"]
        ids = {line["line_id"] for line in owned}
        linked = [line for line in pl["lines"] if line.get("matched_invoice_line_id") in ids]
        covered = {line.get("matched_invoice_line_id") for line in linked}
        required = {line["line_id"] for line in owned if line.get("quantity") != 0}
        complete = bool(owned and linked) and required <= covered and summary.get("scope") == "whole_file" and not raw.get("_incomplete_sources") and not raw.get("_incomplete_pi_sources")
        related_sources = {line.get("_source_name") or getattr(identity(line.get("source_pl_ref")), "source_name", None) for line in linked}
        if any(_unassigned(line) and (line.get("_source_name") or getattr(identity(line.get("source_pl_ref")), "source_name", None)) in related_sources for line in pl["lines"]):
            complete = False
        gids = {line["pallet_group_id"] for line in linked}
        whole_groups = all(line.get("matched_invoice_line_id") in ids for line in pl["lines"] if line["pallet_group_id"] in gids and line.get('quantity') != 0)
        groups = [group_by_id[gid] for gid in gids]
        locations = with_details(rows(summary.get("locations")), detail_locations(linked, "source_pl_ref"))
        for field, label in labels.items():
            original_value = number(original.get(field))
            if original_value is None:
                continue
            basis = summary.get("gross_weight_basis") if field == "total_gross_weight" else summary.get("cbm_basis") if field == "total_cbm" else "detail"
            value, problem = None, None
            if not complete:
                problem = "该PI与包装明细的完整对应范围尚未确定"
            elif field in {"total_cartons", "total_net_weight"}:
                value = total(number(line[field[6:]]) for line in linked)
            elif field == "total_pallets":
                value = total(number(g["crate_pallets"]) for g in groups) if whole_groups else None
                if not whole_groups:problem = "关联托组含有其他PI产品，不能分摊托数"
            elif field == "total_gross_weight":
                value = total(number(line["gross_weight"]) for line in linked)
                if basis not in {"goods_only", "includes_pallets"}:
                    problem = "PI原件毛重是否包含托盘自重尚未确定";value = None
                elif not whole_groups:
                    problem = "关联托组含有其他PI产品，不能分摊托盘重量";value = None
                else:
                    adjustments = []
                    whole = raw.get("_whole_pallet_tares", {})
                    for name in related_sources & whole.keys():
                        if basis == "includes_pallets":
                            if any(g["source_file"] == name and not g.get("zero_only") and g["pallet_group_id"] not in gids
                                   for g in pl["pallet_groups"]):
                                problem = "关联箱单含其他发票或 PI 的货物，整票托重不能拆分"
                                adjustments.append(None)
                            else:
                                adjustments.append(number(whole[name]))
                    for g in groups:
                        if g["source_file"] in whole:
                            continue
                        tare = number(g.get("pallet_tare_weight"))
                        included = g.get("pallet_tare_included")
                        if tare == 0 or number(g.get("crate_pallets")) == 0:adjustments.append(Decimal(0))
                        elif (basis == "includes_pallets" and included is True) or (basis == "goods_only" and included is False):adjustments.append(Decimal(0))
                        elif tare is None or included is None:adjustments.append(None)
                        elif basis == "includes_pallets":adjustments.append(Decimal(0) if included else tare)
                        else:adjustments.append(-tare if included else Decimal(0))
                    value = total([value, total(adjustments)])
            elif field == "total_cbm":
                if basis == "cartons":
                    value = total(product(*(number(line["carton_size_cm"][axis]) for axis in ("length","width","height")), number(line["cartons"]), Decimal("0.000001")) if line.get("carton_size_cm") else None for line in linked)
                elif basis == "pallets" and whole_groups:
                    value = total(number(g["cbm_unrounded"]) if g.get("cbm_basis") in {"pallet_dimensions", "source_group"} else None for g in groups)
                else:problem = "PI原件材积口径或完整托组范围尚未确定"
            path = "/packing_list/" + field
            if value is None:
                notices.append({**issue(path, f"PI原件{label}为 {decimal_text(original_value)}；{problem or '对应包装操作数未完整确定'}，暂不能完成跨文件比较。", source=source, review=False), "code":"CROSS_ROLE_TOTAL_UNVERIFIED", "locations":locations, "level":"general", "status":"uncertain"})
                continue
            places = 3 if field == "total_cbm" else 2 if "weight" in field else None
            before, after = decimal_text(original_value, places), decimal_text(value, places)
            equal = Decimal(before) == Decimal(after)
            checks.append({"source_name":source,"field":field,"basis":basis,"status":"MATCH" if equal else "DIFFERS","pi_value":before,"packing_value":after,"comparison":"cross_role"})
            if not equal:
                label_basis = {"includes_pallets":"含托盘自重", "goods_only":"货物毛重，不含托盘自重", "cartons":"纸箱尺寸口径", "pallets":"托盘尺寸口径"}.get(basis, "已对应明细范围")
                notices.append({**issue(path, f"PI与箱单{label}不一致（{label_basis}）：PI原件 {before}，对应箱单明细 {after}，差额 {decimal_text(value-original_value, places)}。Invoice 按 PI 填，PL 按箱单填。", source=source, review=False), "code":"CROSS_ROLE_TOTAL_DIFFERS", "locations":locations, "level":"important", "category":"weight_volume" if "weight" in field or field == "total_cbm" else "quantity", "kind":"total_difference", "status":"difference", "effect":"保留本次箱单明细及其汇总；未用PI重量或材积覆盖。"})
    return checks, notices


def normalize_split_quantity_explanations(raw, data):
    """Resolve contradictory model labels only with proven equal associated totals."""
    if raw.get("_incomplete_sources") or raw.get("_incomplete_pi_sources"):
        return
    source_lines = rows(raw.get("packing_list", {}).get("lines"))
    invoice = {row["line_id"]:row for row in data["invoice"]["lines"]}
    packing = data["packing_list"]["lines"]
    for notice in rows(raw.get("notices")):
        if not isinstance(notice, dict) or notice.get("status") != "difference" or notice.get("kind") != "info" or notice.get("level") != "explanation":
            continue
        paths = rows(notice.get("paths"));ids = set();valid = bool(paths)
        for path in paths:
            match = re.fullmatch(r"/packing_list/lines/(\d+)/quantity", path) if isinstance(path,str) else None
            if not match or int(match[1]) >= len(source_lines):valid = False;break
            row = source_lines[int(match[1])]
            associated = row.get("matched_invoice_line_id") if isinstance(row,dict) else None
            if associated not in invoice:valid = False;break
            ids.add(associated)
        if not valid:continue
        for associated in ids:
            linked = [row for row in packing if row.get("matched_invoice_line_id") == associated]
            amount = total(number(row.get("quantity")) for row in linked) if linked else None
            if amount is None or number(invoice[associated].get("quantity")) != amount:
                valid = False;break
            sources = {row.get("_source_name") or getattr(identity(row.get("source_pl_ref")),"source_name",None) for row in linked}
            if any(_unassigned(row) and (row.get("_source_name") or getattr(identity(row.get("source_pl_ref")),"source_name",None)) in sources for row in packing):
                valid = False;break
        if valid:notice["status"] = "info"


def _alnum(value):
    """只比较字母和数字、不分大小写：原格 E90126020 与模型写的 E901-26020 是同一票号。"""
    return "".join(c for c in str(value) if c.isalnum()).casefold()


def _unassigned(row):
    """未对应 PI、且不是模型判定的另票行（规格 §4：另票行不进入本票比较）。"""
    return number(row.get('quantity')) != 0 and not row.get("matched_invoice_line_id") and row.get("invoice_scope") != "other"


def other_invoice_rows(package, data):
    """另票包装行（规格 §4）：整票最多一条一般说明；依据行回读不到所给票号时只标待复核，不改判。"""
    pl = data["packing_list"]
    group_source = {g["pallet_group_id"]: g.get("source_file") for g in pl["pallet_groups"]}
    cells = getattr(package, "_source_cells", {})
    groups = {}
    for row in pl["lines"]:
        if row.get("invoice_scope") == "other":
            owner = _owner(row, group_source)
            groups.setdefault((owner, row.get("invoice_scope_label"), row.get("invoice_scope_ref")), []).append(row)
    if not groups:
        return []

    merged_of = {}

    def merged_anchors(owner, sheet, row):
        """所引行被合并区域覆盖时，合并区域左上角的值也算这一行上的内容（B901-03 的票号印在 O14:Q15 合并格里）。"""
        if owner not in merged_of:
            ranges, current, inside = [], None, False
            material = getattr(package, "_source_materials", {}).get(owner)
            for line in (material.content.splitlines() if material else ()):
                if line.startswith("WORKSHEET_NAME "):
                    current = json.loads(line[len("WORKSHEET_NAME "):])
                elif line == "MERGED_RANGES_BEGIN":
                    inside = True
                elif line == "MERGED_RANGES_END":
                    inside = False
                elif inside and ":" in line:
                    first, last = line.split(":", 1)
                    ranges.append((current, first, validate_cell_coordinate(first)[0], validate_cell_coordinate(last)[0]))
            merged_of[owner] = ranges
        return [(name, first) for name, first, top, bottom in merged_of[owner] if name == sheet and top <= row <= bottom]

    def read_back(owner, label, ref):
        ref = identity(ref)
        if not ref or not label or ref.source_name != owner:
            return False
        key = _alnum(label)
        owner_cells = cells.get(owner, {})
        on_row = [fact for (sheet, coord), fact in owner_cells.items()
                  if sheet == ref.worksheet_name and validate_cell_coordinate(coord)[0] == ref.physical_row]
        on_row += [owner_cells[k] for k in merged_anchors(owner, ref.worksheet_name, ref.physical_row) if k in owner_cells]
        return bool(key) and any(fact.value_text and key in _alnum(fact.value_text) for fact in on_row)

    def location(owner, ref):
        ref = identity(ref)
        return {"source_name": owner, "worksheet_name": ref.worksheet_name, "physical_row": ref.physical_row,
                "relation": "evidence"} if ref else {"source_name": owner}

    # 同一来源、同一票号的一批行只出一条结论：全部回读到才是一般说明，否则整批待复核。
    verified, unverified = [], []
    batches = {}
    for (owner, label, ref), members in groups.items():
        batches.setdefault((owner, label), []).append((ref, members))
    for (owner, label), parts in batches.items():
        refs = [ref for ref, _ in parts]
        failed = [ref for ref in refs if not read_back(owner, label, ref)]
        batch_rows = sorted((row for _, members in parts for row in members),
                            key=lambda row: getattr(identity(row.get("source_pl_ref")), "physical_row", 0))
        (unverified if failed else verified).append((owner, label, refs, batch_rows, failed))
    warnings = []
    if verified:
        warnings.append({**issue("/packing_list/invoice_scope",
            "以下箱单行属于其他发票，已计入 PL 明细和合计，不对应本票 PI、不参与数量比较：" + "；".join(
                f"{owner} 票号 {label} 共 {len(members)} 行" for owner, label, _, members, _ in verified) + "。",
            source=verified[0][0], review=False),
            "level": "general", "category": "quantity", "kind": "info", "status": "info",
            "title": "箱单含其他发票的货", "effect": "这些行照常输出在 PL 中，来源列写所属票号。",
            "locations": [location(owner, ref) for owner, _, refs, _, _ in verified for ref in refs]})
    for owner, label, refs, members, failed in unverified:
        places = "、".join(f"{parsed.worksheet_name} 第{parsed.physical_row}行" for ref in failed if (parsed := identity(ref))) or "未给出"
        warnings.append({**issue("/packing_list/invoice_scope",
            f"{_where(members, group_source)} 被识别为属于另一张发票（票号 {label or '未给出'}），"
            f"但所给依据位置（{places}）未读到该票号，归属待复核。这些行暂不对应本票 PI、不参与数量比较。",
            source=owner, review=False),
            "level": "important", "category": "quantity", "kind": "uncertain", "status": "uncertain",
            "title": "箱单行的所属发票待复核", "suggestion": "请按所列原件位置核对这些行属于哪一张发票。",
            "effect": "这些行照常输出在 PL 中。", "locations": [location(owner, ref) for ref in refs]})
    return warnings


def _owner(row, group_source):
    ref = identity(row.get("source_pl_ref"))
    return (ref.source_name if ref else None) or group_source.get(row.get("pallet_group_id"))


def _where(rows_, group_source):
    """“文件 工作表 第a、b行”，来源只取已绑定的原件位置。"""
    by_file = {}
    for row in rows_:
        ref = identity(row.get("source_pl_ref"))
        key = (_owner(row, group_source) or "来源文件未确定", ref.worksheet_name if ref else "")
        by_file.setdefault(key, []).append(str(ref.physical_row) if ref else "位置未确定")
    return "；".join(f"{file}{' ' + sheet if sheet else ''} 第{'、'.join(nums)}行" for (file, sheet), nums in by_file.items())


def shipment_coverage(package, raw, data):
    """PI 明细与本次箱单的成套完整性（规格 §4）。只提示，不改输出。

    D1：全部来源识别完整、且没有未对应 PI 的包装行（另票行不计）时，列出没有任何包装行的 PI 明细。
    D3：同一 PI 明细同时被工厂箱单和历史 PL 对应，且两类合计超过 PI 数量。
    """
    if raw.get("_incomplete_sources") or raw.get("_incomplete_pi_sources"):
        return []
    inv, pl = data["invoice"], data["packing_list"]
    lines, packing = inv["lines"], pl["lines"]
    if not lines or not packing:
        return []
    group_source = {g["pallet_group_id"]: g.get("source_file") for g in pl["pallet_groups"]}
    roles = getattr(package, "_source_roles", {})
    warnings = []
    many_pi = len({line.get("_source_name") for line in lines}) > 1

    def pi_location(line):
        ref = identity(line.get("source_ref"))
        return {"source_name": ref.source_name, "worksheet_name": ref.worksheet_name,
                "physical_row": ref.physical_row, "relation": "evidence"} if ref else None

    def pi_where(line):
        ref = identity(line.get("source_ref"))
        return "原件位置未确定" if ref is None else f"{ref.source_name + ' ' if many_pi else ''}{ref.worksheet_name} 第{ref.physical_row}行"

    if not any(_unassigned(row) for row in packing):
        packed = {row["matched_invoice_line_id"] for row in packing}
        absent = [(i, line) for i, line in enumerate(lines)
                  if line["line_id"] not in packed and number(line.get("quantity")) not in (None, 0)]
        if absent:
            warnings.append({**issue("/invoice/pi_rows_not_packed",
                "以下 PI 明细在本次提供的全部箱单中没有任何对应的包装行：" + "；".join(dict.fromkeys(
                    f"货号 {line.get('item_no') or '（无货号）'}、PI 数量 {line['quantity']}（{pi_where(line)}）" for _, line in absent))
                + "。发票仍按 PI 开出这些行。", source=absent[0][1].get("_source_name"), review=False),
                "code": "PI_ROW_NOT_PACKED", "level": "important", "category": "quantity", "kind": "conflict",
                "status": "difference", "title": "部分 PI 明细在箱单中没有包装行",
                "suggestion": "请确认这些货是否本批不出货，或箱单漏装、漏识别。",
                "effect": "发票照常输出这些行；箱单和 PL 合计不含它们。",
                "locations": list({json.dumps(loc, sort_keys=True): loc for _, line in absent if (loc := pi_location(line))}.values())})
    overlaps = []
    for i, line in enumerate(lines):
        linked = [row for row in packing if row.get("matched_invoice_line_id") == line["line_id"]]
        history = [row for row in linked if roles.get(_owner(row, group_source)) == "historical_packing_lists"]
        factory = [row for row in linked if row not in history]
        if not history or not factory:
            continue
        pi_qty = number(line.get("quantity"))
        a, b = total(number(r.get("quantity")) for r in factory), total(number(r.get("quantity")) for r in history)
        if pi_qty is not None and a is not None and b is not None and a + b > pi_qty:
            overlaps.append((i, line, factory, history, a, b))
    if overlaps:
        locations = []
        for _, line, factory, history, _, _ in overlaps:
            for row in factory + history:
                ref = identity(row.get("source_pl_ref"))
                if ref:
                    locations.append({"source_name": ref.source_name, "worksheet_name": ref.worksheet_name,
                                      "physical_row": ref.physical_row, "relation": "evidence"})
        warnings.append({**issue("/packing_list/sources_overlap",
            "工厂箱单与历史 PL 可能重复计入同一批货：" + "；".join(
                f"货号 {line.get('item_no') or '（无货号）'}，PI 数量 {line['quantity']}，工厂箱单 {_where(factory, group_source)} 合计 {a}，"
                f"历史 PL {_where(history, group_source)} 合计 {b}" for _, line, factory, history, a, b in overlaps)
            + "，两类合计超过 PI 数量。", source=overlaps[0][1].get("_source_name"), review=False),
            "code": "PL_SOURCES_OVERLAP", "level": "important", "category": "quantity", "kind": "conflict",
            "status": "difference", "title": "工厂箱单与历史 PL 可能重复计入同一批货",
            "suggestion": "请核对两类来源是否重复装同一批货；确认重复时删去其中一份来源后重新生成。",
            "effect": "PL 仍按全部来源行输出，合计包含两类来源。", "locations": locations})
    return warnings


def _fmt(value):
    value = Decimal(value)
    return f"{int(value):,}" if value == value.to_integral_value() else format(value, ",f")


def _unit_key(value):
    return _alnum(value) if isinstance(value, str) else ""


def quantity_differences(package, raw, data):
    """发票数量取 PI、箱单取实装：对每条 PI 明细按已关联箱单原行求和比较（规格 §4）。

    程序只做求和、比较和提示；对应（matched_invoice_line_id）、本票/外票（invoice_scope）和数量单位由模型给出。
    同一 PI 明细只出一条提示（套件组件按计价组合并）；相等时撤回模型对该行数量差的说明。
    """
    if raw.get("_incomplete_sources") or raw.get("_incomplete_pi_sources"):
        return []
    inv, pl = data["invoice"], data["packing_list"]
    group_source = {g["pallet_group_id"]: g.get("source_file") for g in pl["pallet_groups"]}
    linked_rows = {}
    for row in pl["lines"]:
        if row.get("invoice_scope") != "other" and row.get("matched_invoice_line_id"):
            linked_rows.setdefault(row["matched_invoice_line_id"], []).append(row)

    def pi_where(line):
        ref = identity(line.get("source_ref"))
        return "原件位置未确定" if ref is None else f"{ref.source_name} {ref.worksheet_name} 第{ref.physical_row}行"

    def pl_where(row):
        ref = identity(row.get("source_pl_ref"))
        owner = _owner(row, group_source) or "来源文件未确定"
        return f"{owner} {ref.worksheet_name} 第{ref.physical_row}行" if ref else f"{owner}（行位置未确定）"

    def location(ref):
        return {"source_name": ref.source_name, "worksheet_name": ref.worksheet_name,
                "physical_row": ref.physical_row, "relation": "evidence"}

    def pi_unit_of(line):
        return (line.get("quantity_unit") or (line.get("pricing_unit") if line.get("pricing_group_id") else None) or "").strip()

    results, handled = {}, {}      # 计价组（无组则为明细自身）-> 有差异的明细；已比较的 PI 明细 -> 箱单行
    unread = raw.get("_unread_quantity_units") or {}
    for i, line in enumerate(inv["lines"]):
        linked = linked_rows.get(line["line_id"])
        pi_qty = number(line.get("quantity"))
        pl_qty = total(number(r.get("quantity")) for r in linked) if linked else None
        if pi_qty is None or pl_qty is None:
            continue
        handled[line["line_id"]] = linked
        pi_unit = _unit_key(pi_unit_of(line))
        pl_unit_rows = [_unit_key(r.get("quantity_unit")) for r in linked]
        pl_units = {u for u in pl_unit_rows if u}
        pl_known = len(pl_units) == 1 and all(pl_unit_rows)
        if len(pl_units) > 1 or (pi_unit and pl_units and all(pl_unit_rows) and pl_units != {pi_unit}):
            state = "unit_differs"       # 两侧单位都已知且不同：不给差额
        elif pi_qty == pl_qty:
            state = None
        else:                             # 单位相同或有一侧未印明：照常给“实装减 PI”，并写明哪一侧单位未确认
            state = ("same" if pi_unit and pl_known else "pi_unit_unknown" if pl_known else
                     "pl_unit_unknown" if pi_unit else "both_unit_unknown")
            if f"/invoice/lines/{i}/quantity_unit" in unread:   # 模型给了 PI 单位但回读不到：不能说“原件未印”
                state = state.replace("pi_unit_unknown", "pi_unit_unread").replace("both_unit_unknown", "both_unit_unread")
        if state:
            results.setdefault(line.get("pricing_group_id") or line["line_id"], []).append((line, state, pi_qty, pl_qty, linked))

    # 撤回模型对已比较明细的数量差说明（含相等时）：只有所有路径都落在已比较明细的数量/对应字段上才撤。
    compared = set()
    for i, line in enumerate(inv["lines"]):
        if line["line_id"] in handled:
            compared.add(f"/invoice/lines/{i}/quantity")
            for row in handled[line["line_id"]]:
                compared.update(f"/packing_list/lines/{row['_raw_index']}/{field}" for field in ("quantity", "matched_invoice_line_id"))
    kept = []
    for notice in rows(raw.get("notices")):
        paths = rows(notice.get("paths")) if isinstance(notice, dict) else []
        if (paths and notice.get("status") == "difference" and notice.get("category") != "amount"
                and all(p in compared for p in paths)):
            raw.setdefault("_superseded_quantity_notices", []).append(deepcopy(notice))
        else:
            kept.append(notice)
    if "notices" in raw:
        raw["notices"] = kept

    warnings = []
    for members in results.values():
        item_no = next((m[0].get("item_no") for m in members if m[0].get("item_no")), None) or "（无货号）"
        shared = len(members) > 1 or bool(members[0][0].get("pricing_group_id"))
        segments, remarks, locations = {}, [], []
        for line, state, pi_qty, pl_qty, linked in members:
            pl_unit_text = "、".join(dict.fromkeys(r["quantity_unit"].strip() for r in linked if r.get("quantity_unit")))
            segment = segments.setdefault((state, pi_qty, pl_qty, pi_unit_of(line), pl_unit_text),
                                          {"names": [], "pi_where": [], "pl_where": []})
            segment["names"].append(text(line.get("description")) or item_no)
            if pi_where(line) not in segment["pi_where"]:
                segment["pi_where"].append(pi_where(line))
            for row in linked:
                place = f"{pl_where(row)}：{_fmt(number(row['quantity']))}"
                if place not in segment["pl_where"]:
                    segment["pl_where"].append(place)
                remark = " ".join((row.get("source_remark") or "").split())
                if remark and (pl_where(row), remark) not in remarks:
                    remarks.append((pl_where(row), remark))
                ref = identity(row.get("source_pl_ref"))
                if ref and location(ref) not in locations:
                    locations.append(location(ref))
            ref = identity(line.get("source_ref"))
            if ref and location(ref) not in locations:
                locations.insert(0, location(ref))
        pieces = []
        for (state, pi_qty, pl_qty, pi_unit_text, pl_unit_text), segment in segments.items():
            side = lambda qty, unit, where: (f"{_fmt(qty)} {unit}（{where}）" if unit else f"{_fmt(qty)}（{where}）")
            head = "「" + "、".join(dict.fromkeys(segment["names"])) + "」" if shared else ""
            sides = (f"{head}PI 数量 {side(pi_qty, pi_unit_text, '；'.join(segment['pi_where']))}，"
                     f"箱单实装合计 {side(pl_qty, pl_unit_text, '；'.join(segment['pl_where']))}")
            if state == "unit_differs":
                pieces.append(f"{sides}；两侧数量单位不同，未计算差额")
            else:
                delta = pl_qty - pi_qty
                note = {"pi_unit_unknown": "，PI 原件未印单位", "pl_unit_unknown": "，箱单单位未确认",
                        "both_unit_unknown": "，PI 原件未印单位、箱单单位未确认",
                        "pi_unit_unread": "，PI 单位未确认", "both_unit_unread": "，PI 与箱单单位均未确认"}.get(state, "")
                pieces.append(f"{sides}，实装减 PI {'+' if delta > 0 else '−'}{_fmt(abs(delta))}"
                              f"{' ' + (pi_unit_text or pl_unit_text) if pi_unit_text or pl_unit_text else ''}{note}")
        message = f"货号 {item_no}：" + "；".join(pieces) + "。发票仍按 PI 数量开出，箱单按实装，双方原值均保留。"
        if remarks:
            message += "箱单原注：" + "；".join(f"{where}“{remark}”" for where, remark in remarks) + "。"
        states = {m[1] for m in members}
        title = "PI 与箱单数量单位不同" if states == {"unit_differs"} else "PI 与箱单数量不一致"
        warnings.append({**issue("/packing_list/quantity_difference", message,
                                 source=members[0][0].get("_source_name"), review=False),
                         "code": "PI_PL_QUANTITY_DIFFERS", "level": "important", "category": "quantity", "kind": "conflict",
                         "status": "difference", "title": title,
                         "suggestion": "请核对是否分批出货或漏装、多装；如需按实装开票，请修改 PI 数量后重新生成。",
                         "effect": "发票数量取 PI，箱单数量取实装；两侧原值均保留，未互相覆盖。", "locations": locations})

    # 本票已关联、数量单位未确定的箱单行（差额提示里已列的除外）：全票一条一般提示，表头印的单位原文由模型给出。
    listed = {row["_raw_index"] for members in results.values() for *_, linked in members for row in linked}
    unclear = sorted((row for linked in linked_rows.values() for row in linked
                      if not _unit_key(row.get("quantity_unit")) and row["_raw_index"] not in listed), key=lambda row: row["_raw_index"])
    if unclear:
        by_options = {}
        for row in unclear:
            by_options.setdefault("/".join(o.strip() for o in rows(row.get("quantity_unit_options"))), []).append(row)
        places = "；".join(_where(members, group_source) + (f"（表头印有 {options}）" if options else "")
                          for options, members in by_options.items())
        warnings.append({**issue("/packing_list/quantity_unit",
            f"以下箱单行的数量单位未能从原件确定：{places}。与 PI 数量比较时，这些行按“单位未确认”处理。",
            source=_owner(unclear[0], group_source), review=False),
            "code": "PL_QUANTITY_UNIT_UNCONFIRMED", "level": "general", "category": "quantity", "kind": "uncertain",
            "status": "info", "title": "箱单数量单位待核", "effect": "数量照常输出；单位未参与任何换算。",
            "suggestion": "请对照原件核对这些行的数量单位（如套或件）是否与 PI 一致。",
            "locations": [location(ref) for row in unclear if (ref := identity(row.get("source_pl_ref")))]})
    return warnings
