"""Reconcile confirmed source-owned facts; never parse source cells or identifiers."""
from copy import deepcopy
from decimal import Decimal
import re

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
            value = text(row.get("row_po_no")) or text(row.get("header_po_no"))
            ref = identity(row.get("source_pl_ref"))
            paths = {f"/packing_list/lines/{j}/{field}" for field in ("matched_invoice_line_id", "row_po_no", "header_po_no")}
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
        if any(not line.get("matched_invoice_line_id") and (line.get("_source_name") or getattr(identity(line.get("source_pl_ref")), "source_name", None)) in related_sources for line in pl["lines"]):
            complete = False
        gids = {line["pallet_group_id"] for line in linked}
        whole_groups = all(line.get("matched_invoice_line_id") in ids for line in pl["lines"] if line["pallet_group_id"] in gids)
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
                    for g in groups:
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
                notices.append({**issue(path, f"PI与箱单{label}不一致（{label_basis}）：PI原件 {before}，对应箱单明细 {after}，差额 {decimal_text(value-original_value, places)}。双方按各自可信来源取值，未互相覆盖。", source=source, review=False), "code":"CROSS_ROLE_TOTAL_DIFFERS", "locations":locations, "level":"important", "category":"weight_volume" if "weight" in field or field == "total_cbm" else "quantity", "kind":"total_difference", "status":"difference", "effect":"保留本次箱单明细及其汇总；未用PI重量或材积覆盖。"})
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
            if any(not row.get("matched_invoice_line_id") and (row.get("_source_name") or getattr(identity(row.get("source_pl_ref")),"source_name",None)) in sources for row in packing):
                valid = False;break
        if valid:notice["status"] = "info"
