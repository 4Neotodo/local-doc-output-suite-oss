"""Customer layouts, source-derived charging and display-only pallet aggregation."""
from copy import deepcopy
import json

from .semantic_data import number, product, total, decimal_text, rows, text, issue, e901_line_amount


def _original_amount(line, row, bound, calculated, index, warnings):
    """行金额取回读到的 PI 原行金额；费用算不出该金额（短题后仍不平）时，费率的角色没有证实，两个费率都不印并给一条提示。"""
    amount = number(bound["value"])
    line["amount"] = decimal_text(amount, 2)
    if calculated is not None and decimal_text(calculated, 2) == line["amount"]:
        return
    blanked = "、".join(f"{name} {line[key]}" for key, flag, name in (("bag_fee_per_piece", "bag_fee_applicable", "按件包装费"), ("label_fee_per_carton", "label_fee_applicable", "按箱标签费"))
                       if row.get(flag) is not False and line.get(key) is not None)
    line["bag_fee_per_piece"] = line["label_fee_per_carton"] = None
    place = f"{bound['source_name']} {bound['worksheet_name']} " + (bound["cell"] or f"第{bound['physical_row']}行")
    warnings.append({**issue(f"/invoice/lines/{index}/amount", f"原行金额为 {decimal_text(amount)}（{place}），发票采用该金额；"
                             + (f"按识别的数量、单价和费用计算为 {decimal_text(calculated, 2)}，两者不同。" if calculated is not None else "按识别的费用算不出该金额。")
                             + (f"{blanked} 未能由原行金额证实，该栏留空。" if blanked else ""), source=line.get("_source_name"), review=False),
                     "suggestion": "请对照原行公式核对该行的费用列和计费箱数，并在输出文件中补填费率。", "title": "原行金额与识别的费用不一致",
                     "code": "SOURCE_LINE_AMOUNT_DIFFERS", "category": "amount", "level": "important", "kind": "total_difference", "status": "difference",
                     "locations": [{"source_name": bound["source_name"], "worksheet_name": bound["worksheet_name"], "relation": "evidence",
                                    **({"cell_range": bound["cell"]} if bound["cell"] else {"physical_row": bound["physical_row"]})}]})


def prepare_layout(raw, data, warnings):
    invoice, packing = data["invoice"], data["packing_list"]
    code = (invoice.get("customer_code") or "").strip().upper()
    layout = code if code in {"B901", "E901"} else "standard"
    data["layout"] = invoice["layout"] = packing["layout"] = layout
    packing["customer_code"] = invoice.get("customer_code")
    lines = invoice["lines"]
    if layout == "E901":
        for i, line in enumerate(lines):
            if line['quantity'] == 0:
                continue
            original = raw["invoice"]["lines"][i]
            calculated = e901_line_amount(original)
            bound = raw.get("_source_amounts", {}).get(f"/invoice/lines/{i}")
            if bound:
                _original_amount(line, original, bound, calculated, i, warnings)
                continue
            line["amount"] = decimal_text(calculated, 2)
            original_amount = number(original.get("source_amount"))
            if original_amount is not None and line["amount"] is not None and decimal_text(original_amount, 2) != line["amount"]:
                warnings.append({**issue(f"/invoice/lines/{i}/amount", "原行金额为 " + decimal_text(original_amount, 2) + "，本次按明细计费计算为 " + line["amount"] + "。", source=line.get("_source_name"), review=False),
                                 "code": "SOURCE_LINE_AMOUNT_DIFFERS", "category": "amount", "level": "important", "kind": "total_difference", "status": "difference"})
    if layout == "B901":
        pricing = {}
        for line in lines:
            if line.get("pricing_group_id") and line['quantity'] != 0:
                # IDs only have meaning within the source that established them.
                pricing.setdefault((line.get("_source_name"), line["pricing_group_id"]), []).append(line)
        for members in pricing.values():
            quantities = {number(line.get("pricing_quantity")) for line in members if line.get("pricing_quantity") is not None}
            prices = {number(line.get("unit_price")) for line in members if line.get("unit_price") is not None}
            amount = product(next(iter(quantities)), next(iter(prices))) if len(quantities) == len(prices) == 1 else None
            for index, line in enumerate(members):
                line["pricing_anchor"] = index == 0
                line["shared_unit_price"] = len(prices) == 1
                if index == 0 and len(prices) == 1:
                    line["source_unit_price"] = line.get("unit_price")
                    line["unit_price"] = decimal_text(next(iter(prices)))
                line["amount"] = decimal_text(amount, 2) if index == 0 else "0.00"
            if amount is None:
                warnings.append(issue("/invoice/grand_total", "套件共同计价数量或单价未确定，相关金额留空", review=False))
    shipped = [line for line in lines if line.get('quantity') != 0]
    units = {line["quantity_unit"].strip().casefold() for line in shipped if line.get("quantity_unit")}
    if layout == "B901" and len(units) > 1:
        invoice["total_quantity"] = None
        warnings.append(issue("/invoice/total_quantity", "来源明确的组件数量单位不同，不能直接相加，数量合计留空；明细及金额保留", review=False))
    currencies = {line.get("currency") for line in shipped if line.get("currency")}
    currencies.update(c.get("currency") for c in invoice["additional_charges"] if c.get("currency"))
    merchandise = total(number(line["amount"]) for line in lines) if lines else None
    invoice["merchandise_total"] = decimal_text(merchandise, 2)
    invoice["grand_total"] = decimal_text(total([merchandise, total(number(c["amount"], signed=True) for c in invoice["additional_charges"])]), 2)
    if len(currencies) > 1:
        invoice["merchandise_total"] = invoice["grand_total"] = None
        warnings.append(issue("/invoice/grand_total", "明细包含不同币种，原币种单价金额保留，不能直接相加的总金额留空", review=False))
    invoice["mixed_currencies"] = len(currencies) > 1
    if raw.get("_incomplete_pi_sources"):
        for field in ("total_quantity", "merchandise_total", "grand_total"):
            invoice[field] = None
        for source in raw["_incomplete_pi_sources"]:
            warnings.append(issue("/invoice/total_quantity", "该份 PI 尚未形成完整明细，保留其他已确定明细，发票数量与金额合计留空", source=source, review=False))


def pallet_size_display(group):
    """Keep every real dimension when equal volumes have different shapes."""
    from .packing_list_workbook import _optional_size_text
    segments = group.get("source_size_segments", [])
    texts = [_optional_size_text(s.get("pallet_size_cm"), "pallet size") for s in segments]
    if len(set(texts)) <= 1:
        return texts[0] if texts else _optional_size_text(group.get("pallet_size_cm"), "pallet size")
    return "\n".join((label or "尺寸未确定") + " (" + s["pallet_no"] + ")" for label, s in zip(texts, segments))


def consolidate_pallets(packing):
    """Group equal-volume single products, retaining heterogeneous packing rows."""
    from fractions import Fraction
    packing["source_lines"] = deepcopy(packing["lines"])
    packing["source_pallet_groups"] = deepcopy(packing["pallet_groups"])
    by_group = {}
    for line in packing["lines"]:
        by_group.setdefault(line["pallet_group_id"], []).append(line)
    output_groups, output_lines, current_members = [], [], []
    last_key, next_number = None, 1

    def product_key(line):
        item = line.get("item_no") or line.get("source_item_no")
        context = line.get("_group_product_context")
        if not item or not context:
            return None
        return json.dumps([item, context, line.get("specification"), line.get("factory_code"),
                           line.get("customer_po_no")], sort_keys=True, ensure_ascii=False)

    def signature(group, members):
        count = number(group.get("crate_pallets"), integer=True)
        volume = number(group.get("cbm_unrounded"))
        keys = {product_key(line) for line in members if line.get('quantity') != 0}
        if not count or volume is None or volume <= 0 or not keys or None in keys or len(keys) != 1:
            return None
        if group.get("cbm_basis") not in {"pallet_dimensions", "source_group"}:
            return None
        return (group["source_file"], next(iter(keys)), Fraction(volume) / count)

    def detail_key(line):
        cartons = number(line.get("cartons"))
        weights = [number(line.get(k)) for k in ("net_weight", "gross_weight")]
        quantity = number(line.get("quantity"))
        if not cartons or quantity in (None, 0) or any(v is None for v in weights) or line.get("pcs_per_carton") is None:
            return None
        facts = [line.get(k) for k in ("item_no", "description_group", "description", "specification",
                 "packaging_method", "factory_code", "customer_po_no", "pi_no", "po_no", "pcs_per_carton",
                 "carton_size_cm", "_pi_product_context", "_identified_packaging_methods", "_pi_refs")]
        return (json.dumps(facts, sort_keys=True, ensure_ascii=False), *(Fraction(v) / Fraction(cartons) for v in [quantity, *weights]))

    for original in packing["pallet_groups"]:
        group = deepcopy(original)
        members = deepcopy(by_group.get(group["pallet_group_id"], []))
        count = number(group.get("crate_pallets"), integer=True)
        start, end = next_number, next_number + count - 1 if count else next_number
        if count:
            next_number += count
        group["pallet_no"] = str(start) if count == 1 else f"{start}-{end}" if count else None
        group["final_pallet_no"] = group["pallet_no"]
        group["source_group_ids"] = [group["pallet_group_id"]]
        group["source_refs"] = [r.get("source_pl_ref") for r in members if r.get("source_pl_ref")]
        group["source_size_segments"] = [{"pallet_no":group["pallet_no"], "pallet_size_cm":group["pallet_size_cm"]}]
        key = signature(group, members)
        if key is not None and key == last_key:
            target = output_groups[-1]
            target["crate_pallets"] += count
            target["pallet_no"] = target["pallet_no"].split("-")[0] + "-" + str(end)
            target["final_pallet_no"] = target["pallet_no"]
            for field in ("source_group_ids", "source_refs", "source_size_segments"):
                target[field].extend(group[field])
            for field in ("cbm_unrounded", "pallet_tare_weight", "source_group_cbm"):
                target[field] = decimal_text(total([number(target.get(field)), number(group.get(field))]))
            target["cbm"] = decimal_text(number(target["cbm_unrounded"]), 3)
            if target.get("pallet_size_cm") != group.get("pallet_size_cm"):
                target["pallet_size_cm"] = None
            if target.get("pallet_tare_included") != group.get("pallet_tare_included"):
                target["pallet_tare_included"] = None
            for member in members:
                member["pallet_group_id"] = target["pallet_group_id"]
                detail = detail_key(member)
                line = next((row for row in current_members if detail is not None and detail_key(row) == detail), None)
                if line is None:
                    output_lines.append(member); current_members.append(member)
                    continue
                for field in ("cartons", "quantity", "net_weight", "gross_weight"):
                    value = total([number(line[field]), number(member[field])])
                    line[field] = int(value) if value is not None and field in {"cartons", "quantity"} else decimal_text(value)
                line.setdefault("source_refs", [line.get("source_pl_ref")]).append(member.get("source_pl_ref"))
                line.setdefault("source_pi_refs", [line.get("source_pi_ref")]).append(member.get("source_pi_ref"))
        else:
            output_groups.append(group); output_lines.extend(members); current_members = list(members)
        last_key = key
    packing["lines"], packing["pallet_groups"] = output_lines, output_groups
