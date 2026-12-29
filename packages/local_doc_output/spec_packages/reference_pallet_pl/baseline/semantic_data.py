"""LLM-owned business facts; nullable projection and deterministic arithmetic.

No source-cell matching or business extraction takes place here. Unknown facts
stay unknown through dependent calculations. Issues are review inputs, not an
implicit list of conditions which the shipment must pass to be rendered.
"""
from __future__ import annotations

from copy import deepcopy
from datetime import date
from decimal import Decimal, InvalidOperation

from local_doc_output.source_materials import parse_canonical_source_row_token, canonical_source_row_token
from .invoice_workbook import _exact_product, _exact_sum, _rounded

HEADERS = ("invoice_no", "pi_no", "seller_name", "seller_address", "customer_name",
           "customer_address", "customer_contract_no", "delivery_term", "main_mark", "side_mark")
INVOICE_TEXT = ("pi_no", "item_no", "description_group", "description", "po_no", "factory_code", "source_ref",
                "specification", "packaging_method", "customer_po_no", "hs_code", "pricing_group_id", "currency", "quantity_unit", "pricing_unit", "_component_evidence", "_component_source_context", "_component_specification")
PACKING_TEXT = ("matched_invoice_line_id", "pallet_group_id", "pallet_no", "item_no", "description",
                "description_group", "row_po_no", "header_po_no", "source_pl_ref")


def text(value):
    # Do not stringify dicts, arrays or booleans into business information.
    if not isinstance(value, str) or any(ord(c) < 32 and c not in "\t\n\r" for c in value):
        return None
    return value if value.strip() else None


def number(value, *, integer=False, signed=False):
    if value is None or isinstance(value, bool) or not isinstance(value, (int, float, str, Decimal)):
        return None
    try:
        result = Decimal(str(value))
        if not result.is_finite() or (not signed and result < 0) or abs(result.adjusted()) > 300 or len(result.as_tuple().digits) > 300:
            return None
        if integer and result != result.to_integral_value():
            return None
        return int(result) if integer else result
    except (InvalidOperation, ValueError, OverflowError):
        return None


def decimal_text(value, places=None):
    if value is None:
        return None
    return format(_rounded(value, "0." + "0" * (places - 1) + "1"), f".{places}f") if places else format(value, "f")


def total(values):
    values = list(values)
    return None if any(value is None for value in values) else _exact_sum(Decimal(v) for v in values)


def product(*values):
    return None if any(value is None for value in values) else _exact_product(*(Decimal(v) for v in values))


def e901_line_amount(row):
    costs = [product(number(row.get("quantity")), number(row.get("unit_price")))]
    for flag, rate, count in (("bag_fee_applicable", "bag_fee_per_piece", "quantity"),
                               ("label_fee_applicable", "label_fee_per_carton", "billing_cartons")):
        costs.append(Decimal(0) if row.get(flag) is False else
                     product(number(row.get(rate)), number(row.get(count))))
    return total(costs)


def identity(value):
    try:
        return parse_canonical_source_row_token(value)
    except (TypeError, ValueError):
        return None


def trace(value, business=None):
    ref = identity(value)
    return (f"{business}/{ref.physical_row}" if business else str(ref.physical_row)) if ref else business


def size(value):
    if isinstance(value, list) and len(value) == 3:
        value = dict(zip(("length", "width", "height"), value))
    if not isinstance(value, dict):
        return None
    result = {axis: number(value.get(axis)) for axis in ("length", "width", "height")}
    return {k: decimal_text(v) for k, v in result.items()} if all(v is not None and v > 0 for v in result.values()) else None


def rows(value):
    return value if isinstance(value, list) else []


def issue(path, reason, *, source=None, review=True):
    return {"path": path, "reason": reason, "source_name": source, "review": review}


def normalize_references(package, result):
    """Serialize model-given sheet/row facts with the caller-bound source name.

    Compact references avoid repeating long business filenames for every cell.
    No row, worksheet, or business identifier is inferred from source contents.
    """
    value = deepcopy(result)
    # Model-provided text parts are a display representation, not missing facts.
    # Flatten only fields whose template cell already holds a list or multiline text;
    # objects/mixed arrays still require review rather than Python stringification.
    invoice = value.get("invoice")
    if isinstance(invoice, dict):
        for key in ("seller_address", "customer_address", "customer_contract_no", "pi_no", "main_mark", "side_mark"):
            parts = invoice.get(key)
            if isinstance(parts, list) and all(text(part) is not None for part in parts):
                if key == "customer_contract_no":invoice["_customer_contract_parts"] = list(parts)
                separator = ", " if key in ("customer_contract_no", "pi_no") else "\n"
                invoice[key] = separator.join(parts) if parts else None
    po_aliases = {"factory_po_no": "po_no", "row_factory_po_no": "row_po_no", "header_factory_po_no": "header_po_no"}
    for field in ("notices", "review_requests"):
        for entry in rows(value.get(field)):
            if isinstance(entry, dict):
                entry["paths"] = ["/".join([*p.split("/")[:-1], po_aliases.get(p.rsplit("/", 1)[-1], p.rsplit("/", 1)[-1])])
                                  if isinstance(p, str) else p for p in rows(entry.get("paths"))]
    shipping = getattr(package, "_shipping_source_name", None)
    for section in ("invoice", "packing_list"):
        obj = value.get(section)
        if not isinstance(obj, dict):
            continue
        for row in rows(obj.get("lines")) + (rows(obj.get("additional_charges")) if section == "invoice" else []):
            if not isinstance(row, dict):
                continue
            # Explicit purchase-PO field names remove model ambiguity. This is
            # a lossless key adapter; no identifier pattern or source parsing.
            for alias, internal in po_aliases.items():
                if alias in row:
                    row[internal] = row.pop(alias)
            # Internal matching IDs have no numeric business meaning. Normalize
            # equivalent JSON integer/text encodings on BOTH sides, losslessly.
            for key in ("line_id", "matched_invoice_line_id", "pallet_group_id"):
                if type(row.get(key)) is int:
                    row[key] = str(row[key])
            for field in (("source_ref",) if section == "invoice" else ("source_pl_ref", "source_pi_ref")):
                ref = row.get(field)
                if isinstance(ref, list) and len(ref) == 2:
                    ref = {"worksheet_name": ref[0], "physical_row": ref[1]}
                if section == "invoice":
                    owner = row.get("_source_name") or shipping
                elif field == "source_pi_ref":
                    matched = next((r for r in rows(value.get("invoice", {}).get("lines")) if isinstance(r, dict) and r.get("line_id") == row.get("matched_invoice_line_id")), {})
                    owner = matched.get("_source_name") or shipping
                else:
                    owner = row.get("_source_name")
                if not isinstance(ref, dict) or not owner or ref.get("source_name", owner) != owner:
                    continue
                sheet, physical_row = ref.get("worksheet_name"), number(ref.get("physical_row"), integer=True)
                if not isinstance(sheet, str) or (owner, sheet) not in package._source_sheet_order or type(physical_row) is not int or physical_row < 1:
                    continue
                row[field] = canonical_source_row_token(owner, sheet, physical_row)
    from .source_consistency import normalize_bases
    normalize_bases(value.get("invoice", {}).get("source_summary"))
    for summary in rows(value.get("packing_list", {}).get("source_summaries")):
        normalize_bases(summary)
    return value


def inspect_result(result, source_names=(), *, confirmed_paths=()):
    """Collect concrete local defects. Missing optional values are not retries."""
    problems = []
    for section, fields, numeric in (
        ("invoice", INVOICE_TEXT, {"quantity": True, "unit_price": False}),
        ("packing_list", PACKING_TEXT, {"pcs_per_carton": True, "cartons": True, "quantity": True,
                                      "crate_pallets": True, "net_weight": False, "gross_weight": False}),
    ):
        obj = result.get(section, {})
        if not isinstance(obj, dict):
            problems.append(issue("/" + section, "识别结果应为对象，尚无可用字段"))
            continue
        for index, row in enumerate(rows(obj.get("lines"))):
            prefix = f"/{section}/lines/{index}"
            if not isinstance(row, dict):
                problems.append(issue(prefix, "明细应为对象；请恢复原件中的该项内容"))
                continue
            ref = identity(row.get("source_ref" if section == "invoice" else "source_pl_ref"))
            source = row.get("_source_name") or (ref.source_name if ref else None)
            for key in fields:
                value = row.get(key)
                if key == "pallet_no" and number(value, integer=True) is not None:
                    continue  # Lossless JSON number/text representation, not a business correction.
                if value is not None and (not isinstance(value, str) or any(ord(c)<32 and c not in "\t\n\r" for c in value)):
                    problems.append(issue(prefix + "/" + key, "该文字字段返回了不可写入的类型", source=source))
            for key, integer in numeric.items():
                value = row.get(key)
                if value is not None and number(value, integer=integer) is None:
                    problems.append(issue(prefix + "/" + key, "数值或单位尚未规范；不能以零代替未知", source=source))
            if section == "invoice" and obj.get("customer_code") == "E901":
                calculated = e901_line_amount(row)
                source_amount = number(row.get("source_amount"))
                unknown_fee = any(row.get(flag) is not False and (number(row.get(rate)) is None or number(row.get(count)) is None)
                    for flag, rate, count in (("bag_fee_applicable", "bag_fee_per_piece", "quantity"),
                                              ("label_fee_applicable", "label_fee_per_carton", "billing_cartons")))
                mismatch = calculated is not None and source_amount is not None and decimal_text(calculated, 2) != decimal_text(source_amount, 2)
                path = prefix + "/billing_cartons"
                if (unknown_fee or mismatch) and path not in confirmed_paths and not _explained_difference(result, {path, prefix + "/amount"}, source):
                    reason = ("费用适用性、费率或计费数量未确定，请结合原行公式核对；公式明确不收费时给false，不能把未知当零。" if unknown_fee else
                              "按已识别计费明细计算金额为 " + decimal_text(calculated, 2) + "，原行金额为 " + decimal_text(source_amount, 2) + "。请核对原公式的计费除数及费用；不是要求改数凑合计。")
                    problems.append({**issue(path, reason, source=source), "e901_fee_review": True, "e901_fee_amount_difference": mismatch, "retain_on_review_failure": True})
            for key in ("carton_size_cm", "pallet_size_cm") if section == "packing_list" else ():
                if row.get(key) is not None and size(row[key]) is None:
                    problems.append(issue(prefix + "/" + key, "尺寸须为同一单位的三轴正数，无法确定时留空", source=source))
            if section == "packing_list" and row.get("pallet_tare_weight") is not None and (
                number(row.get("pallet_tare_weight")) is None or (number(row.get("pallet_tare_weight")) != 0 and type(row.get("pallet_tare_included")) is not bool)
            ):
                problems.append(issue(prefix + "/pallet_tare_included", "托盘自重或是否已含在行毛重中未确定，请复核", source=source))
            net, gross = number(row.get("net_weight")), number(row.get("gross_weight"))
            if net is not None and gross is not None and gross < net:
                problems.append(issue(prefix + "/gross_weight", "行毛重小于行净重；请复核重量口径和单位", source=source))
            if ref and source_names and (ref.source_name not in source_names or (row.get("_source_name") and ref.source_name != row["_source_name"])):
                problems.append(issue(prefix + ("/source_ref" if section == "invoice" else "/source_pl_ref"),
                                      "来源标识未指向本次输入，需复核追溯位置", source=source))
    # Compare model-given group counts with its own source summary. This is a
    # review request, never a source parser or an automatic count replacement.
    packing = result.get("packing_list", {})
    if isinstance(packing, dict):
        grouped = {}
        for i, row in enumerate(rows(packing.get("lines"))):
            if not isinstance(row, dict):
                continue
            ref = identity(row.get("source_pl_ref"))
            source = row.get("_source_name") or (ref.source_name if ref else None)
            group = text(row.get("pallet_group_id"))
            grouped.setdefault((source, group or f"unknown-{i}"), []).append((i, row))
        for (source, _), members in grouped.items():
            labels = {str(row["pallet_no"]).strip() for _, row in members
                      if row.get("pallet_no") is not None and str(row["pallet_no"]).strip()}
            if len(labels) > 1 and f"/packing_list/lines/{members[0][0]}/pallet_group_id" not in confirmed_paths:
                problems.append({**issue(f"/packing_list/lines/{members[0][0]}/pallet_group_id",
                    "同一包装组内给了不同原生托号；请复核是否误把独立托盘合组，保留各自尺寸和组托数。只有原件明确共同组成一组才保留并确认，不能按同货号或同尺寸合组", source=source),
                    "confirmation_required": True})
        for summary in rows(packing.get("source_summaries")):
            if not isinstance(summary, dict) or summary.get("scope") != "whole_file":
                continue
            totals = summary.get("totals")
            expected = number(totals.get("total_pallets"), integer=True) if isinstance(totals, dict) else None
            source = summary.get("source_name")
            groups = [members for (owner, _), members in grouped.items() if owner == source]
            if expected is None or not groups:
                continue
            counts = []
            for members in groups:
                values = [number(row.get("crate_pallets"), integer=True) for _, row in members if row.get("crate_pallets") is not None]
                counts.append(values[0] if values and all(v == values[0] for v in values) else None)
            if total(counts) != expected:
                for members in groups:
                    path = f"/packing_list/lines/{members[0][0]}/crate_pallets"
                    if path not in confirmed_paths and not _explained_difference(result, {path, "/packing_list/total_pallets"}, source):
                        problems.append({**issue(path,
                            "模型给定的组托数与其识别的原件总托数不一致或不完整；复核原生组、组托总数和自重口径，不为相等而改事实", source=source),
                            "confirmation_required": True, "retain_on_review_failure": True})
    # A narrow arithmetic contradiction in model-provided facts can expose a
    # mistaken inclusion flag. Ask the model; never infer or change a source value.
    if isinstance(packing, dict):
        for summary in rows(packing.get("source_summaries")):
            if not isinstance(summary, dict) or summary.get("scope") != "whole_file" or summary.get("gross_weight_basis") != "includes_pallets":
                continue
            source = summary.get("source_name")
            source_groups = [members for (owner, _), members in grouped.items() if owner == source]
            facts = summary.get("totals")
            expected = number(facts.get("total_gross_weight")) if isinstance(facts, dict) else None
            gross = total(number(row.get("gross_weight")) for members in source_groups for _, row in members)
            included = []
            for members in source_groups:
                given = [(i, number(row.get("pallet_tare_weight"))) for i, row in members if row.get("pallet_tare_weight") is not None]
                flags = [row.get("pallet_tare_included") for _, row in members if row.get("pallet_tare_weight") is not None]
                if given and given[0][1] is not None and all(t == given[0][1] for _, t in given) and all(f is True for f in flags):
                    included.append(given[0])
            tare = total(t for _, t in included)
            if (expected is not None and gross is not None and tare is not None and tare > 0
                    and abs(expected - gross - tare) <= Decimal("0.01")):
                for i, _ in included:
                    path = f"/packing_list/lines/{i}/pallet_tare_included"
                    if not _explained_difference(result, {path, "/packing_list/total_gross_weight"}, source):
                        problems.append(issue(path,
                            "已给定的含托总重恰等于明细毛重另加托盘自重，但标记却称明细已含托重；请按原件公式和口径复核，不能为对齐合计而改数", source=source))
    invoice = result.get("invoice", {})
    packing = result.get("packing_list", {})
    if isinstance(invoice, dict):
        pi_numbers = {text(n) for n in rows(invoice.get("pi_numbers")) if text(n)}
        detail_rows = [(i, row) for i, row in enumerate(rows(invoice.get("lines"))) if isinstance(row, dict)]
        assigned = {text(row.get("pi_no")) for _, row in detail_rows if text(row.get("pi_no"))}
        if (len(pi_numbers) > 1 and detail_rows and all(text(row.get("pi_no")) for _, row in detail_rows)
                and pi_numbers - assigned):
            for i, _ in detail_rows:
                if f"/invoice/lines/{i}/pi_no" in confirmed_paths:
                    continue
                problems.append({**issue(f"/invoice/lines/{i}/pi_no",
                    "多值PI表头与全部已赋值的逐行PI归属覆盖不同；请按原文及明确的跨文件对应复核。不能仅按列表顺序、文件名或首号分配。证据不足的行号留空，真实有据的归属保留并确认"),
                    "confirmation_required": True})
        for key in HEADERS + ("shipped_from", "shipped_to", "currency"):
            if invoice.get(key) is not None and not isinstance(invoice[key], str):
                problems.append(issue("/invoice/" + key, "表头文字返回了不可写入的类型"))
        for i, charge in enumerate(rows(invoice.get("additional_charges"))):
            if not isinstance(charge, dict):
                continue
            amount = number(charge.get("amount"), signed=True)
            q, p = number(charge.get("quantity")), number(charge.get("unit_price"), signed=True)
            if amount is not None and q is not None and p is not None and _rounded(product(q, p), "0.01") != _rounded(amount, "0.01"):
                problems.append(issue(f"/invoice/additional_charges/{i}/amount", "费用金额与数量×单价不一致；复核原件口径"))
    if isinstance(invoice, dict) and isinstance(packing, dict):
        by_id = {row.get("line_id"): row for row in rows(invoice.get("lines")) if isinstance(row, dict) and row.get("line_id")}
        for i, row in enumerate(rows(packing.get("lines"))):
            if not isinstance(row, dict):
                continue
            matched = row.get("matched_invoice_line_id")
            if matched and matched not in by_id:
                problems.append(issue(f"/packing_list/lines/{i}/matched_invoice_line_id", "对应的 PI 明细不存在；复核关联，不能猜配", source=row.get("_source_name")))
        invoice_indexes = {id(row): i for i, row in enumerate(rows(invoice.get("lines")))}
        for key, row in by_id.items():
            linked = [(i, x) for i, x in enumerate(rows(packing.get("lines"))) if isinstance(x, dict) and x.get("matched_invoice_line_id") == key]
            # A model-established relationship with a known PO on only one side
            # is evidence of a possible omission, not permission to copy it.
            def unexplained_blank(path, current, peer_values, source=None):
                if text(current) or not any(text(v) for v in peer_values) or path in confirmed_paths:
                    return
                # A missing value in one document is not missing across an
                # already established cross-document relationship. Recheck its
                # applicability once; explicit uncertainty/invalidity stands.
                explained = any(isinstance(n, dict) and n.get("status") in {"invalid", "uncertain"}
                                and text(n.get("reason")) and n.get("source_name") in (None, source)
                                and path in rows(n.get("paths")) for n in rows(result.get("notices")))
                if not explained:
                    problems.append({**issue(path,
                        "已关联的另一份单据识别到了采购PO，但本项为空。请按原文及已确认的明细对应判断适用范围；确认属于此产品时在本项给完整PO。不能仅以Shipping PI自身未印PO、而PO来自工厂箱单为由置空。存在角色或归属歧义则保持null并准确说明，不能机械沿用前行或客户订单号", source=source),
                        "po_coverage": True})
            invoice_path = f"/invoice/lines/{invoice_indexes[id(row)]}/po_no"
            invoice_ref = identity(row.get("source_ref"))
            unexplained_blank(invoice_path, row.get("po_no"),
                              [x.get("row_po_no") or x.get("header_po_no") for _, x in linked],
                              invoice_ref.source_name if invoice_ref else None)
            for i, x in linked:
                owner = x.get("_source_name")
                if any(isinstance(r, dict) and r.get("_source_name") == owner
                       and (text(r.get("row_po_no")) or text(r.get("header_po_no")))
                       for r in rows(packing.get("lines"))):
                    unexplained_blank(f"/packing_list/lines/{i}/row_po_no",
                                      x.get("row_po_no") or x.get("header_po_no"), [row.get("po_no")], owner)
            q = number(row.get("quantity"))
            pq = total(number(x.get("quantity")) for _, x in linked)
            if linked and not rows(result.get("_incomplete_sources")) and q is not None and pq is not None and pq != q:
                for i, x in linked:
                    if _explained_difference(result, {
                        f"/packing_list/lines/{i}/quantity",
                        f"/packing_list/lines/{i}/matched_invoice_line_id",
                    }, x.get("_source_name"), category="quantity") or _explained_difference(result,
                        {f"/invoice/lines/{invoice_indexes[id(row)]}/quantity"},
                        (identity(row.get("source_ref")).source_name if identity(row.get("source_ref")) else None), category="quantity") :
                        continue
                    problems.append(issue(f"/packing_list/lines/{i}/matched_invoice_line_id",
                                          "关联箱单数量合计与 PI 不同；复核对应、数量和单位，原件确有差异时保留各自事实并提示",
                                          source=x.get("_source_name")))
    return problems


def _explained_difference(result, paths, source, *, category=None):
    """An explicit model explanation resolves a source difference, not a technical defect."""
    for notice in rows(result.get("notices")):
        if (isinstance(notice, dict) and notice.get("status") == "difference"
                and not (category == "quantity" and notice.get("category") == "amount")
                and text(notice.get("reason")) and notice.get("source_name") in (None, source)
                and any(p in paths for p in rows(notice.get("paths")))):
            return True
    return False


def prepare(package, result, document_date):
    """Project model values into the existing templates; do not re-recognize."""
    result = normalize_references(package, result)
    from .source_consistency import complete_references
    result = complete_references(package, result)
    from .implementation import InvoicePLValidationError
    raw_inv, raw_pl = result.get("invoice"), result.get("packing_list")
    if not isinstance(raw_inv, dict) or not isinstance(raw_pl, dict):
        raise InvoicePLValidationError("no usable invoice/packing result", code="NO_USABLE_RESULT")
    if not rows(raw_inv.get("lines")) and not rows(raw_pl.get("lines")):
        raise InvoicePLValidationError("no usable detail result", code="NO_USABLE_RESULT")
    has_fact = any(isinstance(row,dict) and any(text(row.get(key)) is not None for key in ("item_no","description"))
                   or isinstance(row,dict) and any(number(row.get(key)) is not None for key in ("quantity","cartons","net_weight","gross_weight"))
                   for row in rows(raw_inv.get("lines")) + rows(raw_pl.get("lines")))
    if not has_fact:
        raise InvoicePLValidationError("no usable detail facts", code="NO_USABLE_RESULT")
    source_names = package._source_material_names or ()
    warnings = list(getattr(package, "_review_warnings", []))
    warnings.extend(inspect_result(result, source_names, confirmed_paths=getattr(package, "_review_confirmed_paths", ())))

    def missing(path, value, source=None):
        if value is None:
            warnings.append(issue(path, "未取得可用值，具体原因尚未确定", source=source, review=False))
        return value

    def ref_value(value, expected_source=None):
        parsed = identity(value)
        return value if parsed and parsed.source_name in source_names and (expected_source is None or parsed.source_name == expected_source) and (parsed.source_name, parsed.worksheet_name) in package._source_sheet_order else None

    inv = {key: text(raw_inv.get(key)) for key in HEADERS}
    inv.update({key: text(raw_inv.get(key)) for key in ("shipped_from", "shipped_to", "currency", "customer_code", "shipped_per", "container_no", "footer_text", "invoice_date")})
    pi_numbers = [v for x in rows(raw_inv.get("pi_numbers")) if (v := text(x))]
    inv["pi_numbers"] = list(dict.fromkeys(pi_numbers))
    if inv["pi_numbers"] and not result.get("_header_source_name"):
        # Render the model's complete header list; never infer row membership.
        inv["pi_no"] = ", ".join(inv["pi_numbers"])
    for key in HEADERS:
        missing("/invoice/" + key, inv[key])
    # Model owns display/cleanup. Do not parse PO spelling or use payee as seller.
    for key in ("main_mark", "side_mark"):
        if inv[key]:
            inv[key] = " ".join(inv[key].splitlines())
    lines, by_id = [], {}
    ids = [text(x.get("line_id")) for x in rows(raw_inv.get("lines")) if isinstance(x, dict)]
    duplicate_ids = {key for key in ids if key and ids.count(key) > 1}
    for i, raw in enumerate(rows(raw_inv.get("lines"))):
        raw = raw if isinstance(raw, dict) else {}
        line = {key: text(raw.get(key)) for key in INVOICE_TEXT}
        line["_source_name"] = raw.get("_source_name") or getattr(package, "_shipping_source_name", None)
        line["source_ref"] = ref_value(raw.get("source_ref"), line["_source_name"])
        line["po_source_refs"] = list(rows(raw.get("po_source_refs")))
        line["currency"] = line.get("currency") or inv["currency"]
        line_id = text(raw.get("line_id")) or f"invoice-{i + 1}"
        if line_id in by_id:
            warnings.append(issue(f"/invoice/lines/{i}/line_id", "内部行标识重复；对应关系不能据此确定", review=False))
            line_id = f"invoice-internal-{i + 1}"
        line["line_id"] = line_id
        line["quantity"] = missing(f"/invoice/lines/{i}/quantity", number(raw.get("quantity"), integer=True))
        price = number(raw.get("unit_price"))
        line["unit_price"] = missing(f"/invoice/lines/{i}/unit_price", decimal_text(price))
        line["amount"] = decimal_text(product(line["quantity"], price), 2)
        for key in ("bag_fee_per_piece", "label_fee_per_carton", "billing_cartons", "pricing_quantity"):
            line[key] = decimal_text(number(raw.get(key)))
        line["image_ref"] = deepcopy(raw.get("image_ref")) if isinstance(raw.get("image_ref"), dict) else None
        lines.append(line)
        by_id[line_id] = line
    inv["lines"] = lines
    charges = []
    for i, raw in enumerate(rows(raw_inv.get("additional_charges"))):
        raw = raw if isinstance(raw, dict) else {}
        amount = number(raw.get("amount"), signed=True)
        q, p = number(raw.get("quantity"), integer=True), number(raw.get("unit_price"), signed=True)
        charges.append({"description": text(raw.get("description")), "quantity": q,
                        "unit_price": decimal_text(p), "amount": decimal_text(amount, 2),
                        "source_ref": ref_value(raw.get("source_ref")), "_source_name": raw.get("_source_name"),
                        "currency": text(raw.get("currency")) or inv["currency"]})
        missing(f"/invoice/additional_charges/{i}/amount", charges[-1]["amount"])
    inv["additional_charges"] = charges
    inv["total_quantity"] = int(q) if (q := total(line["quantity"] for line in lines)) is not None and lines else None
    merchandise = total(number(line["amount"]) for line in lines) if lines else None
    inv["merchandise_total"] = decimal_text(merchandise, 2)
    inv["grand_total"] = decimal_text(total([merchandise, total(number(c["amount"], signed=True) for c in charges)]), 2)

    groups = {}
    pl_lines = []
    source_order = {name: i for i, name in enumerate(source_names)}
    for i, raw in enumerate(rows(raw_pl.get("lines"))):
        raw = raw if isinstance(raw, dict) else {}
        source_ref = ref_value(raw.get("source_pl_ref"), raw.get("_source_name"))
        ref = identity(source_ref)
        source_name = raw.get("_source_name") or (ref.source_name if ref else source_names[1] if len(source_names)==2 else None)
        matched_id = text(raw.get("matched_invoice_line_id"))
        matched = by_id.get(matched_id) if matched_id not in duplicate_ids else None
        group_name = text(raw.get("pallet_group_id"))
        # A model-identified native group may continue on another worksheet.
        # Worksheet coordinates are trace data, not a second grouping rule.
        key = (source_name, group_name if source_name and group_name else f"unknown-{i}")
        group = groups.setdefault(key, {"rows": [], "sources": [], "position": i, "known": group_name is not None and source_name is not None})
        group["sources"].append(raw)
        line = {"line_id": text(raw.get("line_id")) or f"packing-{i + 1}",
                "matched_invoice_line_id": matched["line_id"] if matched else None,
                "pi_no": matched["pi_no"] if matched else None,
                "item_no": matched["item_no"] if matched else None,
                "source_item_no": text(raw.get("item_no")),
                "description": text(raw.get("description")) or (matched["description"] if matched else None),
                "description_group": matched["description_group"] if matched else text(raw.get("description_group")),
                "source_pi_ref": matched["source_ref"] if matched else None,
                "source_pl_ref": source_ref, "po_no": text(raw.get("row_po_no")) or text(raw.get("header_po_no")),
                "carton_size_cm": size(raw.get("carton_size_cm"))}
        for name in ("pcs_per_carton", "cartons", "quantity", "net_weight", "gross_weight"):
            value = number(raw.get(name), integer=name in {"pcs_per_carton", "cartons", "quantity"})
            line[name] = decimal_text(value) if isinstance(value, Decimal) else value
            if name != "pcs_per_carton":
                missing(f"/packing_list/lines/{i}/{name}", line[name], source_name)
        net, gross = number(line["net_weight"]), number(line["gross_weight"])
        # Keep already-matched product text without extracting new business fields.
        product_keys = ("description_group", "description", "specification", "packaging_method")
        line["_packing_product_context"] = "\n".join(dict.fromkeys(str(raw[k]) for k in product_keys if raw.get(k)))
        if matched and matched.get("_component_source_context"):
            line["_pi_product_context"] = "\n".join(x for x in (
                matched.get("description"), matched.get("_component_specification"),
                "原PI整套上下文（不代表本组件规格）：\n" + matched["_component_source_context"]) if x)
        else:
            line["_pi_product_context"] = "\n".join(dict.fromkeys(str(matched[k]) for k in product_keys if matched.get(k))) if matched else ""
        product_identity = matched or raw
        line["_group_product_context"] = "\n".join(dict.fromkeys(str(product_identity[k]) for k in product_keys[:-1] if product_identity.get(k)))
        line["_identified_packaging_methods"] = "\n".join(dict.fromkeys(x for x in (
            text(raw.get("packaging_method")), matched.get("packaging_method") if matched else None) if x)) or None
        line.update(specification=text(raw.get("specification")) or (matched.get("specification") if matched else None),
                    packaging_method=text(raw.get("packaging_method")) or (matched.get("packaging_method") if matched else None),
                    factory_code=text(raw.get("factory_code")) or (matched.get("factory_code") if matched else None),
                    customer_po_no=matched.get("customer_po_no") if matched else text(raw.get("customer_po_no")))
        if not matched:
            warnings.append(issue(f"/packing_list/lines/{i}/matched_invoice_line_id", "尚未确定 PI 对应项；保留箱单描述及数量，PI 货号和追溯留空", source=source_name, review=False))
        group["rows"].append(line)
    # Sort by model-selected PI association and original input order, without
    # extracting a factory code from a PO or requiring contiguous source cells.
    inv_order = {line["line_id"]: i for i, line in enumerate(lines)}
    def row_order(row):
        ref = identity(row.get("source_pl_ref"))
        return (package._source_sheet_order.get((ref.source_name, ref.worksheet_name), 999999), ref.physical_row) if ref else (999999, 999999)
    for group in groups.values():
        group["rows"].sort(key=row_order)
    ordered = sorted(groups.items(), key=lambda item: (
        min((inv_order.get(r["matched_invoice_line_id"], len(lines)) for r in item[1]["rows"]), default=len(lines)),
        source_order.get(item[0][0], len(source_order)), row_order(item[1]["rows"][0]), item[1]["position"]))
    out_groups, extra_weights = [], []
    for i, (key, group) in enumerate(ordered, 1):
        source_name, native = key
        first_ref = identity(group["rows"][0]["source_pl_ref"])
        worksheet = first_ref.worksheet_name if first_ref else None
        gid = f"pallet-group-{i}"
        def unanimous(name, converter):
            values = [converter(r.get(name)) for r in group["sources"] if r.get(name) is not None]
            values = [v for v in values if v is not None]
            if not values or any(value != values[0] for value in values):
                return None
            return values[0]
        count = unanimous("crate_pallets", lambda v: number(v, integer=True))
        dimensions = unanimous("pallet_size_cm", size)
        if not group["known"]:
            count, dimensions = (0 if count == 0 else None), None
        cbm = product(*(number(dimensions[x]) for x in ("length", "width", "height")), count, Decimal("0.000001")) if dimensions else None
        cbm_basis = "pallet_dimensions"
        declared_bases = {summary.get("cbm_basis") for summary in rows(raw_pl.get("source_summaries"))
                          if isinstance(summary, dict) and summary.get("source_name") == source_name and summary.get("scope") == "whole_file"}
        output_basis = unanimous("volume_basis", lambda v: v if v in ("cartons", "pallets", "source_group", "unknown") else None)
        if output_basis is None and any(r.get("volume_basis") is not None for r in group["sources"]):
            output_basis = "unknown"
        if output_basis in {"source_group", "unknown"}:
            cbm = None
        if output_basis == "cartons" or (output_basis is None and (count == 0 or (cbm is None and declared_bases == {"cartons"}))):
            cbm_basis = "carton_dimensions"
            cbm = total(product(*(number(r["carton_size_cm"][x]) for x in ("length", "width", "height")),
                                r["cartons"], Decimal("0.000001")) if r.get("carton_size_cm") else None for r in group["rows"])
        source_cbm = unanimous("group_cbm", number) if group["known"] else None
        if cbm is None and source_cbm is not None and output_basis in {None, "source_group"}:
            cbm, cbm_basis = source_cbm, "source_group"
        tare = unanimous("pallet_tare_weight", number)
        basis = unanimous("pallet_tare_included", lambda v: v if type(v) is bool else None)
        if tare is not None or any(r.get("pallet_tare_weight") is not None for r in group["sources"]):
            extra = Decimal(0) if tare == 0 else (Decimal(0) if basis is True else tare if basis is False else None) if group["known"] else None
            extra_weights.append(extra)
            if extra is None:
                warnings.append(issue("/packing_list/pallet_tare_weight", "已识别托盘自重，但是否计入行毛重未确定；毛重合计留空", source=source_name, review=False))
        # No tare fact is absence of an extra, never a guessed pallet weight.
        metadata = {"pallet_group_id": gid, "pallet_no": str(i) if group["known"] else None,
                    "final_pallet_no": str(i) if group["known"] else None, "source_file": source_name,
                    "source_worksheet": worksheet, "source_file_order": source_order.get(source_name, 0) + 1,
                    "source_pallet_group_id": native if group["known"] else None,
                    "source_pallet_no": unanimous("pallet_no", lambda value: text(value) or (str(n) if (n := number(value, integer=True)) is not None else None)),
                    "source_pl_ref": group["rows"][0]["source_pl_ref"], "crate_pallets": count,
                    "pallet_size_cm": dimensions, "cbm": decimal_text(cbm, 3), "cbm_unrounded": decimal_text(cbm),
                    "cbm_basis": cbm_basis, "source_group_cbm": decimal_text(source_cbm),
                    "pallet_tare_weight": decimal_text(tare), "pallet_tare_included": basis}
        out_groups.append(metadata)
        missing(f"/packing_list/pallet_groups/{i - 1}/crate_pallets", count, source_name)
        missing(f"/packing_list/pallet_groups/{i - 1}/pallet_size_cm", dimensions, source_name)
        pl_lines.extend({**r, "pallet_group_id": gid} for r in group["rows"])
    pl = {key: inv[key] for key in HEADERS}
    pl.update({key: inv[key] for key in ("shipped_per", "container_no", "invoice_date")})
    pl.update(pi_numbers=inv["pi_numbers"], lines=pl_lines, pallet_groups=out_groups,
              shipped_from_country=text(raw_pl.get("shipped_from_country")), shipped_to_country=text(raw_pl.get("shipped_to_country")))
    for name in ("cartons", "quantity", "net_weight", "gross_weight"):
        value = total(number(r[name]) for r in pl_lines) if pl_lines else None
        if name == "gross_weight":
            value = total([value, total(extra_weights)])
        pl["total_" + name] = decimal_text(value, 2) if "weight" in name else int(value) if value is not None else None
    pl["pallet_tare_weight"] = decimal_text(total(extra_weights), 2) if extra_weights else None
    pl["total_pallets"] = int(value) if (value := total(g["crate_pallets"] for g in out_groups)) is not None and out_groups else None
    pl["total_cbm"] = decimal_text(total(number(g["cbm_unrounded"]) for g in out_groups), 3) if out_groups else None
    # A failed/missing source must not yield a complete-looking partial total.
    missing_sources = rows(result.get("_incomplete_sources"))
    if missing_sources:
        for name in tuple(pl):
            if name.startswith("total_"):
                pl[name] = None
        warnings.extend(issue("/packing_list", "该箱单尚未形成完整明细，箱单合计留空", source=s, review=False) for s in missing_sources)
    data = {"document_date": document_date.isoformat(), "invoice": inv, "packing_list": pl}
    from .layout_data import prepare_layout, consolidate_pallets
    prepare_layout(result, data, warnings)
    from .summary_feedback import compare_summaries
    comparisons, summary_warnings = compare_summaries(result, data)
    from .source_consistency import cross_role_summaries
    cross_checks, cross_warnings = cross_role_summaries(result, data)
    comparisons.extend(cross_checks)
    summary_warnings.extend(cross_warnings)
    from .source_consistency import normalize_split_quantity_explanations
    normalize_split_quantity_explanations(result, data)
    from .notices import final_feedback
    package._run_warnings = final_feedback(package, result, data, warnings + summary_warnings)
    package._summary_comparisons = comparisons
    consolidate_pallets(pl)
    return data


def validate_document(value, kind):
    """Only renderer shape and writable values; no second source interpreter."""
    from .invoice_workbook import InvoiceWorkbookError, _REQUIRED_INVOICE_FIELDS, _REQUIRED_LINE_FIELDS, _REQUIRED_CHARGE_FIELDS
    from .packing_list_workbook import PackingListWorkbookError, _REQUIRED_FIELDS, _REQUIRED_LINE_FIELDS as PL_FIELDS
    error = InvoiceWorkbookError if kind == "invoice" else PackingListWorkbookError
    required = _REQUIRED_INVOICE_FIELDS if kind == "invoice" else _REQUIRED_FIELDS
    if not isinstance(value, dict) or not isinstance(value.get("lines"), list):
        raise error(f"{kind} document data is not renderable")
    missing = sorted(required - set(value))
    if missing:
        raise error("missing fields: " + ", ".join(missing))
    for i, row in enumerate(value["lines"]):
        needed = _REQUIRED_LINE_FIELDS if kind == "invoice" else PL_FIELDS
        if not isinstance(row, dict) or needed - set(row):
            raise error(f"{kind}.lines[{i}] has an incomplete renderer shape")
        for field in ("quantity", "unit_price", "amount", "cartons", "net_weight", "gross_weight", "pcs_per_carton"):
            if row.get(field) is not None and number(row[field]) is None:
                raise error(f"{kind}.lines[{i}].{field} is not a writable finite number")
        if kind == "invoice" and value.get("layout", "standard") == "standard":
            expected = decimal_text(product(number(row["quantity"]), number(row["unit_price"])), 2)
            if row["amount"] != expected:
                raise error("Invoice line amount does not match its known operands")
    if kind == "invoice":
        for charge in value["additional_charges"]:
            if not isinstance(charge, dict) or _REQUIRED_CHARGE_FIELDS - set(charge):
                raise error("additional charge has an incomplete renderer shape")
            q, p, a = number(charge["quantity"]), number(charge["unit_price"], signed=True), number(charge["amount"], signed=True)
    else:
        groups = value.get("pallet_groups")
        if not isinstance(groups, list) or any(not isinstance(g, dict) for g in groups):
            raise error("pallet group metadata is not renderable")
        ids = [g.get("pallet_group_id") for g in groups]
        if len(ids) != len(set(ids)):
            raise error("pallet group metadata duplicates")
        previous, seen = None, set()
        for row in value["lines"]:
            key = row.get("pallet_group_id")
            if key not in ids:
                raise error(f"pallet group metadata is missing: {key}")
            if key != previous and key in seen:
                raise error("pallet group appears non-contiguously")
            seen.add(key)
            previous = key
    return value
