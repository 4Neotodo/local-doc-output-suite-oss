"""LLM-owned business facts; nullable projection and deterministic arithmetic.

No source-cell matching or business extraction takes place here. Unknown facts
stay unknown through dependent calculations. Issues are review inputs, not an
implicit list of conditions which the shipment must pass to be rendered.
"""
from __future__ import annotations

from copy import deepcopy
from datetime import date
from decimal import Decimal, InvalidOperation
import json
import re

from local_doc_output.source_materials import parse_canonical_source_row_token, canonical_source_row_token, validate_cell_coordinate
from .invoice_workbook import _exact_product, _exact_sum, _rounded

HEADERS = ("invoice_no", "pi_no", "seller_name", "seller_address", "customer_name",
           "customer_address", "customer_contract_no", "delivery_term", "main_mark", "side_mark")
INVOICE_TEXT = ("pi_no", "item_no", "description_group", "description", "po_no", "factory_code", "source_ref",
                "source_remark", "specification", "packaging_method", "customer_po_no", "hs_code", "pricing_group_id", "currency", "quantity_unit", "pricing_unit", "_component_evidence", "_component_source_context", "_component_specification")
PACKING_TEXT = ("matched_invoice_line_id", "pallet_group_id", "pallet_no", "item_no", "description",
                "description_group", "row_po_no", "header_po_no", "row_factory_po_no", "header_factory_po_no",
                "source_pl_ref", "source_remark")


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


def e901_goods_only(row):
    """原行金额恰等于数量×单价、且模型未给任何费用事实：两项费用合计为零是算术结论（§14 ②）。

    原件例子：S7 E901-05 第63–80行（如 200×4.7=940），曾为此逐行发起高推理费用复核。
    """
    if any(row.get(flag) is True for flag in ("bag_fee_applicable", "label_fee_applicable")):
        return False
    if any(number(row.get(key)) is not None for key in ("bag_fee_per_piece", "label_fee_per_carton", "billing_cartons")):
        return False
    goods = product(number(row.get("quantity")), number(row.get("unit_price")))
    source = number(row.get("source_amount"))
    return goods is not None and source is not None and decimal_text(goods, 2) == decimal_text(source, 2)


def e901_line_amount(row):
    if number(row.get('quantity')) == 0:
        return Decimal(0)
    if e901_goods_only(row):
        return product(number(row.get("quantity")), number(row.get("unit_price")))
    costs = [product(number(row.get("quantity")), number(row.get("unit_price")))]
    for flag, rate, count in (("bag_fee_applicable", "bag_fee_per_piece", "quantity"),
                               ("label_fee_applicable", "label_fee_per_carton", "billing_cartons")):
        costs.append(Decimal(0) if row.get(flag) is False else
                     product(number(row.get(rate)), number(row.get(count))))
    return total(costs)


def _cells_on_row(ref, cells):
    """所引原件行上的数字格（数值或公式缓存）：[(坐标, 数值)]。"""
    found = []
    for (sheet, coordinate), fact in cells.get(ref.source_name, {}).items():
        if sheet == ref.worksheet_name and validate_cell_coordinate(coordinate)[0] == ref.physical_row:
            try:
                found.append((coordinate, fact.numeric_value()))
            except ValueError:
                pass
    return found


def _read_back(value, row_cells):
    """给值在该行原件数字格中的出处：先要求相等，再接受按给值位数（或两位小数）四舍五入后相等；对不上或有多个不同值为 None。"""
    given = number(value)
    if given is None:
        return None
    places = max(0, -given.as_tuple().exponent)
    found = [c for c in row_cells if c[1] == given] or [
        c for c in row_cells if _rounded(c[1], format(Decimal(1).scaleb(-places), "f")) == given or decimal_text(c[1], 2) == decimal_text(given, 2)]
    return found if len({decimal_text(v, 2) for _, v in found}) == 1 else None


def bind_e901_amounts(value, cells):
    """E901 行的原行金额回读（§14 ①）：记下能在该行原件单元格回读到的原金额，供取值、反算和复核取舍使用。

    同一原件行被两条以上明细引用时，一个金额不能分给几行，都不绑定。每次规范化重新计算，不沿用模型给的同名键。
    """
    value.pop("_source_amounts", None)
    invoice = value.get("invoice")
    if not isinstance(invoice, dict) or str(invoice.get("customer_code") or "").strip().upper() != "E901":
        return
    found, claims = {}, {}
    for i, row in enumerate(rows(invoice.get("lines"))):
        ref = identity(row.get("source_ref")) if isinstance(row, dict) else None
        if ref is None:
            continue
        key = (ref.source_name, ref.worksheet_name, ref.physical_row)
        claims[key] = claims.get(key, 0) + 1
        row_cells = _cells_on_row(ref, cells)
        amount = _read_back(row.get("source_amount"), row_cells)
        if amount:
            found[i] = (key, {"value": decimal_text(amount[0][1]), "source_name": ref.source_name, "worksheet_name": ref.worksheet_name,
                              "physical_row": ref.physical_row, "cell": amount[0][0] if len(amount) == 1 else None})
    value["_source_amounts"] = {f"/invoice/lines/{i}": entry for i, (key, entry) in found.items() if claims[key] == 1}


_SIZE_TEXT = re.compile(r"\s*(\d+(?:\.\d+)?)\s*[*xX×]\s*(\d+(?:\.\d+)?)\s*[*xX×]\s*(\d+(?:\.\d+)?)\s*(?:mm|cm|m)?\s*", re.IGNORECASE)
_TO_CM = {"mm": Decimal("0.1"), "cm": Decimal(1), "m": Decimal(100)}


def _printed(value):
    """原件数字格的印出值（去掉二进制浮点尾差，如 6.603607500000001 → 6.6036075）。"""
    return Decimal(format(float(value), ".15g"))


def _equal_at_printed(printed, calculated, places=None):
    """计算值按原件印出位数四舍五入后与原件相等。"""
    places = max(0, -printed.as_tuple().exponent) if places is None else places
    quantum = format(Decimal(1).scaleb(-places), "f")
    return _rounded(calculated, quantum) == _rounded(printed, quantum)


def _owner_of(row):
    ref = identity(row.get("source_pl_ref"))
    return row.get("_source_name") or (ref.source_name if ref else None)


def _withdraw_notice_paths(value, paths):
    """已由原件算术证实的字段不再保留“缺失／存疑”说明。"""
    kept = []
    for entry in rows(value.get("notices")):
        if isinstance(entry, dict) and entry.get("status") in {"missing", "uncertain", "invalid"} and set(rows(entry.get("paths"))) & paths:
            entry = {**entry, "paths": [p for p in rows(entry.get("paths")) if p not in paths]}
            if not entry["paths"]:
                continue
        kept.append(entry)
    if "notices" in value:
        value["notices"] = kept


def bind_carton_sizes(value, cells):
    """纸箱尺寸回读（§14 ①②）：该行原件尺寸格原文按 mm／cm／m 三种单位中恰一种，使 尺寸×箱数 在印出位数内
    等于该行原件印出的材积时，采用该单位与尺寸（含首答给空的情形）；多种或零种成立照旧。

    首答给了尺寸时只看与首答数值同一组数字的那一格；首答给空时该行须恰有一格三轴尺寸原文。
    同一原件行被两条以上明细引用时不采用。原件例子：S7 E901-01 第51行 26*17*12（表头 MM）、4 箱，
    原件材积 0.021216 = 4×0.26×0.17×0.12，只有按厘米成立；密度复核曾把它改成 null，整票总材积留空。
    """
    value.pop("_source_carton_sizes", None)
    lines = rows(value.get("packing_list", {}).get("lines")) if isinstance(value.get("packing_list"), dict) else []
    claims = {}
    for row in lines:
        ref = identity(row.get("source_pl_ref")) if isinstance(row, dict) else None
        if ref:
            claims[(ref.source_name, ref.worksheet_name, ref.physical_row)] = claims.get((ref.source_name, ref.worksheet_name, ref.physical_row), 0) + 1
    adopted = {}
    for i, row in enumerate(lines):
        ref = identity(row.get("source_pl_ref")) if isinstance(row, dict) else None
        cartons = number(row.get("cartons")) if ref else None
        if not ref or cartons is None or cartons <= 0 or claims[(ref.source_name, ref.worksheet_name, ref.physical_row)] != 1:
            continue
        facts = [(c, f) for (sheet, c), f in cells.get(ref.source_name, {}).items()
                 if sheet == ref.worksheet_name and validate_cell_coordinate(c)[0] == ref.physical_row]
        printed = []    # 整数格（箱数、件数等）按 0 位小数比较会与任意体积巧合，不作材积证据
        for _, fact in facts:
            try:
                if fact.numeric_value() > 0 and _printed(fact.numeric_value()) != _printed(fact.numeric_value()).to_integral_value():
                    printed.append(_printed(fact.numeric_value()))
            except ValueError:
                pass
        texts = []
        for coordinate, fact in facts:
            if fact.value_type == "STRING" and fact.value_text is not None:
                found = _SIZE_TEXT.fullmatch(str(json.loads(fact.value_text)))
                if found:
                    texts.append((coordinate, [Decimal(n) for n in found.groups()]))
        given = size(row.get("carton_size_cm"))
        if given is not None:
            mine = [number(given[k]) for k in ("length", "width", "height")]
            texts = [(c, nums) for c, nums in texts if any(all(n * f == m for n, m in zip(nums, mine)) for f in _TO_CM.values())]
        if len(texts) != 1:
            continue
        coordinate, nums = texts[0]
        readings = []
        for unit, factor in _TO_CM.items():
            dims = [n * factor for n in nums]
            volume = product(*dims, cartons, Decimal("0.000001"))
            if any(_equal_at_printed(p, volume) for p in printed):
                readings.append((unit, dims))
        if len(readings) != 1:
            continue
        unit, dims = readings[0]
        if given is None or [number(given[k]) for k in ("length", "width", "height")] != dims:
            row["carton_size_cm"] = [decimal_text(d.normalize()) for d in dims]
        adopted[f"/packing_list/lines/{i}/carton_size_cm"] = {"cell": coordinate, "unit": unit}
    if adopted:
        value["_source_carton_sizes"] = adopted
        _withdraw_notice_paths(value, set(adopted))


def bind_address_lines(invoice, cells):
    """地址按原件分格分行（§14 ① 取值绑定）：地址（只比字母和数字）恰等于原件同一列自上而下连续两格以上的文字时
    （首格可带“标签：”，取冒号后的部分；模型连标签一起给时同样认），改为这些格的原文逐格成行；找不到或不止一处时不动。

    原件例子：01af1fec 验收 E901-05 B4、B5 两格的客户地址，模型有时以换行分两行、有时以“, ”合成一行，
    成品地址时而一行时而两行。
    """
    def key(value):
        return "".join(ch for ch in value.casefold() if ch.isalnum())
    strings = {}
    for source, facts in cells.items():
        for (sheet, coordinate), fact in facts.items():
            if fact.value_type != "STRING" or fact.value_text is None:
                continue
            cell = json.loads(fact.value_text)
            if isinstance(cell, str) and key(cell):
                row, column = validate_cell_coordinate(coordinate)
                strings[(source, sheet, row, column)] = cell.strip()
    for field in ("seller_address", "customer_address"):
        value = text(invoice.get(field))
        target = key(value) if value else ""
        if not target:
            continue
        found = []
        for (source, sheet, row, column), whole in strings.items():
            # 首格可带“标签：”（E901-05 B4“BUYER ADDRESS: Sample Trade District”），地址取冒号后的部分
            cell = re.split(r"[:：]", whole, maxsplit=1)[-1].strip()
            if not key(cell):
                continue
            # 模型给的地址可能连标签一起抄（2cf72273 第26轮 E901-1 首读“BUYER ADDRESS: Sample Trade District”）：整格也认，印出仍去掉标签
            parts, joined = [cell], key(whole) if key(whole) != key(cell) and target.startswith(key(whole)) else key(cell)
            while joined != target and target.startswith(joined):
                following = strings.get((source, sheet, row + len(parts), column))
                if following is None or not target.startswith(joined + key(following)):
                    break
                parts.append(following)
                joined += key(following)
            if joined == target and len(parts) > 1:
                found.append(parts)
        if len(found) == 1:
            invoice[field] = "\n".join(found[0])


def bind_pallet_tare(value, cells):
    """托重口径回读（§14 ①②）：某份箱单各组都未给托重、组托数都已给定时，原件印出的毛重合计在“托重计入”
    （货物行毛重＋每托重×各组托数）与“不计入”（货物行毛重）两种读法中恰一种在印出位数内相等，且计入读法的
    每托重能在原件回读到（汇总或托重说明所引区域中、不在货物行上的数字格），采用计入读法：各组锚点写入
    组托重、标记未含于行毛重，汇总口径为含托。没有每托重时，按 §7 核对唯一的整票托重格，
    只记在该来源，不拆到组（接续箱单货物 825＋PALLET 45＝870）。

    原件例子：S7 B902-01 第33行 托板 26 × 18 = 468，合计 21933.04 = 货物行 21465.04 + 468；
    首答托重为空时成品毛重少计 468。
    """
    from .summary_feedback import _printed_places
    packing = value.get("packing_list")
    if not isinstance(packing, dict):
        return
    lines = rows(packing.get("lines"))
    value.pop("_whole_pallet_tares", None)  # 复核可能改写明细或合计，每次按原件重新核对。
    for summary in rows(packing.get("source_summaries")):
        if not isinstance(summary, dict) or summary.get("scope") != "whole_file" or not isinstance(summary.get("totals"), dict):
            continue
        source, raw = summary.get("source_name"), summary["totals"].get("total_gross_weight")
        facts, printed = cells.get(source, {}), number(raw)
        owned = [(i, r) for i, r in enumerate(lines) if isinstance(r, dict) and _owner_of(r) == source]
        active = [(i, r) for i, r in owned if number(r.get("quantity")) != 0]
        if not facts or printed is None or not active or any(r.get("pallet_tare_weight") is not None for _, r in active):
            continue
        goods = total(number(r.get("gross_weight")) for _, r in active)
        groups = {}
        for i, r in active:
            groups.setdefault(text(r.get("pallet_group_id")), []).append((i, r))
        counts = {}
        for gid, members in groups.items():
            given = {number(r.get("crate_pallets"), integer=True) for _, r in members if r.get("crate_pallets") is not None}
            anchors = [i for i, r in members if r.get("is_pallet_group_anchor") is True] or [members[0][0]]
            counts[anchors[0]] = next(iter(given)) if gid and len(given) == 1 else None
        pallets = total(counts.values())
        if goods is None or pallets is None or pallets <= 0:
            continue
        goods_rows = {(ref.worksheet_name, ref.physical_row) for _, r in owned if (ref := identity(r.get("source_pl_ref")))}
        tare_paths = {f"/packing_list/lines/{i}/{k}" for i, _ in owned for k in ("pallet_tare_weight", "pallet_tare_included")}
        locations = rows(summary.get("locations")) + [loc for n in rows(value.get("notices")) if isinstance(n, dict)
                                                      and n.get("source_name") in (None, source) and set(rows(n.get("paths"))) & tare_paths
                                                      for loc in rows(n.get("locations"))]
        candidates = {}  # 同格被多处引用只算一格；两格同值不是唯一格。
        for loc in locations:
            if not isinstance(loc, dict) or loc.get("source_name", source) != source or not isinstance(loc.get("cell_range"), str):
                continue
            first, _, last = loc["cell_range"].partition(":")
            try:
                (r1, c1), (r2, c2) = validate_cell_coordinate(first), validate_cell_coordinate(last or first)
            except ValueError:
                continue
            for (sheet, coordinate), fact in facts.items():
                r, c = validate_cell_coordinate(coordinate)
                if sheet != loc.get("worksheet_name") or (sheet, r) in goods_rows or not (r1 <= r <= r2 and c1 <= c <= c2):
                    continue
                try:
                    if fact.numeric_value() > 0:
                        candidates[sheet, coordinate] = _printed(fact.numeric_value())
                except ValueError:
                    pass
        places = _printed_places(raw, 2)
        if _equal_at_printed(printed, goods, places):
            continue
        per_pallet = {p for p in candidates.values() if _equal_at_printed(printed, goods + p * pallets, places)}
        if len(per_pallet) == 1:
            p = next(iter(per_pallet))
            for i, count in counts.items():
                lines[i]["pallet_tare_weight"] = decimal_text((p * count).normalize())
                lines[i]["pallet_tare_included"] = False
            value.setdefault("_source_pallet_tare", []).append({"source_name": source, "per_pallet": decimal_text(p), "pallets": int(pallets)})
        elif not per_pallet:
            matches = [cell for cell, weight in candidates.items() if _equal_at_printed(printed, goods + weight, places)]
            if len(matches) != 1:
                continue
            sheet, coordinate = matches[0]
            value.setdefault("_whole_pallet_tares", {})[source] = decimal_text(candidates[sheet, coordinate])
            # 原格可能只在即将撤回的托重说明中，保留其引用供复核后再次回读。
            location = {"source_name": source, "worksheet_name": sheet, "cell_range": coordinate, "relation": "detail"}
            if location not in rows(summary.get("locations")):
                summary["locations"] = [*rows(summary.get("locations")), location]
        else:
            continue
        summary["gross_weight_basis"] = "includes_pallets"
        _withdraw_notice_paths(value, tare_paths)


def e901_fee_resolution(row):
    """原行金额与按已给费率算出的金额不同（或计费箱数缺失）时，找出唯一能重现原金额的费用事实：
    返回 (每件费, 每箱费, 计费箱数, 是否反算) 或 None（都不成立，或不止一种成立）。

    依次试：按模型所给；去掉按件费（按件费率常错抄成按箱费率）；模型只给了一个费率时把它当另一角色。
    每种下先用模型给的计费箱数，不成立再由 (原金额 − 数量×单价 − 每件费×数量) ÷ 每箱费 反算，商须是非负整数
    （换角色时须为正整数：商为零等于不收费，重现不说明角色），重算后与原金额在两位小数内相等。
    反算商不是整数的必然能重现，不构成依据；按箱费率当按件费也能重现时，必有“箱数＝数量”这一解，视为不止一种。是确定性算术（§14 ②）。
    原件例子：S7 E901-05 第13行 510×8.932 + 0.342×34 = 4566.948，模型把按件费率也写成 0.342（29adfe7d），
    或只写成按件费率（882ad17b、e6891152）。
    """
    from decimal import ROUND_HALF_UP
    q, p, source = number(row.get("quantity")), number(row.get("unit_price")), number(row.get("source_amount"))
    if q is None or p is None or source is None:
        return None
    given_bag, given_label = number(row.get("bag_fee_per_piece")), number(row.get("label_fee_per_carton"))
    bag = given_bag if row.get("bag_fee_applicable") is not False else None
    label = given_label if row.get("label_fee_applicable") is not False and given_label else None
    trials = []                                            # (每件费, 每箱费, 计费箱数下限)
    if label:
        trials += [(bag, label, 0)] if bag is not None else []
        trials.append((None, label, 0))
    if bag and given_label is None:
        trials.append((None, bag, 1))
    elif label and given_bag is None:
        trials.append((label, None, 0))
    target, cartons, found = decimal_text(source, 2), number(row.get("billing_cartons")), {}
    for per_piece, per_carton, least in trials:
        base = q * p + (per_piece or 0) * q
        if per_carton is None:
            if decimal_text(base, 2) == target:
                found[per_piece, None, None] = False
        elif cartons is not None and cartons >= least and decimal_text(base + per_carton * cartons, 2) == target:
            found[per_piece, per_carton, cartons] = False
        else:
            count = ((source - base) / per_carton).to_integral_value(rounding=ROUND_HALF_UP)
            if count >= least and decimal_text(base + per_carton * count, 2) == target:
                found[per_piece, per_carton, count] = True
    return next((*facts, solved) for facts, solved in found.items()) if len(found) == 1 else None


def resolve_e901_fees(value):
    """原行金额已回读到时，把 e901_fee_resolution 的结论写回行事实，使重算金额等于原行金额；
    反算的计费箱数与箱单箱数不同时留一条记录。"""
    invoice = value.get("invoice")
    if not isinstance(invoice, dict) or invoice.get("customer_code") != "E901":
        return
    packed = {}
    for row in rows(value.get("packing_list", {}).get("lines")):
        if isinstance(row, dict) and row.get("matched_invoice_line_id") is not None and number(row.get("cartons")) is not None:
            packed[row["matched_invoice_line_id"]] = packed.get(row["matched_invoice_line_id"], 0) + number(row["cartons"])
    for i, row in enumerate(rows(invoice.get("lines"))):
        if not isinstance(row, dict) or number(row.get('quantity')) == 0 or e901_goods_only(row) or f"/invoice/lines/{i}" not in value.get("_source_amounts", {}):
            continue
        calculated, source = e901_line_amount(row), number(row.get("source_amount"))
        unknown = (row.get("label_fee_applicable") is not False and number(row.get("billing_cartons")) is None) or (
            row.get("bag_fee_applicable") is not False and number(row.get("bag_fee_per_piece")) is None)
        if not unknown and calculated is not None and source is not None and decimal_text(calculated, 2) == decimal_text(source, 2):
            continue
        found = e901_fee_resolution(row)
        if found is None:
            continue
        per_piece, per_carton, cartons, solved = found
        for flag, rate, fact in (("bag_fee_applicable", "bag_fee_per_piece", per_piece), ("label_fee_applicable", "label_fee_per_carton", per_carton)):
            row[flag], row[rate] = fact is not None, decimal_text(fact)
        row["billing_cartons"] = decimal_text(cartons)
        if solved:
            other = packed.get(row.get("line_id"))
            value.setdefault("_fee_arithmetic", []).append({
                "path": f"/invoice/lines/{i}/billing_cartons", "source_name": row.get("_source_name"), "line_id": row.get("line_id"),
                "item_no": text(row.get("item_no")),
                "billing_cartons": decimal_text(cartons), "packing_cartons": decimal_text(other) if other is not None else None,
                "hint": other is not None and other != cartons})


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
    if isinstance(invoice, dict):
        bind_address_lines(invoice, getattr(package, "_source_cells", {}))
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
            # 规格 §4 门禁：模型判为另一张发票的包装行不对应本票 PI；保留行及其全部包装事实。
            if section == "packing_list" and row.get("invoice_scope") == "other":
                row["matched_invoice_line_id"] = None
            for field in (("source_ref",) if section == "invoice" else ("source_pl_ref", "source_pi_ref", "invoice_scope_ref")):
                ref = row.get(field)
                if isinstance(ref, list) and len(ref) == 2:
                    ref = {"worksheet_name": ref[0], "physical_row": ref[1]}
                if section == "invoice":
                    owner = row.get("_source_name") or shipping
                elif field == "source_pi_ref":
                    matched = next((r for r in rows(value.get("invoice", {}).get("lines")) if isinstance(r, dict) and r.get("line_id") == row.get("matched_invoice_line_id")), {})
                    owner = matched.get("_source_name") or shipping
                elif field == "invoice_scope_ref":
                    owner = row.get("_source_name") or getattr(identity(row.get("source_pl_ref")), "source_name", None)
                else:
                    owner = row.get("_source_name")
                if not isinstance(ref, dict) or not owner or ref.get("source_name", owner) != owner:
                    continue
                sheet, physical_row = ref.get("worksheet_name"), number(ref.get("physical_row"), integer=True)
                if not isinstance(sheet, str) or (owner, sheet) not in package._source_sheet_order or type(physical_row) is not int or physical_row < 1:
                    continue
                row[field] = canonical_source_row_token(owner, sheet, physical_row)
    from .pi_references import bind
    bind(value, getattr(package, '_source_cells', {}))
    from .invoice_scope import bind_nearest_scope_labels
    bind_nearest_scope_labels(value, getattr(package, "_source_cells", {}))
    bind_e901_amounts(value, getattr(package, "_source_cells", {}))
    resolve_e901_fees(value)
    bind_carton_sizes(value, getattr(package, "_source_cells", {}))
    bind_pallet_tare(value, getattr(package, "_source_cells", {}))
    from .source_consistency import normalize_bases
    normalize_bases(value.get("invoice", {}).get("source_summary"))
    for summary in rows(value.get("packing_list", {}).get("source_summaries")):
        normalize_bases(summary)
    return value


def _key(value):
    return "".join(str(value).split()).casefold()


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
            if number(row.get('quantity')) == 0:
                continue
            if section == "invoice" and obj.get("customer_code") == "E901":
                calculated = e901_line_amount(row)
                source_amount = number(row.get("source_amount"))
                unknown_fee = not e901_goods_only(row) and any(row.get(flag) is not False and (number(row.get(rate)) is None or number(row.get(count)) is None)
                    for flag, rate, count in (("bag_fee_applicable", "bag_fee_per_piece", "quantity"),
                                              ("label_fee_applicable", "label_fee_per_carton", "billing_cartons")))
                mismatch = calculated is not None and source_amount is not None and decimal_text(calculated, 2) != decimal_text(source_amount, 2)
                path = prefix + "/billing_cartons"
                # 出题由 fee_check 负责；行金额已回读到的，未决提示由 layout_data 给（费率留空），这里只提示回读不到的。
                if ((unknown_fee or mismatch) and prefix not in result.get("_source_amounts", {}) and path not in confirmed_paths
                        and not _explained_line_amount(result, index, calculated, source_amount, source)):
                    reason = ("费用适用性、费率或计费数量未确定，请结合原行公式核对；公式明确不收费时给false，不能把未知当零。" if unknown_fee else
                              "按已识别计费明细计算金额为 " + decimal_text(calculated, 2) + "，原行金额为 " + decimal_text(source_amount, 2) + "。请核对原公式的计费除数及费用；不是要求改数凑合计。")
                    problems.append({**issue(path, reason, source=source), "e901_fee_review": True})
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
            if not isinstance(row, dict) or number(row.get('quantity')) == 0:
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
                    "confirmation_required": True, "distinct_native_pallets": True})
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
            if total(counts) != expected and not is_zero_pallet_carton_source(packing.get("lines"), source):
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
        # 本票 PI 号是我方单据号，不属客户合同号栏（B902：YOUR CONTRACT NO. 出现 B902-26052）。
        # 只请模型重判，不由程序删除。
        own = {_key(n) for n in [*str(invoice.get("pi_no") or "").split(","), *rows(invoice.get("pi_numbers"))] if text(n)}
        for token in rows(invoice.get("_customer_contract_parts")) or str(invoice.get("customer_contract_no") or "").split(","):
            if text(token) and _key(token) in own and "/invoice/customer_contract_no" not in confirmed_paths:
                problems.append(issue("/invoice/customer_contract_no",
                    f"客户合同号含本票 PI 号 {token.strip()}；PI 号是我方单据号，不属于客户合同号。请依据原件重判：只保留客户给出的合同号或参考号；原件确实如此印制则保留并说明。"))
                break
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
            if number(row.get('quantity')) == 0:
                continue
            if matched and matched not in by_id:
                problems.append(issue(f"/packing_list/lines/{i}/matched_invoice_line_id", "对应的 PI 明细不存在；复核关联，不能猜配", source=row.get("_source_name")))
        invoice_indexes = {id(row): i for i, row in enumerate(rows(invoice.get("lines")))}
        for key, row in by_id.items():
            if number(row.get('quantity')) == 0:
                continue
            linked = [(i, x) for i, x in enumerate(rows(packing.get("lines"))) if isinstance(x, dict) and x.get("matched_invoice_line_id") == key and number(x.get('quantity')) != 0]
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
                        "已关联的另一份单据识别到了采购PO，但本项为空。请按原文及已确认的明细对应判断适用范围；确认属于此产品时在本项给采购PO（G字头那一段）。不能仅以Shipping PI自身未印PO、而PO来自工厂箱单为由置空。存在角色或归属歧义则保持null并准确说明，不能机械沿用前行或客户订单号", source=source),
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
            # 关联数量合计与 PI 不同不再出复核题：程序按原行求和给出唯一提示（source_consistency.quantity_differences），
            # S7 中该题只得到原样确认（B901-02）或错误的“无差异”说明（E901-01），没有一次改正对应。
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


def _explained_line_amount(result, index, calculated, source_amount, source):
    """某行金额算不平只有专门针对该行、且写出该行两侧金额的说明才算已解释。

    原件例子：S7 e6891152 E901-05，一条挂在第24–80行计费箱数上的笼统说明曾压掉第24行的真实不符。
    """
    prefix = f"/invoice/lines/{index}/"
    sides = {decimal_text(v, 2) for v in (calculated, source_amount) if v is not None}
    for notice in rows(result.get("notices")):
        paths = rows(notice.get("paths")) if isinstance(notice, dict) else []
        if (paths and notice.get("status") == "difference" and text(notice.get("reason")) and notice.get("source_name") in (None, source)
                and all(isinstance(p, str) and p.startswith(prefix) for p in paths)
                and {prefix + "billing_cartons", prefix + "amount"}.intersection(paths)):
            stated = {decimal_text(number(n.replace(",", "")), 2) for n in re.findall(r"\d[\d,]*(?:\.\d+)?", notice["reason"])}
            if sides <= stated:
                return True
    return False


CARTON_OVERRIDE_NOTE_FIELDS = {
    "total_cbm", "total_gross_weight", "total_pallets", "crate_pallets",
    "pallet_size_cm", "pallet_tare_weight", "pallet_tare_included",
    "pallet_no", "pallet_group_id", "volume_basis",
}


def is_carton_override_path(path):
    return isinstance(path, str) and (
        path == "/packing_list"
        or path.startswith("/packing_list/source_summaries")
        or (path.startswith("/packing_list/") and path.rsplit("/", 1)[-1] in CARTON_OVERRIDE_NOTE_FIELDS)
    )


# 判定“不打托”说明只认引用托盘结构字段的说明；只引合计（如净重、毛重、材积合计）的通用说明不算。
# 实例：0.7.2 第二轮验收离线变体只有一条引 source_summaries/.../total_net_weight 的“净重合计需要复核”，曾被当成不打托依据而撤掉毛重、材积比对。
CARTON_OVERRIDE_EVIDENCE_FIELDS = {
    "total_pallets", "crate_pallets", "pallet_no", "pallet_size_cm",
    "pallet_tare_weight", "pallet_tare_included", "volume_basis",
}


def is_carton_override_entry(entry, source, *, sole_pl_source=False):
    """按模型给出的结构化字段判断该说明是否为某来源的按纸箱直装覆盖说明；不识别中文字样。"""
    if not isinstance(entry, dict) or not text(entry.get("reason")) or not source:
        return False
    entry_source = entry.get("source_name")
    if entry_source is not None and entry_source != source:
        return False
    if entry_source is None and not sole_pl_source:
        return False
    if (entry.get("status") == "info" and entry.get("level") == "explanation"
            and entry.get("kind") in {"normalization", "location"}):
        return False
    return any(isinstance(p, str) and p.startswith("/packing_list/")
               and p.rsplit("/", 1)[-1] in CARTON_OVERRIDE_EVIDENCE_FIELDS
               for p in rows(entry.get("paths")))


def is_zero_pallet_carton_source(lines, source):
    """某来源各原生组均由模型明确给托数 0、材积按纸箱且无托盘尺寸与托重（规格 §7 不打托按纸箱直装）。"""
    owned = [r for r in rows(lines) if isinstance(r, dict) and _owner_of(r) == source]
    if not owned:
        return False
    groups = {}
    for i, r in enumerate(owned):
        groups.setdefault(text(r.get("pallet_group_id")) or f"row-{i}", []).append(r)
    for members in groups.values():
        counts = [number(r.get("crate_pallets"), integer=True) for r in members if r.get("crate_pallets") is not None]
        if not counts or any(c != 0 for c in counts):
            return False
        if any(size(r.get("pallet_size_cm")) is not None or r.get("pallet_tare_weight") is not None for r in members):
            return False
        bases = {r.get("volume_basis") for r in members if r.get("volume_basis") is not None}
        if bases != {"cartons"}:
            return False
    return True


def _drop_model_total_claims(result, comparisons, keep_sources=()):
    """原件合计与明细是否相符由程序算（AGENTS §14 ②）：模型对某份箱单整份合计的差异说明，
    所涉各项程序都已比较过时，以程序结果为准，撤下模型说明（真实差异由程序提示给出）。
    实例：S7 7217afa6 E901-02 模型称数量、净重等明细合计小于原件 TOTAL，程序比较数量、净重均相符。
    各组托数为 0、材积按纸箱且原件汇总印有托盘资料的来源（keep_sources）保留模型对未采用托盘资料的说明。"""
    checked = {(c.get("source_name"), c.get("field")) for c in comparisons if isinstance(c, dict)}
    for notice in list(rows(result.get("notices"))):
        if not isinstance(notice, dict) or notice.get("status") != "difference" or not notice.get("source_name"):
            continue
        if notice.get("source_name") in keep_sources:
            continue
        paths = [p for p in rows(notice.get("paths")) if isinstance(p, str)]
        fields = [p.rsplit("/", 1)[-1] for p in paths if p.startswith("/packing_list/total_")]
        if fields and len(fields) == len(paths) and all((notice["source_name"], f) in checked for f in fields):
            result.setdefault("_superseded_notice_records", []).append(notice)
            result["notices"].remove(notice)


def _printed_title(title, description, source, ref, cells, details):
    """分组标题另印一行的条件：标题是原件非明细行上独立的一格，且本行描述里没有这段文字（规格 §5.3）。

    首答有时把描述开头缩写成标题、有时把标题格写进描述、有时不给标题（01fa7938 E901-a 没有标题，E901-b 每行都有自拟的短标题，
    成品多出 26 行）；描述已含的、原件没有的都不另印，成品不随首答的写法变化。原件不可读时不核对。
    """
    if title is None or source not in cells:
        return title
    key = _key(title)
    if description is not None and key in _key(description):
        return None
    return title if _heading_cell(key, source, ref, cells, details) else None


def _strings(source, cells, sheet=None, row=None):
    for (name, coordinate), fact in cells.get(source, {}).items():
        if fact.value_type == "STRING" and fact.value_text is not None and (sheet is None or name == sheet):
            at = validate_cell_coordinate(coordinate)[0]
            if row is None or at == row:
                yield at, json.loads(fact.value_text)


def _heading_cell(key, source, ref, cells, details):
    """原件非明细行上有一格文字正是这段。"""
    return any(_key(value) == key and (source, sheet, at) not in details
               for sheet in ([ref.worksheet_name] if ref else [None]) for at, value in _strings(source, cells, sheet))


def _heading_as_description(line, raw, ref, cells, details):
    """首答把非明细行的标题格写进描述、本行文字写进规格时，按原件位置还原为“标题＋本行描述”（规格 §5.3）。

    两种写法事实相同，成品不随首答变化：fd089047 B902 第1、3次与 E901 第1、3、4次描述印成标题、本行 D 列文字丢失，
    B902 第2次、E901 第2次给出标题与本行描述，与 0.6.5 成品一致。只在描述回读不到本行、且正是非明细行的独立一格时改写；
    本行描述取含规格文字的本行原格全文，找不到就用规格原值。
    """
    description, specification = line.get("description"), text(raw.get("specification"))
    source = line.get("_source_name")
    group = line.get("description_group")
    # 标题与描述给成同一段文字，同“标题写进描述”（7b072ce9 B901-1 首答 B901-04 标题与描述同为 C10，本行 C11 丢失）
    if (group and (not description or _key(group) != _key(description))) or not description or not specification \
            or ref is None or source not in cells:
        return
    own = [value for _, value in _strings(source, cells, ref.worksheet_name, ref.physical_row)]
    if any(_key(description) in _key(value) for value in own) or not _heading_cell(_key(description), source, ref, cells, details):
        return
    full = [value for value in own if _key(specification) in _key(value)]
    line["description_group"], line["description"] = description, " ".join(full[0].split()) if len(full) == 1 else specification


def _component_heading(line, raw, ref, cells, details):
    """展开的组件行沿用母行的分组标题（规格 §5.3）：组件行没有标题、母行原描述正是原件非明细行上独立的一格、
    且不是本行文字时，以它为标题。实例：7b072ce9 B901-2/3 B901-07 标题在 B10，首答写在母行描述，展开后被组件描述替换而整段丢失。"""
    parent = text(raw.get("_component_parent_description"))
    source = line.get("_source_name")
    if line.get("description_group") or not parent or ref is None or source not in cells:
        return
    own = [value for _, value in _strings(source, cells, ref.worksheet_name, ref.physical_row)]
    if any(_key(parent) in _key(value) for value in own) or not _heading_cell(_key(parent), source, ref, cells, details):
        return
    line["description_group"] = parent


def _charges_outside_source_total(charges, lines, result, cells):
    """附加费用不在原件金额合计内（AGENTS §14 ② 合计闭合）：按每份 PI 分别看，原件金额合计能在该 PI 原件中回读到、
    恰等于该 PI 各商品行金额之和，计入该 PI 的附加费用后不再相等时，这些费用不计入发票金额。返回 (保留的费用, 未计入的费用)。
    实例：8c14a5e5 与 74b08112 B902 第2次，两次读取都把重量列的 PALLETS WEIGHT 360 当作美元费用；
    原件金额合计 =SUM(G13:G18)=26,752.68 恰为四条商品行之和，第18行金额列为空。"""
    if not charges or not lines:
        return charges, []
    scopes = [(None, result.get("invoice", {}).get("source_summary"))] + [
        (e.get("source_name"), (e.get("invoice") or {}).get("source_summary"))
        for e in rows(result.get("_pi_source_summaries")) if isinstance(e, dict)]
    cents, outside = Decimal("0.01"), []
    for source, summary in scopes:
        if not isinstance(summary, dict) or summary.get("scope") != "whole_file":
            continue
        mine = [line for line in lines if source is None or line.get("_source_name") == source]
        extra_rows = [c for c in charges if source is None or c.get("_source_name") == source]
        stated = number((summary.get("totals") if isinstance(summary.get("totals"), dict) else {}).get("total_amount"), signed=True)
        merchandise = total(number(line["amount"]) for line in mine) if mine else None
        extra = total(number(c["amount"], signed=True) for c in extra_rows) if extra_rows else None
        if stated is None or merchandise is None or extra is None or extra == 0:
            continue
        if merchandise.quantize(cents) != stated.quantize(cents) or (merchandise + extra).quantize(cents) == stated.quantize(cents):
            continue
        printed = False
        for name in ({source} if source else {line.get("_source_name") for line in mine}):
            for fact in cells.get(name, {}).values():
                try:
                    printed = printed or Decimal(str(fact.numeric_value())).quantize(cents) == stated.quantize(cents)
                except (ValueError, InvalidOperation, TypeError):
                    pass
        if printed:
            outside.extend(c for c in extra_rows if c not in outside)
    return [c for c in charges if c not in outside], outside


def _component_description(line, raw, ref, cells):
    """组件行描述只印 PI 原文（用户 2026-11-23 裁定方案 A）。
    第一个组件（模型按提示排在首位的、与母行同一产品者）印本行含规格文字的原格全文，不用模型措辞；
    其余组件的描述须在该 PI 本行或其分组标题中原样回读到，回读不到（自拟或补词）时同样改印本行原文，返回 True 以便给一般提示。
    实例：f6361e8b B901-07 同一铰链组件三次分别写成“…Full Overlay hinge”“…Full Overlay”和标题前半句。"""
    source = line.get("_source_name")
    if "_component_parent_description" not in raw or ref is None or source not in cells:
        return False
    own = [value for _, value in _strings(source, cells, ref.worksheet_name, ref.physical_row)]
    specification = text(raw.get("_component_parent_specification")) or text(raw.get("specification"))
    full = [value for value in own if specification and _key(specification) in _key(value)]
    row_text =" ".join(full[0].split()) if len(full) == 1 else None
    if raw.get("_component_index") == 0:
        if row_text:
            line["description"] = row_text
        return False
    description = line.get("description")
    if description:
        # 回读到时统一印原文中包含它的那一段（按逗号、分号分段的第一段），同一名称不随模型截取长短而变
        # （7508f74e B901 第3次底座名称取成“plate”，前两次为“3D plate”）
        word = re.compile(r"(?<![0-9A-Za-z])" + re.escape(" ".join(description.split())) + r"(?![0-9A-Za-z])", re.IGNORECASE)
        for value in own + [line.get("description_group") or ""]:
            segment = next((s.strip() for s in re.split(r"[,;，；]", " ".join(str(value).split())) if word.search(s)), None)
            if segment and _key(segment) != _key(line.get("description_group") or ""):   # 整个标题不当作组件名（否则标题被当作重复而不另印）
                line["description"] = segment
                return False
        if any(_key(description) in _key(value) for value in own + [line.get("description_group") or ""]):
            return False
    if not row_text:
        return False
    line["description"] = row_text
    return True


def prepare(package, result, document_date):
    """Project model values into the existing templates; do not re-recognize."""
    result = normalize_references(package, result)
    from .quantity_units import bind as bind_quantity_units
    bind_quantity_units(result, getattr(package, "_source_cells", {}))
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
    from .pi_references import fixed_key, resolve
    from .source_consistency import complete_references
    warnings.extend(resolve(result))
    complete_references(package, result)
    for record in rows(result.get("_fee_arithmetic")):
        if record.get("hint"):
            warnings.append({**issue(record["path"], (f"货号 {record['item_no']}：" if record.get("item_no") else "") +
                f"计费箱数按原行金额反算为 {record['billing_cartons']} 箱，与箱单包装箱数 {record['packing_cartons']} 箱不同。发票金额取原行金额，未因此改动；请核对该行按多少箱计费。",
                source=record.get("source_name"), review=False),
                "title": "计费箱数按原金额反算", "level": "general", "category": "amount", "kind": "info", "status": "info"})
    warnings.extend(inspect_result(result, source_names, confirmed_paths=getattr(package, "_review_confirmed_paths", ())))

    def missing(path, value, source=None, *, pallet_absent_optional=False):
        if value is None:
            item = {**issue(path, "未取得可用值，具体原因尚未确定", source=source, review=False),
                    "status": "missing", "kind": "missing"}
            if pallet_absent_optional:
                item["pallet_absent_optional"] = True
            warnings.append(item)
        return value

    def ref_value(value, expected_source=None):
        parsed = identity(value)
        return value if parsed and parsed.source_name in source_names and (expected_source is None or parsed.source_name == expected_source) and (parsed.source_name, parsed.worksheet_name) in package._source_sheet_order else None

    inv = {key: text(raw_inv.get(key)) for key in HEADERS}
    inv.update({key: text(raw_inv.get(key)) for key in ("shipped_from", "shipped_to", "currency", "customer_code", "shipped_per", "container_no", "footer_text")})
    # 发票日期是出单日，不取 PI 签订日期；留空并由提示列入“待填写项”。
    inv["invoice_date"] = None
    pi_numbers = [v for x in rows(raw_inv.get("pi_numbers")) if (v := text(x))]
    inv["pi_numbers"] = list(dict.fromkeys(pi_numbers))
    if inv["pi_numbers"] and not result.get("_header_source_name"):
        # Render the model's complete header list; never infer row membership.
        inv["pi_no"] = ", ".join(inv["pi_numbers"])
    for key in HEADERS:
        missing("/invoice/" + key, inv[key])
    # Model owns display/cleanup. Do not parse PO spelling or use payee as seller.
    for key in ("main_mark", "side_mark"):
        raw_mark = text(raw_inv.get(key))
        inv[key + "_lines"] = [part.strip() for part in raw_mark.splitlines() if part.strip()] if raw_mark else []
        # 块名称单列（模型给出）：客户版式的唛头框按原件先印块名称；标准模板自带块名称标签，只印内容，不重复。
        # 实例：7b072ce9 B902 块名称写进内容，标准模板印成“MAIN MARK: MAIN MARK:(正唛） …”；E901 4 次中 2 次漏印块名称。
        title = text(raw_inv.get(key + "_title"))
        if title and inv[key + "_lines"]:
            inv[key + "_lines"].insert(0, " ".join(title.split()))
        if inv[key]:
            inv[key] = " ".join(inv[key].splitlines())
    cells = getattr(package, "_source_cells", {})
    details = {(ref.source_name, ref.worksheet_name, ref.physical_row)
               for part, field in ((raw_inv, "source_ref"), (raw_pl, "source_pl_ref")) for r in rows(part.get("lines"))
               if isinstance(r, dict) and (ref := identity(r.get(field)))}
    lines, by_id = [], {}
    ids = [text(x.get("line_id")) for x in rows(raw_inv.get("lines")) if isinstance(x, dict)]
    duplicate_ids = {key for key in ids if key and ids.count(key) > 1}
    for i, raw in enumerate(rows(raw_inv.get("lines"))):
        raw = raw if isinstance(raw, dict) else {}
        line = {key: text(raw.get(key)) for key in INVOICE_TEXT}
        line["_source_name"] = raw.get("_source_name") or getattr(package, "_shipping_source_name", None)
        line["source_ref"] = ref_value(raw.get("source_ref"), line["_source_name"])
        _heading_as_description(line, raw, identity(line["source_ref"]), cells, details)
        _component_heading(line, raw, identity(line["source_ref"]), cells, details)
        if _component_description(line, raw, identity(line["source_ref"]), cells):
            warnings.append({**issue(f"/invoice/lines/{i}/description", "组件描述不是 PI 原文，已改印本行原文描述；请核对组件名称。",
                                     source=line["_source_name"], review=False),
                             "title": "组件描述改印 PI 原文", "level": "general", "category": "identity", "kind": "info", "status": "info"})
        line["description_group"] = _printed_title(line["description_group"], line["description"], line["_source_name"], identity(line["source_ref"]), cells, details)
        if line["description"] is None:     # b2d3789c E901 第1次第53行描述漏给，此前无提示、箱单行改印工厂中文
            warnings.append({**issue(f"/invoice/lines/{i}/description", "发票明细未取得商品描述，输出中该栏留空；请对照 PI 原件补填。",
                                     source=line["_source_name"], review=False),
                             "status": "missing", "kind": "missing", "code": "INVOICE_DESCRIPTION_MISSING"})
        line['pcs_per_carton'] = number(raw.get('pcs_per_carton'), integer=True)
        line['_pi_refs'] = raw.get('_pi_refs', [])
        line['source_pi_line_no'] = line['_pi_refs'][0][1] if len(line['_pi_refs']) == 1 else None
        line["po_source_refs"] = list(rows(raw.get("po_source_refs")))
        line["currency"] = line.get("currency") or inv["currency"]
        line_id = text(raw.get("line_id")) or f"invoice-{i + 1}"
        if line_id in by_id:
            warnings.append(issue(f"/invoice/lines/{i}/line_id", "内部行标识重复；对应关系不能据此确定", review=False))
            line_id = f"invoice-internal-{i + 1}"
        line["line_id"] = line_id
        line["quantity"] = missing(f"/invoice/lines/{i}/quantity", number(raw.get("quantity"), integer=True))
        price = number(raw.get("unit_price"))
        line['unit_price'] = decimal_text(price) if line['quantity'] == 0 else missing(f'/invoice/lines/{i}/unit_price', decimal_text(price))
        line['amount'] = '0.00' if line['quantity'] == 0 else decimal_text(product(line['quantity'], price), 2)
        if line['quantity'] == 0:
            line['pricing_group_id'] = None
            if number(raw.get('source_amount'), signed=True):
                warnings.append({**issue(f'/invoice/lines/{i}/amount', f'本票数量为 0，原件金额为 {raw["source_amount"]}。本次金额按 0 保留，请核对原件应收额。', source=line['_source_name'], review=False),
                                 'level': 'important', 'kind': 'conflict', 'category': 'amount', 'status': 'difference'})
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
    charges, outside = _charges_outside_source_total(charges, lines, result, cells)
    for charge in outside:
        warnings.append({**issue("/invoice/grand_total",
            f"“{charge['description'] or '附加费用'}”金额 {charge['amount']} 未计入发票：原件金额合计恰等于各商品行金额之和，"
            "计入这一项后与原件合计不符，该项不在原件金额内（可能是重量、数量等非金额数值）。请对照原件核对，确属费用时在输出文件中补入。",
            source=charge.get("_source_name"), review=False),
            "title": "附加费用未计入发票金额", "level": "important", "category": "amount", "kind": "difference", "status": "difference",
            "code": "CHARGE_OUTSIDE_SOURCE_TOTAL",
            "locations": [{"source_name": ref.source_name, "worksheet_name": ref.worksheet_name, "physical_row": ref.physical_row, "relation": "evidence"}]
                         if (ref := identity(charge.get("source_ref"))) else []})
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
        scope = raw.get("invoice_scope") if raw.get("invoice_scope") in ("current", "other", "unknown") else None
        matched = by_id.get(matched_id) if matched_id not in duplicate_ids else None
        group_name = text(raw.get("pallet_group_id"))
        # A model-identified native group may continue on another worksheet.
        # Worksheet coordinates are trace data, not a second grouping rule.
        key = (source_name, group_name if source_name and group_name else f"unknown-{i}")
        group = groups.setdefault(key, {"rows": [], "sources": [], "position": i, "known": group_name is not None and source_name is not None})
        if number(raw.get('quantity')) != 0:
            group['sources'].append(raw)
        refs = raw.get('_pi_refs', [])
        line = {"line_id": text(raw.get("line_id")) or f"packing-{i + 1}",
                "matched_invoice_line_id": matched["line_id"] if matched else None,
                # 另票行的来源列写所属票号（原件标签原文）。
                'pi_no': matched['pi_no'] if matched else text(raw.get('invoice_scope_label')) if scope == 'other' else text(raw.get('pi_no')),
                '_pi_refs': refs if scope != 'other' else [],
                'source_pi_line_no': refs[0][1] if len(refs) == 1 and scope != 'other' else None,
                '_reference_problem': raw.get('_reference_problem', False),
                "invoice_scope": scope,
                "invoice_scope_label": text(raw.get("invoice_scope_label")),
                "invoice_scope_ref": raw.get("invoice_scope_ref") if identity(raw.get("invoice_scope_ref")) else None,
                'item_no': matched['item_no'] if matched else text(raw.get('item_no')) if raw.get('_reference_problem') or number(raw.get('quantity')) == 0 else None,
                "source_item_no": text(raw.get("item_no")),
                # 已关联 PI 的行印 PI 描述（与发票一致）；关联不上才保留箱单自身描述（§2）。
                # 已关联 PI 的行只印 PI 描述；PI 描述空时留空（发票行另有缺失提示），不回退为工厂描述（b2d3789c E901 第1次）
                "description": (matched["description"] if matched else text(raw.get("description"))),
                "description_group": matched["description_group"] if matched else _printed_title(
                    text(raw.get("description_group")), text(raw.get("description")), source_name, ref, cells, details),
                "source_pi_ref": matched["source_ref"] if matched else None,
                "source_pl_ref": source_ref,
                "row_factory_po_no": text(raw.get("row_factory_po_no")) or text(raw.get("row_po_no")),
                "header_factory_po_no": text(raw.get("header_factory_po_no")) or text(raw.get("header_po_no")),
                # 旧资料无固定引用时保留箱单原有的缺号状态及说明。
                'po_no': text(raw.get('row_po_no')) or text(raw.get('header_po_no')) or (
                    matched.get('po_no') if matched and fixed_key(raw) else None),
                "source_remark": text(raw.get("source_remark")),
                "carton_size_cm": size(raw.get("carton_size_cm")),
                # 数量单位及“表头印多个单位而本行无法确定”的候选由模型给出；_raw_index 供数量差提示撤换同行的模型说明。
                "quantity_unit": text(raw.get("quantity_unit")),
                "quantity_unit_options": [u for u in rows(raw.get("quantity_unit_options")) if text(u)],
                "_raw_index": i}
        for name in ("pcs_per_carton", "cartons", "quantity", "net_weight", "gross_weight"):
            value = number(raw.get(name), integer=name in {"pcs_per_carton", "cartons", "quantity"})
            line[name] = decimal_text(value) if isinstance(value, Decimal) else value
            if name != "pcs_per_carton" and number(raw.get('quantity')) != 0:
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
                    customer_po_no=(matched.get('customer_po_no') if matched else None) or text(raw.get('customer_po_no')))
        if not matched and scope != 'other' and line['quantity'] != 0 and not line['_reference_problem']:
            warnings.append(issue(f'/packing_list/lines/{i}/matched_invoice_line_id', '尚未确定 PI 对应项；保留箱单描述及数量，PI 货号和追溯留空', source=source_name, review=False))
        group["rows"].append(line)
    # 已关联 PI 的箱单行一律印 PI 描述（用户 2026-11-22 裁定）；不再按箱单自身描述是否各不相同改回工厂描述
    # （b2d3789c E901 第1次：两份读取的工厂描述只差一个空格，被当作不同组件，发票第57行印成“08.0108 快装两孔底座H0”）。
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
    prepared_groups = []
    source_pallet_flags = {}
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
                                r["cartons"], Decimal("0.000001")) if r.get("carton_size_cm") else None for r in group["rows"] if r['quantity'] != 0)
        source_cbm = unanimous("group_cbm", number) if group["known"] else None
        if cbm is None and source_cbm is not None and output_basis in {None, "source_group"}:
            cbm, cbm_basis = source_cbm, "source_group"
        tare = unanimous("pallet_tare_weight", number)
        basis = unanimous("pallet_tare_included", lambda v: v if type(v) is bool else None)
        extra_pending = None
        if tare is not None or any(r.get("pallet_tare_weight") is not None for r in group["sources"]):
            extra = Decimal(0) if tare == 0 else (Decimal(0) if basis is True else tare if basis is False else None) if group["known"] else None
            extra_pending = (extra, source_name)
        flags = source_pallet_flags.setdefault(source_name, {"has_pallet": False, "has_carton": False})
        if (count is not None and count > 0) or dimensions is not None or tare is not None:
            flags["has_pallet"] = True
        if any((number(r.get("crate_pallets"), integer=True) or 0) > 0
               or size(r.get("pallet_size_cm")) is not None
               or r.get("pallet_tare_weight") is not None
               or r.get("pallet_tare_included") is True
               or r.get("volume_basis") == "pallets"
               for r in group["sources"]):
            flags["has_pallet"] = True
        if cbm_basis == "pallet_dimensions" and cbm is not None:
            flags["has_pallet"] = True
        if cbm_basis == "carton_dimensions" and cbm is not None:
            flags["has_carton"] = True
        if any(r.get('carton_size_cm') is not None and (r.get('cartons') or 0) > 0 and r['quantity'] != 0 for r in group['rows']):
            flags["has_carton"] = True
        pallet_no = str(i) if group['known'] and group['sources'] else None
        metadata = {'pallet_group_id': gid, 'pallet_no': pallet_no,
                    'zero_only': not group['sources'],
                    'final_pallet_no': pallet_no, "source_file": source_name,
                    "source_worksheet": worksheet, "source_file_order": source_order.get(source_name, 0) + 1,
                    "source_pallet_group_id": native if group["known"] else None,
                    "source_pallet_no": unanimous("pallet_no", lambda value: text(value) or (str(n) if (n := number(value, integer=True)) is not None else None)),
                    "source_pl_ref": group["rows"][0]["source_pl_ref"], "crate_pallets": count,
                    "pallet_size_cm": dimensions, "cbm": decimal_text(cbm, 3), "cbm_unrounded": decimal_text(cbm),
                    "cbm_basis": cbm_basis, "source_group_cbm": decimal_text(source_cbm),
                    "pallet_tare_weight": decimal_text(tare), "pallet_tare_included": basis}
        prepared_groups.append((i, source_name, count, dimensions, extra_pending, metadata, group["rows"]))

    summary_pallet_sources = set()
    for summary in rows(raw_pl.get("source_summaries")):
        if not isinstance(summary, dict) or summary.get("scope") != "whole_file":
            continue
        src_name = summary.get("source_name")
        flags = source_pallet_flags.setdefault(src_name, {"has_pallet": False, "has_carton": False})
        totals = summary.get("totals") if isinstance(summary.get("totals"), dict) else {}
        summary_pallets = number(totals.get("total_pallets"), integer=True)
        if (summary.get("cbm_basis") == "pallets"
                or summary.get("gross_weight_basis") == "includes_pallets"
                or (summary_pallets is not None and summary_pallets > 0)):
            flags["has_pallet"] = True
            if src_name is not None:
                summary_pallet_sources.add(src_name)
        if summary.get("cbm_basis") == "cartons":
            flags["has_carton"] = True
    pure_carton_sources = {
        src_name for src_name, flags in source_pallet_flags.items()
        if src_name is not None and not flags["has_pallet"] and flags["has_carton"]
    }
    zero_pallet_group_ids = {
        metadata["pallet_group_id"]
        for _, _, count, dimensions, _, metadata, _ in prepared_groups
        if count == 0 and metadata["cbm_basis"] == "carton_dimensions"
        and dimensions is None and metadata["pallet_tare_weight"] is None
    }
    groups_by_source = {}
    for _, src_name, _, _, _, metadata, _ in prepared_groups:
        if src_name is not None:
            groups_by_source.setdefault(src_name, []).append(metadata["pallet_group_id"])
    all_pl_sources = {src_name for src_name in groups_by_source if src_name is not None}
    sole_pl_source = len(all_pl_sources) == 1
    carton_override_sources = {
        src_name for src_name, gids in groups_by_source.items()
        if gids
        and all(gid in zero_pallet_group_ids for gid in gids)
        and src_name in summary_pallet_sources
        and any(is_carton_override_entry(n, src_name, sole_pl_source=sole_pl_source) for n in rows(result.get("notices")))
    }
    package._pure_carton_sources = pure_carton_sources
    package._zero_pallet_group_ids = zero_pallet_group_ids
    package._carton_override_sources = carton_override_sources

    out_groups, extra_weights = [], []
    for i, source_name, count, dimensions, extra_pending, metadata, grp_rows in prepared_groups:
        gid = metadata["pallet_group_id"]
        if extra_pending is not None:
            extra, tare_src = extra_pending
            extra_weights.append(extra)
            if extra is None:
                warnings.append(issue("/packing_list/pallet_tare_weight", "已识别托盘自重，但是否计入行毛重未确定；毛重合计留空", source=tare_src, review=False))
        out_groups.append(metadata)
        pl_lines.extend({**r, 'pallet_group_id': gid} for r in grp_rows)
        if metadata['zero_only']:
            continue
        pure_carton = source_name in pure_carton_sources
        missing(f"/packing_list/pallet_groups/{i - 1}/crate_pallets", count, source_name, pallet_absent_optional=pure_carton)
        if gid not in zero_pallet_group_ids or pure_carton:
            missing(f"/packing_list/pallet_groups/{i - 1}/pallet_size_cm", dimensions, source_name, pallet_absent_optional=pure_carton)
    other_sources = {_owner_of(r) for r in pl_lines if r.get("invoice_scope") == "other" and r.get("quantity") != 0}
    for source, weight in result.get("_whole_pallet_tares", {}).items():
        if source in other_sources:
            warnings.append({**issue("/packing_list/pallet_tare_weight",
                f"{source} 印有整票托重 {weight} 公斤，但包含其他发票的货物，无法拆分。本次未计入该份托重，请核对本票毛重。",
                source=source, review=False), "title": "整票托重无法拆分", "level": "important", "status": "uncertain"})
        else:
            extra_weights.append(number(weight))
    pl = {key: inv[key] for key in HEADERS}
    pl.update({key: inv[key] for key in ("shipped_per", "container_no", "invoice_date", "main_mark_lines", "side_mark_lines")})
    pl.update(pi_numbers=inv["pi_numbers"], lines=pl_lines, pallet_groups=out_groups,
              shipped_from_country=text(raw_pl.get("shipped_from_country")), shipped_to_country=text(raw_pl.get("shipped_to_country")))
    for name in ("cartons", "quantity", "net_weight", "gross_weight"):
        value = total(number(r[name]) for r in pl_lines if r['quantity'] != 0) if pl_lines else None
        if name == "gross_weight":
            value = total([value, total(extra_weights)])
        pl["total_" + name] = decimal_text(value, 2) if "weight" in name else int(value) if value is not None else None
    pl["pallet_tare_weight"] = decimal_text(total(extra_weights), 2) if extra_weights else None
    active_groups = [g for g in out_groups if not g['zero_only']]
    pl["total_pallets"] = int(value) if (value := total(g["crate_pallets"] for g in active_groups)) is not None and out_groups else None
    pl["total_cbm"] = decimal_text(total(number(g["cbm_unrounded"]) for g in active_groups), 3) if out_groups else None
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
    comparisons, summary_warnings = compare_summaries(result, data, carton_override_sources=carton_override_sources)
    _drop_model_total_claims(result, comparisons, keep_sources=carton_override_sources)
    from .source_consistency import cross_role_summaries
    cross_checks, cross_warnings = cross_role_summaries(result, data)
    comparisons.extend(cross_checks)
    summary_warnings.extend(cross_warnings)
    from .source_consistency import shipment_coverage, other_invoice_rows
    summary_warnings.extend(shipment_coverage(package, result, data))
    summary_warnings.extend(other_invoice_rows(package, data))
    from .source_consistency import quantity_differences, normalize_split_quantity_explanations
    summary_warnings.extend(quantity_differences(package, result, data))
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
            expected = '0.00' if number(row['quantity']) == 0 else decimal_text(product(number(row["quantity"]), number(row["unit_price"])), 2)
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
