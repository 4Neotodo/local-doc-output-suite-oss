"""整份低推理双读：每个首答请求同时发两次完全相同的请求，第一次为基准，第二次只用来比对。

只比会印到成品或驱动重要提示的值；两次不同的项按来源合成短题交 second_read_settle 裁定。程序不判断哪一次对，
只做取值归一（数值、短代码、能在原件回读的长文本）和既有的确定性绑定之后的比较（AGENTS §14 ①②）。
原件例子：01fa7938 E901-a 首答 17 行按件费、按箱费两列互换，同一输入的 E901-b 首答全对；
B901 11 轮首答有 3 轮起运／目的国别全空；E901-01 箱单合并格后续行厂名漏 1 次。
"""
from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor
from contextvars import copy_context
from copy import deepcopy
from decimal import Decimal
import re
import time

from local_doc_output.source_materials import validate_cell_coordinate

from . import item_column, quantity_units
from .invoice_scope import PALLET_FIELDS, merge_repeated_shared_pallets
from .semantic_data import e901_goods_only, identity, normalize_references, number, rows, size, text
from .notices import PALLET_NOT_PRINTED_LAYOUTS, bind
from .source_view import SourceView
from .variant_match import squash

READ_SECONDS = 240.0     # 同一请求发两次时每次最长等待；单次读取 89 次留存记录最长 115 秒，曾有一次挂满 600 秒使整票失败（29adfe7d E901）
SPARE_REQUESTS = 4       # 预算有限时，第二次读取须给后续短题留出的请求数（另给每份来源留一次复核）

LINE_FIELDS = (          # 字段, 比较方式, 业务含义（取自现有提示词／规格）, 提示类别
    ("item_no", "code", "客户货号：客户使用的货号；表头同时有我方货号列时取客户货号列", "identity"),
    ("our_item_no", "code", "我方货号或工厂内部型号，不是客户货号", "identity"),
    ("source_pi_line_no", "code", "Ref. No. 列固定编号，不是原件行号", "identity"),
    ("quantity", "number", "该行商品数量", "quantity"),
    ("unit_price", "number", "该行商品单价，不含另收的按件、按箱费用", "amount"),
    ("source_amount", "amount", "该行原件印出的金额（公式取缓存值）", "amount"),
    ("bag_fee_per_piece", "number", "按件计收的包装费单价；费用角色看该列表头和行金额公式，表头中的材料或尺寸规格数字不是费率，公式没有计收则为空", "amount"),
    ("label_fee_per_carton", "number", "按箱计收的标签费单价；费用角色看该列表头和行金额公式，公式没有计收则为空", "amount"),
    ("billing_cartons", "number", "按箱费用的计费箱数，取行金额公式实际使用的箱数（允许非整数）", "amount"),
    ("currency", "code", "该行币种", "amount"),
    ("quantity_unit", "code", "该行数量的计量单位，原件没有印明则为空", "quantity"),
    ("customer_po_no", "code", "客户参考号／客户订单号", "identity"),
    ("hs_code", "code", "该行 HS 编码", "identity"),
    ("pi_no", "code", "该行所属 PI 号", "identity"),
    ("po_no", "code", "我方给工厂的采购订单号（G字头；复合号只取G字头那一段）", "identity"),
    ("pricing_quantity", "number", "共同计价的套数", "amount"),
    ("description", "text", "该行商品描述；同行型号栏写的是描述文字而非编号、描述栏只写其余属性时，型号栏在前用“, ”合并（正常编号不并入；描述栏为空时取型号栏描述文字）", "identity"),
)
PACKING_FIELDS = (
    ("source_pi_line_no", "code", "Ref. No. 列固定编号，不是原件行号", "identity"),
    ("ref_item_conflict", "code", "同一来源编号是否明显不是同一件货", "identity"),
    ("item_no", "code", "该箱单行印出的货号／型号", "identity"),
    ("pcs_per_carton", "number", "每箱数量", "quantity"),
    ("cartons", "number", "箱数", "quantity"),
    ("quantity", "number", "该行总数量", "quantity"),
    ("net_weight", "number", "该行全部纸箱的总净重（kg），不是单箱净重", "weight_volume"),
    ("gross_weight", "number", "该行全部纸箱的总毛重（kg），不是单箱毛重", "weight_volume"),
    ("carton_size_cm", "size", "纸箱尺寸，统一换算成厘米；数值与表头单位矛盾时看箱数×尺寸与原件材积列是否相符", "weight_volume"),
    ("volume_basis", "code", "该行材积口径：cartons＝按纸箱尺寸×箱数（原件写明不打托的范围取cartons），pallets＝按整托尺寸×托数，source_group＝直接取原件材积", "weight_volume"),
    ("group_cbm", "number", "原件印出的该组材积（立方米）", "weight_volume"),
    ("po", "code", "我方给工厂的采购订单号（G字头；复合号只取G字头那一段）", "identity"),
    ("factory_code", "code", "工厂名称；合并单元格覆盖的各行同属该值", "identity"),
    ("quantity_unit", "code", "该行数量的计量单位，表头印多个单位而本行没有印明则为空", "quantity"),
    ("description", "text", "该箱单行印出的品名描述", "identity"),
)
HEADER_FIELDS = (
    ("invoice_no", "code", "发票号：原件明确印明的发票号，PI 号不是发票号", "identity"),
    ("pi_no", "code", "卖方自己的 PI 号／CONTRACT NO.（不带 YOUR 字样）", "identity"),
    ("customer_code", "code", "客户代码：正文业务编号中的客户代码部分", "identity"),
    ("seller_name", "code", "卖方名称", "identity"),
    ("seller_address", "text", "卖方地址，收款人地址不是卖方地址", "supplement"),
    ("customer_name", "code", "客户（买方）名称", "identity"),
    ("customer_address", "text", "客户（买方）地址", "supplement"),
    ("customer_contract_no", "code", "客户合同号／参考号（YOUR CONTRACT NO.、YOUR PO NO.、YOUR REFERENCE）", "identity"),
    ("delivery_term", "code", "贸易条款", "supplement"),
    ("currency", "code", "币种", "amount"),
    ("shipped_from", "code", "起运地", "supplement"),
    ("shipped_to", "code", "目的地", "supplement"),
    ("main_mark", "text", "正唛", "supplement"),
    ("side_mark", "text", "侧唛", "supplement"),
    ("shipped_per", "code", "船名／运输方式", "supplement"),
    ("container_no", "code", "柜号", "supplement"),
    ("footer_text", "text", "付款条件、收款人、银行、账号、SWIFT 等表尾文字", "supplement"),
)
COUNTRIES = (("shipped_from_country", "起运国别，按表头起运地判断"), ("shipped_to_country", "目的国别，按表头目的地判断"))
PEER_HEADERS = {"pi_no", "customer_contract_no", "currency", "customer_code", "invoice_no", "customer_name",
                "delivery_term", "shipped_from", "shipped_to", "footer_text"}   # 非首份 PI 只有这些项并入输出或驱动重要的表头差异提示
TOTALS = {"total_quantity": "总数量", "total_amount": "总金额", "total_cartons": "总箱数", "total_pallets": "总托数", "total_net_weight": "总净重（货物净重，不含托盘）",
          "total_gross_weight": "总毛重", "total_cbm": "总材积", "say_amount": "大写金额文字表示的数值"}
BASES = {"gross_weight_basis": ("原件毛重合计是否含托盘自重：includes_pallets＝含，goods_only＝不含", {"includes_pallets", "goods_only"}),
         "cbm_basis": ("原件材积合计的口径：cartons＝按纸箱，pallets＝按整托", {"cartons", "pallets"})}
ALIASES = {"po_no": "factory_po_no", "row_po_no": "row_factory_po_no", "header_po_no": "header_factory_po_no"}
# 两次读取不同、裁定后仍不能确认时不印可能错的值的字段：数值类（规格 §4“只有复核仍不能确认具体值或口径时才留空”）。
NUMERIC = {"number", "amount", "size"}


# ---------------------------------------------------------------- 发两次

def read_all(jobs, *, service, double, max_concurrency, deadline, run_seconds, reserve):
    """jobs 为 call(suffix, deadline, events)；返回 [(基准, 第二次或 None, 诊断事件, 没有比对的原因)]。

    两次都成：第一次为基准；只一次成：用成功的那次；两次都败：沿用现有失败路径（都因等待上限失败而总时限还有余时，
    按现有单次请求再发一次）。剩余时间不足总时限一半、或请求预算要留给后续步骤时不发第二次。
    """
    def run(call, suffix, cap):
        events = []
        try:
            return call(suffix, min(deadline, time.monotonic() + cap) if cap else deadline, events), events, None
        except Exception as error:
            return None, events, error

    def affordable():
        budget, used = getattr(service, "provider_call_budget", None), getattr(service, "provider_calls_used", 0)
        return (deadline - time.monotonic() >= run_seconds / 2
                and (type(budget) is not int or budget - used >= 2 * len(jobs) + reserve))

    double = double and affordable()

    def second(call):
        if deadline - time.monotonic() < run_seconds / 2:
            return None, [], None
        return run(call, "-second", READ_SECONDS)
    with ThreadPoolExecutor(max_workers=min(max_concurrency, len(jobs) * (2 if double else 1)), thread_name_prefix="invoice-read") as executor:
        firsts = [executor.submit(copy_context().run, run, call, "", READ_SECONDS if double else None) for call in jobs]
        seconds = [executor.submit(copy_context().run, second, call) for call in jobs] if double else []
        firsts = [f.result() for f in firsts]
        seconds = [f.result() for f in seconds] or [(None, [], None)] * len(jobs)
    results = []
    for call, (one, events, error), (two, more, second_error) in zip(jobs, firsts, seconds):
        events = [*events, *more]
        if one is None and two is None and double and deadline - time.monotonic() > 0 and any(
                isinstance(e, TimeoutError) or isinstance(getattr(e, "__cause__", None), TimeoutError) for e in (error, second_error)):
            one, extra, error = run(call, "", None)
            events += extra
        if one is None and two is None:
            raise error
        missed = None if one is not None and two is not None or not double else (
            f"first_failed:{type(error).__name__}" if one is None else f"second_failed:{type(second_error).__name__}" if second_error else "second_skipped")
        results.append((two if one is None else one, None if one is None else two, events, missed))
    return results


# ---------------------------------------------------------------- 比较

def _canonical(kind, value):
    if value is None or isinstance(value, str) and not value.strip():
        return None
    if kind in {"number", "amount"}:
        parsed = number(value)
        if parsed is None:
            return squash(value)
        return parsed.quantize(Decimal("0.01") if kind == "amount" else Decimal("0.000001")).normalize() if parsed < 10 ** 15 else parsed
    if kind == "size":
        parsed = size(value)
        return tuple(number(parsed[k]).normalize() for k in ("length", "width", "height")) if parsed else squash(value)
    return squash("\n".join(map(str, value)) if isinstance(value, list) else value)


def _shown(kind, value):
    canonical = _canonical(kind, value)
    if canonical is None:
        return "空（原件未给）"
    if isinstance(canonical, tuple):
        return "*".join(format(v, "f") for v in canonical)
    return format(canonical, "f") if isinstance(canonical, Decimal) else str(value)


def _effective(section, field, row, header):
    """该字段对成品实际起作用的值：逐行空白由表头补的、适用标记为否的费用等先还原。"""
    if field == "currency":
        return row.get("currency") or header.get("currency")
    if field == "pi_no":                                   # 与表头 PI 号相同等于逐行留空由表头补；表头不同另比表头
        return None if squash(row.get(field) or "") == squash(header.get("pi_no") or "") else row.get(field)
    if field == "po":
        return row.get("row_po_no") or row.get("header_po_no")
    if field in {"bag_fee_per_piece", "label_fee_per_carton", "billing_cartons"}:
        if section != "invoice" or header.get("customer_code") != "E901" or e901_goods_only(row):
            return None
        flag = "bag_fee_applicable" if field.startswith("bag") else "label_fee_applicable"
        rate = number(row.get("label_fee_per_carton" if field == "billing_cartons" else field))
        return None if row.get(flag) is False or not rate else row.get(field)
    if field == "source_amount":
        return row.get(field) if header.get("customer_code") == "E901" else None   # 其他版式按数量×单价算，原行金额不印
    if field == "volume_basis":
        return row.get(field) if row.get(field) in {"cartons", "pallets", "source_group"} else None
    if field == "group_cbm":
        return row.get(field) if row.get("volume_basis") == "source_group" else None
    return row.get(field)


def _write(row, field, source):
    """把另一次读取的值写到基准行；费用、采购号连同决定它的相邻字段一起写。"""
    related = {"source_pi_line_no": ("source_pi_line_no", "ref_header", "pi_no"),
               "quantity": ("quantity", "quantity_cell"),
               "bag_fee_per_piece": ("bag_fee_per_piece", "bag_fee_applicable"),
               "label_fee_per_carton": ("label_fee_per_carton", "label_fee_applicable", "billing_cartons"),
               "quantity_unit": ("quantity_unit", "quantity_unit_options", "pricing_unit"),
               "po": ("row_po_no", "header_po_no")}.get(field, (field,))
    for key in related:
        row.pop(ALIASES.get(key), None)
        row[key] = deepcopy(source.get(key))


def _blank(row, field):
    blank = {"bag_fee_applicable": False, "label_fee_applicable": False}
    _write(row, field, {**blank} if field in {"bag_fee_per_piece", "label_fee_per_carton"} else {})


def _settled_link(row):
    return row.get("matched_invoice_line_id") is not None and row.get("invoice_scope") != "other"


def _keyed(lines, ref_field):
    """原件行 -> 该行各条明细的索引（按返回次序）；没有可用追溯的按货号和数量归并。"""
    found = {}
    for i, row in enumerate(lines):
        if not isinstance(row, dict):
            continue
        ref = identity(row.get(ref_field))
        key = (ref.worksheet_name, ref.physical_row) if ref else (None, (squash(row.get("item_no") or ""), str(number(row.get("quantity")))))
        found.setdefault(key, []).append(i)
    return found


def _row_list(places):
    by_sheet = {}
    for sheet, row in places:
        by_sheet.setdefault(sheet, []).append(str(row))
    return "；".join((f"{sheet} " if sheet else "") + f"第{'、'.join(numbers)}行" for sheet, numbers in by_sheet.items())


def _described(lines, fields):
    if not lines:
        return "这一行不是货物明细（没有这条）"
    return "；".join("，".join(f"{name}={_shown(kind, row.get(field))}" for field, kind, name in fields if row.get(field) is not None) or "（无内容）"
                     for row in lines)


def _line_disputes(section, ref_field, specs, raw, base, other, view, edits, header):
    """逐行逐字段比较；同一字段在多行上以同样方式不同（同列互换、同一对值、同一换算倍数）的合成一项。"""
    (base_value, other_value), (base_lines, other_lines) = (base, other), (rows(base[section].get("lines")), rows(other[section].get("lines")))
    raw_lines = rows(raw[section].get("lines"))
    mine, theirs = _keyed(base_lines, ref_field), _keyed(other_lines, ref_field)
    merged, found, pairs = {}, [], []
    for key in dict.fromkeys([*mine, *theirs]):
        a, b = mine.get(key, []), theirs.get(key, [])
        place = [key] if key[0] is not None else []
        if len(a) != len(b):
            shown = (("item_no", "code", "货号"), ("description", "text", "描述"), ("quantity", "number", "数量"), ("cartons", "number", "箱数"))
            found.append({"where": _row_list(place) or "位置未给出的明细", "field": "lines", "meaning": "该原件行应识别成哪些货物明细", "category": "quantity",
                          "places": place, "between": True, "values": (_described([base_lines[i] for i in a], shown), _described([other_lines[i] for i in b], shown)),
                          "adopt": (None, lambda a=a, b=b, key=key: edits.append((key, a, [deepcopy(rows(other["_raw"][section]["lines"])[i]) for i in b]))),
                          "blank": None})
            continue
        pairs.extend((key, i, j) for i, j in zip(a, b))
    for key, i, j in pairs:
        one, two = base_lines[i], other_lines[j]
        # 双读裁定可能把编号、表头一起置空；最终仍需告知曾报号却未能回读的原件行。
        if one.get('_pi_number_reported') or two.get('_pi_number_reported'):
            raw_lines[i]['_pi_number_reported'] = True
        for field, kind, meaning, category in specs:
            first, second = _effective(section, field, one, header[0]), _effective(section, field, two, header[1])
            a, b = _canonical(kind, first), _canonical(kind, second)
            if number(one.get('quantity')) == number(two.get('quantity')) == 0 and field in {
                    'billing_cartons', 'pricing_quantity', 'bag_fee_per_piece', 'label_fee_per_carton'}:
                continue
            if field == "billing_cartons" and f"/invoice/lines/{i}" in base_value.get("_source_amounts", {}):
                continue                                   # 行金额取回读值、计费箱数不印；算不平由费用短题处理
            if field == "source_amount" and f"/invoice/lines/{i}" in base_value.get("_source_amounts", {}):
                a = base_value["_source_amounts"][f"/invoice/lines/{i}"]["value"]
                b = other_value.get("_source_amounts", {}).get(f"/invoice/lines/{j}", {}).get("value", b)
            if a == b or field == "volume_basis" and None in (a, b):
                continue
            if field == "item_no" and section == "packing_list" and all(_settled_link(r) for r in (one, two)):
                continue                                   # 已对应 PI 的箱单行印 PI 货号，箱单自己的货号写法不印
            if field == "our_item_no" and text(one.get("item_no")) and _canonical("code", one.get("item_no")) == _canonical("code", two.get("item_no")):
                continue                                   # 客户货号两次相同且不空：我方货号不印
            if kind == "text":
                readable = [v is None or (key[0] is not None and view.prints(v, *key)) for v in (first, second)]
                if all(readable):
                    continue
            shape = [None if v is None else (view.columns(v if kind == "size" and isinstance(v, tuple) else raw_v, *key) if key[0] is not None else frozenset()) or ("值", v)
                     for v, raw_v in ((a, first), (b, second))]
            item = merged.setdefault((field, repr(sorted(map(str, shape[0])) if isinstance(shape[0], frozenset) else shape[0]),
                                      repr(sorted(map(str, shape[1])) if isinstance(shape[1], frozenset) else shape[1])),
                                     {"field": field, "meaning": meaning, "category": category, "kind": kind, "members": []})
            item["members"].append((key, i, two, _shown(kind, first), _shown(kind, second), first is None, second is None))
    for item in merged.values():
        members = item["members"]
        places = [m[0] for m in members if m[0][0] is not None]

        def values(position, members=members):
            texts = {m[position] for m in members}
            if len(texts) == 1:
                return texts.pop()
            return "；".join((f"第{m[0][1]}行 " if m[0][0] is not None else "") + m[position] for m in members[:12]) + ("；其余行同样" if len(members) > 12 else "")

        def adopt(members=members, field=item["field"]):
            for _, i, source, *_ in members:
                _write(raw_lines[i], field, source)

        def blank(members=members, field=item["field"]):
            for _, i, *_ in members:
                _blank(raw_lines[i], field)
        found.append({"where": _row_list(places) or "位置未给出的明细", "field": item["field"], "meaning": item["meaning"], "category": item["category"],
                      "places": places, "values": (values(3), values(4)), "adopt": (None, adopt), "blank": blank,
                      "empty": tuple(all(m[p] for m in members) for p in (5, 6)), "numeric": item["kind"] in NUMERIC,
                      "never_wrong": item["field"] in {"bag_fee_per_piece", "label_fee_per_carton"}})
    return found


def _totals(summary, view):
    """原件合计：只认能在本文件某格回读的数（首答曾把箱单净重抄进 PI 合计，原件没有这个数）。"""
    totals = summary.get("totals") if isinstance(summary.get("totals"), dict) else {}
    found = {key: totals.get(key) for key in TOTALS if key != "say_amount"}
    found = {key: value if view.number_printed(value) else None for key, value in found.items()}
    return {**found, "say_amount": summary.get("say_amount")}


def _summary_disputes(raw, base, other, view, label):
    found, (a, b) = [], (_totals(base, view), _totals(other, view))
    sides = []
    for key, name in TOTALS.items():
        if key in {"say_amount", "total_cartons", "total_pallets"} and (a[key] is None or b[key] is None):
            continue                                       # 只用来核对，缺一次只是少核对一项
        if _canonical("number", a[key]) != _canonical("number", b[key]):
            sides.append((key, name))
    if sides:
        def shown(values):
            return "；".join(f"{name}={_shown('number', values[key])}" for key, name in sides)

        def put(values):
            for key, _ in sides:
                if key == "say_amount":
                    raw[key] = values.get(key)
                else:
                    raw["totals"] = {**(raw["totals"] if isinstance(raw.get("totals"), dict) else {}), key: values.get(key)}
        found.append({"where": f"{label}原件合计", "field": "totals", "category": "weight_volume",
                      "meaning": "各合计数属于哪一项：看合计行所在列的表头、行上的文字和合计公式包括了哪些行", "places": [], "between": True, "tail": True,
                      "values": (shown(a), shown(b)), "adopt": (None, lambda: put(b)), "blank": lambda: put({}), "numeric": True})
    for key, (meaning, known) in BASES.items():
        total = "total_gross_weight" if key.startswith("gross") else "total_cbm"
        if base.get(key) in known and other.get(key) in known and base[key] != other[key] and a[total] is not None and b[total] is not None:
            found.append({"where": f"{label}原件合计", "field": key, "meaning": meaning, "category": "weight_volume", "places": [], "between": True, "tail": True,
                          "values": (base[key], other[key]), "adopt": (None, lambda key=key: raw.__setitem__(key, other[key])),
                          "blank": lambda key=key: raw.__setitem__(key, "unknown"), "numeric": True})
    return found


def _normal(package, value, materials):
    """与正式流程相同的确定性绑定，绑定后相同的不算不同。"""
    result = normalize_references(package, value)
    merge_repeated_shared_pallets(result, materials)
    item_column.bind(result, materials)
    quantity_units.bind(result, getattr(package, "_source_cells", {}))
    return result


def compare_pi(package, name, base, other, material, *, peer=False):
    """一份 PI 两次读取的不同项。base 就地改写（裁定采用时），other 只读。"""
    from .local_review import _fill_single_pi_numbers
    materials, normal = {name: material}, []
    for value in (base, other):
        for part in ("invoice", "packing_list"):
            if not isinstance(value.get(part), dict):
                value[part] = {"lines": []}
        for row in rows(value["invoice"].get("lines")):
            if isinstance(row, dict):
                row["_source_name"] = name
        copy = _normal(package, {**value, "notices": bind(value.get("notices"), name)}, materials)
        _fill_single_pi_numbers(copy, name)
        normal.append(copy)
    normal[1]["_raw"] = other
    one, two = normal[0]["invoice"], normal[1]["invoice"]
    details = {(ref.worksheet_name, ref.physical_row) for inv in (one, two) for r in rows(inv.get("lines"))
               if isinstance(r, dict) and (ref := identity(r.get("source_ref")))}
    view, edits = SourceView(material, details), []
    found = _line_disputes("invoice", "source_ref", LINE_FIELDS, base, *normal, view, edits, (one, two)) if rows(one.get("lines")) and rows(two.get("lines")) else []
    for field, kind, meaning, category in HEADER_FIELDS:
        if peer and field not in PEER_HEADERS:
            continue
        first, second = one.get(field), two.get(field)
        a, b = _canonical(kind, first), _canonical(kind, second)
        if a == b or kind == "text" and all(v is None or view.prints("\n".join(v) if isinstance(v, list) else v) for v in (first, second)):
            continue

        def adopt(field=field):
            base["invoice"][field] = deepcopy(other["invoice"].get(field))
            if field == "pi_no":
                base["invoice"]["pi_numbers"] = deepcopy(other["invoice"].get("pi_numbers"))
        found.append({"where": "表头" if field != "footer_text" else "表尾", "field": field, "meaning": meaning, "category": category, "places": [], "tail": field in {"footer_text", "main_mark", "side_mark"},
                      "values": (_shown(kind, first), _shown(kind, second)), "adopt": (None, adopt), "empty": (a is None, b is None),
                      "blank": lambda field=field: base["invoice"].__setitem__(field, None)})
    for field, meaning in COUNTRIES:
        first, second = (v["packing_list"].get(field) for v in normal)
        if not peer and _canonical("code", first) != _canonical("code", second):
            found.append({"where": "表头", "field": field, "meaning": meaning, "category": "supplement", "places": [], "values": (_shown("code", first), _shown("code", second)),
                          "adopt": (None, lambda field=field, second=second: base["packing_list"].__setitem__(field, second)), "empty": (not first, not second),
                          "blank": lambda field=field: base["packing_list"].__setitem__(field, None)})
    _union_field_notes(base, other)
    found += _charge_disputes(base, other, one, two)
    summaries = [inv.get("source_summary") if isinstance(inv.get("source_summary"), dict) else {} for inv in (one, two)]
    if any(summaries):
        if not isinstance(base["invoice"].get("source_summary"), dict):
            base["invoice"]["source_summary"] = {"scope": "whole_file"}
        found += _summary_disputes(base["invoice"]["source_summary"], *summaries, view, "")
    return _finish(found, name, view, lambda: _replace_rows(base, "invoice", "source_ref", normal[0]["invoice"], edits),
                   components=_component_requests(normal, base))


def _note_rows(entry):
    found = set()
    for place in rows(entry.get("locations")) if isinstance(entry, dict) else ():
        if not isinstance(place, dict):
            continue
        for part in str(place.get("cell_range") or "").split(":"):
            try:
                found.add((place.get("worksheet_name"), validate_cell_coordinate(part)[0]))
            except ValueError:
                pass
        if isinstance(place.get("physical_row"), int):
            found.add((place.get("worksheet_name"), place["physical_row"]))
    return found


def _union_field_notes(base, other):
    """另一次读取给出的整票字段说明（路径不指向明细行），本次读取在同一字段上没有一条说明引到同一原件行时并入：
    说明是否出现不随采用哪一次读取而变。74d160e7 E901 首读没有给“定金比例未列扣减金额”（第二读给了，引付款条款 A89），
    成品少了这条重要提示。只按所引原件位置判断，不比较说明文字；没有引原件位置的说明不并入。"""
    mine = rows(base.get("notices"))
    for entry in rows(other.get("notices")):
        paths = [p for p in rows(entry.get("paths")) if isinstance(p, str)] if isinstance(entry, dict) else []
        cited = _note_rows(entry)
        if not paths or not cited or any(re.match(r"/(invoice|packing_list)/[a-z_]*lines/", p) for p in paths):
            continue
        if any(isinstance(note, dict) and set(paths) & set(rows(note.get("paths"))) and _note_rows(note) & cited for note in mine):
            continue
        base.setdefault("notices", []).append(deepcopy(entry))
        mine = rows(base.get("notices"))


def _charge_disputes(base, other, one, two):
    """附加费用两次读取不同（有无、描述或金额）：出一题；仍不能确认时不计（金额类不印可能错的值）。
    实例：8c14a5e5 B902 第2次首读把重量列的 PALLETS WEIGHT 360 当作费用计入金额，第二次读没有这一项。"""
    charges = [[c for c in rows(inv.get("additional_charges")) if isinstance(c, dict)] for inv in (one, two)]
    keys = [sorted((squash(c.get("description") or ""), str(_canonical("amount", c.get("amount")))) for c in side) for side in charges]
    if keys[0] == keys[1]:
        return []
    places = list(dict.fromkeys((ref.worksheet_name, ref.physical_row) for side in charges for c in side
                                if (ref := identity(c.get("source_ref")))))

    def shown(side):
        return "；".join(f"{c.get('description') or '（无描述）'}：金额 {_shown('amount', c.get('amount'))}" for c in side) or "没有附加费用"

    def put(side):
        base["invoice"]["additional_charges"] = deepcopy(side)
    other_raw = deepcopy([c for c in rows(other["invoice"].get("additional_charges")) if isinstance(c, dict)])
    return [{"where": _row_list(places) or "附加费用", "field": "additional_charges", "category": "amount", "numeric": True, "never_wrong": True,
             "meaning": "计入发票金额的附加费用行：金额须出自原件金额列，重量、数量、体积等不是费用金额",
             "places": places, "between": True, "tail": True, "values": (shown(charges[0]), shown(charges[1])),
             "adopt": (None, lambda: put(other_raw)), "blank": lambda: put([]), "empty": (not charges[0], not charges[1])}]


def _component_requests(normal, base):
    """B901 套件组件判断不同：交给现有组件复核（高推理、带规则说明），不另出短题。"""
    if normal[0]["invoice"].get("customer_code") != "B901":
        return 0
    mine, theirs = ({k: v[0] for k, v in _keyed(rows(n["invoice"].get("lines")), "source_ref").items() if len(v) == 1} for n in normal)
    asked = 0
    for key in mine.keys() & theirs.keys():
        counts = [len(rows(rows(n["invoice"]["lines"])[i].get("source_components"))) for n, i in zip(normal, (mine[key], theirs[key]))]
        if counts[0] != counts[1]:
            base.setdefault("review_requests", []).append({"paths": [f"/invoice/lines/{mine[key]}/source_components"], "component_review": True,
                "needs_strong_reasoning": True, "reason": "本行是否为分别包装的多个组件，两次独立读取判断不同，请按当前 PI 原文重新核对后返回组件字段。"})
            asked += 1
    return asked


def _pallet_groups(lines, ref_field, printed):
    """带托盘事实的原生组：{行位置: (成员行, 托数, 尺寸, 托重, 是否已含)}；没有托盘事实的组，以及版式不印托盘事实（E901）、
    材积按纸箱、没有托重的组对成品没有影响，不参与比较。"""
    keys, groups = {}, {}
    for key, indexes in _keyed(lines, ref_field).items():
        for n, i in enumerate(indexes):
            keys[i] = (*key, n)
    for i, row in enumerate(lines):
        if isinstance(row, dict):
            groups.setdefault(row.get("pallet_group_id") or f"row-{i}", []).append(i)
    found = {}
    for members in groups.values():
        def fact(field, kind, members=members):
            return next((v for i in members if (v := _canonical(kind, lines[i].get(field))) is not None), None)
        count, dims, tare = fact("crate_pallets", "number"), fact("pallet_size_cm", "size"), fact("pallet_tare_weight", "number")
        if not count and dims is None and tare is None or not printed and tare is None and not any(
                lines[i].get("volume_basis") in {"pallets", "source_group"} for i in members):
            continue
        included = next((lines[i]["pallet_tare_included"] for i in members if type(lines[i].get("pallet_tare_included")) is bool), None) if tare else None
        for i in members:
            found[keys[i]] = (tuple(sorted(keys[m] for m in members)), count, dims, tare, included)
    return found, keys


def _pallet_disputes(raw, normal, view, printed):
    lines = [rows(n["packing_list"].get("lines")) for n in normal]
    (mine, my_keys), (theirs, their_keys) = (_pallet_groups(l, "source_pl_ref", printed) for l in lines)
    if set(my_keys.values()) != set(their_keys.values()):
        return []                                          # 行本身不同，先裁定行
    pending = {k for k in set(mine) | set(theirs) if mine.get(k) != theirs.get(k)}
    found, positions = [], {k: i for i, k in my_keys.items()}
    while pending:
        part = {pending.pop()}
        while more := {k for p in part for side in (mine, theirs) if p in side for k in side[p][0]} - part:
            part |= more
        pending -= part

        def shown(side):
            texts = []
            for members, count, dims, tare, included in dict.fromkeys(side[k] for k in sorted(part, key=str) if k in side):
                texts.append(f"{_row_list([m[:2] for m in members if m[0] is not None])}一组：托数 {_shown('number', count)}，托盘尺寸 {'*'.join(format(v, 'f') for v in dims) if isinstance(dims, tuple) else '空'}"
                             f"，本组托盘自重 {_shown('number', tare)}" + ("" if included is None else "（已含在行毛重）" if included else "（未含在行毛重）"))
            return "；".join(texts) or "没有托盘信息"
        sources = {k: lines[1][i] for i, k in their_keys.items()}

        def adopt(part=part, sources=sources):
            for k in part:
                row, source = rows(raw["packing_list"]["lines"])[positions[k]], sources[k]
                for field in PALLET_FIELDS:
                    row[field] = deepcopy(source.get(field))
                if source.get("pallet_group_id") is not None:
                    row["pallet_group_id"] = f"second-{source['pallet_group_id']}"

        def blank(part=part):
            for k in part:
                rows(raw["packing_list"]["lines"])[positions[k]].update(crate_pallets=None, pallet_size_cm=None, pallet_tare_weight=None, pallet_tare_included=None, volume_basis="unknown")
        places = sorted({k[:2] for k in part if k[0] is not None})
        found.append({"where": _row_list(places), "field": "pallet_group_id", "category": "weight_volume", "numeric": True,
                      "meaning": "哪些行共用一托、各组托数、整托尺寸（厘米）和托盘自重：按原件托号、托号／托盘尺寸合并格和合计判断；原件写明不打托的范围以不打托为准（托数0、托号与托盘尺寸及托重为空、材积按纸箱）",
                      "places": places, "between": True, "tail": True, "values": (shown(mine), shown(theirs)), "adopt": (None, adopt), "blank": blank})
    return found


def compare_packing(package, source, base, other, material, links, *, layout=None):
    """一份箱单两次读取的不同项。links=(基准, 第二次)：各自 line_id -> 基准 PI 行的 line_id；layout 为客户代码。

    关联和票号归属不同的行只记在行上（_second_read_match／_second_read_scope），分别并入同货号盲题和现有归属重判。
    """
    materials, normal = {source: material}, []
    for value in (base, other):
        for row in rows(value["packing_list"].get("lines")):
            if isinstance(row, dict):
                row["_source_name"] = source
        summaries = [{**s, "source_name": source} for s in rows(value["packing_list"].get("source_summaries")) if isinstance(s, dict)]
        normal.append(_normal(package, {"invoice": {"lines": []}, "packing_list": {**value["packing_list"], "source_summaries": summaries},
                                        "notices": bind(value.get("notices"), source)}, materials))
    normal[1]["_raw"] = other
    lines = [rows(n["packing_list"].get("lines")) for n in normal]
    details = {(ref.worksheet_name, ref.physical_row) for part in lines for r in part if isinstance(r, dict) and (ref := identity(r.get("source_pl_ref")))}
    view, edits = SourceView(material, details), []
    for row in rows(other["packing_list"].get("lines")):   # 采用第二次的整行时，关联须指向基准的 PI 行
        if isinstance(row, dict) and row.get("matched_invoice_line_id") is not None:
            row["matched_invoice_line_id"] = links[1].get(str(row["matched_invoice_line_id"]))
    found, linked, scoped = [], 0, 0
    if lines[0] and lines[1]:
        found = _line_disputes("packing_list", "source_pl_ref", PACKING_FIELDS, base, *normal, view, edits, ({}, {}))
        found += _pallet_disputes(base, normal, view, layout not in PALLET_NOT_PRINTED_LAYOUTS)
        mine, theirs = (_keyed(part, "source_pl_ref") for part in lines)
        raw, peer = rows(base["packing_list"]["lines"]), rows(other["packing_list"]["lines"])
        for key in mine.keys() & theirs.keys():
            if len(mine[key]) != len(theirs[key]):
                continue
            for i, j in zip(mine[key], theirs[key]):
                if number(lines[0][i].get('quantity')) == number(lines[1][j].get('quantity')) == 0:
                    continue
                scopes = [("other" if part[k].get("invoice_scope") == "other" else "unknown" if part[k].get("invoice_scope") == "unknown" else "current")
                          for part, k in zip(lines, (i, j))]
                if scopes[0] != scopes[1]:
                    raw[i]["_second_read_scope"] = scopes[1]
                    scoped += 1
                    continue
                given = raw[i].get("matched_invoice_line_id")
                mapped = links[0].get(str(given)) if given is not None else None
                if scopes[0] != "other" and mapped != peer[j].get("matched_invoice_line_id") and (given is None or mapped is not None):
                    raw[i]["_second_read_match"] = peer[j].get("matched_invoice_line_id")
                    linked += 1
    whole = [next((s for s in rows(n["packing_list"].get("source_summaries")) if isinstance(s, dict) and s.get("scope") == "whole_file"), {}) for n in normal]
    if any(whole):
        target = next((s for s in rows(base["packing_list"].get("source_summaries")) if isinstance(s, dict) and s.get("scope") == "whole_file"), None)
        if target is None:
            target = {"source_name": source, "scope": "whole_file"}
            base["packing_list"]["source_summaries"] = [*rows(base["packing_list"].get("source_summaries")), target]
        found += _summary_disputes(target, *whole, view, "")
    return _finish(found, source, view, lambda: _replace_rows(base, "packing_list", "source_pl_ref", normal[0]["packing_list"], edits), links=linked, scopes=scoped)


def _finish(found, source, view, commit, **routed):
    """routed：不出短题、交给现有判断的项数（组件、关联、归属）。"""
    for item in found:
        item["source"] = source
    return {"source": source, "view": view, "items": found, "commit": commit, "routed": {k: v for k, v in routed.items() if v}}


def _replace_rows(raw, section, ref_field, normal, edits):
    """按裁定把某原件行的明细换成第二次读取的明细（可增可减），并改写说明里的行索引。"""
    if not edits:
        return
    lines, normal_lines = rows(raw[section]["lines"]), rows(normal["lines"])
    places = {i: (ref.worksheet_name, ref.physical_row) for i, r in enumerate(normal_lines) if isinstance(r, dict) and (ref := identity(r.get(ref_field)))}
    dropped = {i for _, indexes, _ in edits for i in indexes}
    queue = [(i, [lines[i]]) for i in range(len(lines)) if i not in dropped]
    for key, indexes, new in edits:
        later = [i for i, place in places.items() if place[0] == key[0] and key[0] is not None and place[1] > key[1]]
        # 内部行号只在各自的回答里唯一：换入的首条沿用被换行的行号，已有关联不丢。
        for n, row in enumerate(r for r in new if isinstance(r, dict)):
            row["line_id"] = lines[indexes[0]].get("line_id") if indexes and n == 0 else f"second-{section}-{row.get('line_id')}"
        at = min(indexes) if indexes else min(later) - 0.5 if later else len(lines)
        queue.append((at, new))
    queue.sort(key=lambda item: item[0])
    result, mapping = [], {}
    for at, group in queue:
        if at in range(len(lines)) and at not in dropped:
            mapping[at] = len(result)
        result.extend(group)
    raw[section]["lines"] = result
    prefix = f"/{section}/lines/"
    for field in ("notices", "review_requests"):
        for entry in rows(raw.get(field)):
            if not isinstance(entry, dict):
                continue
            kept = []
            for path in rows(entry.get("paths")):
                bits = path.split("/") if isinstance(path, str) else []
                if isinstance(path, str) and path.startswith(prefix) and len(bits) > 3 and bits[3].isdigit():
                    if int(bits[3]) not in mapping:
                        continue
                    bits[3] = str(mapping[int(bits[3])])
                    path = "/".join(bits)
                kept.append(path)
            entry["paths"] = kept
