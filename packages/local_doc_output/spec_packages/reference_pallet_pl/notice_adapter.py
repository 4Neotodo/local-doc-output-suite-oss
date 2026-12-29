"""EP-1..EP-6 user notices (ldos-user-notices:v1) for scenario one.

Maps structured PI, master-table, packaging-fact and bounded-plan issues into
two user attention tiers ('important' first, 'general' second, 'explanation' last).
按成品里实际空着什么、采用了哪个数来写提示；程序校验的原文只留在处理记录。EP 编号只在 group_key 里。
"""
from __future__ import annotations

import re
from collections import OrderedDict
from decimal import Decimal, InvalidOperation

from local_doc_output.phase_b.user_notices import notice, report, source_location, validate_report
from .baseline.feedback import LABELS
from .baseline.semantic_data import identity

_CELL_RANGE_RE = re.compile(r"^[A-Z]{1,3}[1-9][0-9]*(?::[A-Z]{1,3}[1-9][0-9]*)?$")

ACTION_FIX_MASTER = (
    "请在“设置 → 固定参考文件夹”指向的文件夹里改好这份《客户产品包装基础表》，"
    "或在“工作”页取消勾选“本次使用客户产品包装基础表”，改用历史 PL 后重新生成。"
)
ACTION_FILL_FILE = "请在成品里补填，或补齐资料后重新生成。"

# 规格 EP-1：PI 上常常本来就没有的表头项，缺失时合并成一条“待填写”。
_FILL_IN_FIELDS = ("invoice_date", "shipped_per", "container_no", "shipped_from", "shipped_from_country", "shipped_to",
                   "shipped_to_country", "delivery_term", "customer_contract_no", "main_mark", "side_mark",
                   "seller_address", "customer_address", "footer_text")
_AMOUNT_FIELDS = frozenset({"amount", "unit_price", "grand_total", "merchandise_total", "total_amount", "currency"})
_QUANTITY_FIELDS = frozenset({"quantity", "quantity_unit", "total_quantity"})
_IDENTITY_FIELDS = frozenset({"pi_no", "po_no", "row_po_no", "header_po_no", "customer_po_no", "customer_contract_no",
                              "seller_name", "customer_name", "item_no"})
_EP3_GENERAL_PI_FIELDS = frozenset({"customer_code", "factory_code", "image_ref"})
_NOT_RECOGNISED = ("未取得可用值", "本源PI识别未确定此可空字段")
_MEASUREMENT_LABELS = {"pcs": "每箱数量", "size": "尺寸", "cbm": "材积", "net": "净重", "gross": "毛重", "tare": "托盘自重"}
_MEASUREMENT_TYPES = {"rejected_measurement", "unverified_measurement", "source_ambiguity"}
_PALLET_TYPES = {"rejected_pallet", "visual_unavailable", "inapplicable_pallet"}
_IDENTITY_TYPES = {"unverified_identity", "unresolved_relation", "rejected_match"}


def _clean_source(file_name, *, sheet=None, cell_range=None, row=None, relation="evidence"):
    name = str(file_name).strip() if file_name else "来源文件未确定"
    sheet_val = sheet.strip() if isinstance(sheet, str) and sheet.strip() else None
    addr_val = None
    if isinstance(cell_range, str):
        candidate = cell_range.replace("$", "").strip().upper()
        if _CELL_RANGE_RE.fullmatch(candidate):
            addr_val = candidate
    row_val = row if type(row) is int and row >= 1 and addr_val is None else None
    rel = relation if relation in {"evidence", "context", "detail"} else "evidence"
    return source_location(name, sheet=sheet_val, cell_range=addr_val, row=row_val, relation=rel)


def _locations_from_refs(refs, default_file=None):
    out = []
    for ref in refs or ():
        if isinstance(ref, str):
            parsed = identity(ref)
            if parsed is not None:
                loc = _clean_source(parsed.source_name, sheet=parsed.worksheet_name, row=parsed.physical_row)
                if loc not in out:
                    out.append(loc)
            continue
        if not isinstance(ref, dict):
            continue
        file_name = ref.get("source") or ref.get("source_name") or ref.get("file") or default_file
        if not file_name:
            continue
        sheet = ref.get("sheet") or ref.get("worksheet_name")
        cell_range = ref.get("cell_range") or ref.get("range") or ref.get("cell")
        raw_row = ref.get("row", ref.get("physical_row"))
        row = raw_row if type(raw_row) is int and raw_row >= 1 else None
        loc = _clean_source(file_name, sheet=sheet, cell_range=cell_range, row=row,
                            relation=ref.get("relation", "evidence"))
        if loc not in out:
            out.append(loc)
    if not out and default_file:
        out.append(_clean_source(default_file))
    return out


def _item(code, level, category, kind, field, title, message, *, effect="", action="", sources=()):
    return notice(level=level, category=category, kind=kind, field=field, title=title, message=message, effect=effect,
                  action=action, sources=sources, group_key=f"{code}:{title}:{message}")


def _ranges(numbers):
    spans = []
    for number in sorted(set(numbers)):
        if spans and number == spans[-1][1] + 1:
            spans[-1][1] = number
        else:
            spans.append([number, number])
    return "、".join(str(a) if a == b else f"{a}–{b}" for a, b in spans)


def _where(locations):
    """《文件》第 4–8、12 行；没有行号时只写文件名。"""
    files = OrderedDict()
    for loc in locations:
        row = loc.get("row")
        if row is None and loc.get("cell_range"):
            row = int(re.search(r"[0-9]+", loc["cell_range"]).group())
        files.setdefault(loc["file"], [])
        if row is not None:
            files[loc["file"]].append(row)
    return "；".join(f"《{name}》" + (f"第 {_ranges(rows)} 行" if rows else "") for name, rows in files.items())


def _line_locations(lines):
    out = []
    for line in lines:
        for loc in _locations_from_refs([line["source_ref"]] if line.get("source_ref") else (), line.get("source_name")):
            if loc not in out:
                out.append(loc)
    return out


def _goods(lines, *, plan=None):
    """给用户定位货物：有原件行号写行号，否则写货号。整批只有一份 PI 时不重复写文件名。"""
    where = _where([loc for loc in _line_locations(lines) if loc.get("row")])
    items = "、".join(dict.fromkeys(str(line["item"]) for line in lines if line.get("item")))
    if where:
        if plan is not None and len({line.get("source_name") for line in plan.get("lines", ())}) == 1:
            where = "PI " + where.split("》", 1)[-1]
        return where + (f"（{items}）" if items and len(lines) <= 3 else "")
    return items or f"{len(lines)} 行货物"


def _number(value, places=4):
    try:
        number = Decimal(str(value))
        # 很小的数保留有效数字，不能四舍五入成 0。
        text = f"{round(number, max(places, 1 - number.adjusted()) if number else 0):f}"
    except (InvalidOperation, ValueError):
        return str(value)
    return text.rstrip("0").rstrip(".") if "." in text else text


# ---------------------------------------------------------------- 出货 PI

def _field(warning):
    path = str(warning.get("path") or "")
    return path.rsplit("/", 1)[-1] if path else str(warning.get("field") or "")


def _row_sources(warning):
    return _locations_from_refs([warning["source_row_ref"]], warning.get("source_name")) if warning.get("source_row_ref") else []


def _all_sources(warnings):
    out = []
    for warning in warnings:
        for loc in _locations_from_refs(warning.get("locations"), warning.get("source_name")) + _row_sources(warning):
            if loc not in out:
                out.append(loc)
    return out


def _recognised_reason(warning):
    """模型写明的原因；只是没认出来时返回空。"""
    reason = str(warning.get("reason") or "").strip().rstrip("。")
    return "" if not reason or reason.startswith(_NOT_RECOGNISED) else reason


def _by_reason(found):
    """[(名称, 原因)] → 同一原因的名称写在一起。"""
    grouped = OrderedDict()
    for label, reason in found:
        if label not in grouped.setdefault(reason, []):
            grouped[reason].append(label)
    return [f"{'、'.join(labels)}：{reason}" for reason, labels in grouped.items()]


def _file_prefix(warnings):
    several = len({w.get("source_name") for w in warnings}) > 1
    return lambda warning: f"《{warning.get('source_name')}》" if several else ""


def _fill_in_notice(warnings):
    prefix = _file_prefix(warnings)
    labels = list(dict.fromkeys(LABELS.get(_field(w), _field(w)) for w in warnings))
    unread = list(dict.fromkeys(LABELS.get(_field(w), _field(w)) for w in warnings if not _recognised_reason(w)))
    parts = [f"待填写：{'、'.join(labels)}，本次留空"]
    if unread:
        parts.append(f"{'、'.join(unread)}没有认出来，请看一下原件")
    parts += _by_reason([(prefix(w) + LABELS.get(_field(w), _field(w)), _recognised_reason(w)) for w in warnings if _recognised_reason(w)])
    return _item("EP-1", "general", "supplement", "missing", "header", f"待填写项：{'、'.join(labels)}",
                 "。".join(parts) + "。", action="需要时在文件里填写。", sources=_all_sources(warnings))


def _missing_field_notice(field, warnings):
    label = LABELS.get(field, field or "内容")
    rows = [loc for warning in warnings for loc in _row_sources(warning)]
    where = _where(rows or _all_sources(warnings))
    count = f"（{len(rows)} 行）" if len(rows) > 1 else ""
    prefix = _file_prefix(warnings)
    reasons = list(dict.fromkeys((f"{prefix(w)}：" if prefix(w) else "") + _recognised_reason(w) for w in warnings if _recognised_reason(w)))
    if field == 'po_no':
        return _item('EP-1', 'general', 'identity', 'missing', field, 'PI 未注明工厂采购单号',
                     f'{where}{count}的采购单号留空，未沿用历史包装中的单号。', sources=_all_sources(warnings))
    general = field in _EP3_GENERAL_PI_FIELDS
    category = ("amount" if field in _AMOUNT_FIELDS else "quantity" if field in _QUANTITY_FIELDS else
                "identity" if field in _IDENTITY_FIELDS or general else "supplement")
    return _item("EP-3" if general else "EP-1", "general" if general else "important", category, "missing", field,
                 f"PI 没有{label}", f"{where}{count}没有{label}，已留空。" + "".join(f"{reason}。" for reason in reasons),
                 action="需要时请补填。" if general else "请核对原件后补填。", sources=_all_sources(warnings))


def _pi_warning_notice(warning, targets=()):
    wtype = warning.get("type")
    reason = str(warning.get("reason") or "这一项需要核对。")
    named = [_clean_source(s) for s in warning.get("sources", ()) if s]
    if warning.get("differences") or wtype == "pi_header_differences":
        first = warning.get("header_source")
        fields = list(dict.fromkeys(key for diff in warning.get("differences", ()) if isinstance(diff, dict)
                                    for key in diff.get("fields", ())))
        labels = "、".join(LABELS.get(key, key) for key in fields)
        message = f"几份 PI 的{labels}写得不一样，统一用了《{first}》的；它没有写的就空着。" if fields and first else reason
        return _item("EP-2", "important", "identity", "conflict", "common_header", "几份 PI 的抬头信息不一致", message,
                     action="这份 PI 的抬头不适合本次出货时，请在成品里改。",
                     sources=([_clean_source(first)] if first else []) + [
                         _clean_source(diff["source"]) for diff in warning.get("differences", ())
                         if isinstance(diff, dict) and diff.get("source")])
    if wtype == "duplicate_pi_ref":
        return _item("EP-1", "important", "identity", "conflict", "source_pi_line_no", "同一份 PI 有重复编号",
                     reason, action="请核对原 PI 中这些商品的编号。")
    if wtype == "pi_sequence_unknown":
        return _item("EP-1", "important", "identity", "uncertain", "pi_sort", "有几份 PI 看不出先后",
                     f"有几份 PI 看不出先后，已排在最后：{_where(named)}。", action="请核对成品里的顺序。", sources=named)
    if wtype == "pi_identity_unverified":
        return _item("EP-1", "important", "identity", "missing", "pi_no", "没有认出 PI 编号",
                     f"{_where(named)}没有认出 PI 编号，已留空，也没有用文件名代替。", action="请核对原件后补填。", sources=named)
    if wtype == "mixed_or_unknown_units":
        if not warning.get("unknown_unit"):
            return _item("EP-1", "explanation", "quantity", "info", "quantity_unit", "数量按单位分开合计",
                         "PI 有几种数量单位，按单位分别合计。")
        blank = _line_locations([t for t in targets if not t.get("unit")])
        return _item("EP-1", "important", "quantity", "missing", "quantity_unit", "PI 没有写数量单位",
                     f"{_where(blank) or '有的行'}没有写数量单位，这部分的总数量留空。", action="请核对后补填。", sources=blank)
    if wtype == "mixed_or_unknown_currencies":
        unknown = bool(warning.get("unknown_currency"))
        return _item("EP-1", "important", "amount", "missing" if unknown else "conflict", "currency",
                     "PI 没有写币种" if unknown else "PI 有几种币种",
                     "有的金额没有写币种，明细已保留，总金额留空。" if unknown else "金额按币种分别合计，没有换算。",
                     action="请核对后补填。" if unknown else "")
    field = _field(warning)
    label = LABELS.get(field, field or "内容")
    general = field in _EP3_GENERAL_PI_FIELDS and str(warning.get("status") or "") not in {"difference", "invalid"}
    category = ("amount" if field in _AMOUNT_FIELDS else "quantity" if field in _QUANTITY_FIELDS else
                "identity" if field in _IDENTITY_FIELDS or general else "supplement")
    return _item("EP-3" if general else "EP-1", "general" if general else "important", category,
                 "conflict" if warning.get("status") == "difference" else "uncertain", field, f"PI 的{label}需要核对",
                 (f"《{warning['source_name']}》：" if warning.get("source_name") else "") + reason, action=str(warning.get("suggestion") or ""), sources=_all_sources([warning]))


def pi_items(warnings, targets=()):
    header, by_field, items = [], OrderedDict(), []
    for warning in warnings or ():
        if not isinstance(warning, dict):
            continue
        field = _field(warning)
        if warning.get("value_missing") and field in _FILL_IN_FIELDS:
            header.append(warning)
        elif warning.get("value_missing") and field:
            by_field.setdefault(field, []).append(warning)
        else:
            items.append(_pi_warning_notice(warning, targets))
    items += [_missing_field_notice(field, found) for field, found in by_field.items()]
    if header:
        items.append(_fill_in_notice(header))
    return items


# ---------------------------------------------------------------- 客户产品包装基础表

def _master_issue_notice(issue):
    srcs = []
    if isinstance(issue.get("sources"), list):
        srcs = _locations_from_refs(issue["sources"])
    elif issue.get("source"):
        srcs = [_clean_source(issue["source"], sheet=issue.get("sheet") or None,
                              row=issue.get("row") if type(issue.get("row")) is int and issue.get("row") >= 1 else None)]
    kind, title = {
        "merged_cells": ("conflict", "《客户产品包装基础表》有合并单元格"),
        "header_contract": ("missing", "《客户产品包装基础表》表头对不上"),
        "version_conflict": ("conflict", "《客户产品包装基础表》格式版本对不上"),
        "formula_or_error": ("uncertain", "《客户产品包装基础表》有公式或错误值"),
        "manual_exclusion": ("info", "《客户产品包装基础表》里人工排除的记录没有用"),
        "observation_conflict": ("conflict", "《客户产品包装基础表》同一产品有几条不同的记录"),
    }.get(issue.get("kind"), ("uncertain", "《客户产品包装基础表》需要检查"))
    return _item("EP-6", "general", "supplement", kind, "customer_packing_master", title,
                 str(issue.get("reason") or "这份表有异常记录。"), effect="受影响的记录没有使用，其他记录照常使用。",
                 action=ACTION_FIX_MASTER, sources=srcs)


# ---------------------------------------------------------------- 包装依据与预估 PL

def _identity_notice(issues):
    labels = {"customer": "客户", "factory": "工厂", "factory_short_name": "工厂简称", "item": "货号",
              "specification": "规格", "packaging": "包装方式", "unit": "单位"}
    fields = [labels.get(key) for issue in issues for key in ([issue.get("field")] + list(issue.get("conflicts") or ()))]
    names = "、".join(dict.fromkeys(filter(None, fields))) or "客户、工厂或规格"
    srcs = _all_sources([{"locations": issue.get("refs"), "source_name": issue.get("source")} for issue in issues])
    return _item("EP-3", "general", "identity", "uncertain", "relation", "包装资料里有的客户、工厂或规格对不上",
                 f"包装资料里有 {len(issues)} 处{names}没能核实或和 PI 写法不同，没有套用。本次产品和数量都已保留。",
                 action="需要套用这些资料时，请补充对应说明后重新生成。", sources=srcs)


def _blank_notice(plan, issues):
    """规格 EP-5：成品里真的空着的格子，写明哪一行、哪一项、哪个合计。"""
    lines, groups = plan.get("lines", ()), {g.get("group_id"): g for g in plan.get("groups", ())}
    no_basis = {issue.get("line_id") for issue in issues if issue.get("type") == "no_applicable_packaging"}
    unclear = {(issue.get("record_id"), issue.get("field")) for issue in issues if issue.get("type") in _MEASUREMENT_TYPES}
    without = [line for line in lines if line.get("cartons") is None and line.get("line_id") in no_basis]
    tails = [line for line in lines if line.get("cartons") is None and line.get("line_id") not in no_basis]
    parts, affected = [], [*without, *tails]
    if without:
        parts.append(f"{_goods(without, plan=plan)}没有找到可用的包装资料（没有，或者有但不适用），箱数、尺寸、净毛重、材积留空")
    if tails:
        parts.append(f"{_goods(tails, plan=plan)}不知道每箱装几个，或尾数怎么装，箱数、尺寸、净毛重、材积留空")
    for field, label in (("size", "尺寸"), ("net", "净重"), ("gross", "毛重"), ("cbm", "材积")):
        rows, seen_value = [], False
        for line in lines:
            if line.get("cartons") is None or line.get("cartons") == 0:
                continue
            group = groups.get(line.get("group_id"))
            value = (group.get(field) if group else line.get("carton_size" if field == "size" else field))
            if value is None:
                rows.append(line)
                record = group.get("id") if group else line.get("pack_id")
                seen_value = seen_value or (record, field) in unclear or (line.get("pack_id"), field) in unclear
        if rows:
            affected += [line for line in rows if line not in affected]
            parts.append(f"{_goods(rows, plan=plan)}没有{label}，留空" + ("（原件有数，但单位或范围没写清，没有采用）" if seen_value else ""))
    totals = plan.get("totals") or {}
    blank = [label for key, label in (("cartons", "总箱数"), ("net", "总净重"), ("gross", "含托总毛重"), ("cbm", "总材积"))
             if key in totals and totals[key] is None]
    if not parts and not blank:
        return None
    if blank:
        parts.append(f"{'因此' if parts else ''}{'、'.join(blank)}留空，已知部分的小计写在‘说明’页")
    return _item("EP-5", "important", "weight_volume", "missing", "totals", "预估 PL 有空着的包装数据",
                 "。".join(parts) + "。", action=ACTION_FILL_FILE, sources=_line_locations(affected))


def _volume_notices(plan, issues):
    lines, groups = plan.get("lines", ()), plan.get("groups", ())
    items, seen, conflicts, used_lines, far = [], set(), [], [], 0
    for issue in issues:
        if "source_cbm" not in issue:
            continue
        record = issue.get("record_id")
        members = [line for line in lines if line.get("pack_id") == record and not line.get("group_id")]
        ids = {g.get("group_id") for g in groups if g.get("id") == record or record in (g.get("source_ids") or ())}
        members += [line for line in lines if line.get("group_id") in ids]
        key = (record, str(issue["source_cbm"]), str(issue.get("calculated_cbm")))
        if key in seen or (lines and not members):
            continue
        seen.add(key)
        used_lines += [line for line in members if line not in used_lines]
        pair = sorted((Decimal(str(issue["source_cbm"])), Decimal(str(issue.get("calculated_cbm") or 0))))
        far += pair[1] > pair[0] * 100
        conflicts.append((f"{_goods(members, plan=plan)}：" if members else "") + f"原件 {_number(issue['source_cbm'])}，按尺寸算 {_number(issue.get('calculated_cbm'))}")
    if conflicts:
        items.append(_item("EP-5", "important", "weight_volume", "conflict", "cbm", "原件材积和按尺寸算的不一样",
                           f"有 {len(conflicts)} 处原件材积和按尺寸算的不一样，用的是按尺寸算的（单位 m³）" + (f"，其中 {far} 处相差 100 倍以上，多半是原件的尺寸单位写错了" if far else "") + "。" + "；".join(conflicts) + "。",
                           action="请核对原件的尺寸、单位和材积，并改正成品里的箱尺寸和材积。", sources=_line_locations(used_lines)))
    fixed, fixed_records = {}, set()
    for issue in issues:
        if issue.get("type") != "size_unit_corrected":
            continue
        record = issue.get("record_id")
        ids = {g.get("group_id") for g in groups if g.get("id") == record or record in (g.get("source_ids") or ())}
        members = [line for line in lines if (line.get("pack_id") == record and not line.get("group_id")) or line.get("group_id") in ids]
        if not members or record in fixed_records:
            continue
        fixed_records.add(record)
        same = fixed.setdefault(f"{'×'.join(_number(v) for v in issue['size_cm'])} 厘米，{_number(issue['original_cbm'])} m³", [])
        same += [line for line in members if line not in same]
    if fixed:
        fixed_lines = [line for same in fixed.values() for line in same]
        items.append(_item("EP-5", "important", "weight_volume", "normalization", "size", "箱单的尺寸单位写错了，已按厘米算",
                           f"工厂箱单的尺寸单位写的是 MM，但按毫米算出的材积比原件材积正好小 1000 倍，有 {len(fixed)} 种箱已按厘米采用尺寸，材积与原件一致。"
                           + "；".join(f"{_goods(same, plan=plan)}：{text}" for text, same in fixed.items()) + "。",
                           action="请核对这些箱尺寸是不是厘米；不是的，请在原件上改正单位或材积后重新生成。", sources=_line_locations(fixed_lines)))
    filled, refs = [], []
    for issue in issues:
        if issue.get("type") not in _MEASUREMENT_TYPES or issue.get("field") not in ("cbm", "size"):
            continue
        members = [line for line in lines if line.get("pack_id") == issue.get("record_id") and not line.get("group_id")
                   and line.get("cbm") is not None]
        if members and issue.get("field") == "cbm" and issue.get("record_id") not in filled:
            filled.append(issue.get("record_id"))
            refs += issue.get("value_refs") or issue.get("refs") or []
    if filled:
        srcs = _locations_from_refs(refs)
        items.append(_item("EP-5", "general", "weight_volume", "normalization", "cbm", "材积已按纸箱尺寸计算",
                           f"包装资料有 {len(filled)} 处材积没有写清单位，没有采用，已按纸箱尺寸算出：{_where(srcs)}。一般不用处理。", sources=srcs))
    return items


def _weight_notices(plan, issues):
    items = []
    texts = []
    for issue in issues:
        for source, check, label in (("source_net", "carton_net", "净重"), ("source_gross", "carton_gross_on_same_basis", "毛重")):
            if source in issue:
                texts.append(f"{label}整托写 {_number(issue[source])} kg，按纸箱算 {_number(issue.get(check))} kg")
    texts = list(dict.fromkeys(texts))
    if texts:
        items.append(_item("EP-5", "important", "weight_volume", "conflict", "weight", "整托重量和按纸箱算的不一样",
                           f"历史整托的重量有 {len(texts)} 处和按纸箱算的不一样，合计用的是整托重量。" + "；".join(texts) + "。",
                           action="请核对历史箱单上的重量。"))
    unknown = [g for g in plan.get("groups", ()) if g.get("gross_includes_pallet") is None and g.get("source_gross") is not None]
    if unknown:
        ids = {g.get("group_id") for g in unknown}
        rows = [line for line in plan.get("lines", ()) if line.get("group_id") in ids]
        items.append(_item("EP-5", "important", "weight_volume", "uncertain", "gross", "毛重不确定是否含托盘重量",
                           f"毛重不确定是否含托盘重量，涉及{_goods(rows, plan=plan)}。原件写的整托毛重没有直接采用。",
                           action="请向工厂确认后核对毛重。", sources=_line_locations(rows)))
    return items


def _pallet_notice(plan, issues):
    skipped = [issue for issue in issues if issue.get("type") in _PALLET_TYPES]
    srcs = _all_sources([{"locations": issue.get("refs"), "source_name": issue.get("source")} for issue in skipped])
    extra = f"另有 {len(skipped)} 组历史打托资料不完整或不适用，没有采用。" if skipped else ""
    loose = [line for line in plan.get("lines", ()) if line.get("state") == "cartons" and line.get("cartons")]
    if (plan.get("totals") or {}).get("pallets", 0) == 0:
        return _item("EP-4", "important", "quantity", "missing", "pallets", "没有可以照搬的历史打托方式",
                     "已按纸箱估算，托数为 0。实际打托后，托数、体积和毛重会变。" + extra, sources=srcs)
    if loose:
        return _item("EP-4", "important", "quantity", "uncertain", "pallets", "有的货没有合适的历史打托方式",
                     f"{_goods(loose, plan=plan)}没有合适的历史打托方式，按纸箱估算，托号和托尺寸留空。实际打托后，托数、体积和毛重会变。" + extra,
                     sources=_line_locations(loose) + srcs)
    if skipped:
        return _item("EP-4", "explanation", "quantity", "info", "pallets", "有的历史打托资料没有采用", extra.removeprefix("另"), sources=srcs)
    return None


def plan_items(plan, issues):
    found = [_pallet_notice(plan, issues), _blank_notice(plan, issues), *_volume_notices(plan, issues), *_weight_notices(plan, issues)]
    return [item for item in found if item is not None]


def plan_file_notes(plan):
    """预估 PL 给客户看：只写会影响读表的缺项和冲突，不写程序校验原文。"""
    return [item["message"] if item["field"] != "cbm" else item["message"].split("。", 1)[0] + "。"
            for item in plan_items(plan, plan.get("warnings", ())) if item["level"] == "important" and item["field"] != "pallets"]


def pi_file_notes(warnings):
    return [item["message"] for item in pi_items(warnings) if item["field"] in {"common_header", "pi_sort", "pi_no", "source_pi_line_no", "quantity_unit", "currency"}
            and item["level"] == "important"]


def build_notices(
    *,
    source_detail: str,
    identities,
    current_warnings,
    master_issues,
    identified_issues,
    targets,
    planned_plans,
    planned_diagnostics,
):
    targets = [t for t in targets or () if isinstance(t, dict)]
    identified = [issue for issue in identified_issues or () if isinstance(issue, dict)]
    items = pi_items(current_warnings, targets)
    items += [_master_issue_notice(issue) for issue in master_issues or () if isinstance(issue, dict)]
    identity_issues = [issue for issue in identified if issue.get("type") in _IDENTITY_TYPES or issue.get("conflicts")
                       or issue.get("field") == "identity"]
    if identity_issues:
        items.append(_identity_notice(identity_issues))
    if (planned_diagnostics or {}).get('undated_variants'):
        items.append(_item('EP-3', 'general', 'supplement', 'missing', 'packing_date', '多种包装都没有日期',
                           '这些包装无法区分新旧，优先方案在本次比较范围内按余箱最少选择。'))
    if planned_plans:
        shared = {str(w.get("reason")) for w in [*(current_warnings or ()), *(master_issues or ()), *identified] if isinstance(w, dict)}
        plan_issues = [*identified, *(planned_diagnostics or {}).get("warnings", ()),
                       *(w for w in planned_plans[0].get("warnings", ()) if str(w.get("reason")) not in shared)]
        items += plan_items(planned_plans[0], plan_issues)

    selected_sources = [_clean_source(i["source_name"]) for i in identities or () if isinstance(i, dict) and i.get("source_name")]
    items.append(_item("source", "explanation", "recognition", "info", "packaging_source", "本次用到的文件", source_detail,
                       sources=selected_sources))

    tier_order = {"important": 0, "general": 1, "explanation": 2}
    ordered = sorted(items, key=lambda item: tier_order.get(item["level"], 9))
    count = {level: sum(item["level"] == level for item in ordered) for level in tier_order}
    overview = f"已生成预出货 PI 和 {len(planned_plans or ())} 份预估 PL；重要提醒 {count['important']} 项，一般提示 {count['general']} 项。"
    validated = validate_report(report(ordered, overview=overview))
    if validated is None:
        raise ValueError("constructed user_notices failed ldos-user-notices:v1 validation")
    return validated
