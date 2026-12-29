"""Show model business issues directly; describe program failures as facts."""
import re

from local_doc_output.phase_b.user_notices import source_label
from .fixed_contract import BY_ID, CONTEXT_IDS, FIELD_IDS

_FIELD_NAMES = {key: column["title"] for key, column in BY_ID.items()}
_TITLE_TO_ID = {column["title"]: key for key, column in BY_ID.items()}
_FIELD_PATTERN = re.compile(r"(?<![A-Za-z0-9_])(?:" + "|".join(
    re.escape(key) for key in sorted(_FIELD_NAMES, key=len, reverse=True)) + r")(?![A-Za-z0-9_])")

# 用户已确认 15 行两级提示分级表（IV-1..IV-12）：
# 重要（important）：核心身份 B、IV-2a（C/D/E）、IV-3（G/H/I/K/M）、IV-6a（J/L/N）、IV-8a（AZ–BC）、IV-10（公式无缓存）、IV-12（同票竞争版本）。
# 一般（general）：IV-1（缺最终版但有合法历史或已存累计）、IV-2b（A/F）、IV-4（O–T）、IV-5（隐藏包装数值/说明）、
#                 IV-6b（其余单位币种）、IV-7（整票字段 AM–AY）、IV-8b（整单箱数/净毛重/体积及单位 BD–BK）、IV-9（表尾与追溯备注 BL–BS）、IV-11（模板外未知新字段）。
IMPORTANT_FIELD_IDS = frozenset({
    "invoice_no",
    # IV-2a
    "invoice_date", "customer_name", "line_pi_no",
    # IV-3
    "item_no", "description", "quantity", "unit_price", "amount",
    # IV-6a
    "quantity_unit", "unit_price_currency", "amount_currency",
    # IV-8a
    "total_quantity", "total_quantity_unit", "total_amount", "total_amount_currency",
})

GENERAL_FIELD_IDS = frozenset({
    # IV-2b
    "customer_code", "line_customer_po_no",
    # IV-4
    "images", "image_text", "description_group", "hs_code", "supplier", "line_order_note",
    # IV-5
    "packaging_description", "pcs_per_carton", "cartons", "net_weight", "gross_weight",
    "cbm", "bag_fee_per_piece", "label_description", "label_fee_per_carton",
    # IV-6b
    "pcs_per_carton_unit", "cartons_unit", "net_weight_unit", "gross_weight_unit",
    "volume_unit", "bag_fee_currency", "bag_fee_pricing_unit", "label_fee_currency", "label_fee_pricing_unit",
    # IV-7
    "invoice_contract_no", "invoice_customer_po_no", "seller_name", "seller_address",
    "customer_address", "shipped_from", "shipped_to", "vessel_name", "voyage_no",
    "container_no", "seal_no", "container_type", "delivery_term",
    # IV-8b
    "total_cartons", "total_cartons_unit", "total_net_weight", "total_net_weight_unit",
    "total_gross_weight", "total_gross_weight_unit", "total_cbm", "total_volume_unit",
    # IV-9
    "amount_words", "shipping_marks", "country_of_origin", "delivery_period",
    "declaration", "signature", "source_pi_remark", "source_po_remark",
})

if IMPORTANT_FIELD_IDS | GENERAL_FIELD_IDS != frozenset(FIELD_IDS) or (IMPORTANT_FIELD_IDS & GENERAL_FIELD_IDS):
    raise RuntimeError("Invoice 明细报表 71 列提示分级表定义不闭合。")

_IDENTITY_FIELDS = frozenset({
    "customer_code", "invoice_no", "invoice_date", "customer_name", "line_pi_no",
    "line_customer_po_no", "invoice_contract_no", "invoice_customer_po_no",
    "seller_name", "seller_address", "customer_address",
})
_QUANTITY_FIELDS = frozenset({
    "item_no", "description", "description_group", "quantity", "quantity_unit",
    "total_quantity", "total_quantity_unit",
})
_AMOUNT_FIELDS = frozenset({
    "unit_price", "unit_price_currency", "amount", "amount_currency",
    "bag_fee_per_piece", "bag_fee_currency", "bag_fee_pricing_unit",
    "label_fee_per_carton", "label_fee_currency", "label_fee_pricing_unit",
    "total_amount", "total_amount_currency", "amount_words",
})
_WEIGHT_VOLUME_FIELDS = frozenset({
    "packaging_description", "pcs_per_carton", "pcs_per_carton_unit",
    "cartons", "cartons_unit", "net_weight", "net_weight_unit",
    "gross_weight", "gross_weight_unit", "cbm", "volume_unit",
    "total_cartons", "total_cartons_unit", "total_net_weight", "total_net_weight_unit",
    "total_gross_weight", "total_gross_weight_unit", "total_cbm", "total_volume_unit",
})


def _extract_field_ids(raw_field):
    tokens = []
    if isinstance(raw_field, list):
        for item in raw_field:
            tokens.extend(part.strip() for part in str(item).split(",") if part.strip())
    elif isinstance(raw_field, str) and raw_field.strip():
        tokens.extend(part.strip() for part in raw_field.split(",") if part.strip())
    resolved = []
    for token in tokens:
        if token in {"identity.invoice_no", "invoice_no"}:
            resolved.append("invoice_no")
        elif token == "identity.seller":
            resolved.append("seller_name")
        elif token in BY_ID:
            resolved.append(token)
        elif token in _TITLE_TO_ID:
            resolved.append(_TITLE_TO_ID[token])
    return resolved


def field_category(field_id):
    ids = _extract_field_ids(field_id)
    primary = ids[0] if ids else ""
    if primary in _IDENTITY_FIELDS:
        return "identity"
    if primary in _QUANTITY_FIELDS:
        return "quantity"
    if primary in _AMOUNT_FIELDS:
        return "amount"
    if primary in _WEIGHT_VOLUME_FIELDS:
        return "weight_volume"
    return "supplement"


def grade_issue_level(issue, *, formula_unavailable=False, unknown_template_field=False, version_conflict=False):
    """Apply user-confirmed 15-row two-tier grading ('important' or 'general')."""
    if formula_unavailable or version_conflict or issue.get("blocking") is True:
        return "important"
    title = str(issue.get("title", ""))
    problem = str(issue.get("problem", ""))
    if ("没有可读取的公式结果" in title or "没有有效公式缓存" in problem
            or "来源没有可读取的有效结果" in problem):
        return "important"
    if "本次版本或替换对象不能唯一确定" in problem:
        return "important"
    if unknown_template_field or "固定模板未包含的字段" in problem:
        return "general"
    ids = _extract_field_ids(issue.get("field", ""))
    if any(fid in IMPORTANT_FIELD_IDS for fid in ids):
        return "important"
    if ids and all(fid in GENERAL_FIELD_IDS for fid in ids):
        return "general"
    return "important" if issue.get("level") == "important" else "general"


def grade_issue(issue, *, formula_unavailable=False, unknown_template_field=False, version_conflict=False):
    graded = dict(issue)
    graded["level"] = grade_issue_level(
        graded,
        formula_unavailable=formula_unavailable,
        unknown_template_field=unknown_template_field,
        version_conflict=version_conflict,
    )
    if not graded.get("category"):
        graded["category"] = "recognition"
    return graded


def _cell_positions(text):
    """只展开全角括号中的位置列表、表名后的地址和同句续列的位置。"""
    cell = r'([A-Z]{1,3})([1-9][0-9]{0,6})'
    address = rf'{cell}(?::{cell})?(?![A-Za-z0-9_:-]|\.[A-Za-z0-9]|\s*纸)'
    positions = rf'（\s*{address}(?:\s*[、，,；;]\s*{address})*\s*）'
    seen = False

    def label(match):
        col, row, end_col, end_row = match.groups()
        rows = f'{row}–{end_row}' if end_row and row != end_row else row
        cols = f'{col}–{end_col}' if end_col and col != end_col else col
        return f'第 {rows} 行 {cols} 列'

    def replace(match):
        nonlocal seen
        if match['stop']:
            seen = False
        elif not match['more'] or seen:
            seen = True
            return re.sub(address, label, match[0])
        return match[0]

    # A1“1。说明”、A2“2。说明”：格子原文中的句号不结束外层列举。
    pattern = rf'{positions}|(?:表|单元格|(?P<more>[、，,；;]))[ \t]*{address}|(?P<stop>[。！？!?](?![^“”\n]*”)|\n)'
    return re.sub(pattern, replace, text)


def user_field_text(value):
    """Use the reviewed column titles in explanations, without changing source values."""
    return _cell_positions(_FIELD_PATTERN.sub(lambda match: _FIELD_NAMES[match.group(0)], str(value)))


def display_issue(issue):
    shown = grade_issue(issue)
    for key in ("title", "problem", "effect", "action"):
        if key in shown:
            shown[key] = user_field_text(shown[key])
    if isinstance(shown.get("field"), list):
        shown["field"] = [user_field_text(value) for value in shown["field"]]
    elif "field" in shown:
        shown["field"] = user_field_text(shown["field"])
    return shown


def _filled(rows, field_id):
    """这一栏有内容的行。"""
    return [row for row in rows if row["values"].get(field_id, {}).get("text", "") != ""]


def merge_issues(doc):
    """同一份发票里同一类问题合成一条：缺单位或币种、其他没找到的一般字段、放不进来的图片、报表没有的栏。

    其余（重要字段逐项、公式无结果、版本冲突等）照原样逐条给出，只补上文件名。"""
    source = f"《{doc['source']['file']}》"
    units, blanks, images, extra, kept = {}, [], [], [], []
    for issue in doc.get("issues", []):
        ids = _extract_field_ids(issue.get("field", ""))
        problem = str(issue.get("problem", ""))
        if "公式" in problem or issue.get("blocking") or str(issue.get("title", "")).startswith("历史明细表缺少"):
            kept.append(issue)
        elif ids and set(ids) <= CONTEXT_IDS and all(not _filled(doc["rows"], fid) or len(_filled(doc["rows"], fid)) < len(
                _filled(doc["rows"], BY_ID[fid]["value_field"])) for fid in ids):
            units.setdefault(issue["level"], []).append((ids, issue))
        elif ids == ["images"]:
            images.append(issue)
        elif "固定模板未包含的字段" in problem or str(issue.get("title", "")).startswith("发现模板外字段"):
            extra.append(issue)
        elif len(ids) == 1 and issue["level"] == "general" and issue.get("kind") == "missing" and not _filled(doc["rows"], ids[0]):
            blanks.append((ids[0], issue))
        else:
            kept.append(issue)

    def merged(group, *, title, problem, effect, action):
        locations = [loc for index, item in enumerate(group) for loc in item["locations"]
                     if not any(loc in other["locations"] for other in group[:index])]
        return {**group[0], "title": title, "problem": problem, "effect": effect, "action": action, "locations": locations}

    result = []
    for level, found in units.items():
        fields = [fid for fid in BY_ID if any(fid in ids for ids, _ in found)]
        names = []
        for fid in fields:
            missing = [row for row in _filled(doc["rows"], BY_ID[fid]["value_field"]) if row["values"].get(fid, {}).get("text", "") == ""]
            names.append(f"“{BY_ID[fid]['title']}”" + (f" {len(missing)} 行" if BY_ID[fid]["scope"] == "detail" and missing else ""))
        what = "单位" if all(BY_ID[fid]["context_kind"] != "currency" for fid in fields) else (
            "币种" if all(BY_ID[fid]["context_kind"] == "currency" for fid in fields) else "单位或币种")
        result.append(merged([item for _, item in found], title=f"原件没有写清{what}",
                             problem=f"{source}没有写清{what}。数字已填，留空的是：{'、'.join(names)}。",
                             effect="不推填、不换算。", action="请对照原件核对。" if level == "important" else "不用补填。"))
    if blanks:
        fields = list(dict.fromkeys(fid for fid, _ in blanks))
        names = "、".join(f"“{BY_ID[fid]['title']}”" for fid in fields)
        said = list(dict.fromkeys(user_field_text(item["problem"]).rstrip("。") for fid, item in blanks
                                  if item["problem"].rstrip("。") != "未能从来源确认" + BY_ID[fid]["title"]))
        result.append(merged([item for _, item in blanks], title="原件里没有找到的内容",
                             problem=f"{source}里没有找到{names}，已留空。" + (f"识别说明：{'；'.join(said)}。" if said else ""),
                             effect="其他内容按原件保留。", action="不用补填。"))
    if images:
        result.append(merged(images, title="有图片没有放进报表",
                             problem=f"{source}里有些图片看不清，或认不出是哪个产品，没有放进报表。",
                             effect="其他明细按原件保留。", action="要用的话，请把图放大、写明是哪个产品，再重新处理。"))
    if extra:
        names = list(dict.fromkeys(re.search(r"“(.+?)”", item["problem"]).group(0) if re.search(r"“(.+?)”", item["problem"]) else "未命名的栏"
                                   for item in extra))
        result.append(merged(extra, title="报表没有的栏", problem=f"{source}里的{'、'.join(names)}在报表里没有对应的栏，本次没有输出。",
                             effect="报表的栏是固定的；原文件里的内容没有改动。", action="不用处理。"))
    for issue in kept:
        problem = str(issue["problem"])
        result.append(issue if doc["source"]["file"] in problem else {**issue, "problem": source + "：" + problem})
    return result


def issue_text(issue):
    issue = display_issue(issue)
    locations = "；".join(source_label(location) for location in issue["locations"])
    effect = "\n\n本次处理：" + issue["effect"] if issue.get("effect") else ""
    return (f"问题：{issue['problem']}{effect}\n\n来源位置：{locations}。"
            f"\n\n建议处理：{issue['action']}")


def failure_message(error):
    if getattr(error, "user_issues", None):
        return "\n\n".join(issue_text(issue) for issue in error.user_issues)
    detail = str(error)
    source = getattr(error, "source_name", "")
    location = re.search(r"([^：；\n]+)!((?:第\s*)?[A-Z]*\d+(?:\s*行)?(?:,[A-Z]*\d+)*)", detail)
    where = " / ".join(part for part in (source, location.group(0) if location else "") if part)
    problem = "本次识别结果未能通过来源核对，已保存的报表保持不变。"
    action = "请到技术维护页下载本次处理记录，交给维护人员排查。业务原件可以直接保留。"
    if getattr(error, "native_history_blocked", False):
        problem = detail
        where = where or source or "“历史明细表”文件夹中的本包历史明细表"
        action = ("请修复该历史明细表中的重复列名、缺失核心列（Invoice号）、表头与字段批注冲突或数据区合并单元格后，"
                  "重新放入“历史明细表”文件夹再点“点我干活”；如需恢复旧版正式结果，可在“结果 → 历史版本与恢复”中操作。")
    elif getattr(error, "code", None):
        problem = "处理程序未能完成本次报表，已保存的报表保持不变。"
    elif detail.startswith("历史明细无法确认 Invoice 号") or detail.startswith("历史明细未能确认 Invoice 号"):
        problem = "历史明细中有行无法确认 Invoice 号，本次未更新报表。"
        action = "请补齐或核对“历史明细表”中这些行的 Invoice 号后重新点击“点我干活”。"
    elif getattr(error, "invoice_conflict", False):
        problem = detail
        action = "请核对列出的同号发票，在“Invoice最终版”或“历史明细表”文件夹中保留能明确发票归属的版本后重新处理。"
    elif any(detail.startswith(prefix) for prefix in (
            "已有报表的累计登记", "正式报表与累计登记", "历史导入未覆盖", "旧表里没有读到完整的发票")):
        problem = "已保存报表与应用记录无法完整核对，本次未更新报表。"
        where = where or "已保存的 Invoice明细报表.xlsx 与“历史明细表”文件夹"
        action = ("如曾在外部手工修改报表，请将确认正确的完整副本放入“历史明细表”文件夹后点击“刷新文件列表”和“点我干活”；"
                  "如需恢复此前保存的历史版本，请前往“结果 → 历史版本与恢复”；如需从空白重新建表，可在“工作区管理”新建工作区。")
    elif detail.startswith("首次建表") or detail.startswith("本次没有可接纳的完整 Invoice"):
        problem = "还没有可用于生成报表的文件。" if detail.startswith("首次建表") else detail
        where = "“Invoice最终版”和“历史明细表”文件夹"
        action = "请至少放入一份有效最终发票到“Invoice最终版”文件夹，或放入合法历史明细表到“历史明细表”文件夹，然后点击“刷新文件列表”和“点我干活”。"
    elif detail.startswith("同一来源计价的角色、币种或作用范围冲突"):
        problem = "同一个原单价或金额的用途、币种或对应商品范围存在矛盾，本次未生成报表。"
    elif detail.startswith("同一计价数据被重复"):
        problem = "同一个原单价或金额被重复列入报表，本次未生成报表。"
    elif detail.startswith("缺少应用提供的识别服务"):
        problem = "本次未能连接到应用的智能服务，已保存的报表保持原样。"
        action = "请检查应用设置中的智能服务是否可用，再重新处理。"
    where = where or "本次输入文件（可在本次处理记录中查看文件清单）"
    return f"问题：{problem}\n\n来源位置：{where}。\n\n建议处理：{action}"


def warning_action(message):
    # Legacy retained notices lack structured actions. Do not infer semantics.
    return "请打开来源文件核对该处内容，确认无误后再保存和使用报表。"



def change_source_text(source):
    if not source:
        return "未列出"
    refs = source.get("refs", [])
    position = "、".join(refs) if refs else f"第{source['row']}行" if source.get("row") else ""
    return " · ".join(str(part) for part in (source.get("file"), source.get("sheet"), position) if part)


def change_display(change):
    """Display existing comparison facts without exposing their storage objects."""
    def display(value):
        if not isinstance(value, dict):
            return "未列出" if value is None else str(value)
        cell = value.get("value", {})
        parts = [cell.get("text") or "空白"]
        if cell.get("images"):
            parts.append(f"图片 {len(cell['images'])} 张")
        return "；".join(parts)
    before, after = change.get("before"), change.get("after")
    label, reason = change.get("field", ""), change.get("reason", "")
    if change.get("type") == "field":
        labels = list(dict.fromkeys(value["field"]["label"] for value in (before, after)
                     if isinstance(value, dict) and value.get("field", {}).get("label")))
        label = " → ".join(labels) or label
        differences = []
        if before is None or after is None:
            differences.append("新增内容" if before is None else "移除内容")
        else:
            for group, keys in (("value", {"text": "内容", "kind": "内容类型", "format": "显示格式",
                    "pricing_scope": "价格对应的商品范围", "images": "图片"}),
                    ("field", {"label": "列名", "scope": "内容对应范围", "role": "内容用途",
                    "occurrence": "同名列的位置", "repeat_scope": "重复展示范围", "original_labels": "原标签"})):
                differences.extend(title for key, title in keys.items()
                                   if before.get(group, {}).get(key) != after.get(group, {}).get(key))
        reason = "、".join(differences) + "发生变化；请按原、新来源核对，确认无误后再保存。"
    return {"field": label, "before": display(before), "after": display(after), "reason": reason,
            "before_source": change_source_text(change.get("before_source")),
            "after_source": change_source_text(change.get("after_source"))}


def change_text(change):
    shown = change_display(change)
    return (f"问题：发票 {change['invoice_no']} 的{shown['field']}发生变化。"
            f"\n原值：{shown['before']}；新值：{shown['after']}。"
            f"\n原来源：{shown['before_source']}；新来源：{shown['after_source']}。"
            f"\n建议处理：{shown['reason']}")
