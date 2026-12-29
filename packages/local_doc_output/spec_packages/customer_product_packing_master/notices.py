"""把记录状态和取数问题写成用户能照着做的提示：同一原因合成一条，写明文件、行和对成品的影响。"""
from __future__ import annotations

from collections import Counter

from local_doc_output.phase_b.user_notices import notice, source_location

from .business import EXTRA_HEADERS, FIELDS, HEADERS, IDENTITY, NUMERIC, decimal, eligibility, record_key, text

REVIEW = "《待确认与导入记录》"
IDENTITY_LABELS = {key: HEADERS[FIELDS.index(key)] for key in IDENTITY if key != "basis"}
NUMERIC_LABELS = {HEADERS[FIELDS.index(key)] for key in NUMERIC if key in FIELDS} | set(EXTRA_HEADERS)
REASONS = {
    "来源未明确可换算单位": "原件没写单位，或单位认不出",
    "单位未出现在引用的原始正文中": "原件没写单位，或单位认不出",
    "来源错误或公式缺少原始缓存": "单元格是错误值，或公式没有保存计算结果",
    "公式缺少缓存或单元格错误": "单元格是错误值，或公式没有保存计算结果",
    "不是原始数值或明确的三维尺寸分量": "原件里不是一个明确的数",
    "不是有效数值": "原件里不是一个明确的数",
    "数值不能是布尔值": "原件里不是一个明确的数",
    "数值必须为有限正数": "数值是零或负数",
}
UNLOCATED = "读到的数在原表里对不上位置"
# 有客户代码的记录都写进该客户基础表的“产品包装明细”，下次生成时读回修改。
VALUE_ACTION = "有客户代码的记录，可以直接在该客户基础表的“产品包装明细”里填对，再重新生成。"
BASIS_ACTION = ("“身份确认”表里没有这一项；补上客户代码并保存后，到该客户基础表的“产品包装明细”里填“包装口径”："
                "carton 是按箱，single_product_pallet 是整托只装这一种产品。")
PALLET_UNPROVEN = "不能证明整托只包含此单品，托盘观察暂停用于估算"


def rows_text(rows):
    numbers, parts = sorted(set(rows)), []
    while numbers:
        start = end = numbers.pop(0)
        while numbers and numbers[0] == end + 1:
            end = numbers.pop(0)
        parts.append(str(start) if start == end else f"{start}–{end}")
    return "第 " + "、".join(parts) + " 行"


def where(items):
    """《文件》第 3、5–7 行；多个工作表时写明表名。"""
    places = {}
    for item in items:
        origin = item["origin"]
        places.setdefault((origin["file"], text(origin.get("sheet"))), []).append(text(origin.get("row")))
    sheets = Counter(file for file, _ in places)
    result = []
    for (file, sheet), rows in places.items():
        label = f"《{file}》" + (f"“{sheet}”表" if sheets[file] > 1 else "")
        known = [int(row) for row in rows if row.isascii() and row.isdigit() and int(row) > 0]
        result.append(label + (rows_text(known) if known else ""))
    return "；".join(result)


def observation_location(item):
    origin = item["origin"]
    row = text(origin.get("row"))
    return source_location(origin["file"], sheet=origin["sheet"],
                           row=int(row) if row.isascii() and row.isdigit() and int(row) > 0 else None)


def program_issues(item):
    """程序核对出的问题；识别服务的自由说明只进处理记录。"""
    raw = item.get("raw")
    told = raw.get("issues") if isinstance(raw, dict) else None
    told = {str(value) for value in told} if isinstance(told, list) else set()
    return [issue for issue in item["issues"] if issue not in told]


def model_remarks(item):
    known = set(program_issues(item))
    return [issue for issue in item["issues"] if issue not in known]


def is_counted(item):
    """与 summaries 取入基础表的条件一致。"""
    values = item["values"]
    if item.get("excluded") or values.get("basis") == "mixed_pallet" or any(not values.get(key) for key in IDENTITY):
        return False
    return eligibility(item).startswith(("可参考", "部分可参考")) or bool(item.get("manually_maintained"))


def shortages(item):
    """身份没补齐的记录也查包装数值，免得补完身份才发现还缺尺寸。"""
    values = item["values"]
    prefix = "carton" if values["basis"] == "carton" else "pallet"
    dims = [values.get(f"{prefix}_{axis}") for axis in ("length", "width", "height")]
    volume, gross, net = (values.get(f"{prefix}_{key}") for key in ("volume", "gross", "net"))
    found = set()
    if net and gross and decimal(net) > decimal(gross):
        found.add("net")
    if volume and all(dims):
        geometry = decimal(dims[0]) * decimal(dims[1]) * decimal(dims[2]) / 1000000
        if abs(decimal(volume) - geometry) > decimal("0.000001"):
            found.add("volume_conflict")
    if not values.get(prefix + "_quantity"):
        found.add("quantity")
    no_size, no_gross = not volume and not all(dims), not gross
    if no_size and no_gross:
        found.add("size_and_gross")
    elif no_size:
        found.add("size")
    elif no_gross:
        found.add("gross")
    return found


def _left_out(items):
    kept = sum(is_counted(item) for item in items)
    if not kept:
        return "没有计入基础表"
    if kept == len(items):
        return "按你维护的内容留在基础表里"
    return f"其中 {kept} 条按你维护的内容留在基础表里，其余没有计入"


def _identity_notices(add, active):
    lacking = [(item, [key for key in IDENTITY_LABELS if not text(item["values"].get(key))]) for item in active]
    lacking = [(item, keys) for item, keys in lacking if keys]
    if lacking:
        counts = Counter(key for _, keys in lacking for key in keys)
        items = [item for item, _ in lacking]
        detail = "、".join(f"缺{IDENTITY_LABELS[key]} {counts[key]} 条" for key in IDENTITY_LABELS if counts[key])
        add("important", "identity", "missing", f"{len(items)} 条包装记录身份不全，没有计入基础表",
            f"{detail}。位置：{where(items)}。",
            f"请打开{REVIEW}的“身份确认”表，逐条补上缺的内容，“处理”一列选“补足身份”，"
            "保存后放进“填好的待确认与导入记录”，再重新生成。",
            items, "identity", field=next(iter(counts)) if len(counts) == 1 else "")
    unproven = [item for item in active if not item["values"].get("basis") and PALLET_UNPROVEN in program_issues(item)]
    unknown = [item for item in active if not item["values"].get("basis") and PALLET_UNPROVEN not in program_issues(item)]
    if unproven:
        add("important", "identity", "uncertain", f"{len(unproven)} 条整托记录没有计入基础表",
            f"从箱单看不出整托是不是只装这一种产品。位置：{where(unproven)}。",
            "请核对原箱单。" + BASIS_ACTION,
            unproven, "pallet-unproven")
    if unknown:
        add("important", "identity", "missing", f"{len(unknown)} 条记录看不出是按箱还是按托，没有计入基础表",
            f"位置：{where(unknown)}。",
            "请核对原箱单。" + BASIS_ACTION,
            unknown, "basis-unknown")


def _value_notices(add, active):
    issues = [(item, issue) for item in active for issue in program_issues(item)]
    quantity_broken = [item for item, issue in issues if issue.startswith("装量校验：")]
    broken_ids = {item["id"] for item in quantity_broken}
    short = {}
    for item in active:
        if item["values"].get("basis"):
            for code in shortages(item):
                short.setdefault(code, []).append(item)
    if quantity_broken:
        add("important", "quantity", "conflict", f"{len(quantity_broken)} 条记录的每箱（或每托）数量对不上总数，已留空",
            f"每箱（或每托）数量乘以箱数（托数）不等于这一行的总数量，{_left_out(quantity_broken)}。位置：{where(quantity_broken)}。",
            "请核对原箱单的数量。" + VALUE_ACTION, quantity_broken, "quantity-check")
    missing = [item for item in short.get("quantity", ()) if item["id"] not in broken_ids]
    if missing:
        add("important", "quantity", "missing", f"{len(missing)} 条记录没有每箱（或每托）数量",
            f"算不出每件的材积和毛重，{_left_out(missing)}。位置：{where(missing)}。",
            "请核对原箱单的数量。" + VALUE_ACTION, missing, "quantity")
    for code, title, message in (
        ("net", "条记录的净重大于毛重", "净重大于毛重"),
        ("volume_conflict", "条记录的材积和尺寸对不上", "原件写的材积和按长宽高算出来的不一样"),
    ):
        if short.get(code):
            items = short[code]
            add("important", "weight_volume", "conflict", f"{len(items)} {title}",
                f"{message}，{_left_out(items)}。位置：{where(items)}。",
                "请核对原箱单。" + VALUE_ACTION, items, code)
    if short.get("size_and_gross"):
        items = short["size_and_gross"]
        add("important", "weight_volume", "missing", f"{len(items)} 条记录的尺寸（或材积）和毛重都没有",
            f"{_left_out(items)}。位置：{where(items)}。", "请核对原箱单。" + VALUE_ACTION, items, "size-and-gross")
    for code, title, blank in (("size", "没有完整的长宽高，也没写材积", "材积"), ("gross", "没有毛重", "毛重")):
        if short.get(code):
            items = short[code]
            add("important", "weight_volume", "missing", f"{len(items)} 条记录{title}",
                f"这些记录的{blank}和每件{blank}留空，其他数据照常使用。位置：{where(items)}。",
                f"需要估算{blank}时，请核对原箱单，或直接在基础表里补上。", items, code)

    rejected, unbound, other = {}, {}, {}
    for item, issue in issues:
        label, _, reason = issue.partition("：")
        if label in NUMERIC_LABELS:
            reason = REASONS.get(reason.removesuffix("，已留空"), UNLOCATED)
            rejected.setdefault(reason, {}).setdefault(label, []).append(item)
        elif label in HEADERS and reason:
            unbound.setdefault(label, []).append(item)
        elif issue.startswith("同一来源行的工厂简称有不同声明"):
            other.setdefault("names", []).append(item)
        elif issue.startswith("开票资料与当前工厂身份不一致"):
            other.setdefault("factory", []).append(item)
    for reason, fields in rejected.items():
        items = list({item["id"]: item for group in fields.values() for item in group}.values())
        add("important", "weight_volume", "uncertain", f"{len(items)} 条记录有数值没有采用，已留空",
            f"{reason}：" + "；".join(f"{label}，{where(group)}" for label, group in fields.items()) + "。",
            "请核对原件这些单元格。" + VALUE_ACTION, items, "rejected:" + reason)
    for label, items in unbound.items():
        add("general" if label in {"客户名称", "工厂简称"} else "important", "identity", "uncertain",
            f"{len(items)} 条记录的{label}没有采用，已留空",
            f"读到的{label}在原表里对不上。位置：{where(items)}。",
            f"请核对原件，在{REVIEW}的“身份确认”表里补上。", items, "unbound:" + label)
    if other.get("names"):
        items = other["names"]
        add("general", "identity", "conflict", f"{len(items)} 条记录的工厂简称前后写法不同",
            f"同一行在不同文件里写了不同的工厂简称，没有自动选。位置：{where(items)}。",
            "请确认用哪一个，直接在基础表里改。", items, "factory-names")
    if other.get("factory"):
        items = other["factory"]
        add("general", "identity", "conflict", f"{len(items)} 条记录的工厂和《工厂开票信息表》对不上",
            f"代码和简称不一致，或者对应到多家工厂，没有改动原来的内容。位置：{where(items)}。",
            "请核对工厂代码和简称，直接在基础表里改。", items, "factory-reference")


def _display_notices(add, state, active, has_reference):
    lacking = {"customer_name": [], "factory_short_name": [], "factory_code": []}
    for item in active:
        original = state["observations"].get(item["id"], item)
        cleared = state["manual_records"].get(record_key(original), {}).get("fields", {})
        for key, items in lacking.items():
            if not item["values"].get(key) and key not in cleared:
                items.append(item)
    if lacking["customer_name"]:
        items = lacking["customer_name"]
        add("general", "identity", "missing", f"{len(items)} 条记录没有客户名称",
            "客户名称已留空，不影响包装数据。", "需要时在“身份确认”表或基础表里补上。", items, "customer-name")
    names, codes = lacking["factory_short_name"], lacking["factory_code"]
    if (names or codes) and not has_reference:
        counts = "、".join(f"缺{label} {len(items)} 条" for label, items in (("工厂代码", codes), ("工厂简称", names)) if items)
        add("general", "supplement", "missing", "没有放《工厂开票信息表》，工厂信息没法自动补",
            f"{counts}，已留空。", "放入《工厂开票信息表》后重新生成；它只能补代码和简称中缺的一项，两项都缺的要在“身份确认”表里填。",
            list({item["id"]: item for item in codes + names}.values()), "factory-billing-reference")
    elif names:
        add("general", "identity", "missing", f"{len(names)} 条记录没有工厂简称",
            "《工厂开票信息表》里没找到唯一对应，已留空，不影响包装数据。",
            "需要时在“身份确认”表或基础表里补上。", names, "factory-short-name")


def build_notices(state, observations, plans, reference_issues, conflicts):
    notices = []

    def add(level, category, kind, title, message, action, items, key, field=""):
        notices.append(notice(level=level, category=category, kind=kind, field=field, title=title, message=message,
                              action=action, sources=[observation_location(item) for item in items], group_key=key))

    kept = [item for item in observations if not item.get("excluded")]
    mixed = [item for item in kept if item["values"].get("basis") == "mixed_pallet"]
    active = [item for item in kept if item["values"].get("basis") != "mixed_pallet"]
    _identity_notices(add, active)
    _value_notices(add, active)
    if mixed:
        add("general", "weight_volume", "info", f"{len(mixed)} 条记录是几种产品混装一托，没有计入基础表",
            f"整托的尺寸和重量没法分到单个产品；箱单另外写明每箱数据的，箱的数据照常使用。位置：{where(mixed)}。",
            "需要单个产品的托盘数据时，请另外提供整托只装这一种产品的箱单。", mixed, "mixed-pallet")
    if conflicts:
        models = "、".join(f"{customer} / {model}" for customer, model in
                          dict.fromkeys((customer, entry["values"]["product_model"]) for customer, entry in conflicts))
        items = [item for _, entry in conflicts for item in entry["records"]]
        add("general", "weight_volume", "conflict", "同一产品有几种不同的历史包装，已分行保留",
            f"{models}。", "估算时请按这次出货的包装选用其中一行。", items, "packing-variants")
    has_reference = (any(plan["kind"] in {"factory_reference", "factory_reused"} for plan in plans)
                     or bool(state.get("factory_reference_files")))
    _display_notices(add, state, active, has_reference)
    incomplete = [item for item in kept if item["origin"].get("evidence") == "输入快照"]
    if incomplete:
        add("general", "recognition", "missing", f"{len(incomplete)} 条记录没写全来自哪份原件",
            "已改记实际导入的文件和行号，不影响包装数据。", "需要追到原件时，在导入的表里补齐来源文件、工作表和行。",
            incomplete, "incomplete-origin")
    for source, issue in dict.fromkeys(reference_issues):
        notices.append(notice(level="general", category="supplement", kind="uncertain",
                              title="《工厂开票信息表》有内容没有采用", message=issue,
                              action="请核对这份表里的工厂代码和简称。", sources=[source_location(source)],
                              group_key="factory-reference-issue:" + issue))
    return notices


def left_out_reasons(observations):
    """没有计入的记录每条只算一个原因，合计与没有计入的条数相等。"""
    counts, lacking = Counter(), set()
    for item in observations:
        if is_counted(item):
            continue
        values = item["values"]
        missing = [key for key in IDENTITY_LABELS if not values.get(key)]
        if item.get("excluded"):
            reason = "已由你排除或删除"
        elif values.get("basis") == "mixed_pallet":
            reason = "是几种产品混装一托"
        elif missing:
            reason = "identity"
            lacking.update(missing)
        elif not values.get("basis"):
            reason = "看不出是按箱还是按托"
        else:
            reason = "的数量、尺寸或重量有问题"
        counts[reason] += 1
    labels = [label for key, label in IDENTITY_LABELS.items() if key in lacking]
    identity = "缺" + "或".join(filter(None, ("、".join(labels[:-1]), *labels[-1:])))
    return "，".join(f"{count} 条{identity if reason == 'identity' else reason}" for reason, count in counts.items())
