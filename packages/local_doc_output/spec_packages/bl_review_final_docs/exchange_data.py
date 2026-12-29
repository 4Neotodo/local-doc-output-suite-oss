"""C1 v1 logical rows. Work only with evidence already bound by EXTRACT / RELATE."""

from collections import defaultdict
from decimal import Decimal, InvalidOperation

DETAIL_SHEET = "报关明细交换"
HEADER_SHEET = "报关表头交换"
DETAIL_MAGIC = "LDOS_CUSTOMS_DETAIL"
HEADER_MAGIC = "LDOS_CUSTOMS_HEADER"
DETAIL = tuple(
    "行ID,PL工作表,PL行号,PI号,采购PO,来源引用,工厂代码,工厂简称,客户产品型号,英文描述,产品数量,产品单位,箱数,包装组ID,包装组口径,包装组托数,包装组净重kg,包装组毛重kg,包装组材积m3,柜号,报关品名,报关单位,报关数量,报关金额,币种,金额口径,金额作用范围,共享计价组ID,货源地,海关编码,材质,用途,品牌状态,品牌名称,包装方式,报关型号,报关区块ID,待补与冲突,字段来源".split(
        ","
    )
)
HEADERS = tuple(
    "发票号,发票日期,PL日期,买方名称,买方地址,起运港,PL目的地,PL最终目的国,成交方式,成交地点,表底唛头原文,表底品牌,柜号封号,BL更新字段".split(
        ","
    )
)
BLUE = tuple("报关品名 报关单位 报关金额 币种 货源地 海关编码 材质 用途".split())
VISIBLE = ("采购PO", "工厂简称", *BLUE, "品牌状态", "品牌名称", "包装方式", "报关型号")
PACK_TOTALS = DETAIL[15:19]
NUMBERS = {"产品数量", "箱数", "报关数量", "报关金额", *PACK_TOTALS}
BRANDS = {"行有logo", "有唛头", "无唛头", "未知"}
PACK_BASIS = {"carton", "single_product_pallet", "mixed_pallet", "unknown"}
BASES = {"销售", "采购含税原币", "已确认目标币"}


def present(value):
    return value is not None and value != ""


def num(value):
    if isinstance(value, bool) or not present(value):
        return None
    try:
        result = Decimal(str(value))
    except (ValueError, InvalidOperation):
        return None
    return result if result.is_finite() else None


def note(row, key, message):
    notes = row.setdefault("_notes", [])
    entry = f"{key}:{message}"
    if entry not in notes:
        notes.append(entry)


def single_value_group(members, fields, name):
    """Place each group total once; keep disagreement a real unknown."""
    for key in fields:
        values = {row[key] for row in members if present(row.get(key))}
        for row in members:
            row[key] = None
        if len(values) == 1:
            members[0][key] = values.pop()
        else:
            for row in members:
                note(row, key, f"{name}原件数值冲突" if values else f"{name}未提供此数值")


def _same_goods(members):
    field = "报关品名" if all(r.get("报关品名") for r in members) else "客户产品型号"
    values = {r.get(field) for r in members}
    return len(values) == 1 and all(values)


def customs_rows(raw_rows, sheetnames):
    """One original row per entry. Inputs come from bound_rows() or A3 adapter."""
    order = {name: index for index, name in enumerate(sheetnames)}
    rows = []
    anchored = {}
    disputed = defaultdict(set)
    for candidate in raw_rows:
        key = (candidate.get("PL工作表"), candidate.get("PL行号"))
        if key[0] not in order or type(key[1]) is not int or key[1] < 1:
            continue
        if key not in anchored:
            anchored[key] = dict(candidate, _notes=list(candidate.get("_notes", ())))
            continue
        row = anchored[key]
        for field, value in candidate.items():
            if field == "_notes":
                row["_notes"].extend(item for item in value if item not in row["_notes"])
            elif field == "字段来源":
                row[field] = "；".join(dict.fromkeys(filter(None, [row.get(field), value])))
            elif field == "_show_procurement":
                row[field] = row.get(field, True) or value
            elif present(value) and field not in disputed[key]:
                old = row.get(field)
                if present(old) and (num(old) != num(value) if field in NUMBERS else old != value):
                    row[field] = None
                    disputed[key].add(field)
                    note(row, field, "同一原货物行的来源值不一致")
                else:
                    row[field] = value
    for original in anchored.values():
        row = dict(original)
        sheet, number = row["PL工作表"], row["PL行号"]
        row["行ID"] = f"{sheet}!{number}"
        row["_notes"] = list(row.get("_notes", ()))
        for key in NUMBERS:
            value = row.get(key)
            row[key] = num(value)
            if present(value) and row[key] is None:
                note(row, key, "来源无可用数值")
        if row.get('产品数量') == 0:
            # 保留原行和引用供回查；无行 ID 的行不作为货物交给报关包。
            row['行ID'] = None
            row['_notes'] = []
            if row.get('报关金额') != 0:
                row['报关金额'] = None
            rows.append(row)
            continue
        if row.get("品牌状态") not in BRANDS:
            row["品牌状态"] = "未知"
        if row["品牌状态"] == "未知":
            note(row, "品牌状态", "未取得明确的行标志和表底唛头判断")
        if row["品牌状态"] != "行有logo":
            row["品牌名称"] = None
        elif not row.get("品牌名称"):
            note(row, "品牌名称", "行标志名称未辨明")
        if row.get("包装组口径") not in PACK_BASIS:
            row["包装组口径"] = "unknown"
        if row["包装组口径"] == "unknown" or not row.get("包装组ID"):
            note(row, "包装组", "缺少可确定的物理组或包装口径")
            if not row.get("包装组ID"):
                for field in PACK_TOTALS:
                    row[field] = None
        if (row.get("金额口径") not in BASES or "币种" in disputed[(sheet, number)]
                or (row.get("金额口径") == "已确认目标币" and not row.get("币种"))):
            row["报关金额"] = None
        if row.get("金额口径") not in BASES or not row.get("币种"):
            note(row, "报关金额", "金额依据或币种未确定")
        if row.get("金额作用范围") not in {"本行", "共享计价组"} or (
            row["金额作用范围"] == "共享计价组" and not row.get("共享计价组ID")
        ):
            row["报关金额"] = None
            note(row, "报关金额", "未确定本行或共享计价范围")
        if row.get("金额作用范围") != "共享计价组":
            row["共享计价组ID"] = None
        for key in (
            "工厂简称",
            "客户产品型号",
            "产品数量",
            "产品单位",
            "报关品名",
            "报关单位",
            "报关数量",
            "货源地",
            "海关编码",
            "材质",
            "用途",
            "包装方式",
            "报关型号",
        ):
            if not present(row.get(key)):
                note(row, key, "未取得明确来源")
        rows.append(row)
    rows.sort(key=lambda r: (order[r["PL工作表"]], r["PL行号"]))
    physical, prices = defaultdict(list), defaultdict(list)
    shipped = [row for row in rows if row['产品数量'] != 0]
    for row in shipped:
        if row.get("包装组ID"):
            physical[row["包装组ID"]].append(row)
        if row.get("共享计价组ID"):
            prices[row["共享计价组ID"]].append(row)
    for members in physical.values():
        kinds = {r["包装组口径"] for r in members} - {"unknown"}
        if len(kinds) > 1:
            for r in members:
                r["包装组口径"] = "unknown"
                for field in PACK_TOTALS:
                    r[field] = None
                note(r, "包装组口径", "组内口径不一致或未证实")
        else:
            single_value_group(members, PACK_TOTALS, "包装组")
    for members in prices.values():
        currencies = {(r.get("币种") or None, r.get("金额口径")) for r in members}
        disputed_amount = any(
            {"币种", "报关金额"} & disputed[(r["PL工作表"], r["PL行号"])] for r in members
        )
        if (len(currencies) != 1 or disputed_amount
                or any(b not in BASES or (not c and b == "已确认目标币") for c, b in currencies)):
            for r in members:
                r["报关金额"] = None
                note(r, "报关金额", "共享计价组的币种或金额口径未统一")
        else:
            single_value_group(members, ["报关金额"], "共享计价组")
    # Separate display blocks from physical or pricing groups. No look-through of blank rows.
    blocks = []
    last_key = None
    for r in shipped:
        key = (
            r.get("工厂代码") or r.get("工厂简称"),
            r.get("报关品名"),
            r.get("报关单位"),
            r.get("品牌状态"),
            r.get("海关编码"),
            r.get("材质"),
            r.get("用途"),
            r.get("货源地"),
            r.get("柜号"),
            r.get("币种"),
            r.get("金额口径"),
            r.get("_declarant_scope"),
        )
        known = all(present(v) for v in key[:4]) and r["品牌状态"] != "未知"
        if r["品牌状态"] == "行有logo":
            key += (r.get("品牌名称"),)
            known = known and bool(r.get("品牌名称"))
        prev = blocks[-1][-1] if blocks else None
        if not (
            prev
            and known
            and key == last_key
            and r["PL工作表"] == prev["PL工作表"]
            and r["PL行号"] == prev["PL行号"] + 1
        ):
            blocks.append([])
        blocks[-1].append(r)
        last_key = key if known else None
        r["报关区块ID"] = blocks[-1][0]["行ID"]
    # 同一种货分行装箱时，即使展示区块不同，原额也只计入首行所在的区块（规格 7.3、8.2）。
    needs_split = {gid for gid, group in prices.items()
                   if group[0]["报关区块ID"] != group[-1]["报关区块ID"] and not _same_goods(group)}
    for members in blocks:
        currencies = {r.get("币种") for r in members}
        complete = len(currencies) == 1 and all(currencies)
        subtotal = None  # 只有共享组后续行的区块留空，和实际金额为零分开。
        for r in members:
            gid = r.get("共享计价组ID")
            if gid:
                if gid in needs_split:
                    note(r, "报关金额", "共享金额跨展示区块，未分摊")
                    complete = False
                if r is not prices[gid][0]:
                    continue
            amount = r.get("报关金额")
            if amount is None:
                complete = False
                note(r, "报关金额", "未取得本次适用金额")
            else:
                subtotal = amount if subtotal is None else subtotal + amount
        members[0]["_block_amount"] = subtotal if complete else None
    for r in rows:
        r["待补与冲突"] = "；".join(r["_notes"])
    return rows, blocks
