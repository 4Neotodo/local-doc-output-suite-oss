"""规格第四节：每条保留本单事实，按实际输出范围合并为一类一条。"""
from collections import defaultdict

MISSING_INVOICE = "出货记录没填销售 Invoice"
PARTIAL_ORDER = "订单号和出货记录不完全一样"
PARTIAL_ACTION = "已按这一行出单。请核对哪边的订单号写错了，并改正。"


def where(row):
    for key, name in (("invoice", "销售 Invoice"), ("container", "柜号"), ("order", "订单号")):
        if row.get(key):
            return f"{name} {row[key]}"
    seq = row.get("seq") or str(row.get("row_id", "")).split(".")[-1]
    return row.get("source_name", "") + (f" 第 {seq} 行" if seq else "")


def add(target, level, category, fact, action=""):
    note = dict(level=level, category=category, where=where(target), fact=fact, action=action)
    notes = target.setdefault("notices", [])
    if note not in notes:
        notes.append(note)


def entries(bill, rows, currency=None):
    for owner in [bill, *rows]:
        for n in owner.get("notices", []):
            if currency and n.get("currency") not in (None, "", currency):
                continue
            # 识别阶段还没有销售 Invoice，出货对应后按最终单号定位。
            row = rows[0] if owner is bill else owner
            yield dict(n, where=where(owner) or n.get("where"), source=bill.get("source_name"),
                       payer=bill.get("payer"), row=row)


def group(items):
    buckets = defaultdict(list)
    for item in items:
        buckets[item["level"], item["category"]].append(item)
    result = []
    for (level, category), members in buckets.items():
        if category == MISSING_INVOICE:
            numbers = sorted({m["number"] for n in members for m in n["row"]["shipment_rows"]})
            message = "出货记录第 " + "、".join(map(str, numbers)) + " 行"
        else:
            facts = defaultdict(dict)
            for n in members:
                facts[n["where"], n["fact"]][n["source"]] = n["payer"]
            parts = []
            for (location, fact), sources in facts.items():
                if category == PARTIAL_ORDER and len(sources) > 1:
                    names = "、".join(dict.fromkeys(sources.values()))
                    count = "两" if len(sources) == 2 else str(len(sources))
                    location += f"（{names}{count}份原单）"
                parts.append(f"{location}：{fact}" if location else fact)
            message = "；".join(parts)
        actions = dict.fromkeys(n["action"] for n in members if n.get("action"))
        if PARTIAL_ACTION in actions:
            # 只汇总当前输出范围内实际按部分相同出单的抬头，不含同柜未输出的原单。
            payers = "、".join(dict.fromkeys(n["payer"] for n in members if n.get("action") == PARTIAL_ACTION))
            del actions[PARTIAL_ACTION]
            actions[f"日期和报关抬头（{payers}）对得上，{PARTIAL_ACTION}"] = None
        result.append(dict(level=level, category=category, message=message, action="".join(actions),
                           sources=list(dict.fromkeys(n["source"] for n in members)), row=members[0]["row"]))
    return sorted(result, key=lambda n: n["level"] != "重要")


def text(note):
    return f"【{note['level']}】{note['category']}｜{note['message']}　{note['action']}".rstrip()
