"""提示的写法（人类规格 §4）：标题只写短句，正文写清哪一项、读到的内容，要经办人做的事单列为 action。

原单的提示在 ``text`` 里不带文件名，由结果页统一补上；审核明细和请款单本来就按原单列。
"""
from __future__ import annotations

from .candidate import describe_position, order_notices


def notice(level, title, text, refs=(), *, action="", each=(), item_id=None):
    """``each`` 为同一原因下逐项读到的内容，合并时接在 ``text`` 后；``item_id`` 为所属收费项。"""
    entry = {"level": level, "title": title, "text": _joined(text, each),
             "refs": list(dict.fromkeys(ref for ref in refs if ref))}
    if action:
        entry["action"] = action
    if each:
        entry.update(lead=text, each=list(dict.fromkeys(each)))
    if item_id is not None:
        entry["item_id"] = str(item_id)
    return entry


def _joined(lead, each):
    return f"{lead}：{'；'.join(dict.fromkeys(each))}。" if each else lead


def merge(entries):
    """重要的在前；同一原因的合成一条，内容相同的只留一条。"""
    merged = {}
    for entry in order_notices(entries):
        key = (entry["level"], entry.get("title"), entry.get("lead") or entry["text"], entry.get("action"))
        first = merged.get(key)
        if first is None:
            merged[key] = dict(entry)
            continue
        first["refs"] = list(dict.fromkeys([*(first.get("refs") or ()), *(entry.get("refs") or ())]))
        if entry.get("each"):
            first["each"] = list(dict.fromkeys([*first["each"], *entry["each"]]))
            first["text"] = _joined(first["lead"], first["each"])
    return list(merged.values())


def full_text(entry):
    return entry["text"] + entry.get("action", "")


def with_name(entry, source_name):
    return {**entry, "text": f"《{source_name}》{entry['text']}", "source_name": source_name}


def money(amount, currency):
    return f"{currency} {amount}" if currency and currency != "CNY" else f"{amount} 元"


def fee_text(fee):
    return f"「{fee['raw_name']}」{money(fee['amount'], fee.get('currency'))}"


def read_from(ref):
    """“（读自第 1 页第 8 行）”。调用方先确认位置存在。"""
    return f"（读自{describe_position(ref)}）"
