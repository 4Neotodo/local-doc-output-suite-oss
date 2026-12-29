"""提示的写法（人类规格 §9）：标题只写短句，正文写清哪份账单哪几行，“怎么办”单列，不出现位置编号。"""
from __future__ import annotations

import re

from .facts import parse_ref

_AREA = r"F\d+![^!\n]+!"
_POSITION = r"[A-Z]*\d+(?::[A-Z]*\d+)?(?:#批注)?"
_CODE = re.compile(rf"\s*[（(]\s*{_AREA}{_POSITION}\s*[）)]|{_AREA}{_POSITION}")
_ROW_NUMBER = re.compile(r"[A-Z]*(\d+)")


def make(level: str, title: str, text: str, *, action: str = "", refs=()) -> dict:
    item = {"level": level, "title": title, "text": text, "refs": list(refs)}
    if action:
        item["action"] = action
    return item


def without_codes(text: str) -> str:
    """去掉模型说明里的位置编号（如 F4!整柜月结!B4）；原件位置由程序另写成行号。"""
    return _CODE.sub("", str(text or "")).strip().rstrip("。；")


def rows_text(refs) -> str:
    """同一份账单里的几个位置，合写成“工作表“某某”第 9–12、15 行”。"""
    from .detail_workbook import format_ref

    by_area: dict[str, list[int]] = {}
    others = []
    for ref in refs:
        try:
            parsed = parse_ref(ref)
        except ValueError:
            continue
        match = _ROW_NUMBER.match(parsed.position)
        if format_ref(ref, {}, source_name="", as_row=True).startswith("工作表") and match:
            by_area.setdefault(parsed.area, []).append(int(match[1]))
        else:
            others.append(format_ref(ref, {}, source_name="", as_row=True))
    parts = []
    for area, numbers in by_area.items():
        spans: list[list[int]] = []
        for number in sorted(set(numbers)):
            if spans and number == spans[-1][1] + 1:
                spans[-1][1] = number
            else:
                spans.append([number, number])
        text = "、".join(str(a) if a == b else f"{a}–{b}" for a, b in spans)
        parts.append(f"工作表“{area}”第 {text} 行")
    return "；".join([*parts, *dict.fromkeys(item for item in others if item)])
