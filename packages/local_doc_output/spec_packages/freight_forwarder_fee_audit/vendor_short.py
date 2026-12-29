"""货代出账方简称提取、连续原文核对与局部重问。"""
from __future__ import annotations

from collections import defaultdict
import json

from .recognition import MAX_REASKS, Problem, StageFailure, as_dict, as_list, ask_with_reask, load_prompt, present
from .notices import notice

VENDOR_SHORT_PROMPT = "06_vendor_short.txt"
VENDOR_SHORT_MARKER = "【待取简称的出账方全称】"


def _strip_whitespace(text: str) -> str:
    return "".join(text.split())


def is_contiguous_vendor_short(full_name: object, short_name: object) -> bool:
    """简称必须是全称中连续的一段原文（比较前去掉全部空白）。"""
    if not (present(full_name) and present(short_name)):
        return False
    needle = _strip_whitespace(short_name)
    return bool(needle) and needle in _strip_whitespace(full_name)


def _group_entries(unique_set: set[str], answer: dict) -> dict[str, list[dict]]:
    grouped: dict[str, list[dict]] = defaultdict(list)
    for entry in map(as_dict, as_list(answer.get("vendors"))):
        full = entry.get("full")
        if isinstance(full, str) and full in unique_set:
            grouped[full].append(entry)
    return grouped


def resolve_vendor_shorts(service, full_names, *, records=None, timeout: float = 180) -> tuple[dict[str, str], list[str]]:
    """对去重后的出账方全称请求简称，程序仅核对连续原文，不通过项局部重问最多 2 次。"""
    unique = sorted({name for name in full_names if present(name)})
    if not unique:
        return {}, []
    unique_set = set(unique)
    base_prompt = load_prompt(VENDOR_SHORT_PROMPT)
    prompt = f"{base_prompt}\n\n{VENDOR_SHORT_MARKER}\n{json.dumps(unique, ensure_ascii=False, separators=(',', ':'))}"

    def check(answer: dict) -> list[Problem]:
        grouped = _group_entries(unique_set, answer)
        problems: list[Problem] = []
        for full in unique:
            entries = grouped.get(full, [])
            if len(entries) != 1:
                problems.append(Problem(
                    ("vendor_short", full),
                    f"出账方「{full}」的简称条目缺失或重复，请恰好返回一项并从全称中逐字截取连续商号。",
                ))
                continue
            short = entries[0].get("short")
            if not is_contiguous_vendor_short(full, short):
                shown = short if isinstance(short, str) else ""
                problems.append(Problem(
                    ("vendor_short", full),
                    f"出账方「{full}」的简称「{shown}」不是全称中连续的一段原文（去空格后比对不通过），"
                    "请只从该全称中逐字截取连续商号。",
                ))
        return problems

    def repair(previous: dict, problems: list[Problem]):
        failed = [p.key[1] for p in problems]
        failed_set = set(failed)
        listing = "\n".join(p.text for p in problems)
        text = (
            f"{base_prompt}\n\n【仅补正以下未通过的出账方】\n"
            f"{json.dumps(failed, ensure_ascii=False, separators=(',', ':'))}\n\n"
            f"【未通过原因】\n{listing}"
        )

        def merge(reply: dict) -> dict:
            grouped = _group_entries(unique_set, previous)
            for full in failed_set:
                grouped.pop(full, None)
            for entry in map(as_dict, as_list(reply.get("vendors"))):
                full = entry.get("full")
                if isinstance(full, str) and full in failed_set:
                    grouped[full].append(entry)
            return {"vendors": [entry for name in unique for entry in grouped.get(name, ())]}

        return text, merge

    try:
        answer, _ = ask_with_reask(
            service,
            prompt,
            check,
            stage="货代简称",
            unit="batch",
            timeout=timeout,
            records=records,
            max_reasks=MAX_REASKS,
            max_attempts=3,
            repair=repair,
            response_fields=("vendors",),
        )
    except StageFailure:
        return {}, unique
    grouped = _group_entries(unique_set, answer)
    shorts: dict[str, str] = {}
    failed: list[str] = []
    for full in unique:
        entries = grouped.get(full, [])
        if len(entries) == 1 and is_contiguous_vendor_short(full, entries[0].get("short")):
            shorts[full] = entries[0]["short"].strip()
        else:
            failed.append(full)
    return shorts, failed


def attach_vendor_shorts(service, bills):
    """为即将输出请款单的原单写入新字段 vendor_filename_short，绝不修改 vendor_short。"""
    records = []
    shorts, failed = resolve_vendor_shorts(
        service,
        [bill.get("vendor_short") for bill in bills],
        records=records,
    )
    failed_set = set(failed)
    for bill in bills:
        full = bill.get("vendor_short")
        if present(full) and full in shorts:
            bill["vendor_filename_short"] = shorts[full]
        else:
            bill["vendor_filename_short"] = None
            if present(full) and full in failed_set:
                bill.setdefault("bill_notices", []).append(notice(
                    "一般", "请款单文件名用了货代全称",
                    f"出账单位「{full}」没能确定简称，请款单文件名用了全称。",
                    action="需要缩短的，保存后改文件名。",
                ))
    return records
