"""工作页和处理说明里的提示合并（人类规格 §7）：同一份明细、同一个原因的行合成一条。

大表“说明”页仍逐行列出，合并只影响显示，不改汇总记录里逐行留存的提示。"""
from __future__ import annotations

from dataclasses import replace

from .models import NOTICE_LEVEL_IMPORTANT, SummaryNotice, display_rel_path, nfc_text

_NO_INVOICE = "NO_INVOICE_ROW"
_ADD_INVOICE = "要计入 C 表的，请在归档目录里的明细补上发票号，再重新汇总。"


def rows_text(numbers) -> str:
    """[27, 37, 38, 39] → “第 27、37–39 行”。"""
    spans: list[list[int]] = []
    for number in sorted(set(numbers)):
        if spans and number == spans[-1][1] + 1:
            spans[-1][1] = number
        else:
            spans.append([number, number])
    return "第 " + "、".join(str(a) if a == b else f"{a}–{b}" for a, b in spans) + " 行"


def _file_sheet(notice: SummaryNotice) -> str:
    name = display_rel_path(notice.source_file).replace("\\", "/").rsplit("/", 1)[-1]
    return f"《{name}》" + (f"“{notice.sheet_name}”" if notice.sheet_name else "")


def _place(notice: SummaryNotice) -> tuple[str, str]:
    return notice.source_file, notice.sheet_name


def _reason(notice: SummaryNotice) -> str:
    """去掉行首的“票号 费用说明：”和已单列的处理办法，只留原因。"""
    reason = nfc_text(notice.message).partition("：")[2].strip()
    action = nfc_text(notice.action).strip()
    return reason.replace(action, "").strip() if action else reason


def merge_for_page(notices) -> list[tuple[SummaryNotice, tuple[SummaryNotice, ...]]]:
    """返回（要显示的提示，它包含的逐行提示）。"""
    no_invoice: dict[tuple[str, str], set[int]] = {}
    pending: dict[tuple[str, str], set[int]] = {}
    for item in notices:
        if item.row_number and item.source_file:
            if item.code == _NO_INVOICE:
                no_invoice.setdefault(_place(item), set()).add(item.row_number)
            elif item.level == NOTICE_LEVEL_IMPORTANT and item.code.endswith("PENDING_ROW"):
                pending.setdefault(_place(item), set()).add(item.row_number)

    groups: dict[tuple, list[SummaryNotice]] = {}
    for index, item in enumerate(notices):
        if not (item.row_number and item.source_file):
            groups[("单条", index)] = [item]
            continue
        if item.code != _NO_INVOICE and item.code.endswith("PENDING_ROW") \
                and item.row_number in no_invoice.get(_place(item), ()):
            continue  # 没有发票号的行补了金额也进不了 C 表，缺金额并入“没有发票号”那条
        reason = "" if item.code == _NO_INVOICE else _reason(item)
        key = (item.level, item.code, item.title, item.action, *_place(item), reason)
        groups.setdefault(key, []).append(item)

    result = []
    for key, items in groups.items():
        first = items[0]
        if first.code == _NO_INVOICE and key[0] != "单条":
            rows = no_invoice[_place(first)]
            message = f"{_file_sheet(first)}有 {len(rows)} 行没有发票号（{rows_text(rows)}），只留在累计明细，不进 C 表。"
            lacking = rows & pending.get(_place(first), set())
            if lacking:
                message += f"其中 {len(lacking)} 行还缺金额（{rows_text(lacking)}），只补金额仍不会进 C 表。"
            first = replace(first, title="有行没有发票号", message=message, action=_ADD_INVOICE)
        elif key[0] != "单条":
            where = _file_sheet(first) + rows_text(n.row_number for n in items)
            message = key[-1] if len(items) > 1 and key[-1] else first.message
            first = replace(first, message=f"{where}：{message}")
        result.append((first, tuple(items)))
    return result
