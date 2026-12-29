# Source: monthly_trucking_fee_audit@adf043d8
"""按原单及币种生成独立报关费内部请款单。"""

from __future__ import annotations

import math
import re
import unicodedata
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal
from io import BytesIO

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from . import notices

NAME_LIMIT = 120
MONEY = "#,##0.00"
DATE = "yyyy-mm-dd"


def distinct(values):
    return list(dict.fromkeys(v for v in values if v is not None and v != ""))


def as_day(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    try:
        return date.fromisoformat(str(value)[:10])
    except ValueError:
        return None


def load_days(rows):
    return sorted(
        {
            d
            for row in rows
            for value in [row.get("load_date"), *(row.get("load_dates") or [])]
            if (d := as_day(value))
        }
    )


def period_months(bill):
    period = str(bill.get("period_month") or bill.get("period") or "")
    return [
        f"{year}{int(month):02d}"
        for year, month in re.findall(r"(?<!\d)(\d{4})\s*[年./-]?\s*(0?[1-9]|1[0-2])(?!\d)", period)
    ]


def month_range(months):
    months = sorted(set(months))
    if not months:
        return "年月未明"
    return months[0] if len(months) == 1 else f"{months[0]}-{months[-1]}"


def total(values):
    amounts = [Decimal(str(v)) for v in values if v is not None and v != ""]
    return sum(amounts, Decimal(0)) if amounts else None


def complete_total(values):
    """请款额和支付金额只在每一笔金额均确定时汇总。"""
    amounts = list(values)
    return None if any(v is None or v == "" for v in amounts) else total(amounts)


def claim_total(rows):
    return complete_total(request_amount(row) for row in rows)


def request_amount(row):
    return row.get("request_amount", row.get("amount"))


def groups(candidate):
    for bill in candidate["bills"]:
        by_currency = defaultdict(list)
        for row in bill["rows"]:
            by_currency[row["currency"]].append(row)
        for currency, rows in by_currency.items():
            yield bill, currency, rows


def put(ws, r, c, value=None, fmt=None):
    cell = ws.cell(r, c)
    if isinstance(value, Decimal):
        value = float(value)
    cell.value = value
    if isinstance(value, str):
        cell.data_type = "s"  # 编号、备注保留原文，包括开头的等号
    if fmt:
        cell.number_format = fmt
    return cell


def save_book(wb):
    buffer = BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def _clean(text):
    return re.sub(r'[\\/:*?"<>|\x00-\x1f]', "-", unicodedata.normalize("NFC", str(text))).strip()


def _name(bill, currency, rows, used):
    full = [distinct(_clean(row.get(k) or "") for row in rows) for k in ("invoice", "order", "container")]
    missing = ["无Invoice", "无PI号", ""]
    segments = [
        ("、".join(vals) if len(vals) <= 3 else f"{vals[0]}等{len(vals)}个") if vals else missing[i]
        for i, vals in enumerate(full)
    ]
    vendor = _clean(bill.get("filename_supplier") or bill.get("supplier") or "")
    payer = _clean(bill["payer"])
    months = month_range(d.strftime("%y%m") for d in load_days(rows))
    amount = claim_total(rows)
    amount_part = (f"{amount:.2f}" if amount is not None else "金额未明") + _clean(currency)
    suffix_number = 1

    def assemble():
        left = "｜".join(x for x in ("独立报关费", months, vendor, *segments) if x)
        counter = "" if suffix_number == 1 else f"_{suffix_number}"
        return f"{left}--{payer}｜{amount_part}{counter}.xlsx"

    clipped = False
    while True:
        if len(assemble()) > NAME_LIMIT:
            for i, vals in enumerate(full):
                if len(vals) > 1:
                    segments[i] = f"{vals[0]}等{len(vals)}个"
            for i in (2, 1, 0):
                over = len(assemble()) - NAME_LIMIT
                if over <= 0:
                    break
                if segments[i] and full[i]:
                    segments[i] = segments[i][: max(0, len(segments[i]) - over - 1)] + "…"
                    clipped = True
            # 极长公司简称可能已经单独超出剩余字符数。保留金额、币种及重名序号。
            for key in ("vendor", "payer"):
                over = len(assemble()) - NAME_LIMIT
                if over <= 0:
                    break
                if key == "vendor" and len(vendor) > 1:
                    vendor = vendor[: max(0, len(vendor) - over - 1)] + "…"
                    clipped = True
                elif key == "payer" and len(payer) > 1:
                    payer = payer[: max(0, len(payer) - over - 1)] + "…"
                    clipped = True
        name = assemble()
        if name.casefold() not in used:
            used.add(name.casefold())
            break
        suffix_number += 1

    absent = [] if full[1] else ["PI号"]
    if months == "年月未明":
        absent.append("装柜年月")
    if absent:
        notices.add(rows[0], "一般", "请款单文件名", "请款单文件名缺" + "、".join(absent) + "。", "请核对原单及对应出货记录。")
    if clipped:
        notices.add(rows[0], "一般", "请款单文件名", "请款单文件名超过 120 字符，已截断。", "完整编号见费用构成。")
    return name


def set_print_footer(ws):
    ws.oddFooter.center.text = "第 &P / &N 页"
    ws.oddFooter.center.font = "Microsoft YaHei,Regular"
    ws.oddFooter.center.size = 9
    ws.page_margins.footer = 0.25


def _render(bill, currency, rows, detail_name):
    wb = Workbook()
    ws = wb.active
    ws.title = "内部请款单"
    ws.sheet_view.showGridLines = False
    projects = distinct(f["name"] for row in rows for f in row.get("fees", []) if f.get("amount") is not None)
    fee_end = 6 + len(projects)
    end = max(8, fee_end)
    widths = [21, 21, 15, 30, 13, 22] + [14] * (end - 6)
    for c, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(c)].width = width

    def line(r, values, style="data", formats=()):
        colors = {
            "label": "EAF1F3",
            "head": "EAF1F3",
            "total": "F2F7F8",
            "alternate": "F7FAFB",
            "alert": "FCE8D5",
        }
        height = 23
        for c in range(1, end + 1):
            v = values.get(c)
            cell = put(ws, r, c, v, dict(formats).get(c))
            bold = style in {"title", "section", "head", "total"}
            cell.font = Font(
                name="Noto Sans CJK SC",
                size=16 if style == "title" else 11 if style == "section" else 10,
                bold=bold,
                color="23506A" if bold else "1D3546",
            )
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if style in colors:
                cell.fill = PatternFill("solid", fgColor=colors[style])
            if style in ("title", "section"):
                cell.border = Border(bottom=Side(style="thin", color="93ACB8"))
            if v is not None:
                # 整行提示及标题横跨全页。
                size = sum(widths) if style in {"alert", "section", "title", "note"} else widths[c - 1]
                lengths = [sum(2 if ord(ch) > 255 else 1 for ch in part) for part in str(v).split("\n")]
                height = max(height, 8 + 15 * sum(max(1, math.ceil(n / max(5, size - 2))) for n in lengths))
        ws.row_dimensions[r].height = min(390, height)

    def wide(r, message, style):
        line(r, {1: message}, style)
        ws.merge_cells(start_row=r, end_row=r, start_column=1, end_column=end)

    def info_labels(row, columns):
        for col in columns:
            cell = ws.cell(row, col)
            cell.font = Font(name="Noto Sans CJK SC", size=10, bold=True, color="23506A")
            cell.fill = PatternFill("solid", fgColor="EAF1F3")

    amount = claim_total(rows)
    supplier = bill.get("supplier") or ""
    wide(1, "独立报关费内部请款单", "title")
    line(
        2,
        {
            1: "付款主体",
            2: bill.get("payer_full") or bill["payer"],
            5: "币种",
            6: currency,
            end - 1: "申请总额",
            end: amount,
        },
        formats=[(end, MONEY)],
    )
    ws.merge_cells("B2:D2")
    info_labels(2, (1, 5, end - 1))
    line(
        3,
        {
            1: "账期",
            2: bill.get("period") or "原单未列",
            3: "供应商",
            4: supplier,
            5: "申请人",
            end - 1: "申请日期",
        },
    )
    info_labels(3, (1, 3, 5, end - 1))
    for r, label, value in (
        (4, "请款事项", f"支付{supplier}原单所列的独立报关费用。"),
        (
            5,
            "关联明细",
            f"{detail_name} · {bill['payer']}／{supplier}（{bill['source_name']}，{currency}，{len(rows)}行）",
        ),
    ):
        line(r, {1: label, 2: value})
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=end)
        ws.row_dimensions[r].height = max(25, 18 * math.ceil(len(value) * 1.65 / max(1, sum(widths[1:]))))
        info_labels(r, (1,))
    wide(6, "费用构成", "section")
    headers = ["销售 Invoice", "柜号", "装柜日期", "对应订单号", "原序号", *projects, "本行请款金额"]
    line(7, dict(enumerate(headers, 1)), "head")
    sums = [[] for _ in projects]
    for r, row in enumerate(rows, 8):
        amounts = []
        for i, name in enumerate(projects):
            amount_i = total(f.get("amount") for f in row.get("fees", []) if f["name"] == name)
            sums[i].append(amount_i)
            amounts.append(amount_i)
        vals = [
            row.get("invoice"),
            row.get("container"),
            as_day(row.get("load_date")),
            row.get("order"),
            str(row["seq"]) if row.get("seq") is not None else None,
            *amounts,
            request_amount(row),
        ]
        line(
            r,
            dict(enumerate(vals, 1)),
            "alternate" if r % 2 else "data",
            [(3, DATE), *((c, MONEY) for c in range(6, fee_end + 1))],
        )
    r = 8 + len(rows)
    line(
        r,
        {1: "费用合计", **{i: total(v) for i, v in enumerate(sums, 6)}, fee_end: amount},
        "total",
        [(c, MONEY) for c in range(6, fee_end + 1)],
    )
    r += 1
    wide(r, "核对提示", "section")
    notes = notices.group(notices.entries(bill, rows, currency))
    if notes:
        for n in notes:
            r += 1
            wide(r, notices.text(n), "alert")
    else:
        r += 1
        matches = distinct(str(m["number"]) for row in rows for m in row.get("shipment_rows", []))
        suffix = "，出货行 " + "、".join(matches) if matches else ""
        wide(r, f"出货记录核对一致。原单 {len(rows)} 行已对应{suffix}。", "note")
    r += 1
    wide(r, "付款清单", "section")
    r += 1
    line(
        r,
        {1: "收款方", 2: "账户户名", 4: "开户行", 6: "收款账号", end - 1: "对应费用", end: "支付金额"},
        "head",
    )
    for start, stop in ((2, 3), (4, 5)):
        ws.merge_cells(start_row=r, start_column=start, end_row=r, end_column=stop)
    payments = defaultdict(list)
    for row in rows:
        account = row.get("account") or {}
        details = tuple(str(account.get(k) or "") for k in ("title", "bank", "number"))
        key = details if all(details) and account.get("confirmed", True) else ("", "", "")
        payments[key].append(row)
    payment_amounts = []
    for (title, bank, number), group in payments.items():
        payee = "、".join(distinct((row.get("account") or {}).get("payee") for row in group))
        payment_amount = claim_total(group)
        payment_amounts.append(payment_amount)
        r += 1
        names = distinct(f.get("name") for row in group for f in row.get("fees", []))
        line(
            r,
            {
                1: payee if number and title else "账户待核实",
                2: title if number else None,
                4: bank if number and title else None,
                6: number if title else None,
                end - 1: "、".join(names),
                end: payment_amount,
            },
            formats=[(6, "@"), (end, MONEY)],
        )
        for start, stop in ((2, 3), (4, 5)):
            ws.merge_cells(start_row=r, start_column=start, end_row=r, end_column=stop)
    r += 1
    line(r, {1: "支付合计", end: complete_total(payment_amounts)}, "total", [(end, MONEY)])
    ws.print_area = f"A1:{get_column_letter(end)}{r}"
    ws.print_title_rows = "1:2"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.5
    ws.page_margins.top = ws.page_margins.bottom = 0.6
    ws.print_options.horizontalCentered = True
    set_print_footer(ws)
    return save_book(wb)


def render_request_forms(candidate, detail_name):
    result, used = [], set()
    for bill, currency, rows in groups(candidate):
        filename = _name(bill, currency, rows, used)
        result.append((filename, _render(bill, currency, rows, detail_name)))
    return result
