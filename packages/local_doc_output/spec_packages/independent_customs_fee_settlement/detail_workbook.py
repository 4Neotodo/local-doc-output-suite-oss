# Source: monthly_trucking_fee_audit@adf043d8
"""把已通过分单门禁的收费行渲染为两页明细。"""

from __future__ import annotations

from collections import defaultdict
from datetime import date
from decimal import Decimal
from math import ceil

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as letter
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.pagebreak import Break

from .notices import entries, group, where
from .recognition import format_ref, format_shipment_row_label
from .request_forms import (
    DATE,
    MONEY,
    as_day,
    distinct,
    groups,
    load_days,
    month_range,
    period_months,
    put,
    claim_total,
    request_amount,
    save_book,
    set_print_footer,
    total,
)


PART1 = [
    "发票号（销售 Invoice）",
    "提示级别",
    "提示",
    "供应商",
    "原单金额",
    "装柜日期",
    "报关费",
    "税点／税额",
    "港杂费",
    "其他费用金额",
    "币种",
    "账期",
    "订单号",
    "柜号",
    "原单日期",
    "出口地／申报地",
    "目的国",
    "品名",
    "原单序号",
    "备注",
    "其他信息",
]
PART3 = [
    "付款抬头",
    "出货记录对应抬头",
    "本批同票所见抬头",
    "本行请款金额",
    "收款方",
    "账户户名",
    "开户行",
    "收款账号",
    "对应费用",
]
KINDS = ("customs", "tax", "port", "other")


def detail_filename(candidate):
    months = []
    for bill in candidate["bills"]:
        months.extend(period_months(bill) or [d.strftime("%Y%m") for d in load_days(bill["rows"])])
    return f"独立报关费 明细 账期{month_range(months)}.xlsx"


def _sum_kind(rows, kind):
    return total(fee.get("amount") for row in rows for fee in row.get("fees", []) if fee["kind"] == kind)


def _dates(days):
    days = sorted(set(d for d in days if d))
    if not days:
        return ""
    if len(days) == 1:
        return days[0]
    return f"{days[0].isoformat()} 至 {days[-1].isoformat()}"


def _text(val):
    if val is None:
        return ""
    if isinstance(val, (tuple, list)):
        return "、".join(str(v) for v in val if v is not None)
    return str(val)


def _style(cell, *, fg="243746", bg=None, bold=False, size=10):
    cell.font = Font(name="Microsoft YaHei", size=size, bold=bold, color=fg)
    cell.alignment = Alignment(wrap_text=True, vertical="center")
    if bg:
        cell.fill = PatternFill("solid", fgColor=bg)


def _band(ws, row, first, last, text, dark=True):
    if first > last:
        return
    if first < last:
        ws.merge_cells(start_row=row, start_column=first, end_row=row, end_column=last)
    cell = put(ws, row, first, text)
    _style(
        cell,
        fg="FFFFFF" if dark else "243746",
        bg="18384F" if dark else "DEE9F1",
        bold=True,
        size=14 if row == 1 else 11,
    )
    ws.row_dimensions[row].height = 30 if row == 1 else 25


def _row(ws, number, values, *, heading=False, formats=None, widths=None, backgrounds=None):
    height = 24
    for col, value in enumerate(values, 1):
        fmt = (formats or {}).get(col, DATE if isinstance(value, date) else None)
        cell = put(ws, number, col, value, fmt)
        bg = (backgrounds or {}).get(col, "DEE9F1") if heading else "FFFFFF"
        _style(cell, bold=heading, bg=bg)
        if widths and value is not None and not isinstance(value, (int, float, Decimal, date)):
            chunks = [sum(2 if ord(ch) > 255 else 1 for ch in s) for s in str(value).split("\n")]
            height = max(height, 8 + 15 * sum(max(1, ceil(u / max(5, widths[col - 1] - 1))) for u in chunks))
    ws.row_dimensions[number].height = min(390, height)


def _jump(ws, row, column, anchor):
    cell = put(ws, row, column, "查看明细")
    cell.hyperlink = Hyperlink(ref=cell.coordinate, location=f"'费用核对明细'!A{anchor}", display="查看明细")
    cell.font = Font(name="Microsoft YaHei", size=10, color="17648A", underline="single")


def _ship_values(row, count):
    matches = row.get("shipment_rows", [])
    for i in range(count):
        values = [m["values"][i] if i < len(m["values"]) else None for m in matches]
        if len(matches) == 1:
            yield values[0]
        elif matches:
            yield "\n".join(
                f"可能对应（{format_shipment_row_label(m)}）：{_text(v)}" for m, v in zip(matches, values)
            )
        else:
            yield None


def _build_detail(ws, candidate):
    columns = candidate["columns"]
    p2 = len(PART1) + 1
    p3 = p2 + len(columns)
    end = p3 + len(PART3) - 1
    widths = [22, 9, 38, 12, 14, 13, 12, 12, 12, 14, 8, 16, 26, 18, 14, 16, 12, 14, 12, 28, 48]
    widths += [18] * len(columns) + [14, 20, 20, 15, 14, 30, 30, 24, 24]
    for c, width in enumerate(widths, 1):
        ws.column_dimensions[letter(c)].width = width
    for r, labels in (
        (1, ("本批次报关费核对明细表", "出货业务核验", "付款关系")),
        (5, ("第一部分｜账单与核对", "第二部分｜对应出货记录全部字段", "第三部分｜付款信息")),
    ):
        for a, b, title in zip((1, p2, p3), (p2 - 1, p3 - 1, end), labels):
            _band(ws, r, a, b, title)
    _band(ws, 2, 1, p2 - 1, "每行对应原单的一笔收费。原单位置及选行理由见“其他信息”。", False)
    _band(ws, 2, p2, p3 - 1, "展开可查看出货记录原栏目；几行可能对应时逐行列出。", False)
    _band(ws, 2, p3, end, "银行户名、开户行与账号按原单显示。", False)
    _row(ws, 3, ["原单收费行", sum(len(b["rows"]) for b in candidate["bills"])])
    _row(
        ws,
        6,
        [*PART1, *["出货记录｜" + str(c) for c in columns], *PART3],
        heading=True,
        widths=widths,
        backgrounds={**dict.fromkeys(range(p2, p3), "DDEEF0"), **dict.fromkeys(range(p3, end + 1), "E9E4F1")},
    )
    anchors = {}
    idx = 7
    for bill in candidate["bills"]:
        for pos, row in enumerate(bill["rows"]):
            notes = sorted(entries(bill if pos == 0 else {}, [row], row["currency"]), key=lambda n: n["level"] != "重要")
            levels = distinct(n["level"] for n in notes)
            other_text = _text(row.get("other"))
            extra = [
                f"来源：{format_ref(row.get('source_ref'), source_name=bill['source_name'])}",
                row.get("link_reason"),
                f"原单其他内容：{other_text}" if other_text else "",
            ]
            if row.get("invoice_date"):
                extra.append(f"开票日期：{_text(row['invoice_date'])}（原单日期，不用于出货对应）")
            extra.extend(
                f"其他费用｜{fee['name']}：{_text(fee.get('amount'))}"
                for fee in row.get("fees", [])
                if fee["kind"] == "other"
            )
            raw = list(_ship_values(row, len(columns)))
            shipment_refs = distinct(
                format_ref(m.get("ref"), shipment=True) for m in row.get("shipment_rows", []) if m.get("ref")
            )
            if shipment_refs:
                extra.append("、".join(shipment_refs))
            acct = row.get("account") or {}
            vals = [
                row.get("invoice"),
                "、".join(levels),
                "\n".join(n["fact"] for n in notes),
                bill.get("supplier"),
                row.get("amount"),
                as_day(row.get("load_date")),
                *[_sum_kind([row], k) for k in KINDS],
                row["currency"],
                bill.get("period"),
                _text(row.get("order")),
                _text(row.get("container")),
                as_day(row.get("business_date") or row.get("invoice_date")),
                row.get("origin"),
                row.get("destination"),
                row.get("goods"),
                _text(row.get("seq")),
                _text(row.get("remarks")),
                "\n".join(_text(v) for v in extra if v),
                *raw,
                bill["payer"],
                _text(row.get("expected_payers")),
                _text(row.get("seen_payers")),
                request_amount(row),
                acct.get("payee"),
                acct.get("title"),
                acct.get("bank"),
                _text(acct.get("number")),
                "、".join(distinct(f["name"] for f in row.get("fees", []))),
            ]
            formats = dict.fromkeys([5, 7, 8, 9, 10, p3 + 3], MONEY)
            formats.update(dict.fromkeys([1, 13, 14, 19, p3 + 7], "@"))
            _row(ws, idx, vals, widths=widths, formats=formats)
            anchors[(bill["file_id"], row["row_id"])] = idx
            idx += 1
    ws.freeze_panes = "G7"
    ws.auto_filter.ref = f"A6:{letter(end)}{max(6, idx - 1)}"
    if columns:
        ws.column_dimensions.group(letter(p2), letter(p3 - 1), outline_level=1, hidden=True)
        ws.column_dimensions[letter(p3)].collapsed = True
    return anchors


def _build_overview(ws, candidate, anchors):
    widths = [21, 32, 13, 26, 13, 14, 14, 14, 15, 14, 67, 17]
    for i, width in enumerate(widths, 1):
        ws.column_dimensions[letter(i)].width = width
    all_groups = list(groups(candidate))
    invoice_groups = defaultdict(list)
    currency_rows = defaultdict(list)
    items = []
    records = []
    missing = 0
    for bill, currency, rows in all_groups:
        currency_rows[currency].extend(rows)
        for row in rows:
            invoice = row.get("invoice")
            if invoice:
                key = (bill["payer"], bill.get("supplier"), currency, invoice, "")
            else:
                missing += 1
                key = (None, None, currency, None, where(row))
            invoice_groups[key].append((bill, row))
        local = list(entries(bill, rows, currency))
        items.extend(local)
        records.append((bill, currency, rows, group(local)))
    notices = group(items)
    _band(ws, 1, 1, 12, "独立报关费｜本批次概览")
    _band(
        ws,
        2,
        1,
        12,
        f"原单 {len(candidate['bills']) + len(candidate.get('blocked', []))} 份　已输出请款单 {len(records)} 张",
        False,
    )
    levels = [n["level"] for n in notices]
    count = len({k[3] for k in invoice_groups if k[3]})
    for lo, hi, text in (
        (1, 6, "本批请款 · 按币种"),
        (7, 9, "本批销售 Invoice（去重）"),
        (10, 12, "提示 · 重要 / 一般"),
    ):
        _band(ws, 4, lo, hi, text, False)
    for lo, hi, value in (
        (
            1,
            6,
            "　".join(
                f"{c} {v:,.2f}" if (v := claim_total(rows)) is not None else f"{c} 金额待核对"
                for c, rows in currency_rows.items()
            ),
        ),
        (7, 9, f"{count}（未填 {missing} 笔）" if missing else count),
        (10, 12, f"重要 {levels.count('重要')} / 一般 {levels.count('一般')}"),
    ):
        _band(ws, 5, lo, hi, value, False)
        ws.cell(5, lo).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    _band(ws, 8, 1, 12, "01  请款单汇总")
    _row(
        ws,
        9,
        [
            "付款抬头",
            "供应商 / 收款方",
            "币种",
            "账期 / 装柜日期范围",
            "行数",
            "提示",
            "报关费",
            "税点／税额",
            "港杂费",
            "其他费用",
            "提示内容",
            "请款小计",
        ],
        heading=True,
        widths=widths,
    )
    i = 10
    for bill, currency, rows, notes in records:
        payees = distinct((r.get("account") or {}).get("payee") for r in rows)
        dates = _dates(load_days(rows))
        _row(
            ws,
            i,
            [
                bill["payer"],
                " / ".join(distinct([bill.get("supplier"), *payees])),
                currency,
                "\n".join(str(v) for v in (bill.get("period"), dates) if v),
                len(rows),
                "、".join(distinct(n["level"] for n in notes)),
                *[_sum_kind(rows, k) for k in KINDS],
                "\n".join(n["category"] for n in notes) or "出货记录核对一致",
                claim_total(rows),
            ],
            widths=widths,
            formats=dict.fromkeys([7, 8, 9, 10, 12], MONEY),
        )
        i += 1
    for currency, rows in currency_rows.items():
        _row(
            ws,
            i,
            [
                currency + "合计",
                None,
                currency,
                None,
                len(rows),
                None,
                *[_sum_kind(rows, k) for k in KINDS],
                None,
                claim_total(rows),
            ],
            formats=dict.fromkeys([7, 8, 9, 10, 12], MONEY),
        )
        i += 1
    i += 2
    _band(ws, i, 1, 12, "02  问题归类")
    i += 1
    notice_widths = widths.copy()
    notice_widths[2] = sum(widths[2:10])

    def notice_row(level, category, affected, action, *, heading=False):
        _row(ws, i, [level, category, affected, *([None] * 7), action, "查看明细" if heading else None],
             heading=heading, widths=notice_widths)
        ws.merge_cells(start_row=i, start_column=3, end_row=i, end_column=10)

    notice_row("级别", "问题", "涉及哪些单子", "怎么办", heading=True)
    i += 1
    for blocked in candidate.get("blocked", []):
        notice_row("未输出", "原单没有输出", f"{blocked['source_name']}：{blocked['reason']}", blocked.get("action"))
        i += 1
    for note in notices:
        notice_row(note["level"], note["category"], note["message"], note["action"])
        row = note["row"]
        _jump(ws, i, 12, anchors[(row["file_id"], row["row_id"])])
        i += 1
    if not candidate.get("blocked") and not notices:
        _band(ws, i, 1, 12, "出货记录核对一致。", False)
        i += 1
    i += 1
    invoice_section = i
    _band(ws, i, 1, 12, "03  发票清单")
    i += 1
    _row(
        ws,
        i,
        [
            "发票号",
            "销售单号（原订单号）",
            "付款抬头",
            "原单日期",
            "供应商",
            "行数",
            "出货装柜日期",
            "币种",
            "请款金额",
            "提示",
            "提示内容",
            "查看明细",
        ],
        heading=True,
    )
    for (payer, vendor, currency, invoice, location), items in invoice_groups.items():
        i += 1
        rows = [row for _, row in items]
        if not invoice:
            payer = "、".join(distinct(b["payer"] for b, _ in items))
            vendor = "、".join(distinct(b.get("supplier") for b, _ in items))
            invoice = "未填｜" + location.replace("柜号 ", "柜号", 1).replace("订单号 ", "订单号", 1)
        notes = group(n for bill, row in items for n in entries(bill, [row], currency))
        _row(
            ws,
            i,
            [
                invoice,
                "、".join(distinct(_text(r.get("order")) for r in rows)),
                payer,
                _dates(as_day(r.get("business_date") or r.get("invoice_date")) for r in rows),
                vendor,
                len(rows),
                _dates(load_days(rows)),
                currency,
                claim_total(rows),
                "、".join(distinct(n["level"] for n in notes)),
                "\n".join(n["category"] for n in notes),
            ],
            widths=widths,
            formats={9: MONEY},
        )
        bill, row = items[0]
        _jump(ws, i, 12, anchors[(bill["file_id"], row["row_id"])])
    # 长概览中让发票清单标题与首条数据同页；短批次仍按一页排。
    page_height = (297 / 25.4 - 0.8) * 72  # 横向 A3 减上下页边距，单位为磅。
    if sum(ws.row_dimensions[row].height or 15 for row in range(1, ws.max_row + 1)) > page_height:
        ws.row_breaks.append(Break(id=invoice_section - 1))
    ws.print_title_rows = "1:2"
    ws.freeze_panes = "A3"


def render_detail_workbook(candidate):
    wb = Workbook()
    overview = wb.active
    overview.title = "本批次概览"
    detail = wb.create_sheet("费用核对明细")
    for sheet in wb:
        sheet.sheet_view.showGridLines = False
    anchors = _build_detail(detail, candidate)
    _build_overview(overview, candidate, anchors)
    for sheet, across in ((overview, 1), (detail, 3)):
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
        sheet.page_setup.orientation = "landscape"
        sheet.page_setup.paperSize = sheet.PAPERSIZE_A3
        sheet.page_setup.fitToWidth, sheet.page_setup.fitToHeight = across, 0
        sheet.page_margins.left = sheet.page_margins.right = 0.3
        sheet.page_margins.top = sheet.page_margins.bottom = 0.4
        sheet.print_area = sheet.dimensions
        set_print_footer(sheet)
    detail.print_title_cols = "A:B"
    detail.print_title_rows = "5:6"
    detail.print_options.headings = True
    return save_book(wb)
