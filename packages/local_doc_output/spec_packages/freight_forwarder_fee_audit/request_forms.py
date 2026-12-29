"""请款单源自月结拖车 v14；行高 _est_height 源自同提交的 detail_workbook.py。
对应通用模块
"""
from __future__ import annotations

import re
from copy import copy
from dataclasses import dataclass
from datetime import date
from decimal import Decimal
from io import BytesIO
from pathlib import Path

import openpyxl
from openpyxl.utils.cell import column_index_from_string, quote_sheetname
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.pagebreak import Break

from .candidate import account_currency_label
from .notices import full_text, merge

TEMPLATE_PATH = Path(__file__).with_name("templates") / "内部请款单_模板.xlsx"
NAME_LIMIT = 120
_SEP = "｜"
_ILLEGAL = re.compile(r'[\\/:*?"<>|\x00-\x1f]')
_TRAILING_SEP = re.compile(r"[\s｜]+$")
_MONEY = "#,##0.00"
_PENDING = "付款抬头待定"
_ACCOUNT_PENDING = "收款账户待确认"

_MONTH = re.compile(r"(?<!\d)(\d{4})(?:年|[./-]|\s)?(0?[1-9]|1[0-2])(?=月|[./-]|日|\D|$|\d{2}(?!\d))")

def month_range(texts):
    months = sorted({f"{year}{int(month):02d}" for text in texts
                     for year, month in _MONTH.findall(str(text or ""))})
    if months:
        return months[0] if months[0] == months[-1] else f"{months[0]}-{months[-1]}"
    return None


def _short_month_range(texts):
    months = sorted({f"{year}{int(month):02d}" for text in texts
                     for year, month in _MONTH.findall(str(text or ""))})
    if months:
        first, last = months[0][2:], months[-1][2:]
        return first if first == last else f"{first}-{last}"
    return None


def amount_text(total, currency):
    return f"{total:.2f}{currency}"


def _clean(text):
    return _ILLEGAL.sub("-", str(text)).strip()


_MAX_PRINT_ROW_HEIGHT = 400.0
_FULL_TEXT = "全文见单元格"


def _est_height(values, widths, floor=30.0):
    lines = 1
    for v, w in zip(values, widths):
        if v is None or isinstance(v, (int, float, date)):
            continue
        n = 0
        for part in str(v).split("\n"):
            units = sum(2 if ord(ch) > 255 else 1 for ch in part)
            n += max(1, -(-units // max(int(w) - 3, 1)))
        lines = max(lines, n)
    return min(max(lines * 15 + 14, floor), _MAX_PRINT_ROW_HEIGHT)


def _printable_values(values, widths):
    return [
        _FULL_TEXT if isinstance(value, str) and _est_height([value], [width]) == _MAX_PRINT_ROW_HEIGHT else value
        for value, width in zip(values, widths)
    ]


def _set_print_cell(cell, value, printed, print_columns):
    if printed != value:
        # 正文单元格位于同一行的打印范围外，点打印栏内标记即可跳转。
        ws = cell.parent
        full = ws.cell(cell.row, print_columns + cell.column, value)
        full.data_type = "s"
        ws.column_dimensions[full.column_letter].width = 90
        cell.hyperlink = Hyperlink(ref=cell.coordinate, location=f"{quote_sheetname(ws.title)}!{full.coordinate}")
    cell.value = printed
    if isinstance(printed, str):
        cell.data_type = "s"


def _template_widths(ws, print_columns):
    default_width = ws.sheet_format.defaultColWidth or ws.sheet_format.baseColWidth
    widths = [default_width] * print_columns
    for dimension in ws.column_dimensions.values():
        first = dimension.min or column_index_from_string(dimension.index)
        last = min(dimension.max or first, print_columns)
        for column in range(first, last + 1):
            widths[column - 1] = dimension.width
    return widths

class _Sheet:
    """按模板样式排列横表。按累计行高放置续页表头，付款始终占一个 Excel 行。"""

    def __init__(self, ws):
        self.ws = ws
        self.widths = _template_widths(ws, 24)
        self.styles = {k: copy(ws[ref]._style) for k, ref in
                       {"section":"A10","head":"A11","data":"A12","total":"A13"}.items()}
        for area in list(ws.merged_cells.ranges):
            if area.min_row >= 10:
                ws.unmerge_cells(str(area))
        ws.delete_rows(10, ws.max_row)
        self.row = 10
        self.used = sum(ws.row_dimensions[r].height or 15 for r in range(1, self.row))
        page_width = (11.69 - ws.page_margins.left - ws.page_margins.right) * 72
        content_width = sum(width * 7 + 5 for width in self.widths) * 0.75
        scale = min(1, page_width / content_width)
        self.capacity = (8.27 - ws.page_margins.top - ws.page_margins.bottom) * 72 / scale * 0.95
        self.repeated = sum(ws.row_dimensions[r].height or 15 for r in range(1, 4))
        self.header = None

    def _widths(self, spans):
        start = 0
        widths = []
        for span in spans:
            widths.append(sum(self.widths[start:start + span]))
            start += span
        return widths

    def height(self, values, spans):
        widths = self._widths(spans)
        return _est_height(_printable_values(values, widths), widths)

    def page(self):
        self.ws.row_breaks.append(Break(id=self.row - 1))
        self.used = self.repeated

    def write(self, values, spans, role="data", numbers=(), text_cols=(), new_page=True):
        widths = self._widths(spans)
        printed_values = _printable_values(values, widths)
        h = _est_height(printed_values, widths)
        if new_page and self.used + h > self.capacity:
            self.page()
            if self.header:
                self.write(*self.header, role="head", new_page=False)
        c = 1
        for i, (value, printed, span) in enumerate(zip(values, printed_values, spans)):
            x = self.ws.cell(self.row, c)
            if span > 1:
                self.ws.merge_cells(start_row=self.row,end_row=self.row,start_column=c,end_column=c+span-1)
            x._style = copy(self.styles[role])
            if i in numbers:
                value = printed = float(value) if value is not None else None
                x.number_format = _MONEY
            if i in text_cols:
                x.number_format = "@"
            _set_print_cell(x, value, printed, len(self.widths))
            c += span
        self.ws.row_dimensions[self.row].height = h
        self.used += h
        self.row += 1

    def section(self, title, headers=None, spans=None, first_height=30):
        self.header = None
        height = self.height([title], [24]) + first_height
        if headers:
            height += self.height(headers, spans)
        if self.used + height > self.capacity:
            self.page()
        self.write([title], [24], "section", new_page=False)
        if headers:
            self.header = (headers, spans)
            self.write(headers, spans, "head", new_page=False)


def _write_paragraph(sheet, text, label=None):
    if label:
        sheet.write([label, text or ""], [6, 18])
    else:
        sheet.write([text or ""], [24])

@dataclass(frozen=True)
class RenderedFile:
    filename: str
    content: bytes
    bill_id: str | None = None


def _payers_for_item(bill, item):
    group = item["item_id"] if item.get("business_key") else "整单"
    return (bill.get("item_payers") or {}).get(group) or bill.get("payers") or []


def _matches_for_item(bill, item):
    group = item["item_id"] if item.get("business_key") else "整单"
    group_matches = bill.get("group_matches") or {}
    if group in group_matches:
        return group_matches[group]
    return (bill.get("shipment") or {}).get("matches") or []


def _split_shipment_info(bill, split):
    """按本张请款单包含的收费行汇总专属销售 Invoice、PI 与装柜日。"""
    group_matches = bill.get("group_matches") or {}
    if not group_matches or set(group_matches) == {"整单"}:
        return list(bill.get("invoices") or ()), list(bill.get("pis") or ()), list(bill.get("load_dates") or ())
    currency = split.get("currency")
    payer = split.get("payer")
    seen_rows = {}
    for item in bill.get("items") or ():
        if item.get("currency") != currency:
            continue
        if payer not in _payers_for_item(bill, item):
            continue
        for match in _matches_for_item(bill, item):
            row_ref = match.get("row_ref")
            key = row_ref if row_ref is not None else id(match)
            if key not in seen_rows:
                seen_rows[key] = match
    matches = list(seen_rows.values())
    if not matches:
        return list(bill.get("invoices") or ()), list(bill.get("pis") or ()), list(bill.get("load_dates") or ())
    invoices = list(dict.fromkeys(m["invoice"] for m in matches if m.get("invoice")))
    pis = list(dict.fromkeys(m["order"] for m in matches if m.get("order")))
    load_dates = sorted({m["date"] for m in matches if m.get("date")})
    return invoices, pis, load_dates


def _filename(bill, split, reserved):
    invoices, pis, load_dates = _split_shipment_info(bill, split)
    parts = [(values[0] + f"等{len(values)}个" if len(values) > 1 else values[0]) if values else default
             for values, default in ((invoices, "无Invoice"), (pis, "无PI号"))]
    container = _clean((bill.get("container") or {}).get("v") or "")
    if container:
        parts.append(container)
    short = bill.get("vendor_filename_short")
    vendor = _clean((short.strip() if isinstance(short, str) else "") or bill.get("vendor_short") or "供应商未明")
    period = _short_month_range(load_dates) or "年月未明"
    payer = _clean(split["payer"] or _PENDING)
    segments = ["货代费", period, vendor, *(_clean(p) for p in parts if _clean(p))]
    prefix = _SEP.join(segments)
    tail = f"--{payer}{_SEP}{amount_text(Decimal(split['subtotal']), split['currency'])}"
    suffix = ""
    index = 1
    while True:
        limit = NAME_LIMIT - len(tail) - len(suffix) - len(".xlsx")
        proposed = _TRAILING_SEP.sub("", prefix[:limit]) + tail + suffix + ".xlsx"
        if proposed.casefold() not in reserved:
            reserved.add(proposed.casefold())
            return proposed
        index += 1
        suffix = f"_{index}"


def _payment_rows(bill, split):
    payments = {row["account_index"]: row for row in split["payments"]}
    for account in bill["accounts"]:
        pay = payments.get(account["index"])
        description = account_currency_label(account)
        if pay:
            description = "、".join(pay["items"])
            if account.get("currency_defaulted"):
                description += "（CNY，原件未注明）"
        yield [account["name"]["v"], account["name"]["v"], account["bank"]["v"], account["number"]["v"],
               description,
               Decimal(pay["amount"]) if pay else None]
    if None in payments:
        pay = payments[None]
        yield [_ACCOUNT_PENDING, None, None, None, "、".join(pay["items"]), Decimal(pay["amount"])]


def _render_bill(bill, split, document_date, audit_name, audit_row):
    workbook = openpyxl.load_workbook(TEMPLATE_PATH)
    ws = workbook.active
    ws.title = "货代费内部请款"
    ws["A1"] = "货代费内部请款"
    invoices, pis, load_dates = _split_shipment_info(bill, split)
    monthly = month_range(load_dates)
    name = bill["bill_no"]["v"] or "货代单据号／参考号未明"
    values = {
        "C3": split["payer"], "O3": split["currency"], "C4": document_date,
        "C5": float(Decimal(split["subtotal"])), "O5": monthly,
        "C6": f"{bill['vendor_short'] or '出账方未明'} {name}。关联《{audit_name}》费用核对明细第 {audit_row} 行。",
        "C7": "、".join(load_dates), "C8": " / ".join(
            ["、".join(invoices), "、".join(pis), bill["container"]["v"] or ""]),
    }
    for position, value in values.items():
        cell = ws[position]
        cell.value = value
        if isinstance(value, str):
            cell.data_type = "s"
    ws["C5"].number_format = _MONEY
    widths = _template_widths(ws, 24)
    for r in (6, 8):
        cell = ws[f"C{r}"]
        value = cell.value
        merged_width = sum(widths[2:])
        printed, = _printable_values([value], [merged_width])
        _set_print_cell(cell, value, printed, len(widths))
        ws.row_dimensions[r].height = _est_height([printed], [merged_width])
    sheet = _Sheet(ws)
    spans = [4, 4, 4, 4, 4, 4]
    cols = ["销售 Invoice", "PI", "分摊说明", "非报关费用", "报关费用", "本抬头承担小计"]
    terms = ("按原单对应行的付款抬头分摊" if len(bill["payers"]) > 1 else "由本抬头承担")
    row = ["、".join(invoices), "、".join(pis), terms,
           *(Decimal(split[k]) for k in ("non_customs_amount", "customs_amount", "subtotal"))]
    sheet.section("费用构成", cols, spans, sheet.height(row, spans))
    sheet.write(row, spans, numbers=(3, 4, 5))
    sheet.section("审核依据与异常")
    _write_paragraph(sheet, f"审核结论 {bill['conclusion']}。")
    for n in merge(bill["bill_notices"]):
        _write_paragraph(sheet, full_text(n), n["level"])
    reasons = {}
    for item in bill["items"]:
        if item.get("conclusion") != "OK" and not item["tax_line"]:
            reasons.setdefault((item["conclusion"], item["opinion"]), []).append(item["raw_name"])
    for (conclusion, opinion), names in reasons.items():
        _write_paragraph(sheet, f"{conclusion}　{opinion}", "、".join(names))
    pay_cols = ["收款方", "账户户名", "开户行", "收款账号", "对应费用／币种", "支付金额"]
    spans = [4, 4, 4, 5, 4, 3]
    lines = list(_payment_rows(bill, split))
    sheet.section("付款清单", pay_cols, spans, sheet.height(lines[0], spans) if lines else 30)
    for row in lines:
        if row[0] == _ACCOUNT_PENDING:
            # 待确认账户金额参与请款勾稽，付款表保留明确的非账户分组。
            sheet.write(row[:-1] + [None], spans, numbers=(5,), text_cols=(3,))
            sheet.write(["收款账户待确认金额", row[-1]], [21, 3], "total", numbers=(1,))
        else:
            sheet.write(row, spans, numbers=(5,), text_cols=(3,))
    paid = sum((Decimal(p["amount"]) for p in split["payments"] if p["account_index"] is not None), Decimal(0))
    sheet.write(["支付金额合计", paid], [21, 3], "total", numbers=(1,))
    ws.print_area = f"A1:X{sheet.row - 1}"
    ws.print_title_rows = "1:3"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    out = BytesIO()
    workbook.save(out)
    workbook.close()
    return out.getvalue()


def render_payment_requests(candidate, audit_name, anchors):
    reserved = set()
    out = []
    for bill in candidate["bills"]:
        for split in bill["payment_splits"]:
            name = _filename(bill, split, reserved)
            content = _render_bill(bill, split, candidate["document_date"], audit_name, anchors[bill["bill_id"]])
            out.append(RenderedFile(name, content, bill["bill_id"]))
    return out
