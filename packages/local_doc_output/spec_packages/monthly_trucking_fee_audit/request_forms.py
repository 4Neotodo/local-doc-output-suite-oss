"""内部请款单，按拖车行、原账账期、付款抬头和币种汇总本批已分配金额。"""
from __future__ import annotations

import math
import re
from collections import OrderedDict
from copy import copy
from dataclasses import dataclass, field
from decimal import Decimal
from io import BytesIO
from pathlib import Path

import openpyxl
from openpyxl.worksheet.pagebreak import Break

from .allocation import KIND_LABELS, ConservationError, account_title, allocation_totals_by_currency
from .notices import make
from .issue_groups import groups as issue_groups
from .detail_workbook import FEE_COLS, business_value, detail_filename, format_rule_summary, generated_time_text, month_range

TEMPLATE_PATH = Path(__file__).with_name("templates") / "内部请款单_模板.xlsx"
NAME_LIMIT = 120
CNY_ALIASES = {"人民币", "RMB", "CNY", "元", "¥", "￥"}
USD_ALIASES = {"USD", "美元", "US$", "$"}
_ILLEGAL = re.compile(r'[\\/:*?"<>|\x00-\x1f]')
_MONEY = "#,##0.00"
_PENDING = "付款抬头待定"

@dataclass
class RequestForm:
    file_name: str
    content: bytes
    payer: str | None
    currency: str          # 规范币种：CNY、USD…
    vendor: str | None
    total: Decimal
    rows: list[str] = field(default_factory=list)  # 所含 row_id


@dataclass
class RequestFormSet:
    forms: list[RequestForm]
    notices: list[dict]


# ---------------------------------------------------------------- 文件名

def normalize_currency(value: str) -> str:
    """币种写法 → 规范代码。人民币归 CNY；三位字母按大写代码；其余原样。账单未写币种的识别时已记 CNY。"""
    text = value.strip()
    if text in CNY_ALIASES or text.upper() in CNY_ALIASES:
        return "CNY"
    if text in USD_ALIASES or text.upper() in USD_ALIASES:
        return "USD"
    return text.upper() if re.fullmatch(r"[A-Za-z]{3}", text) else text


def _basis_text(candidate: dict, group: _Group) -> str:
    """规则编号加简短摘要（human_spec §7.1 扼要说明）；整理稿键与规则全文留在明细表完整数据。"""
    batch = candidate["batch"]
    used = OrderedDict()
    for fee in group.fees():
        for rid in fee["review"]["rules"]:
            used[rid] = None
    rules = {r["id"]: r for r in candidate["rules"]}
    basis_labels = {"复用": "复用已整理版本", "重新整理": "本次重新整理", "无基础档": "未提供基础档"}
    basis_status = basis_labels.get(batch["basis"]["status"], batch["basis"]["status"])
    parts = [f"审核基准：月结拖车费核对标准；基础档：{basis_status}"]
    lines = [format_rule_summary(rid, rules) for rid in used if rid in rules]
    if lines:
        parts.append("适用条款：" + "；".join(lines) + "。")
    return "\n".join(parts)


@dataclass
class _Group:
    vendor: str | None
    period: str | None
    payer: str | None
    currency: str
    rows: dict = field(default_factory=dict)  # row_id → (原账行，本抬头本币种的分配)
    total: Decimal = Decimal(0)

    def fees(self):
        for row, items in self.rows.values():
            included = {fid for a in items for fid in a["fee_ids"]}
            yield from (fee for fee in row["fees"] if fee["fee_id"] in included)


def _split(candidate):
    bills = {b["bill_id"]: b for b in candidate["bills"]}
    groups = {}
    for row in candidate["rows"]:
        bill = bills[row["bill_id"]]
        vendor, period = bill["vendor"]["short"], bill["period"]["v"]
        # 单月不同格式可以合组；具体的起止日期保留原账期间，不以装柜月份归集。
        key_period = str(period or "").strip()
        if re.fullmatch(r"\d{4}\s*(?:年|[-./])?\s*\d{1,2}(?:月份?)?", key_period):
            key_period = month_range([key_period])
        source = bill["bill_id"] if not vendor or not month_range([period]) else None
        for alloc in row["allocations"]:
            currency = normalize_currency(alloc["currency"] or "")
            key = (vendor, key_period, alloc["payer"], currency, source)
            if key not in groups:
                groups[key] = _Group(vendor, period, alloc["payer"], currency)
            group = groups[key]
            group.rows.setdefault(row["row_id"], (row, []))[1].append(alloc)
            group.total += Decimal(alloc["amount"])
    return [group for group in groups.values() if group.total != 0]


def amount_text(total, currency):
    return f"{total:.2f}{normalize_currency(currency)}"


def _clean(text):
    return _ILLEGAL.sub("-", str(text)).strip()


def _name(group, suffix=""):
    rows = [row for row, _ in group.rows.values()]
    values = {k: list(dict.fromkeys(_clean(v) for row in rows if (v := business_value(row, k))))
              for k in ("invoice", "order", "container")}
    empty = {"invoice": "无Invoice", "order": "无PI号", "container": ""}
    def segment(key, compact):
        items = values[key]
        if not items:
            return empty[key]
        if len(items) > (1 if compact else 3):
            return f"{items[0]}等{len(items)}个"
        return "、".join(items)

    parts = {k: segment(k, False) for k in values}
    vendor = _clean(group.vendor or "拖车行未明")
    payer = _clean(group.payer or _PENDING)
    dates = [business_value(row, "load_date") for row in rows]
    raw_months = month_range(dates)
    months = "-".join(part[2:] for part in raw_months.split("-")) if raw_months else "年月未明"
    def joined():
        business = "｜".join(s for s in parts.values() if s)
        return f"月结拖车费｜{months}｜{vendor}｜{business}--{payer}｜{_clean(amount_text(group.total, group.currency))}{suffix}.xlsx"
    missing = [name for key, name in (("invoice", "Invoice"), ("order", "PI号"), ("container", "柜号"))
               if any(not business_value(row, key) for row in rows)]
    if any(not month_range([d]) for d in dates):
        missing.append("装柜日期")
    clipped = len(joined()) > NAME_LIMIT
    if clipped:
        parts = {k: segment(k, True) for k in values}
        for key in ("container", "order", "invoice"):
            value = parts[key]
            excess = len(joined()) - NAME_LIMIT
            if excess > 0 and len(value) > 1:
                parts[key] = value[:max(1, len(value) - excess - 1)] + "…"
        # 极长的主体简称也须保留费用类型、金额币种和扩展名，完整主体在正文。
        for key in ("vendor", "payer"):
            excess = len(joined()) - NAME_LIMIT
            if excess <= 0:
                break
            if key == "vendor":
                vendor = vendor[:max(1, len(vendor) - excess - 1)] + "…"
            else:
                payer = payer[:max(1, len(payer) - excess - 1)] + "…"
    return joined(), missing, clipped


def _build_names(groups):
    seen, names, notices = set(), [], []
    reasons, refs = [], []
    for group in groups:
        count = 1
        name, missing, clipped = _name(group)
        while name.casefold() in seen:
            count += 1
            name, missing, clipped = _name(group, f"_{count}")
        seen.add(name.casefold())
        names.append(name)
        missing = [s for s in missing if s != 'Invoice']  # §9 已在没填发票号提示中说明
        reason = ['缺' + '、'.join(missing)] if missing else []
        if clipped:
            reason.append(f"文件名超过{NAME_LIMIT}个字符，已缩短")
        if reason:
            reasons.append(f"{group.vendor or '拖车行未明'}／{group.payer or _PENDING}：" + '，'.join(reason))
            refs.extend(row['source_row'] for row, _ in group.rows.values())
    if reasons:
        notices.append(make('一般', '请款单文件名缺项或太长', '；'.join(dict.fromkeys(reasons)) + '。',
                            refs=dict.fromkeys(refs)))
    return names, notices


def _fee_rows(group):
    result = []
    for row, items in group.rows.values():
        fees = {f["fee_id"]: f for f in row["fees"]}
        amounts, notes, covered = {}, [], set()
        for a in items:
            amount = Decimal(a["amount"])
            if a["fee_id"] is not None:
                col = fees[a["fee_id"]]["col"]
                amounts[col] = amounts.get(col, Decimal(0)) + amount
            elif a["fee_ids"]:
                parts = "、".join(f"{fees[fid]['item']} {fees[fid]['amount']}" for fid in a["fee_ids"])
                notes.append(f"{a['scope']}本抬头承担 {a['amount']}（原费：{parts}）")
            covered.update(a["fee_ids"])
            if a["share_note"]:
                notes.append(a["share_note"])
        notes.extend(f"其他费用：{f['item']}" for fid, f in fees.items() if fid in covered and f["col"] == "其他费用")
        total = sum((Decimal(a["amount"]) for a in items), Decimal(0))
        result.append(([business_value(row, k) for k in ("invoice","container","load_date")],
                       amounts, total, "\n".join(dict.fromkeys(notes))))
    return result


def _payment_rows(group, bills):
    # 先按原账单内的支付关系合计。跨账单的账户号即使都是 0，仍各自读取原户名、开户行和账号。
    blocks = {}
    for row, items in group.rows.values():
        fees = {f["fee_id"]: f for f in row["fees"]}
        for a in items:
            amount = Decimal(a["amount"])
            if not amount:
                continue
            private = bool(a['fee_id'] and fees[a['fee_id']].get('no_tax'))
            key = (row["bill_id"], a["mode"], a["account"], tuple(a["candidates"]), a["payee"], private)
            cover = (a["scope"] if a["scope"] == "私付杂费" or not a["fee_id"] else fees[a["fee_id"]]["col"])
            block = blocks.setdefault(key, [Decimal(0), []])
            block[0] += amount
            if cover not in block[1]:
                block[1].append(cover)
    lines, unassigned = [], Decimal(0)
    for (bid, mode, index, candidates, payee, private), (amount, labels) in blocks.items():
        if not amount:
            continue
        accounts = {a["index"]: a for a in bills[bid]["accounts"]}
        if mode == "待指定":
            unassigned += amount
            indexes = list(candidates) or [None]
        elif mode == "同类多户":
            indexes = [i for i in accounts if i in candidates]
        else:
            indexes = [index]
        for n, i in enumerate(indexes):
            acct = accounts.get(i) or {}
            name = acct.get("payee") or payee or "收款方待确认"
            desc = "、".join(labels)
            kind = acct.get("kind")
            if private:
                desc = '私账（不含税）：' + desc
            elif len(accounts) > 1 and len({a['name']['v'] for a in accounts.values()}) == 1 and acct.get('name', {}).get('v'):
                desc = '全部费用：' + desc
            elif kind in KIND_LABELS:
                title = KIND_LABELS[kind] if mode == "同类多户" else account_title(acct, accounts.values())
                desc = f"{title}：{desc}"
            shown = amount
            if mode == "待指定":
                name += "（可能的收款账户，金额待填）"
                shown = None
            elif mode == "同类多户":
                name += "（默认，待确认）" if n == 0 else "（备选，金额待填）"
                if n:
                    shown = None
            lines.append([name, *((acct.get(k) or {}).get("v") for k in ("name","bank","number")), desc, shown])
    pay_total = sum((line[-1] for line in lines if line[-1] is not None), Decimal(0))
    if pay_total + unassigned != group.total:
        raise ConservationError("请款单支付合计加待指定账户金额与本抬头申请总额不符")
    return lines, pay_total, unassigned


def _height(values, spans):
    lines = 1
    for v, span in zip(values, spans):
        if isinstance(v, str):
            count = 0
            for part in v.splitlines():
                width = sum(1.9 if ord(ch) > 255 else 1 for ch in part)
                count += max(1, math.ceil(width / max(1, span * 5.5 - 1.5)))
            lines = max(lines, count)
    return max(24, lines * 15 + 6)


class _Sheet:
    """按模板样式排列横表。按累计行高放置续页表头，付款始终占一个 Excel 行。"""

    def __init__(self, ws):
        self.ws = ws
        self.styles = {k: copy(ws[ref]._style) for k, ref in
                       {"section":"A10","head":"A11","data":"A12","total":"A13"}.items()}
        for area in list(ws.merged_cells.ranges):
            if area.min_row >= 10:
                ws.unmerge_cells(str(area))
        ws.delete_rows(10, ws.max_row)
        self.row = 10
        self.used = sum(ws.row_dimensions[r].height or 15 for r in range(1, self.row))
        page_width = (11.69 - ws.page_margins.left - ws.page_margins.right) * 72
        content_width = 24 * (5.5 * 7 + 5) * 0.75
        scale = min(1, page_width / content_width)
        self.capacity = (8.27 - ws.page_margins.top - ws.page_margins.bottom) * 72 / scale * 0.95
        self.repeated = sum(ws.row_dimensions[r].height or 15 for r in range(1, 4))
        self.header = None

    def page(self):
        self.ws.row_breaks.append(Break(id=self.row - 1))
        self.used = self.repeated

    def write(self, values, spans, role="data", numbers=(), text_cols=(), new_page=True):
        h = _height(values, spans)
        if new_page and self.used + h > self.capacity:
            self.page()
            if self.header:
                self.write(*self.header, role="head", new_page=False)
        c = 1
        for i, (value, span) in enumerate(zip(values, spans)):
            x = self.ws.cell(self.row, c)
            if span > 1:
                self.ws.merge_cells(start_row=self.row,end_row=self.row,start_column=c,end_column=c+span-1)
            x._style = copy(self.styles[role])
            if i in numbers:
                value = float(value) if value is not None else None
                x.number_format = _MONEY
            if i in text_cols:
                x.number_format = "@"
            x.value = value
            c += span
        self.ws.row_dimensions[self.row].height = h
        self.used += h
        self.row += 1

    def section(self, title, headers=None, spans=None, first_height=24):
        self.header = None
        if self.used + 24 + (_height(headers, spans) if headers else 0) + first_height > self.capacity:
            self.page()
        self.write([title], [24], "section", new_page=False)
        if headers:
            self.header = (headers, spans)
            self.write(headers, spans, "head", new_page=False)


def _render(candidate, group):
    bills = {b["bill_id"]: b for b in candidate["bills"]}
    wb = openpyxl.load_workbook(TEMPLATE_PATH)
    ws = wb.active
    rows = [row for row, _ in group.rows.values()]
    dates = sorted({v for row in rows if (v := business_value(row,"load_date"))})
    # 关联业务完整列出 Invoice、PI 和柜号，以便追查文件名缩短后的各段。
    business = list(dict.fromkeys(" / ".join(business_value(row,k) or "—" for k in ("invoice","order","container"))
                                  for row in rows))
    business_lines, line = [], ""
    for entry in business:
        if line and len(line) + len(entry) > 440:
            business_lines.append(line)
            line = ""
        line += ("；" if line else "") + entry
    business_lines.append(line)
    detail_title = Path(detail_filename(candidate)).stem
    batch_reference = f"关联资料　对应明细表：{detail_title}，生成于 {generated_time_text(candidate)}"
    for ref, value in {
        "C3":group.payer or _PENDING, "O3":"人民币" if group.currency == "CNY" else group.currency,
        "C4":candidate["batch"]["generated_at"][:10], "C5":float(group.total), "O5":group.period,
        "C6":f"{group.vendor or '拖车行未明'}月结拖车相关费用请款　{batch_reference}",
        "C7":" 至 ".join(dict.fromkeys((dates[0],dates[-1]))) if dates else None,
        "C8":business_lines[0],
    }.items():
        ws[ref] = value
    ws["C5"].number_format = _MONEY
    ws.row_dimensions[6].height = _height([ws["C6"].value], [22])
    ws.row_dimensions[8].height = _height([ws["C8"].value], [22])
    sheet = _Sheet(ws)
    for line in business_lines[1:]:
        _write_paragraph(sheet, line, "关联业务（续）")
    detail = _fee_rows(group)
    cols = [c for c in FEE_COLS if any(amounts.get(c) for _, amounts, _, _ in detail)]
    # 每个有效数值栏至少占两个小列；费用较少时把空间留给编号及分摊说明。
    spans = [3,3,2,*([2]*len(cols)),2,14-2*len(cols)]
    if len(cols) == 6:
        spans[1] -= 1
        spans[-1] += 1
    headers = ["销售Invoice","柜号","装柜日期",*cols,"本抬头承担小计","分摊说明"]
    items = [keys+[amounts.get(c) for c in cols]+[total,note] for keys,amounts,total,note in detail]
    sheet.section("费用构成",headers,spans,_height(items[0],spans))
    for vals in items:
        sheet.write(vals,spans,numbers=range(3,len(spans)-1))
    totals = [sum((amounts.get(c,Decimal(0)) for _,amounts,_,_ in detail),Decimal(0)) for c in cols]
    sheet.write(["合计",None,None,*totals,group.total,None],spans,"total",numbers=range(3,len(spans)-1))
    sheet.section("审核依据与意见")
    basis = _basis_text(candidate, group)
    # 审核依据/意见可以很长，按完整行或句续写，避免超过单一打印页或 Excel 行高上限。
    _write_paragraph(sheet, basis)
    opinions = []
    for issue in issue_groups(candidate, rows, for_form=True):
        if issue.details:
            opinions.extend(issue.details)
        elif issue.kind in ('factory', 'payer', 'order'):
            opinions.append(f'{issue.title}：{issue.text}。{issue.action}')
    for text in dict.fromkeys(opinions):
        _write_paragraph(sheet, text)
    if not opinions:
        sheet.write(["本张请款单所含记录无 NO 项"], [24])
    lines, pay_total, unassigned = _payment_rows(group,bills)
    spans = [4,4,4,5,4,3]
    sheet.section("付款清单",["收款方简称","账户户名","开户行","收款账号","对应费用","支付金额"],spans,
                  _height(lines[0],spans) if lines else 24)
    for line in lines:
        sheet.write(line,spans,numbers=[5],text_cols=[3])
    sheet.write(["支付金额合计",pay_total],[21,3],"total",numbers=[1])
    if unassigned:
        sheet.write(["待指定账户的金额",unassigned],[21,3],"total",numbers=[1])
    ws.print_area = f"A1:X{sheet.row-1}"
    ws.print_title_rows = "1:3"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _write_paragraph(sheet, text, label=None):
    spans = [6,18] if label else [24]
    # 单行高于约半页时拆为连续可读的段落；续页始终保留所属业务标识。
    pieces, current = [], ""
    for ch in text or "":
        current += ch
        if len(current) >= 360 and (ch in "；。\n" or len(current) >= 440):
            pieces.append(current)
            current = ""
    if current or not pieces:
        pieces.append(current)
    for piece in pieces:
        sheet.write([label,piece] if label else [piece],spans)


def render_request_forms(candidate: dict) -> RequestFormSet:
    groups = _split(candidate)
    names, notices = _build_names(groups)
    forms = [RequestForm(name, _render(candidate,group), group.payer, group.currency, group.vendor,
                         group.total,list(group.rows)) for group,name in zip(groups,names)]
    expected, actual = {}, {}
    for currency, total in allocation_totals_by_currency(candidate["rows"]).items():
        code = normalize_currency(currency or "")
        expected[code] = expected.get(code, Decimal(0)) + total
    for form in forms:
        actual[form.currency] = actual.get(form.currency, Decimal(0)) + form.total
    if any(actual.get(code, Decimal(0)) != expected.get(code, Decimal(0)) for code in actual.keys() | expected.keys()):
        raise ConservationError("各币种请款单合计与明细我方承担合计不符")
    return RequestFormSet(forms, notices)
