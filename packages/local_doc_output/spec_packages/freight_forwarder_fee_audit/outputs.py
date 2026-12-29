"""货代费三表审核簿（本批次概览、费用核对明细、完整数据）。

明细页横排三部分、第二部分列分组折叠、首行显示与行高均参照月结拖车 v14 detail_workbook.py：
对应通用模块
"""
from dataclasses import dataclass
from decimal import Decimal
from functools import partial
from io import BytesIO

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils.cell import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink

from .allocation import split_equally
from .candidate import (
    _col_index,
    _col_letters,
    account_currency_label,
    excluded_action,
    excluded_message,
    format_basis_refs,
    format_payment_relation,
    format_ref,
    format_refs,
)
from .facts import parse_ref
from .notices import full_text, merge
from .request_forms import (
    RenderedFile,
    _est_height,
    _printable_values,
    _set_print_cell,
    month_range,
    render_payment_requests,
)

MONEY = "#,##0.00"
OVERVIEW = "本批次概览"
DETAIL = "费用核对明细"
FULL_DATA = "完整数据"
HDR_ROW = 6
FIRST = 7

NO_FILL = PatternFill("solid", bgColor="FFFBEDED")
OK_FILL = PatternFill("solid", bgColor="FFE6F4EB")

_FONT_NAME = "Microsoft YaHei"
_FILL_P1_BAR = PatternFill("solid", fgColor="FF18384F")
_FILL_P2_BAR = PatternFill("solid", fgColor="FF176C73")
_FILL_P3_BAR = PatternFill("solid", fgColor="FF63577E")
_FILL_P4_BAR = PatternFill("solid", fgColor="FF4B5563")
_FILL_SUMMARY = PatternFill("solid", fgColor="FFEAF0F5")
_FILL_P1_HDR = PatternFill("solid", fgColor="FFDEE9F1")
_FILL_P2_HDR = PatternFill("solid", fgColor="FFDDEEF0")
_FILL_P3_HDR = PatternFill("solid", fgColor="FFE9E4F1")
_FILL_P4_HDR = PatternFill("solid", fgColor="FFE5E7EB")
_FILL_WHITE = PatternFill("solid", fgColor="FFFFFFFF")

_FONT_TITLE = Font(name=_FONT_NAME, size=16, bold=True, color="FFFFFFFF")
_FONT_SUB_BANNER = Font(name=_FONT_NAME, size=12, bold=False, color="FFD9E8F0")
_FONT_PART_BANNER = Font(name=_FONT_NAME, size=13, bold=True, color="FFFFFFFF")
_FONT_NOTE = Font(name=_FONT_NAME, size=10, bold=False, color="FF607888")
_FONT_SUMMARY = Font(name=_FONT_NAME, size=10, bold=False, color="FF243746")
_FONT_SUMMARY_BOLD = Font(name=_FONT_NAME, size=10, bold=True, color="FF243746")
_FONT_BAND = Font(name=_FONT_NAME, size=11, bold=True, color="FFFFFFFF")
_FONT_HDR = Font(name=_FONT_NAME, size=10, bold=True, color="FF243746")
_FONT_DATA = Font(name=_FONT_NAME, size=10, bold=False, color="FF243746")
_FONT_LINK = Font(name=_FONT_NAME, size=10, bold=False, color="FF1D4ED8", underline="single")

_SIDE_LIGHT = Side(style="thin", color="FFE2E8F0")
_SIDE_BILL = Side(style="thin", color="FF94A3B8")
_BORDER_ROW = Border(left=_SIDE_LIGHT, right=_SIDE_LIGHT, top=_SIDE_LIGHT, bottom=_SIDE_LIGHT)
_BORDER_BILL_FIRST = Border(left=_SIDE_LIGHT, right=_SIDE_LIGHT, top=_SIDE_BILL, bottom=_SIDE_LIGHT)
_BORDER_HDR = Border(left=_SIDE_LIGHT, right=_SIDE_LIGHT, top=_SIDE_BILL, bottom=_SIDE_BILL)

PART1_COLUMNS = (
    ("序号", 7),
    ("货代", 22),
    ("货代单据号／参考号", 20),
    ("销售 Invoice", 18),
    ("PI", 24),
    ("币种", 8),
    ("原单合计", 20),
    ("收费名称", 24),
    ("费用归类", 10),
    ("原单金额", 13),
    ("单价", 12),
    ("数量／比例", 12),
    ("单位", 10),
    ("审核结论", 10),
    ("核对意见", 46),
    ("参考历史单据", 36),
    ("本单提示", 38),
    ("原件位置", 24),
    ("原文件名", 34),
)

FULL_PART1_COLUMNS = (
    *PART1_COLUMNS[:10],
    ("本行我方承担额（原币）", 16),
    *PART1_COLUMNS[10:],
)

PART3_COLUMNS = (
    ("付款抬头", 14),
    ("收款方", 24),
    ("账户户名", 30),
    ("开户行", 30),
    ("收款账号", 26),
    ("支付金额", 15),
    ("对应费用／付款说明", 42),
)

PART4_COLUMNS = (
    ("原单编号位置", 28),
    ("收费与金额位置", 36),
    ("出货记录位置", 26),
    ("收款账户位置", 30),
)

_SHIP_COLUMN_WIDTHS = {
    "序号": 12,
    "发票号": 22,
    "订单号": 25,
    "工厂": 22,
    "SO号": 24,
    "销售": 12,
    "出货情况": 22,
    "装柜时间": 18,
    "拖车": 14,
    "报价": 22,
    "是否装柜": 14,
    "报关": 22,
    "合同号": 22,
    "起止地及货重": 32,
    "提单底单/出货明细": 30,
    "截关截补料时间": 26,
    "柜型": 14,
    "船司": 14,
    "货代费": 18,
    "目的港": 18,
}


@dataclass(frozen=True)
class RenderedOutputs:
    audit_workbook: RenderedFile
    payment_requests: list[RenderedFile]


def _money(amount):
    return f"{Decimal(amount):,.2f}"


def _write(ws, widths, values, *, heading=False, money_columns=(), text_columns=(), merge_last_to=None, spans=None):
    if spans is not None:
        if len(spans) != len(values):
            raise ValueError("spans length must match values length")
        ranges = []
        col = 1
        for span in spans:
            ranges.append((col, col + span - 1))
            col += span
        ws.append([None] * (col - 1))
        row = ws.max_row
        used_widths = [sum(widths[start - 1:end]) for start, end in ranges]
        for start, end in ranges:
            if end > start:
                ws.merge_cells(start_row=row, end_row=row, start_column=start, end_column=end)
    else:
        ws.append([None] * len(values))
        row = ws.max_row
        ranges = [(i, i) for i in range(1, len(values) + 1)]
        used_widths = list(widths[:len(values)])
        if merge_last_to:
            ranges[-1] = (len(values), merge_last_to)
            used_widths[-1] = sum(widths[len(values) - 1:merge_last_to])
            ws.merge_cells(start_row=row, end_row=row, start_column=len(values), end_column=merge_last_to)
    printed_values = _printable_values(values, used_widths)
    for (start, end), value, printed in zip(ranges, values, printed_values):
        c = ws.cell(row, start)
        if isinstance(value, Decimal):
            value = printed = float(value)
        _set_print_cell(c, value, printed, len(widths))
        if start in money_columns and value is not None:
            c.number_format = MONEY
        if start in text_columns and value is not None:
            c.number_format = "@"
        c.alignment = Alignment(vertical="top", wrap_text=True)
        if heading:
            c.font = Font(name=_FONT_NAME, size=10, color="FFFFFF", bold=True)
            c.fill = _FILL_P1_BAR
        else:
            c.font = _FONT_DATA
            c.border = _BORDER_ROW
        if end > start:
            for col in range(start + 1, end + 1):
                cell = ws.cell(row, col)
                if heading:
                    cell.fill = _FILL_P1_BAR
                    cell.font = Font(name=_FONT_NAME, size=10, color="FFFFFF", bold=True)
                else:
                    cell.border = _BORDER_ROW
    ws.row_dimensions[row].height = _est_height(printed_values, used_widths)
    return row


def _layout_overview(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.sheet_view.showGridLines = False
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.22
    ws.page_margins.top = ws.page_margins.bottom = 0.28


def _file_maps(candidate):
    files = candidate.get("files") or []
    files_by_id = {f["file_id"]: f["source_name"] for f in files if f.get("file_id") and f.get("source_name")}
    ship_ids = {f["file_id"] for f in files if f.get("material_id") == "shipment_record" and f.get("file_id")}
    return files_by_id, ship_ids


def _shipment_columns(bills):
    by_col = {}
    for bill in bills:
        shipment = bill.get("shipment") or {}
        for entry in shipment.get("columns") or ():
            col = entry.get("col")
            name = entry.get("name")
            if col and name and col not in by_col:
                by_col[col] = name
    if not by_col:
        for bill in bills:
            for match in (bill.get("shipment") or {}).get("matches") or ():
                for coord, value in (match.get("fields") or {}).items():
                    if value in (None, ""):
                        continue
                    col = _col_letters(coord)
                    if col and col not in by_col:
                        by_col[col] = f"第 {_col_index(col)} 列"
    return [
        {"col": col, "name": name}
        for col, name in sorted(by_col.items(), key=lambda kv: _col_index(kv[0]))
    ]


def _row_number_text(ref):
    if not isinstance(ref, str):
        return ""
    try:
        pos = parse_ref(ref).position
    except ValueError:
        pos = ref.rsplit("!", 1)[-1]
    digits = "".join(ch for ch in pos if ch.isdigit())
    return digits or pos


def _match_field_by_col(match):
    result = {}
    for coord, value in (match.get("fields") or {}).items():
        col = _col_letters(coord)
        if col:
            result[col] = value
    return result


def _part2_values(matches, ship_columns):
    if not matches:
        return [None] * (1 + len(ship_columns))
    row_nums = [_row_number_text(m.get("row_ref")) for m in matches]
    row_no_cell = "\n".join(f"第 {rn} 行" if rn else "" for rn in row_nums).strip() or None
    parsed_fields = [_match_field_by_col(m) for m in matches]
    values = [row_no_cell]
    for col_info in ship_columns:
        col = col_info["col"]
        col_vals = [fields.get(col) for fields in parsed_fields]
        if len(matches) == 1:
            val = col_vals[0]
            values.append(val if val not in (None, "") else None)
        elif any(v not in (None, "") for v in col_vals):
            values.append("\n".join(f"第 {rn} 行：{v or ''}" for rn, v in zip(row_nums, col_vals)))
        else:
            values.append(None)
    return values


def _source_total_value(bill, files_by_id, ship_ids):
    amounts = bill.get("amounts") or {}
    totals = bill.get("totals") or {}
    source_totals = bill.get("source_totals") or []
    active = list(dict.fromkeys([*amounts, *(c for c, v in totals.items() if Decimal(v) != 0)]))
    extras = []
    for total in source_totals:
        currency, amount = total.get("currency"), total.get("amount")
        if amount is None:
            continue
        pos = format_ref(total.get("ref"), files_by_id, current_file_id=bill["bill_id"], shipment_file_ids=ship_ids)
        suffix = f"（{pos}）" if pos else ""
        if total.get("payable") is False:
            line = f"原单另列的合计（不属于本次应付）：{currency} {_money(amount)}{suffix}"
            if line not in extras:
                extras.append(line)
        else:
            selected = totals.get(currency)
            if selected != amount:
                line = f"原单合计（待核）：{currency} {_money(amount)}{suffix}"
                if line not in extras:
                    extras.append(line)
    if (
        len(active) == 1
        and active[0] in totals
        and active[0] in amounts
        and Decimal(totals[active[0]]) == Decimal(amounts[active[0]])
        and not extras
    ):
        return float(Decimal(totals[active[0]]))
    lines = []
    for cur in active:
        printed = totals.get(cur)
        computed = amounts.get(cur)
        if printed is not None:
            lines.append(f"{cur} {_money(printed)}")
        if computed is not None and (printed is None or Decimal(printed) != Decimal(computed)):
            lines.append(f"已取各项合计 {cur} {_money(computed)}")
    lines.extend(extras)
    return "\n".join(lines) or None


def _opinion_text(bill, item, files_by_id, ship_ids):
    components = item.get("components") or []
    details = []
    for comp in components:
        pos = format_ref(comp.get("ref"), files_by_id, current_file_id=bill["bill_id"], shipment_file_ids=ship_ids)
        part = f"含 {comp['name']} {comp['amount']}"
        if pos:
            part += f"（{pos}）"
        details.append(part)
    component_text = "；".join(details)
    original = item.get("amount_before_components")
    opinion = item.get("opinion")
    if components and original not in (None, ""):
        component_text = f"原列 {original}，{component_text}"
        if opinion and opinion.endswith("。"):
            return opinion + component_text
    parts = [s for s in (opinion, component_text) if s]
    return "；".join(parts) or None


def _item_origin_refs(item):
    refs = [item[k] for k in ("row_ref", "amount_ref", "unit_ref", "price_ref", "quantity_ref") if item.get(k)]
    return list(dict.fromkeys(refs))


def _split_bill_notices(bill):
    items = bill.get("items") or []
    item_ids = {it["item_id"] for it in items}
    item_ref_map = {}
    for it in items:
        rset = set(_item_origin_refs(it))
        rset.update(c["ref"] for c in it.get("components") or () if c.get("ref"))
        item_ref_map[it["item_id"]] = rset
    bill_level = []
    per_item = {it["item_id"]: [] for it in items}
    for entry in bill.get("bill_notices") or []:
        if entry.get("item_id") in item_ids:
            per_item[entry["item_id"]].append(entry)
            continue
        refs = set(entry.get("refs") or ())
        if refs:
            hits = [iid for iid, rset in item_ref_map.items() if refs & rset]
            if len(hits) == 1:
                per_item[hits[0]].append(entry)
                continue
        bill_level.append(entry)
    return bill_level, per_item


def _format_notice_lines(entries):
    return "\n".join(f"{n['level']}｜{full_text(n)}" for n in merge(entries)) or None


def _payers_for_item(bill, item):
    group = item["item_id"] if item.get("business_key") else "整单"
    return (bill.get("item_payers") or {}).get(group) or bill.get("payers") or []


def _matches_for_item(bill, item):
    group = item["item_id"] if item.get("business_key") else "整单"
    group_matches = bill.get("group_matches") or {}
    if group in group_matches:
        return group_matches[group]
    return (bill.get("shipment") or {}).get("matches") or []


def _item_invoices_and_pis(bill, item, matches):
    group = item["item_id"] if item.get("business_key") else "整单"
    group_matches = bill.get("group_matches") or {}
    if group in group_matches and group != "整单":
        invs = list(dict.fromkeys(m["invoice"] for m in matches if m.get("invoice")))
        pis = list(dict.fromkeys(m["order"] for m in matches if m.get("order")))
        return invs, pis
    return list(bill.get("invoices") or ()), list(bill.get("pis") or ())


def _our_share_for_item(bill, item):
    raw_amount = item.get("amount")
    if raw_amount in (None, ""):
        return None
    amount = Decimal(str(raw_amount))
    payers = _payers_for_item(bill, item)
    if not payers:
        return float(amount)
    return float(sum(split_equally(amount, len(payers)), Decimal(0)))


def _acct_currency_label(acct):
    if not acct or not acct.get("currency"):
        return ""
    return account_currency_label(acct)


def _append_unpaid_accounts(seq_start, unpaid_accounts, payees, acct_names, banks, numbers, descs):
    for seq, acct in enumerate(unpaid_accounts, seq_start):
        cur_label = _acct_currency_label(acct)
        holder = (acct.get("name") or {}).get("v") or None
        display_holder = holder or "原单未注明户名"
        bank = (acct.get("bank") or {}).get("v") or ""
        number = (acct.get("number") or {}).get("v") or ""
        payees.append(f"{seq}. {display_holder}（{cur_label}）" if cur_label else f"{seq}. {display_holder}")
        acct_names.append(f"{seq}. {display_holder}")
        banks.append(f"{seq}. {bank}")
        numbers.append(f"{seq}. {number}")
        desc_parts = []
        if cur_label:
            desc_parts.append(f"{cur_label} 账户")
        if not holder and number:
            desc_parts.append(f"账号 {number}")
        suffix = f"（{'，'.join(desc_parts)}）" if desc_parts else ""
        descs.append(f"{seq}. {display_holder}{suffix}：本次不付款")


def _bill_payment_cells(bill):
    """按现有 payment_splits、item_payers 和 accounts 呈现第三部分后 6 列，列全原单全部收款账户。"""
    splits = bill.get("payment_splits") or []
    accounts = bill.get("accounts") or []
    acct_by_idx = {a["index"]: a for a in accounts}
    entries = [(sp, pay) for sp in splits for pay in sp.get("payments") or ()]
    if not entries:
        if not accounts:
            return [None, None, None, None, None, None]
        payees, acct_names, banks, numbers, descs = [], [], [], [], []
        _append_unpaid_accounts(1, accounts, payees, acct_names, banks, numbers, descs)
        return [
            "\n".join(payees) or None,
            "\n".join(acct_names) or None,
            "\n".join(banks) or None,
            "\n".join(numbers) or None,
            None,
            "\n".join(descs) or None,
        ]
    used_indices = {pay.get("account_index") for _, pay in entries if pay.get("account_index") is not None}
    unpaid_accounts = [a for a in accounts if a["index"] not in used_indices]
    multi_currency = len({sp.get("currency") for sp, _ in entries if sp.get("currency")}) > 1

    def possible_accounts(currency):
        same = [a for a in accounts if a.get("currency") == currency]
        return same or list(accounts)

    if len(entries) == 1:
        sp, pay = entries[0]
        cur = sp.get("currency")
        idx = pay.get("account_index")
        if idx is None:
            possible = possible_accounts(cur)
            possible_ids = {a["index"] for a in possible}
            other_unpaid = [a for a in accounts if a["index"] not in possible_ids]
            if possible:
                if len(possible) == 1:
                    a = possible[0]
                    name_lines = [f"可能账户：{a['name']['v'] or ''}"]
                    bank_lines = [f"可能账户：{a['bank']['v'] or ''}"]
                    num_lines = [f"可能账户：{a['number']['v'] or ''}"]
                else:
                    name_lines = [f"可能账户 {k}：{a['name']['v'] or ''}" for k, a in enumerate(possible, 1)]
                    bank_lines = [f"可能账户 {k}：{a['bank']['v'] or ''}" for k, a in enumerate(possible, 1)]
                    num_lines = [f"可能账户 {k}：{a['number']['v'] or ''}" for k, a in enumerate(possible, 1)]
                note = "以下为原单上可能的收款账户"
            else:
                name_lines, bank_lines, num_lines = [], [], []
                note = "原单未列收款账户"
            payee_lines = ["收款账户待确认"]
            desc_lines = [
                format_payment_relation(
                    sp["payer"], None, pay.get("items"), pay["amount"], cur, pending_account=True, note=note,
                )
            ]
            for a in other_unpaid:
                cur_label = _acct_currency_label(a)
                holder = (a.get("name") or {}).get("v") or "原单未注明户名"
                bank = (a.get("bank") or {}).get("v") or ""
                number = (a.get("number") or {}).get("v") or ""
                prefix = f"其他账户（{cur_label}）：" if cur_label else "其他账户："
                payee_lines.append(f"其他账户：{holder}（{cur_label}）" if cur_label else f"其他账户：{holder}")
                name_lines.append(prefix + holder)
                bank_lines.append(prefix + bank)
                num_lines.append(prefix + number)
                desc_lines.append(f"{holder}（{cur_label} 账户）：本次不付款" if cur_label else f"{holder}：本次不付款")
            return [
                "\n".join(payee_lines),
                "\n".join(name_lines) or None,
                "\n".join(bank_lines) or None,
                "\n".join(num_lines) or None,
                None,
                "\n".join(desc_lines),
            ]
        acct = acct_by_idx.get(idx)
        payee = pay.get("payee") or (acct["name"]["v"] if acct else None)
        acct_name = acct["name"]["v"] if acct else payee
        bank = acct["bank"]["v"] if acct else None
        number = acct["number"]["v"] if acct else None
        if not unpaid_accounts:
            notes = []
            if not payee:
                notes.append(f"原单未注明户名，账号 {number}" if number else "原单未注明户名")
            if acct and acct.get("currency_defaulted"):
                notes.append("CNY，原件未注明")
            desc = format_payment_relation(
                sp["payer"], payee, pay.get("items"), pay["amount"], cur if multi_currency else None,
                note="；".join(notes) or None,
            )
            return [payee, acct_name, bank, number, float(Decimal(pay["amount"])), desc]
        display_holder = payee or "原单未注明户名"
        cur_label = _acct_currency_label(acct) or cur or ""
        payees = [f"1. {display_holder}（{cur_label}）" if cur_label else f"1. {display_holder}"]
        acct_names = [f"1. {display_holder}"]
        banks = [f"1. {bank or ''}"]
        numbers = [f"1. {number or ''}"]
        if payee:
            paid_label = f"{payee}（{cur_label} 账户）" if cur_label else payee
            desc_1 = "1. " + format_payment_relation(
                sp["payer"], paid_label, pay.get("items"), pay["amount"], cur if multi_currency else None,
            )
        else:
            note_parts = ["原单未注明户名"]
            if cur_label:
                note_parts.append(f"{cur_label} 账户")
            if number:
                note_parts.append(f"账号 {number}")
            desc_1 = "1. " + format_payment_relation(
                sp["payer"], None, pay.get("items"), pay["amount"], cur if multi_currency else None,
                note="，".join(note_parts),
            )
        descs = [desc_1]
        _append_unpaid_accounts(2, unpaid_accounts, payees, acct_names, banks, numbers, descs)
        return [
            "\n".join(payees),
            "\n".join(acct_names),
            "\n".join(banks),
            "\n".join(numbers),
            float(Decimal(pay["amount"])),
            "\n".join(descs),
        ]

    # 多条付款拆分（多抬头、多币种或多收款账户）
    distinct_indices = {pay.get("account_index") for _, pay in entries}
    if len(distinct_indices) == 1 and next(iter(distinct_indices)) is not None:
        idx = next(iter(distinct_indices))
        acct = acct_by_idx.get(idx)
        payee = entries[0][1].get("payee") or (acct["name"]["v"] if acct else None)
        acct_name = acct["name"]["v"] if acct else payee
        bank = acct["bank"]["v"] if acct else None
        number = acct["number"]["v"] if acct else None
        cur_label = _acct_currency_label(acct)
        same_payer = len({sp["payer"] for sp, _ in entries}) == 1
        amt_lines = []
        desc_lines = []
        notes = []
        if not payee:
            notes.append(f"原单未注明户名，账号 {number}" if number else "原单未注明户名")
        if acct and acct.get("currency_defaulted"):
            notes.append("CNY，原件未注明")
        note_text = "；".join(notes) or None
        for sp, pay in entries:
            cur = sp.get("currency")
            if same_payer and multi_currency:
                amt_lines.append(f"{cur} {_money(pay['amount'])}")
            elif multi_currency:
                amt_lines.append(f"{sp['payer']}：{cur} {_money(pay['amount'])}")
            else:
                amt_lines.append(f"{sp['payer']}：{_money(pay['amount'])}")
            paid_label = (f"{payee}（{cur_label} 账户）" if (payee and unpaid_accounts and cur_label) else payee)
            desc_lines.append(
                format_payment_relation(
                    sp["payer"], paid_label, pay.get("items"), pay["amount"], cur if multi_currency else None,
                    note=note_text if not (payee and unpaid_accounts and cur_label) else None,
                )
            )
        if not unpaid_accounts:
            return [payee, acct_name, bank, number, "\n".join(amt_lines), "\n".join(desc_lines)]
        display_holder = payee or "原单未注明户名"
        payees = [f"1. {display_holder}（{cur_label}）" if cur_label else f"1. {display_holder}"]
        acct_names = [f"1. {display_holder}"]
        banks = [f"1. {bank or ''}"]
        numbers = [f"1. {number or ''}"]
        descs = [f"1. {'；'.join(desc_lines)}"]
        _append_unpaid_accounts(2, unpaid_accounts, payees, acct_names, banks, numbers, descs)
        return [
            "\n".join(payees),
            "\n".join(acct_names),
            "\n".join(banks),
            "\n".join(numbers),
            "\n".join(amt_lines),
            "\n".join(descs),
        ]

    payees, acct_names, banks, numbers, amounts, descs = [], [], [], [], [], []
    any_confirmed = any(pay.get("account_index") is not None for _, pay in entries)
    emitted_indices = set(used_indices)
    for seq, (sp, pay) in enumerate(entries, 1):
        cur = sp.get("currency")
        idx = pay.get("account_index")
        if idx is None:
            payees.append(f"{seq}. 收款账户待确认")
            possible = possible_accounts(cur)
            if possible:
                for k, a in enumerate(possible, 1):
                    emitted_indices.add(a["index"])
                    prefix = f"{seq}.{k} 可能账户：" if len(possible) > 1 else f"{seq}. 可能账户："
                    acct_names.append(prefix + (a["name"]["v"] or ""))
                    banks.append(prefix + (a["bank"]["v"] or ""))
                    numbers.append(prefix + (a["number"]["v"] or ""))
                note = "以下为原单上可能的收款账户"
            else:
                note = "原单未列收款账户"
            if any_confirmed:
                amounts.append(f"{seq}. （待确认）")
            descs.append(
                format_payment_relation(
                    sp["payer"], None, pay.get("items"), pay["amount"], cur, pending_account=True, note=note,
                )
            )
        else:
            acct = acct_by_idx.get(idx)
            payee = pay.get("payee") or (acct["name"]["v"] if acct else None)
            number = acct["number"]["v"] if acct else None
            cur_label = _acct_currency_label(acct) or cur or ""
            display_holder = payee or "原单未注明户名"
            notes = []
            if not payee:
                notes.append(f"原单未注明户名，账号 {number}" if number else "原单未注明户名")
            if acct and acct.get("currency_defaulted"):
                notes.append("CNY，原件未注明")
            payees.append(f"{seq}. {display_holder}（{cur_label}）" if cur_label else f"{seq}. {display_holder}")
            acct_names.append(f"{seq}. {display_holder}")
            banks.append(f"{seq}. {(acct['bank']['v'] if acct else '') or ''}")
            numbers.append(f"{seq}. {number or ''}")
            amt_label = f"{cur} {_money(pay['amount'])}" if multi_currency else _money(pay["amount"])
            amounts.append(f"{seq}. {amt_label}")
            paid_label = f"{payee}（{cur_label} 账户）" if (payee and cur_label) else payee
            descs.append(
                format_payment_relation(
                    sp["payer"], paid_label, pay.get("items"), pay["amount"], cur if multi_currency else None,
                    note="；".join(notes) or None if not (payee and cur_label) else None,
                )
            )
    remaining_unpaid = [a for a in accounts if a["index"] not in emitted_indices]
    if remaining_unpaid:
        _append_unpaid_accounts(len(entries) + 1, remaining_unpaid, payees, acct_names, banks, numbers, descs)
    return [
        "\n".join(payees) or None,
        "\n".join(acct_names) or None,
        "\n".join(banks) or None,
        "\n".join(numbers) or None,
        ("\n".join(amounts) if any_confirmed else None),
        "\n".join(descs) or None,
    ]


def _part4_values(bill, item, files_by_id, ship_ids):
    """完整数据页末尾 4 列：通俗写法的原件来源位置，不出现任何内部编号。"""
    bill_no_ref = (bill.get("bill_no") or {}).get("ref")
    if bill_no_ref == "文件名":
        bill_no_loc = f"《{bill['source_name']}》文件名"
    else:
        bill_no_loc = format_ref(bill_no_ref, files_by_id, shipment_file_ids=ship_ids) or None

    fee_refs = _item_origin_refs(item)
    fee_loc = format_refs(fee_refs, files_by_id, shipment_file_ids=ship_ids)
    comp_parts = []
    for comp in item.get("components") or ():
        pos = format_ref(comp.get("ref"), files_by_id, shipment_file_ids=ship_ids)
        if pos:
            comp_parts.append(f"含{comp['name']}：{pos}")
    fee_loc_full = "；".join(s for s in (fee_loc, "；".join(comp_parts)) if s) or None

    matches = _matches_for_item(bill, item)
    ship_parts = []
    for m in matches:
        row_text = format_ref(m.get("row_ref"), files_by_id, shipment_file_ids=ship_ids)
        src_ref = m.get("source_ref")
        if src_ref == "文件名":
            src_text = "文件名"
        else:
            src_text = format_ref(src_ref, files_by_id, current_file_id=bill["bill_id"], shipment_file_ids=ship_ids)
        if row_text:
            ship_parts.append(f"{row_text}（原单依据：{src_text}）" if src_text else row_text)
    ship_loc = "\n".join(dict.fromkeys(ship_parts)) or None

    acct_refs = []
    for a in bill.get("accounts") or ():
        for k in ("name", "bank", "number"):
            ref = (a.get(k) or {}).get("ref")
            if ref:
                acct_refs.append(ref)
    acct_loc = format_refs(acct_refs, files_by_id, shipment_file_ids=ship_ids) or None
    return [bill_no_loc, fee_loc_full, ship_loc, acct_loc]


def _set_cell_value(cell, value):
    cell.value = value
    if isinstance(value, str):
        cell.data_type = "s"


def _merge_band(ws, row, c1, c2, text, *, font, fill, align):
    if c2 < c1:
        return
    for col in range(c1, c2 + 1):
        cell = ws.cell(row, col)
        cell.font = font
        if fill is not None:
            cell.fill = fill
        cell.alignment = align
    _set_cell_value(ws.cell(row, c1), text)
    if c2 > c1:
        ws.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)


def _build_detail_sheet(ws, candidate, files_by_id, ship_ids, ship_columns, *, full, anchors):
    bills = candidate.get("bills") or []
    p1_cols = FULL_PART1_COLUMNS if full else PART1_COLUMNS
    p1_n = len(p1_cols)
    p2_n = 1 + len(ship_columns)
    p3_n = len(PART3_COLUMNS)
    p4_n = len(PART4_COLUMNS) if full else 0

    p2 = 1 + p1_n
    p3 = p2 + p2_n
    p4 = p3 + p3_n
    total = p4 + p4_n - 1

    headers = [name for name, _ in p1_cols]
    widths = [w for _, w in p1_cols]
    headers.append("出货记录｜行号")
    widths.append(13)
    for col_info in ship_columns:
        headers.append(f"出货记录｜{col_info['name']}")
        widths.append(_SHIP_COLUMN_WIDTHS.get(col_info["name"], 18))
    for name, w in PART3_COLUMNS:
        headers.append(name)
        widths.append(w)
    if full:
        for name, w in PART4_COLUMNS:
            headers.append(name)
            widths.append(w)

    ws.views.sheetView[0].showGridLines = False
    for c, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(c)].width = w

    if not full and p2_n:
        for c in range(p2, p3):
            dim = ws.column_dimensions[get_column_letter(c)]
            dim.hidden = True
            dim.outlineLevel = 1
        ws.column_dimensions[get_column_letter(p3)].collapsed = True
        ws.column_dimensions.max_outline = 1
        ws.sheet_format.outlineLevelCol = 1
        ws.sheet_properties.outlinePr.summaryRight = True

    align_mid_left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    align_mid_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_top_left = Alignment(horizontal="left", vertical="top", wrap_text=True)
    align_top_center = Alignment(horizontal="center", vertical="top", wrap_text=True)
    align_top_right = Alignment(horizontal="right", vertical="top", wrap_text=True)

    # 第 1 行：分区大标题（按冻结线 E/F 分段合并，不跨冻结线）
    ws.row_dimensions[1].height = 36.0
    title_text = "本批货代费用核对明细（完整数据）" if full else "本批货代费用核对明细"
    _merge_band(ws, 1, 1, 5, title_text, font=_FONT_TITLE, fill=_FILL_P1_BAR, align=align_mid_left)
    _merge_band(ws, 1, 6, p1_n, "原单收费与逐项核对", font=_FONT_SUB_BANNER, fill=_FILL_P1_BAR, align=align_mid_left)
    _merge_band(ws, 1, p2, p3 - 1, "对应出货记录", font=_FONT_PART_BANNER, fill=_FILL_P2_BAR, align=align_mid_left)
    _merge_band(ws, 1, p3, p4 - 1, "付款信息", font=_FONT_PART_BANNER, fill=_FILL_P3_BAR, align=align_mid_left)
    if full:
        _merge_band(ws, 1, p4, total, "来源位置", font=_FONT_PART_BANNER, fill=_FILL_P4_BAR, align=align_mid_left)

    # 第 2 行：日期与分区说明（无批次编号、无“候选”等禁词）
    doc_date = candidate.get("document_date") or ""
    p1_note = (
        "每行填全全部信息，第二部分完整展开，便于筛选、排序和回查。"
        "实付被驳回、改付或与外厂分担时，请修改“本行我方承担额（原币）”，可改为 0；"
        "“原单金额”保留原单原额，不要改。改这一栏不会改动已生成的请款单。"
        if full
        else "一笔收费一行，同单各行相邻；同单相同信息仅在首行显示。"
    )
    ws.row_dimensions[2].height = (
        max(24.0, _est_height([p1_note], [sum(widths[5:p1_n])], floor=24.0))
        if full
        else 24.0
    )
    p2_note = (
        "按出货记录原表头和原顺序完整展开。"
        if full
        else "按出货记录原表头和原顺序保留；默认折叠，可点右侧“+”展开查看。"
    )
    _merge_band(ws, 2, 1, 5, f"日期：{doc_date}" if doc_date else "", font=_FONT_NOTE, fill=None, align=align_mid_left)
    _merge_band(ws, 2, 6, p1_n, p1_note, font=_FONT_NOTE, fill=None, align=align_mid_left)
    _merge_band(ws, 2, p2, p3 - 1, p2_note, font=_FONT_NOTE, fill=None, align=align_mid_left)
    _merge_band(ws, 2, p3, p4 - 1, "按原单实际付款与收款关系列示；户名、开户行和账号照原单抄，不含栏名和币种标注。", font=_FONT_NOTE, fill=None, align=align_mid_left)
    if full:
        _merge_band(ws, 2, p4, total, "仅完整数据页：通俗写法的原件来源位置，便于核对回查。", font=_FONT_NOTE, fill=None, align=align_mid_left)

    # 第 3 行：批次汇总条（不跨冻结线 E/F）
    ws.row_dimensions[3].height = 26.0
    all_items = [it for b in bills for it in b.get("items") or ()]
    n_ok = sum(1 for it in all_items if not it.get("tax_line") and it.get("conclusion") == "OK")
    n_no = sum(1 for it in all_items if not it.get("tax_line") and it.get("conclusion") == "NO")
    n_pending = sum(1 for it in all_items if not it.get("tax_line") and it.get("conclusion") == "待核")
    for c in range(1, p1_n + 1):
        cell = ws.cell(3, c)
        cell.fill = _FILL_SUMMARY
        cell.font = _FONT_SUMMARY
        cell.alignment = align_mid_left
    _set_cell_value(ws.cell(3, 1), "原单数")
    ws.cell(3, 2).value = len(bills)
    ws.cell(3, 2).font = _FONT_SUMMARY_BOLD
    _set_cell_value(ws.cell(3, 3), "收费行数")
    ws.cell(3, 4).value = len(all_items)
    ws.cell(3, 4).font = _FONT_SUMMARY_BOLD
    _set_cell_value(ws.cell(3, 5), f"OK {n_ok} / NO {n_no} / 待核 {n_pending}")
    _merge_band(ws, 3, 6, 7, "本批请款总额", font=_FONT_SUMMARY, fill=_FILL_SUMMARY, align=align_mid_left)
    totals_text = "　｜　".join(f"{c} {_money(v)}" for c, v in (candidate.get("totals") or {}).items()) or "无金额"
    _merge_band(ws, 3, 8, 14, totals_text, font=_FONT_SUMMARY_BOLD, fill=_FILL_SUMMARY, align=align_mid_left)

    # 第 4 行：留白分隔
    ws.row_dimensions[4].height = 8.0

    # 第 5 行：分区子标题（不跨冻结线 E/F）
    ws.row_dimensions[5].height = 26.0
    _merge_band(ws, 5, 1, 5, "第一部分｜原单与审核", font=_FONT_BAND, fill=_FILL_P1_BAR, align=align_mid_left)
    _merge_band(ws, 5, 6, p1_n, "收费明细与核对结果", font=_FONT_BAND, fill=_FILL_P1_BAR, align=align_mid_left)
    _merge_band(ws, 5, p2, p3 - 1, "第二部分｜对应出货记录全部原字段", font=_FONT_BAND, fill=_FILL_P2_BAR, align=align_mid_left)
    _merge_band(ws, 5, p3, p4 - 1, "第三部分｜付款信息", font=_FONT_BAND, fill=_FILL_P3_BAR, align=align_mid_left)
    if full:
        _merge_band(ws, 5, p4, total, "来源位置", font=_FONT_BAND, fill=_FILL_P4_BAR, align=align_mid_left)

    # 第 6 行：表头
    ws.row_dimensions[HDR_ROW].height = 40.0
    header_center_cols = {1, 6, 9, 14, 15} if full else {1, 6, 9, 13, 14}
    for c, header in enumerate(headers, 1):
        cell = ws.cell(HDR_ROW, c)
        _set_cell_value(cell, header)
        cell.font = _FONT_HDR
        cell.border = _BORDER_HDR
        cell.alignment = align_mid_center if c in header_center_cols else align_mid_left
        if c < p2:
            cell.fill = _FILL_P1_HDR
        elif c < p3:
            cell.fill = _FILL_P2_HDR
        elif c < p4:
            cell.fill = _FILL_P3_HDR
        else:
            cell.fill = _FILL_P4_HDR

    # 数据列格式集合（1-based）
    money_cols = {10, 11, 12, p3 + 5} if full else {10, 11, p3 + 5}
    qty_cols = {13} if full else {12}
    center_cols = {1, 6, 9, 14, 15} if full else {1, 6, 9, 13, 14}
    text_cols = {2, 3, 4, 5, 6, p3, p3 + 4, *range(p2, p3)}

    # 第 7 行起：逐笔收费写行
    row_idx = FIRST
    for bill_seq, bill in enumerate(bills, 1):
        items = bill.get("items") or []
        if not items:
            if not full:
                anchors[bill["bill_id"]] = row_idx
            continue
        bill_notices, item_notices = _split_bill_notices(bill)
        payment_rest = _bill_payment_cells(bill)
        source_total = _source_total_value(bill, files_by_id, ship_ids)
        same_currency = len({it.get("currency") for it in items}) <= 1
        payers_vary = len({tuple(_payers_for_item(bill, it)) for it in items}) > 1
        bill_payers = "、".join(
            dict.fromkeys(sp["payer"] for sp in bill.get("payment_splits") or () if sp.get("payer"))
        ) or "、".join(bill.get("payers") or ())
        item_matches_list = [_matches_for_item(bill, it) for it in items]
        item_invs = []
        item_pis = []
        item_part2s = []
        for it, m_list in zip(items, item_matches_list):
            invs, pis = _item_invoices_and_pis(bill, it, m_list)
            item_invs.append("、".join(invs) or None)
            item_pis.append("、".join(pis) or None)
            item_part2s.append(tuple(_part2_values(m_list, ship_columns)))
        inv_vary = len(set(item_invs)) > 1
        pi_vary = len(set(item_pis)) > 1
        part2_vary = len(set(item_part2s)) > 1
        bill_no_text = (bill.get("bill_no") or {}).get("v") or None

        for idx, item in enumerate(items):
            is_first = idx == 0
            show_bill = full or is_first
            if not full and is_first:
                anchors[bill["bill_id"]] = row_idx

            if show_bill:
                row_notices = _format_notice_lines(bill_notices + item_notices.get(item["item_id"], []))
            else:
                row_notices = _format_notice_lines(item_notices.get(item["item_id"], []))

            origins = format_refs(
                _item_origin_refs(item),
                files_by_id,
                current_file_id=bill["bill_id"],
                shipment_file_ids=ship_ids,
            ) or None
            basis_text = format_basis_refs(item.get("basis_refs"), files_by_id) or None
            opinion = _opinion_text(bill, item, files_by_id, ship_ids)
            conclusion = "" if item.get("tax_line") else (item.get("conclusion") or "")

            amount_val = float(Decimal(item["amount"])) if item.get("amount") not in (None, "") else None
            price_val = float(Decimal(item["unit_price"])) if item.get("unit_price") not in (None, "") else None
            qty_val = float(Decimal(item["quantity"])) if item.get("quantity") not in (None, "") else None

            p1_vals = [
                bill_seq if show_bill else None,
                bill.get("vendor_short") if show_bill else None,
                bill_no_text if show_bill else None,
                item_invs[idx] if (show_bill or inv_vary) else None,
                item_pis[idx] if (show_bill or pi_vary) else None,
                item.get("currency") if (show_bill or not same_currency) else None,
                source_total if show_bill else None,
                item.get("raw_name"),
                item.get("category"),
                amount_val,
                *([_our_share_for_item(bill, item)] if full else ()),
                price_val,
                qty_val,
                item.get("display_unit"),
                conclusion,
                opinion,
                basis_text,
                row_notices,
                origins,
                bill.get("source_name") if show_bill else None,
            ]
            p2_vals = list(item_part2s[idx]) if (show_bill or part2_vary) else [None] * p2_n
            if payers_vary:
                payer_cell = "、".join(_payers_for_item(bill, item)) or None
            else:
                payer_cell = (bill_payers or None) if show_bill else None
            p3_vals = [payer_cell, *(payment_rest if show_bill else [None] * 6)]
            row_vals = [*p1_vals, *p2_vals, *p3_vals]
            if full:
                row_vals.extend(_part4_values(bill, item, files_by_id, ship_ids))

            border = _BORDER_BILL_FIRST if (is_first and row_idx > FIRST) else _BORDER_ROW
            for c, val in enumerate(row_vals, 1):
                cell = ws.cell(row_idx, c)
                _set_cell_value(cell, val)
                cell.font = _FONT_DATA
                cell.fill = _FILL_WHITE
                cell.border = border
                if c in money_cols and isinstance(val, (int, float)):
                    cell.number_format = MONEY
                    cell.alignment = align_top_right
                elif c == 7 and isinstance(val, (int, float)):
                    cell.number_format = MONEY
                    cell.alignment = align_top_right
                elif c in qty_cols and isinstance(val, (int, float)):
                    cell.alignment = align_top_right
                elif c in center_cols:
                    cell.alignment = align_top_center
                    if c in text_cols and val is not None:
                        cell.number_format = "@"
                else:
                    cell.alignment = align_top_left
                    if c in text_cols and val is not None:
                        cell.number_format = "@"

            ws.row_dimensions[row_idx].height = _est_height(row_vals, widths, floor=26.0)
            row_idx += 1

    last_row = max(row_idx - 1, FIRST)
    ws.freeze_panes = f"F{FIRST}"
    ws.auto_filter.ref = f"A{HDR_ROW}:{get_column_letter(total)}{last_row}"
    conc_col = get_column_letter(15 if full else 14)
    conc_rng = f"{conc_col}{FIRST}:{conc_col}{last_row}"
    ws.conditional_formatting.add(conc_rng, FormulaRule(formula=[f'{conc_col}{FIRST}="NO"'], fill=NO_FILL))
    ws.conditional_formatting.add(conc_rng, FormulaRule(formula=[f'{conc_col}{FIRST}="OK"'], fill=OK_FILL))


def _build_overview(ws, candidate, anchors):
    overview_widths = (7, 19, 22, 22, 17, 24, 14, 8, 13, 13, 13, 14, 11, 42, 51, 63)
    _layout_overview(ws, overview_widths)
    write_overview = partial(_write, ws, overview_widths)
    write_overview(["本批货代费用核对明细"], heading=True, merge_last_to=len(overview_widths))
    overview_two_col = (3, len(overview_widths) - 3)
    if candidate.get("excluded_bills"):
        write_overview(["未输出原单", "原因和处理办法"], heading=True, spans=overview_two_col)
        for bill in candidate["excluded_bills"]:
            text = f"重要｜{excluded_message(bill)}\n{excluded_action(bill)}"
            write_overview([bill["source_name"], text], spans=overview_two_col)
    if (candidate.get("basis") or {}).get("failed"):
        write_overview(["没有用上的收费标准", "影响和处理办法"], heading=True, spans=overview_two_col)
        write_overview(["\n".join(candidate["basis"]["failed"]), candidate["basis"]["failed_text"]], spans=overview_two_col)
    totals_str = "、".join(f"{c} {_money(v)}" for c, v in (candidate.get("totals") or {}).items())
    write_overview(["本批请款总额", totals_str], spans=overview_two_col)
    head = write_overview(
        [
            "序号", "货代单据号／参考号", "出账单位", "收款方", "销售 Invoice", "PI", "付款抬头", "币种",
            "原单金额", "非报关金额", "报关金额", "查看明细", "审核结论", "重点提示",
            "有据差异与议价依据", "原文件名",
        ],
        heading=True,
    )
    ws.freeze_panes = f"A{head + 1}"
    first_data = head + 1
    for i, b in enumerate(candidate.get("bills") or (), 1):
        notices = merge(b.get("bill_notices") or [])
        for currency, amount in (b.get("amounts") or {None: None}).items():
            fees = [f for f in b.get("items") or () if f.get("currency") == currency]
            totals = [
                sum((Decimal(f["amount"]) for f in fees if f.get("category") == cat), Decimal(0))
                for cat in ("非报关", "报关")
            ]
            advice = [f"{f['raw_name']}：{f['opinion']}" for f in fees if f.get("conclusion") == "NO"]
            link_text = f"查看第 {i} 单"
            row = write_overview(
                [
                    i,
                    (b.get("bill_no") or {}).get("v"),
                    b.get("vendor_short"),
                    "、".join(dict.fromkeys(a["name"]["v"] for a in b.get("accounts") or () if a["name"]["v"])),
                    "、".join(b.get("invoices") or ()),
                    "、".join(b.get("pis") or ()),
                    "、".join(b.get("payers") or ()),
                    currency,
                    Decimal(amount) if amount is not None else None,
                    *totals,
                    link_text,
                    b.get("conclusion"),
                    "\n".join(full_text(n) for n in notices if n["level"] == "重要"),
                    "\n".join(advice),
                    b.get("source_name"),
                ],
                money_columns=(9, 10, 11),
                text_columns=(2, 5, 6),
            )
            ws.cell(row, 13).alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
            cell = ws.cell(row, 12)
            cell.alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
            anchor = anchors.get(b["bill_id"], FIRST)
            cell.hyperlink = Hyperlink(ref=cell.coordinate, location=f"'{DETAIL}'!A{anchor}", display=link_text)
            cell.font = _FONT_LINK
    if ws.max_row >= first_data:
        conc_rng = f"M{first_data}:M{ws.max_row}"
        ws.conditional_formatting.add(conc_rng, FormulaRule(formula=[f'M{first_data}="NO"'], fill=NO_FILL))
        ws.conditional_formatting.add(conc_rng, FormulaRule(formula=[f'M{first_data}="OK"'], fill=OK_FILL))
    ws.print_area = f"A1:P{ws.max_row}"
    ws.print_title_rows = f"{head}:{head}"


def _audit(candidate, name):
    wb = Workbook()
    ws_overview = wb.active
    ws_overview.title = OVERVIEW
    ws_detail = wb.create_sheet(DETAIL)
    ws_full = wb.create_sheet(FULL_DATA)

    files_by_id, ship_ids = _file_maps(candidate)
    ship_columns = _shipment_columns(candidate.get("bills") or ())
    anchors = {}
    _build_detail_sheet(ws_detail, candidate, files_by_id, ship_ids, ship_columns, full=False, anchors=anchors)
    _build_detail_sheet(ws_full, candidate, files_by_id, ship_ids, ship_columns, full=True, anchors=anchors)
    _build_overview(ws_overview, candidate, anchors)
    wb.active = 0

    output = BytesIO()
    wb.save(output)
    wb.close()
    return RenderedFile(name, output.getvalue()), anchors


def render_all_outputs(candidate):
    months = month_range(day for b in candidate["bills"] for day in b["load_dates"]) or "年月未明"
    name = f"货代费用核对明细 {months}.xlsx"
    audit, anchors = _audit(candidate, name)
    return RenderedOutputs(audit, render_payment_requests(candidate, name, anchors))
