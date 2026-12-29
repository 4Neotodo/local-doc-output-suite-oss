"""明细表渲染：本批次概览、费用核对明细、完整数据（human_spec §6）。

只读候选数据（candidate.schema.json），不调用模型；全部数值由程序算出后写入，不留公式。
金额以 Decimal 计：按币种合计取各费用项原金额，共享费只出现在承载行，内含构成只作说明、不再相加。
"""
from __future__ import annotations

import io
import re
from copy import copy
from datetime import date
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, PatternFill
from openpyxl.utils import get_column_letter as L, range_boundaries
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink

from . import facts, issue_groups
from .prereview import weight_unit_text
from .allocation import account_title
from .facts import parse_ref

TEMPLATE = Path(__file__).with_name("templates") / "本批次月结费用核对明细表_模板.xlsx"
S_OV, S_SHOW, S_FULL = "本批次概览", "费用核对明细", "完整数据"
FEE_COLS = ["拖车费", "过磅费", "报关费", "打单／约柜费", "杂费", "其他费用"]
P1_N, P3_N = 26, 11  # 第一部分、第三部分列数（模板固定）
HDR_ROW, FIRST = 6, 7
NO_FILL = PatternFill("solid", bgColor="FFFBEDED")
OK_FILL = PatternFill("solid", bgColor="FFE6F4EB")
INTERNAL = ["原文件名", "原件位置", "金额出处", "出货记录对应情况", "核对依据", "核对问题"]

_SHIP_STATUS_LABELS = {"对应": "已对应", "候选": "可能对应", "未对应": "未对应"}
_TAG_SENTENCES = {
    "缺计费依据": "没有找到计费依据",
    "依据待复核": "智能服务判为成立但没有给出依据，需人工复核",
    "未取得审核结论": "未取得审核结论，需人工复核",
    "价格差异": "账单金额与计价标准不一致",
    "规则冲突": "适用的计价规则之间存在冲突",
    "重量单位未明": "货重未标明单位，无法核对超重计费",
    "规则未明": "计价规则存在未明确条件，无法核对",
    "收款账户未明": "收款账户未写明，需核对确认",
    "资料差异": "账单与出货记录或基础资料不一致",
}
_PDF_PAGE = re.compile(r"^第(\d+)页$")
_WORD_TABLE = re.compile(r"^表格(\d+)$")
_WORD_RC = re.compile(r"^R(\d+)C(\d+)$")


def generated_time_text(candidate: dict) -> str:
    """将结果生成时间格式化为 YYYY-MM-DD HH:MM，供明细表三张工作表与请款单共用。"""
    raw = str((candidate.get("batch") or {}).get("generated_at") or "").strip()
    if len(raw) >= 16 and raw[10] in ("T", " "):
        return f"{raw[:10]} {raw[11:16]}"
    return raw or "时间未明"


def format_rule_summary(rule_id: str, rules_map: dict[str, dict]) -> str:
    """整理稿规则号加简短摘要（与请款单 §7.1 一致）。"""
    r = rules_map.get(rule_id)
    if not r:
        return rule_id
    scope = str(r.get("scope") or "").strip().rstrip("。；，")
    standard = str(r.get("standard") or "").strip().split("。")[0].rstrip("；，")
    return f"{rule_id} {r.get('fee') or ''}" + (f"（{scope}）" if scope else "") + (f"：{standard}" if standard else "")


def _ship_status_label(status: str) -> str:
    return _SHIP_STATUS_LABELS.get(status, status)


def _ref_row_num(ref: str) -> int | None:
    try:
        parsed = parse_ref(ref)
    except ValueError:
        return None
    if facts._ROW.fullmatch(parsed.position):
        return int(parsed.position)
    if m := facts._SPLIT_CELL.fullmatch(parsed.position):
        return int(m[2])
    if facts._RANGE.fullmatch(parsed.position):
        start_cell = parsed.position.split(":", 1)[0]
        if m := facts._SPLIT_CELL.fullmatch(start_cell):
            return int(m[2])
    return None


def _clean_header(value: object) -> str | None:
    if value is None:
        return None
    text = " ".join(part.strip() for part in str(value).splitlines() if part.strip()).strip()
    return text or None


def build_column_lookup(candidate: dict | None = None, *, fact_book=None, shipment_header_row: str | None = None) -> dict:
    """只从已有依据提取栏名，不猜表头：
    1. 账单费用格：取识别结果里该费用的原费用名称（item）；
    2. 出货记录：取已由出货关联核对的表头行（table.header_row）。
    """
    cell_headers: dict[str, str] = {}
    ship_bounds: dict[tuple[str, str], int] = {}
    ship_headers: dict[tuple[str, str, str], str] = {}

    for row in (candidate or {}).get("rows") or ():
        for fee in row.get("fees") or ():
            ref = fee.get("amount_ref")
            item_name = str(fee.get("item") or "").strip()
            if not isinstance(ref, str) or not item_name:
                continue
            try:
                parsed = parse_ref(ref)
            except ValueError:
                continue
            if not parsed.comment and facts._SPLIT_CELL.fullmatch(parsed.position):
                cell_headers[ref] = item_name

    shipment = (candidate or {}).get("shipment") or {}
    ship_id = shipment.get("file_id")
    if fact_book is not None and shipment_header_row and ship_id:
        try:
            hp = parse_ref(shipment_header_row)
        except ValueError:
            hp = None
        if hp is not None and hp.file_id == ship_id:
            hdr_row = _ref_row_num(shipment_header_row)
            if hdr_row is not None:
                norm_header = f"{hp.file_id}!{hp.area}!{hdr_row}"
                covered = fact_book.covered(norm_header)
                if covered:
                    ship_bounds[(hp.file_id, hp.area)] = hdr_row
                    for cell_ref in covered:
                        cp = parse_ref(cell_ref)
                        cm = facts._SPLIT_CELL.fullmatch(cp.position)
                        text = _clean_header(fact_book.value(cell_ref))
                        if cm and text:
                            ship_headers[(hp.file_id, hp.area, cm[1])] = text

    return {"cell_headers": cell_headers, "ship_bounds": ship_bounds, "ship_headers": ship_headers}


def _lookup_column_name(col_lookup: dict | None, ref: str, parsed: facts.Ref, col_letter: str, row_num: int) -> str | None:
    if not col_lookup:
        return None
    base_ref = ref[:-len(facts.COMMENT_SUFFIX)] if parsed.comment else ref
    if base_ref in col_lookup.get("cell_headers", {}):
        return col_lookup["cell_headers"][base_ref]
    hdr_row = col_lookup.get("ship_bounds", {}).get((parsed.file_id, parsed.area))
    if hdr_row is not None and row_num > hdr_row:
        return col_lookup.get("ship_headers", {}).get((parsed.file_id, parsed.area, col_letter))
    return None


def _fallback_ref_text(
    ref: str,
    files_by_id: dict[str, dict] | None = None,
    *,
    source_name: str | None = None,
    is_shipment: bool = False,
) -> str:
    """位置无法解析时只写《原文件名》，不拼出内部编号。"""
    name = source_name or ""
    if not name and isinstance(ref, str) and files_by_id:
        head = re.split(r"[!.]", ref, maxsplit=1)[0]
        file_info = files_by_id.get(head) or {}
        name = file_info.get("source_name") or ""
        is_shipment = is_shipment or file_info.get("role") == "出货记录"
    if name:
        return f"《{name}》"
    if is_shipment:
        return "出货记录"
    return "原件位置未明"


def cell_position(position: str) -> str:
    left, top, right, bottom = range_boundaries(position)
    rows = str(top) if top == bottom else f"{top}–{bottom}"
    cols = L(left) if left == right else f"{L(left)}–{L(right)}"
    return f"第 {rows} 行 {cols} 列"


def format_ref(
    ref: str,
    files_by_id: dict[str, dict],
    col_lookup: dict | None = None,
    *,
    source_name: str | None = None,
    with_file: bool = True,
    as_row: bool = False,
) -> str:
    """将内部位置编号（如 F5!生!L7、F2!对账明细(9月)!A9:P9）转换为经办人易懂的原件位置写法。
    拿到的位置无法解析时，只写《原文件名》，绝不拼出内部编号。"""
    if not ref or not isinstance(ref, str):
        return _fallback_ref_text("", files_by_id, source_name=source_name)
    try:
        parsed = parse_ref(ref)
    except ValueError:
        return _fallback_ref_text(ref, files_by_id, source_name=source_name)
    file_info = (files_by_id or {}).get(parsed.file_id) or {}
    file_name = source_name if source_name is not None else (file_info.get("source_name") or "")
    is_shipment = file_info.get("role") == "出货记录"
    file_prefix = f"《{file_name}》" if with_file and file_name else ""
    comment_suffix = "批注" if parsed.comment else ""
    area = parsed.area.strip()
    if not area or area == "?":
        return _fallback_ref_text(ref, files_by_id, source_name=file_name, is_shipment=is_shipment)

    if (m := _PDF_PAGE.fullmatch(parsed.area)) and facts._ROW.fullmatch(parsed.position):
        return f"{file_prefix}第 {m[1]} 页第 {parsed.position} 行{comment_suffix}"
    if parsed.area == "段落" and facts._ROW.fullmatch(parsed.position):
        return f"{file_prefix}第 {parsed.position} 段{comment_suffix}"
    if (mt := _WORD_TABLE.fullmatch(parsed.area)) and (mrc := _WORD_RC.fullmatch(parsed.position)):
        return f"{file_prefix}表格 {mt[1]} 第 {mrc[1]} 行第 {mrc[2]} 列{comment_suffix}"

    if facts._ROW.fullmatch(parsed.position):
        if is_shipment:
            return f"出货记录第 {parsed.position} 行" + comment_suffix
        return f"{file_prefix}工作表“{parsed.area}”第 {parsed.position} 行" + comment_suffix

    prefix = "出货记录" if is_shipment else file_prefix
    if facts._RANGE.fullmatch(parsed.position):
        if as_row:
            row_num = _ref_row_num(ref)
            if is_shipment:
                return f"出货记录第 {row_num} 行" + comment_suffix
            return f"{file_prefix}工作表“{parsed.area}”第 {row_num} 行" + comment_suffix
        return f"{prefix}工作表“{parsed.area}”{cell_position(parsed.position)}{comment_suffix}"

    if m := facts._SPLIT_CELL.fullmatch(parsed.position):
        col_letter, row_num = m[1], int(m[2])
        if as_row:
            if is_shipment:
                return f"出货记录第 {row_num} 行" + comment_suffix
            return f"{file_prefix}工作表“{parsed.area}”第 {row_num} 行" + comment_suffix
        col_name = _lookup_column_name(col_lookup, ref, parsed, col_letter, row_num)
        if col_name:
            if is_shipment:
                return f"出货记录第 {row_num} 行【{col_name}】" + comment_suffix
            return f"{file_prefix}工作表“{parsed.area}”第 {row_num} 行【{col_name}】" + comment_suffix
        return f"{prefix}工作表“{parsed.area}”{cell_position(parsed.position)}{comment_suffix}"

    return _fallback_ref_text(ref, files_by_id, source_name=file_name, is_shipment=is_shipment)


def _dec(v):
    try:
        return Decimal(v) if v not in (None, "") else None
    except InvalidOperation:
        return None


def _money(d):
    return f"{d:,.2f}"


def _num(v):
    """可转数值的原值写数值，否则保留原文。"""
    d = _dec(v)
    return float(d) if d is not None and v not in (None, "") else (v or None)


def _day(v):
    try:
        return date.fromisoformat(v[:10]) if v else None
    except ValueError:
        return None


def _fv(row, key):
    return (row["fields"].get(key) or {}).get("v") or ""


# 只格式化明确给出的年月；账期与装柜日期分别取值。
_MONTH = re.compile(r"(?<!\d)(\d{4})(?:年|[./-]|\s)?(0?[1-9]|1[0-2])(?=月|[./-]|日|\D|$|\d{2}(?!\d))")


def month_range(texts):
    months = sorted({f"{year}{int(month):02d}" for text in texts
                     for year, month in _MONTH.findall(str(text or ""))})
    if months:
        return months[0] if months[0] == months[-1] else f"{months[0]}-{months[-1]}"
    return None


def detail_filename(candidate, existing_names=()):
    period = month_range(bill["period"]["v"] for bill in candidate["bills"]) or "未明"
    stem = f"月结拖车费 审核明细 账期{period}"
    used = {name.casefold() for name in existing_names}
    name = stem + ".xlsx"
    count = 1
    while name.casefold() in used:
        count += 1
        name = f"{stem}_{count}.xlsx"
    return name


def business_value(row, key):
    value = _fv(row, key)
    if value:
        return value
    shipment = row["shipment"]
    return (shipment.get("pi" if key == "order" else key) or {}).get("v") or ""


# ---------------------------------------------------------------- 数据整理

class _Ctx:
    def __init__(self, cand, fact_book=None, shipment_header_row=None):
        self.c = cand
        self.bills = {b["bill_id"]: b for b in cand["bills"]}
        self.files = {f["file_id"]: f for f in cand["files"]}
        self.rules = {r["id"]: r for r in cand.get("rules") or ()}
        self.columns = cand["shipment"]["columns"]
        self.seq_col_index = next((i for i, name in enumerate(self.columns) if str(name).strip() == "序号"), None)
        self.col_lookup = build_column_lookup(cand, fact_book=fact_book, shipment_header_row=shipment_header_row)
        first = {}
        for r in cand["rows"]:
            first.setdefault(r["bill_id"], r["row_id"])
        self.first_row = first
        self.fee_of = {f["fee_id"]: (r, f) for r in cand["rows"] for f in r["fees"]}
        self.row_of = {r["row_id"]: r for r in cand["rows"]}


def _row_label(ctx, row_id):
    """共享费说明里称呼业务行：用原单行号和柜号，不显示内部行编号。"""
    row = ctx.row_of.get(row_id)
    if row is None:
        return "原单另一行"
    row_num = _ref_row_num(row["source_row"])
    if row_num is not None:
        label = f"原单第{row_num}行"
    else:
        bill_file = ctx.files.get(ctx.bills[row["bill_id"]]["file_id"]) or {}
        label = format_ref(row["source_row"], ctx.files, ctx.col_lookup,
                           source_name=bill_file.get("source_name"), with_file=True, as_row=True)
    box = _fv(row, "container")
    return f"{label}（柜号 {box}）" if box else label


def _row_currencies(row):
    cs = []
    for f in row["fees"]:
        v = f["currency"]["v"]
        if v and v not in cs:
            cs.append(v)
    return cs


def _column_amount(row, col):
    totals = {}
    for fee in row["fees"]:
        if fee["col"] == col and fee["amount"] is not None:
            currency = fee["currency"]["v"]
            totals[currency] = totals.get(currency, Decimal(0)) + Decimal(fee["amount"])
    if len(totals) == 1:
        return float(next(iter(totals.values())))
    return "\n".join(f"{currency} {_money(amount)}" for currency, amount in totals.items()) or None


def _part3(ctx, row):
    """账户序号始终在本张原账单内解引用。明细仅列类别金额，不把暂挂首户列为已确定。"""
    accounts = {a["index"]: a for a in ctx.bills[row["bill_id"]]["accounts"]}
    allocations = row["allocations"]
    scopes = row["scopes"]
    split_private = any(f.get("no_tax") for f in row["fees"])
    one_name = bool(accounts) and len({a['name']['v'] for a in accounts.values()}) == 1 and all(
        a['name']['v'] for a in accounts.values())
    by_payer, by_account = {}, {}
    notes = []
    for a in allocations:
        payer = a["payer"] or "付款抬头待定"
        by_payer[payer] = by_payer.get(payer, Decimal(0)) + Decimal(a["amount"])
        if a["share_note"] and a["share_note"] not in notes:
            notes.append(a["share_note"])
        if Decimal(a["amount"]) != 0:
            # 同户可收两类费用。只有同类候选组及明确抬头但未给账号时，须保留额外的分组身份。
            scope = a["scope"] if a["mode"] == "同类多户" and not one_name else None
            unbound_payee = a["payee"] if a["mode"] == "指定" and a["account"] is None else None
            key = (a["mode"], a["account"], tuple(a["candidates"]), a["currency"], scope, unbound_payee)
            by_account.setdefault(key, []).append(a)
    displayed = []
    payees, pay_lines = [], []
    for (mode, index, candidates, currency, scope, payee), items in by_account.items():
        amount = sum((Decimal(a["amount"]) for a in items), Decimal(0))
        if not amount:
            continue
        if mode == "同类多户":
            indexes = [i for i in accounts if i in candidates]
            label = account_title(accounts[indexes[0]]) if indexes else None
            label = '全部费用' if one_name else (label or scope)
            if any(ctx.fee_of[a['fee_id']][1].get('no_tax') for a in items if a['fee_id']):
                label = '私账（不含税）'
            displayed.append((label, indexes, "组内"))
            names = _join(accounts[i]['payee'] or accounts[i]['name']['v'] for i in indexes)
            if len(names) == 1:
                payees.append(f"{names[0]}（账单列了 {len(indexes)} 个账户，没写付到哪个）")
            elif names:
                payees.append('、'.join(names) + '（账单没写付给哪家）')
            else:
                payees.append('收款方没有确定')
            pay_lines.append(f"{label}：{_money(amount)}")
        elif mode == "待指定":
            displayed.append(("", list(candidates), "候选"))
            payees.append("收款方没有确定")
            pay_lines.append(f"待指定账户的金额：{_money(amount)} {currency or ''}".rstrip())
        else:
            acct = accounts.get(index)
            payee = payee or items[0]["payee"] or (acct or {}).get("payee")
            if payee:
                payees.append(payee)
            label = account_title(acct, accounts.values()) if acct else None
            if acct:
                displayed.append((label or "", [index], "确定"))
            if split_private:
                fees = [ctx.fee_of[fid][1] for a in items for fid in a['fee_ids']]
                marker = '私账（不含税）' if any(f.get('no_tax') for f in fees) else ''
                names = '、'.join(_join(f['col'] for f in fees))
                pay_lines.append(f"{payee or '收款方没有确定'}：{marker}{names} {_money(amount)}")
            elif one_name and len(accounts) > 1:
                pay_lines.append(f"全部费用：{_money(amount)}")
            elif label:
                pay_lines.append(f"{label}：{_money(amount)}")
            else:
                names = {}
                for a in items:
                    fee = ctx.fee_of.get(a["fee_id"])
                    name = fee[1]["item"] if fee else a["scope"]
                    names[name] = names.get(name, Decimal(0)) + Decimal(a["amount"])
                pay_lines += [f"{name}：{_money(value)}" for name, value in names.items()]
            if acct and _dec(acct["covers"]["v"]) is not None:
                pay_lines.append(f"（账单该账户合计 {acct['covers']['v']}）")
    numbered = len(displayed) > 1 and all(not label and mode == "确定" for label, _, mode in displayed)

    def account_text(key):
        lines = []
        for n, (label, indexes, mode) in enumerate(displayed, 1):
            if mode == "组内":
                lines.append(f"{label}：")
            for seq, index in enumerate(indexes, 1):
                value = accounts[index][key]["v"] or ""
                if mode == "候选":
                    suffix = "（可能的收款账户）" if key == "name" and value else ""
                    lines.append(f"{seq}. {value}{suffix}")
                elif mode == "组内":
                    lines.append(f"{seq}. {value}")
                else:
                    lines.append((f"{n}. " if numbered else "") + value)
        return "\n".join(lines) or None

    totals = {}
    for scope in scopes:
        amounts = totals.setdefault(scope["currency"], {k: Decimal(0) for k in ("original", "ours", "difference")})
        for k in amounts:
            amounts[k] += Decimal(scope[k])
        desc = (f"{scope['scope']}：原费 {scope['original']}，我方 {scope['ours']}，差额 {scope['difference']}"
                + (f"（明示外厂 {scope['external']}）" if scope["external"] is not None else ""))
        paid_by = {}
        for a in allocations:
            if a["scope_id"] == scope["scope_id"]:
                key = (a["payer"] or "付款抬头待定", a["source"])
                paid_by[key] = paid_by.get(key, Decimal(0)) + Decimal(a["amount"])
        detail = "、".join(f"{who} {value:f}（{source}）" for (who, source), value in paid_by.items())
        notes.append(desc + f" {scope['currency']}" + (f"；{detail}" if detail else ""))

    def scope_total(key):
        if len(totals) == 1:
            return float(next(iter(totals.values()))[key])
        return "\n".join(f"{currency} {_money(v[key])}" for currency, v in totals.items()) or None

    # 按币种显示，避免把不同币种的同名抬头金额相加。
    if len(totals) > 1:
        by_payer = {}
        for a in allocations:
            who = f"{a['payer'] or '付款抬头待定'} {a['currency']}"
            by_payer[who] = by_payer.get(who, Decimal(0)) + Decimal(a["amount"])
    amount = (float(next(iter(by_payer.values()))) if len(by_payer) == 1
              else "\n".join(f"{p}：{_money(v)}" for p, v in by_payer.items()) or None)
    return {
        "付款抬头": "+".join(dict.fromkeys(a["payer"] or "付款抬头待定" for a in allocations)) or "付款抬头待定",
        "分摊说明": "\n".join(notes) or None, "本行承担金额": amount,
        "收款方": "\n".join(dict.fromkeys(payees)) or None, "账户户名": account_text("name"),
        "开户行": account_text("bank"), "收款账号": account_text("number"),
        "对应费用／付款说明": "\n".join(pay_lines) or None,
        "原费合计": scope_total("original"), "我方承担合计": scope_total("ours"), "差额": scope_total("difference"),
    }


def _match_seq(ctx, match) -> str | None:
    if ctx.seq_col_index is not None and ctx.seq_col_index < len(match["values"]):
        raw = match["values"][ctx.seq_col_index]
        if raw is not None and str(raw).strip():
            return str(raw).strip()
    return None


def _match_row_desc(ctx, match) -> str:
    ref = match.get("row_ref") or ""
    row_num = _ref_row_num(ref)
    if row_num is not None:
        return f"出货记录第 {row_num} 行"
    ship_id = (ctx.c.get("shipment") or {}).get("file_id")
    ship_name = (ctx.files.get(ship_id) or {}).get("source_name") if ship_id else None
    return format_ref(ref, ctx.files, ctx.col_lookup, source_name=ship_name, with_file=True, as_row=True)


def _match_prefix(ctx, status_label: str, match) -> str:
    seq = _match_seq(ctx, match)
    if seq is not None:
        return f"{status_label}（序号 {seq}）："
    return f"{status_label}（{_match_row_desc(ctx, match)}）："


def _part2(ctx, row):
    sh = row["shipment"]
    ms = sh["matches"]
    cols = {}
    for i, name in enumerate(ctx.columns):
        name = "出货记录｜" + name  # 与第一部分同名字段不互相覆盖
        vals = [(m["values"][i] if i < len(m["values"]) else None) for m in ms]
        if not ms:
            cols[name] = None
        elif len(ms) == 1 and sh["status"] == "对应":
            cols[name] = vals[0] or None
        else:
            status_label = "已对应" if sh["status"] == "对应" else "可能对应"
            cols[name] = "\n".join(f"{_match_prefix(ctx, status_label, m)}{v or ''}" for m, v in zip(ms, vals)) \
                if any(vals) else None
    return cols


def _remarks(ctx, row, with_bill_notes):
    out = [f"{r['text']}（{format_ref(r['ref'], ctx.files, ctx.col_lookup, with_file=False)}）" for r in row["remarks"]]
    if with_bill_notes:
        out += [f"整单备注：{n['text']}（{format_ref(n['ref'], ctx.files, ctx.col_lookup, with_file=False)}）"
                for n in ctx.bills[row["bill_id"]]["notes"]]
    return "\n".join(out) or None


def _other_info(ctx, row, with_bill_info):
    bill = ctx.bills[row["bill_id"]]
    lines = [f"来源：{format_ref(row['source_row'], ctx.files, ctx.col_lookup, with_file=True, as_row=True)}"]
    for e in row["extra"]:
        loc = format_ref(e["ref"], ctx.files, ctx.col_lookup, with_file=False)
        lines.append(f"{e['name']}：{e['v']}（{loc}）" if e["v"] else f"{e['name']}（{loc}）")
    for f in row["fees"]:
        if f["col"] == "其他费用":
            lines.append(f"其他费用｜{f['item']}：{f['amount'] or '金额未明'}")
        for inc in f["included"]:
            loc = format_ref(inc["basis_ref"], ctx.files, ctx.col_lookup, with_file=False)
            lines.append(f"{f['item']}内含：{inc['parts']}（依据：{inc['basis_text']}，{loc}）")
        if f["shared_group"]:
            sf = next((s for s in ctx.c["shared_fees"] if s["group_id"] == f["shared_group"]), None)
            if sf:
                loc = format_ref(sf["basis_ref"], ctx.files, ctx.col_lookup, with_file=False)
                lines.append(f"共享费用：{f['item']} {f['amount']} 由{'、'.join(_row_label(ctx, r) for r in sf['rows'])}共用，只在本行计入"
                             f"（依据：{sf['basis_text']}，{loc}）")
    for sf in ctx.c["shared_fees"]:
        if row["row_id"] in sf["rows"]:
            carrier, fee = ctx.fee_of.get(sf["fee_id"], (None, None))
            if carrier and carrier["row_id"] != row["row_id"]:
                lines.append(f"共享费用：{fee['item']} {fee['amount']} 已计入{_row_label(ctx, carrier['row_id'])}，本行不重复")
    sh = row["shipment"]
    if sh["status"] != "对应":
        why = sh["why"]
        lines.append(f"出货对应：{_ship_status_label(sh['status'])}" + (f"—{why}" if why else ""))
    if with_bill_info:
        info = f"整单信息：{bill['vendor']['full']['v'] or bill['vendor']['short'] or ''}"
        if bill["total"]["v"]:
            loc = format_ref(bill["total"]["ref"], ctx.files, ctx.col_lookup, with_file=False)
            info += f"，账单合计 {bill['total']['v']}（{loc}）"
        info += f"，各费用项合计 {bill['computed_total']}"
        lines.append(info)
    return "\n".join(lines)


def _amount_source_line(ctx, row, fee):
    val = fee["amount"] if fee["amount"] is not None else "未取值"
    ref = fee.get("amount_ref")
    item_name = str(fee.get("item") or "").strip()
    if not ref:
        return f"{item_name or '费用'}：{val}（无出处）"
    try:
        fp = parse_ref(ref)
        rp = parse_ref(row["source_row"])
    except ValueError:
        return f"{item_name or '费用'}：{val}"
    m = facts._SPLIT_CELL.fullmatch(fp.position)
    if m and not fp.comment and item_name:
        same_row = (fp.file_id == rp.file_id and fp.area == rp.area and int(m[2]) == _ref_row_num(row["source_row"]))
        if same_row:
            return f"原表该格【{item_name}】：{val}"
    loc = format_ref(ref, ctx.files, ctx.col_lookup, with_file=False)
    return f"{item_name or '费用'}（{loc}）：{val}"


def _shipment_summary_text(ctx, row):
    sh = row['shipment']
    status = sh["status"]
    ms = sh["matches"]
    if status == '对应':
        facts = [_match_row_desc(ctx, match) for match in ms]
        left, right = _fv(row, 'order'), (sh.get('pi') or {}).get('v')
        if left and right:
            if sh.get('order_match') == '部分相同':
                facts.append('订单号只有一部分相同')
            elif left == right or sh.get('order_match') == '相同':
                facts.append('订单号相同')
        days = issue_groups.days_apart(row)
        if days is not None:
            facts.append(f'装柜日期相差 {days} 天' if days else '装柜日期相同')
        return '已对应' + ('：' + '，'.join(facts) if facts else '')
    if status == "候选" and ms:
        seqs = [_match_seq(ctx, m) for m in ms]
        if all(s is not None for s in seqs):
            head = f"可能对应序号 {'、'.join(seqs)}"
        else:
            parts = [f"序号 {s}" if s is not None else _match_row_desc(ctx, m) for s, m in zip(seqs, ms)]
            head = f"可能对应（{'、'.join(parts)}）"
    else:
        head = _ship_status_label(status)
    why = sh["why"]
    return f"{head}：{why}" if why else head


def _internal(ctx, row):
    bill = ctx.bills[row["bill_id"]]
    sh = row["shipment"]
    source_name = ctx.files[bill["file_id"]]["source_name"]
    source_loc = format_ref(row["source_row"], ctx.files, ctx.col_lookup, with_file=False, as_row=True)
    fee_refs = "\n".join(_amount_source_line(ctx, row, f) for f in row["fees"])
    ship_text = _shipment_summary_text(ctx, row)

    basis_lines, issue_lines = [], []
    for f in row["fees"]:
        rule_parts = [format_rule_summary(rid, ctx.rules) for rid in f["review"]["rules"]]
        ok_opinion = f["review"]["opinion"] if f["review"]["ok"] and f["review"]["opinion"] else ""
        parts = []
        if rule_parts:
            parts.append("；".join(rule_parts))
        if ok_opinion:
            parts.append(f"依据 {ok_opinion}")
        diff = issue_groups.price_difference(f)
        if diff is not None:
            parts.append(f"标准 {f['review']['expected']:,.2f}，账单减标准 {diff:,.2f}")
        basis_lines.append(f"{f['item']}：{'；'.join(parts) if parts else '无'}")

        tags = f["review"]["tags"]
        if tags:
            point = f['review'].get('point')
            descriptions = [issue_groups.unclear_opinion(point) if tag == '规则未明' and point
                            else _TAG_SENTENCES.get(tag, tag) for tag in tags]
            issue_lines.append(f"{f['item']}：" + '；'.join(descriptions).replace('。；', '。'))
        elif not f["review"]["ok"]:
            issue_lines.append(f"{f['item']}：存在待核对问题，详见审核意见")

    issue_text = "\n".join(issue_lines) if issue_lines else ("存在待核对问题，详见审核意见" if row["conclusion"] == "NO" else "无")
    return [source_name, source_loc, fee_refs, ship_text, "\n".join(basis_lines) or "无", issue_text]


def _detail_row(ctx, row, full):
    bill = ctx.bills[row["bill_id"]]
    whole = full or ctx.first_row[row["bill_id"]] == row["row_id"]
    vals = {
        "发票号（销售 Invoice）": business_value(row, "invoice") or None,
        "审核结论": row["conclusion"],
        "审核意见": row["opinion"] or None,
        "拖车行": bill["vendor"]["short"] or "拖车行未明",
        "账单小计": _num(row["subtotal"]["v"]),
        "装柜日期": _day(business_value(row, "load_date")) or business_value(row, "load_date") or None,
    }
    for col in FEE_COLS:
        header = "其他费用金额" if col == "其他费用" else col
        vals[header] = _column_amount(row, col)
    vals["币种"] = "、".join(_row_currencies(row)) or None
    vals["账期"] = bill["period"]["v"]
    for head, key in (("订单号", "order"), ("柜号", "container"), ("柜型", "container_type"), ("船司", "carrier"),
                      ("装货地址", "load_address"), ("起运港", "port"), ("品名／原内容", "goods")):
        vals[head] = (business_value(row, key) if key in ("order", "container") else _fv(row, key)) or None
    vals["货重"] = _num(_fv(row, "weight"))
    vals["重量单位"] = weight_unit_text(row['fields']) or None
    vals["发票备注要求"] = _fv(row, "invoice_note") or None
    vals["备注"] = _remarks(ctx, row, whole)
    vals["其他信息"] = _other_info(ctx, row, whole)
    return vals


# ---------------------------------------------------------------- 工作表版式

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
    return min(max(lines * 15 + 14, floor), 400.0)


def _build_detail(ws, tpl, ctx, rows, full, anchors):
    n2 = len(ctx.columns)
    p2, p3 = 1 + P1_N, 1 + P1_N + n2
    p4 = p3 + P3_N
    total = p4 + (len(INTERNAL) if full else 0) - 1

    def src(c):  # 目标列对应的模板列
        if c < p2:
            return c
        if c < p3:
            return 27 + min(c - p2, 19)
        if c < p4:
            return 47 + (c - p3)
        return 47 + P3_N - 1

    style_cols = {}
    for r in (1, 2, 3, 4, 5, 6, 7):
        for c in range(1, total + 1):
            style_cols[(r, c)] = copy(tpl.cell(r, src(c))._style)
    widths = {c: tpl.column_dimensions[L(src(c))].width or 14 for c in range(1, total + 1)}
    heights = {r: tpl.row_dimensions[r].height for r in range(1, 7)}
    banners = {r: {c: tpl.cell(r, c).value for c in (1, 7, 13, 27, 47)} for r in (1, 2, 5)}
    for rng in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(rng))
    ws.delete_rows(1, ws.max_row)
    for r in range(1, FIRST + 1):
        for c in range(1, total + 1):
            ws.cell(r, c)._style = copy(style_cols[(r, c)])
        if heights.get(r):
            ws.row_dimensions[r].height = heights[r]
    ws.column_dimensions.clear()
    for c in range(1, total + 1):
        ws.column_dimensions[L(c)].width = widths[c]

    if not full and n2:
        # 逐列设同一级别，保留每个原字段的列宽；Excel 将相邻各列作为一个可展开组。
        for c in range(p2, p3):
            dim = ws.column_dimensions[L(c)]
            dim.hidden, dim.outlineLevel = True, 1
        ws.column_dimensions[L(p3)].collapsed = True
        ws.sheet_format.outlineLevelCol = 1

    def band(r, c1, c2, text):
        if c2 < c1:
            return
        ws.cell(r, c1).value = text
        if c2 > c1:
            ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)

    band(1, 1, 6, banners[1][1])
    band(1, 7, 12, banners[1][7])
    band(1, 13, 26, banners[1][13])
    band(1, p2, p3 - 1, banners[1][27])
    band(1, p3, p4 - 1, banners[1][47])
    band(2, 1, 6, f"生成于 {generated_time_text(ctx.c)}")
    band(2, 7, 12, banners[2][7])
    band(2, 13, 26, banners[2][13])
    band(2, p2, p3 - 1, banners[2][27])
    band(2, p3, p4 - 1, banners[2][47])
    band(5, 1, 6, banners[5][1])
    band(5, 7, 12, banners[5][7])
    band(5, 13, 26, banners[5][13])
    band(5, p2, p3 - 1, banners[5][27])
    band(5, p3, p4 - 1, banners[5][47])
    if full:
        band(1, p4, total, "原件来源与核对")
        band(2, p4, total, "仅完整数据页：便于回查与筛选")
        band(5, p4, total, "第四部分｜原件来源与核对")
    # 第 3 行：数量与币种合计
    cnt = len(rows)
    n_no = sum(1 for r in rows if r["conclusion"] == "NO")
    ws.cell(3, 1).value, ws.cell(3, 2).value = "业务记录", cnt
    ws.cell(3, 3).value = f"OK {cnt - n_no}　/　NO {n_no}"
    ws.cell(3, 4).value = "请款金额（按币种）"
    ws.cell(3, 5).value = _totals_text(_currency_totals(rows))
    ws.merge_cells(start_row=3, start_column=5, end_row=3, end_column=12)
    # 表头
    headers = [tpl.cell(HDR_ROW, c).value for c in range(1, P1_N + 1)]
    headers += ["出货记录｜" + n for n in ctx.columns]
    headers += [tpl.cell(HDR_ROW, 47 + i).value for i in range(P3_N)]
    if full:
        headers += INTERNAL
    for c, h in enumerate(headers, 1):
        ws.cell(HDR_ROW, c).value = h
    # 数据
    prev3 = None
    for i, row in enumerate(rows):
        r = FIRST + i
        anchors[(ws.title, row["row_id"])] = r
        v = _detail_row(ctx, row, full)
        v.update(_part2(ctx, row))
        p3v = _part3(ctx, row)
        if not full:  # 展示页：同票且主体、账户、说明相同，只在该组首行显示一次
            same = [p3v[k] for k in ("付款抬头", "收款方", "账户户名", "开户行", "收款账号")]
            key = (row["bill_id"], business_value(row, "invoice"), tuple(same),
                   tuple((s["scope"], s["currency"]) for s in row["scopes"]))
            if _fv(row, "invoice") and key == prev3:
                for k in ("付款抬头", "收款方", "账户户名", "开户行", "收款账号"):
                    p3v[k] = None
            prev3 = key
        v.update(p3v)
        out = [v.get(h) for c, h in enumerate(headers, 1)]
        if full:
            out[p4 - 1:] = _internal(ctx, row)
        for c, val in enumerate(out, 1):
            cell = ws.cell(r, c)
            cell._style = copy(style_cols[(7, c)])
            cell.value = val
        ws.row_dimensions[r].height = _est_height(out, [widths[c] for c in range(1, total + 1)])
    last = FIRST + len(rows) - 1
    ws.freeze_panes = "G7"
    ws.auto_filter.ref = f"A{HDR_ROW}:{L(total)}{max(last, FIRST)}"
    rng = f"B{FIRST}:B{max(last, FIRST)}"
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'B{FIRST}="NO"'], fill=NO_FILL))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'B{FIRST}="OK"'], fill=OK_FILL))
    dv = DataValidation(type="list", formula1='"OK,NO"', allow_blank=False)
    ws.add_data_validation(dv)
    dv.add(rng)


def _currency_totals(rows):
    """按币种合计我方实际请款额。"""
    tot = {}
    for r in rows:
        for f in r["scopes"]:
            d = _dec(f["ours"])
            if d is not None:
                k = f["currency"]
                tot[k] = tot.get(k, Decimal(0)) + d
    return tot


def _totals_text(tot):
    return "　｜　".join(f"{k} {_money(v)}" for k, v in tot.items()) or "无金额"


# ---------------------------------------------------------------- 概览

def _groups(ctx, rows):
    """以“拖车行＋币种＋销售Invoice”为单元；缺失 Invoice 的记录各自成单元，不合并成一个空号。"""
    out = {}
    for row in rows:
        bill = ctx.bills[row["bill_id"]]
        inv = business_value(row, "invoice")
        by_cur = {}
        for f in row["fees"] or [None]:   # 没有费用的行归账单币种
            by_cur.setdefault(f["currency"]["v"] if f else bill["currency"]["v"], []).append(f)
        for cur, fees in by_cur.items():
            key = (bill["vendor"]["short"] or "拖车行未明", cur, inv or f"\0{row['row_id']}")
            g = out.setdefault(key, {"vendor": key[0], "cur": cur, "inv": inv, "rows": [], "fees": []})
            if row not in g["rows"]:
                g["rows"].append(row)
            g["fees"] += [f for f in fees if f]
    return list(out.values())


def _range_text(days):
    days = sorted(d for d in days if d)
    if not days:
        return ""
    a, b = days[0], days[-1]
    return a.isoformat() if a == b else f"{a.isoformat()}～{b.isoformat()}"


def _join(vals):
    out = []
    for v in vals:
        if v and v not in out:
            out.append(v)
    return out


def _build_overview(ws, tpl_ws, ctx, rows, anchors):
    st = {k: copy(tpl_ws[k]._style) for k in
          ("A8", "A9", "A10", "C10", "D10", "E10", "K10", "L10", "A13", "D13", "E13", "L13", "A15", "A17", "A18",
           "C18", "E18", "L18", "A19", "C19", "E19", "L19", "A25", "A26", "A27", "A28", "H28", "I28", "L28")}
    h = {k: tpl_ws.row_dimensions[k].height for k in (7, 8, 9, 15, 16, 17, 18, 24, 25, 26, 27)}
    for rng in [m for m in ws.merged_cells.ranges if m.min_row >= 8]:
        ws.unmerge_cells(str(rng))
    ws.delete_rows(8, ws.max_row)
    groups = _groups(ctx, rows)
    for g in groups:
        g["no"] = any(r["conclusion"] == "NO" for r in g["rows"])
        g["amount"] = _currency_totals(g["rows"]).get(g["cur"], Decimal(0))
    # 摘要
    days = [_day(business_value(r, "load_date")) for r in rows]
    periods = _join(b["period"]["v"] for b in ctx.c["bills"])
    ws["A2"].value = f"生成于 {generated_time_text(ctx.c)}"
    ws["E2"].value = f"账期  {'、'.join(periods) or '未识别'}"
    ws["I2"].value = f"账单装柜日期  {_range_text(days).replace('～', ' 至 ') or '未识别'}"
    tot = _currency_totals(rows)
    # 未写币种按人民币并入（[U，2026-11-19 裁决]），模板的“币种未明确”卡去掉，本批请款卡并占 A:F
    for rr in (4, 5, 6):
        ws.unmerge_cells(f"A{rr}:C{rr}")
        ws.unmerge_cells(f"D{rr}:F{rr}")
        ws[f"D{rr}"].value = None
        ws.merge_cells(f"A{rr}:F{rr}")
    ws["A5"].value = "\n".join(f"{k} {_money(v)}" for k, v in tot.items()) or "—"
    ws["G5"].value = len({g['inv'] for g in groups if g['inv']})
    ws["G6"].value = f"另有 {sum(not business_value(x, 'invoice') for x in rows)} 行没填发票号"
    n_no = sum(1 for g in groups if g["no"])
    ws["J5"].value = f"{n_no} / {len(groups) - n_no}"
    ws["A4"].value = "本批请款 · 按币种"
    ws.row_dimensions[5].height = max(34.0, 26.0 * len(tot))  # 18 磅粗体每个币种一行，按行高放下，不截字
    # 01 请款构成与审核概况
    r = 8
    ws.row_dimensions[r].height = h[8]
    ws.cell(r, 1).value = "01  请款构成与审核概况"
    for c in range(1, 13):
        ws.cell(r, c)._style = copy(st["A8"])
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
    r += 1
    for c, t in enumerate(["拖车行", "账期 / 装柜日期范围", "币种", "票数", *FEE_COLS, "审核概况", "请款小计"], 1):
        ws.cell(r, c).value = t
        ws.cell(r, c)._style = copy(st["A9"])
    ws.row_dimensions[r].height = h[9]
    r += 1
    vendors = []
    for g in groups:
        if (g["vendor"], g["cur"]) not in vendors:
            vendors.append((g["vendor"], g["cur"]))
    cur_order = _join(c for _, c in vendors)
    vendors.sort(key=lambda t: cur_order.index(t[1]))
    sums = {}
    for v, cur in vendors:
        gs = [g for g in groups if g["vendor"] == v and g["cur"] == cur]
        rws = [x for g in gs for x in g["rows"]]
        per = {col: Decimal(0) for col in FEE_COLS}
        for g in gs:
            for f in g["fees"]:
                per[f["col"]] += _dec(f["amount"]) or Decimal(0)
        period = _join(ctx.bills[x["bill_id"]]["period"]["v"] for x in rws)
        no = sum(1 for g in gs if g["no"])
        vals = [v, "、".join(period) + ("\n" if period else "") + _range_text(_day(business_value(x, "load_date")) for x in rws),
                cur, len(gs), *[float(per[col]) for col in FEE_COLS],
                f"{no} 票 NO / {len(gs) - no} 票 OK", float(sum(g["amount"] for g in gs))]
        for c, val in enumerate(vals, 1):
            ws.cell(r, c).value = val
            ws.cell(r, c)._style = copy(st["L10" if c == 12 else "E10" if 5 <= c <= 10 else "D10" if c == 4 else
                                           "K10" if c == 11 else "C10" if c == 3 else "A10"])
        ws.row_dimensions[r].height = 42.0
        s = sums.setdefault(cur, {"n": 0, "no": 0, "ours": Decimal(0), **{col: Decimal(0) for col in FEE_COLS}})
        s["n"] += len(gs)
        s["no"] += no
        s["ours"] += sum(g["amount"] for g in gs)
        for col in FEE_COLS:
            s[col] += per[col]
        r += 1
    for cur, s in sums.items():
        vals = [f"{cur}合计", None, cur, s["n"], *[float(s[col]) for col in FEE_COLS],
                f"{s['no']} 票 NO / {s['n'] - s['no']} 票 OK", float(s["ours"])]
        for c, val in enumerate(vals, 1):
            ws.cell(r, c).value = val
            ws.cell(r, c)._style = copy(st["L13" if c == 12 else "E13" if 5 <= c <= 10 else "D13" if c == 4 else "A13"])
            if c == 11:
                ws.cell(r, c).alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[r].height = h[9] and 27.0
        r += 1
    ws.cell(r, 1).value = "NO 表示存在待核对事项；依据不足、资料差异与价格差额分开说明，不把 NO 对应整票金额视为多收或应扣金额。"
    ws.cell(r, 1)._style = copy(st["A15"])
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
    ws.row_dimensions[r].height = 24.0
    r += 2
    # 03 先算发票清单顺序（02 的定位要用）
    ordered = sorted(groups, key=lambda g: (not g["no"], g["cur"], -g["amount"]))
    ws.cell(r, 1).value = "02  按问题归类 · 点击可跳到明细"
    for c in range(1, 13):
        ws.cell(r, c)._style = copy(st["A17"])
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
    ws.row_dimensions[r].height = h[17]
    r += 1
    spans = [(1, 1), (2, 3), (4, 8), (9, 11), (12, 12)]
    for (c1, c2), t in zip(spans, ('级别', '问题', '涉及哪些单子', '怎么办', '查看明细')):
        ws.cell(r, c1).value = t
        for c in range(c1, c2 + 1):
            ws.cell(r, c)._style = copy(st["A18"])
        if c2 > c1:
            ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
    ws.row_dimensions[r].height = h[18]
    r += 1
    topic_rows = [('重要', '未输出的账单', f"{file['source_name']}\n{file['ignored_reason'] or ''}",
                   '请在账单文件名或该行补写销售 Invoice 和日期后重新执行。', None)
                  for file in ctx.c['files'] if file['role'] == '未输出']
    hints_by_row = {}
    for issue in issue_groups.groups(ctx.c, rows):
        first = min(anchors[(S_SHOW, row['row_id'])] for row in issue.rows)
        topic_rows.append((issue.level, issue.title, issue.text, issue.action, first))
        for row in issue.rows:
            if issue.kind != 'invoice':
                hints_by_row.setdefault(row['row_id'], []).append(issue.title)
    topic_start = r
    r += len(topic_rows)
    ws.row_dimensions[r].height = 8.0
    r += 1
    # 03
    ws.cell(r, 1).value = "03  发票与 NO 重点清单"
    for c in range(1, 13):
        ws.cell(r, c)._style = copy(st["A25"])
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
    ws.row_dimensions[r].height = h[25]
    r += 1
    ws.cell(r, 1).value = ("每家拖车行 × 币种 × 销售 Invoice 汇总；NO 优先、同币种按金额排序。销售单号沿用原订单号；"
                           "同票多柜的费用仍可在明细中逐项查看。")
    for c in range(1, 13):
        ws.cell(r, c)._style = copy(st["A26"])
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
    ws.row_dimensions[r].height = h[26]
    r += 1
    for c, t in enumerate(["发票号", "销售单号\n（原订单号）", "业务员", "拖车行", "账单装柜日期", "出货装柜日期", "币种",
                           "请款金额", "审核结论", "NO 涉及事项", "重点核对提示", "查看明细"], 1):
        ws.cell(r, c).value = t
        ws.cell(r, c)._style = copy(st["A27"])
    ws.row_dimensions[r].height = h[27]
    r += 1
    inv_start = r
    for g in ordered:
        rws = g["rows"]
        sales, sdays = [], []
        for x in rws:
            sh = x["shipment"]
            who = sh["salesperson"]["v"]
            if who:
                sales.append(who + ("（可能对应）" if sh["status"] == "候选" else ""))
            elif sh["status"] == "未对应":
                sales.append("未对应")
            d = sh["load_date"]["v"]
            if d:
                sdays.append(_day(d))
        ship_day = _range_text(sdays) + ("（可能对应）" if any(x["shipment"]["status"] == "候选" for x in rws) and sdays else "")
        if not sdays and any(x["shipment"]["status"] == "未对应" for x in rws):
            ship_day = "未对应"
        no_items = []
        for x in rws:
            if x["conclusion"] == "NO":
                no_items += [f["col"] for f in x["fees"] if not f["review"]["ok"]]
                if x["shipment"]["status"] != "对应":
                    no_items.append("出货对应")
        hints = _join(hint for x in rws for hint in hints_by_row.get(x['row_id'], ()))
        vals = [g["inv"] or '未填｜' + issue_groups.where(rws, ctx.c), "，".join(_join(business_value(x, "order") for x in rws)),
                "、".join(_join(sales)), g["vendor"], _range_text(_day(business_value(x, "load_date")) for x in rws),
                ship_day, g["cur"], float(g["amount"]), "NO" if g["no"] else "OK",
                "\n".join(_join(no_items)), "\n".join(hints), "查看明细"]
        for c, val in enumerate(vals, 1):
            cell = ws.cell(r, c)
            cell.value = val
            cell._style = copy(st["L28" if c == 12 else "I28" if c == 9 else "H28" if c == 8 else "A28"])
        row_no = anchors[(S_SHOW, rws[0]["row_id"])]
        ws.cell(r, 12).hyperlink = Hyperlink(ref=f"L{r}", location=f"'{S_SHOW}'!A{row_no}", display="查看明细")
        ws.row_dimensions[r].height = _est_height(vals, [22, 27, 12, 10, 16, 16, 10, 14, 10, 18, 43, 12], 40.0)
        g["ov_row"] = r
        r += 1
    inv_end = r - 1
    ws.cell(r + 1, 1).value = "提示分类可交叉，涉及发票数不可相加。点击“查看明细”跳转该票首条；多柜或多次费用仍以明细页为准。"
    ws.cell(r + 1, 1)._style = copy(st["A15"])
    ws.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=12)
    ws.row_dimensions[r + 1].height = 25.0
    # 回填 02
    for k, (level, title, text, action, first) in enumerate(topic_rows):
        rr = topic_start + k
        for (c1, c2), val in zip(spans, (level, title, text, action, '查看明细' if first else None)):
            ws.cell(rr, c1).value = val
            for c in range(c1, c2 + 1):
                ws.cell(rr, c)._style = copy(st['L19' if c1 == 12 else 'A19' if c1 == 1 else 'E19'])
            if c2 > c1:
                ws.merge_cells(start_row=rr, start_column=c1, end_row=rr, end_column=c2)
        if first:
            ws.cell(rr, 12).hyperlink = Hyperlink(ref=f"L{rr}", location=f"'{S_SHOW}'!A{first}", display="查看明细")
        ws.row_dimensions[rr].height = _est_height([title, text, action], [30, 55, 58], 40.0)
    rng = f"I{inv_start}:I{inv_end}"
    ws.conditional_formatting = type(ws.conditional_formatting)()
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'I{inv_start}="NO"'], fill=NO_FILL))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'I{inv_start}="OK"'], fill=OK_FILL))
    ws.freeze_panes = "C3"


def render_detail_workbook(candidate: dict, *, fact_book=None, shipment_header_row: str | None = None) -> bytes:
    """候选数据 → 明细表 xlsx 字节。"""
    ctx = _Ctx(candidate, fact_book=fact_book, shipment_header_row=shipment_header_row)
    rows = candidate["rows"]
    wb = load_workbook(TEMPLATE)
    # 模板表对象引用样板的固定范围，渲染后应由实际明细范围控制筛选。
    for sheet in wb.worksheets:
        sheet.tables.clear()
    anchors = {}
    # 样式取自模板的原始副本，渲染写在另一份副本上，避免边读边改同一单元格
    tpl = load_workbook(TEMPLATE)
    for name, full in ((S_SHOW, False), (S_FULL, True)):
        _build_detail(wb[name], tpl[name], ctx, rows, full, anchors)
    _build_overview(wb[S_OV], tpl[S_OV], ctx, rows, anchors)
    wb.active = 0
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
