"""已核对原件的本次结果辅助、出货表头读取与通俗位置表达。"""
from datetime import date, datetime, time as dtime
from decimal import Decimal
import json
import re
import threading

from local_doc_output.phase_b.user_notices import notice as user_notice, report as notice_report, source_location

from .facts import parse_ref

FILE_NAME = "候选数据.json"
UNISSUED = "这份原单未生成费用明细和请款单。"
CHECK_SHIPMENT = "请核对原单上的单号，补写或更正后重新执行。"

_CELL_RE = re.compile(r"^([A-Z]{1,3})([1-9]\d*)$")
_HEADER_ROW_RE = re.compile(r"^(?:[A-Z]{1,3})?([1-9]\d*)(?::[A-Z]{1,3}[1-9]\d*)?$")
_PAGE_RE = re.compile(r"^第([1-9]\d*)页$")
_LINE_RANGE_RE = re.compile(r"^([1-9]\d*)[:-]([1-9]\d*)$")
_FILENAME_REF_RE = re.compile(r"^([FB]\d+)文件名$")


def dumps(candidate):
    return (json.dumps(candidate, ensure_ascii=False, indent=2) + "\n").encode("utf-8")


def loads(data):
    return json.loads(data)


def order_notices(notices):
    return sorted(notices, key=lambda entry: entry["level"] != "重要")


def account_currency_label(account):
    return "CNY（原件未注明）" if account.get("currency_defaulted") else account["currency"]


def _col_letters(position):
    match = _CELL_RE.fullmatch(position or "")
    return match.group(1) if match else None


def _col_index(letters):
    index = 0
    for ch in letters:
        index = index * 26 + ord(ch) - 64
    return index


def _cell_text(value):
    if value is None:
        return None
    if isinstance(value, str):
        return value
    if type(value) is bool:
        return "TRUE" if value else "FALSE"
    if isinstance(value, datetime):
        return value.date().isoformat() if value.time() == dtime(0) else value.isoformat()
    if isinstance(value, (date, dtime)):
        return value.isoformat()
    if isinstance(value, (int, float, Decimal)):
        return format(Decimal(str(value)).normalize(), "f")
    return str(value)


def _normalize_header_row_ref(ref):
    if not isinstance(ref, str) or not ref.strip():
        return None
    try:
        parsed = parse_ref(ref)
    except ValueError:
        return None
    match = _HEADER_ROW_RE.fullmatch(parsed.position)
    if not match:
        return None
    return f"{parsed.file_id}!{parsed.area}!{match.group(1)}"


def _infer_header_row(book, ship_id, matches):
    if not matches:
        return None
    area = None
    min_row = None
    required_cols = set()
    for match in matches:
        row_ref = match.get("row_ref")
        try:
            parsed = parse_ref(row_ref)
        except ValueError:
            continue
        if parsed.file_id != ship_id or not parsed.position.isdecimal():
            continue
        area = area or parsed.area
        row_num = int(parsed.position)
        min_row = row_num if min_row is None else min(min_row, row_num)
        for key in ("ship_ref", "payer_ref", "trucker_ref"):
            ref = match.get(key)
            if not isinstance(ref, str):
                continue
            try:
                cell_parsed = parse_ref(ref)
            except ValueError:
                continue
            if cell_parsed.file_id == ship_id and cell_parsed.area == area:
                col = _col_letters(cell_parsed.position)
                if col:
                    required_cols.add(col)
    if area is None or min_row is None:
        return None
    try:
        ship_file = book.file(ship_id)
    except KeyError:
        return None
    above = []
    for row_ref in ship_file.rows():
        parsed = parse_ref(row_ref)
        if parsed.area == area and parsed.position.isdecimal() and int(parsed.position) < min_row:
            above.append((int(parsed.position), row_ref))
    if not above:
        return None
    above.sort(key=lambda item: item[0])
    covering = []
    for _, row_ref in above:
        cols = {_col_letters(parse_ref(cell).position) for cell in book.covered(row_ref)}
        cols.discard(None)
        if required_cols and required_cols <= cols and len(cols) >= 2:
            covering.append(row_ref)
    if covering:
        return covering[-1]
    return above[0][1]


class ShipmentHeaderObserver:
    """只读透传观察器：原样转发请求与响应，仅记下模型已返回的出货记录表头行。"""

    def __init__(self, service, book, ship_id):
        self._service = service
        self._book = book
        self._ship_id = ship_id
        self._lock = threading.Lock()
        self._headers = []
        self._by_bill = {}

    def __getattr__(self, name):
        return getattr(self._service, name)

    @property
    def header_ref(self):
        with self._lock:
            return self._headers[-1] if self._headers else None

    def header_for(self, bill_id=None):
        with self._lock:
            if bill_id is not None and bill_id in self._by_bill:
                return self._by_bill[bill_id]
            return self._headers[-1] if self._headers else None

    def generate_text(self, request):
        response = self._service.generate_text(request)
        self._record_header(getattr(response, "content", None))
        return response

    def _record_header(self, content):
        if not isinstance(content, str) or not content.strip():
            return
        text = content.strip()
        if text.startswith("```"):
            text = re.sub(r"^```[a-zA-Z]*\s*", "", text)
            text = re.sub(r"\s*```$", "", text)
        try:
            data = json.loads(text)
        except ValueError:
            return
        if not isinstance(data, dict):
            return
        header = data.get("header")
        if not isinstance(header, str) or not self._valid_header(header):
            return
        bill_ids = []
        groups = data.get("groups")
        if isinstance(groups, list):
            for entry in groups:
                if isinstance(entry, dict) and entry.get("bill_id"):
                    bill_ids.append(str(entry["bill_id"]))
        with self._lock:
            self._headers.append(header)
            for bid in bill_ids:
                self._by_bill[bid] = header

    def _valid_header(self, ref):
        normalized = _normalize_header_row_ref(ref)
        if not normalized:
            return False
        parsed = parse_ref(normalized)
        return parsed.file_id == self._ship_id and self._book.exists(normalized)


def read_shipment_headers(book, header_ref, matches=()):
    """按出货记录表头行读出全部原表头（保持原列顺序），并为缺失表头的非空数据列提供通俗兜底。"""
    cols_by_letter = {}
    full_row = _normalize_header_row_ref(header_ref)
    if full_row and book is not None:
        for cell_ref in book.covered(full_row):
            try:
                parsed = parse_ref(cell_ref)
            except ValueError:
                continue
            col = _col_letters(parsed.position)
            title = (_cell_text(book.value(cell_ref)) or "").strip()
            if col and title:
                cols_by_letter[col] = title
    for match in matches or ():
        fields = match.get("fields") or {}
        if not isinstance(fields, dict):
            continue
        for coord, value in fields.items():
            if value in (None, ""):
                continue
            col = _col_letters(coord)
            if col and col not in cols_by_letter:
                cols_by_letter[col] = f"未命名栏（第 {_col_index(col)} 列）"
    return [
        {"col": col, "name": name}
        for col, name in sorted(cols_by_letter.items(), key=lambda kv: _col_index(kv[0]))
    ]


def attach_shipment_headers(book, ship_id, bills, header_ref=None):
    """为每单的出货对应补齐出货记录原表头，不改动已有 matches 与任何送模内容。"""
    for bill in bills:
        shipment = bill.get("shipment")
        if not isinstance(shipment, dict):
            continue
        matches = shipment.get("matches") or []
        ref = header_ref(bill.get("bill_id")) if callable(header_ref) else header_ref
        normalized = _normalize_header_row_ref(ref)
        if not normalized or not book.exists(normalized):
            normalized = _infer_header_row(book, ship_id, matches)
        columns = read_shipment_headers(book, normalized, matches)
        if normalized:
            shipment["header_ref"] = normalized
        shipment["columns"] = columns


def _location(ref, names):
    try:
        p = parse_ref(ref)
    except ValueError:
        return None
    f = names.get(p.file_id)
    if not f:
        return None
    page = re.fullmatch(r"第([1-9]\d*)页", p.area)
    if page:
        return source_location(f, page=int(page[1]), region=p.position)
    if p.position.isdecimal():
        return source_location(f, sheet=p.area, row=int(p.position))
    if re.fullmatch(r"[A-Z]{1,3}[1-9]\d*(?::[A-Z]{1,3}[1-9]\d*)?", p.position):
        return source_location(f, sheet=p.area, cell_range=p.position, region="批注" if p.comment else None)
    return source_location(f, region=f"{p.area} {p.position}")


def describe_position(ref):
    """给经办人显示页、表和行，不写单元格编号。"""
    p = parse_ref(ref)
    if page := _PAGE_RE.fullmatch(p.area):
        return f"第 {page[1]} 页{_format_pdf_pos(p.position)}"
    row = re.fullmatch(r"[A-Z]{1,3}([1-9]\d*)(?::[A-Z]{1,3}([1-9]\d*))?", p.position)
    if row:
        rows = row[1] if row[2] in (None, row[1]) else f"{row[1]}–{row[2]}"
        return f"工作表「{p.area}」第 {rows} 行"
    if p.position.isdecimal():
        return f"工作表「{p.area}」第 {p.position} 行"
    return f"工作表「{p.area}」{p.position}"


def _format_pdf_pos(position):
    if position == "图像":
        return "图像"
    if position.isdecimal():
        return f"第 {position} 行"
    span = _LINE_RANGE_RE.fullmatch(position)
    if span:
        start, end = span.groups()
        return f"第 {start} 行" if start == end else f"第 {start}–{end} 行"
    return position


def _format_sheet_pos(position, *, comment=False):
    note = "批注" if comment else ""
    if position.isdecimal():
        return f"第 {position} 行{note}"
    return f"{position}{note}"


def format_ref(ref, files_by_id=None, *, current_file_id=None, shipment_file_ids=()):
    """将内部位置编号转为经办人易懂的原件位置写法，绝不输出 F/B 位置编号。"""
    if not isinstance(ref, str) or not ref.strip():
        return ""
    ref = ref.strip()
    names = files_by_id or {}
    ship_ids = set(shipment_file_ids)
    if ref == "文件名":
        return "文件名"
    fn_match = _FILENAME_REF_RE.fullmatch(ref)
    if fn_match:
        fid = fn_match.group(1)
        if fid == current_file_id:
            return "文件名"
        fname = names.get(fid)
        return f"《{fname}》文件名" if fname else "文件名"
    try:
        p = parse_ref(ref)
    except ValueError:
        return "" if "!" in ref else ref
    if p.file_id in ship_ids:
        if p.position.isdecimal():
            return f"出货记录第 {p.position} 行"
        cell = _CELL_RE.fullmatch(p.position)
        if cell:
            note = "批注" if p.comment else ""
            return f"出货记录第 {cell.group(2)} 行（{p.position}{note}）"
        return f"出货记录工作表“{p.area}”{_format_sheet_pos(p.position, comment=p.comment)}"
    page = _PAGE_RE.fullmatch(p.area)
    if page:
        loc = f"第 {page.group(1)} 页{_format_pdf_pos(p.position)}"
    elif p.area == "段落" and p.position.isdecimal():
        loc = f"第 {p.position} 段"
    elif p.area == "图片" and p.position.isdecimal():
        loc = f"第 {p.position} 张图片"
    elif re.fullmatch(r"表格[1-9]\d*", p.area):
        loc = f"{p.area} {p.position}"
    elif p.file_id == current_file_id:
        if p.position.isdecimal():
            loc = f"{p.area}第 {p.position} 行"
        else:
            loc = f"{p.area} {_format_sheet_pos(p.position, comment=p.comment)}"
    else:
        loc = f"工作表“{p.area}”{_format_sheet_pos(p.position, comment=p.comment)}"
    if p.file_id == current_file_id:
        return loc
    fname = names.get(p.file_id)
    return f"《{fname}》{loc}" if fname else loc


def format_refs(refs, files_by_id=None, *, current_file_id=None, shipment_file_ids=()):
    """批量格式化多个位置，同文件同工作表的相邻格合并展示，避免重复表名。"""
    names = files_by_id or {}
    ship_ids = set(shipment_file_ids)
    grouped = []
    sheet_buckets = {}
    seen = set()
    for ref in refs or ():
        if not isinstance(ref, str) or not ref.strip() or ref in seen:
            continue
        seen.add(ref)
        try:
            p = parse_ref(ref)
        except ValueError:
            text = format_ref(ref, names, current_file_id=current_file_id, shipment_file_ids=ship_ids)
            if text:
                grouped.append(("text", text))
            continue
        is_sheet = (
            p.file_id not in ship_ids
            and not _PAGE_RE.fullmatch(p.area)
            and p.area not in ("段落", "图片")
            and not re.fullmatch(r"表格[1-9]\d*", p.area)
            and not p.position.isdecimal()
        )
        if is_sheet:
            key = (p.file_id, p.area)
            pos = _format_sheet_pos(p.position, comment=p.comment)
            if key not in sheet_buckets:
                bucket = []
                sheet_buckets[key] = bucket
                grouped.append(("sheet", key, bucket))
            if pos not in sheet_buckets[key]:
                sheet_buckets[key].append(pos)
        else:
            text = format_ref(ref, names, current_file_id=current_file_id, shipment_file_ids=ship_ids)
            if text:
                grouped.append(("text", text))
    parts = []
    for entry in grouped:
        if entry[0] == "text":
            text = entry[1]
        else:
            _, (fid, area), positions = entry
            joined = "、".join(positions)
            if fid == current_file_id:
                text = f"{area} {joined}"
            else:
                fname = names.get(fid)
                prefix = f"《{fname}》" if fname else ""
                text = f"{prefix}工作表“{area}”{joined}"
        if text and text not in parts:
            parts.append(text)
    return "、".join(parts)


def format_basis_refs(refs, files_by_id=None):
    """由收费项的 basis_refs 对应到基础档原文件，写成“《原文件名》第 N 页”或工作表名，多份分行。"""
    names = files_by_id or {}
    by_file = {}
    order = []
    for ref in refs or ():
        if not isinstance(ref, str) or not ref.strip():
            continue
        try:
            p = parse_ref(ref)
        except ValueError:
            continue
        if p.file_id not in by_file:
            by_file[p.file_id] = []
            order.append(p.file_id)
        if p.area not in by_file[p.file_id]:
            by_file[p.file_id].append(p.area)
    lines = []
    for fid in order:
        fname = names.get(fid)
        title = f"《{fname}》" if fname else "历史参考单据"
        areas = by_file[fid]
        pages = [m.group(1) for area in areas if (m := _PAGE_RE.fullmatch(area))]
        if pages and len(pages) == len(areas):
            loc = f"第 {'、'.join(pages)} 页"
        else:
            labels = []
            for area in areas:
                m = _PAGE_RE.fullmatch(area)
                if m:
                    labels.append(f"第 {m.group(1)} 页")
                elif area in ("段落", "图片") or re.fullmatch(r"表格[1-9]\d*", area):
                    labels.append(area)
                else:
                    labels.append(f"工作表“{area}”")
            loc = "、".join(labels)
        line = f"{title}{loc}" if loc else title
        if line not in lines:
            lines.append(line)
    return "\n".join(lines)


def format_payment_relation(payer, payee, items, amount, currency=None, *, pending_account=False, note=None):
    """生成不含箭头的通俗付款关系说明。"""
    items_text = "、".join(str(x) for x in (items or ()) if x)
    amt_text = f"{currency} {amount}" if currency and amount not in (None, "") else str(amount or "")
    body = " ".join(part for part in (items_text, amt_text) if part)
    if pending_account:
        head = f"{payer}付款，收款账户待确认"
        if note:
            head += f"（{note}）"
        return f"{head}：{body}" if body else head
    if payee:
        head = f"{payer}付款给 {payee}"
        tail = f"（{note}）" if note else ""
        return f"{head}：{body}{tail}" if body else f"{head}{tail}"
    head = f"{payer}付款" + (f"（{note}）" if note else "")
    return f"{head}：{body}" if body else head


def excluded_message(bill):
    reason = bill.get("user_reason") or "未能确认这份原单对应的出货记录。"
    duplicates = bill.get("possible_duplicates")
    repeated = f"和{duplicates}的货代、单号和金额都相同，可能是同一份账单。" if duplicates else ""
    return bill.get("user_message") or f"{reason}{UNISSUED}{repeated}"


def excluded_action(bill):
    return (bill.get("user_action") or CHECK_SHIPMENT) + ("另请核对是否重复请款。" if bill.get("possible_duplicates") else "")


def build_user_notices_report(candidate, *, overview):
    names = {f["file_id"]: f["source_name"] for f in candidate["files"]}
    notices = []
    for entry in order_notices(candidate["notices"]):
        sources = [loc for ref in entry["refs"][:10] if (loc := _location(ref, names))]
        if not sources and entry.get("source_name"):
            sources = [source_location(entry["source_name"])]
        notices.append(user_notice(level="important" if entry["level"] == "重要" else "general",
            category="recognition", kind="uncertain", title=entry["title"],
            message=entry["text"], action=entry.get("action", ""), sources=sources,
            group_key=None if entry.get("excluded") else entry["title"]))
    return notice_report(notices, overview=overview)
