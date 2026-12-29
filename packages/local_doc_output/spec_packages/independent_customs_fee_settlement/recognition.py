# Source: monthly_trucking_fee_audit@adf043d8
"""逐份识别报关费原单，按原件位置回读并检查金额、行完整性和付款要素。"""
from __future__ import annotations

import json
import re
import time
from dataclasses import dataclass
from datetime import date, datetime, time as dtime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Callable, NamedTuple

from openpyxl.utils.cell import get_column_letter, range_boundaries

from local_doc_output.ai_structuring import AITextRequest
from local_doc_output.extraction.reask import is_cancel, is_timeout
from local_doc_output.source_materials import AIImageMaterial

from .facts import FactBook, FactFile, parse_ref
from .notices import add as notice

PROMPT_DIR = Path(__file__).with_name("prompts")
PROMPT_FILE = "03_原单识别prompt.txt"
ATTEMPT_TIMEOUT_SECONDS = 360
MAX_REASKS = 2

class StageFailure(RuntimeError):
    """此次识别未能提供可用的结构化数据。"""


# ---------------------------------------------------------------- 共用小工具

def load_prompt(name: str) -> str:
    return (PROMPT_DIR / name).read_text(encoding="utf-8").strip()


def value_text(value: object) -> str | None:
    """回读值转展示文本：日期去掉零点时间，数值写成十进制，不用浮点表示。"""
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


# 币种写法统一为三字母代码，避免同一币种按写法被拆成两组合计（只改写法，不推断币种）。
_CURRENCY_CODES = {"元": "CNY", "人民币元": "CNY", "人民币": "CNY", "RMB": "CNY", "￥": "CNY", "¥": "CNY", "美元": "USD", "美金": "USD", "US$": "USD",
                   "港币": "HKD", "港元": "HKD"}


def currency_code(text: object) -> str | None:
    if not present(text):
        return None
    value = text.strip()
    # 原表常将币种作为金额表头中的括注，例如“金额（元）”。
    unit = re.fullmatch(r".+[（(]([^()（）]+)[）)]", value)
    if unit and (unit[1] in _CURRENCY_CODES or re.fullmatch(r"[A-Z]{3}", unit[1])):
        value = unit[1]
    if any(char.isdigit() for char in value):
        # 如发票价税合计“¥300.00”：只从完整金额写法中分出明示币种。
        amount = r"[-+]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?"
        unit = re.fullmatch(rf"([^\d\s,+.-]+)\s*{amount}", value) or re.fullmatch(rf"{amount}\s*([^\d\s,+.-]+)", value)
        if not unit:
            return None
        value = unit[1]
        if value.upper() not in _CURRENCY_CODES and not re.fullmatch(r"[A-Za-z]{3}", value):
            return None
    return _CURRENCY_CODES.get(value, _CURRENCY_CODES.get(value.upper(), value.upper()))


def money_text(amount: Decimal) -> str:
    """金额写成十进制字符串；不足两位小数的补到两位，更细的精度原样保留。"""
    exponent = amount.normalize().as_tuple().exponent
    return format(amount.quantize(Decimal("0.01")) if exponent >= -2 else amount, "f")


def parse_json_object(content: str) -> dict:
    text = content.strip()
    if text.startswith("```"):
        text = re.sub(r"^```[a-zA-Z]*\s*", "", text)
        text = re.sub(r"\s*```$", "", text)
    try:
        value = json.loads(text)
    except json.JSONDecodeError as error:
        raise StageFailure("智能服务返回的内容不完整，未能读取结果。") from error
    if not isinstance(value, dict):
        raise StageFailure("智能服务返回的格式不对，未能读取结果。")
    return value


def present(value: object) -> bool:
    return isinstance(value, str) and bool(value.strip())


def as_list(value: object) -> list:
    return value if isinstance(value, list) else []


def as_dict(value: object) -> dict:
    return value if isinstance(value, dict) else {}


@dataclass
class CallRecord:
    stage: str
    unit: str
    attempt: int  # 0 为首次，1、2 为重问
    elapsed_ms: int
    input_tokens: int | None
    output_tokens: int | None
    model: str | None
    problems_after: int
    outcome: str = "returned"


@dataclass
class Problem:
    """一条退回模型的出错条目。key 用于识别同一问题，text 是给模型看的说明。"""

    key: tuple
    text: str



def _targets(problems):
    """把错误映射为允许替换的局部路径。表头和对应关系随一个匹配项一起复核。"""
    targets = {}
    for issue in problems:
        first, *rest = issue.key
        if first == "row" or first == "unknown":
            path = ("matched_row", str(rest[0]))
        elif first == "table":
            path = ("table",)
        else:
            path = tuple(issue.key)
        targets.setdefault(path, []).append(issue.text)
    return targets


def _read_path(answer, path):
    if not path:
        return answer
    if path[0] == "matched_row":
        return next((row for row in as_list(answer.get("rows")) if as_dict(row).get("id") == path[1]), None)
    obj = answer
    for key in path:
        if isinstance(obj, list) and type(key) is int and 0 <= key < len(obj):
            obj = obj[key]
        elif isinstance(obj, dict):
            obj = obj.get(key)
        else:
            return None
    return obj


def _replace(answer, path, value):
    if path[0] == "matched_row":
        rows = as_list(answer.get("rows"))
        first = next((i for i, item in enumerate(rows) if as_dict(item).get("id") == path[1]), len(rows))
        rows = [row for row in rows if as_dict(row).get("id") != path[1]]
        if isinstance(value, dict) and value.get("id") == path[1]:
            rows.insert(first, value)
        answer["rows"] = rows
        return
    parent = _read_path(answer, path[:-1])
    key = path[-1]
    if isinstance(parent, dict):
        parent[key] = value
    elif isinstance(parent, list) and type(key) is int and 0 <= key < len(parent):
        parent[key] = value


def ask_with_reask(service, prompt: str, check: Callable[[dict], list[Problem]], *, stage: str, unit: str,
                   timeout: float, images: tuple = (), records: list[CallRecord] | None = None,
                   max_reasks: int = MAX_REASKS) -> tuple[dict, list[Problem]]:
    """只接受当轮报错项的替换，原始材料随问保留供回读。超时在本单元最多额外一次。"""
    answer = {}
    problems = []
    timeout_retried = False
    has_answer = False
    last_attempt = min(MAX_REASKS, max_reasks)
    for attempt in range(last_attempt + 1):
        text = prompt
        paths = []
        if attempt and not has_answer:
            text += "\n你上次的 JSON 不完整，无法提取任何字段。请重新返回完整的本单元 JSON 对象。"
        elif attempt:
            pending = _targets(problems)
            paths = list(pending)
            items = [{"slot": i, "field": path, "previous": _read_path(answer, path), "error": messages}
                     for i, (path, messages) in enumerate(pending.items())]
            text += ("\n【仅复核下列出错项】依原资料给每项一个替换值，保持字段原来的结构。"
                     "删除多余的对应项时值为 null。只返回本轮 JSON："
                     '{"repairs":[{"slot":0,"value":替换值}]}。\n' + json.dumps(items, ensure_ascii=False))
        while True:
            started = time.monotonic()
            response = None
            outcome = "returned"
            try:
                response = service.generate_text(AITextRequest(text, images=images, attempt_timeout_seconds=timeout,
                                                               reasoning_effort="low", model_role="primary"))
                parsed = parse_json_object(response.content)
                if not has_answer:
                    answer = parsed
                    has_answer = True
                else:
                    for fix in as_list(parsed.get("repairs")):
                        fix = as_dict(fix)
                        slot = fix.get("slot")
                        if type(slot) is int and 0 <= slot < len(paths) and "value" in fix:
                            _replace(answer, paths[slot], fix["value"])
                problems = check(answer)
            except Exception as error:
                if is_cancel(error) or getattr(error, "code", None) == "PROVIDER_CALL_BUDGET_EXHAUSTED":
                    raise
                outcome = "timeout" if is_timeout(error) else "failed"
                if outcome == "timeout" and not timeout_retried:
                    timeout_retried = True
                    continue
                if outcome == "timeout" and has_answer and problems:
                    # 局部重判两次超时，仍按已回读的原值和已有问题分级输出。
                    return answer, problems
                if isinstance(error, StageFailure) and (has_answer or attempt < last_attempt):
                    if not has_answer:
                        problems = [Problem((), "答复不是完整 JSON 对象。")]
                    break  # 只要可以解析旧回答，就保留上次已确认的字段。
                reason = "请求超时" if outcome == "timeout" else "处理异常"
                raise StageFailure(f"{stage}未完成（{reason}），请重新执行或检查原件。") from error
            finally:
                if records is not None:
                    usage = getattr(response, "usage", None)
                    records.append(CallRecord(stage, unit, attempt, round((time.monotonic() - started) * 1000),
                                              getattr(usage, "input_tokens", None), getattr(usage, "output_tokens", None),
                                              getattr(response, "model", None), len(problems), outcome))
            break
        if not problems:
            break
    return answer, problems


def request_images(fact_file: FactFile) -> tuple:
    return tuple(AIImageMaterial(fact_file.source_name, fact_file.sha256, part.media_type, part.binary,
                                 part.worksheet_name, part.page_number or part.index + 1)
                 for part in fact_file.images if part.binary is not None)


_PDF_PAGE = re.compile(r"^第([0-9]+)页$")
_PDF_PAGE_IN_TEXT = re.compile(r"第\s*([0-9]+)\s*页")
_CELL_POS = re.compile(r"^([A-Z]{1,3})([1-9][0-9]*)$")
_RANGE_POS = re.compile(r"^([A-Z]{1,3})([1-9][0-9]*):([A-Z]{1,3})([1-9][0-9]*)$")
_ROW_POS = re.compile(r"^([1-9][0-9]*)$")
_ROW_SPAN_POS = re.compile(r"^([1-9][0-9]*-[1-9][0-9]*)$")
_FILENAME_REF = re.compile(r"^[^|!]+?\|filename\|.*$")


def format_ref(ref: object, *, source_name: str | None = None, shipment: bool = False,
               column_name: str | None = None) -> str:
    """将内部位置编号转为经办人可读的原件/出货位置（包内唯一共用转换函数）。"""
    name_prefix = f"《{source_name}》" if source_name else ""
    if not isinstance(ref, str) or not ref.strip():
        return name_prefix
    text = ref.strip()
    if _FILENAME_REF.fullmatch(text):
        return f"{name_prefix}文件名" if source_name else "原文件名"
    area = position = None
    comment = False
    try:
        parsed = parse_ref(text)
        area, position, comment = parsed.area, parsed.position, parsed.comment
    except ValueError:
        comment = text.endswith("#批注")
        body = text[:-3] if comment else text
        if shipment and "!" in body:
            left, right = body.rsplit("!", 1)
            if _ROW_POS.fullmatch(right) or _CELL_POS.fullmatch(right) or _RANGE_POS.fullmatch(right):
                area, position = left, right
        if area is None:
            if shipment:
                return "出货记录"
            if page := _PDF_PAGE_IN_TEXT.search(body):
                return f"{name_prefix}第 {page[1]} 页"
            return name_prefix
    comment_text = "批注" if comment else ""
    if shipment:
        col_text = f"【{column_name}】" if column_name else ""
        if match := _ROW_POS.fullmatch(position):
            return f"出货记录第 {match[1]} 行{col_text}{comment_text}"
        if match := _CELL_POS.fullmatch(position):
            return f"出货记录第 {match[2]} 行{col_text}{comment_text}"
        if match := _RANGE_POS.fullmatch(position):
            rows = match[2] if match[2] == match[4] else f"{match[2]}-{match[4]}"
            return f"出货记录第 {rows} 行{col_text}{comment_text}"
        return "出货记录"
    if page := _PDF_PAGE.fullmatch(area):
        base = f"{name_prefix}第 {page[1]} 页"
        if position == "图像":
            return base
        if match := _ROW_POS.fullmatch(position):
            return f"{base}第 {match[1]} 行"
        if match := _ROW_SPAN_POS.fullmatch(position):
            return f"{base}第 {match[1]} 行"
        return base
    base = f"{name_prefix}工作表“{area}”"
    if match := _ROW_POS.fullmatch(position):
        return f"{base}第 {match[1]} 行{comment_text}"
    if match := _RANGE_POS.fullmatch(position):
        rows = match[2] if match[2] == match[4] else f"{match[2]}-{match[4]}"
        return f"{base}第 {rows} 行{comment_text}"
    if match := _CELL_POS.fullmatch(position):
        if column_name:
            return f"{base}第 {match[2]} 行【{column_name}】{comment_text}"
        return f"{base}{position}{comment_text}"
    if page := _PDF_PAGE_IN_TEXT.search(position):
        return f"{name_prefix}第 {page[1]} 页"
    return name_prefix


def format_shipment_row_label(match: dict, *, with_prefix: bool = False) -> str:
    """可能对应的出货行一律按出货记录表格行号显示。"""
    label = f"第 {match['number']} 行"
    return f"出货记录{label}" if with_prefix else label


_NUMBER = re.compile(r"(?<![\d.,])[-+]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?(?![\d.,])")
_ROW_TEXT = ("seq", "order", "container", "source_invoice", "origin", "destination", "goods", "remarks", "other")
_ACCOUNT_TEXT = ("payee", "title", "bank", "number")
_FEE_KINDS = ("customs", "tax", "port", "other")
_LABELS = {"payer": "付款抬头", "payer_full": "付款主体全称", "supplier": "供应商", "filename_supplier": "文件名供应商",
           "buyer": "发票购买方", "filename_payer": "文件名付款抬头", "filename_amount": "文件名请款额",
           "amount": "原单金额", "currency": "币种", "seq": "原序号", "order": "订单号", "container": "柜号",
           "source_invoice": "销售 Invoice", "business_date": "业务日期", "document_date": "原单日期",
           "origin": "出口地／申报地", "destination": "目的国", "goods": "品名", "remarks": "备注",
           "other": "其他信息", "payee": "收款方", "title": "账户户名", "bank": "开户行", "number": "收款账号",
           "period": "结算月", "name": "费用项目", "total": "单据合计"}


def _decimal(value):
    try:
        number = Decimal(str(value).strip().replace(",", ""))
    except (TypeError, ValueError, InvalidOperation):
        return None
    return number if number.is_finite() else None


def _read_field(book, file_id, evidence, *, numeric=False, filename_only=False, allow_filename=False):
    """取原文中的一项。数值须匹配完整数值，避免将 1200 尾部误当成 200。"""
    item = as_dict(evidence)
    ref, literal = item.get("ref"), item.get("text")
    if not isinstance(ref, str) or literal is None:
        return None
    literal = (value_text(literal) or "").strip()
    source_file = book.file(file_id)
    filename_refs = {file_id + "|filename|name", file_id + "|filename|" + source_file.source_name}
    if ref in filename_refs and (filename_only or allow_filename):
        source = book.file(file_id).source_name
    elif not filename_only and ref.startswith(file_id + "!"):
        source = book.value(ref)
        if source is None and source_file.kind == "pdf" and not numeric:
            # 折行的订单号和备注可引用同页连续文本行，按原文拼回；不能跨页或跨文件。
            span = re.fullmatch(r"(.+!第[0-9]+页!)([1-9][0-9]*)-([1-9][0-9]*)", ref)
            if span and book.value(span[1] + span[2]) is not None and book.value(span[1] + span[3]) is not None:
                lines = [book.value(span[1] + str(i)) for i in range(int(span[2]), int(span[3]) + 1)]
                if lines and all(isinstance(line, str) for line in lines):
                    source = "".join(lines)
    else:
        return None
    if source is None or not literal:
        return None
    source_text = value_text(source) or ""
    if filename_only:
        if numeric:
            source_text = " ".join(m.group(1) for m in re.finditer(r"付款\s*([-+]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?)\s*元", source_text))
        elif not re.search(re.escape(literal) + r"\s*付款", source_text):
            return None
    if numeric:
        selected = _decimal(literal)
        if selected is None and currency_code(literal):
            # 允许照录同一原文中的币种和完整金额，例如“¥300.00”。仍按完整数值边界核验。
            number = _NUMBER.search(literal)
            if number and re.search(r"(?<![A-Za-z0-9.,])" + re.escape(literal) + r"(?![A-Za-z0-9.,])", source_text):
                selected = _decimal(number[0])
        if selected is None:
            return None
        if type(source) in (int, float, Decimal):
            return selected if selected == _decimal(source) else None
        for token in _NUMBER.finditer(source_text):
            if _decimal(token[0]) == selected:
                return selected
        return None
    fact = book.fact(ref)
    if fact and isinstance(source, (int, Decimal)) and int(source) == source:
        if fact.number_format and re.fullmatch(r"0+", fact.number_format) and literal == str(source).zfill(len(fact.number_format)):
            return literal
    if isinstance(source, datetime) and literal in (source.isoformat(), str(source)):
        return literal
    if literal == source_text:
        return literal
    # 编号或账号不得从更长的字母数字串中截取。
    left = r"(?<![a-zA-Z0-9])" if literal[0].isascii() and literal[0].isalnum() else ""
    right = r"(?![a-zA-Z0-9])" if literal[-1].isascii() and literal[-1].isalnum() else ""
    if re.search(left + re.escape(literal) + right, source_text):
        return literal
    return None


class _SheetRange(NamedTuple):
    sheet: str
    left: int | None
    top: int
    right: int | None
    bottom: int


def _sheet_range(ref, file_id):
    try:
        position = parse_ref(ref)
        first_col, first_row, last_col, last_row = range_boundaries(position.position)
    except (ValueError, TypeError):
        return None
    if position.comment or position.file_id != file_id or not first_row or not last_row or first_row > last_row:
        return None
    return _SheetRange(position.area, first_col, first_row, last_col, last_row)


def _pdf_span(book, file_id, ref):
    """模型标出的同页收费范围或行锚点。两端均须在本份原件中有文字。"""
    if not isinstance(ref, str):
        return None
    match = re.fullmatch(rf"{re.escape(file_id)}!(第[0-9]+页)!([1-9][0-9]*)(?:-([1-9][0-9]*))?", ref)
    if not match:
        return None
    page, start, end = match.groups()
    end = end or start
    prefix = f"{file_id}!{page}!"
    if int(start) > int(end) or not book.fact(prefix + start) or not book.fact(prefix + end):
        return None
    return page, int(start), int(end)


def _pdf_required_fields(book, file_id, doc):
    # 仅采用模型给出的字段语义与收费范围。既有回答也可能把 PDF 表头列在 field_tables 中。
    required = []
    for section in ("pdf_headers", "field_tables"):
        for block in as_list(doc.get(section)):
            block = as_dict(block)
            span = _pdf_span(book, file_id, block.get("range"))
            if not span:
                continue
            for key in ("origin", "destination", "goods"):
                header = as_dict(block.get(key))
                if _read_field(book, file_id, header):
                    required.append((*span, key, header["ref"]))
    return required


def _invoice_item(text):
    # 税务发票的项目名可能带“*税收分类简称*”前缀；保留证据中的完整原文。
    match = re.fullmatch(r"\*[^*\r\n]+\*\s*([^*\r\n]+)", text)
    return match[1].strip() if match and match[1].strip() else text


def _page_match(book, file_id, info, anchor, numeric):
    """页图只在所引页找原文；行锚点以外的金额不能靠多次出现的值认定。"""
    prefix = info["ref"].removesuffix("图像")
    span = _pdf_span(book, file_id, anchor)
    matches = []
    for ref in book.file(file_id).facts:
        if not ref.startswith(prefix) or not ref[len(prefix):].isdecimal():
            continue
        value = _read_field(book, file_id, dict(info, ref=ref), numeric=numeric)
        if value is None:
            continue
        if span and span[0] == parse_ref(ref).area and span[1] <= int(ref[len(prefix):]) <= span[2]:
            return ref, value
        matches.append((ref, value))
    if matches and (not numeric or len(matches) == 1):
        return matches[0]
    return None


def _joined_fees(book, file_id, entry, proof, total):
    """PDF 相邻费用粘连时，须在同一收费行同时验证整串数字和加法。"""
    ref = proof.get("ref")
    span = _pdf_span(book, file_id, ref)
    if not span or proof.get("verified") is False or total is None:
        return None
    anchor = entry.get("source_ref")
    if anchor != ref and anchor != f"{file_id}!{span[0]}!图像":
        return None
    parts = [as_dict(as_dict(f).get("amount")) for f in as_list(entry.get("fees"))]
    if len(parts) < 2 or any(p.get("ref") not in (ref, f"{file_id}!{span[0]}!图像") for p in parts):
        return None
    texts = [(value_text(p.get("text")) or "").strip() for p in parts]
    amounts = [_decimal(t) for t in texts]
    if None in amounts or sum(amounts) != total:
        return None
    parts_text = [*texts, proof["text"].strip()]
    pattern = r"\s*".join(re.escape(t) for t in parts_text)
    if re.search(r"(?<![\d.,+-])" + pattern + r"(?![\d.,])", book.value(ref)):
        return amounts
    return None


def _interpret(book, file_id, answer):
    """组装业务结果，并给能通过重新识别纠正的问题标出精确字段路径。"""
    doc = as_dict(answer.get("doc"))
    source_name = book.file(file_id).source_name
    errors = []
    bill = {"file_id": file_id, "source_name": source_name, "rows": [], "notices": [], "evidence": {}, "error": ""}
    image_pages = {part.page_number or part.index + 1 for part in book.file(file_id).images}
    image_refs = {f"{file_id}!第{page}页!图像" for page in image_pages}

    image_fields = set()

    def issue(path, message):
        errors.append(Problem(path, message))

    def read(target, path, *, numeric=False, filename_only=False):
        item = _read_path(answer, path)
        if item is None or item == "" or item == {}:
            return None
        info = as_dict(item)
        if not filename_only and isinstance(info.get("ref"), str) and info["ref"] in image_refs and info.get("text") is not None:
            literal = value_text(info["text"])
            match = _page_match(book, file_id, info, target.get("source_ref"), numeric)
            if match:
                ref, result = match
                target["evidence"][".".join(map(str, path))] = {"ref": ref, "text": literal}
                return result
            result = _decimal(literal) if numeric else literal
            if result is not None:
                target["evidence"][".".join(map(str, path))] = {"ref": info["ref"], "text": literal, "verified": False}
                image_fields.add(_LABELS[path[-1]])
                return result
        allow_filename = path[-1] in ("supplier", "filename_supplier", "order", "source_invoice", "business_date")
        result = _read_field(book, file_id, item, numeric=numeric, filename_only=filename_only, allow_filename=allow_filename)
        label = _LABELS.get(path[-1], path[-1])
        if result is None:
            raw_ref = info.get("ref")
            issue(path, f"{label}在所引位置 {raw_ref or '未给位置'} 未能回读，请核对原件。")
            user_loc = format_ref(raw_ref) or "原件里"
            notice(target, "重要", "核对原件", f"{label}在{user_loc}没有核对到。", "请对照原件。")
            return None
        target["evidence"][".".join(map(str, path))] = {"ref": info["ref"], "text": value_text(info["text"])}
        return result

    for key in ("payer", "payer_full", "supplier", "filename_supplier", "period", "buyer"):
        bill[key] = read(bill, ("doc", key)) or ""
    bill["filename_supplier"] = bill["filename_supplier"] or bill["supplier"]
    month = str(as_dict(doc.get("period")).get("normalized", ""))
    bill["period_month"] = month if bill["period"] and re.fullmatch(r"[0-9]{4}(?:0[1-9]|1[0-2])", month) else ""
    invoice_doc = doc.get("kind") == "invoice"
    named_payer = (read(bill, ("doc", "filename_payer"), filename_only=True)
                   if invoice_doc or not (bill["payer"] or bill["payer_full"]) else None)
    named_amount = read(bill, ("doc", "filename_amount"), numeric=True, filename_only=True) if invoice_doc else None
    if invoice_doc and named_payer:
        bill["payer"] = named_payer
        if bill["buyer"] and (doc.get("same_buyer") is False or (
                doc.get("same_buyer") is not True and named_payer not in bill["buyer"])):
            notice(bill, "重要", "文件名与发票不符", f"文件名付款抬头 {named_payer} 与发票购买方 {bill['buyer']} 不符。", "请核实实际付款主体。")
            bill["payer_full"] = named_payer
        elif not bill["payer_full"] and bill["buyer"]:
            bill["payer_full"] = bill["buyer"]
    if not bill["payer"]:
        bill["payer"] = bill["payer_full"] or named_payer or (bill["buyer"] if invoice_doc else "")
    bill["payer_full"] = bill["payer_full"] or bill["payer"]
    if not bill["payer"]:
        bill["error"] = "原单和文件名都定不出付款抬头，请在文件名写明“××付款××元”。"

    raw_rows = as_list(answer.get("rows"))
    if not raw_rows:
        issue(("rows",), "未识别到原单收费行，请对照原单及合计补全。")
        bill["error"] = bill["error"] or "没有可核对的收费行，请检查原单。"
    if invoice_doc and len(raw_rows) > 1:
        message = "单票发票必须对应一条收费记录，请合并同一张票的费用项目、保留价税合计并重新核对。"
        issue(("rows",), message)
        bill["error"] = bill["error"] or "单票发票的收费记录未能唯一确定，无法安全使用文件名请款额；请检查单票原件后重新执行。"
    doc_currency = read(bill, ("doc", "currency"))
    accounts = {}
    raw_accounts = as_list(doc.get("accounts"))
    single_account = None
    for n, account in enumerate(raw_accounts):
        account = as_dict(account)
        acc = {k: read(bill, ("doc", "accounts", n, k)) or "" for k in _ACCOUNT_TEXT}
        acc["source_index"] = n  # 业务字号复核按本账户原件位置绑定，不使用账号传给对应模型。
        proofs = {k: bill["evidence"].get(f"doc.accounts.{n}.{k}", {}) for k in ("title", "number", "bank")}
        acc["from_image"] = any(p.get("verified") is False for p in proofs.values())
        title_ref = proofs["title"].get("ref")
        bank_ref = proofs["bank"].get("ref")
        if acc["title"] and acc["title"] == acc["bank"] and title_ref == bank_ref:
            cited = value_text(book.value(title_ref)) or ""
            if cited.count(acc["title"]) == 1:
                for role in ("title", "bank"):
                    issue(("doc", "accounts", n, role),
                          f"户名和开户行同时引用 {title_ref} 的同一处文字。请分别回读收款主体全称和开户银行。")
                    acc[role] = ""
        acc["confirmed"] = all(acc.get(k) for k in ("title", "bank", "number"))
        if len(raw_accounts) == 1:
            single_account = acc
        if isinstance(account.get("id"), str):
            accounts[account["id"]] = acc

    # 只使用模型从原件声明的字段、表头与收费区。规则表可一次说明表头，再按物理行逐格回读。
    table_columns = []
    if book.file(file_id).kind == "workbook":
        for n, table in enumerate(as_list(doc.get("field_tables"))):
            table = as_dict(table)
            area = _sheet_range(table.get("range"), file_id)
            if not area:
                continue
            for key in ("origin", "destination", "goods"):
                header = as_dict(table.get(key))
                pos = _sheet_range(header.get("ref"), file_id)
                if not pos or pos.sheet != area.sheet or not pos.left or pos.left != pos.right or pos.top != pos.bottom:
                    continue
                if pos.top >= area.top or (area.left and not area.left <= pos.left <= area.right):
                    continue
                if read(bill, ("doc", "field_tables", n, key)):
                    table_columns.append((area, key, get_column_letter(pos.left)))

    pdf_fields = (_pdf_required_fields(book, file_id, doc)
                  if book.file(file_id).kind == "pdf" and doc.get("kind") == "monthly" else [])
    amount_cells = {}
    for i, entry in enumerate(raw_rows):
        path = ("rows", i)
        entry = as_dict(entry)
        ref = entry.get("source_ref")
        row = {"file_id": file_id, "source_name": source_name, "row_id": f"{file_id}.{i + 1}",
               "source_ref": ref if isinstance(ref, str) else "", "payer": bill["payer"],
               "fees": [], "notices": [], "evidence": {}}
        for key in _ROW_TEXT:
            row[key] = read(row, (*path, key)) or ""
        # 核对模型已引用的备注：原样组合号不能在第一个逗号前被截断。
        # 程序只提示模型复核，不从原件自行生成后续编号。
        order = row["order"]
        if order and row["remarks"] and as_dict(entry.get("order")).get("separate_items") is not True:
            continuation = re.escape(order) + r"\s*[,，、]\s*(?=[A-Za-z0-9-]*[0-9])"
            if re.search(continuation, row["remarks"]):
                message = ("已回读备注“" + row["remarks"] + "”，订单“" + order
                           + "”之后还有编号。请核实组合订单是否完整并按原文取值；"
                             "若后文确属其他事项，保留已引订单，在该证据对象加 separate_items:true。")
                issue((*path, "order"), message)
                notice(row, "一般", "订单号待核对",
                       f"原单备注写“{row['remarks']}”，订单号“{order}”之后还有编号。", "请核对订单号是否完整。")
                row["order"] = ""
        if pdf_fields:
            span = _pdf_span(book, file_id, ref)
            if span:
                for page, start, end, key, header_ref in pdf_fields:
                    omitted = key not in entry or entry[key] == "" or entry[key] == {}
                    if page == span[0] and start <= span[1] <= span[2] <= end and omitted:
                        message = (f"原单 {header_ref} 已识别为{_LABELS[key]}表头，收费行 {ref} 遗漏此项。"
                                   "请从该行原文或原图逐项核对，给出具体取值及位置，确认该行为空则填 null。")
                        issue((*path, key), message)
                        notice(row, "一般", "核对原件",
                               f"未能从原单{format_ref(ref)}确认这一行的{_LABELS[key]}。", "请对照原件。")
        if table_columns:
            charge = _sheet_range(row["source_ref"], file_id)
            if charge and charge.top == charge.bottom and book.exists(row["source_ref"]):
                refs = {}
                for area, key, col in table_columns:
                    same_table = (area.sheet == charge.sheet and area.top <= charge.top <= area.bottom
                                  and (not area.left or not charge.left
                                       or area.left <= charge.right and charge.left <= area.right))
                    if same_table and not entry.get(key):
                        refs.setdefault(key, set()).add(f"{file_id}!{charge.sheet}!{col}{charge.top}")
                for key, candidates in refs.items():
                    if len(candidates) != 1:
                        issue((*path, key), f"收费行的{_LABELS[key]}存在多个表头位置，请给出本行的具体证据。")
                        notice(row, "一般", "核对原件", f"{_LABELS[key]}所在列无法唯一确定。", "请对照原件。")
                        continue
                    cell_ref = next(iter(candidates))
                    cell_value = value_text(book.value(cell_ref))
                    if cell_value:
                        row[key] = cell_value
                        row["evidence"][f"rows.{i}.{key}"] = {"ref": cell_ref, "text": cell_value}
        if invoice_doc and row["goods"]:
            row["goods"] = _invoice_item(row["goods"])
        # PDF 图像不足以由程序回读时，保留原页位置和待核实提示。
        if not (row["source_ref"].startswith(file_id + "!") and (book.exists(row["source_ref"]) or row["source_ref"] in image_refs)):
            issue((*path, "source_ref"), f"第 {i + 1} 个收费行的原件位置 {row['source_ref']} 无法回读。")
            notice(row, "重要", "核对原件", "这一收费行在原件里没有核对到。", "请对照原件。")
        for key in ("business_date", "document_date"):
            literal = read(row, (*path, key))
            iso = as_dict(entry.get(key)).get("normalized")
            try:
                normalized = date.fromisoformat(str(iso))
            except ValueError:
                normalized = None
            if literal:
                try:
                    original_day = datetime.fromisoformat(literal).date()
                except ValueError:
                    original_day = None
                if original_day and normalized != original_day:
                    normalized = original_day
            row[key] = normalized.isoformat() if literal and normalized else literal or ""
        row["invoice_date"] = row["document_date"] if invoice_doc else ""
        raw_currency = read(row, (*path, "currency")) or doc_currency
        unit = currency_code(raw_currency) or currency_code(doc_currency)
        row["currency"] = unit or "CNY"
        if not unit:
            notice(row, "一般", "币种缺失", "原单币种未能确定，以 CNY 汇总。", "请核对。")
        row["amount"] = read(row, (*path, "amount"), numeric=True)
        amount_proof = row["evidence"].get(f"rows.{i}.amount", {})
        joined = _joined_fees(book, file_id, entry, amount_proof, row["amount"]) if book.file(file_id).kind == "pdf" else None
        for j, fee in enumerate(as_list(entry.get("fees"))):
            fee = as_dict(fee)
            fee_path = (*path, "fees", j)
            label = read(row, (*fee_path, "name"))
            if joined:
                amount = joined[j]
                row["evidence"][f"rows.{i}.fees.{j}.amount"] = {
                    "ref": amount_proof["ref"], "text": value_text(fee["amount"]["text"])}
            else:
                amount = read(row, (*fee_path, "amount"), numeric=True)
            kind = fee.get("kind") if fee.get("kind") in _FEE_KINDS else "other"
            if label and kind == "tax" and not invoice_doc:
                # 同一原文中费率和项目名连写时，保留完整费用列名。不同格或不同词不拼接。
                proof = row["evidence"][".".join(map(str, (*fee_path, "name")))]
                source = value_text(book.value(proof["ref"])) or ""
                groups = set(re.findall(r"(?<!\S)(?:[0-9]+(?:[.,][0-9]+)?[%％])?"
                                        + re.escape(label) + r"(?!\S)", source))
                if len(groups) == 1:
                    label = groups.pop()
                    proof["text"] = label
            if label and book.file(file_id).kind == "pdf":
                # PDF 的中文项目表头可能用字间空格对齐，证据仍记录逐字原文。
                label = re.sub(r"(?<=[\u3400-\u9fff])[ \t]+(?=[\u3400-\u9fff])", "", label)
            if invoice_doc and label:
                label = _invoice_item(label)
            if invoice_doc and kind == "tax" and amount is not None:
                rate_only = label and re.fullmatch(r"[0-9]+(?:[.,][0-9]+)?\s*[%％]", label.strip())
                if rate_only:
                    name_path = (*fee_path, "name")
                    message = "当前名称只有税率，请引用原单单独列示此笔税费金额的项目名称或金额栏表头；无此标题则给 null。"
                    issue(name_path, message)
                    proof_key = ".".join(map(str, name_path))
                    row["evidence"][proof_key + ".rate"] = row["evidence"].pop(proof_key)
                if rate_only or not label:
                    # 独列的金额及种类已识别。未获原件项目名时，以规格类别保留费用金额并明确提示。
                    label = "税额"
                    notice(row, "一般", "核对原件", "单列税费的原件项目名称尚未确认，按税额列示。", "请对照原件。")
            row["fees"].append({"kind": kind, "name": label or "", "amount": amount})
        if invoice_doc:
            # 只有一个非税项目时，可补空品名，或纠正从同一项目原文截取的星号间税收分类。
            items = [(j, fee) for j, fee in enumerate(row["fees"]) if fee["kind"] != "tax"]
            if len(items) == 1:
                j, fee = items[0]
                proof = row["evidence"].get(f"rows.{i}.fees.{j}.name")
                if proof and proof.get("verified") is not False and fee["name"]:
                    goods_key = f"rows.{i}.goods"
                    goods_proof = row["evidence"].get(goods_key, {})
                    source = value_text(book.value(proof["ref"])) or ""
                    classification = rf"(?:^|\s)\*{re.escape(row['goods'])}\*\s*{re.escape(fee['name'])}(?=\s|$)"
                    same_item = goods_proof.get("ref") == proof["ref"] and re.search(classification, source)
                    if (not row["goods"] and not entry.get("goods")) or same_item:
                        row["goods"] = fee["name"]
                        row["evidence"][goods_key] = dict(proof)
        amount_ref = as_dict(entry.get("amount")).get("ref")
        if book.file(file_id).kind == "workbook" and row["amount"] is not None and isinstance(amount_ref, str):
            previous = amount_cells.setdefault(amount_ref, i)
            if previous != i:
                message = f"两个收费行引用同一金额格 {amount_ref}，请核对各行原件位置和金额，避免重复请款。"
                notice(row, "重要", "金额核对",
                       f"有两笔收费都对应到{format_ref(amount_ref)}的金额。", "请对照原单核对，避免重复请款。")
                issue(("rows", previous, "amount"), message)
                issue((*path, "amount"), message)
        fee_amounts = [f["amount"] for f in row["fees"]]
        component_sum = sum(fee_amounts, Decimal(0)) if fee_amounts and None not in fee_amounts else None
        if row["amount"] is None and entry.get("amount") is None:
            # 无单列行金额时，使用原单各个独立收费项目之和。已给出但回读失败的行额不替换。
            row["amount"] = component_sum
        if row["amount"] is None:
            notice(row, "重要", "金额核对", "行金额无法核实。", "请核对原单金额及各项费用。")
        elif component_sum is not None and component_sum != row["amount"]:
            message = f"构成合计 {component_sum} 与行金额 {row['amount']} 相差 {row['amount'] - component_sum}。"
            notice(row, "重要", "金额核对", message, "请核对原单金额及各项费用。")
            issue((*path, "fees"), message)
            issue((*path, "amount"), message)
        row["request_amount"] = row["amount"]
        if invoice_doc and doc.get("filename_amount") is not None:
            row["request_amount"] = named_amount if len(raw_rows) == 1 else None
        key = entry.get("account_id") or doc.get("account_id")
        acc = single_account or (accounts.get(key) if isinstance(key, str) else None)
        row["account"] = dict(acc or {"confirmed": False})
        if not row["account"]["confirmed"]:
            notice(bill, "重要", "收款账户待核实", "收款账户无法确定。", "请核实收款户名、开户行和账号后付款。")
        bill["rows"].append(row)

    totals = {}
    currency_closed = set()
    for n, raw in enumerate(as_list(doc.get("totals"))):
        path = ("doc", "totals", n)
        # 缺层时只退回这一项；显式 null 表示没印合计。其余非空证据仍由 read 登记回读问题。
        if raw and ("total" not in as_dict(raw) or raw["total"] in ("", {})):
            issue(path, '合计项缺少 total 证据，请按 {"total":证据} 补正该项。')
            notice(bill, "重要", "原单合计没有核对", "原单上的合计没能读出来，没有和各行收费核对。",
                   "请对照原单核对合计，看有没有漏掉的收费行。")
            continue
        unit = currency_code(read(bill, (*path, "currency")) or doc_currency) or "CNY"
        total = read(bill, (*path, "total"), numeric=True)
        if total is None:
            continue
        totals[unit] = total
        amounts = [row["amount"] for row in bill["rows"] if row["currency"] == unit]
        if amounts and None not in amounts and sum(amounts, Decimal(0)) == total:
            currency_closed.add(unit)
        else:
            observed = sum((a for a in amounts if a is not None), Decimal(0))
            message = f"{unit} 行金额合计 {observed} 与原单合计 {total} 无法闭合，差 {total - observed}。"
            notice(bill, "重要", "金额核对", message, "请核对收费行及合计。")
            # 整单少行只能通过重新核对收费行清单纠正；已确认的单据抬头、账户等不重问。
            issue(("rows",), message)
            issue((*path, "total"), message)
    if invoice_doc and named_amount is not None:
        printed = next(iter(totals.values()), None) if len(totals) == 1 else None
        if printed is None and len(bill["rows"]) == 1:
            printed = bill["rows"][0]["amount"]
        if printed is not None and printed != named_amount:
            notice(bill, "重要", "文件名与发票不符", f"文件名请款额 {money_text(named_amount)} 与发票价税合计 {money_text(printed)} 不符。", "请核实付款金额。")
    bill["totals"] = totals
    numbered = [r for r in bill["rows"] if str(r["seq"]).isdecimal()]
    if len(numbered) == len(bill["rows"]) and len(numbered) > 1:
        for before, after in zip(numbered, numbered[1:]):
            if int(after["seq"]) != int(before["seq"]) + 1 and after["currency"] in currency_closed:
                notice(after, "一般", "原单序号不连续",
                       f"原单序号从 {before['seq']} 跳到 {after['seq']}，各行相加和原单合计一致。", "请对照原单看一下。")
    if image_fields:
        category = "收款账户只能从图片上认出" if any(r["account"].get("from_image") for r in bill["rows"]) else "核对原件图片"
        notice(bill, "重要", category, "、".join(sorted(image_fields)) + "只能从图片上认出。", "请对照原页确认。")
    return bill, errors


def replay_file(book: FactBook, file_id: str, answer: dict) -> dict:
    """零调用回放原单回答，复用正式路径的证据与算术校验。"""
    return _interpret(book, file_id, answer)[0]


def recognize_file(service, book: FactBook, file_id: str, *, records: list[CallRecord] | None = None) -> dict:
    fact_file = book.file(file_id)
    common, media = load_prompt(PROMPT_FILE).split("【工作簿资料】")
    workbook, pdf = media.split("【PDF资料】")
    instructions = pdf if fact_file.kind == "pdf" else workbook
    prompt = (f"{common.rstrip()}\n\n{instructions.strip()}\n\n文件名引用 {file_id}|filename|name\t{fact_file.source_name}\n"
              f"【文件】\n{fact_file.text}")
    answer, _ = ask_with_reask(service, prompt, lambda value: _interpret(book, file_id, value)[1],
                               stage="原单识别", unit=file_id, timeout=ATTEMPT_TIMEOUT_SECONDS,
                               images=request_images(fact_file), records=records)
    return replay_file(book, file_id, answer)
