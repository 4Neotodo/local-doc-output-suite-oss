"""源实现：对应通用模块。"""
from __future__ import annotations

import json
import re
import time
import unicodedata
from dataclasses import dataclass
from datetime import date, datetime, time as dtime
from decimal import Decimal, InvalidOperation
from itertools import permutations
from pathlib import Path
from typing import Callable

from local_doc_output.ai_structuring import AITextRequest
from local_doc_output.source_materials import AIImageMaterial

from .facts import FactBook, parse_ref
from .notices import fee_text, money, notice, read_from

PROMPT_DIR = Path(__file__).with_name("prompts")
MAX_REASKS = 2
SUSPICIOUS_PRICE_FACTOR = Decimal("1.13")
NAME_TITLE, AMOUNT_TITLE = "收费名称对不上原单", "收费金额对不上原单"
HEADER_LABELS = {"vendor": "出账单位", "bill_no": "原单编号", "bill_to": "账单抬头", "container": "柜号",
                 "transport_ref": "运输单号", "bill_date": "账单日期", "business_date": "业务日期", "route": "路线"}
FEE_LABELS = {"name": "名称", "amount": "金额", "price": "单价", "quantity": "数量", "unit": "计价单位",
              "currency_evidence": "币种", "business_key": "备注单号", "business_date": "日期"}
ACCOUNT_LABELS = {"name": "户名", "bank": "开户行", "number": "账号", "currency": "币种"}


class StageFailure(RuntimeError):
    """技术失败：模型输出不是完整 JSON 对象等（basis_rule_spec §3.5 第三项、人类规格 §9）。"""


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


def currency_code(value: object) -> str | None:
    return value if isinstance(value, str) and re.fullmatch(r"[A-Z]{3}", value) else None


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
        raise StageFailure(f"模型输出不是完整的 JSON（{error.msg}，位置 {error.pos}）") from error
    if not isinstance(value, dict):
        raise StageFailure("模型输出不是 JSON 对象")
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
    attempt: int  # 0 为首次，之后记录实际重问序号
    elapsed_ms: int
    input_tokens: int | None
    output_tokens: int | None
    model: str | None
    problems_after: int
    targets: tuple[tuple, ...] = ()


@dataclass
class Problem:
    """一条退回模型的出错条目。key 用于识别同一问题，text 是给模型看的说明。"""

    key: tuple
    text: str


def ask_with_reask(service, prompt: str, check: Callable[[dict], list[Problem]], *, stage: str, unit: str,
                   timeout: float, images: tuple = (), records: list[CallRecord] | None = None,
                   max_reasks: int = MAX_REASKS, initial_effort: str | None = "low", repair=None,
                   repair_effort: str | None = None, response_fields: tuple[str, ...] = (),
                   max_attempts: int | None = None, complete: Callable[[dict], bool] | None = None) -> tuple[dict, list[Problem]]:
    """先取得符合业务结构的完整回答，再按阶段修订有问题的字段。"""
    answer: dict | None = None
    problems: list[Problem] = []
    attempt, field_reasks = 0, 0
    format_limit = max_reasks if complete is not None else (1 if response_fields else 0)
    while True:
        targets = tuple(p.key for p in problems)
        merge = None
        if answer is None:
            text = prompt
            if attempt:
                if complete is None:
                    text += "\n\n【整体格式补正】\n输出必须直接是约定的 JSON 对象，不加外层包装。"
                targets = (("structure",),)
            effort = None if attempt else initial_effort
        else:
            field_reasks += 1
            if repair is not None:
                text, merge = repair(answer, problems)
            else:
                listing = "\n".join(p.text for p in problems)
                text = (f"{prompt}\n\n【你上次的输出】\n{json.dumps(answer, ensure_ascii=False)}\n\n"
                        f"【需要更正】\n{listing}")
            effort = repair_effort
        started = time.monotonic()
        response = service.generate_text(AITextRequest(
            text, images=images, attempt_timeout_seconds=timeout, reasoning_effort=effort))
        elapsed = round((time.monotonic() - started) * 1000)
        format_error = None
        try:
            reply = parse_json_object(response.content)
            if answer is None and complete is not None and not complete(reply):
                raise StageFailure("原单识别回答不完整")
            if answer is None and any(
                not isinstance(reply.get(k), dict if k == "doc" else list) for k in response_fields
            ):
                raise StageFailure("模型回答缺少约定的顶层字段或字段类型不符：" + "、".join(response_fields))
        except StageFailure as error:
            if answer is None or merge is None:
                format_error = error
        else:
            answer = merge(reply) if merge else reply
            problems = check(answer)
        if records is not None:
            usage = response.usage
            records.append(CallRecord(stage, unit, attempt, elapsed,
                                      getattr(usage, "input_tokens", None), getattr(usage, "output_tokens", None),
                                      response.model, 1 if format_error else len(problems), targets))
        attempt += 1
        if format_error:
            if (answer is not None or attempt > format_limit
                    or (max_attempts is not None and attempt >= max_attempts)):
                raise format_error
            continue
        if not problems or field_reasks >= max_reasks or (max_attempts is not None and attempt >= max_attempts):
            return answer, problems


def decimal(value):
    if value is None or isinstance(value, bool):
        return None
    text = unicodedata.normalize("NFKC", str(value)).strip()
    # 金额可能带原印货币符号。币种由独立字段确定，符号只用于回读数值。
    if text and unicodedata.category(text[0]) == "Sc":
        text = text[1:].strip()
    try:
        d = Decimal(text.replace(",", ""))
    except InvalidOperation:
        return None
    return d if d.is_finite() else None


def day(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    value = str(value or "").strip()
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y年%m月%d日", "%Y%m%d",
                "%d-%b-%Y", "%d-%b-%y", "%d %b %Y", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(value, fmt).date()
        except ValueError:
            continue
    return None


def compact(value):
    return " ".join(unicodedata.normalize("NFKC", str(value or "")).split()).casefold()


def located(book, file_id, ref):
    try:
        return parse_ref(ref).file_id == file_id and book.exists(ref)
    except ValueError:
        return False


def filename_ref(file_id, ref):
    return ref in ("文件名", f"{file_id}文件名")


def bound(book, file_id, value, ref):
    """字段可逐字回读到所指原格，文件名作为独立线索来源。"""
    if not present(value):
        return False
    needle = compact(value)
    if filename_ref(file_id, ref):
        return needle in compact(book.file(file_id).source_name)
    if not located(book, file_id, ref):
        return False
    values = [compact(value_text(book.value(k))) for k in book.covered(ref)]
    if any(needle in text for text in values):
        return True
    if len(values) > 1 and book.file(file_id).kind == "pdf":
        fragments = re.split(r"\s*/\s*", needle)
        remaining = iter(values)
        return len(fragments) > 1 and all(part and any(part in value for value in remaining) for part in fragments)
    return False


_ROUTE_SEGMENTS_RE = re.compile(r"[^\W_]+")


def _route_bound(book, file_id, value, ref):
    """路线专用回读：仅限本文件正文位置，先跑现有 bound，不通过时按顺序核对连续文字和数字段。"""
    if not present(value) or filename_ref(file_id, ref) or not located(book, file_id, ref):
        return False
    if bound(book, file_id, value, ref):
        return True
    segments = _ROUTE_SEGMENTS_RE.findall(unicodedata.normalize("NFKC", value).casefold())
    if not segments:
        return False
    haystack = "\n".join(
        unicodedata.normalize("NFKC", value_text(book.value(k)) or "").casefold()
        for k in book.covered(ref)
    )
    pos = 0
    for segment in segments:
        found = haystack.find(segment, pos)
        if found < 0:
            return False
        pos = found + len(segment)
    return True


def _read_route(book, fid, entry):
    field = read_field(book, fid, entry)
    if field["v"]:
        return field
    entry = as_dict(entry)
    value, ref = entry.get("v", entry.get("value")), entry.get("ref")
    if _route_bound(book, fid, value, ref):
        return {"v": value, "ref": ref}
    return {"v": None, "ref": None}


def read_field(book, fid, entry, *, filename=False):
    entry = as_dict(entry)
    value, ref = entry.get("v", entry.get("value")), entry.get("ref")
    if filename_ref(fid, ref):
        ref = "文件名"
    if (filename or ref != "文件名") and bound(book, fid, value, ref):
        return {"v": value, "ref": ref}
    return {"v": None, "ref": None}


def _money_input(value, ref):
    if isinstance(value, dict):
        return value.get("v", value.get("value")), value.get("ref") or ref
    return value, ref


def bound_money(book, fid, value, ref, *, allow_fragment=False):
    value, ref = _money_input(value, ref)
    number = decimal(value)
    if number is None or not located(book, fid, ref):
        return None
    for cell in book.covered(ref):
        if book.number(cell) == number:
            return number
        if book.file(fid).kind == "pdf":
            text = unicodedata.normalize("NFKC", value_text(book.value(cell)) or "")
            tokens = re.findall(r"(?<![\d.])[-+]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?(?![\d.])", text)
            if any(decimal(token) == number for token in tokens):
                return number
            if allow_fragment:
                spelling = str(value).strip()
                forms = {spelling, format(number, "f"), format(number, ",f")}
                for form in forms:
                    # 容许前列数值粘在左侧。尾侧仍须到达当前数值末端，负数不可作为正值片段。
                    if re.search(r"(?<![-+.])" + re.escape(form) + r"(?![\d.])", text):
                        return number
    return None


def _number_form(number):
    whole, _, fraction = format(abs(number).normalize(), "f").partition(".")
    return ("-" if number < 0 else "") + format(int(whole), ",").replace(",", ",?") + (
        rf"\.{fraction}0*" if fraction else r"(?:\.0+)?")


def _spliced(book, fid, refs, numbers, unread):
    """PDF 相邻几列的数会连成一串，如数量 0.4760 和单价 3200 连成 0.47603200。
    整串正好由同一行读到的单价、数量、金额拼成，没核到的都在其中，且数量乘单价按分等于金额，才算核到。"""
    if (book.file(fid).kind != "pdf" or None in numbers.values()
            or abs(numbers["price"] * numbers["quantity"] - numbers["amount"]) > Decimal("0.005")):
        return False
    forms = {key: _number_form(number) for key, number in numbers.items()}
    patterns = ["".join(forms[key] for key in order) for size in (2, 3)
                for order in permutations(forms, size) if unread <= set(order)]
    rows = set.intersection(*(set(book.covered(ref)) if located(book, fid, ref) else set() for ref in refs))
    return any(re.fullmatch(pattern, run) for row in rows
               for run in unicodedata.normalize("NFKC", value_text(book.value(row)) or "").split()
               for pattern in patterns)


def read_date(book, fid, value):
    field = read_field(book, fid, value)
    parsed = day(field["v"])
    return {"v": parsed.isoformat(), "ref": field["ref"]} if parsed else None


def _row_key(ref):
    """月结拖车 v14 的原格行定位，保留 Excel 行号与批注位置。"""
    try:
        parsed = parse_ref(ref)
    except ValueError:
        return None
    match = re.fullmatch(r"(?:[A-Z]{1,3})?([1-9][0-9]*)", parsed.position)
    return (parsed.file_id, parsed.area, int(match[1])) if match else None


def _bill_refs(value):
    if isinstance(value, list):
        for entry in value:
            yield from _bill_refs(entry)
    elif isinstance(value, dict):
        for key, entry in value.items():
            if key == "ref" or key.endswith("_ref"):
                if present(entry):
                    yield entry
            elif key == "refs":
                yield from (ref for ref in as_list(entry) if present(ref))
            else:
                yield from _bill_refs(entry)


def _pdf_page_image_ref(book, fid, ref):
    """PDF 原单某页附有页图且账户字段引用该页图像行时，统一规范为 `{fid}!第N页!图像`。"""
    source = book.file(fid)
    if source.kind != "pdf" or not present(ref):
        return None
    match = re.fullmatch(
        rf"{re.escape(fid)}!第([1-9]\d*)页(?:\s+|!)(?:附图像.*|图像)",
        ref.strip(),
    )
    if not match:
        return None
    page_no = int(match.group(1))
    has_image = any(
        getattr(img, "binary", None) is not None
        and (getattr(img, "page_number", None) or getattr(img, "index", 0) + 1) == page_no
        for img in source.images
    )
    return f"{fid}!第{page_no}页!图像" if has_image else None


def _account_image_eligible_refs(raw):
    for account in map(as_dict, as_list(as_dict(raw).get("accounts"))):
        for key in ("name", "bank", "number", "currency_evidence"):
            yield from _bill_refs(account.get(key))


def _non_account_image_refs(raw):
    for key, value in as_dict(raw).items():
        if key == "accounts":
            for account in map(as_dict, as_list(value)):
                for sub_key, sub_val in account.items():
                    if sub_key not in ("name", "bank", "number", "currency_evidence"):
                        yield from _bill_refs(sub_val)
        else:
            yield from _bill_refs(value)


def _invalid_position_problems(book, fid, raw):
    kind = book.file(fid).kind
    problems = []
    seen = set()

    def check_ref(ref, *, allow_page_image):
        if ref in seen:
            return
        seen.add(ref)
        if filename_ref(fid, ref) or located(book, fid, ref):
            return
        if allow_page_image and _pdf_page_image_ref(book, fid, ref):
            return
        try:
            parsed = parse_ref(ref)
            pattern = r"[1-9]\d*(?:[:-][1-9]\d*)?" if kind != "workbook" else (
                r"[1-9]\d*|[A-Z]{1,3}[1-9]\d*(?::[A-Z]{1,3}[1-9]\d*)?")
            valid = parsed.file_id == fid and bool(re.fullmatch(pattern, parsed.position))
        except ValueError:
            valid = False
        if not valid:
            example = f"{fid}!表名!A9" if kind == "workbook" else f"{fid}!第1页!9"
            problems.append(Problem(("invalid_ref", ref),
                f"无效原件位置「{ref}」。请原样使用输入中的位置令牌，例如 {example}。"
                "同一行有多个金额也只填行位置，不在位置末尾加列名或说明。"))

    # 非账户字段先检，确保即使与账户共用同一页图位置也仍判无效；页图位置仅限收款账户字段豁免。
    for ref in dict.fromkeys(_non_account_image_refs(raw)):
        check_ref(ref, allow_page_image=False)
    for ref in dict.fromkeys(_account_image_eligible_refs(raw)):
        check_ref(ref, allow_page_image=True)
    return problems


def _coverage_problems(book, file_id, answer, rows):
    """改写自月结拖车 v14 _coverage_problems，使用本包的收费项定界。"""
    fact_file = book.file(file_id)
    if fact_file.kind != "workbook":
        return []
    referenced = set()
    for ref in _bill_refs(answer):
        if _row_key(ref) is not None and ref in fact_file.facts:
            referenced.add(ref)
    for entry in as_list(answer.get("unused")):
        for ref in [entry] if isinstance(entry, str) else _bill_refs(entry):
            referenced.update(book.covered(ref))
    business = {}
    for row in rows:
        key = _row_key(row["amount_ref"]) or _row_key(row["row_ref"])
        if key and key[0] == file_id:
            business[key] = row["item_id"]
    problems = []
    for ref, fact in fact_file.facts.items():
        key = _row_key(ref)
        if key in business and ref not in referenced:
            problems.append(Problem(("cell", ref, business[key]),
                                    f"收费项 {business[key]} 的 {ref}（{value_text(fact.value)}）未被字段引用或列入 unused。"))
    return problems


def _currency(book, fid, entry, doc=None):
    """币种由模型判读，程序核对三字母格式及所引原文。"""
    doc = doc or {}
    code = currency_code(entry.get("currency") or doc.get("currency"))
    evidence = entry.get("currency_evidence")
    if evidence is None and code == currency_code(doc.get("currency")):
        evidence = doc.get("currency_evidence")
    field = read_field(book, fid, evidence)
    if code and not field["v"]:
        raw = as_dict(evidence)
        value, ref = raw.get("v", raw.get("value")), raw.get("ref")
        if present(value) and located(book, fid, ref) and any(
            compact(value) in compact(book.file(fid).facts[cell].number_format) for cell in book.covered(ref)
        ):
            field = {"v": value, "ref": ref}
    return code, field


def _has_currency_claim(entry):
    return bool(entry.get("currency") or entry.get("currency_evidence"))


def _checked_currency(book, fid, entry, doc):
    code, evidence = _currency(book, fid, entry, doc)
    if code and evidence["v"]:
        return code, evidence, "已核"
    if not (_has_currency_claim(entry) or _has_currency_claim(doc)):
        return "CNY", evidence, "原件未注明"
    return code, evidence, "待复核"


def _source_totals(book, fid, raw, doc, problems):
    source_totals = []
    grouped = {}
    for index, item in enumerate(map(as_dict, as_list(raw.get("totals"))), 1):
        value, ref = _money_input(item.get("amount"), item.get("ref"))
        amount = bound_money(book, fid, value, ref, allow_fragment=True)
        code, evidence, status = _checked_currency(book, fid, item, doc)
        if amount is None:
            problems.append(Problem(("total_source", index),
                                    f"原单合计 {index} 缺少可回读的金额，请按原格补正。"))
        if status == "待复核":
            problems.append(Problem(("total_currency", index),
                                    f"原单合计 {index} 的币种待复核，请补三字母币种代码及原文和位置。"))
        if amount is None:
            continue
        payable = item.get("payable")
        total = {"index": index, "currency": code, "amount": money_text(amount), "ref": ref,
                 "payable": payable if type(payable) is bool else None, "currency_evidence": evidence,
                 "currency_status": status}
        source_totals.append(total)
        if code:
            grouped.setdefault(code, []).append(total)
    selected = {}
    for code, group in grouped.items():
        payable = group if len(group) == 1 else [t for t in group if t["payable"] is True]
        if len(payable) != 1:
            problems.append(Problem(("payable", code),
                                    f"{code} 的合计 {', '.join(str(t['index']) for t in group)} 须明确标记唯一应付合计。"))
            continue
        choice = payable[0]
        if choice["currency_status"] != "待复核":
            selected[code] = Decimal(choice["amount"])
    return source_totals, selected


def _quantity_text(quantity: Decimal) -> str:
    return format(quantity.normalize(), "f")


def _suspicious_unit_price(amount, quantity, price) -> bool:
    return (
        amount is not None
        and quantity is not None
        and price is not None
        and abs(amount) > abs(quantity * price) * SUSPICIOUS_PRICE_FACTOR
    )


def _record(book, fid, raw, problems, *, reviewed_amounts=(), clear_suspicious_prices=False, reviewed_prices=()):
    source = book.file(fid)
    problems.extend(_invalid_position_problems(book, fid, raw))
    doc = as_dict(raw.get("doc"))
    header = {k: (_read_route(book, fid, doc.get(k)) if k == "route"
                  else read_field(book, fid, doc.get(k), filename=k == "bill_no"))
              for k in ("vendor", "bill_no", "bill_to", "container", "bill_date", "transport_ref", "route")}
    business_date_field = read_field(book, fid, doc.get("business_date"))
    for key in ("vendor", "bill_no", "bill_to", "container", "transport_ref", "bill_date", "business_date", "route"):
        raw_field = doc.get(key)
        original = as_dict(raw_field)
        reported = raw_field if isinstance(raw_field, str) else original.get("v", original.get("value"))
        bound_value = business_date_field["v"] if key == "business_date" else header[key]["v"]
        if present(reported) and not bound_value:
            problems.append(Problem(("header", key),
                                    f"{key} 已识别原文「{reported}」未能按位置回读。请补 {{\"v\":\"原文\",\"ref\":\"原格\"}}。"))
    keys = []
    for i, entry in enumerate(map(as_dict, as_list(raw.get("keys")))):
        item = read_field(book, fid, entry, filename=True)
        if item["v"]:
            keys.append({**item, "role": entry.get("role")})
        elif present(entry.get("v", entry.get("value"))):
            problems.append(Problem(("key", i), "请原样抄录对应原格或文件名中的业务单号。"))
    filename = {}
    for role in ("pis", "invoices", "bill_nos"):
        filename[role] = []
        for item in as_list(as_dict(raw.get("filename_clues")).get(role)):
            value = item.get("v", item.get("value")) if isinstance(item, dict) else item
            if bound(book, fid, value, "文件名"):
                filename[role].append(value)
                if role != "bill_nos":
                    keys.append({"v": value, "ref": "文件名"})
            elif present(value):
                problems.append(Problem(("filename", role, value), f"文件名没有原样出现的线索 {value}，请更正。"))
    bill_no = header["bill_no"]
    if bill_no["ref"] == "文件名" and bill_no["v"] not in filename["bill_nos"]:
        filename["bill_nos"].append(bill_no["v"])
    if not bill_no["v"] or bill_no["ref"] == "文件名":
        body_number = next((k for k in keys if k.get("role") == "原单号" and k["ref"] != "文件名"), None)
        if body_number:
            header["bill_no"] = {"v": body_number["v"], "ref": body_number["ref"]}
        elif filename["bill_nos"]:
            header["bill_no"] = {"v": filename["bill_nos"][0], "ref": "文件名"}
    # 只暂存已回读的候选。关联与核价继续使用原来的 bill_no。
    body_keys = [key for key in keys if key["ref"] != "文件名"]
    candidates = [bill_no] if bill_no["ref"] != "文件名" else []
    candidates.extend(key for key in body_keys if key.get("role") == "原单号")
    candidates.extend({"v": value, "ref": "文件名"} for value in filename["bill_nos"])
    candidates.append(header["transport_ref"])
    candidates.extend(key for key in body_keys if key.get("role") == "运输单号")
    numbers = {}
    for item in candidates:
        if present(item["v"]):
            numbers.setdefault(compact(item["v"]), {"v": item["v"], "ref": item["ref"]})
    fees, inline_notices, unverified_unit_items = [], [], []
    for i, fee in enumerate(map(as_dict, as_list(raw.get("fees"))), 1):
        model_amount, amount_ref = _money_input(fee.get("amount"), fee.get("amount_ref"))
        amount = decimal(model_amount)
        if amount is None:
            if present(model_amount):
                problems.append(Problem(("amount", i), f"收费项 {i} 的已报金额无法读取，请原样给出可读取的金额和位置。"))
            continue
        name = read_field(book, fid, fee.get("name"))
        original_name = as_dict(fee.get("name"))
        raw_name = name["v"] or original_name.get("v") or original_name.get("value") or fee.get("name")
        if not present(raw_name):
            raw_name = "原单收费名称待核"
        row_ref = name["ref"] or original_name.get("ref")
        if not name["v"]:
            if present(row_ref) and any(p.key == ("invalid_ref", row_ref) for p in problems):
                problems.append(Problem(("name", i), f"收费项 {i}「{raw_name}」的名称位置无效，请补正。"))
        checked_amount = bound_money(book, fid, model_amount, amount_ref, allow_fragment=True)
        price_value, price_ref = _money_input(fee.get("price"), fee.get("price_ref"))
        quantity_value, quantity_ref = _money_input(fee.get("quantity"), fee.get("quantity_ref"))
        price = bound_money(book, fid, price_value, price_ref)
        quantity = bound_money(book, fid, quantity_value, quantity_ref)
        reported = {"price": decimal(price_value), "quantity": decimal(quantity_value), "amount": amount}
        unread = {key for key, value in (("price", price), ("quantity", quantity), ("amount", checked_amount))
                  if value is None}
        if unread and _spliced(book, fid, (price_ref, quantity_ref, amount_ref), reported, unread):
            price, quantity, checked_amount = reported.values()
        if checked_amount is None:
            problems.append(Problem(("amount", i), f"收费项 {i}「{raw_name}」金额 {model_amount} 未能自原件回读。"))
        category = "报关" if doc.get("customs_only") is True else fee.get("category")
        currency, currency_evidence, currency_status = _checked_currency(book, fid, fee, doc)
        if currency_status == "待复核":
            problems.append(Problem(("currency", i),
                f"收费项 {i}「{raw_name}」的币种待复核，请补三字母币种代码及原文和位置。"))
        if category not in ("报关", "非报关"):
            problems.append(Problem(("classification", i), f"收费项 {i} 缺少有效的费用归类。"))
        charge = {"raw_name": raw_name, "amount": money_text(amount), "currency": currency}
        if not name["v"]:
            inline_notices.append(notice(
                "重要", NAME_TITLE, "有收费名称没能和原单上的文字对上", [row_ref], item_id=i,
                each=[fee_text(charge) + (read_from(row_ref) if located(book, fid, row_ref) else "")],
                action="请对照原单核对收费名称。"))
        key = read_field(book, fid, fee.get("business_key"))
        candidate_key = fee.get("business_key")
        if candidate_key and not key["v"]:
            problems.append(Problem(("line_key", i), f"收费项 {i} 的独立备注单号无法自所引原格回读。"))
        raw_unit = fee.get("unit")
        original_unit = as_dict(raw_unit)
        reported_unit = raw_unit if isinstance(raw_unit, str) else original_unit.get("v", original_unit.get("value"))
        explicit_unit_ref = original_unit.get("ref")
        if present(explicit_unit_ref):
            unit = read_field(book, fid, raw_unit)
        elif present(reported_unit):
            fallback_ref = amount_ref if present(amount_ref) else row_ref
            if present(fallback_ref) and bound(book, fid, reported_unit, fallback_ref):
                unit = {"v": reported_unit.strip(), "ref": fallback_ref}
            else:
                unit = {"v": None, "ref": None}
        else:
            unit = {"v": None, "ref": None}
        if present(reported_unit) and not unit["v"]:
            unverified_unit_items.append(str(i))
            problems.append(Problem(
                ("unit", i),
                f"收费项 {i}「{raw_name}」的计价单位「{reported_unit}」未能按位置回读，"
                "请补 {\"v\":\"原文\",\"ref\":\"位置\"}；原件确未写明时填 null。",
            ))
        is_tax = fee.get("tax_line") is True
        price_currency = currency_code(fee.get("price_currency"))
        same_currency = bool(currency) and currency_status != "待复核" and (not price_currency or price_currency == currency)
        if not is_tax and same_currency and _suspicious_unit_price(checked_amount, quantity, price):
            if clear_suspicious_prices:
                price, price_ref = None, None
                inline_notices.append(_price_notice(charge, amount_ref, i))
            else:
                problems.append(Problem(
                    ("unit_price", i),
                    f"收费项 {i} 的单价 {money_text(price)} 乘数量 {_quantity_text(quantity)} "
                    f"远小于金额 {money_text(checked_amount)}，请按表头核对单价所在栏。",
                ))
        elif clear_suspicious_prices and i in reviewed_prices and price is None:
            inline_notices.append(_price_notice(charge, amount_ref, i))
        fees.append({"item_id": str(i), "raw_name": raw_name, "row_ref": row_ref, "name_bound": bool(name["v"]),
                     "amount_ref": amount_ref, "amount": money_text(amount), "amount_bound": checked_amount is not None,
                     "currency": currency, "currency_evidence": currency_evidence,
                     "currency_status": currency_status, "category": category,
                     "unit": unit["v"], "unit_ref": unit["ref"], "display_unit": unit["v"],
                     "unit_price": money_text(price) if price is not None else None,
                     "price_ref": price_ref if price is not None else None,
                     "quantity": money_text(quantity) if quantity is not None else None,
                     "quantity_ref": quantity_ref if quantity is not None else None,
                     "business_key": key if key["v"] else None, "business_date": read_date(book, fid, fee.get("business_date")),
                     "tax_line": is_tax, "tax_for": str(fee.get("tax_for") or ""),
                     "account_index": fee.get("account_index")})
    problems.extend(_coverage_problems(book, fid, raw, fees))
    source_totals, total = _source_totals(book, fid, raw, doc, problems)
    sums, confirmed = {}, {}
    for fee in fees:
        currency = fee["currency"]
        if currency:
            amount = Decimal(fee["amount"])
            sums[currency] = sums.get(currency, Decimal(0)) + amount
            if fee["amount_bound"]:
                confirmed[currency] = confirmed.get(currency, Decimal(0)) + amount
    for fee in fees:
        if not fee["amount_bound"]:
            currency = fee["currency"]
            reconciled = fee["name_bound"] and currency in total and sums.get(currency) == total[currency]
            if reconciled and reviewed_amounts:
                amount_key = ("amount", int(fee["item_id"]))
                problems[:] = [p for p in problems if p.key != amount_key or p not in reviewed_amounts]
            inline_notices.append(notice(
                "一般" if reconciled else "重要", AMOUNT_TITLE,
                "有收费金额没能和原单上的数字对上" + ("，但各项相加和原单合计相符" if reconciled else ""),
                [fee["amount_ref"]], item_id=fee["item_id"],
                each=[fee_text(fee) + (read_from(fee["amount_ref"]) if located(book, fid, fee["amount_ref"]) else "")],
                action="请对照原单核对收费金额。"))
    if not fees:
        problems.append(Problem(("coverage",), "未识别到可读金额，请核对原件是否有实际收费。"))
    for currency, value in total.items():
        observed = confirmed.get(currency, Decimal(0))
        listed = sums.get(currency, Decimal(0))
        if listed != value:
            problems.append(Problem(("total", currency),
                                    f"{currency} 原单应付合计 {money_text(value)}，已核金额合计 {money_text(observed)}，"
                                    f"识别收费合计 {money_text(listed)}，差额 {money_text(value - listed)}。"
                                    "请核对是否误取未税额、漏项或重复。"))
    accounts = _accounts(book, fid, raw, doc, fees, source_totals, problems, inline_notices=inline_notices)
    currency_entries = [doc, *map(as_dict, as_list(raw.get("fees"))),
                        *map(as_dict, as_list(raw.get("totals"))), *map(as_dict, as_list(raw.get("accounts")))]
    if not any(_has_currency_claim(entry) for entry in currency_entries):
        inline_notices.append(notice("一般", "原单没有写币种", "所有收费都按人民币算的。"))
    return {"bill_id": fid, "source_name": source.source_name, "sha256": source.sha256,
            "vendor_short": header["vendor"]["v"], **header, "keys": keys, "filename_clues": filename,
            "_number_candidates": list(numbers.values()),
            "business_date": read_date(book, fid, doc.get("business_date")),
            "doc_kind": doc.get("kind"), "full_container": doc.get("full_container") is True,
            "items": fees, "unverified_unit_items": unverified_unit_items,
            "accounts": accounts, "bill_notices": inline_notices,
            "source_totals": source_totals, "totals": {c: money_text(v) for c, v in total.items()},
            "amounts": {c: money_text(v) for c, v in sums.items()}}


def _charge_currency_quote(evidence, code, account_fields, charge_entries):
    ref, quote = evidence["ref"], compact(evidence["v"])
    if not quote or any(field["ref"] == ref for field in account_fields.values()):
        return False
    for entry in charge_entries:
        charge = entry["currency_evidence"]
        if charge["ref"] != ref or not charge["v"] or entry["currency"] != code:
            continue
        charge_quote = compact(charge["v"])
        if quote == charge_quote:
            return True
        # PDF 的账户引文有时抄了整条合计行。相同的金额原位和原文说明它引用的是合计。
        amount = decimal(entry.get("amount"))
        if entry.get("ref") == ref and amount is not None and charge_quote in quote:
            numbers = re.findall(r"[-+]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?", quote)
            if any(decimal(number) == amount for number in numbers):
                return True
    return False


def _join_chinese_labels(labels):
    if len(labels) <= 1:
        return "".join(labels)
    if len(labels) == 2:
        return f"{labels[0]}和{labels[1]}"
    return "、".join(labels[:-1]) + f"和{labels[-1]}"


_ACCOUNT_LABEL = re.compile(
    r"^\s*(?:" + "|".join(r"\s*".join(label) for label in (
        "公司名称", "开户名", "账户名称", "账户名", "户名", "名称", "开户银行", "银行名称", "开户行", "银行账号", "账号", "帐号",
    )) + r")\s*[:：]\s*"
)
_CURRENCY_TAG = r"[（(]\s*(?:RMB|CNY|USD|人民币|美金|美元)\s*[）)]"
_ACCOUNT_CURRENCY = re.compile(rf"^\s*{_CURRENCY_TAG}|{_CURRENCY_TAG}\s*$", re.I)


def _accounts(book, fid, raw, doc, fees, totals, problems, *, inline_notices=None):
    if not isinstance(raw.get("accounts"), list):
        problems.append(Problem(("accounts",), "回答缺少账户清单 accounts。请只补原单中的全部收款账户。"))
        return []
    doc_code, doc_evidence = _currency(book, fid, doc)
    charges = [{"currency": doc_code, "currency_evidence": doc_evidence}, *fees, *totals]
    accounts = []
    for index, a in enumerate(map(as_dict, as_list(raw.get("accounts")))):
        fields = {}
        image_fields = []
        image_refs = []
        for k in ("name", "bank", "number"):
            raw_field = a.get(k)
            field = read_field(book, fid, raw_field)
            if not field["v"]:
                original = as_dict(raw_field)
                val = original.get("v", original.get("value"))
                img_ref = _pdf_page_image_ref(book, fid, original.get("ref")) if present(val) else None
                if img_ref:
                    field = {"v": val.strip(), "ref": img_ref}
                    image_fields.append(k)
                    image_refs.append(img_ref)
                elif present(raw_field) or present(val):
                    problems.append(Problem(("account", index, k),
                                            f"第 {index + 1} 个账户的 {k} 未能按位置回读，请补字段原文与原格。"))
            if field["v"]:
                value = _ACCOUNT_LABEL.sub("", field["v"])
                if k == "number":
                    value = _ACCOUNT_CURRENCY.sub("", value)
                field["v"] = value.strip() or field["v"]
            fields[k] = field
        if not any(x["v"] for x in fields.values()):
            continue
        currency, evidence = _currency(book, fid, a)
        raw_ev = as_dict(a.get("currency_evidence"))
        ev_val = raw_ev.get("v", raw_ev.get("value"))
        ev_img_ref = None if evidence["v"] else (_pdf_page_image_ref(book, fid, raw_ev.get("ref")) if present(ev_val) else None)
        if currency and ev_img_ref:
            evidence = {"v": ev_val.strip(), "ref": ev_img_ref}
            defaults = False
            status = "待复核"
            image_fields.append("currency")
            image_refs.append(ev_img_ref)
        else:
            defaults = not _has_currency_claim(a) or _charge_currency_quote(evidence, currency, fields, charges)
            if defaults:
                currency, evidence, status = "CNY", {"v": None, "ref": None}, "原件未注明"
            elif currency and evidence["v"]:
                status = "已核"
            else:
                status = "待复核"
                problems.append(Problem(("account", index, "currency"),
                                        f"第 {index + 1} 个账户的币种待复核，请补该账户的三字母代码、币种原文及位置。"
                                        "账户未注明时，币种及证据均留空。"))
        account_status = "待复核" if image_fields else "已核"
        if image_fields and inline_notices is not None:
            labels = [ACCOUNT_LABELS[k] for k in ("name", "bank", "number", "currency") if k in image_fields]
            inline_notices.append(notice(
                "重要", "收款账户是按图片读的",
                f"第 {index + 1} 个收款账户只印在原件图片上，{_join_chinese_labels(labels)}是按图片读出的。",
                image_refs, action="请对照原件核对后再付款。",
            ))
        accounts.append({**fields, "index": index + 1, "currency": currency, "currency_evidence": evidence,
                         "currency_ref": evidence["ref"], "currency_status": status,
                         "currency_defaulted": defaults, "private_no_invoice": a.get("private_no_invoice") is True,
                         "account_status": account_status})
    return accounts


def _recognition_repair(previous, problems, source, *, book=None, rejected_new_fees=None):
    """针对原单错误字段更新，保留其他字段以及尚无替换的原答。"""
    if any(problem.key == ("accounts",) for problem in problems):
        text = ("你只补正这份原单的收款账户。请查原件头尾和所有付款说明，逐一列出所有明示账户。"
                "每个账户的 name、bank、number、currency_evidence 一律写成 {\"v\":\"原文\",\"ref\":\"位置\"}；"
                "currency 写三字母大写 ISO 4217 代码，currency_evidence 只用适用于该账户的币种原文和位置。"
                "账户未注明币种时，这两个字段留空。"
                "单据注明私人账户付款不能开票时 private_no_invoice 为 true。"
                "只输出一个 JSON 对象："
                "{\"accounts\":[{\"name\":{\"v\":\"原文\",\"ref\":\"位置\"},\"bank\":{\"v\":\"原文\",\"ref\":\"位置\"},"
                "\"number\":{\"v\":\"原文\",\"ref\":\"位置\"},\"currency\":\"ISO 4217 代码\","
                "\"currency_evidence\":{\"v\":\"原文\",\"ref\":\"位置\"},\"private_no_invoice\":false}]}。"
                "原件确无收款账户时返回空列表。\n【原单】\n" + source.text)

        def merge_accounts(reply):
            return {**previous, "accounts": reply["accounts"]} if isinstance(reply.get("accounts"), list) else previous

        return text, merge_accounts

    book = book if book is not None else FactBook([source])
    fee_fields = {}
    allowed = {"amount": {"amount", "amount_ref"}, "line_key": {"business_key"}, "name": {"name"},
               "currency": {"currency", "currency_evidence"}, "classification": {"category"},
               "unit": {"unit"}, "unit_price": {"price", "price_ref"},
               "cell": {"name", "amount", "amount_ref", "currency", "currency_evidence", "category", "unit", "price",
                        "price_ref", "quantity", "quantity_ref", "business_key", "business_date", "account_index"}}
    for p in problems:
        if p.key[0] in allowed:
            i = int(p.key[-1])
            fee_fields.setdefault(i, set()).update(allowed[p.key[0]])
    source_fees = as_list(previous.get("fees"))
    source_totals = as_list(previous.get("totals"))
    doc = as_dict(previous.get("doc"))
    amount_scope = {p.key[1] for p in problems if p.key[0] in ("payable", "total")}
    for i, fee in enumerate(map(as_dict, source_fees), 1):
        if _checked_currency(book, source.file_id, fee, doc)[0] in amount_scope:
            fee_fields.setdefault(i, set()).update(allowed["amount"])
    source_scope = {p.key[1] for p in problems if p.key[0] == "total_source"}
    currency_scope = {p.key[1] for p in problems if p.key[0] == "total_currency"}
    payable_scope = {i for i, total in enumerate(map(as_dict, source_totals), 1)
                     if _checked_currency(book, source.file_id, total, doc)[0] in amount_scope}
    header_fields = sorted({p.key[1] for p in problems if p.key[0] == "header"})
    reason = {p.key[0] for p in problems}
    unit_price_items = {int(p.key[1]) for p in problems if p.key[0] == "unit_price"}
    scope = [{"target": list(p.key), "error": p.text} for p in problems]
    targeted = [{"item_id": str(i), "fields": sorted(fields),
                 "previous": {k: v for k, v in as_dict(source_fees[i - 1]).items()
                              if k in fields or k in ("name", "amount_ref")
                              or (i in unit_price_items and k in ("quantity", "amount"))}}
                for i, fields in fee_fields.items()]
    uncovered = {}
    for p in problems:
        if p.key[0] == "cell":
            uncovered.setdefault(int(p.key[2]), set()).add(p.key[1])
    fee_update_schema = (
        '{"item_id":"原收费项序号","amount":null,"amount_ref":null,'
        '"name":{"v":"原文","ref":"位置"},"category":null,"currency":null,'
        '"currency_evidence":{"v":"原文","ref":"位置"},'
        '"business_key":{"v":"原文","ref":"位置"}'
        + (',"unit":{"v":"原文","ref":"位置"}' if "unit" in reason else '')
        + (',"price":null,"price_ref":null' if "unit_price" in reason else '')
        + '}'
    )
    schema = ('{"fee_updates":[' + fee_update_schema + '],"unused":[],'
              '"doc":' + json.dumps({k: {"v": "原文", "ref": "原格"} for k in header_fields}, ensure_ascii=False)
              + ',"key_updates":[{"index":0,"v":"原文","ref":"位置","role":"号码角色"}],'
              '"filename_clues":{},"account_updates":[{"index":0,"name":{"v":"原文","ref":"位置"},'
              '"bank":{"v":"原文","ref":"位置"},"number":{"v":"原文","ref":"位置"},'
              '"currency":null,"currency_evidence":{"v":"原文","ref":"位置"}}],'
              '"total_updates":[{"index":1,"payable":true,"currency":"ISO 4217 代码",'
              '"currency_evidence":{"v":"原文","ref":"位置"}}],"new_fees":[]}')
    price_hint = "核对单价时只改 price 和 price_ref，原件确无同币种单价时可将 price 与 price_ref 填 null。" if "unit_price" in reason else ""
    text = ("你补正一份货代原单。只返回包含所列待改字段的 JSON 对象，沿用既有识别合同。未返回的字段保留。"
            "收费行备注里的业务单号须填 business_key，不能当无关字段。"
            "收费项按表中已有 item_id 从 1 起，合计编号也从 1 起。"
            "同币种有多个合计时只标一个应付合计，收费取各行应付的原额，其他金额列写入 unused 并说明。"
            "只补原件确有且遗漏的收费，所引位置必须是该金额的原格。"
            "不把算式、差额、税额推算或说明文字填为新费用或位置。"
            "币种填三字母大写 ISO 4217 代码，并抄币种原文及位置。"
            "账户只用本账户的币种证据，未注明时币种及证据均留空。"
            "PDF 同一行有多个值时按输入引用整行位置，不在令牌末尾加列名。"
            "没有金额的名称续行与上项合并。" + price_hint + "\n【需要更正】\n"
            + json.dumps({"errors": scope, "doc": {k: doc.get(k) for k in header_fields}, "fees": targeted,
                          "totals": [{"index": i, "previous": source_totals[i - 1]}
                                      for i in sorted(source_scope | payable_scope | currency_scope)]}, ensure_ascii=False)
            + "\n【原单】\n" + source.text + "\n【返回字段格式】\n" + schema)

    def merge(reply):
        merged = dict(previous)
        doc = as_dict(previous.get("doc"))
        patched = as_dict(reply.get("doc"))
        merged["doc"] = {**doc, **{k: patched[k] for k in header_fields if k in patched}}
        fees = [dict(as_dict(x)) for x in source_fees]
        labels = {str(index): index for index in fee_fields}
        for patch in map(as_dict, as_list(reply.get("fee_updates"))):
            label = str(patch.get("item_id", ""))
            if label in labels:
                index = labels[label]
                permitted = fee_fields[index]
                if index in uncovered:
                    prior = fees[index - 1]
                    permitted = {k for k in permitted if prior.get(k) in (None, "", {})}
                    permitted |= {k for p in problems
                                  if p.key in (("amount", index), ("classification", index), ("currency", index),
                                               ("name", index), ("line_key", index), ("unit", index),
                                               ("unit_price", index))
                                  for k in allowed[p.key[0]]}
                    if _checked_currency(book, source.file_id, prior, doc)[0] in amount_scope:
                        permitted.update(allowed["amount"])
                updates = {k: patch[k] for k in permitted if k in patch}
                prior = fees[index - 1]
                if updates.keys() & allowed["amount"]:
                    corrected = {**prior, **updates}
                    if bound_money(book, source.file_id, corrected.get("amount"), corrected.get("amount_ref"),
                                   allow_fragment=True) is None:
                        updates = {k: v for k, v in updates.items() if k not in allowed["amount"]}
                if index in unit_price_items and (updates.keys() & allowed["unit_price"]):
                    corrected = {**prior, **updates}
                    new_price_val, new_price_ref = _money_input(corrected.get("price"), corrected.get("price_ref"))
                    if new_price_val is not None and present(str(new_price_val)):
                        if bound_money(book, source.file_id, new_price_val, new_price_ref) is None:
                            updates = {k: v for k, v in updates.items() if k not in allowed["unit_price"]}
                    else:
                        updates = {**updates, "price": None, "price_ref": None}
                prior.update(updates)
        if rejected_new_fees is not None:
            rejected_new_fees.clear()
        if reason & {"total", "payable", "coverage", "new_fee"}:
            for fee in map(as_dict, as_list(reply.get("new_fees"))):
                ref = fee.get("amount_ref")
                if bound_money(book, source.file_id, fee.get("amount"), ref, allow_fragment=True) is not None:
                    fees.append(fee)
                elif rejected_new_fees is not None:
                    rejected_new_fees.append(Problem(("new_fee",),
                        f"补正新增收费金额 {fee.get('amount')} 无法自所引原格回读，未采纳。只补原单中实有金额的收费。"))
        merged["fees"] = fees
        totals = [dict(as_dict(x)) for x in source_totals]
        for patch in map(as_dict, as_list(reply.get("total_updates"))):
            index = patch.get("index")
            if type(index) is not int or not 1 <= index <= len(totals):
                continue
            permitted = {"payable"} if index in payable_scope else set()
            if index in source_scope:
                permitted.update(("amount", "ref"))
            if index in currency_scope:
                permitted.update(("currency", "currency_evidence"))
            totals[index - 1].update({k: patch[k] for k in permitted if k in patch})
        merged["totals"] = totals
        for field, patch_field, kind in (("keys", "key_updates", "key"), ("accounts", "account_updates", "account")):
            base = [dict(as_dict(x)) for x in as_list(previous.get(field))]
            for patch in map(as_dict, as_list(reply.get(patch_field))):
                index = patch.get("index")
                if type(index) is not int or not 0 <= index < len(base):
                    continue
                requested = {p.key[2] for p in problems if p.key[:2] == (kind, index) and len(p.key) > 2}
                if kind == "key" and any(p.key == ("key", index) for p in problems):
                    requested = {"v", "value", "ref", "role"}
                if kind == "account" and "currency" in requested:
                    requested.add("currency_evidence")
                base[index].update({k: patch[k] for k in requested if k in patch})
            merged[field] = base
        old_names = dict(as_dict(previous.get("filename_clues")))
        for p in problems:
            if p.key[0] == "filename":
                role = p.key[1]
                updates = as_list(as_dict(reply.get("filename_clues")).get(role))
                if updates:
                    old = [v for v in as_list(old_names.get(role)) if v != p.key[2]]
                    old_names[role] = old + [v for v in updates if v not in old]
        merged["filename_clues"] = old_names
        if reason & {"cell", "total", "payable", "coverage"}:
            merged["unused"] = as_list(previous.get("unused")) + as_list(reply.get("unused"))
        return merged

    return text, merge


def _price_notice(charge, amount_ref, item_id):
    return notice("一般", "单价和金额对不上", "金额明显大于单价乘数量，单价留空了", [amount_ref], item_id=item_id,
                  each=[fee_text(charge)], action="请对照原单核对单价。")


def _reported(entry):
    """模型读到的原文，不论是否核对得上。"""
    entry = entry.get("v", entry.get("value")) if isinstance(entry, dict) else entry
    return str(entry).strip() if entry not in (None, "") else ""


def _citing(entry, ref):
    """一条回答里引用该位置的各栏：（栏名，读到的内容）。"""
    for key, value in entry.items():
        if key.endswith("_ref") and value == ref:
            yield key[:-4], _reported(entry.get(key[:-4]))
        elif isinstance(value, dict) and value.get("ref") == ref:
            yield key, _reported(value)


def _unplaced(book, fid, raw, result, ref):
    """位置写得不对的内容，逐项写成经办人能找的说法。已另有重要提示的收费名称和金额不重复写。"""
    told = {(n["title"], n.get("item_id")) for n in result["bill_notices"] if n["level"] == "重要"}
    found = []
    for key, value in _citing(as_dict(raw.get("doc")), ref):
        found.append(f"{HEADER_LABELS.get(key, '币种')}「{value}」")
    for entry in map(as_dict, as_list(raw.get("keys"))):
        if entry.get("ref") == ref:
            found.append(f"单号「{_reported(entry)}」")
    for i, fee in enumerate(map(as_dict, as_list(raw.get("fees"))), 1):
        for key, value in _citing(fee, ref):
            title = {"name": NAME_TITLE, "amount": AMOUNT_TITLE}.get(key)
            found.append("" if (title, str(i)) in told else
                         f"收费「{_reported(fee.get('name'))}」的{FEE_LABELS.get(key, '内容')}「{value}」")
    for entry in map(as_dict, as_list(raw.get("totals"))):
        if entry.get("ref") == ref or any(_citing(entry, ref)):
            found.append(f"合计「{_reported(entry.get('amount'))}」")
    for i, account in enumerate(map(as_dict, as_list(raw.get("accounts"))), 1):
        for key, value in _citing(account, ref):
            found.append(f"第 {i} 个收款账户的{ACCOUNT_LABELS.get(key, '币种')}「{value}」")
    return found


def _unused_at(raw, ref):
    """说明“没有用到”时引用了该位置的条目。"""
    return [entry for entry in as_list(raw.get("unused"))
            if ref in ([entry] if isinstance(entry, str) else [*_bill_refs(entry)])]


def _recognition_notices(book, fid, raw, result, error):
    """补正后仍核对不上的内容，按业务字段提示经办人；给模型的补问说明仍用 Problem.text。"""
    kind, *parts = error.key
    items = {item["item_id"]: item for item in result["items"]}
    raw_fees = list(map(as_dict, as_list(raw.get("fees"))))
    item = items.get(str(parts[-1])) if kind in ("classification", "currency", "line_key", "cell") else None
    charge = fee_text(item) if item else ""

    def important(title, text, action, each=(), refs=(), item_id=None):
        return [notice("重要", title, text, refs, action=action, each=each, item_id=item_id)]

    def unplaced(each):
        return important("有内容对不上原单", "有内容没能在原单上找到对应位置", "请对照原单核对。", each) if each else []

    def source(entry):
        ref = as_dict(entry).get("ref")
        return read_from(ref) if located(book, fid, ref) else ""

    if kind == "invalid_ref":
        ref = parts[0]
        found, unused = _unplaced(book, fid, raw, result, ref), _unused_at(raw, ref)
        notices = unplaced([text for text in found if text] if found or unused else ["有一处内容没有写明出处"])
        if unused:
            # 真实见过：位置后面又加了说明，如“第1页!11 客户代码”。去掉说明后位置存在的，只记在处理记录里。
            place = re.match(r"[^!]+!.+![A-Z]{0,3}\d+(?:[:-][A-Z]{0,3}\d+)?", ref)
            if place and located(book, fid, place[0]):
                result.setdefault("unused_notes", []).extend({"ref": ref, "entry": entry} for entry in unused)
            else:
                notices += important("原单有内容没有归类", "有一处内容没有归到任何收费，在原单上也找不到它的位置。",
                                     "请对照原单，看有没有漏掉的收费。")
        return notices
    if kind == "header":
        entry = as_dict(raw.get("doc")).get(parts[0])
        return unplaced([f"{HEADER_LABELS[parts[0]]}「{_reported(entry)}」{source(entry)}"])
    if kind == "key":
        entry = as_list(raw.get("keys"))[parts[0]]
        return unplaced([f"单号「{_reported(entry)}」{source(entry)}"])
    if kind == "line_key":
        entry = raw_fees[parts[0] - 1].get("business_key")
        return unplaced([f"收费{charge}备注的单号「{_reported(entry)}」{source(entry)}"])
    if kind == "filename":
        return important("文件名里的单号没核对上", "读到的单号和文件名写的不一样，没有采用",
                         "请核对文件名写的单号。", [f"「{parts[1]}」"])
    if kind == "account":
        entry = as_dict(as_list(raw.get("accounts"))[parts[0]]).get(parts[1])
        return important("收款账户对不上原单", "收款账户有内容没能和原单上的文字对上", "请对照原单核对收款账户后再付款。",
                         [f"第 {parts[0] + 1} 个收款账户的{ACCOUNT_LABELS[parts[1]]}「{_reported(entry)}」{source(entry)}"])
    if kind == "total":
        currency = parts[0]
        total, listed = (Decimal(result[key].get(currency, "0")) for key in ("totals", "amounts"))
        return important("各项收费和原单合计对不上",
                         f"各项收费相加是 {money(money_text(listed), currency)}，原单合计是 {money(money_text(total), currency)}，"
                         f"相差 {money(money_text(abs(total - listed)), currency)}。",
                         "请核对原单有没有漏算、多算，或取了未税金额。")
    if kind == "payable":
        found = "、".join(money(t["amount"], t["currency"]) for t in result["source_totals"] if t["currency"] == parts[0])
        return important("应付合计没有确定", f"原单写了几个合计（{found}），分不清哪个是应付的。", "请核对原单的合计栏。")
    if kind in ("total_source", "total_currency"):
        entry = as_dict(as_list(raw.get("totals"))[parts[0] - 1])
        what = "金额" if kind == "total_source" else "币种"
        value = _reported(entry.get("amount" if kind == "total_source" else "currency"))
        return important("合计栏没核对上", "原单合计没能和原单上的内容对上", "请核对原单的合计栏。",
                         [f"合计的{what}「{value}」{source(entry)}"])
    if kind == "amount":
        fee = raw_fees[parts[0] - 1]
        return important("有收费金额读不出来", "有收费金额读不成数字，没有算进请款", "请对照原单核对这项收费。",
                         [f"「{_reported(fee.get('name'))}」金额读到「{_reported(fee.get('amount'))}」"])
    if kind == "currency":
        return important("收费的币种没核对上", "有收费的币种没能和原单上的文字对上", "请核对原单写的币种。",
                         [charge], item_id=parts[0])
    if kind == "classification":
        return important("分不清是不是报关费", "没能确定这些收费算报关还是非报关", "请核对费用名称。", [charge], item_id=parts[0])
    if kind == "cell":
        return important("收费行里有内容没用上", "收费行里有内容没有归到任何一栏", "请对照原单，核对是否影响这笔费用。",
                         [f"「{value_text(book.value(parts[0]))}」{read_from(parts[0])}"], [parts[0]], parts[1])
    if kind == "new_fee":
        return important("可能漏了收费", "补取的收费没能和原单上的数字对上，没有算进请款。", "请核对原单的费用明细。")
    if kind == "coverage":
        return important("没有读到收费金额", "原单上的收费都没有取到。", "请核对原单是否完整、有没有实际收费。")
    if kind == "accounts":
        return important("没有读到收款账户", "原单上的收款资料没有取到，请款单上留空了。", "请核对原单有没有写收款账户。")
    return important("有内容没核对上", "有部分内容没能和原单核对。", "请检查文件是否完整。")


def _complete_bill(reply):
    """人类规格 §1：空列表不等于缺段；有收费时至少要读到一个金额。"""
    if not all(isinstance(reply.get(key), dict) for key in ("doc", "filename_clues")):
        return False
    if not all(isinstance(reply.get(key), list) for key in ("keys", "fees", "totals", "accounts", "unused")):
        return False
    return not reply["fees"] or any(
        decimal(_money_input(as_dict(fee).get("amount"), None)[0]) is not None for fee in reply["fees"]
    )


def recognize_bill(service, book: FactBook, fid: str, *, records=None):
    file = book.file(fid)
    images = tuple(AIImageMaterial(file.source_name, file.sha256, p.media_type, p.binary,
                                   p.worksheet_name, p.page_number or p.index + 1)
                   for p in file.images if p.binary is not None)

    rejected_new_fees = []
    reviewed_amounts = []
    reviewed_prices = set()

    def check(raw):
        errors = list(rejected_new_fees)
        _record(book, fid, raw, errors, reviewed_amounts=reviewed_amounts)
        missing = [error for error in errors if error.key == ("accounts",)]
        return missing or errors

    def repair(raw, problems):
        if all(error.key != ("accounts",) for error in problems):
            reviewed_amounts.extend(error for error in problems if error.key[0] == "amount")
            reviewed_prices.update(error.key[1] for error in problems if error.key[0] == "unit_price")
        return _recognition_repair(raw, problems, file, book=book, rejected_new_fees=rejected_new_fees)

    answer, errors = ask_with_reask(service, load_prompt("03_bill_recognition.txt") + "\n\n【原单】\n" + file.text,
                                    check, stage="原单识别", unit=fid, timeout=360, records=records, images=images,
                                    repair=repair, complete=_complete_bill, max_attempts=1 + MAX_REASKS)
    result = _record(book, fid, answer, [], clear_suspicious_prices=True, reviewed_prices=reviewed_prices)
    for e in errors:
        if e.key[0] == "amount" and any(f["item_id"] == str(e.key[1]) for f in result["items"]):
            continue
        if e.key[0] in ("unit_price", "unit"):
            continue
        if e.key[0] == "header" and len(e.key) > 1 and e.key[1] in ("bill_date", "business_date", "route"):
            continue
        result["bill_notices"].extend(_recognition_notices(book, fid, answer, result, e))
    if result["doc_kind"] in ("形式发票", "非最终账单"):
        result["bill_notices"].append(notice(
            "一般", "可能不是最终账单", "像是形式发票，或者还没有定稿。", action="请核实是不是本次的最终账单。"))
    return result
