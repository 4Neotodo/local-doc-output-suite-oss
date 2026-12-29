"""账单识别（basis_rule_spec §4.1）、程序校验 1（§4.3）与出错字段重问。

每个输入文件一次调用（prompt 03）。模型只给位置，程序按位置回读取值、做行与整单算术、
检查数据区完整性；不通过的条目连同错误信息退回同一调用，最多 2 次（AGENTS §14）。
仍不通过时按 §4.3 处理：字段留空并在该行写明，原金额和原小计保留，不替模型下语义结论。

本模块还放三类调用共用的小工具：取值转文本、金额格式、JSON 解析、带重问的调用。
"""
from __future__ import annotations

import json
import re
import time
from dataclasses import dataclass, field
from datetime import date, datetime, time as dtime
from decimal import Decimal
from pathlib import Path
from typing import Callable

from local_doc_output.ai_structuring import AITextRequest
from local_doc_output.source_materials import AIImageMaterial

from .facts import FactBook, FactFile, parse_ref
from .notices import make, rows_text

PROMPT_DIR = Path(__file__).with_name("prompts")
PROMPT_FILE = "03_账单识别prompt.txt"
# basis_rule_spec §6 初值 300 秒；实测 4 行账单默认模型推理 2 万 token、用时 218 秒，接近上限，调到 600 秒。
ATTEMPT_TIMEOUT_SECONDS = 600
MAX_REASKS = 2
MONTHLY = "月结账单"
FEE_COLUMNS = ("拖车费", "过磅费", "报关费", "打单／约柜费", "杂费", "其他费用")
FIELD_KEYS = ("invoice", "order", "container", "container_type", "carrier", "load_address", "port",
              "load_date", "goods", "weight", "weight_unit", "invoice_note", "declaration")
_ROW_NUMBER = re.compile(r"^[1-9][0-9]*$")
_CELL = re.compile(r"^([A-Z]{1,3})([1-9][0-9]*)(:[A-Z]{1,3}[1-9][0-9]*)?$")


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


# 币种写法统一为三字母代码，避免同一币种按写法被拆成两组合计（只改写法，不推断币种）。
_CURRENCY_CODES = {"人民币": "CNY", "RMB": "CNY", "￥": "CNY", "¥": "CNY", "美元": "USD", "美金": "USD", "US$": "USD",
                   "港币": "HKD", "港元": "HKD"}


def currency_code(text: object) -> str | None:
    if not present(text):
        return None
    value = text.strip()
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
    attempt: int  # 0 为首次，1、2 为重问
    elapsed_ms: int
    input_tokens: int | None
    output_tokens: int | None
    model: str | None
    problems_after: int


@dataclass
class Problem:
    """一条退回模型的出错条目。key 用于识别同一问题，text 是给模型看的说明。"""

    key: tuple
    text: str


def ask_with_reask(service, prompt: str, check: Callable[[dict], list[Problem]], *, stage: str, unit: str,
                   timeout: float, images: tuple = (), records: list[CallRecord] | None = None,
                   max_reasks: int = MAX_REASKS, initial_effort: str | None = "low") -> tuple[dict, list[Problem]]:
    """调用一次；校验不通过时把出错条目连同上次输出退回，最多 max_reasks 次。返回最后的输出与剩余问题。"""
    answer: dict | None = None
    problems: list[Problem] = []
    for attempt in range(max_reasks + 1):
        if attempt == 0:
            text = prompt
        else:
            listing = "\n".join(f"{number}. {item.text}" for number, item in enumerate(problems, start=1))
            text = (f"{prompt}\n\n【你上次的输出】\n{json.dumps(answer, ensure_ascii=False)}\n\n"
                    f"【需要更正】\n{listing}")
        started = time.monotonic()
        # 初问使用调用阶段指定的推理设置；重问一律沿用应用配置。
        effort = initial_effort if attempt == 0 else None
        response = service.generate_text(AITextRequest(
            text, images=images, attempt_timeout_seconds=timeout, reasoning_effort=effort))
        elapsed = round((time.monotonic() - started) * 1000)
        answer = parse_json_object(response.content)
        problems = check(answer)
        if records is not None:
            usage = response.usage
            records.append(CallRecord(stage, unit, attempt, elapsed,
                                      getattr(usage, "input_tokens", None), getattr(usage, "output_tokens", None),
                                      response.model, len(problems)))
        if not problems:
            break
    return answer, problems


# ---------------------------------------------------------------- 账单识别

def build_prompt(fact_file: FactFile) -> str:
    return f"{load_prompt(PROMPT_FILE)}\n\n【文件】\n{fact_file.text}"


def request_images(fact_file: FactFile) -> tuple:
    return tuple(AIImageMaterial(fact_file.source_name, fact_file.sha256, part.media_type, part.binary,
                                 part.worksheet_name, part.page_number or part.index + 1)
                 for part in fact_file.images if part.binary is not None)


def _row_key(ref: str) -> tuple[str, str, int] | None:
    """位置所在的（文件、工作表、行号）；单元格、区域、整行、批注都可。"""
    try:
        parsed = parse_ref(ref)
    except ValueError:
        return None
    if _ROW_NUMBER.match(parsed.position):
        return parsed.file_id, parsed.area, int(parsed.position)
    match = _CELL.match(parsed.position)
    return (parsed.file_id, parsed.area, int(match[2])) if match else None


def _bill_refs(answer: dict) -> list[tuple[str, str, bool]]:
    """答案中全部位置引用：（说明、位置、是否须为数值）。"""
    doc = as_dict(answer.get("doc"))
    vendor = as_dict(doc.get("vendor"))
    found: list[tuple[str, str, bool]] = []

    def add(label: str, ref: object, numeric: bool = False) -> None:
        if present(ref):
            found.append((label, ref.strip(), numeric))

    add("doc.vendor.full_ref", vendor.get("full_ref"))
    add("doc.vendor.short_ref", vendor.get("short_ref"))
    add("doc.to_ref", doc.get("to_ref"))
    add("doc.period_ref", doc.get("period_ref"))
    add("doc.currency.ref", as_dict(doc.get("currency")).get("ref"))
    add("doc.total_ref", doc.get("total_ref"), True)
    for index, note in enumerate(as_list(doc.get("notes"))):
        add(f"doc.notes[{index}].ref", as_dict(note).get("ref"))
    for index, account in enumerate(as_list(doc.get("accounts"))):
        account = as_dict(account)
        for key in ("name_ref", "bank_ref", "no_ref", "covers_ref", "private_ref"):
            add(f"doc.accounts[{index}].{key}", account.get(key))
    for row in as_list(answer.get("rows")):
        row = as_dict(row)
        rid = row.get("id")
        add(f"{rid}.row", row.get("row"))
        for key, ref in as_dict(row.get("fields")).items():
            add(f"{rid}.fields.{key}", ref)
        for fee in as_list(row.get("fees")):
            fee = as_dict(fee)
            add(f"{fee.get('id')}.amount_ref", fee.get("amount_ref"), True)
            add(f"{fee.get('id')}.currency.ref", as_dict(fee.get("currency")).get("ref"))
        for index, instruction in enumerate(as_list(row.get("instructions"))):
            add(f"{rid}.instructions[{index}]", as_dict(instruction).get("ref"))
        add(f"{rid}.subtotal_ref", row.get("subtotal_ref"), True)
        for index, extra in enumerate(as_list(row.get("extra"))):
            add(f"{rid}.extra[{index}]", as_dict(extra).get("ref"))
        for index, ref in enumerate(as_list(row.get("remarks"))):
            add(f"{rid}.remarks[{index}]", ref)
    for index, item in enumerate(as_list(answer.get("shared"))):
        add(f"shared[{index}].basis_ref", as_dict(item).get("basis_ref"))
    for index, item in enumerate(as_list(answer.get("included"))):
        add(f"included[{index}].basis_ref", as_dict(item).get("basis_ref"))
    for index, item in enumerate(as_list(answer.get("unused"))):
        for ref in as_list(as_dict(item).get("refs")):
            add(f"unused[{index}]", ref)
    return found


def _ref_ok(book: FactBook, file_id: str, ref: str, numeric: bool) -> bool:
    try:
        if parse_ref(ref).file_id != file_id:
            return False
    except ValueError:
        return False
    return book.number(ref) is not None if numeric else book.exists(ref)


def _fee_amount(book: FactBook, file_id: str, fee: dict) -> Decimal | None:
    ref = fee.get("amount_ref")
    return book.number(ref) if present(ref) and _ref_ok(book, file_id, ref, True) else None


_MONEY_TOKEN = re.compile(r"(?<![\d.,])[-+−]?(?:\d{1,3}(?:[,，]\d{3})+|\d+)(?:\.\d+)?(?![\d.])")


def _instruction_ref_ok(book: FactBook, file_id: str, row_ref: str, ref: str) -> bool:
    """后附指示需属于该业务行。账单上的纵向合并格按其实际覆盖行绑定。"""
    if not _ref_ok(book, file_id, row_ref, False) or not _ref_ok(book, file_id, ref, False):
        return False
    row, source = parse_ref(row_ref), parse_ref(ref)
    fact = book.fact(ref)
    if row.area != source.area or fact is None:
        return False
    if book.file(file_id).kind == "workbook":
        key = _row_key(row_ref)
        origin = _row_key(ref)
        if not key or not origin:
            return False
        if key == origin:
            return True
        anchor = book.fact(ref.removesuffix("#批注"))
        if not anchor or not anchor.merged_range:
            return False
        last = _row_key(f"{file_id}!{row.area}!{anchor.merged_range.split(':')[-1]}")
        return last is not None and origin[2] <= key[2] <= last[2]
    # Word 表格每格单独定位；PDF 行、Word 段落本身就是来源文本块。
    word_row = re.fullmatch(r"R(\d+)C\d+", row.position)
    word_cell = re.fullmatch(r"R(\d+)C\d+", source.position)
    return word_cell[1] == word_row[1] if word_row and word_cell else row.position == source.position


def _instruction_amount(book: FactBook, file_id: str, row_ref: str, instruction: dict) -> Decimal | None:
    """只接受该原格中同时指出归属和单一金额的原文片段。按完整数值核对，不能截断数字。"""
    ref = instruction.get("ref")
    quote = instruction.get("quote")
    if not present(ref) or not present(quote) or not _instruction_ref_ok(book, file_id, row_ref, ref):
        return None
    source = value_text(book.value(ref)) or ""
    start = source.find(quote)
    if start < 0:
        return None
    try:
        amount = Decimal(str(instruction["amount"]).replace(",", "").replace("，", ""))
    except (ArithmeticError, ValueError):
        return None
    party = instruction.get("party_text") or instruction.get("payer")
    if party and (not present(party) or party not in quote):
        return None
    # 抬头文字本身可能含数字。只比较该短句的金额，引用多家金额的整段须缩小到本项。
    party_start = start + quote.index(party) if party else start
    tokens = [match.group().replace(",", "").replace("，", "").replace("−", "-")
              for match in _MONEY_TOKEN.finditer(source)
              if start <= match.start() and match.end() <= start + len(quote)
              and not (party and party_start <= match.start() and match.end() <= party_start + len(party))]
    return amount if amount.is_finite() and len(tokens) == 1 and Decimal(tokens[0]) == amount else None


def check_bill(book: FactBook, file_id: str, answer: dict) -> list[Problem]:
    """程序校验 1（basis_rule_spec §4.3）。只对判为月结账单的文件做；其他文件交出货关联判定。"""
    doc = as_dict(answer.get("doc"))
    if doc.get("role") != MONTHLY:
        return []
    rows = [as_dict(row) for row in as_list(answer.get("rows"))]
    problems: list[Problem] = []
    if not rows:
        return [Problem(("no-rows",), "这份单据判为月结账单，但没有列出任何业务行（rows 为空）。")]

    # ① 取值绑定：位置存在；金额位置回读得到数值
    for label, ref, numeric in _bill_refs(answer):
        if not _ref_ok(book, file_id, ref, numeric):
            reason = "回读不到数值" if numeric and book.exists(ref) else "不存在或为空"
            problems.append(Problem(("ref", label, ref), f"{label} 的位置 {ref} {reason}。"))

    for index, account in enumerate(map(as_dict, as_list(doc.get("accounts")))):
        if account.get("private") is True and not present(account.get("private_ref")):
            problems.append(Problem(("private", index), f"accounts[{index}] 标了私账，请给出私账标题位置 private_ref。"))

    # 编号互相引用须成立（shared、included 指向的费用和行）
    row_ids = [row.get("id") for row in rows]
    fee_ids = [as_dict(fee).get("id") for row in rows for fee in as_list(row.get("fees"))]
    for kind, ids in (("行", row_ids), ("费用", fee_ids)):
        duplicated = sorted({str(item) for item in ids if ids.count(item) > 1 or not present(item)})
        if duplicated:
            problems.append(Problem(("ids", kind), f"{kind}编号缺失或重复：{'、'.join(duplicated)}。"))
    for index, item in enumerate(as_list(answer.get("shared"))):
        item = as_dict(item)
        missing = [x for x in [item.get("fee"), *as_list(item.get("rows"))] if x not in fee_ids and x not in row_ids]
        if missing:
            problems.append(Problem(("shared", index), f"shared[{index}] 引用了不存在的编号：{'、'.join(map(str, missing))}。"))
    for index, item in enumerate(as_list(answer.get("included"))):
        if as_dict(item).get("in_fee") not in fee_ids:
            problems.append(Problem(("included", index), f"included[{index}] 的 in_fee 不是已列出的费用编号。"))

    # ② 行内各费用之和 = 账单小计；各行小计之和 = 整单合计
    sums: dict[str, Decimal] = {}
    for row in rows:
        rid = row.get("id")
        for index, instruction in enumerate(as_list(row.get("instructions"))):
            instruction = as_dict(instruction)
            has_amount = instruction.get("amount") not in (None, "")
            if has_amount and _instruction_amount(book, file_id, row.get("row"), instruction) is None:
                problems.append(Problem(("instruction-amount", rid, index),
                                        f"{rid}.instructions[{index}] 后附金额出处无法核对；请给出原格和只含该方金额的原文片段。"))
            elif not has_amount and not _instruction_ref_ok(book, file_id, row.get("row"), instruction.get("ref")):
                problems.append(Problem(("instruction-ref", rid, index), f"{rid}.instructions[{index}] 请引用本业务行的后附指示原格。"))
        amounts = [_fee_amount(book, file_id, as_dict(fee)) for fee in as_list(row.get("fees"))]
        total = sum((amount for amount in amounts if amount is not None), Decimal(0))
        subtotal_ref = row.get("subtotal_ref")
        subtotal = book.number(subtotal_ref) if present(subtotal_ref) and _ref_ok(book, file_id, subtotal_ref, True) else None
        sums[rid] = subtotal if subtotal is not None else total
        if subtotal is not None and None not in amounts and total != subtotal:
            problems.append(Problem(("row-sum", rid, str(total), str(subtotal)),
                                    f"{rid} 各费用之和 {total} 与小计 {subtotal_ref} 的值 {subtotal} 不符（差 {subtotal - total}）。"
                                    "共用费只在承载行列一次，批注里的内含构成不另列一笔。"))
    total_ref = doc.get("total_ref")
    if present(total_ref) and _ref_ok(book, file_id, total_ref, True):
        stated = book.number(total_ref)
        computed = sum(sums.values(), Decimal(0))
        if computed != stated:
            problems.append(Problem(("total", str(computed), str(stated)),
                                    f"各业务行小计之和 {computed} 与整单合计 {total_ref} 的值 {stated} 不符（差 {stated - computed}）。"
                                    "请检查是否漏读业务行，或把合计行、小计行当成了业务行。"))

    # ③ 完整性：数据区每个非空行有归属；业务行内每个非空单元格（含批注）被引用或说明无关
    problems.extend(_coverage_problems(book, file_id, answer, rows))
    return problems


def _coverage_problems(book: FactBook, file_id: str, answer: dict, rows: list[dict]) -> list[Problem]:
    fact_file = book.file(file_id)
    if fact_file.kind != "workbook":
        return []
    referenced: set[str] = set()
    for _label, ref, _numeric in _bill_refs(answer):
        referenced.update(book.covered(ref))
    business: dict[tuple[str, str, int], str] = {}
    for row in rows:
        key = _row_key(row.get("row")) if present(row.get("row")) else None
        if key is not None and key[0] == file_id:
            business[key] = row.get("id")
    first_row = {}
    for _file, sheet, number in business:
        first_row[sheet] = min(number, first_row.get(sheet, number))
    problems: list[Problem] = []
    for ref, fact in fact_file.facts.items():
        key = _row_key(ref)
        if key is None:
            continue
        if key in business and ref not in referenced:
            problems.append(Problem(("cell", ref), f"业务行 {business[key]} 的 {ref}（{_short(fact.value)}）既未被字段、费用、"
                                                   "extra、remarks、included 引用，也不在 unused 中。"))
    for row_ref in fact_file.rows():
        key = _row_key(row_ref)
        if key in business or key[2] < first_row.get(key[1], 0):
            continue
        cells = book.covered(row_ref)
        comments = [ref for ref in fact_file.facts if ref.endswith("#批注") and _row_key(ref) == key]
        if not any(cell in referenced for cell in (*cells, *comments)):
            sample = "；".join(f"{cell} {_short(book.value(cell))}" for cell in cells[:3])
            problems.append(Problem(("row", row_ref), f"数据区第 {key[2]} 行（{row_ref}：{sample}）既不是业务行，"
                                                      "也没有出现在任何位置引用或 unused 中。"))
    return problems


def _short(value: object) -> str:
    text = json.dumps(value_text(value), ensure_ascii=False)
    return text if len(text) <= 40 else text[:39] + "…\""


@dataclass
class BillRecognition:
    """一个输入文件的识别结果（经校验 1 和重问之后）。"""

    file_id: str
    source_name: str
    role: str
    answer: dict
    problems: list[Problem]
    bill: dict | None = None
    rows: list[dict] = field(default_factory=list)
    shared_fees: list[dict] = field(default_factory=list)
    row_notes: dict[str, list[str]] = field(default_factory=dict)
    notices: list[dict] = field(default_factory=list)
    unrecognized: bool = False


def recognize_file(service, book: FactBook, file_id: str, *, records: list[CallRecord] | None = None) -> BillRecognition:
    fact_file = book.file(file_id)
    answer, problems = ask_with_reask(service, build_prompt(fact_file), lambda value: check_bill(book, file_id, value),
                                      stage="账单识别", unit=file_id, timeout=ATTEMPT_TIMEOUT_SECONDS,
                                      images=request_images(fact_file), records=records)
    return build_bill(book, file_id, answer, problems)


def replay_file(book: FactBook, file_id: str, answer: dict) -> BillRecognition:
    """零调用：用留存回答走同一校验和组装。"""
    return build_bill(book, file_id, answer, check_bill(book, file_id, answer))


def _sourced(book: FactBook, ref: object) -> dict:
    if not present(ref) or not book.exists(ref):
        return {"v": None, "ref": None}
    return {"v": value_text(book.value(ref)), "ref": ref}


def _text(book: FactBook, ref: str) -> str:
    fact = book.fact(ref)
    text = value_text(book.value(ref)) if fact is not None else "；".join(
        value_text(book.value(cell)) or "" for cell in book.covered(ref))
    if fact is not None and fact.merged_range:
        text = f"{text}（合并 {fact.merged_range}）"
    return text or ""


def _no_tax(book, fee, first_business_row):
    """§5.4 仅认栏名末尾的标记；同列在本表的业务区上方查找。"""
    suffix = r"[/／]\s*[nN]\s*$"
    if re.search(suffix, fee["item"]):
        return True
    if not fee["amount_ref"] or not first_business_row:
        return False
    ref = parse_ref(fee["amount_ref"])
    cell = _CELL.match(ref.position)
    return bool(cell and any(re.search(suffix, str(book.value(f"{ref.file_id}!{ref.area}!{cell[1]}{i}") or ""))
                             for i in range(1, first_business_row)))


def _normalize_weight(fields):
    unit = fields.get("weight_unit", {})
    weight = fields.get("weight", {})
    units = {}
    for source in (unit, weight):
        for token in re.findall(r"千克|公斤|(?<![a-z])kg(?![a-z])|吨", source.get("v") or "", re.I):
            units.setdefault("吨" if token == "吨" else "千克", source["ref"])
    if len(units) == 1:
        name, ref = next(iter(units.items()))
        fields["weight_unit"] = {"v": name, "ref": ref}
    elif units:
        fields["weight_unit"] = {"v": None, "ref": unit.get("ref") or weight.get("ref")}


def build_bill(book: FactBook, file_id: str, answer: dict, problems: list[Problem]) -> BillRecognition:
    """把识别输出组装成候选数据片段（bills[]、rows[] 的识别部分、shared_fees[]）。

    剩余问题按 basis_rule_spec §4.3 落地：出处无法核对的字段留空、该行写明；行合计不符保留原金额并写明差额；
    整单合计不符给重要提示并写在该单首行；未覆盖的数据行给重要提示。"""
    fact_file = book.file(file_id)
    doc = as_dict(answer.get("doc"))
    role = doc.get("role") if doc.get("role") in (MONTHLY, "单次请款", "其他") else "其他"
    result = BillRecognition(file_id, fact_file.source_name, role, answer, problems)
    if role != MONTHLY:
        return result
    rows_in = [as_dict(row) for row in as_list(answer.get("rows"))]
    if not rows_in:
        result.unrecognized = True
        result.notices.append(make("重要", "有文件没有处理", f"《{fact_file.source_name}》里没有识别出费用行，没有处理。",
                                   action="请打开核对；确实是月结账单的，再重新执行一次。"))
        return result
    bad = {item.key[2] for item in problems if item.key[0] == "ref"}

    def good(ref: object, numeric: bool = False) -> bool:
        return present(ref) and ref not in bad and _ref_ok(book, file_id, ref, numeric)

    currency = as_dict(doc.get("currency"))
    bill_currency = {"v": currency_code(currency.get("v")),
                     "ref": currency.get("ref") if good(currency.get("ref")) else None}
    if bill_currency["v"] is None:
        # 账单完全没写币种（prompt 03 第 3 条：写了就照填，没写才留空）：按人民币处理，汇总时给一般提示
        # [U，2026-11-19 裁决]；写了其他币种的按原币种，不换汇
        bill_currency = {"v": "CNY", "ref": None, "assumed": True}
    vendor =as_dict(doc.get("vendor"))
    first_id = f"{file_id}.{rows_in[0].get('id')}"
    notes = result.row_notes
    accounts, indices, numbers = [], {}, {}
    for index, account in enumerate(map(as_dict, as_list(doc.get("accounts")))):
        entry = {"index": len(accounts), "payee": account.get("payee") or None,
                 "kind": account.get("kind") if account.get("kind") in ("拖车", "报关") else None}
        for key, target in (("name", "name"), ("bank", "bank"), ("no", "number"), ("covers", "covers")):
            ref = account.get(key + "_ref")
            field = _sourced(book, ref) if good(ref) else {"v": None, "ref": None}
            text = account.get(key)
            if key == "covers":
                if ref and ref == doc.get("total_ref"):
                    field = {"v": None, "ref": None}
                elif not ref and present(text):
                    field["v"] = text
            elif present(text) and text in (field["v"] or ""):
                field["v"] = text
            entry[target] = field
        if account.get("private") is True and good(account.get("private_ref")):
            entry["private"] = True
        digits = re.sub(r"\D", "", entry["number"]["v"] or "")
        if digits and digits in numbers:
            indices[index] = numbers[digits]
            if entry.get("private"):
                accounts[indices[index]]["private"] = True
            continue
        indices[index] = len(accounts)
        if digits:
            numbers[digits] = len(accounts)
        accounts.append(entry)
    for label, ref, _numeric in _bill_refs(answer):
        if label.startswith("doc.") and ref in bad:
            notes.setdefault(first_id, []).append(f"整单信息 {label} 出处无法核对（{ref}）")

    included: dict[str, list[dict]] = {}
    for item in as_list(answer.get("included")):
        item = as_dict(item)
        if good(item.get("basis_ref")):
            included.setdefault(item.get("in_fee"), []).append(
                {"parts": str(item.get("parts") or ""), "basis_ref": item["basis_ref"], "basis_text": _text(book, item["basis_ref"])})
    shared_of: dict[str, str] = {}
    for number, item in enumerate(as_list(answer.get("shared")), start=1):
        item = as_dict(item)
        if item.get("fee") is None:
            continue
        group = f"{file_id}.s{number}"
        shared_of[item["fee"]] = group
        basis = item.get("basis_ref")
        result.shared_fees.append({"group_id": group, "fee_id": f"{file_id}.{item['fee']}",
                                   "rows": [f"{file_id}.{rid}" for rid in as_list(item.get("rows"))],
                                   "basis_ref": basis if good(basis) else as_dict(_fee_by_id(rows_in, item["fee"])).get("amount_ref", ""),
                                   "basis_text": _text(book, basis) if good(basis) else ""})

    first_rows = {}
    for row in rows_in:
        key = _row_key(row.get("row"))
        if key:
            first_rows[key[:2]] = min(first_rows.get(key[:2], key[2]), key[2])
    computed = Decimal(0)
    for row in rows_in:
        rid = row.get("id")
        row_id = f"{file_id}.{rid}"
        row_notes = notes.setdefault(row_id, [])
        if not good(row.get("row")):
            row_notes.append(f"业务行位置无法核对（{row.get('row') or '未给位置'}）")
        fields = {}
        for key, ref in as_dict(row.get("fields")).items():
            if key not in FIELD_KEYS or not present(ref):
                continue
            if good(ref):
                fields[key] = _sourced(book, ref)
            else:
                fields[key] = {"v": None, "ref": None}
                row_notes.append(f"字段 {key} 出处无法核对（{ref}）")
        _normalize_weight(fields)
        fees = []
        amounts = []
        for fee in as_list(row.get("fees")):
            fee = as_dict(fee)
            ref = fee.get("amount_ref")
            amount = book.number(ref) if good(ref, True) else None
            amounts.append(amount)
            if amount is None:
                row_notes.append(f"费用 {fee.get('item') or fee.get('id')} 金额出处无法核对（{ref or '未给位置'}）")
            else:
                computed += amount
            own = as_dict(fee.get("currency"))
            fee_currency = ({"v": currency_code(own.get("v")), "ref": own.get("ref") if good(own.get("ref")) else None}
                            if present(own.get("v")) else dict(bill_currency))
            column = str(fee.get("col") or "").replace("/", "／")
            fees.append({"fee_id": f"{file_id}.{fee.get('id')}", "item": str(fee.get("item") or column or ""),
                         "col": column if column in FEE_COLUMNS else "其他费用",
                         "amount": None if amount is None else money_text(amount),
                         "amount_ref": ref if amount is not None else None, "currency": fee_currency,
                         "shared_group": shared_of.get(fee.get("id")), "included": included.get(fee.get("id"), []),
                         "review": {"ok": False, "opinion": "", "rules": [], "tags": []}})
            key = _row_key(ref)
            if _no_tax(book, fees[-1], first_rows.get(key[:2]) if key else None):
                fees[-1]["no_tax"] = True
        subtotal_ref = row.get("subtotal_ref")
        subtotal = book.number(subtotal_ref) if good(subtotal_ref, True) else None
        if present(subtotal_ref) and subtotal is None:
            row_notes.append(f"账单小计出处无法核对（{subtotal_ref}）")
        known = sum((amount for amount in amounts if amount is not None), Decimal(0))
        if subtotal is not None and None not in amounts and known != subtotal:
            row_notes.append(f"各费用之和 {money_text(known)} 与账单小计 {money_text(subtotal)} 不符，差 {money_text(subtotal - known)}")
        instructions = []
        for item in as_list(row.get("instructions")):
            item = as_dict(item)
            scope, ref = item.get("scope"), item.get("ref")
            if scope not in ("报关", "非报关"):
                continue
            has_amount = item.get("amount") not in (None, "")
            amount = _instruction_amount(book, file_id, row.get("row"), item) if has_amount else None
            if has_amount and amount is None:
                row_notes.append(f"{scope}后附金额出处无法核对（{ref or '未给位置'}），按未写明处理")
            if not _instruction_ref_ok(book, file_id, row.get("row"), ref):
                if not has_amount:
                    row_notes.append(f"{scope}后附指示出处无法核对（{ref or '未给位置'}）")
                continue
            item_fact = {"scope": scope, "ref": ref, "quote": str(item.get("quote") or _text(book, ref))}
            for key in ("payer", "party_text", "payee"):
                if present(item.get(key)):
                    item_fact[key] = item[key].strip()
            if item.get("external") is True:
                item_fact["external"] = True
            if amount is not None:
                item_fact["amount"] = money_text(amount)
                if (item.get("includes_private") is True and "payer" in item_fact
                        and not item.get("external") and not item.get("private")):
                    # 金额绑定用单项短句；说明总额已含私付时可另给同一原格的完整原句。
                    basis_quote = item.get("includes_private_quote") or item_fact["quote"]
                    if (present(basis_quote) and item_fact["quote"] in basis_quote
                            and basis_quote in (value_text(book.value(ref)) or "")):
                        item_fact.update(includes_private=True, includes_private_quote=basis_quote)
            if present(item.get("currency")):
                item_fact["currency"] = currency_code(item["currency"])
            if type(item.get("account")) is int and item["account"] in indices:
                item_fact["account"] = indices[item["account"]]
            if item.get("private") is True:
                fee_id = f"{file_id}.{item.get('fee_id')}"
                if amount is None or not any(fee["fee_id"] == fee_id for fee in fees):
                    continue
                item_fact.update(private=True, fee_id=fee_id)
            if amount is not None or "payee" in item_fact or "account" in item_fact:
                instructions.append(item_fact)
        result.rows.append({
            "row_id": row_id, "bill_id": file_id,
            "source_row": row.get("row") if good(row.get("row")) else (row.get("row") or f"{file_id}!?!0"),
            "fields": fields, **({"instructions": instructions} if instructions else {}),
            "subtotal": {"v": None if subtotal is None else money_text(subtotal), "ref": subtotal_ref if subtotal is not None else None},
            "fees": fees,
            "extra": [{"name": str(as_dict(item).get("name") or ""), "v": _sourced(book, as_dict(item).get("ref"))["v"],
                       "ref": as_dict(item)["ref"]} for item in as_list(row.get("extra")) if good(as_dict(item).get("ref"))],
            "remarks": [{"text": _text(book, ref), "ref": ref} for ref in as_list(row.get("remarks")) if good(ref)],
            "shipment": {"status": "未对应", "why": "", "matches": [], "salesperson": {"v": None, "ref": None},
                         "load_date": {"v": None, "ref": None}},
            "payers": [], "allocations": [], "row_opinion": "", "conclusion": "NO", "opinion": ""})

    total_ref = doc.get("total_ref")
    total = book.number(total_ref) if good(total_ref, True) else None
    stated_sum = sum((Decimal(row["subtotal"]["v"]) if row["subtotal"]["v"] is not None else
                      sum((Decimal(fee["amount"]) for fee in row["fees"] if fee["amount"] is not None), Decimal(0))
                      for row in result.rows), Decimal(0))
    if total is not None and stated_sum != total:
        text = f"{fact_file.source_name} 账单合计 {money_text(total)} 与逐行复算 {money_text(stated_sum)} 不一致，差 {money_text(total - stated_sum)}"
        result.notices.append(make("重要", "账单合计和逐行相加对不上", text + "。", action="请核对原单的合计和各行金额。",
                                   refs=[total_ref]))
        notes.setdefault(first_id, []).append(text)
    uncovered = [item.key[1] for item in problems if item.key[0] in ("row", "cell")]
    if uncovered:
        result.notices.append(make("重要", "原单有内容没有归类",
                                   f"《{fact_file.source_name}》有 {len(uncovered)} 处数据没有归到任何一行费用：{rows_text(uncovered)}。",
                                   action="请对照原单，看是否漏了费用。", refs=uncovered[:20]))
    result.bill = {
        "bill_id": file_id, "file_id": file_id,
        "vendor": {"short": vendor.get("short") or None,
                   "short_ref": vendor.get("short_ref") if good(vendor.get("short_ref")) else None,
                   "full": _sourced(book, vendor.get("full_ref")) if good(vendor.get("full_ref")) else {"v": None, "ref": None}},
        **({"to": _sourced(book, doc["to_ref"])} if good(doc.get("to_ref")) else {}),
        "period": _sourced(book, doc.get("period_ref")) if good(doc.get("period_ref")) else {"v": None, "ref": None},
        "currency": bill_currency,
        "total": {"v": None if total is None else money_text(total), "ref": total_ref if total is not None else None},
        "computed_total": money_text(computed),
        "notes": [{"text": _text(book, as_dict(note)["ref"]), "ref": as_dict(note)["ref"]}
                  for note in as_list(doc.get("notes")) if good(as_dict(note).get("ref"))],
        "accounts": accounts}
    return result


def _fee_by_id(rows: list[dict], fee_id: str) -> dict | None:
    for row in rows:
        for fee in as_list(row.get("fees")):
            if as_dict(fee).get("id") == fee_id:
                return fee
    return None


def clues_for_linking(result: BillRecognition) -> dict:
    """出货关联调用要用的线索：文件名、识别出的单据性质、clues 原样摘出的文字。"""
    return {"file": result.file_id, "source_name": result.source_name, "role": result.role,
            "clues": [{"from": str(as_dict(item).get("from") or ""), "kind": str(as_dict(item).get("kind") or ""),
                       "text": str(as_dict(item).get("text") or "")} for item in as_list(result.answer.get("clues"))]}
