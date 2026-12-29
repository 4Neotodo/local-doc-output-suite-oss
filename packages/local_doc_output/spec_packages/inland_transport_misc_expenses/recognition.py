# Source: independent_customs_fee_settlement@公开候选来源记录
"""识别出货表，校验覆盖、原格取值、金额算术和年月。"""
from __future__ import annotations

import json
import re
import time
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass
from datetime import date, datetime
from math import ceil
from pathlib import Path
from threading import Lock

from openpyxl.utils.cell import column_index_from_string, get_column_letter

from local_doc_output.ai_structuring import AITextRequest
from local_doc_output.extraction.reask import is_cancel, is_timeout

from .amounts import Amount, read_amount
from .facts import Fact, FactBook, FactFile, parse_ref

PROMPT_DIR = Path(__file__).with_name("prompts")
ATTEMPT_TIMEOUT_SECONDS = 360
MAX_REASKS = 2
SEGMENT_TARGET_CHARS = 10000
MAX_SEGMENTS = 3
TABLE_FIELDS = ("load_date", "invoice", "order", "so", "trucking", "quote", "sales")
CELL = re.compile(r"([A-Z]{1,3})([1-9][0-9]*)")
ROW = re.compile(r"[1-9][0-9]*")
_DATE_TEXT = re.compile(
    r"(?<![0-9])(?:([0-9]{4}|[0-9]{2})[-./年]\s*)?([0-9]{1,2})[-./月]\s*([0-9]{1,2})日?(?![0-9])"
)


class StageFailure(RuntimeError):
    """识别没有提供可用结果，消息可直接显示给经办人。"""


class RetryBudget:
    """单表的重判及超时重试额度由各段共享。"""

    def __init__(self):
        self._lock = Lock()
        self._remaining = {"reask": MAX_REASKS, "timeout": 1}

    def take(self, kind: str) -> bool:
        with self._lock:
            if not self._remaining[kind]:
                return False
            self._remaining[kind] -= 1
            return True


@dataclass(frozen=True)
class CallRecord:
    stage: str
    unit: str
    attempt: int
    elapsed_ms: int
    input_tokens: int | None
    output_tokens: int | None
    model: str | None
    problems_after: int
    outcome: str


@dataclass(frozen=True)
class Problem:
    field: tuple
    text: str


@dataclass
class Answer:
    table: dict
    rows: dict[int, list[dict]]

    def previous(self, field: tuple):
        if field[0] == "table":
            return self.table
        entries = self.rows.get(field[1], [])
        if field[0] == "row":
            return entries
        return entries[0].get(field[0]) if len(entries) == 1 else None

    def replace(self, field: tuple, value) -> None:
        kind = field[0]
        if kind == "table":
            self.table = _dict(value)
            return
        number = field[1]
        if kind == "row":
            if isinstance(value, dict):
                self.rows[number] = [value]
            elif value is None:
                self.rows.pop(number, None)
        elif len(self.rows.get(number, [])) == 1:
            self.rows[number][0][kind] = value


@dataclass(frozen=True)
class ShipmentRow:
    number: int
    date: date
    invoice: object
    order: object
    so: object
    trucking: object
    sales: object
    raw: dict[str, Fact]
    amount: Amount | None
    partial: bool


@dataclass(frozen=True)
class FactoryQuote:
    number: int
    trucking: object
    amount: Amount
    trucking_column: str


@dataclass(frozen=True)
class Recognition:
    sheet: str
    headers: tuple[Fact | None, ...]
    included: tuple[ShipmentRow, ...]
    excluded: tuple[int, ...]
    outside_month: tuple[int, ...]
    unconfirmed_rows: tuple[int, ...]
    unconfirmed_factory_quotes: tuple[int, ...]
    factory_quotes: tuple[FactoryQuote, ...]


def _dict(value) -> dict:
    return value if isinstance(value, dict) else {}


def _list(value) -> list:
    return value if isinstance(value, list) else []


def _shipment_text(file: FactFile) -> str:
    """按物理行并排给出完整事实，保留工作表和原格位置。"""
    lines = []
    active_row = None
    for line in file.text.splitlines():
        ref, sep, detail = line.partition("\t")
        if not sep or ref not in file.facts:
            lines.append(line)
            active_row = None
            continue
        point = parse_ref(ref)
        cell = CELL.fullmatch(point.position)
        row = f"{point.file_id}!{point.area}!{cell[2]}"
        item = point.position + ("#批注" if point.comment else "") + "=" + detail
        if row == active_row:
            lines[-1] += " | " + item
        else:
            lines.append(row + "\t" + item)
            active_row = row
    return "\n".join(lines)


def _row_ref(book: FactBook, file_id: str, ref: object) -> str | None:
    # 同一行的范围和单元格也能定位真实表头。例如 A1:T1 可回读到整行 1。
    try:
        position = parse_ref(ref)
    except ValueError:
        return None
    if position.file_id != file_id or position.comment:
        return None
    start, separator, end = position.position.partition(":")
    cell = CELL.fullmatch(start)
    number = cell[2] if cell else start
    if separator:
        last = CELL.fullmatch(end)
        if not cell or not last or last[2] != number:
            return None
    if not ROW.fullmatch(number) or not book.exists(ref):
        return None
    return f"{file_id}!{position.area}!{number}"


def _shape(book: FactBook, file_id: str, table: dict):
    declared = table.get("header_row")
    header = _row_ref(book, file_id, declared)
    if not header:
        return None, {}, {}
    header_cells = set(book.covered(header))
    titles = {CELL.fullmatch(parse_ref(ref).position)[1]: book.fact(ref) for ref in header_cells}
    positions = {}
    for field in TABLE_FIELDS:
        ref = table.get(field)
        if field in table and ref is None:
            positions[field] = None
        elif isinstance(ref, str) and ref in header_cells:
            positions[field] = CELL.fullmatch(parse_ref(ref).position)[1]
    return header, titles, positions


def _ranges(spec, source_rows: set[int]):
    for value in spec if isinstance(spec, list) else [spec]:
        for item in re.split(r"[,，、\s]+", str(value).strip()):
            bounds = re.fullmatch(r"([0-9]{1,7})(?:[-–—－]([0-9]{1,7}))?", item)
            if not bounds:
                continue
            start = int(bounds[1])
            if bounds[2] is None:
                if start in source_rows:
                    yield start
            else:
                end = int(bounds[2])
                yield from (number for number in source_rows if start <= number <= end)


def _initial_answer(raw: dict, source_rows: set[int]) -> Answer:
    rows = defaultdict(list)
    for item in _list(raw.get("include")):
        if isinstance(item, list) and len(item) >= 2 and type(item[0]) is int:
            number, state, *values = item
            parts = values[0] if values else None
            text_date = values[1] if len(values) > 1 else None
            rows[number].append({"kind": "include", "amount": [state, parts], "date": text_date})
    for reason, spec in _dict(raw.get("exclude")).items():
        for number in _ranges(spec, source_rows):
            rows[number].append({"kind": "exclude", "reason": reason})
    for number in _ranges(raw.get("outside_month"), source_rows):
        rows[number].append({"kind": "outside"})
    for number, entry in _dict(raw.get("factory_quotes")).items():
        if re.fullmatch(r"[0-9]{1,7}", number) and int(number) in rows:
            for decision in rows[int(number)]:
                decision["factory_quote"] = entry
    return Answer(_dict(raw.get("table")), dict(rows))


def _parse_json(content: str) -> dict:
    content = content.strip()
    fence = chr(96) * 3
    if content.startswith(fence):
        content = content.partition("\n")[2].removesuffix(fence).strip()
    try:
        result = json.loads(content)
    except json.JSONDecodeError as error:
        raise StageFailure("明细识别没有返回完整 JSON。") from error
    if not isinstance(result, dict):
        raise StageFailure("明细识别没有返回 JSON 对象。")
    return result


def _repair_prompt(answer: Answer, problems: list[Problem]):
    pending = {}
    for problem in problems:
        pending.setdefault(problem.field, []).append(problem.text)
    fields = list(pending)
    requests = [
        {"slot": i, "field": field, "previous": answer.previous(field), "error": pending[field]}
        for i, field in enumerate(fields)
    ]
    instruction = """
【仅重判以下出错项】只返回 {"repairs":[{"slot":0,"value":替换值}]}，不重新输出全表。
field 为 table 时给完整 table；为 row 时只给对应行的一个结论：
纳入用 {"kind":"include","amount":["ok",{"原列字母":["原格金额片段"]}]}，状态仍可为 pending 或 partial；
文字日期需要时在该对象加 "date":"YYYY-MM-DD"。
排除用 {"kind":"exclude","reason":"原因"}，有当月工厂自送报价时在该对象加 "factory_quote":["原报价片段"]。
非本月用 {"kind":"outside"}，多余行删掉用 null。
field 为 amount 时，仅给 [状态,金额字典]；为 factory_quote 时，仅给所引报价片段数组，无此情形用 null。
逐项使用 slot 序号：
"""
    return fields, instruction + json.dumps(requests, ensure_ascii=False)


def ask_with_reask(service, prompt: str, check, *, source_rows, unit: str,
                   records: list[CallRecord], budget: RetryBudget):
    """只替换当轮未通过的证据；同一次识别最多两轮重判和一次超时重试。"""
    answer = result = None
    problems = []
    for attempt in range(MAX_REASKS + 1):
        if attempt and not budget.take("reask"):
            break
        text = prompt
        fields = []
        if attempt and answer is None:
            text += "\n上次没有完整 JSON，请重新返回完整对象。"
        elif attempt:
            fields, instruction = _repair_prompt(answer, problems)
            text += instruction
        while True:
            started = time.monotonic()
            response = None
            outcome = "returned"
            try:
                response = service.generate_text(AITextRequest(
                    text, attempt_timeout_seconds=ATTEMPT_TIMEOUT_SECONDS,
                    reasoning_effort="low", model_role="primary",
                ))
                parsed = _parse_json(response.content)
                if answer is None:
                    answer = _initial_answer(parsed, source_rows)
                else:
                    for replacement in _list(parsed.get("repairs")):
                        fix = _dict(replacement)
                        slot = fix.get("slot")
                        if type(slot) is int and 0 <= slot < len(fields) and "value" in fix:
                            answer.replace(fields[slot], fix["value"])
                result, problems = check(answer)
            except Exception as error:
                outcome = "timeout" if is_timeout(error) else "failed"
                if is_cancel(error) or getattr(error, "code", None) == "PROVIDER_CALL_BUDGET_EXHAUSTED":
                    raise
                if outcome == "timeout" and budget.take("timeout"):
                    continue
                if outcome == "timeout" and result is not None:
                    return result
                if isinstance(error, StageFailure) and attempt < MAX_REASKS:
                    break
                if isinstance(error, StageFailure) and result is not None:
                    return result
                raise StageFailure("明细识别未能完成，请核对出货记录并重新执行。") from error
            finally:
                usage = getattr(response, "usage", None)
                records.append(CallRecord(
                    "明细识别", unit, attempt, round((time.monotonic() - started) * 1000),
                    getattr(usage, "input_tokens", None), getattr(usage, "output_tokens", None),
                    getattr(response, "model", None), len(problems), outcome,
                ))
            break
        if answer is not None and not problems:
            break
    if result is None:
        raise StageFailure("无法确认出货记录的表头，请核对原表并重新执行。")
    return result


def _source_day(value: object, text_date: object) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if not isinstance(value, str) or not isinstance(text_date, str):
        return None
    try:
        selected = date.fromisoformat(text_date)
    except ValueError:
        return None
    for match in _DATE_TEXT.finditer(value):
        year, month, day = match.groups()
        year_number = selected.year if year is None else int(year) + (2000 if len(year) == 2 else 0)
        if (year_number, int(month), int(day)) == (selected.year, selected.month, selected.day):
            return selected
    return None


def _verified_shape(book: FactBook, file: FactFile, table: dict):
    header, titles, positions = _shape(book, file.file_id, table)
    actual_positions = [value for value in positions.values() if value is not None]
    missing = set(TABLE_FIELDS) - positions.keys()
    if not header or missing or not positions.get("load_date") or len(actual_positions) != len(set(actual_positions)):
        detail = f"需核对的表头字段：{'、'.join(sorted(missing))}。" if missing else ""
        return None, [Problem(("table",), "把表头及字段定位到同一实际出货表头行，装柜时间必填。" + detail)]
    return (header, titles, positions), []


def _validated(book: FactBook, file: FactFile, answer: Answer, month: date, scope: set[int] | None = None):
    shape, issues = _verified_shape(book, file, answer.table)
    if shape is None:
        return None, issues
    header, titles, positions = shape
    point = parse_ref(header)
    source_rows = {}
    for ref in file.rows():
        row = parse_ref(ref)
        number = int(row.position)
        if row.area == point.area and number > int(point.position) and (scope is None or number in scope):
            source_rows[number] = {
                CELL.fullmatch(parse_ref(cell).position)[1]: book.fact(cell) for cell in book.covered(ref)
            }

    problems = [Problem(("row", number), "该位置不是表头下的非空出货记录行。")
                for number, entries in answer.rows.items() if entries and number not in source_rows]
    included, excluded, outside, unresolved, factory, unresolved_factory = [], [], [], [], [], []
    amount_columns = {positions["trucking"], positions["quote"]}
    last_column = max(column_index_from_string(column) for column in titles)
    for number, raw in sorted(source_rows.items()):
        last_column = max(last_column, *(column_index_from_string(column) for column in raw))
        decisions = answer.rows.get(number, [])
        decision = decisions[0] if len(decisions) == 1 else {}
        kind = decision.get("kind")
        if kind not in ("include", "exclude", "outside"):
            problems.append(Problem(("row", number), "原表行未被覆盖或有多个结论，请确认唯一结论。"))
            unresolved.append(number)
            continue
        values = {field: raw[column].value if column in raw else None for field, column in positions.items()}
        loaded = _source_day(values["load_date"], decision.get("date"))
        in_month = loaded is not None and (loaded.year, loaded.month) == (month.year, month.month)
        if (kind == "include" and not in_month) or (kind == "outside" and in_month):
            problems.append(Problem(("row", number), "本行结论与所选年月不符或无法核对装柜时间。"))
            unresolved.append(number)
            continue
        if kind == "outside":
            outside.append(number)
            continue
        if kind == "exclude":
            excluded.append(number)
            quote = decision.get("factory_quote")
            if quote is not None:
                try:
                    if values["trucking"] is None or (loaded is not None and not in_month):
                        raise ValueError("不能回读当月排除行的拖车与报价")
                    column = positions["quote"]
                    amount = read_amount({column: quote}, raw)
                except ValueError as error:
                    problems.append(Problem(("factory_quote", number), str(error)))
                    unresolved_factory.append(number)
                else:
                    factory.append(FactoryQuote(number, values["trucking"], amount, positions["trucking"]))
            continue

        amount = None
        status, parts = None, None
        given = _list(decision.get("amount"))
        if len(given) == 2:
            status, parts = given
        try:
            if status in ("ok", "partial"):
                amount = read_amount(parts, {column: value for column, value in raw.items() if column in amount_columns})
            elif status != "pending":
                raise ValueError("请确认金额完整、部分已知或待补")
        except ValueError as error:
            problems.append(Problem(("amount", number), str(error)))
        included.append(ShipmentRow(
            number, loaded, values["invoice"], values["order"], values["so"], values["trucking"],
            values["sales"], raw, amount, status == "partial" and amount is not None,
        ))

    headers = tuple(titles.get(get_column_letter(i)) for i in range(1, last_column + 1))
    return Recognition(point.area, headers, tuple(included), tuple(excluded), tuple(outside), tuple(unresolved),
                       tuple(unresolved_factory), tuple(factory)), problems


def _partitions(rows: list[tuple[int, str]]) -> list[list[tuple[int, str]]]:
    total = sum(len(line) for _, line in rows)
    count = min(MAX_SEGMENTS, ceil(total / SEGMENT_TARGET_CHARS))
    if count <= 1:
        return [rows]
    # 大致按字符量均分整行，超长单行仍完整进入一段。
    target = ceil(total / count)
    groups = [[]]
    size = 0
    for row in rows:
        if size >= target and len(groups) < count:
            groups.append([])
            size = 0
        groups[-1].append(row)
        size += len(row[1])
    return groups


def _recognize_segments(service, book, file, month, prompt, material, *, records, budget, workers):
    header_prompt = (PROMPT_DIR / "02_出货表头prompt.txt").read_text(encoding="utf-8").strip()

    def check_table(answer):
        shape, problems = _verified_shape(book, file, answer.table)
        return ({**answer.table, "header_row": shape[0]} if shape else None), problems

    table = ask_with_reask(service, f"{header_prompt}\n\n{material}", check_table,
                           source_rows=set(), unit=f"{file.file_id} 表头", records=records, budget=budget)
    header = parse_ref(table["header_row"])
    header_line = ""
    body = []
    for line in material.splitlines():
        ref, sep, _ = line.partition("\t")
        if not sep:
            continue
        row = parse_ref(ref)
        if row.area != header.area:
            continue
        number = int(row.position)
        if row.position == header.position:
            header_line = line
        if number > int(header.position):
            body.append((number, line))

    def recognize_segment(unit):
        index, rows = unit
        scope = {number for number, _ in rows}
        part_prompt = (
            f"{prompt}\n\n执行年月：{month:%y%m}\n"
            f"【本段】只判定列出的本段原表行。表头已核对，无需另行判断或返回 table："
            f"{json.dumps(table, ensure_ascii=False)}\n"
            f"{header_line}\n" + "\n".join(line for _, line in rows)
        )
        calls = []

        def check_part(answer):
            return _validated(book, file, Answer(table, answer.rows), month, scope)

        try:
            result = ask_with_reask(service, part_prompt, check_part, source_rows=scope,
                                    unit=f"{file.file_id} 第{index}段", records=calls, budget=budget)
        except StageFailure:
            result, _ = check_part(Answer(table, {}))
        return result, calls

    groups = _partitions(body)
    if not body:
        return _validated(book, file, Answer(table, {}), month)[0]
    with ThreadPoolExecutor(max_workers=min(workers, len(groups))) as pool:
        segments = list(pool.map(recognize_segment, enumerate(groups, 1)))

    results = []
    for result, calls in segments:
        results.append(result)
        records.extend(calls)
    return Recognition(
        header.area, max((result.headers for result in results), key=len),
        tuple(row for result in results for row in result.included),
        tuple(row for result in results for row in result.excluded),
        tuple(row for result in results for row in result.outside_month),
        tuple(row for result in results for row in result.unconfirmed_rows),
        tuple(row for result in results for row in result.unconfirmed_factory_quotes),
        tuple(row for result in results for row in result.factory_quotes),
    )


def recognize(service, book: FactBook, file: FactFile, month: date, *, records: list[CallRecord],
              workers: int = MAX_SEGMENTS) -> Recognition:
    prompt = (PROMPT_DIR / "01_明细识别prompt.txt").read_text(encoding="utf-8").strip()
    material = _shipment_text(file)
    budget = RetryBudget()
    if len(material) > SEGMENT_TARGET_CHARS:
        return _recognize_segments(service, book, file, month, prompt, material,
                                   records=records, budget=budget, workers=max(1, workers))
    source_rows = {int(parse_ref(ref).position) for ref in file.rows()}
    return ask_with_reask(service, f"{prompt}\n\n执行年月：{month:%y%m}\n\n{material}",
                          lambda answer: _validated(book, file, answer, month),
                          source_rows=source_rows, unit=file.file_id, records=records, budget=budget)
