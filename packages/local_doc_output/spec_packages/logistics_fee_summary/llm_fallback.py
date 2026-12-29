"""Batched per-file LLM fallback and strict read-back verification (Spec §2, Plan §7, AGENTS §14).

Design invariants:
- Clean, standard upstream detail workbooks make 0 LLM calls.
- Any irregular detail workbook batches all fallback questions (renamed/missing
  columns, text/unit amounts, row-inferred currency, altered trucking allocation
  notes, and private-fee classification) into AT MOST ONE LLM call per file.
- Every value or judgment returned by the LLM must cite an exact cell coordinate
  and verbatim quote from the loaded worksheet. The program reads back the
  actual cell value from ``SheetGrid`` and verifies both quote presence and
  value/conservation grounding before accepting.
- Unverified or unresolved items are never fabricated or silently passed; they
  fall back to pending (待补) or missing-column handling with important notices.
- Verified outputs never expose model-written free text (such as ``reason``) or
  Excel cell coordinate letters (such as ``K5`` or ``AJ7``); every verified
  evidence item carries only the worksheet column header and read-back quote.
"""

from __future__ import annotations

import json
import re
from collections.abc import Mapping, Sequence
from dataclasses import dataclass, field
from datetime import date, datetime, time as dtime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils.cell import column_index_from_string, get_column_letter

from local_doc_output.ai_structuring import AITextRequest

from .models import (
    SOURCE_SPECS,
    canonical_decimal_str,
    display_rel_path,
    nfc_text,
    normalize_currency,
    parse_decimal,
)


# ---------------------------------------------------------------------------
# Header, Number & Currency Parsing Helpers
# ---------------------------------------------------------------------------

EXCEL_ERROR_VALUES: frozenset[str] = frozenset(
    {
        "#VALUE!",
        "#REF!",
        "#NAME?",
        "#DIV/0!",
        "#N/A",
        "#NUM!",
        "#NULL!",
    }
)

_MINUS_CHARS = ("\u2212", "\uff0d", "\u2013", "\u2014")
_CELL_COORD_RE = re.compile(
    r"^(?:(?:'(?P<quoted_sheet>[^']+)'|(?P<sheet>[^!']+))!)?\$?(?P<col>[A-Za-z]{1,3})\$?(?P<row>[1-9][0-9]*)$"
)
_ARABIC_NUMBER_RE = re.compile(r"(?<![A-Za-z0-9_.])[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?(?![A-Za-z0-9_.])")

KNOWN_CURRENCY_CODES: frozenset[str] = frozenset(
    {
        "CNY",
        "USD",
        "HKD",
        "EUR",
        "GBP",
        "JPY",
        "AUD",
        "CAD",
        "SGD",
        "TWD",
        "KRW",
        "MYR",
        "THB",
        "VND",
        "PHP",
        "IDR",
        "INR",
        "CHF",
        "NZD",
        "RUB",
        "AED",
        "SAR",
        "MOP",
        "BRL",
        "MXN",
        "SEK",
        "NOK",
        "DKK",
        "ZAR",
        "PLN",
        "CZK",
        "HUF",
        "ILS",
        "KWD",
        "QAR",
        "BHD",
        "OMR",
        "PKR",
        "BDT",
        "LKR",
        "MMK",
        "KHR",
        "LAK",
        "BND",
    }
)

_CURRENCY_WORD_MAP: dict[str, str] = {
    "CNY": "CNY",
    "RMB": "CNY",
    "人民币": "CNY",
    "人民币元": "CNY",
    "元": "CNY",
    "￥": "CNY",
    "¥": "CNY",
    "USD": "USD",
    "US$": "USD",
    "美元": "USD",
    "美金": "USD",
    "$": "USD",
    "HKD": "HKD",
    "HK$": "HKD",
    "港币": "HKD",
    "港元": "HKD",
    "EUR": "EUR",
    "€": "EUR",
    "欧元": "EUR",
    "GBP": "GBP",
    "£": "GBP",
    "英镑": "GBP",
    "JPY": "JPY",
    "日元": "JPY",
    "日币": "JPY",
    "KRW": "KRW",
    "₩": "KRW",
    "韩元": "KRW",
    "韩币": "KRW",
    "AUD": "AUD",
    "AU$": "AUD",
    "澳元": "AUD",
    "澳币": "AUD",
    "CAD": "CAD",
    "CA$": "CAD",
    "加元": "CAD",
    "加币": "CAD",
    "SGD": "SGD",
    "SG$": "SGD",
    "新币": "SGD",
    "新加坡元": "SGD",
    "TWD": "TWD",
    "NT$": "TWD",
    "台币": "TWD",
    "新台币": "TWD",
    "THB": "THB",
    "฿": "THB",
    "泰铢": "THB",
    "VND": "VND",
    "₫": "VND",
    "越南盾": "VND",
    "MYR": "MYR",
    "马币": "MYR",
    "林吉特": "MYR",
    "马来西亚林吉特": "MYR",
    "IDR": "IDR",
    "印尼盾": "IDR",
    "PHP": "PHP",
    "₱": "PHP",
    "菲律宾比索": "PHP",
    "比索": "PHP",
    "INR": "INR",
    "₹": "INR",
    "印度卢比": "INR",
    "卢比": "INR",
    "CHF": "CHF",
    "瑞士法郎": "CHF",
    "瑞郎": "CHF",
    "NZD": "NZD",
    "NZ$": "NZD",
    "新西兰元": "NZD",
    "纽元": "NZD",
    "RUB": "RUB",
    "₽": "RUB",
    "卢布": "RUB",
    "俄罗斯卢布": "RUB",
    "MOP": "MOP",
    "澳门元": "MOP",
    "澳门币": "MOP",
    "AED": "AED",
    "迪拉姆": "AED",
    "SAR": "SAR",
    "沙特里亚尔": "SAR",
}

_CURRENCY_NOT_SPECIFIED_STATUSES: frozenset[str] = frozenset(
    {
        "not_specified",
        "none",
        "absent",
        "missing",
        "没写",
        "未写",
    }
)
_CURRENCY_NOT_SPECIFIED_VALUES: frozenset[str] = frozenset(
    {
        "没写",
        "未写",
        "未写明",
        "无币种",
        "未注明",
    }
)

_CN_DIGITS: dict[str, int] = {
    "零": 0,
    "〇": 0,
    "一": 1,
    "壹": 1,
    "二": 2,
    "贰": 2,
    "两": 2,
    "兩": 2,
    "三": 3,
    "叁": 3,
    "四": 4,
    "肆": 4,
    "五": 5,
    "伍": 5,
    "六": 6,
    "陆": 6,
    "七": 7,
    "柒": 7,
    "八": 8,
    "捌": 8,
    "九": 9,
    "玖": 9,
}
_CN_SMALL_UNITS: dict[str, int] = {
    "十": 10,
    "拾": 10,
    "百": 100,
    "佰": 100,
    "千": 1000,
    "仟": 1000,
}
_CN_LARGE_UNITS: dict[str, int] = {
    "万": 10_000,
    "萬": 10_000,
    "亿": 100_000_000,
    "億": 100_000_000,
}
_CN_NUM_TOKEN_RE = re.compile(
    r"(?:负|負)?[零〇一壹二贰两兩三叁四肆五伍六陆七柒八捌九玖十拾百佰千仟万萬亿億]+(?:点|點[零〇一壹二贰三叁四肆五伍六陆七柒八捌九玖]+)?"
)


def normalize_header(value: object) -> str:
    """Remove in-cell line breaks and trim leading/trailing whitespace (Spec §2)."""
    if value is None:
        return ""
    return nfc_text(value).replace("\r", "").replace("\n", "").strip()


def normalize_minus(text: str) -> str:
    result = text
    for ch in _MINUS_CHARS:
        if ch in result:
            result = result.replace(ch, "-")
    return result


def normalize_currency_extended(value: object, *, known_only: bool = True) -> str:
    """Normalize currency token using the unified known currency code, Chinese name & symbol table.

    When ``known_only=True`` (default), returns a 3-letter ISO code only if recognized
    in ``KNOWN_CURRENCY_CODES`` or ``_CURRENCY_WORD_MAP``; otherwise returns ``""``.
    """
    if value is None:
        return ""
    raw = nfc_text(value).strip()
    if not raw:
        return ""
    if raw in _CURRENCY_WORD_MAP:
        return _CURRENCY_WORD_MAP[raw]
    upper = raw.upper()
    if upper in _CURRENCY_WORD_MAP:
        return _CURRENCY_WORD_MAP[upper]
    if upper in KNOWN_CURRENCY_CODES:
        return upper
    if known_only:
        return ""
    return normalize_currency(raw)


def parse_chinese_number(text: str) -> Decimal | None:
    """Parse a standard Chinese numeral string (e.g. '一百八十', '五十点五') to Decimal."""
    cleaned = text.strip()
    if not cleaned:
        return None
    sign = 1
    if cleaned[0] in ("负", "負"):
        sign = -1
        cleaned = cleaned[1:]
        if not cleaned:
            return None
    int_part = cleaned
    frac_part = ""
    if "点" in cleaned:
        int_part, frac_part = cleaned.split("点", 1)
    elif "點" in cleaned:
        int_part, frac_part = cleaned.split("點", 1)

    total = 0
    section = 0
    number = 0
    seen_any = False
    for ch in int_part:
        if ch in _CN_DIGITS:
            number = _CN_DIGITS[ch]
            seen_any = True
        elif ch in _CN_SMALL_UNITS:
            unit = _CN_SMALL_UNITS[ch]
            if number == 0 and unit == 10 and not seen_any:
                number = 1
            elif number == 0 and unit == 10:
                number = 1
            section += number * unit
            number = 0
            seen_any = True
        elif ch in _CN_LARGE_UNITS:
            unit = _CN_LARGE_UNITS[ch]
            section += number
            if section == 0:
                section = 1
            total += section * unit
            section = 0
            number = 0
            seen_any = True
        else:
            return None
    if not seen_any:
        return None
    total += section + number
    if frac_part:
        digits = []
        for ch in frac_part:
            if ch not in _CN_DIGITS:
                return None
            digits.append(str(_CN_DIGITS[ch]))
        dec_str = f"{total}.{''.join(digits)}"
    else:
        dec_str = str(total)
    try:
        val = Decimal(dec_str)
    except InvalidOperation:
        return None
    return -val if sign < 0 else val


def extract_numbers_from_text(text: str) -> list[Decimal]:
    """Extract all Arabic and Chinese numeric values appearing in ``text``."""
    norm = normalize_minus(nfc_text(text))
    found: list[Decimal] = []
    for match in _ARABIC_NUMBER_RE.finditer(norm):
        d = parse_decimal(match.group(0))
        if d is not None:
            found.append(d)
    for match in _CN_NUM_TOKEN_RE.finditer(norm):
        token = match.group(0)
        # Skip single-character non-numeric usages like "一" only if it is valid; still include
        d = parse_chinese_number(token)
        if d is not None:
            found.append(d)
    return found


def cell_value_to_text(value: object) -> str:
    """Deterministic text rendering of an openpyxl cell value for prompt & read-back."""
    if value is None:
        return ""
    if type(value) is bool:
        return "TRUE" if value else "FALSE"
    if isinstance(value, datetime):
        if value.time() == dtime(0):
            return value.date().isoformat()
        return value.isoformat(sep=" ", timespec="seconds")
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, (int, float, Decimal)):
        return canonical_decimal_str(value) or ""
    return nfc_text(value)


def _normalize_for_quote_match(text: str) -> str:
    s = normalize_minus(nfc_text(text))
    s = re.sub(r"\s+", " ", s).strip()
    return s


def verify_quote_in_cell(actual_text: str, quote: str) -> bool:
    """Verify ``quote`` is non-empty and faithfully grounded in ``actual_text``."""
    q_norm = _normalize_for_quote_match(quote)
    a_norm = _normalize_for_quote_match(actual_text)
    if not q_norm or not a_norm:
        return False
    if q_norm in a_norm:
        return True
    # Also allow newline-stripped header match (e.g. '日期\n（按装柜日期）' vs '日期（按装柜日期）')
    if q_norm.replace(" ", "") in a_norm.replace(" ", ""):
        return True
    # Numeric equivalence (e.g. cell text '180' vs quote '180.00' or '1,800.00' vs '1800')
    q_dec = parse_decimal(q_norm)
    a_dec = parse_decimal(a_norm)
    if q_dec is not None and a_dec is not None and q_dec == a_dec:
        return True
    return False


def verify_currency_in_text(actual_text: str, quote: str, currency_code: str) -> bool:
    """Verify that ``currency_code`` is explicitly evidenced in ``actual_text``/``quote``."""
    target = normalize_currency_extended(currency_code)
    if not target or not re.fullmatch(r"[A-Z]{3}", target):
        return False
    combined = f"{nfc_text(quote)}\n{nfc_text(actual_text)}"
    upper = combined.upper()
    # Direct 3-letter code with non-letter boundaries
    if re.search(rf"(?<![A-Z]){re.escape(target)}(?![A-Z])", upper):
        return True
    # Known currency aliases/symbols
    for token, mapped in _CURRENCY_WORD_MAP.items():
        if mapped != target:
            continue
        if len(token) == 1 and token.isascii() and token.isalpha():
            continue
        if token.isascii():
            if token.isalpha():
                if re.search(rf"(?<![A-Z]){re.escape(token.upper())}(?![A-Z])", upper):
                    return True
            elif token.upper() in upper:
                return True
        else:
            if token in combined:
                return True
    return False


# ---------------------------------------------------------------------------
# In-Memory Sheet Grid (fast openpyxl read_only + lazy formula detection)
# ---------------------------------------------------------------------------

class SheetGrid:
    """Read-only in-memory view of one Excel sheet with lazy formula inspection."""

    def __init__(
        self,
        *,
        sheet_name: str,
        rows: tuple[tuple[Any, ...], ...],
        workbook_path: Path | None = None,
    ) -> None:
        self.sheet_name = nfc_text(sheet_name)
        self.rows = rows
        self.max_row = len(rows)
        self.max_col = max((len(r) for r in rows), default=0)
        self._workbook_path = workbook_path
        self._raw_rows: tuple[tuple[Any, ...], ...] | None = None

    @classmethod
    def load(cls, path: Path, sheet_name: str) -> SheetGrid | None:
        """Load ``sheet_name`` with ``data_only=True``. Return None if sheet missing."""
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            if sheet_name not in wb.sheetnames:
                return None
            ws = wb[sheet_name]
            rows = tuple(tuple(row) for row in ws.iter_rows(values_only=True))
        finally:
            wb.close()
        return cls(sheet_name=sheet_name, rows=rows, workbook_path=path)

    def _ensure_raw_rows(self) -> tuple[tuple[Any, ...], ...]:
        if self._raw_rows is not None:
            return self._raw_rows
        if self._workbook_path is None:
            self._raw_rows = ()
            return self._raw_rows
        wb = openpyxl.load_workbook(self._workbook_path, read_only=True, data_only=False)
        try:
            if self.sheet_name not in wb.sheetnames:
                self._raw_rows = ()
            else:
                ws = wb[self.sheet_name]
                self._raw_rows = tuple(tuple(row) for row in ws.iter_rows(values_only=True))
        finally:
            wb.close()
        return self._raw_rows

    def value(self, row: int, col: int) -> Any:
        """1-based (row, col) cached value from ``data_only=True``."""
        if row < 1 or col < 1 or row > self.max_row:
            return None
        row_tuple = self.rows[row - 1]
        if col > len(row_tuple):
            return None
        return row_tuple[col - 1]

    def raw_value(self, row: int, col: int) -> Any:
        """1-based (row, col) raw value from ``data_only=False`` (lazy-loaded)."""
        raw_rows = self._ensure_raw_rows()
        if row < 1 or col < 1 or row > len(raw_rows):
            return None
        row_tuple = raw_rows[row - 1]
        if col > len(row_tuple):
            return None
        return row_tuple[col - 1]

    def is_formula(self, row: int, col: int) -> bool:
        raw = self.raw_value(row, col)
        if isinstance(raw, str) and raw.startswith("="):
            return True
        if hasattr(raw, "text") and isinstance(getattr(raw, "text", None), str):
            return True
        return False

    def is_uncached_formula(self, row: int, col: int) -> bool:
        return self.value(row, col) is None and self.is_formula(row, col)

    def is_excel_error(self, row: int, col: int) -> bool:
        val = self.value(row, col)
        return isinstance(val, str) and val.strip().upper() in EXCEL_ERROR_VALUES

    def cell_text(self, row: int, col: int) -> str:
        return cell_value_to_text(self.value(row, col))

    def row_values(self, row: int) -> tuple[Any, ...]:
        if row < 1 or row > self.max_row:
            return ()
        return self.rows[row - 1]

    @staticmethod
    def coord(row: int, col: int) -> str:
        return f"{get_column_letter(col)}{row}"

    def parse_coord(self, coord_str: object) -> tuple[int, int] | None:
        """Parse an Excel cell coordinate like 'K6' or '完整数据!K6' into 1-based (row, col)."""
        if not isinstance(coord_str, str):
            return None
        cleaned = coord_str.strip()
        match = _CELL_COORD_RE.fullmatch(cleaned)
        if not match:
            return None
        sheet = match.group("quoted_sheet") or match.group("sheet")
        if sheet is not None and nfc_text(sheet).strip() != self.sheet_name:
            return None
        col_idx = column_index_from_string(match.group("col").upper())
        row_idx = int(match.group("row"))
        if row_idx < 1 or col_idx < 1 or row_idx > self.max_row or col_idx > self.max_col:
            return None
        return (row_idx, col_idx)


# ---------------------------------------------------------------------------
# Fallback Task & Verified Result Contracts
# ---------------------------------------------------------------------------

@dataclass(frozen=True, slots=True)
class MissingColumnTask:
    field_key: str
    expected_header: str
    description: str
    max_col_exclusive: int | None = None
    disallowed_headers: frozenset[str] = frozenset()


@dataclass(frozen=True, slots=True)
class RowIssueTask:
    row_number: int
    issue_types: tuple[str, ...]
    details: dict[str, Any] = field(default_factory=dict)
    evidence_cells: tuple[dict[str, str], ...] = ()


@dataclass(frozen=True, slots=True)
class VerifiedEvidence:
    """One read-back verified cell evidence entry without cell coordinates or model free text."""

    header_text: str
    quote: str


@dataclass(frozen=True, slots=True)
class VerifiedColumnMapping:
    field_key: str
    col_index: int
    header_text: str


@dataclass(frozen=True, slots=True)
class VerifiedScalar:
    value: Any
    header_text: str
    quote: str


@dataclass(frozen=True, slots=True)
class VerifiedPrivateFeeAllocation:
    currency: str
    customs_ours: Decimal
    trucking_ours: Decimal
    evidence: tuple[VerifiedEvidence, ...]


@dataclass(frozen=True, slots=True)
class VerifiedTruckingAllocation:
    currency: str
    source_total: Decimal | None
    our_total: Decimal
    customs_ours: Decimal
    trucking_ours: Decimal
    evidence: tuple[VerifiedEvidence, ...]


@dataclass
class FallbackOutcome:
    called: bool = False
    column_mappings: dict[str, VerifiedColumnMapping] = field(default_factory=dict)
    failed_columns: dict[str, str] = field(default_factory=dict)
    row_amounts: dict[tuple[int, str], VerifiedScalar] = field(default_factory=dict)
    row_currencies: dict[int, VerifiedScalar] = field(default_factory=dict)
    row_currencies_not_specified: set[int] = field(default_factory=set)
    row_private_fees: dict[tuple[int, str], VerifiedPrivateFeeAllocation] = field(default_factory=dict)
    row_trucking_allocations: dict[int, list[VerifiedTruckingAllocation]] = field(default_factory=dict)
    readback_failures: list[tuple[int, str, str]] = field(default_factory=list)
    service_error: str | None = None


# ---------------------------------------------------------------------------
# Prompt Building & Response Parsing
# ---------------------------------------------------------------------------

def build_fallback_prompt(
    *,
    source_key: str,
    relative_path: str,
    sheet_name: str,
    header_row: int,
    headers: Sequence[dict[str, str]],
    sample_rows: Sequence[dict[str, Any]],
    missing_columns: Sequence[MissingColumnTask],
    row_issues: Sequence[RowIssueTask],
) -> str:
    """Build a single batched Chinese prompt with full evidence cells and cell coordinates."""
    spec = SOURCE_SPECS[source_key]
    payload: dict[str, Any] = {
        "source_key": source_key,
        "source_fee_type": spec.fee_type_label,
        "file": display_rel_path(relative_path),
        "sheet_name": sheet_name,
        "header_row": header_row,
        "headers": list(headers),
    }
    if sample_rows:
        payload["sample_rows"] = list(sample_rows)
    if missing_columns:
        payload["missing_columns"] = [
            {
                "field_key": task.field_key,
                "expected_header": task.expected_header,
                "description": task.description,
                **(
                    {"max_col_exclusive": task.max_col_exclusive}
                    if task.max_col_exclusive is not None
                    else {}
                ),
            }
            for task in missing_columns
        ]
    if row_issues:
        payload["row_issues"] = [
            {
                "row": issue.row_number,
                "issue_types": list(issue.issue_types),
                "details": issue.details,
                "cells": list(issue.evidence_cells),
            }
            for issue in row_issues
        ]

    instructions = (
        "你是《物流费用汇总》的明细读取复核助手。请只根据下方提供的表格表头与单元格原文完成判断，"
        "严格遵守以下规则：\n"
        "1. 只能从提供的单元格原文读取或按明确依据判断，严禁猜测、编造或替经办人做决定。\n"
        "2. 返回的每一项列映射、金额、币种、拖车分摊或私付杂费归属，都必须附带对应的"
        "单元格坐标（cell）和从该格原文逐字摘录的依据文本（quote），供程序回读核对。\n"
        "3. 对于“币种”格空着（issue_types 含 \"currency\"）的行：本行其他格写明了币种的，返回币种和引文，"
        "币种代码、中文名、符号都算；都没写的，返回“没写”。JSON 中明确没写币种时返回 "
        '{"status": "not_specified", "value": "没写"}（也兼容 {"status": "resolved", "value": "没写"}）；'
        '只有在无法判断是否写明币种时才返回 status="unresolved"。\n'
        "4. 对于拖车“私付杂费”，必须根据本行费用列、分摊说明、对应费用／付款说明、备注、金额出处中的"
        "明确收费名称或文字依据判断归入“报关费”还是“拖车/运输”；若只有收款账户名称或“待指定账户的金额”"
        "而没有任何费用类别依据，必须返回 status=\"unresolved\"。\n"
        "5. 若某缺失列在表头中确实不存在对应列（不得用“原单金额”“支付金额”冒充“本行我方承担额（原币）”），"
        "必须返回 status=\"unresolved\"。\n"
        "6. 严禁拆分一格内的多个 Invoice。\n"
        "7. 请仅返回一个合法的 JSON 对象，结构如下：\n"
        "{\n"
        '  "column_mappings": {\n'
        '    "<field_key>": {"status": "resolved|unresolved", "cell": "K6", "header": "实际表头", "quote": "原格文本"}\n'
        "  },\n"
        '  "row_resolutions": {\n'
        '    "<row_number>": {\n'
        '      "our_amount": {"status": "resolved|unresolved", "value": "180", "cell": "K7", "quote": "180元"},\n'
        '      "source_amount": {"status": "resolved|unresolved", "value": "222", "cell": "J7", "quote": "222元"},\n'
        '      "currency": {"status": "resolved|not_specified|unresolved", "value": "USD或没写", "cell": "J7", "quote": "USD 40"},\n'
        '      "private_fee_allocations": [\n'
        '        {"currency": "CNY", "status": "resolved|unresolved", "customs_ours": "50", "trucking_ours": "0", '
        '"evidence": [{"cell": "Y7", "quote": "私付杂费 50 属报关"}]}\n'
        "      ],\n"
        '      "trucking_allocations": [\n'
        '        {"currency": "CNY", "status": "resolved|unresolved", "source_total": "928", "our_total": "828", '
        '"customs_ours": "200", "trucking_ours": "628", "evidence": [{"cell": "AV7", "quote": "..."}]}\n'
        "      ]\n"
        "    }\n"
        "  }\n"
        "}\n\n"
        "输入数据 JSON：\n"
    )
    return instructions + json.dumps(payload, ensure_ascii=False, indent=2)


def _extract_json_object(content: str) -> dict[str, Any]:
    text = content.strip()
    if text.startswith("```"):
        text = re.sub(r"^```[a-zA-Z0-9_-]*\s*", "", text)
        text = re.sub(r"\s*```$", "", text)
    parsed = json.loads(text)
    if not isinstance(parsed, dict):
        raise ValueError("LLM response is not a JSON object")
    return parsed


def _invoke_ai_service(ai_service: object, prompt: str) -> dict[str, Any]:
    request = AITextRequest(
        prompt=prompt,
        reasoning_effort="low",
        model_role="primary",
    )
    if hasattr(ai_service, "generate_text"):
        response = ai_service.generate_text(request)
    elif callable(ai_service):
        response = ai_service(request)
    else:
        raise TypeError("ai_service must implement generate_text() or be callable")

    if isinstance(response, Mapping):
        return dict(response)
    content = getattr(response, "content", response)
    if isinstance(content, Mapping):
        return dict(content)
    if not isinstance(content, str):
        raise ValueError("AI service response content must be a JSON string or mapping")
    return _extract_json_object(content)


# ---------------------------------------------------------------------------
# Strict Read-Back Verification
# ---------------------------------------------------------------------------

def _verify_evidence_list(
    grid: SheetGrid,
    raw_evidence: object,
    *,
    expected_row: int,
    header_row: int,
) -> tuple[tuple[VerifiedEvidence, ...], str | None]:
    """Verify every {cell, quote} evidence entry against the loaded sheet.

    Returns ``VerifiedEvidence(header_text, quote)`` derived directly from the
    loaded worksheet (never exposing Excel cell coordinates or model free text).
    """
    if isinstance(raw_evidence, Mapping):
        items: list[Any] = [raw_evidence]
    elif isinstance(raw_evidence, list):
        items = raw_evidence
    else:
        return (), "missing_evidence"

    if not items:
        return (), "missing_evidence"

    verified: list[VerifiedEvidence] = []
    for item in items:
        if not isinstance(item, Mapping):
            return (), "invalid_format"
        cell_ref = item.get("cell")
        quote = item.get("quote")
        if not isinstance(quote, str) or not quote.strip():
            return (), "missing_evidence"
        parsed = grid.parse_coord(cell_ref)
        if parsed is None:
            return (), "coord_not_found"
        row_idx, col_idx = parsed
        if row_idx != expected_row:
            return (), "wrong_row"
        if grid.is_uncached_formula(row_idx, col_idx) or grid.is_excel_error(row_idx, col_idx):
            return (), "formula_unusable"
        actual_text = grid.cell_text(row_idx, col_idx)
        if not verify_quote_in_cell(actual_text, quote):
            return (), "quote_mismatch"
        header_text = normalize_header(grid.value(header_row, col_idx))
        verified.append(VerifiedEvidence(header_text=header_text, quote=quote.strip()))
    return tuple(verified), None


def _verify_scalar_cell(
    grid: SheetGrid,
    item: Mapping[str, Any],
    *,
    expected_row: int,
) -> tuple[tuple[int, int, str, str], str | None]:
    """Resolve and verify a scalar item's cell coordinate & quote on ``expected_row``."""
    cell_ref = item.get("cell")
    quote = item.get("quote")
    if not isinstance(quote, str) or not quote.strip():
        return (0, 0, "", ""), "missing_evidence"
    parsed = grid.parse_coord(cell_ref)
    if parsed is None:
        return (0, 0, "", ""), "coord_not_found"
    row_idx, col_idx = parsed
    if row_idx != expected_row:
        return (0, 0, "", ""), "wrong_row"
    if grid.is_uncached_formula(row_idx, col_idx) or grid.is_excel_error(row_idx, col_idx):
        return (0, 0, "", ""), "formula_unusable"
    actual_text = grid.cell_text(row_idx, col_idx)
    if not verify_quote_in_cell(actual_text, quote):
        return (0, 0, "", ""), "quote_mismatch"
    return (row_idx, col_idx, actual_text, quote.strip()), None


def _format_model_unconfirmed_reason(item_label: str, err_code: str) -> str:
    """Turn internal read-back check codes into plain Chinese for operators (T3 C4)."""
    if err_code == "quote_mismatch":
        return f"模型给出的依据和原表对不上，没能确认{item_label}"
    if err_code == "missing_evidence":
        return f"模型没有给出原表依据，没能确认{item_label}"
    if err_code == "invalid_format":
        return f"模型给出的依据格式不对，没能确认{item_label}"
    if err_code == "coord_not_found":
        return f"模型给出的位置在原表里找不到，没能确认{item_label}"
    if err_code == "wrong_row":
        return f"模型给出的依据不在这一行，没能确认{item_label}"
    if err_code == "formula_unusable":
        return f"原表依据格是公式且没保存计算结果，没能确认{item_label}"
    return f"模型给出的依据和原表对不上，没能确认{item_label}"


def _verify_amount_grounding(actual_text: str, quote: str, value: Decimal) -> bool:
    """Confirm that the returned Decimal actually appears in quote or actual_text."""
    nums_quote = extract_numbers_from_text(quote)
    if any(n == value for n in nums_quote):
        return True
    nums_cell = extract_numbers_from_text(actual_text)
    if any(n == value for n in nums_cell):
        return True
    return False


def _normalize_row_resolutions(raw_resolutions: object) -> dict[int, Mapping[str, Any]]:
    result: dict[int, Mapping[str, Any]] = {}
    if isinstance(raw_resolutions, Mapping):
        for key, value in raw_resolutions.items():
            if not isinstance(value, Mapping):
                continue
            try:
                row_no = int(str(key).strip())
            except ValueError:
                continue
            result[row_no] = value
    elif isinstance(raw_resolutions, list):
        for item in raw_resolutions:
            if not isinstance(item, Mapping):
                continue
            row_val = item.get("row") or item.get("row_number")
            try:
                row_no = int(str(row_val).strip())
            except (TypeError, ValueError):
                continue
            result[row_no] = item
    return result


def resolve_file_fallback(
    grid: SheetGrid,
    *,
    source_key: str,
    relative_path: str,
    header_row: int,
    missing_columns: Sequence[MissingColumnTask],
    row_issues: Sequence[RowIssueTask],
    existing_mapped_cols: set[int] | None = None,
    sample_rows: Sequence[dict[str, Any]] = (),
    ai_service: object | None = None,
    expected_private_ours: Mapping[tuple[int, str], Decimal] | None = None,
    expected_our_totals: Mapping[tuple[int, str], Decimal] | None = None,
) -> FallbackOutcome:
    """Execute at most ONE batched LLM call for a problematic file and strictly verify all results."""
    outcome = FallbackOutcome(called=False)
    if not missing_columns and not row_issues:
        return outcome
    if ai_service is None:
        return outcome

    headers_payload: list[dict[str, str]] = []
    for col_idx in range(1, grid.max_col + 1):
        h_text = normalize_header(grid.value(header_row, col_idx))
        if h_text:
            headers_payload.append(
                {
                    "col": get_column_letter(col_idx),
                    "cell": grid.coord(header_row, col_idx),
                    "text": h_text,
                }
            )

    prompt = build_fallback_prompt(
        source_key=source_key,
        relative_path=relative_path,
        sheet_name=grid.sheet_name,
        header_row=header_row,
        headers=headers_payload,
        sample_rows=sample_rows,
        missing_columns=missing_columns,
        row_issues=row_issues,
    )

    outcome.called = True
    try:
        parsed = _invoke_ai_service(ai_service, prompt)
    except Exception as exc:
        # Never swallow user cancellation or fatal interpreter interrupts
        if exc.__class__.__name__ == "RunInputCancelled":
            raise
        outcome.service_error = "模型这次没能返回可用结果"
        return outcome

    used_cols: set[int] = set(existing_mapped_cols or ())

    # 1. Verify column mappings
    raw_col_map = parsed.get("column_mappings")
    if not isinstance(raw_col_map, Mapping):
        raw_col_map = {}

    for task in missing_columns:
        entry = raw_col_map.get(task.field_key)
        if not isinstance(entry, Mapping):
            continue
        status = str(entry.get("status", "resolved")).strip().lower()
        if status != "resolved":
            continue
        cell_ref = entry.get("cell")
        header_claim = normalize_header(entry.get("header"))
        quote_claim = entry.get("quote") or header_claim
        parsed_coord = grid.parse_coord(cell_ref)
        if parsed_coord is None:
            outcome.failed_columns[task.field_key] = "模型给出的表头位置在原表里找不到"
            continue
        row_idx, col_idx = parsed_coord
        if row_idx != header_row:
            outcome.failed_columns[task.field_key] = "模型给出的位置不在表头行"
            continue
        if task.max_col_exclusive is not None and col_idx >= task.max_col_exclusive:
            outcome.failed_columns[task.field_key] = "模型指到了出货记录区，不是业务列"
            continue
        actual_header = normalize_header(grid.value(header_row, col_idx))
        if not actual_header:
            outcome.failed_columns[task.field_key] = "模型指的表头格是空的"
            continue
        if actual_header in task.disallowed_headers or col_idx in used_cols:
            outcome.failed_columns[task.field_key] = "模型指的列和其他已知列重复"
            continue
        if header_claim and actual_header != header_claim:
            outcome.failed_columns[task.field_key] = "模型给出的表头名称和原表对不上"
            continue
        if isinstance(quote_claim, str) and quote_claim.strip():
            raw_cell_text = grid.cell_text(header_row, col_idx)
            if not verify_quote_in_cell(raw_cell_text, quote_claim) and normalize_header(quote_claim) != actual_header:
                outcome.failed_columns[task.field_key] = "模型给出的表头依据和原表对不上"
                continue
        used_cols.add(col_idx)
        outcome.column_mappings[task.field_key] = VerifiedColumnMapping(
            field_key=task.field_key,
            col_index=col_idx,
            header_text=actual_header,
        )

    # 2. Verify row-level resolutions
    row_resolutions = _normalize_row_resolutions(parsed.get("row_resolutions"))
    expected_private_ours = expected_private_ours or {}
    expected_our_totals = expected_our_totals or {}

    for issue in row_issues:
        row_no = issue.row_number
        res = row_resolutions.get(row_no)
        if not isinstance(res, Mapping):
            continue

        # 2a. Scalar amounts (our_amount, source_amount)
        for amount_field in ("our_amount", "source_amount"):
            if amount_field not in issue.issue_types:
                continue
            item = res.get(amount_field)
            if not isinstance(item, Mapping):
                continue
            if str(item.get("status", "resolved")).strip().lower() != "resolved":
                continue
            val = parse_decimal(normalize_minus(str(item.get("value", ""))))
            if val is None:
                outcome.readback_failures.append(
                    (row_no, amount_field, "模型给出的金额不是数字，没能确认金额")
                )
                continue
            (_, col_idx, actual_text, quote), err = _verify_scalar_cell(
                grid, item, expected_row=row_no
            )
            if err is not None:
                outcome.readback_failures.append(
                    (row_no, amount_field, _format_model_unconfirmed_reason("金额", err))
                )
                continue
            if not _verify_amount_grounding(actual_text, quote, val):
                outcome.readback_failures.append(
                    (row_no, amount_field, "模型给出的金额和原表内容对不上，没能确认金额")
                )
                continue
            outcome.row_amounts[(row_no, amount_field)] = VerifiedScalar(
                value=val,
                header_text=normalize_header(grid.value(header_row, col_idx)),
                quote=quote,
            )

        # 2b. Currency (T2-B1: model returns currency+quote verified against cell, or explicit "没写")
        if "currency" in issue.issue_types:
            item = res.get("currency")
            if isinstance(item, str):
                if nfc_text(item).strip() in _CURRENCY_NOT_SPECIFIED_VALUES:
                    outcome.row_currencies_not_specified.add(row_no)
            elif isinstance(item, Mapping):
                status_raw = nfc_text(item.get("status", "resolved")).strip().lower()
                val_text = nfc_text(item.get("value")).strip()
                if status_raw in _CURRENCY_NOT_SPECIFIED_STATUSES:
                    if not val_text or val_text in _CURRENCY_NOT_SPECIFIED_VALUES or val_text.lower() in (
                        "not_specified",
                        "none",
                        "null",
                    ):
                        outcome.row_currencies_not_specified.add(row_no)
                    else:
                        outcome.readback_failures.append(
                            (row_no, "currency", "模型给出的币种结果前后矛盾，没能确认币种")
                        )
                elif status_raw == "resolved":
                    if val_text in _CURRENCY_NOT_SPECIFIED_VALUES:
                        outcome.row_currencies_not_specified.add(row_no)
                    else:
                        curr = normalize_currency_extended(item.get("value"), known_only=True)
                        if not curr:
                            outcome.readback_failures.append(
                                (row_no, "currency", "模型给出的币种认不出，没能确认币种")
                            )
                        else:
                            (_, col_idx, _actual_text, quote), err = _verify_scalar_cell(
                                grid, item, expected_row=row_no
                            )
                            if err is not None:
                                outcome.readback_failures.append(
                                    (row_no, "currency", _format_model_unconfirmed_reason("币种", err))
                                )
                            else:
                                outcome.row_currencies[row_no] = VerifiedScalar(
                                    value=curr,
                                    header_text=normalize_header(grid.value(header_row, col_idx)),
                                    quote=quote,
                                )

        # 2c. Trucking private_fee_allocations
        if "private_fee" in issue.issue_types:
            raw_priv_list = res.get("private_fee_allocations")
            if isinstance(raw_priv_list, Mapping):
                raw_priv_list = [raw_priv_list]
            if isinstance(raw_priv_list, list):
                for item in raw_priv_list:
                    if not isinstance(item, Mapping):
                        continue
                    cur = normalize_currency_extended(item.get("currency"))
                    if not cur:
                        continue
                    if str(item.get("status", "resolved")).strip().lower() != "resolved":
                        continue
                    customs_ours = parse_decimal(normalize_minus(str(item.get("customs_ours", ""))))
                    trucking_ours = parse_decimal(normalize_minus(str(item.get("trucking_ours", ""))))
                    if customs_ours is None or trucking_ours is None:
                        outcome.readback_failures.append(
                            (row_no, f"private_fee:{cur}", "模型给出的私付杂费金额不是数字，没能确认归属")
                        )
                        continue
                    ev_source = item.get("evidence")
                    if ev_source is None and item.get("cell"):
                        ev_source = [{"cell": item.get("cell"), "quote": item.get("quote", "")}]
                    evidence, err = _verify_evidence_list(
                        grid, ev_source, expected_row=row_no, header_row=header_row
                    )
                    if err is not None:
                        outcome.readback_failures.append(
                            (row_no, f"private_fee:{cur}", _format_model_unconfirmed_reason("私付杂费归属", err))
                        )
                        continue
                    expected_sum = expected_private_ours.get((row_no, cur))
                    if expected_sum is not None and (customs_ours + trucking_ours) != expected_sum:
                        outcome.readback_failures.append(
                            (row_no, f"private_fee:{cur}", "模型给出的私付杂费金额加起来和原表分摊说明对不上，没能确认归属")
                        )
                        continue
                    outcome.row_private_fees[(row_no, cur)] = VerifiedPrivateFeeAllocation(
                        currency=cur,
                        customs_ours=customs_ours,
                        trucking_ours=trucking_ours,
                        evidence=evidence,
                    )

        # 2d. Trucking full allocation fallback (when 分摊说明 was altered/unparseable)
        if "trucking_allocation" in issue.issue_types:
            raw_alloc_list = res.get("trucking_allocations")
            if isinstance(raw_alloc_list, Mapping):
                raw_alloc_list = [raw_alloc_list]
            if isinstance(raw_alloc_list, list):
                verified_allocs: list[VerifiedTruckingAllocation] = []
                any_failed = False
                for item in raw_alloc_list:
                    if not isinstance(item, Mapping):
                        continue
                    if str(item.get("status", "resolved")).strip().lower() != "resolved":
                        any_failed = True
                        continue
                    cur = normalize_currency_extended(item.get("currency"))
                    our_total = parse_decimal(normalize_minus(str(item.get("our_total", ""))))
                    customs_ours = parse_decimal(normalize_minus(str(item.get("customs_ours", ""))))
                    trucking_ours = parse_decimal(normalize_minus(str(item.get("trucking_ours", ""))))
                    src_total = parse_decimal(normalize_minus(str(item.get("source_total", "")))) if item.get("source_total") not in (None, "") else None
                    if not cur or our_total is None or customs_ours is None or trucking_ours is None:
                        outcome.readback_failures.append(
                            (row_no, "trucking_allocation", "模型给出的分摊金额不完整，没能确认分摊")
                        )
                        any_failed = True
                        continue
                    ev_source = item.get("evidence")
                    if ev_source is None and item.get("cell"):
                        ev_source = [{"cell": item.get("cell"), "quote": item.get("quote", "")}]
                    evidence, err = _verify_evidence_list(
                        grid, ev_source, expected_row=row_no, header_row=header_row
                    )
                    if err is not None:
                        outcome.readback_failures.append(
                            (row_no, "trucking_allocation", _format_model_unconfirmed_reason("拖车分摊", err))
                        )
                        any_failed = True
                        continue
                    if (customs_ours + trucking_ours) != our_total:
                        outcome.readback_failures.append(
                            (row_no, "trucking_allocation", "模型给出的报关费和拖车费加起来和我方承担合计对不上，没能确认分摊")
                        )
                        any_failed = True
                        continue
                    expected_tot = expected_our_totals.get((row_no, cur))
                    if expected_tot is not None and our_total != expected_tot:
                        outcome.readback_failures.append(
                            (row_no, "trucking_allocation", "模型给出的我方金额合计和原表“我方承担合计”对不上，没能确认分摊")
                        )
                        any_failed = True
                        continue
                    verified_allocs.append(
                        VerifiedTruckingAllocation(
                            currency=cur,
                            source_total=src_total,
                            our_total=our_total,
                            customs_ours=customs_ours,
                            trucking_ours=trucking_ours,
                            evidence=evidence,
                        )
                    )
                if verified_allocs and not any_failed:
                    outcome.row_trucking_allocations[row_no] = verified_allocs

    return outcome
