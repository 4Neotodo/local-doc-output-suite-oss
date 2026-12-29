"""Four-source upstream detail Excel readers with deterministic parsing,
trucking private-fee three-step logic, and per-file batched LLM fallback.

Implements Spec §2, §4, §6, §7, §9 and Plan §2.3, §7 using openpyxl only
(no Office automation, 0 LLM calls on standard workbooks).
"""

from __future__ import annotations

import re
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal
from typing import Any

from .llm_fallback import (
    FallbackOutcome,
    MissingColumnTask,
    RowIssueTask,
    SheetGrid,
    VerifiedColumnMapping,
    VerifiedEvidence,
    VerifiedPrivateFeeAllocation,
    cell_value_to_text,
    normalize_currency_extended,
    normalize_header,
    normalize_minus,
    resolve_file_fallback,
)
from .models import (
    ArchiveFileEntry,
    CAT_CUSTOMS_FEE,
    CAT_FREIGHT_FORWARDER,
    CAT_INLAND_FREIGHT,
    CAT_TRUCKING_TRANSPORT,
    FileReadResult,
    INCLUSION_INCLUDED,
    INCLUSION_MULTI_INVOICE,
    INCLUSION_NO_INVOICE,
    INCLUSION_PENDING,
    NOTICE_LEVEL_GENERAL,
    NOTICE_LEVEL_IMPORTANT,
    SHIPMENT_GROUP_PREFIX,
    SOURCE_FREIGHT_FORWARDER,
    SOURCE_INDEPENDENT_CUSTOMS,
    SOURCE_INLAND,
    SOURCE_SPECS,
    SOURCE_TRUCKING,
    SourceSpec,
    SummaryNotice,
    SummaryRow,
    canonical_decimal_str,
    display_rel_path,
    empty_category_amounts,
    format_source_display,
    is_cny_currency,
    nfc_text,
    normalize_invoice_text,
    normalize_rel_path,
    parse_decimal,
    parse_single_iso_date,
)


# ---------------------------------------------------------------------------
# Column Spec & Pattern Definitions
# ---------------------------------------------------------------------------

@dataclass(frozen=True, slots=True)
class _ColumnSpec:
    field_key: str
    expected_header: str
    role: str  # "blocking" | "our_amount" | "loading_date" | "optional"
    description: str
    alt_headers: tuple[str, ...] = ()
    disallowed_headers: frozenset[str] = frozenset()


_FREIGHT_COLUMNS: tuple[_ColumnSpec, ...] = (
    _ColumnSpec("invoice", "销售 Invoice", "blocking", "记录销售 Invoice 发票号的列"),
    _ColumnSpec("currency", "币种", "blocking", "记录本行费用币种的列（如 CNY、USD）"),
    _ColumnSpec("fee_category", "费用归类", "blocking", "记录本行费用属于“报关”还是“非报关”的列"),
    _ColumnSpec(
        "our_amount",
        "本行我方承担额（原币）",
        "our_amount",
        "记录本行我方实际承担原币金额的列（注意：不要把“原单金额”“支付金额”“原单合计”当作本列；若表中确实缺本列须返回 unresolved）",
        disallowed_headers=frozenset({"原单金额", "支付金额", "原单合计", "单价", "数量／比例"}),
    ),
    _ColumnSpec("loading_date", "出货记录｜装柜时间", "loading_date", "记录对应出货装柜日期或装柜时间的列"),
    _ColumnSpec("source_amount", "原单金额", "optional", "原单上的收费金额列"),
    _ColumnSpec("fee_name", "收费名称", "optional", "收费项目名称列"),
    _ColumnSpec("pi_order", "PI", "optional", "PI／订单号列"),
    _ColumnSpec("original_doc", "原文件名", "optional", "原始货代单据文件名列"),
    _ColumnSpec("original_loc", "原件位置", "optional", "原件位置列"),
    _ColumnSpec("ref_no", "货代单据号／参考号", "optional", "货代单据号／参考号列"),
    _ColumnSpec("shipment_row", "出货记录｜行号", "optional", "对应出货记录行号列"),
)

_TRUCKING_FEE_HEADERS: tuple[str, ...] = (
    "拖车费",
    "过磅费",
    "报关费",
    "打单／约柜费",
    "杂费",
    "其他费用金额",
)

_TRUCKING_COLUMNS: tuple[_ColumnSpec, ...] = (
    _ColumnSpec("invoice", "发票号（销售 Invoice）", "blocking", "记录销售 Invoice 发票号的列"),
    _ColumnSpec("currency", "币种", "blocking", "记录本行涉及币种的列"),
    _ColumnSpec(
        "allocation_note",
        "分摊说明",
        "our_amount",
        "记录报关/非报关/私付杂费各范围原费、我方和差额的分摊说明列",
    ),
    _ColumnSpec(
        "our_total",
        "我方承担合计",
        "our_amount",
        "记录本行我方承担合计金额的列（注意：不要把“原费合计”“账单小计”当作本列）",
        disallowed_headers=frozenset({"原费合计", "账单小计", "差额"}),
    ),
    _ColumnSpec("loading_date", "装柜日期", "loading_date", "记录装柜日期的列"),
    _ColumnSpec("source_total", "原费合计", "optional", "原费合计列"),
    _ColumnSpec("pi_order", "订单号", "optional", "订单号／PI列"),
    _ColumnSpec("period", "账期", "optional", "账期列"),
    _ColumnSpec("original_doc", "原文件名", "optional", "原账单文件名列"),
    _ColumnSpec("original_loc", "原件位置", "optional", "原件位置列"),
    _ColumnSpec("payment_note", "对应费用／付款说明", "optional", "对应费用／付款说明列"),
    _ColumnSpec("remarks", "备注", "optional", "备注列"),
    _ColumnSpec(
        "amount_source",
        "金额出处",
        "optional",
        "费用金额出处列",
        alt_headers=("费用金额出处",),
    ),
    _ColumnSpec("other_info", "其他信息", "optional", "其他信息列"),
    _ColumnSpec("ship_status", "出货记录对应情况", "optional", "出货记录对应情况列"),
    _ColumnSpec("shipment_row", "出货记录｜行号", "optional", "出货记录行号列"),
    _ColumnSpec("subtotal", "账单小计", "optional", "账单小计列"),
    _ColumnSpec("fee_trucking", "拖车费", "optional", "拖车费列"),
    _ColumnSpec("fee_weighing", "过磅费", "optional", "过磅费列"),
    _ColumnSpec("fee_customs", "报关费", "optional", "报关费列"),
    _ColumnSpec("fee_booking", "打单／约柜费", "optional", "打单／约柜费列"),
    _ColumnSpec("fee_misc", "杂费", "optional", "杂费列"),
    _ColumnSpec("fee_other", "其他费用金额", "optional", "其他费用金额列"),
)

_CUSTOMS_COLUMNS: tuple[_ColumnSpec, ...] = (
    _ColumnSpec("invoice", "发票号（销售 Invoice）", "blocking", "记录销售 Invoice 发票号的列"),
    _ColumnSpec("currency", "币种", "blocking", "记录本行费用币种的列"),
    _ColumnSpec(
        "our_amount",
        "本行请款金额",
        "our_amount",
        "记录本行请款金额的列（注意：不要把“原单金额”当作本列；若表中确实缺本列须返回 unresolved）",
        disallowed_headers=frozenset({"原单金额", "报关费", "税点／税额", "港杂费", "其他费用金额"}),
    ),
    _ColumnSpec("loading_date", "装柜日期", "loading_date", "记录装柜日期的列"),
    _ColumnSpec("source_amount", "原单金额", "optional", "原单金额列"),
    _ColumnSpec("customs_fee", "报关费", "optional", "报关费构成列"),
    _ColumnSpec("tax_fee", "税点／税额", "optional", "税点／税额构成列"),
    _ColumnSpec("port_fee", "港杂费", "optional", "港杂费构成列"),
    _ColumnSpec("other_fee", "其他费用金额", "optional", "其他费用金额构成列"),
    _ColumnSpec("pi_order", "订单号", "optional", "订单号列"),
    _ColumnSpec("period", "账期", "optional", "账期列"),
    _ColumnSpec("other_info", "其他信息", "optional", "其他信息列"),
    _ColumnSpec("remarks", "备注", "optional", "备注列"),
    _ColumnSpec("original_doc", "原文件名", "optional", "原文件名列"),
    _ColumnSpec("original_loc", "原件位置", "optional", "原件位置列"),
    _ColumnSpec("shipment_row", "出货记录｜行号", "optional", "出货记录行号列"),
)

_INLAND_COLUMNS: tuple[_ColumnSpec, ...] = (
    _ColumnSpec("invoice", "发票号", "blocking", "记录销售发票号的列（仅限“原表行号”左侧业务列）"),
    _ColumnSpec("our_amount", "金额（按报价）", "our_amount", "记录报销金额的列（仅限“原表行号”左侧业务列）"),
    _ColumnSpec("loading_date", "日期（按装柜日期）", "loading_date", "记录装柜日期的列（仅限“原表行号”左侧业务列）"),
    _ColumnSpec("pi_order", "PI号", "optional", "PI号列"),
    _ColumnSpec("fee_detail", "费用发生明细（按SO）", "optional", "费用发生明细列"),
    _ColumnSpec("fee_type", "费用类型（按拖车）", "optional", "费用类型列"),
    _ColumnSpec("sales", "销售", "optional", "销售列"),
)

# Regex patterns
_MULTI_INV_HARD_SPLIT_RE = re.compile(r"[\r\n、,，;；]+")
_LOAD_DATE_ROW_PREFIX_RE = re.compile(r"^第\s*\d+\s*行[：:]\s*")
_LOAD_DATE_MATCH_PREFIX_RE = re.compile(r"^(?:已对应|可能对应)[（(][^）)]*[）)][：:]\s*")
_DATE_YMD_RE = re.compile(r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:\s+\d{1,2}:\d{2}(?::\d{2})?)?$")
_SHIP_ROW_LINE_RE = re.compile(r"^第\s*(\d+)\s*行$")
_SHIP_ROW_IN_TEXT_RE = re.compile(r"出货记录第\s*(\d+)\s*行")
_ORIGIN_FROM_OTHER_RE = re.compile(r"来源[：:]\s*《([^》]+)》(.*)")
_INLAND_MONTH_RE = re.compile(r"费用所属年月[：:]\s*(.+)")
_INLAND_SOURCE_RE = re.compile(r"数据来源[：:].*?《([^》]+)》")
_YEAR_MONTH_PARSE_RE = re.compile(r"(\d{4})\s*(?:年|[-/.]?)\s*(0?[1-9]|1[0-2])\s*月?")
_SUMMARY_ROW_PREFIXES: tuple[str, ...] = (
    "金额合计",
    "已知金额合计",
    "合计",
    "小计",
    "总计",
    "本批合计",
    "明细共",
    "重要提示",
    "一般提示",
    "说明",
    "注：",
    "本批次概览",
    "原单收费行",
    "业务记录",
    "原单数",
)
_CURRENCY_TOTAL_ROW_RE = re.compile(r"^[A-Z]{3}\s*合计$")

_CURRENCY_AMOUNT_LEFT_RE = re.compile(
    r"^(?P<cur>[A-Za-z]{3}|人民币元|人民币|RMB|美元|美金|港币|港元|欧元|日元|日币|英镑|韩元|韩币|澳元|加元|新加坡元|新币|新台币|台币|泰铢|越南盾|US\$|HK\$|NT\$|AU\$|CA\$|SG\$|NZ\$|[¥￥$€£₩฿₫₱₹₽])\s*"
    r"(?P<amt>[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?)$"
)
_CURRENCY_AMOUNT_RIGHT_RE = re.compile(
    r"^(?P<amt>[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?)\s*"
    r"(?P<cur>[A-Za-z]{3}|人民币元|人民币|RMB|美元|美金|港币|港元|欧元|日元|日币|英镑|韩元|韩币|澳元|加元|新加坡元|新币|新台币|台币|泰铢|越南盾|元)$"
)
_SCOPE_LINE_RE = re.compile(
    r"^\s*(?P<scope>报关|非报关|私付杂费)\s*[：:]\s*"
    r"原费\s*(?P<original>[+-]?\d[\d,]*(?:\.\d+)?)\s*[，,]\s*"
    r"我方\s*(?P<ours>[+-]?\d[\d,]*(?:\.\d+)?)"
    r"(?:\s*[，,]\s*差额\s*(?P<diff>[+-]?\d[\d,]*(?:\.\d+)?)(?:\s*[（(][^）)]*[）)])?)?"
    r"(?:\s*(?P<currency>[A-Za-z]{3}|人民币元|人民币|RMB|美元|美金|港币|港元|欧元|日元|日币|英镑|韩元|韩币|澳元|加元|新加坡元|新币|新台币|台币|泰铢|越南盾))?"
    r"(?:\s*[；;].*)?$"
)
_ANY_NEGATIVE_NUM_RE = re.compile(r"(?:^|[\s：:，,（(；;])-\s*(?:\d[\d,]*(?:\.\d+)?)")
_PRIVATE_TO_CUSTOMS_RE = re.compile(
    r"(?:私付|私账|个人账户)[^\n；;。]*报关|报关[^\n；;。]*(?:私付|私账|个人账户)"
)
_PRIVATE_TO_TRUCKING_RE = re.compile(
    r"(?:私付|私账|个人账户)[^\n；;。]*(?:拖车|非报关|运输|过磅|打单|约柜)|"
    r"(?:拖车|非报关|运输|过磅|打单|约柜)[^\n；;。]*(?:私付|私账|个人账户)"
)
_TWO_REMEDIES_TEXT = (
    "可用两种办法处理：① 用新版上游功能重跑这批，再归档替换；"
    "② 在归档目录里的这份明细补上这一列后重新汇总。"
)


# ---------------------------------------------------------------------------
# Public Entry Point
# ---------------------------------------------------------------------------

class UnreadableDetailWorkbookError(Exception):
    """Raised when an archive detail workbook cannot be opened or parsed."""


def read_detail_file(
    entry: ArchiveFileEntry,
    *,
    ai_service: object | None = None,
) -> FileReadResult:
    """Read one archive detail workbook into normalized SummaryRows & notices."""
    rel_path = normalize_rel_path(entry.relative_path)
    source_key = entry.source_key
    sha256 = entry.sha256 or ""
    if source_key not in SOURCE_SPECS:
        return FileReadResult(
            relative_path=rel_path,
            source_key=source_key,
            sha256=sha256,
            rows=(),
            notices=(
                SummaryNotice(
                    level=NOTICE_LEVEL_IMPORTANT,
                    code="UNKNOWN_SOURCE_TYPE",
                    title="无法识别的来源类别",
                    message=f"{display_rel_path(rel_path)} 不属于四个已知费用来源，未进汇总。",
                    source_display=format_source_display(rel_path),
                    source_file=rel_path,
                    category="file",
                    kind="invalid",
                ),
            ),
            skipped_into_summary=True,
            llm_calls_used=0,
        )

    spec = SOURCE_SPECS[source_key]
    try:
        grid = SheetGrid.load(entry.path, spec.sheet_name)
    except OSError:
        raise
    except Exception as exc:
        raise UnreadableDetailWorkbookError(
            f"unable to open detail workbook {rel_path}: {type(exc).__name__}"
        ) from exc

    if grid is None:
        return FileReadResult(
            relative_path=rel_path,
            source_key=source_key,
            sha256=sha256,
            rows=(),
            notices=(
                SummaryNotice(
                    level=NOTICE_LEVEL_IMPORTANT,
                    code="MISSING_WORKSHEET",
                    title="明细缺少约定工作表",
                    message=(
                        f"{display_rel_path(rel_path)} 中未找到“{spec.sheet_name}”工作表，这份明细未进汇总。"
                        "请核对归档目录里的文件是否为对应上游功能导出的正式明细。"
                    ),
                    source_display=format_source_display(rel_path, spec.sheet_name),
                    source_file=rel_path,
                    sheet_name=spec.sheet_name,
                    category="structure",
                    kind="missing",
                ),
            ),
            skipped_into_summary=True,
            llm_calls_used=0,
        )

    if source_key == SOURCE_FREIGHT_FORWARDER:
        return _read_freight_forwarder(entry, spec, grid, ai_service)
    if source_key == SOURCE_TRUCKING:
        return _read_trucking(entry, spec, grid, ai_service)
    if source_key == SOURCE_INDEPENDENT_CUSTOMS:
        return _read_independent_customs(entry, spec, grid, ai_service)
    return _read_inland(entry, spec, grid, ai_service)


# ---------------------------------------------------------------------------
# General Parsing Helpers
# ---------------------------------------------------------------------------

def detect_invoice_status(raw_val: object) -> tuple[str, str, str]:
    """Return ``(invoice_raw, invoice_for_c, status)`` where status is single|empty|multi.

    Preserves case and internal spaces (Spec §4). Recognizes multi-invoice cells
    separated by newline, 、, comma, semicolon, or slash without misclassifying
    hyphenated single invoices like ``INE-CN006-26001``.
    """
    invoice_raw = normalize_invoice_text(raw_val)
    if not invoice_raw:
        return ("", "", "empty")

    # 1. Explicit hard separators (newline, 、, comma, semicolon)
    hard_parts = [p.strip() for p in _MULTI_INV_HARD_SPLIT_RE.split(invoice_raw) if p.strip()]
    if len(hard_parts) >= 2:
        return (invoice_raw, "", "multi")

    # 2. Full-width slash
    if "／" in invoice_raw:
        fw_parts = [p.strip() for p in invoice_raw.split("／") if p.strip()]
        if len(fw_parts) >= 2:
            return (invoice_raw, "", "multi")

    # 3. Half-width slash (avoid splitting single codes like INV/2026/001)
    if "/" in invoice_raw:
        slash_parts = [p.strip() for p in invoice_raw.split("/") if p.strip()]
        if len(slash_parts) >= 2:
            if re.search(r"\s/\s", invoice_raw):
                return (invoice_raw, "", "multi")
            digit_parts = [p for p in slash_parts if any(ch.isdigit() for ch in p)]
            if len(digit_parts) >= 2 and all(
                (any(ch.isalpha() for ch in p) and any(ch.isdigit() for ch in p)) or len(p) >= 4
                for p in slash_parts
            ):
                return (invoice_raw, "", "multi")

    return (invoice_raw, invoice_raw, "single")


def parse_loading_date(raw_val: object) -> str:
    """Normalize single date to ``YYYY-MM-DD``; strip ``第 N 行：`` keeping all dates."""
    if raw_val is None:
        return ""
    if isinstance(raw_val, datetime):
        return raw_val.date().isoformat()
    if isinstance(raw_val, date):
        return raw_val.isoformat()
    text = nfc_text(raw_val).strip()
    if not text:
        return ""
    cleaned_lines: list[str] = []
    for raw_line in text.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        line = raw_line.strip()
        if not line:
            continue
        line = _LOAD_DATE_ROW_PREFIX_RE.sub("", line).strip()
        line = _LOAD_DATE_MATCH_PREFIX_RE.sub("", line).strip()
        if not line:
            continue
        m = _DATE_YMD_RE.fullmatch(line)
        if m:
            try:
                parsed = date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
                cleaned_lines.append(parsed.isoformat())
                continue
            except ValueError:
                pass
        cleaned_lines.append(line)
    return "\n".join(cleaned_lines)


def _normalize_shipment_row_val(raw_val: object) -> int | str | None:
    """Normalize ``第 2 行`` -> 2 and ``第 8 行\\n第 9 行`` -> '8\\n9'."""
    if raw_val is None:
        return None
    if type(raw_val) is int:
        return raw_val
    if isinstance(raw_val, (float, Decimal)):
        d = parse_decimal(raw_val)
        if d is not None and d == d.to_integral_value():
            return int(d)
    text = nfc_text(raw_val).strip()
    if not text:
        return None
    lines = [ln.strip() for ln in text.replace("\r\n", "\n").replace("\r", "\n").split("\n") if ln.strip()]
    nums: list[str] = []
    for ln in lines:
        m = _SHIP_ROW_LINE_RE.fullmatch(ln)
        if m:
            nums.append(m.group(1))
        elif ln.isdigit():
            nums.append(ln)
        else:
            nums.append(ln)
    if len(nums) == 1 and nums[0].isdigit():
        return int(nums[0])
    return "\n".join(nums)


def _extract_shipment_row_from_text(text: str) -> int | str | None:
    if not text:
        return None
    found = list(dict.fromkeys(_SHIP_ROW_IN_TEXT_RE.findall(nfc_text(text))))
    if not found:
        return None
    if len(found) == 1:
        return int(found[0])
    return "\n".join(found)


def _normalize_extra_scalar(val: object, *, is_date_col: bool = False) -> Any:
    """Clean cell values for storage in ``SummaryRow.extra_fields``."""
    if val is None:
        return None
    if isinstance(val, datetime):
        if val.hour == 0 and val.minute == 0 and val.second == 0 and val.microsecond == 0:
            return val.date()
        return val
    if isinstance(val, date):
        return val
    if type(val) is bool:
        return val
    if type(val) is int:
        return val
    if isinstance(val, (float, Decimal)):
        d = parse_decimal(val)
        if d is None:
            return None
        if d == d.to_integral_value():
            return int(d)
        return d
    text = nfc_text(val).strip()
    if not text:
        return None
    if is_date_col:
        d_val = parse_single_iso_date(text)
        if d_val is not None:
            return d_val
    return text


def _parse_scalar_amount(grid: SheetGrid, row: int, col: int) -> tuple[Decimal | None, str]:
    """Return ``(amount, status)``: ok | empty | uncached_formula | excel_error | text."""
    val = grid.value(row, col)
    if val is None:
        if grid.is_formula(row, col):
            return (None, "uncached_formula")
        return (None, "empty")
    if grid.is_excel_error(row, col):
        return (None, "excel_error")
    if isinstance(val, (int, float, Decimal)) and type(val) is not bool:
        d = parse_decimal(val)
        return (d, "ok") if d is not None else (None, "text")
    if isinstance(val, str):
        cleaned = normalize_minus(nfc_text(val)).strip()
        if not cleaned:
            return (None, "empty")
        d = parse_decimal(cleaned)
        if d is not None:
            return (d, "ok")
        return (None, "text")
    return (None, "text")


_DEDICATED_CURRENCY_SPLIT_RE = re.compile(r"[\r\n、,，;；/／()（）\s]+")
_INVALID_CURRENCY_ACTION_TEXT = "请改成 CNY、USD 这样的币种代码后重新汇总。"
_UNCACHED_FORMULA_REASON_MARKER = "为公式且未保存计算结果"
_UNCACHED_FORMULA_ACTION_TEXT = (
    "这一格是公式、还没有保存计算结果：请用 Excel 打开这份明细，等公式算出数字后保存，再运行汇总。"
)


def _build_pending_action_text(
    reasons: Sequence[str],
    *,
    default_action: str,
    invalid_currency: bool = False,
    invalid_fee_category: bool = False,
) -> str:
    """Build plain-Chinese action guidance for one pending row (combines formula + other reasons)."""
    has_uncached_formula = any(_UNCACHED_FORMULA_REASON_MARKER in r for r in reasons)
    non_formula_reasons = [r for r in reasons if _UNCACHED_FORMULA_REASON_MARKER not in r]
    action_parts: list[str] = []
    if has_uncached_formula:
        action_parts.append(_UNCACHED_FORMULA_ACTION_TEXT)
    if invalid_currency:
        action_parts.append(_INVALID_CURRENCY_ACTION_TEXT)
    if invalid_fee_category:
        action_parts.append("费用归类只能填‘报关’或‘非报关’，改正后重新汇总。")
    other_count = len(non_formula_reasons) - int(invalid_currency) - int(invalid_fee_category)
    if not action_parts or other_count > 0:
        action_parts.append(default_action)
    return "".join(action_parts)


def _format_invalid_currency_display(raw_text: str) -> str:
    """Format unrecognized currency cell text cleanly for single-line Chinese notices."""
    cleaned = nfc_text(raw_text).strip()
    return re.sub(r"\s*[\r\n]+\s*", " / ", cleaned)


def _parse_dedicated_currency_cell(raw_val: object) -> tuple[list[str], str]:
    """Strictly parse a dedicated ``币种`` column cell using ONLY the unified known currency table.

    Returns ``(currencies, invalid_raw_text)``:
    - Blank cell -> ``([], "")``
    - Every token recognized via ``normalize_currency_extended(..., known_only=True)``
      -> ``(deduplicated_codes, "")`` (supports multi-currency trucking cells like ``CNY\\nUSD``)
    - Non-empty cell containing any unrecognized token (e.g. ``ABC``, ``待确认``, ``CNY\\nABC``)
      -> ``([], raw_text)`` (T2-B2: pending + important notice, 0 LLM calls, 0 rate requests)
    """
    if raw_val is None:
        return ([], "")
    if isinstance(raw_val, (int, float, Decimal, date, datetime, bool)):
        raw_text = cell_value_to_text(raw_val).strip()
        return ([], raw_text) if raw_text else ([], "")
    text = nfc_text(raw_val).strip()
    if not text:
        return ([], "")
    parts = [p for p in _DEDICATED_CURRENCY_SPLIT_RE.split(text) if p]
    if not parts:
        return ([], text)
    currencies: list[str] = []
    for part in parts:
        code = normalize_currency_extended(part, known_only=True)
        if not code:
            return ([], text)
        if code not in currencies:
            currencies.append(code)
    return (currencies, "")


def _parse_currency_amount_cell(
    raw_val: object,
    row_currencies: Sequence[str],
) -> tuple[dict[str, Decimal] | None, bool, bool]:
    """Parse a trucking numeric or multi-line ``CURRENCY AMOUNT`` cell.

    Returns ``(amounts_by_currency, has_negative, is_ambiguous_or_unparseable)``.
    Empty cell -> ``({}, False, False)`` (0 in all currencies, unambiguous).
    """
    if raw_val is None:
        return ({}, False, False)
    if isinstance(raw_val, (int, float, Decimal)) and type(raw_val) is not bool:
        d = parse_decimal(raw_val)
        if d is None:
            return (None, False, True)
        has_neg = d < 0
        if len(row_currencies) == 1:
            return ({row_currencies[0]: d}, has_neg, False)
        if d == 0:
            return ({c: Decimal("0") for c in row_currencies}, False, False)
        # Multi-currency row with single plain number -> currency ambiguous
        return (None, has_neg, True)

    text = normalize_minus(nfc_text(raw_val)).strip()
    if not text:
        return ({}, False, False)

    # Check if plain numeric string
    plain = parse_decimal(text)
    if plain is not None:
        has_neg = plain < 0
        if len(row_currencies) == 1:
            return ({row_currencies[0]: plain}, has_neg, False)
        if plain == 0:
            return ({c: Decimal("0") for c in row_currencies}, False, False)
        return (None, has_neg, True)

    # Multi-line "CNY 200.00\nUSD 10.00"
    totals: dict[str, Decimal] = {}
    has_neg = bool(_ANY_NEGATIVE_NUM_RE.search(text))
    for raw_line in text.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        line = raw_line.strip()
        if not line:
            continue
        m = _CURRENCY_AMOUNT_LEFT_RE.fullmatch(line) or _CURRENCY_AMOUNT_RIGHT_RE.fullmatch(line)
        if not m:
            return (None, has_neg, True)
        cur = normalize_currency_extended(m.group("cur"), known_only=True)
        amt = parse_decimal(m.group("amt"))
        if not cur or amt is None:
            return (None, has_neg, True)
        if amt < 0:
            has_neg = True
        totals[cur] = totals.get(cur, Decimal("0")) + amt
    return (totals, has_neg, False)


def _match_headers(
    grid: SheetGrid,
    header_row: int,
    col_specs: Sequence[_ColumnSpec],
    *,
    max_col_exclusive: int | None = None,
) -> tuple[dict[str, int], dict[int, str]]:
    """Match exact normalized headers on ``header_row``.

    Returns ``(field_key -> col_idx, col_idx -> normalized_header)``.
    """
    end_col = (max_col_exclusive - 1) if max_col_exclusive is not None else grid.max_col
    end_col = min(end_col, grid.max_col)
    col_headers: dict[int, str] = {}
    header_to_col: dict[str, int] = {}
    for c in range(1, end_col + 1):
        norm = normalize_header(grid.value(header_row, c))
        if norm:
            col_headers[c] = norm
            header_to_col.setdefault(norm, c)

    matched: dict[str, int] = {}
    for spec in col_specs:
        if spec.expected_header in header_to_col:
            matched[spec.field_key] = header_to_col[spec.expected_header]
            continue
        for alt in spec.alt_headers:
            if alt in header_to_col:
                matched[spec.field_key] = header_to_col[alt]
                break
    return matched, col_headers


def _build_missing_column_tasks(
    col_specs: Sequence[_ColumnSpec],
    matched: Mapping[str, int],
    *,
    max_col_exclusive: int | None = None,
) -> list[MissingColumnTask]:
    tasks: list[MissingColumnTask] = []
    for spec in col_specs:
        if spec.role == "optional":
            continue
        if spec.field_key in matched:
            continue
        tasks.append(
            MissingColumnTask(
                field_key=spec.field_key,
                expected_header=spec.expected_header,
                description=spec.description,
                max_col_exclusive=max_col_exclusive,
                disallowed_headers=spec.disallowed_headers,
            )
        )
    return tasks


def _build_sample_rows_payload(
    grid: SheetGrid,
    header_row: int,
    data_rows: Sequence[int],
    *,
    max_col_exclusive: int | None = None,
    limit: int = 5,
) -> list[dict[str, Any]]:
    end_col = min(
        (max_col_exclusive - 1) if max_col_exclusive is not None else grid.max_col,
        grid.max_col,
    )
    samples: list[dict[str, Any]] = []
    for r in data_rows[:limit]:
        cells: list[dict[str, str]] = []
        for c in range(1, end_col + 1):
            txt = grid.cell_text(r, c)
            if txt:
                cells.append(
                    {
                        "cell": grid.coord(r, c),
                        "header": normalize_header(grid.value(header_row, c)),
                        "text": txt,
                    }
                )
        if cells:
            samples.append({"row": r, "cells": cells})
    return samples


def _collect_row_evidence_cells(
    grid: SheetGrid,
    header_row: int,
    row_number: int,
    *,
    priority_cols: Sequence[int] = (),
    max_col_exclusive: int | None = None,
) -> tuple[dict[str, str], ...]:
    """Collect all non-empty evidence cells on ``row_number`` with cell coords and headers."""
    end_col = min(
        (max_col_exclusive - 1) if max_col_exclusive is not None else grid.max_col,
        grid.max_col,
    )
    seen: set[int] = set()
    cells: list[dict[str, str]] = []

    def add_col(c: int, *, include_empty: bool = False) -> None:
        if c < 1 or c > end_col or c in seen:
            return
        seen.add(c)
        hdr = normalize_header(grid.value(header_row, c))
        txt = grid.cell_text(row_number, c)
        if txt or include_empty:
            cells.append({"cell": grid.coord(row_number, c), "header": hdr, "text": txt})

    for c in priority_cols:
        add_col(c, include_empty=True)
    for c in range(1, end_col + 1):
        hdr = normalize_header(grid.value(header_row, c))
        if hdr.startswith(SHIPMENT_GROUP_PREFIX):
            continue
        add_col(c, include_empty=False)
    return tuple(cells)


def _is_non_data_row(
    grid: SheetGrid,
    row_number: int,
    *,
    is_inland: bool = False,
    business_end_col: int | None = None,
    key_cols: Sequence[int] = (),
) -> tuple[bool, bool]:
    """Return ``(should_skip, should_stop)`` for blank/summary/footer rows (Spec §2)."""
    end_col = min(business_end_col or grid.max_col, grid.max_col)
    if is_inland:
        col1_text = normalize_header(grid.value(row_number, 1))
        for marker in ("金额合计", "已知金额合计", "合计", "总计", "小计", "明细共", "重要提示", "一般提示"):
            if col1_text == marker or col1_text.startswith(marker):
                return (True, True)
        has_any = any(
            grid.value(row_number, c) not in (None, "") or grid.is_formula(row_number, c)
            for c in range(1, end_col + 1)
        )
        return (not has_any, False)

    has_any = any(
        grid.value(row_number, c) not in (None, "")
        for c in range(1, end_col + 1)
    )
    if not has_any:
        return (True, False)

    # Check if row is a summary/subtotal/overview/notice line
    first_non_empty = ""
    for c in range(1, min(4, end_col + 1)):
        txt = normalize_header(grid.value(row_number, c))
        if txt:
            first_non_empty = txt
            break

    if first_non_empty:
        is_marker = (
            any(first_non_empty == p or first_non_empty.startswith(p) for p in _SUMMARY_ROW_PREFIXES)
            or bool(_CURRENCY_TOTAL_ROW_RE.fullmatch(first_non_empty))
        )
        if is_marker:
            # Confirm core business identity columns are empty so real rows are never dropped
            if not key_cols or all(grid.value(row_number, c) in (None, "") for c in key_cols):
                return (True, False)
    return (False, False)


def _missing_column_notice(
    entry: ArchiveFileEntry,
    spec: SourceSpec,
    missing_spec: _ColumnSpec,
    *,
    extra_reason: str = "",
) -> SummaryNotice:
    rel_path = normalize_rel_path(entry.relative_path)
    if missing_spec.role == "our_amount":
        effect = "整份明细各行按待补处理，不计入 C"
        code = "MISSING_OUR_AMOUNT_COLUMN"
    elif missing_spec.role == "loading_date":
        effect = "照常汇总，大表装柜日期留空"
        code = "MISSING_LOADING_DATE_COLUMN"
    else:
        effect = "这份明细未进汇总"
        code = "MISSING_REQUIRED_COLUMN"
    suffix = f"（{extra_reason}）" if extra_reason else ""
    msg = (
        f"{display_rel_path(rel_path)} 缺少“{missing_spec.expected_header}”列{suffix}，"
        f"{effect}。{_TWO_REMEDIES_TEXT}"
    )
    return SummaryNotice(
        level=NOTICE_LEVEL_IMPORTANT,
        code=code,
        title=f"明细缺少“{missing_spec.expected_header}”列",
        message=msg,
        action=_TWO_REMEDIES_TEXT,
        source_display=format_source_display(rel_path, spec.sheet_name),
        source_file=rel_path,
        sheet_name=spec.sheet_name,
        category="structure",
        kind="missing",
    )


def _extract_standard_extra_fields(
    grid: SheetGrid,
    spec: SourceSpec,
    row_number: int,
    *,
    llm_col_mappings: Mapping[str, VerifiedColumnMapping],
    col_specs_by_key: Mapping[str, _ColumnSpec],
) -> tuple[dict[str, Any], list[str]]:
    """Extract all source business & shipment columns into prefixed extra_fields."""
    extra: dict[str, Any] = {}
    ordered_cols: list[str] = []
    mapped_col_to_canonical: dict[int, str] = {}
    for field_key, mapping in llm_col_mappings.items():
        if field_key in col_specs_by_key:
            mapped_col_to_canonical[mapping.col_index] = col_specs_by_key[field_key].expected_header

    for c in range(1, grid.max_col + 1):
        norm_h = normalize_header(grid.value(spec.header_row, c))
        if not norm_h:
            continue
        raw_val = grid.value(row_number, c)
        if norm_h.startswith(SHIPMENT_GROUP_PREFIX):
            col_key = norm_h
            if col_key not in ordered_cols:
                ordered_cols.append(col_key)
            if col_key == f"{SHIPMENT_GROUP_PREFIX}行号":
                norm_val = _normalize_shipment_row_val(raw_val)
            elif col_key == f"{SHIPMENT_GROUP_PREFIX}装柜时间":
                norm_val = _normalize_extra_scalar(raw_val, is_date_col=True)
            else:
                norm_val = _normalize_extra_scalar(raw_val)
            if norm_val is not None:
                extra[col_key] = norm_val
        else:
            canonical_h = mapped_col_to_canonical.get(c, norm_h)
            col_key = f"{spec.group_prefix}{canonical_h}"
            if col_key not in ordered_cols:
                ordered_cols.append(col_key)
            is_date_col = canonical_h in ("装柜日期", "原单日期", "日期（按装柜日期）")
            norm_val = _normalize_extra_scalar(raw_val, is_date_col=is_date_col)
            if norm_val is not None:
                extra[col_key] = norm_val

    return extra, ordered_cols


def _register_origin_doc(
    origin_doc_invoices: dict[str, list[str]],
    origin_doc_labels: dict[str, str],
    origin_key: str,
    origin_label: str,
    invoice: str,
) -> None:
    cleaned = nfc_text(origin_key).strip()
    if not cleaned:
        return
    origin_doc_labels.setdefault(cleaned, nfc_text(origin_label).strip() or cleaned)
    inv_list = origin_doc_invoices.setdefault(cleaned, [])
    if invoice and invoice not in inv_list:
        inv_list.append(invoice)


def _finalize_origin_map(
    origin_doc_invoices: dict[str, list[str]],
) -> dict[str, tuple[str, ...]]:
    return {k: tuple(v) for k, v in origin_doc_invoices.items()}


def _currency_defaulted_cny_notice(
    *,
    rel_path: str,
    spec: SourceSpec,
    row_number: int,
    row_label: str,
) -> SummaryNotice:
    src_disp = format_source_display(rel_path, spec.sheet_name, row_number)
    action = "如实际为外币，请在归档目录里的明细补填币种后重新汇总。"
    return SummaryNotice(
        level=NOTICE_LEVEL_GENERAL,
        code="CURRENCY_DEFAULTED_CNY",
        title="币种为空，已按人民币计入",
        message=(
            f"{src_disp}（{row_label}）：币种为空且同行未写明币种，已按人民币（CNY）计入。{action}"
        ),
        action=action,
        source_display=src_disp,
        source_file=rel_path,
        sheet_name=spec.sheet_name,
        row_number=row_number,
        category="supplement",
        kind="normalization",
    )


def _format_evidence_clause(evidence: Sequence[VerifiedEvidence]) -> str:
    """Format verified (header_text, quote) pairs without cell coordinates or model free text."""
    parts: list[str] = []
    seen: set[tuple[str, str]] = set()
    for ev in evidence:
        header = normalize_header(ev.header_text)
        quote = re.sub(r"\s+", " ", nfc_text(ev.quote)).strip()
        if not quote:
            continue
        key = (header, quote)
        if key in seen:
            continue
        seen.add(key)
        if header:
            parts.append(f"本行“{header}”：“{quote}”")
        else:
            parts.append(f"本行原文：“{quote}”")
    return "；".join(parts)


def _format_private_fee_note(verified_priv: VerifiedPrivateFeeAllocation) -> str:
    """Build deterministic plain-Chinese collection note for LLM-classified private misc fees."""
    c_amt = verified_priv.customs_ours
    t_amt = verified_priv.trucking_ours
    if c_amt != 0 and t_amt == 0:
        head = f"私付杂费 {canonical_decimal_str(c_amt)} 归报关费"
    elif t_amt != 0 and c_amt == 0:
        head = f"私付杂费 {canonical_decimal_str(t_amt)} 归拖车/运输"
    elif c_amt != 0 and t_amt != 0:
        total = c_amt + t_amt
        head = (
            f"私付杂费 {canonical_decimal_str(total)} 中 "
            f"{canonical_decimal_str(c_amt)} 归报关费、"
            f"{canonical_decimal_str(t_amt)} 归拖车/运输"
        )
    else:
        head = "私付杂费 0 已按原格依据确认"
    ev_clause = _format_evidence_clause(verified_priv.evidence)
    if ev_clause:
        return f"{head}，依据{ev_clause}"
    return head


# ---------------------------------------------------------------------------
# Reader 1: 货代费用审核与内部请款 / 审核明细 (完整数据)
# ---------------------------------------------------------------------------

def _inspect_freight_fee_category(grid: SheetGrid, row: int, cat_col: int) -> tuple[str, bool, str]:
    """Deterministically inspect freight ``费用归类`` cell: returns ``(fee_cat, is_invalid, reason)``."""
    if grid.is_uncached_formula(row, cat_col):
        return ("", True, "“费用归类”为公式且未保存计算结果")
    if grid.is_excel_error(row, cat_col):
        return ("", True, "“费用归类”公式计算出错")
    cat_raw = nfc_text(grid.value(row, cat_col)).strip()
    if cat_raw in ("报关", "非报关"):
        return (cat_raw, False, "")
    if cat_raw:
        return ("", True, f"费用归类为“{cat_raw}”")
    return ("", True, "费用归类为空")


def _read_freight_forwarder(
    entry: ArchiveFileEntry,
    spec: SourceSpec,
    grid: SheetGrid,
    ai_service: object | None,
) -> FileReadResult:
    rel_path = normalize_rel_path(entry.relative_path)
    sha256 = entry.sha256 or ""
    col_specs_by_key = {s.field_key: s for s in _FREIGHT_COLUMNS}
    matched, _ = _match_headers(grid, spec.header_row, _FREIGHT_COLUMNS)
    missing_tasks = _build_missing_column_tasks(_FREIGHT_COLUMNS, matched)

    # Identify candidate data rows
    data_rows: list[int] = []
    key_cols_for_skip = tuple(
        matched[k] for k in ("fee_name", "fee_category", "original_doc", "pi_order") if k in matched
    )
    for r in range(spec.header_row + 1, grid.max_row + 1):
        skip, stop = _is_non_data_row(grid, r, is_inland=False, key_cols=key_cols_for_skip)
        if stop:
            break
        if not skip:
            data_rows.append(r)

    llm_calls_used = 0
    fallback = FallbackOutcome()

    # If columns are missing, batch column mapping (+ any already-detectable row issues) into 1 call.
    # Otherwise scan all rows first and batch all row issues into at most 1 call.
    def scan_row_issues(col_map: Mapping[str, int]) -> list[RowIssueTask]:
        issues: list[RowIssueTask] = []
        for r in data_rows:
            # T3 C2: a row already pending due to invalid/empty 费用归类 never goes to LLM
            if "fee_category" in col_map:
                _, invalid_cat, _ = _inspect_freight_fee_category(grid, r, col_map["fee_category"])
                if invalid_cat:
                    continue

            # T3 C3: a row already pending due to unrecognized/broken dedicated 币种 column never goes to LLM
            currency_needs_llm = False
            if "currency" in col_map:
                cur_col = col_map["currency"]
                if grid.is_uncached_formula(r, cur_col) or grid.is_excel_error(r, cur_col):
                    continue
                cur_list, cur_invalid_raw = _parse_dedicated_currency_cell(grid.value(r, cur_col))
                if cur_invalid_raw:
                    continue
                if not cur_list:
                    # T2-B1: blank currency cell always goes to batched LLM with full row cells
                    currency_needs_llm = True

            r_issues: list[str] = []
            details: dict[str, Any] = {}
            priority: list[int] = []
            if "our_amount" in col_map:
                _, st = _parse_scalar_amount(grid, r, col_map["our_amount"])
                if st == "text":
                    r_issues.append("our_amount")
                    priority.append(col_map["our_amount"])
                    details["our_amount_raw"] = grid.cell_text(r, col_map["our_amount"])
            if "source_amount" in col_map:
                _, st = _parse_scalar_amount(grid, r, col_map["source_amount"])
                if st == "text":
                    r_issues.append("source_amount")
                    priority.append(col_map["source_amount"])
                    details["source_amount_raw"] = grid.cell_text(r, col_map["source_amount"])
            if currency_needs_llm:
                r_issues.append("currency")
                priority.append(col_map["currency"])
            if r_issues:
                issues.append(
                    RowIssueTask(
                        row_number=r,
                        issue_types=tuple(r_issues),
                        details=details,
                        evidence_cells=_collect_row_evidence_cells(
                            grid, spec.header_row, r, priority_cols=priority
                        ),
                    )
                )
        return issues

    initial_row_issues = scan_row_issues(matched)
    if missing_tasks or initial_row_issues:
        sample_rows = _build_sample_rows_payload(grid, spec.header_row, data_rows) if missing_tasks else []
        fallback = resolve_file_fallback(
            grid,
            source_key=spec.source_key,
            relative_path=rel_path,
            header_row=spec.header_row,
            missing_columns=missing_tasks,
            row_issues=initial_row_issues,
            existing_mapped_cols=set(matched.values()),
            sample_rows=sample_rows,
            ai_service=ai_service,
        )
        if fallback.called:
            llm_calls_used = 1
        for fk, mapping in fallback.column_mappings.items():
            matched[fk] = mapping.col_index

    notices: list[SummaryNotice] = []
    if fallback.service_error:
        notices.append(
            SummaryNotice(
                level=NOTICE_LEVEL_IMPORTANT,
                code="LLM_FALLBACK_ERROR",
                title="模型辅助读取未完成",
                message=(
                    f"{display_rel_path(rel_path)} 里有需要模型辅助判断的内容，{fallback.service_error}，"
                    "没能确认的项将按待补或缺列处理。"
                ),
                source_display=format_source_display(rel_path, spec.sheet_name),
                source_file=rel_path,
                sheet_name=spec.sheet_name,
                category="recognition",
                kind="uncertain",
            )
        )

    # Check missing columns after fallback (Spec §2)
    blocking_missing = [
        s for s in _FREIGHT_COLUMNS if s.role == "blocking" and s.field_key not in matched
    ]
    for s in blocking_missing:
        notices.append(
            _missing_column_notice(entry, spec, s, extra_reason=fallback.failed_columns.get(s.field_key, ""))
        )
    if blocking_missing:
        return FileReadResult(
            relative_path=rel_path,
            source_key=spec.source_key,
            sha256=sha256,
            rows=(),
            notices=tuple(notices),
            skipped_into_summary=True,
            llm_calls_used=llm_calls_used,
        )

    missing_our_amount_col = "our_amount" not in matched
    if missing_our_amount_col:
        notices.append(
            _missing_column_notice(
                entry,
                spec,
                col_specs_by_key["our_amount"],
                extra_reason=fallback.failed_columns.get("our_amount", ""),
            )
        )
    missing_load_date_col = "loading_date" not in matched
    if missing_load_date_col:
        notices.append(
            _missing_column_notice(
                entry,
                spec,
                col_specs_by_key["loading_date"],
                extra_reason=fallback.failed_columns.get("loading_date", ""),
            )
        )

    # Readback failure lookup per row
    rb_failures_by_row: dict[int, list[tuple[str, str]]] = {}
    for r_no, issue_t, reason in fallback.readback_failures:
        rb_failures_by_row.setdefault(r_no, []).append((issue_t, reason))

    rows_out: list[SummaryRow] = []
    origin_doc_invoices: dict[str, list[str]] = {}
    origin_doc_labels: dict[str, str] = {}
    extra_cols_order: list[str] = []
    extra_cols_seen: set[str] = set()

    for r in data_rows:
        inv_raw, inv_for_c, inv_status = detect_invoice_status(grid.value(r, matched["invoice"]))
        fee_name = nfc_text(grid.value(r, matched["fee_name"])).strip() if "fee_name" in matched else ""
        pi_raw = nfc_text(grid.value(r, matched["pi_order"])).strip() if "pi_order" in matched else ""
        orig_doc = nfc_text(grid.value(r, matched["original_doc"])).strip() if "original_doc" in matched else ""
        orig_loc = nfc_text(grid.value(r, matched["original_loc"])).strip() if "original_loc" in matched else ""
        load_date = (
            parse_loading_date(grid.value(r, matched["loading_date"]))
            if not missing_load_date_col
            else ""
        )

        notes_parts: list[str] = []
        pending_reasons: list[str] = []
        row_label = " ".join(p for p in (inv_raw, fee_name) if p) or f"第 {r} 行"
        src_disp = format_source_display(rel_path, spec.sheet_name, r)

        # Fee category first (报关 / 非报关; T2-A2 & T3-C2: never sent to LLM; invalid -> pending, skip blank-currency LLM & CNY default notice)
        fee_cat, invalid_fee_cat, fee_cat_reason = _inspect_freight_fee_category(
            grid, r, matched["fee_category"]
        )
        if invalid_fee_cat:
            pending_reasons.append(fee_cat_reason)

        # Currency (Spec §2, T2-B1: blank -> LLM unless T3-C2 invalid_fee_cat; T2-B2 & T3-C3: unrecognized -> pending + important, 0 LLM/rate)
        cur_col = matched["currency"]
        currency = ""
        invalid_currency = False
        cur_formula_broken = False
        if grid.is_uncached_formula(r, cur_col):
            cur_formula_broken = True
            pending_reasons.append("“币种”为公式且未保存计算结果")
        elif grid.is_excel_error(r, cur_col):
            cur_formula_broken = True
            pending_reasons.append("“币种”公式计算出错")
        else:
            raw_cur = grid.value(r, cur_col)
            cur_list, cur_invalid_raw = _parse_dedicated_currency_cell(raw_cur)
            if cur_list:
                currency = cur_list[0]
            elif cur_invalid_raw:
                invalid_currency = True
                cur_disp = _format_invalid_currency_display(cur_invalid_raw)
                pending_reasons.append(f"币种填的‘{cur_disp}’认不出")
            elif not invalid_fee_cat:
                verified_cur = fallback.row_currencies.get(r)
                if verified_cur is not None:
                    currency = str(verified_cur.value)
                    ev_clause = _format_evidence_clause(
                        (VerifiedEvidence(verified_cur.header_text, verified_cur.quote),)
                    )
                    notes_parts.append(
                        f"币种 {currency}，依据{ev_clause}"
                        if ev_clause
                        else "币种已按本行原文确认"
                    )
                elif r in fallback.row_currencies_not_specified:
                    currency = "CNY"
                    notes_parts.append("币种为空，已按人民币计入")
                    notices.append(
                        _currency_defaulted_cny_notice(
                            rel_path=rel_path,
                            spec=spec,
                            row_number=r,
                            row_label=row_label,
                        )
                    )
                else:
                    rb_err = next((msg for it, msg in rb_failures_by_row.get(r, ()) if it == "currency"), "")
                    pending_reasons.append(rb_err or "币种为空，没能从本行其他格确认币种")

        row_skipped_llm = invalid_fee_cat or invalid_currency or cur_formula_broken

        # Source amount
        source_amt: Decimal | None = None
        if "source_amount" in matched:
            source_amt, src_st = _parse_scalar_amount(grid, r, matched["source_amount"])
            if not row_skipped_llm and src_st == "text" and (r, "source_amount") in fallback.row_amounts:
                source_amt = fallback.row_amounts[(r, "source_amount")].value

        # Our amount
        our_amt: Decimal | None = None
        if missing_our_amount_col:
            pending_reasons.append("缺少“本行我方承担额（原币）”列")
        else:
            our_amt, our_st = _parse_scalar_amount(grid, r, matched["our_amount"])
            if our_st == "ok":
                if "our_amount" in fallback.column_mappings:
                    hdr_used = fallback.column_mappings["our_amount"].header_text
                    notes_parts.append(f"已按表头“{hdr_used}”读取")
            elif our_st == "empty":
                pending_reasons.append("货代“本行我方承担额（原币）”为空")
            elif our_st == "uncached_formula":
                pending_reasons.append("“本行我方承担额（原币）”为公式且未保存计算结果")
            elif our_st == "excel_error":
                pending_reasons.append("“本行我方承担额（原币）”公式计算出错")
            elif our_st == "text":
                if not row_skipped_llm:
                    verified_amt = fallback.row_amounts.get((r, "our_amount"))
                    if verified_amt is not None:
                        our_amt = verified_amt.value
                        ev_clause = _format_evidence_clause(
                            (VerifiedEvidence(verified_amt.header_text, verified_amt.quote),)
                        )
                        notes_parts.append(
                            f"我方金额 {canonical_decimal_str(our_amt)}，依据{ev_clause}"
                            if ev_clause
                            else "我方金额已按本行文字确认"
                        )
                    else:
                        rb_err = next((msg for it, msg in rb_failures_by_row.get(r, ()) if it == "our_amount"), "")
                        pending_reasons.append(rb_err or "“本行我方承担额（原币）”金额不是数字，没能确认金额")

        # Determine C inclusion & notices
        cat_amounts = empty_category_amounts()
        row_pending_reasons = (
            [p for p in pending_reasons if p != "缺少“本行我方承担额（原币）”列"]
            if missing_our_amount_col
            else list(pending_reasons)
        )
        fee_cat_uncached = invalid_fee_cat and (_UNCACHED_FORMULA_REASON_MARKER in fee_cat_reason)
        has_non_formula_fee_cat = invalid_fee_cat and not fee_cat_uncached
        pending_action_txt = _build_pending_action_text(
            row_pending_reasons,
            default_action="请在归档目录里的货代明细补全或修正后重新汇总。",
            invalid_currency=invalid_currency,
            invalid_fee_category=has_non_formula_fee_cat,
        )

        if invalid_currency and not has_non_formula_fee_cat:
            pending_notice_code = "INVALID_CURRENCY"
            pending_notice_title = "币种写法无法识别，按待补处理"
            pending_aux_title = "币种写法无法识别，按待补处理"
        elif has_non_formula_fee_cat:
            pending_notice_code = "INVALID_FEE_CATEGORY"
            pending_notice_title = "货代费用归类无效，按待补处理"
            pending_aux_title = "货代费用归类无效，按待补处理"
        else:
            pending_notice_code = "PENDING_ROW"
            pending_notice_title = "货代费用行按待补处理"
            pending_aux_title = "货代费用行待补"

        if inv_status == "multi":
            c_inclusion = INCLUSION_MULTI_INVOICE
            inv_for_c = ""
            notes_parts.append("一行含多个 Invoice，未进 C；请在归档目录里的货代明细改为唯一 Invoice 后重新汇总")
            notices.append(
                SummaryNotice(
                    level=NOTICE_LEVEL_IMPORTANT,
                    code="MULTI_INVOICE_ROW",
                    title="一行含多个 Invoice",
                    message=(
                        f"{row_label}：一行含多个 Invoice，未进 C。"
                        "请在归档目录里的货代明细改为唯一 Invoice 后重新汇总。"
                    ),
                    source_display=src_disp,
                    source_file=rel_path,
                    sheet_name=spec.sheet_name,
                    row_number=r,
                    category="invoice",
                    kind="conflict",
                )
            )
            if row_pending_reasons:
                notices.append(
                    SummaryNotice(
                        level=NOTICE_LEVEL_IMPORTANT,
                        code=pending_notice_code,
                        title=pending_aux_title,
                        message=f"{src_disp}（{row_label}）：{'；'.join(row_pending_reasons)}。{pending_action_txt}",
                        action=pending_action_txt,
                        source_display=src_disp,
                        source_file=rel_path,
                        sheet_name=spec.sheet_name,
                        row_number=r,
                        category="amount",
                        kind="missing",
                    )
                )
        elif inv_status == "empty":
            c_inclusion = INCLUSION_NO_INVOICE
            inv_for_c = ""
            notes_parts.append("来源发票号空白，只留在本表")
            amt_txt = f" {canonical_decimal_str(our_amt)} {currency}" if our_amt is not None else ""
            notices.append(
                SummaryNotice(
                    level=NOTICE_LEVEL_GENERAL,
                    code="NO_INVOICE_ROW",
                    title="无 Invoice 行只留在大表",
                    message=f"{fee_name or '本行费用'}{amt_txt}：没有 Invoice，只留在本表。",
                    source_display=src_disp,
                    source_file=rel_path,
                    sheet_name=spec.sheet_name,
                    row_number=r,
                    category="invoice",
                    kind="info",
                )
            )
            if row_pending_reasons:
                notices.append(
                    SummaryNotice(
                        level=NOTICE_LEVEL_IMPORTANT,
                        code=pending_notice_code,
                        title=pending_aux_title,
                        message=f"{src_disp}（{row_label}）：{'；'.join(row_pending_reasons)}。{pending_action_txt}",
                        action=pending_action_txt,
                        source_display=src_disp,
                        source_file=rel_path,
                        sheet_name=spec.sheet_name,
                        row_number=r,
                        category="amount",
                        kind="missing",
                    )
                )
        elif pending_reasons:
            c_inclusion = INCLUSION_PENDING
            our_amt = None
            reason_str = "；".join(pending_reasons)
            notes_parts.append(f"{reason_str}，按待补，不计入 C")
            if invalid_currency:
                notes_parts.append(_INVALID_CURRENCY_ACTION_TEXT.rstrip("。"))
            if has_non_formula_fee_cat:
                notes_parts.append("费用归类只能填‘报关’或‘非报关’，改正后重新汇总")
            if row_pending_reasons:
                row_reason_str = "；".join(row_pending_reasons)
                notices.append(
                    SummaryNotice(
                        level=NOTICE_LEVEL_IMPORTANT,
                        code=pending_notice_code,
                        title=pending_notice_title,
                        message=f"{src_disp}（{row_label}）：{row_reason_str}，按待补，不计入 C。{pending_action_txt}",
                        action=pending_action_txt,
                        source_display=src_disp,
                        source_file=rel_path,
                        sheet_name=spec.sheet_name,
                        row_number=r,
                        category="amount",
                        kind="missing",
                    )
                )
        else:
            c_inclusion = INCLUSION_INCLUDED
            if fee_cat == "报关":
                cat_amounts[CAT_CUSTOMS_FEE] = our_amt
            else:
                cat_amounts[CAT_FREIGHT_FORWARDER] = our_amt

        extra_fields, row_extra_cols = _extract_standard_extra_fields(
            grid,
            spec,
            r,
            llm_col_mappings=fallback.column_mappings,
            col_specs_by_key=col_specs_by_key,
        )
        for col_name in row_extra_cols:
            if col_name not in extra_cols_seen:
                extra_cols_seen.add(col_name)
                extra_cols_order.append(col_name)

        row_obj = SummaryRow(
            source_key=spec.source_key,
            source_fee_type=spec.fee_type_label,
            invoice_raw=inv_raw,
            invoice_for_c=inv_for_c,
            c_inclusion=c_inclusion,
            fee_description=fee_name,
            currency=currency,
            source_amount=source_amt,
            our_amount=our_amt,
            pi_order_raw=pi_raw,
            loading_date=load_date,
            exchange_rate=Decimal("1") if is_cny_currency(currency) else None,
            category_amounts=cat_amounts,
            source_detail_file=rel_path,
            source_sheet=spec.sheet_name,
            source_row=r,
            original_doc_name=orig_doc,
            original_doc_location=orig_loc,
            collection_note="；".join(dict.fromkeys(p for p in notes_parts if p)),
            extra_fields=extra_fields,
            split_index=0,
        )
        rows_out.append(row_obj)
        _register_origin_doc(
            origin_doc_invoices,
            origin_doc_labels,
            orig_doc,
            orig_doc,
            inv_for_c or inv_raw,
        )

    return FileReadResult(
        relative_path=rel_path,
        source_key=spec.source_key,
        sha256=sha256,
        rows=tuple(rows_out),
        notices=tuple(notices),
        origin_doc_invoices=_finalize_origin_map(origin_doc_invoices),
        origin_doc_labels=origin_doc_labels,
        skipped_into_summary=False,
        extra_columns_order=tuple(extra_cols_order),
        llm_calls_used=llm_calls_used,
    )


# ---------------------------------------------------------------------------
# Reader 2: 月结拖车费核对 / 本批次月结费用核对明细表 (完整数据)
# ---------------------------------------------------------------------------

@dataclass(frozen=True, slots=True)
class _ParsedTruckingScope:
    scope: str  # "报关" | "非报关" | "私付杂费"
    currency: str
    original: Decimal
    ours: Decimal
    difference: Decimal | None


@dataclass(frozen=True, slots=True)
class _ParsedAllocationNote:
    scopes: tuple[_ParsedTruckingScope, ...]
    has_negative: bool
    currency_ambiguous: bool
    parse_failed: bool


def _parse_trucking_allocation_note(
    raw_val: object,
    row_currencies: Sequence[str],
) -> _ParsedAllocationNote:
    text = normalize_minus(nfc_text(raw_val)).strip()
    if not text:
        return _ParsedAllocationNote((), False, False, True)

    has_negative = bool(_ANY_NEGATIVE_NUM_RE.search(text))
    scopes: list[_ParsedTruckingScope] = []
    currency_ambiguous = False
    parse_failed = False

    for raw_line in text.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        line = raw_line.strip()
        if not line:
            continue
        m = _SCOPE_LINE_RE.fullmatch(line)
        if m:
            scope_name = m.group("scope")
            orig = parse_decimal(m.group("original"))
            ours = parse_decimal(m.group("ours"))
            diff = parse_decimal(m.group("diff")) if m.group("diff") is not None else None
            if orig is None or ours is None:
                parse_failed = True
                continue
            if orig < 0 or ours < 0 or (diff is not None and diff < 0):
                has_negative = True
            raw_cur = m.group("currency")
            if raw_cur:
                cur = normalize_currency_extended(raw_cur, known_only=True)
                if not cur:
                    parse_failed = True
                    continue
            elif len(row_currencies) == 1:
                cur = row_currencies[0]
            else:
                cur = ""
                currency_ambiguous = True
            scopes.append(_ParsedTruckingScope(scope_name, cur, orig, ours, diff))
        else:
            # Benign upstream share_note lines (e.g. "单一付款抬头承担", "2个付款抬头等分")
            # never start with scope prefixes and do not contain "原费"+"我方".
            if (
                re.match(r"^(?:报关|非报关|私付杂费)\s*[：:]", line)
                or ("原费" in line and "我方" in line)
            ):
                parse_failed = True

    if not scopes:
        parse_failed = True
    return _ParsedAllocationNote(
        scopes=tuple(scopes),
        has_negative=has_negative,
        currency_ambiguous=currency_ambiguous,
        parse_failed=parse_failed,
    )


def _has_contrary_private_fee_evidence(
    remarks_text: str,
    payment_note_text: str,
    amount_source_text: str,
    predicted_target: str,
) -> bool:
    """Check whether remarks/payment notes state an opposite classification for private fees."""
    combined = "\n".join(t for t in (remarks_text, payment_note_text, amount_source_text) if t)
    if not combined:
        return False
    if predicted_target == "trucking":
        return bool(_PRIVATE_TO_CUSTOMS_RE.search(combined))
    if predicted_target == "customs":
        return bool(_PRIVATE_TO_TRUCKING_RE.search(combined))
    return False


def _trucking_fee_description(
    has_customs: bool,
    has_non_customs: bool,
) -> str:
    if has_customs and has_non_customs:
        return "拖车及报关"
    if has_customs:
        return "报关费"
    if has_non_customs:
        return "拖车费"
    return "拖车费用"


@dataclass
class _TruckingPreRow:
    row_number: int
    inv_raw: str
    inv_for_c: str
    inv_status: str
    row_currencies: list[str]
    cur_formula_issue: str
    cur_raw_text: str
    cur_invalid_raw: str
    alloc_parsed: _ParsedAllocationNote | None
    alloc_blank: bool
    alloc_formula_issue: str
    our_total_map: dict[str, Decimal] | None
    our_total_blank: bool
    our_total_formula_issue: str
    source_total_map: dict[str, Decimal] | None
    customs_col_map: dict[str, Decimal] | None
    customs_col_ambiguous: bool
    has_any_negative: bool
    # currency -> (customs_ours_from_private, trucking_ours_from_private, mode)
    # mode: "arithmetic" | "need_llm"
    private_decisions: dict[str, tuple[Decimal, Decimal, str]]
    private_ours_expected: dict[str, Decimal]
    need_full_alloc_llm: bool
    need_currency_llm: bool
    remarks_text: str
    payment_note_text: str
    amount_source_text: str
    fee_cols_have_customs: bool
    fee_cols_have_non_customs: bool


def _read_trucking(
    entry: ArchiveFileEntry,
    spec: SourceSpec,
    grid: SheetGrid,
    ai_service: object | None,
) -> FileReadResult:
    rel_path = normalize_rel_path(entry.relative_path)
    sha256 = entry.sha256 or ""
    col_specs_by_key = {s.field_key: s for s in _TRUCKING_COLUMNS}
    matched, _ = _match_headers(grid, spec.header_row, _TRUCKING_COLUMNS)
    missing_tasks = _build_missing_column_tasks(_TRUCKING_COLUMNS, matched)

    data_rows: list[int] = []
    key_cols_for_skip = tuple(
        matched[k] for k in ("allocation_note", "original_doc", "pi_order") if k in matched
    )
    for r in range(spec.header_row + 1, grid.max_row + 1):
        skip, stop = _is_non_data_row(grid, r, is_inland=False, key_cols=key_cols_for_skip)
        if stop:
            break
        if not skip:
            data_rows.append(r)

    fee_col_keys = ("fee_trucking", "fee_weighing", "fee_customs", "fee_booking", "fee_misc", "fee_other")

    def analyze_rows(col_map: Mapping[str, int]) -> tuple[
        list[_TruckingPreRow],
        list[RowIssueTask],
        dict[tuple[int, str], Decimal],
        dict[tuple[int, str], Decimal],
    ]:
        pre_rows: list[_TruckingPreRow] = []
        row_issues: list[RowIssueTask] = []
        expected_private_ours: dict[tuple[int, str], Decimal] = {}
        expected_our_totals: dict[tuple[int, str], Decimal] = {}

        has_alloc_col = "allocation_note" in col_map
        has_our_total_col = "our_total" in col_map
        has_inv_col = "invoice" in col_map
        has_cur_col = "currency" in col_map

        for r in data_rows:
            inv_raw, inv_for_c, inv_status = (
                detect_invoice_status(grid.value(r, col_map["invoice"]))
                if has_inv_col
                else ("", "", "empty")
            )
            cur_formula_issue = ""
            cur_raw_text = ""
            cur_invalid_raw = ""
            row_currencies: list[str] = []
            if has_cur_col:
                cur_col = col_map["currency"]
                if grid.is_uncached_formula(r, cur_col):
                    cur_formula_issue = "“币种”为公式且未保存计算结果"
                elif grid.is_excel_error(r, cur_col):
                    cur_formula_issue = "“币种”公式计算出错"
                else:
                    raw_cur = grid.value(r, cur_col)
                    cur_raw_text = nfc_text(raw_cur).strip()
                    row_currencies, cur_invalid_raw = _parse_dedicated_currency_cell(raw_cur)

            # Pre-parse allocation_note before currency fallback so deterministic currencies
            # embedded in 分摊说明 remain unchanged (Spec §2 & T2-B1).
            alloc_parsed: _ParsedAllocationNote | None = None
            alloc_blank = False
            alloc_formula_issue = ""
            if has_alloc_col:
                a_col = col_map["allocation_note"]
                if grid.is_uncached_formula(r, a_col):
                    alloc_formula_issue = "“分摊说明”为公式且未保存计算结果"
                elif grid.is_excel_error(r, a_col):
                    alloc_formula_issue = "“分摊说明”公式计算出错"
                else:
                    raw_alloc = grid.value(r, a_col)
                    if raw_alloc is None or (isinstance(raw_alloc, str) and not raw_alloc.strip()):
                        alloc_blank = True
                    else:
                        alloc_parsed = _parse_trucking_allocation_note(raw_alloc, row_currencies)

            effective_currencies = list(row_currencies)
            need_currency_llm = False
            if (
                has_cur_col
                and not effective_currencies
                and not cur_formula_issue
                and not cur_invalid_raw
                and not cur_raw_text
            ):
                if (
                    alloc_parsed is not None
                    and not alloc_parsed.parse_failed
                    and not alloc_parsed.currency_ambiguous
                ):
                    scope_curs = list(
                        dict.fromkeys(s.currency for s in alloc_parsed.scopes if s.currency)
                    )
                    if scope_curs:
                        effective_currencies = scope_curs
                if not effective_currencies:
                    # T2-B1: blank currency and allocation_note did not determine currency -> always ask LLM
                    need_currency_llm = True

            remarks_text = grid.cell_text(r, col_map["remarks"]) if "remarks" in col_map else ""
            payment_note_text = grid.cell_text(r, col_map["payment_note"]) if "payment_note" in col_map else ""
            amount_source_text = grid.cell_text(r, col_map["amount_source"]) if "amount_source" in col_map else ""

            # Check all Part 1 fee columns (and subtotal) for negatives & customs column
            has_any_negative = False
            fee_cols_have_customs = False
            fee_cols_have_non_customs = False
            customs_col_map: dict[str, Decimal] | None = {} if "fee_customs" in col_map else None
            customs_col_ambiguous = "fee_customs" not in col_map

            for fk in (*fee_col_keys, "subtotal"):
                if fk not in col_map:
                    continue
                c_idx = col_map[fk]
                if grid.is_uncached_formula(r, c_idx) or grid.is_excel_error(r, c_idx):
                    if fk == "fee_customs":
                        customs_col_map = None
                        customs_col_ambiguous = True
                    continue
                val = grid.value(r, c_idx)
                parsed_map, col_neg, col_amb = _parse_currency_amount_cell(val, effective_currencies)
                if col_neg:
                    has_any_negative = True
                if fk == "fee_customs":
                    customs_col_map = parsed_map
                    customs_col_ambiguous = col_amb
                    if val not in (None, "", 0, 0.0):
                        fee_cols_have_customs = True
                elif fk in fee_col_keys and val not in (None, "", 0, 0.0):
                    fee_cols_have_non_customs = True

            # Parse our_total
            our_total_map: dict[str, Decimal] | None = None
            our_total_blank = False
            our_total_formula_issue = ""
            our_total_unparseable = False
            if has_our_total_col:
                c_idx = col_map["our_total"]
                if grid.is_uncached_formula(r, c_idx):
                    our_total_formula_issue = "“我方承担合计”为公式且未保存计算结果"
                elif grid.is_excel_error(r, c_idx):
                    our_total_formula_issue = "“我方承担合计”公式计算出错"
                else:
                    raw_ot = grid.value(r, c_idx)
                    if raw_ot is None or (isinstance(raw_ot, str) and not raw_ot.strip()):
                        our_total_blank = True
                    else:
                        ot_map, ot_neg, ot_amb = _parse_currency_amount_cell(raw_ot, effective_currencies)
                        if ot_neg:
                            has_any_negative = True
                        if ot_amb or ot_map is None:
                            if (
                                need_currency_llm
                                and parse_decimal(normalize_minus(nfc_text(raw_ot)).strip()) is not None
                            ):
                                our_total_unparseable = False
                            else:
                                our_total_unparseable = True
                        else:
                            our_total_map = ot_map
                            for cur_k, tot_v in ot_map.items():
                                expected_our_totals[(r, cur_k)] = tot_v

            # Parse source_total
            source_total_map: dict[str, Decimal] | None = None
            if "source_total" in col_map:
                st_map, st_neg, st_amb = _parse_currency_amount_cell(
                    grid.value(r, col_map["source_total"]), effective_currencies
                )
                if st_neg:
                    has_any_negative = True
                if not st_amb and st_map is not None:
                    source_total_map = st_map

            # Evaluate allocation_note & private fees
            need_full_alloc_llm = False
            private_decisions: dict[str, tuple[Decimal, Decimal, str]] = {}
            private_ours_expected: dict[str, Decimal] = {}

            if (
                has_alloc_col
                and has_our_total_col
                and not alloc_formula_issue
                and not alloc_blank
                and not our_total_formula_issue
            ):
                assert alloc_parsed is not None
                if alloc_parsed.has_negative:
                    has_any_negative = True
                if alloc_parsed.parse_failed or our_total_unparseable:
                    need_full_alloc_llm = True
                else:
                    scope_currencies = list(
                        dict.fromkeys(s.currency for s in alloc_parsed.scopes if s.currency)
                    )
                    resolved_currencies = effective_currencies or scope_currencies
                    if len(resolved_currencies) == 1 and our_total_map is None and not our_total_blank and not our_total_formula_issue:
                        ot_map, ot_neg, ot_amb = _parse_currency_amount_cell(
                            grid.value(r, col_map["our_total"]), resolved_currencies
                        )
                        if ot_neg:
                            has_any_negative = True
                        if not ot_amb and ot_map is not None:
                            our_total_map = ot_map
                            for cur_k, tot_v in ot_map.items():
                                expected_our_totals[(r, cur_k)] = tot_v
                    if len(resolved_currencies) == 1 and customs_col_ambiguous and "fee_customs" in col_map:
                        c_map, c_neg, c_amb = _parse_currency_amount_cell(
                            grid.value(r, col_map["fee_customs"]), resolved_currencies
                        )
                        if c_neg:
                            has_any_negative = True
                        if not c_amb and c_map is not None:
                            customs_col_map = c_map
                            customs_col_ambiguous = False

                    # Evaluate private fees per currency (Spec §2 Step 1)
                    for cur in scope_currencies:
                        cur_scopes = [s for s in alloc_parsed.scopes if s.currency == cur]
                        priv_scopes = [s for s in cur_scopes if s.scope == "私付杂费"]
                        if not priv_scopes:
                            continue
                        priv_orig_sum = sum((s.original for s in priv_scopes), Decimal("0"))
                        priv_ours_sum = sum((s.ours for s in priv_scopes), Decimal("0"))
                        private_ours_expected[cur] = priv_ours_sum

                        can_try_arith = (
                            not has_any_negative
                            and not customs_col_ambiguous
                            and customs_col_map is not None
                            and not alloc_parsed.currency_ambiguous
                        )
                        decided = False
                        if can_try_arith:
                            customs_col_val = customs_col_map.get(cur, Decimal("0"))
                            customs_scope_orig = sum(
                                (s.original for s in cur_scopes if s.scope == "报关"),
                                Decimal("0"),
                            )
                            diff = customs_col_val - customs_scope_orig
                            if priv_orig_sum == 0 and priv_ours_sum == 0 and diff == 0:
                                private_decisions[cur] = (Decimal("0"), Decimal("0"), "arithmetic")
                                decided = True
                            elif priv_orig_sum > 0 and diff == 0:
                                if not _has_contrary_private_fee_evidence(
                                    remarks_text, payment_note_text, amount_source_text, "trucking"
                                ):
                                    private_decisions[cur] = (Decimal("0"), priv_ours_sum, "arithmetic")
                                    decided = True
                            elif priv_orig_sum > 0 and diff == priv_orig_sum:
                                if not _has_contrary_private_fee_evidence(
                                    remarks_text, payment_note_text, amount_source_text, "customs"
                                ):
                                    private_decisions[cur] = (priv_ours_sum, Decimal("0"), "arithmetic")
                                    decided = True
                        if not decided:
                            private_decisions[cur] = (Decimal("0"), Decimal("0"), "need_llm")
                            expected_private_ours[(r, cur)] = priv_ours_sum

            pre = _TruckingPreRow(
                row_number=r,
                inv_raw=inv_raw,
                inv_for_c=inv_for_c,
                inv_status=inv_status,
                row_currencies=effective_currencies,
                cur_formula_issue=cur_formula_issue,
                cur_raw_text=cur_raw_text,
                cur_invalid_raw=cur_invalid_raw,
                alloc_parsed=alloc_parsed,
                alloc_blank=alloc_blank,
                alloc_formula_issue=alloc_formula_issue,
                our_total_map=our_total_map,
                our_total_blank=our_total_blank,
                our_total_formula_issue=our_total_formula_issue,
                source_total_map=source_total_map,
                customs_col_map=customs_col_map,
                customs_col_ambiguous=customs_col_ambiguous,
                has_any_negative=has_any_negative,
                private_decisions=private_decisions,
                private_ours_expected=private_ours_expected,
                need_full_alloc_llm=need_full_alloc_llm,
                need_currency_llm=need_currency_llm,
                remarks_text=remarks_text,
                payment_note_text=payment_note_text,
                amount_source_text=amount_source_text,
                fee_cols_have_customs=fee_cols_have_customs,
                fee_cols_have_non_customs=fee_cols_have_non_customs,
            )
            pre_rows.append(pre)

            r_issue_types: list[str] = []
            details: dict[str, Any] = {}
            if not cur_formula_issue and not cur_invalid_raw:
                if need_currency_llm:
                    r_issue_types.append("currency")
                if need_full_alloc_llm:
                    r_issue_types.append("trucking_allocation")
                else:
                    priv_need = [cur for cur, (_, _, mode) in private_decisions.items() if mode == "need_llm"]
                    if priv_need:
                        r_issue_types.append("private_fee")
                        details["private_fee_currencies"] = [
                            {
                                "currency": cur,
                                "private_ours_sum": canonical_decimal_str(private_ours_expected[cur]),
                                "our_total": canonical_decimal_str(our_total_map.get(cur)) if our_total_map else None,
                                "has_negative_in_row": has_any_negative,
                            }
                            for cur in priv_need
                        ]

            if r_issue_types:
                # Plan §7 & M1-P6: pass all fee columns + 分摊说明 + 对应费用／付款说明 + 备注 + 金额出处
                priority_keys = (
                    *fee_col_keys,
                    "subtotal",
                    "currency",
                    "source_total",
                    "our_total",
                    "allocation_note",
                    "payment_note",
                    "remarks",
                    "amount_source",
                    "other_info",
                )
                priority_cols = [col_map[k] for k in priority_keys if k in col_map]
                row_issues.append(
                    RowIssueTask(
                        row_number=r,
                        issue_types=tuple(r_issue_types),
                        details=details,
                        evidence_cells=_collect_row_evidence_cells(
                            grid, spec.header_row, r, priority_cols=priority_cols
                        ),
                    )
                )

        return pre_rows, row_issues, expected_private_ours, expected_our_totals

    pre_rows, initial_issues, exp_priv, exp_our_tots = analyze_rows(matched)
    llm_calls_used = 0
    fallback = FallbackOutcome()

    if missing_tasks or initial_issues:
        sample_rows = _build_sample_rows_payload(grid, spec.header_row, data_rows) if missing_tasks else []
        fallback = resolve_file_fallback(
            grid,
            source_key=spec.source_key,
            relative_path=rel_path,
            header_row=spec.header_row,
            missing_columns=missing_tasks,
            row_issues=initial_issues,
            existing_mapped_cols=set(matched.values()),
            sample_rows=sample_rows,
            ai_service=ai_service,
            expected_private_ours=exp_priv,
            expected_our_totals=exp_our_tots,
        )
        if fallback.called:
            llm_calls_used = 1
        if fallback.column_mappings:
            for fk, mapping in fallback.column_mappings.items():
                matched[fk] = mapping.col_index
            # Re-analyze deterministically using newly mapped columns (0 extra LLM calls!)
            pre_rows, _, _, _ = analyze_rows(matched)

    notices: list[SummaryNotice] = []
    if fallback.service_error:
        notices.append(
            SummaryNotice(
                level=NOTICE_LEVEL_IMPORTANT,
                code="LLM_FALLBACK_ERROR",
                title="模型辅助读取未完成",
                message=(
                    f"{display_rel_path(rel_path)} 里有需要模型辅助判断的拖车明细项，{fallback.service_error}，"
                    "没能确认的项将按待补或缺列处理。"
                ),
                source_display=format_source_display(rel_path, spec.sheet_name),
                source_file=rel_path,
                sheet_name=spec.sheet_name,
                category="recognition",
                kind="uncertain",
            )
        )

    # Check missing columns after fallback
    blocking_missing = [
        s for s in _TRUCKING_COLUMNS if s.role == "blocking" and s.field_key not in matched
    ]
    for s in blocking_missing:
        notices.append(
            _missing_column_notice(entry, spec, s, extra_reason=fallback.failed_columns.get(s.field_key, ""))
        )
    if blocking_missing:
        return FileReadResult(
            relative_path=rel_path,
            source_key=spec.source_key,
            sha256=sha256,
            rows=(),
            notices=tuple(notices),
            skipped_into_summary=True,
            llm_calls_used=llm_calls_used,
        )

    missing_our_cols = [
        s for s in _TRUCKING_COLUMNS if s.role == "our_amount" and s.field_key not in matched
    ]
    for s in missing_our_cols:
        notices.append(
            _missing_column_notice(entry, spec, s, extra_reason=fallback.failed_columns.get(s.field_key, ""))
        )
    missing_our_amount_col = bool(missing_our_cols)

    missing_load_date_col = "loading_date" not in matched
    if missing_load_date_col:
        notices.append(
            _missing_column_notice(
                entry,
                spec,
                col_specs_by_key["loading_date"],
                extra_reason=fallback.failed_columns.get("loading_date", ""),
            )
        )

    rb_failures_by_row: dict[int, list[tuple[str, str]]] = {}
    for r_no, issue_t, reason in fallback.readback_failures:
        rb_failures_by_row.setdefault(r_no, []).append((issue_t, reason))

    rows_out: list[SummaryRow] = []
    origin_doc_invoices: dict[str, list[str]] = {}
    origin_doc_labels: dict[str, str] = {}
    extra_cols_order: list[str] = []
    extra_cols_seen: set[str] = set()

    for pre in pre_rows:
        r = pre.row_number
        pi_raw = nfc_text(grid.value(r, matched["pi_order"])).strip() if "pi_order" in matched else ""
        orig_doc = nfc_text(grid.value(r, matched["original_doc"])).strip() if "original_doc" in matched else ""
        orig_loc = nfc_text(grid.value(r, matched["original_loc"])).strip() if "original_loc" in matched else ""
        load_date = (
            parse_loading_date(grid.value(r, matched["loading_date"]))
            if not missing_load_date_col
            else ""
        )
        extra_fields, row_extra_cols = _extract_standard_extra_fields(
            grid,
            spec,
            r,
            llm_col_mappings=fallback.column_mappings,
            col_specs_by_key=col_specs_by_key,
        )
        # Fallback extraction of 出货记录｜行号 if not a direct column
        if f"{SHIPMENT_GROUP_PREFIX}行号" not in extra_fields:
            ship_ref_src = ""
            if "ship_status" in matched:
                ship_ref_src += "\n" + grid.cell_text(r, matched["ship_status"])
            if "other_info" in matched:
                ship_ref_src += "\n" + grid.cell_text(r, matched["other_info"])
            extracted_sr = _extract_shipment_row_from_text(ship_ref_src)
            if extracted_sr is not None:
                extra_fields[f"{SHIPMENT_GROUP_PREFIX}行号"] = extracted_sr
                if f"{SHIPMENT_GROUP_PREFIX}行号" not in row_extra_cols:
                    row_extra_cols.append(f"{SHIPMENT_GROUP_PREFIX}行号")

        for col_name in row_extra_cols:
            if col_name not in extra_cols_seen:
                extra_cols_seen.add(col_name)
                extra_cols_order.append(col_name)

        src_disp = format_source_display(rel_path, spec.sheet_name, r)
        row_label = pre.inv_raw or f"第 {r} 行"

        # Resolve currency list if currency col was blank (T2-B1)
        effective_currencies = list(pre.row_currencies)
        currency_from_llm = False
        currency_defaulted_cny = False
        currency_rb_err = next((msg for it, msg in rb_failures_by_row.get(r, ()) if it == "currency"), "")
        if not effective_currencies and not pre.cur_formula_issue and not pre.cur_invalid_raw:
            if r in fallback.row_currencies:
                effective_currencies = [str(fallback.row_currencies[r].value)]
                currency_from_llm = True
            elif r in fallback.row_currencies_not_specified:
                effective_currencies = ["CNY"]
                currency_defaulted_cny = True
                notices.append(
                    _currency_defaulted_cny_notice(
                        rel_path=rel_path,
                        spec=spec,
                        row_number=r,
                        row_label=row_label,
                    )
                )

        # Helper to emit one pending row when whole row cannot be split/resolved
        def emit_whole_row_pending(
            reason_text: str,
            *,
            emit_notice: bool = True,
            custom_notice: str | None = None,
            notice_code: str = "TRUCKING_PENDING_ROW",
            notice_title: str = "月结拖车费行按待补处理",
            notice_action: str = "",
        ) -> None:
            cur_val = effective_currencies[0] if effective_currencies else ""
            src_amt = pre.source_total_map.get(cur_val) if (pre.source_total_map and cur_val) else None
            fee_desc = _trucking_fee_description(pre.fee_cols_have_customs, pre.fee_cols_have_non_customs)
            if pre.inv_status == "multi":
                c_inc = INCLUSION_MULTI_INVOICE
                inv_c = ""
            elif pre.inv_status == "empty":
                c_inc = INCLUSION_NO_INVOICE
                inv_c = ""
            else:
                c_inc = INCLUSION_PENDING
                inv_c = pre.inv_for_c
            note_val = (
                f"币种为空，已按人民币计入；{reason_text}"
                if currency_defaulted_cny and reason_text
                else reason_text
            )
            rows_out.append(
                SummaryRow(
                    source_key=spec.source_key,
                    source_fee_type=spec.fee_type_label,
                    invoice_raw=pre.inv_raw,
                    invoice_for_c=inv_c,
                    c_inclusion=c_inc,
                    fee_description=fee_desc,
                    currency=cur_val,
                    source_amount=src_amt,
                    our_amount=None,
                    pi_order_raw=pi_raw,
                    loading_date=load_date,
                    exchange_rate=Decimal("1") if is_cny_currency(cur_val) else None,
                    category_amounts=empty_category_amounts(),
                    source_detail_file=rel_path,
                    source_sheet=spec.sheet_name,
                    source_row=r,
                    original_doc_name=orig_doc,
                    original_doc_location=orig_loc,
                    collection_note=note_val,
                    extra_fields=dict(extra_fields),
                    split_index=0,
                )
            )
            _register_origin_doc(
                origin_doc_invoices,
                origin_doc_labels,
                orig_doc,
                orig_doc,
                inv_c or pre.inv_raw,
            )
            if emit_notice:
                effective_action = notice_action or "请核对并修改归档目录里的拖车明细后重新汇总。"
                notices.append(
                    SummaryNotice(
                        level=NOTICE_LEVEL_IMPORTANT,
                        code=notice_code,
                        title=notice_title,
                        message=custom_notice or (
                            f"{row_label}：{reason_text}，按待补，不计入 C。"
                            f"{effective_action}"
                        ),
                        action=effective_action,
                        source_display=src_disp,
                        source_file=rel_path,
                        sheet_name=spec.sheet_name,
                        row_number=r,
                        category="amount",
                        kind="uncertain",
                    )
                )

        trucking_default_action = "请核对并修改归档目录里的拖车明细后重新汇总。"
        trucking_amount_issues: list[str] = []
        if not missing_our_amount_col:
            if pre.alloc_formula_issue:
                trucking_amount_issues.append(pre.alloc_formula_issue)
            elif pre.alloc_blank:
                trucking_amount_issues.append("“分摊说明”为空")
            if pre.our_total_formula_issue:
                trucking_amount_issues.append(pre.our_total_formula_issue)
            elif pre.our_total_blank:
                trucking_amount_issues.append("“我方承担合计”为空")

        if pre.cur_formula_issue:
            cur_reasons = [pre.cur_formula_issue, *trucking_amount_issues]
            emit_whole_row_pending(
                "；".join(cur_reasons),
                notice_action=_build_pending_action_text(
                    cur_reasons,
                    default_action=trucking_default_action,
                ),
            )
            continue

        if pre.cur_invalid_raw:
            cur_disp = _format_invalid_currency_display(pre.cur_invalid_raw)
            extra_uncached = [
                m for m in trucking_amount_issues if _UNCACHED_FORMULA_REASON_MARKER in m
            ]
            if extra_uncached:
                cur_reasons = [f"币种填的‘{cur_disp}’认不出", *extra_uncached]
                cur_action = _build_pending_action_text(
                    cur_reasons,
                    default_action=trucking_default_action,
                    invalid_currency=True,
                )
                reason_joined = "；".join(cur_reasons)
                emit_whole_row_pending(
                    f"{reason_joined}，按待补，不计入 C；{_INVALID_CURRENCY_ACTION_TEXT.rstrip('。')}",
                    custom_notice=f"{src_disp}（{row_label}）：{reason_joined}，按待补，不计入 C。{cur_action}",
                    notice_code="INVALID_CURRENCY",
                    notice_title="币种写法无法识别，按待补处理",
                    notice_action=cur_action,
                )
            else:
                emit_whole_row_pending(
                    f"币种填的‘{cur_disp}’认不出，按待补，不计入 C；{_INVALID_CURRENCY_ACTION_TEXT.rstrip('。')}",
                    custom_notice=(
                        f"{src_disp}（{row_label}）：币种填的‘{cur_disp}’认不出，按待补，不计入 C。"
                        f"{_INVALID_CURRENCY_ACTION_TEXT}"
                    ),
                    notice_code="INVALID_CURRENCY",
                    notice_title="币种写法无法识别，按待补处理",
                    notice_action=_INVALID_CURRENCY_ACTION_TEXT,
                )
            continue

        if not effective_currencies and (currency_rb_err or pre.need_currency_llm):
            reason_txt = currency_rb_err or "币种为空，没能从本行其他格确认币种"
            extra_uncached = [
                m for m in trucking_amount_issues if _UNCACHED_FORMULA_REASON_MARKER in m
            ]
            cur_reasons = [reason_txt, *extra_uncached]
            cur_action = _build_pending_action_text(
                cur_reasons,
                default_action=trucking_default_action,
            )
            reason_joined = "；".join(cur_reasons)
            emit_whole_row_pending(
                reason_joined,
                custom_notice=(
                    f"{src_disp}（{row_label}）：{reason_joined}，按待补，不计入 C。"
                    f"{cur_action}"
                ),
                notice_action=cur_action,
            )
            continue

        if missing_our_amount_col:
            emit_whole_row_pending("缺少“分摊说明”或“我方承担合计”列，按待补，不计入 C", emit_notice=False)
            continue

        if trucking_amount_issues:
            has_formula_issue = bool(pre.alloc_formula_issue or pre.our_total_formula_issue)
            reason_text = (
                "；".join(trucking_amount_issues)
                if has_formula_issue
                else "、".join(trucking_amount_issues)
            )
            emit_whole_row_pending(
                reason_text,
                notice_action=_build_pending_action_text(
                    trucking_amount_issues,
                    default_action=trucking_default_action,
                ),
            )
            continue

        # Path A: Full allocation fallback from LLM (when 分摊说明 was altered/unparseable)
        if pre.need_full_alloc_llm:
            verified_allocs = fallback.row_trucking_allocations.get(r)
            if not verified_allocs:
                rb_err = next(
                    (msg for it, msg in rb_failures_by_row.get(r, ()) if it == "trucking_allocation"),
                    "",
                )
                emit_whole_row_pending(rb_err or "拖车“分摊说明”或“我方承担合计”读不出，没能确认分摊")
                continue

            split_currencies = [a.currency for a in verified_allocs]
            has_customs_row = any(a.customs_ours != 0 for a in verified_allocs) or pre.fee_cols_have_customs
            has_non_customs_row = any(a.trucking_ours != 0 for a in verified_allocs) or pre.fee_cols_have_non_customs
            fee_desc = _trucking_fee_description(has_customs_row, has_non_customs_row)

            for s_idx, alloc in enumerate(verified_allocs):
                cur = alloc.currency
                src_amt = alloc.source_total
                if src_amt is None and pre.source_total_map:
                    src_amt = pre.source_total_map.get(cur)
                note_parts = []
                if len(verified_allocs) > 1:
                    if s_idx == 0:
                        note_parts.append(
                            f"来源第 {r} 行含 {'、'.join(split_currencies)} {len(split_currencies)} 个币种，"
                            f"按币种拆为 {len(split_currencies)} 行（本行 {cur}）"
                        )
                    else:
                        note_parts.append(f"同属来源第 {r} 行（本行 {cur}）")
                if currency_defaulted_cny:
                    note_parts.append("币种为空，已按人民币计入")
                note_parts.append("分摊说明已按本行原文确认")

                cat_amounts = empty_category_amounts()
                if pre.inv_status == "multi":
                    c_inc = INCLUSION_MULTI_INVOICE
                    inv_c = ""
                    if s_idx == 0:
                        notices.append(
                            SummaryNotice(
                                level=NOTICE_LEVEL_IMPORTANT,
                                code="MULTI_INVOICE_ROW",
                                title="一行含多个 Invoice",
                                message=(
                                    f"{row_label}：一行含多个 Invoice，未进 C。"
                                    "请在归档目录里的拖车明细改为唯一 Invoice 后重新汇总。"
                                ),
                                source_display=src_disp,
                                source_file=rel_path,
                                sheet_name=spec.sheet_name,
                                row_number=r,
                                category="invoice",
                                kind="conflict",
                            )
                        )
                elif pre.inv_status == "empty":
                    c_inc = INCLUSION_NO_INVOICE
                    inv_c = ""
                    if s_idx == 0:
                        notices.append(
                            SummaryNotice(
                                level=NOTICE_LEVEL_GENERAL,
                                code="NO_INVOICE_ROW",
                                title="无 Invoice 行只留在大表",
                                message=f"{fee_desc} {canonical_decimal_str(alloc.our_total)} {cur}：没有 Invoice，只留在本表。",
                                source_display=src_disp,
                                source_file=rel_path,
                                sheet_name=spec.sheet_name,
                                row_number=r,
                                category="invoice",
                                kind="info",
                            )
                        )
                else:
                    c_inc = INCLUSION_INCLUDED
                    inv_c = pre.inv_for_c
                    cat_amounts[CAT_CUSTOMS_FEE] = alloc.customs_ours
                    cat_amounts[CAT_TRUCKING_TRANSPORT] = alloc.trucking_ours

                rows_out.append(
                    SummaryRow(
                        source_key=spec.source_key,
                        source_fee_type=spec.fee_type_label,
                        invoice_raw=pre.inv_raw,
                        invoice_for_c=inv_c,
                        c_inclusion=c_inc,
                        fee_description=fee_desc,
                        currency=cur,
                        source_amount=src_amt,
                        our_amount=alloc.our_total,
                        pi_order_raw=pi_raw,
                        loading_date=load_date,
                        exchange_rate=Decimal("1") if is_cny_currency(cur) else None,
                        category_amounts=cat_amounts,
                        source_detail_file=rel_path,
                        source_sheet=spec.sheet_name,
                        source_row=r,
                        original_doc_name=orig_doc,
                        original_doc_location=orig_loc,
                        collection_note="；".join(note_parts),
                        extra_fields=dict(extra_fields),
                        split_index=s_idx,
                    )
                )
                _register_origin_doc(
                    origin_doc_invoices,
                    origin_doc_labels,
                    orig_doc,
                    orig_doc,
                    inv_c or pre.inv_raw,
                )
            continue

        # Path B: Standard parsed 分摊说明 (with Step 1 arithmetic / Step 2 LLM / Step 3 待补 for 私付杂费)
        assert pre.alloc_parsed is not None
        scopes = list(pre.alloc_parsed.scopes)
        our_total_map_eff = dict(pre.our_total_map) if pre.our_total_map is not None else None
        source_total_map_eff = dict(pre.source_total_map) if pre.source_total_map is not None else None
        customs_col_map_eff = dict(pre.customs_col_map) if pre.customs_col_map is not None else None
        customs_col_amb_eff = pre.customs_col_ambiguous
        # If scopes/totals missed currency and LLM resolved single currency or confirmed not_specified->CNY, backfill deterministically
        if (currency_from_llm or currency_defaulted_cny) and len(effective_currencies) == 1:
            scopes = [
                _ParsedTruckingScope(s.scope, s.currency or effective_currencies[0], s.original, s.ours, s.difference)
                for s in scopes
            ]
            if our_total_map_eff is None and "our_total" in matched and not pre.our_total_blank and not pre.our_total_formula_issue:
                ot_map, _, ot_amb = _parse_currency_amount_cell(
                    grid.value(r, matched["our_total"]), effective_currencies
                )
                if not ot_amb and ot_map is not None:
                    our_total_map_eff = ot_map
            if source_total_map_eff is None and "source_total" in matched:
                st_map, _, st_amb = _parse_currency_amount_cell(
                    grid.value(r, matched["source_total"]), effective_currencies
                )
                if not st_amb and st_map is not None:
                    source_total_map_eff = st_map
            if (customs_col_map_eff is None or customs_col_amb_eff) and "fee_customs" in matched:
                c_map, _, c_amb = _parse_currency_amount_cell(
                    grid.value(r, matched["fee_customs"]), effective_currencies
                )
                if not c_amb and c_map is not None:
                    customs_col_map_eff = c_map
                    customs_col_amb_eff = False

        ordered_currencies: list[str] = []
        for cur in (
            *(s.currency for s in scopes if s.currency),
            *(our_total_map_eff.keys() if our_total_map_eff else ()),
            *effective_currencies,
        ):
            if cur and cur not in ordered_currencies:
                ordered_currencies.append(cur)

        if not ordered_currencies:
            emit_whole_row_pending("未能识别本行币种")
            continue

        has_customs_row = any(s.scope == "报关" for s in scopes) or pre.fee_cols_have_customs
        has_non_customs_row = any(s.scope == "非报关" for s in scopes) or pre.fee_cols_have_non_customs
        # Also reflect private fee classifications into row-level description
        for cur in ordered_currencies:
            if cur in pre.private_decisions:
                pc, pt, mode = pre.private_decisions[cur]
                if mode == "need_llm" and (r, cur) in fallback.row_private_fees:
                    vp = fallback.row_private_fees[(r, cur)]
                    pc, pt = vp.customs_ours, vp.trucking_ours
                if pc != 0:
                    has_customs_row = True
                if pt != 0:
                    has_non_customs_row = True
        fee_desc = _trucking_fee_description(has_customs_row, has_non_customs_row)

        emitted_multi_or_empty_notice = False
        for s_idx, cur in enumerate(ordered_currencies):
            cur_scopes = [s for s in scopes if s.currency == cur]
            base_customs = sum((s.ours for s in cur_scopes if s.scope == "报关"), Decimal("0"))
            base_trucking = sum((s.ours for s in cur_scopes if s.scope == "非报关"), Decimal("0"))
            orig_sum = sum((s.original for s in cur_scopes), Decimal("0")) if cur_scopes else None
            src_amt = source_total_map_eff.get(cur) if source_total_map_eff else orig_sum
            if src_amt is None:
                src_amt = orig_sum

            note_parts: list[str] = []
            if len(ordered_currencies) > 1:
                if s_idx == 0:
                    note_parts.append(
                        f"来源第 {r} 行含 {'、'.join(ordered_currencies)} {len(ordered_currencies)} 个币种，"
                        f"按币种拆为 {len(ordered_currencies)} 行（本行 {cur}）"
                    )
                else:
                    note_parts.append(f"同属来源第 {r} 行（本行 {cur}）")

            if currency_from_llm:
                vc = fallback.row_currencies[r]
                ev_clause = _format_evidence_clause((VerifiedEvidence(vc.header_text, vc.quote),))
                note_parts.append(
                    f"币种 {cur}，依据{ev_clause}" if ev_clause else "币种已按本行原文确认"
                )
            elif currency_defaulted_cny:
                note_parts.append("币种为空，已按人民币计入")

            # Resolve private fee for this currency
            priv_customs = Decimal("0")
            priv_trucking = Decimal("0")
            priv_unresolved = False
            priv_rb_err = ""

            if cur in pre.private_decisions:
                pc, pt, mode = pre.private_decisions[cur]
                if mode == "arithmetic":
                    priv_customs, priv_trucking = pc, pt
                else:
                    verified_priv = fallback.row_private_fees.get((r, cur))
                    if verified_priv is not None:
                        priv_customs = verified_priv.customs_ours
                        priv_trucking = verified_priv.trucking_ours
                        note_parts.append(_format_private_fee_note(verified_priv))
                    else:
                        priv_unresolved = True
                        priv_rb_err = next(
                            (msg for it, msg in rb_failures_by_row.get(r, ()) if it == f"private_fee:{cur}"),
                            "",
                        )
            else:
                late_priv_scopes = [s for s in cur_scopes if s.scope == "私付杂费"]
                if late_priv_scopes:
                    priv_orig_sum = sum((s.original for s in late_priv_scopes), Decimal("0"))
                    priv_ours_sum = sum((s.ours for s in late_priv_scopes), Decimal("0"))
                    decided_late = False
                    if (
                        not pre.has_any_negative
                        and not customs_col_amb_eff
                        and customs_col_map_eff is not None
                    ):
                        customs_col_val = customs_col_map_eff.get(cur, Decimal("0"))
                        customs_scope_orig = sum(
                            (s.original for s in cur_scopes if s.scope == "报关"),
                            Decimal("0"),
                        )
                        diff = customs_col_val - customs_scope_orig
                        if priv_orig_sum == 0 and priv_ours_sum == 0 and diff == 0:
                            decided_late = True
                        elif priv_orig_sum > 0 and diff == 0:
                            if not _has_contrary_private_fee_evidence(
                                pre.remarks_text, pre.payment_note_text, pre.amount_source_text, "trucking"
                            ):
                                priv_trucking = priv_ours_sum
                                decided_late = True
                        elif priv_orig_sum > 0 and diff == priv_orig_sum:
                            if not _has_contrary_private_fee_evidence(
                                pre.remarks_text, pre.payment_note_text, pre.amount_source_text, "customs"
                            ):
                                priv_customs = priv_ours_sum
                                decided_late = True
                    if not decided_late:
                        priv_unresolved = True

            total_customs = base_customs + priv_customs
            total_trucking = base_trucking + priv_trucking
            sum_ours = total_customs + total_trucking

            # Reconcile against 我方承担合计 (Spec §2 line 179)
            our_total_expected = our_total_map_eff.get(cur) if our_total_map_eff is not None else None
            reconcile_failed = (our_total_expected is None) or (sum_ours != our_total_expected)

            cat_amounts = empty_category_amounts()
            final_our_amt: Decimal | None = sum_ours

            if priv_unresolved:
                # Step 3: No basis -> 待补 + important notice naming file, sheet, row, and example
                final_our_amt = None
                priv_amt_hint = canonical_decimal_str(pre.private_ours_expected.get(cur)) or "50"
                if pre.inv_status == "multi":
                    c_inc = INCLUSION_MULTI_INVOICE
                    inv_c = ""
                elif pre.inv_status == "empty":
                    c_inc = INCLUSION_NO_INVOICE
                    inv_c = ""
                else:
                    c_inc = INCLUSION_PENDING
                    inv_c = pre.inv_for_c
                reason_head = priv_rb_err or "私付杂费缺少明确的费用类别依据"
                note_parts.append(f"{reason_head}，按待补，不计入 C")
                notices.append(
                    SummaryNotice(
                        level=NOTICE_LEVEL_IMPORTANT,
                        code="TRUCKING_PRIVATE_FEE_UNRESOLVED",
                        title="拖车私付杂费缺少归类依据，按待补处理",
                        message=(
                            f"{row_label}（{cur}）：{reason_head}，按待补，不计入 C。"
                            f"请在 {display_rel_path(rel_path)} 的“{spec.sheet_name}”第 {r} 行“备注”中补写归属"
                            f"（例如写“私付杂费 {priv_amt_hint} 属报关”或“私付杂费 {priv_amt_hint} 属拖车”），"
                            "保存后重新汇总。"
                        ),
                        source_display=src_disp,
                        source_file=rel_path,
                        sheet_name=spec.sheet_name,
                        row_number=r,
                        category="amount",
                        kind="uncertain",
                    )
                )
            elif reconcile_failed:
                final_our_amt = None
                if pre.inv_status == "multi":
                    c_inc = INCLUSION_MULTI_INVOICE
                    inv_c = ""
                elif pre.inv_status == "empty":
                    c_inc = INCLUSION_NO_INVOICE
                    inv_c = ""
                else:
                    c_inc = INCLUSION_PENDING
                    inv_c = pre.inv_for_c
                exp_txt = canonical_decimal_str(our_total_expected) if our_total_expected is not None else "空"
                sum_txt = canonical_decimal_str(sum_ours) or "0"
                note_parts.append(
                    f"分摊说明各范围“我方”之和（{cur} {sum_txt}）与“我方承担合计”（{cur} {exp_txt}）不一致，按待补，不计入 C"
                )
                notices.append(
                    SummaryNotice(
                        level=NOTICE_LEVEL_IMPORTANT,
                        code="TRUCKING_ALLOCATION_MISMATCH",
                        title="拖车分摊说明与我方承担合计不一致",
                        message=(
                            f"{row_label}（{cur}）：分摊说明各范围“我方”之和（{sum_txt}）与“我方承担合计”（{exp_txt}）对不上，"
                            "按待补，不计入 C。请在归档目录里的拖车明细同时核对并修改“分摊说明”和“我方承担合计”后重新汇总。"
                        ),
                        source_display=src_disp,
                        source_file=rel_path,
                        sheet_name=spec.sheet_name,
                        row_number=r,
                        category="amount",
                        kind="conflict",
                    )
                )
            elif pre.inv_status == "multi":
                c_inc = INCLUSION_MULTI_INVOICE
                inv_c = ""
                note_parts.append("一行含多个 Invoice，未进 C")
                if not emitted_multi_or_empty_notice:
                    emitted_multi_or_empty_notice = True
                    notices.append(
                        SummaryNotice(
                            level=NOTICE_LEVEL_IMPORTANT,
                            code="MULTI_INVOICE_ROW",
                            title="一行含多个 Invoice",
                            message=(
                                f"{row_label}：一行含多个 Invoice，未进 C。"
                                "请在归档目录里的拖车明细改为唯一 Invoice 后重新汇总。"
                            ),
                            source_display=src_disp,
                            source_file=rel_path,
                            sheet_name=spec.sheet_name,
                            row_number=r,
                            category="invoice",
                            kind="conflict",
                        )
                    )
            elif pre.inv_status == "empty":
                c_inc = INCLUSION_NO_INVOICE
                inv_c = ""
                note_parts.append("来源发票号空白，只留在本表")
                if not emitted_multi_or_empty_notice:
                    emitted_multi_or_empty_notice = True
                    notices.append(
                        SummaryNotice(
                            level=NOTICE_LEVEL_GENERAL,
                            code="NO_INVOICE_ROW",
                            title="无 Invoice 行只留在大表",
                            message=f"{fee_desc} {canonical_decimal_str(sum_ours)} {cur}：没有 Invoice，只留在本表。",
                            source_display=src_disp,
                            source_file=rel_path,
                            sheet_name=spec.sheet_name,
                            row_number=r,
                            category="invoice",
                            kind="info",
                        )
                    )
            else:
                c_inc = INCLUSION_INCLUDED
                inv_c = pre.inv_for_c
                # Trucking ALWAYS writes both customs_fee and trucking_transport (including 0)
                cat_amounts[CAT_CUSTOMS_FEE] = total_customs
                cat_amounts[CAT_TRUCKING_TRANSPORT] = total_trucking

            rows_out.append(
                SummaryRow(
                    source_key=spec.source_key,
                    source_fee_type=spec.fee_type_label,
                    invoice_raw=pre.inv_raw,
                    invoice_for_c=inv_c,
                    c_inclusion=c_inc,
                    fee_description=fee_desc,
                    currency=cur,
                    source_amount=src_amt,
                    our_amount=final_our_amt,
                    pi_order_raw=pi_raw,
                    loading_date=load_date,
                    exchange_rate=Decimal("1") if is_cny_currency(cur) else None,
                    category_amounts=cat_amounts,
                    source_detail_file=rel_path,
                    source_sheet=spec.sheet_name,
                    source_row=r,
                    original_doc_name=orig_doc,
                    original_doc_location=orig_loc,
                    collection_note="；".join(dict.fromkeys(p for p in note_parts if p)),
                    extra_fields=dict(extra_fields),
                    split_index=s_idx,
                )
            )
            _register_origin_doc(
                origin_doc_invoices,
                origin_doc_labels,
                orig_doc,
                orig_doc,
                inv_c or pre.inv_raw,
            )

    return FileReadResult(
        relative_path=rel_path,
        source_key=spec.source_key,
        sha256=sha256,
        rows=tuple(rows_out),
        notices=tuple(notices),
        origin_doc_invoices=_finalize_origin_map(origin_doc_invoices),
        origin_doc_labels=origin_doc_labels,
        skipped_into_summary=False,
        extra_columns_order=tuple(extra_cols_order),
        llm_calls_used=llm_calls_used,
    )


# ---------------------------------------------------------------------------
# Reader 3: 独立报关费月结账单整理 / 独立报关费明细 (费用核对明细)
# ---------------------------------------------------------------------------

def _parse_origin_from_other_info(other_text: str) -> tuple[str, str]:
    """Extract ``(original_doc_name, original_doc_location)`` from ``来源：《...》...``."""
    if not other_text:
        return ("", "")
    for line in nfc_text(other_text).replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        m = _ORIGIN_FROM_OTHER_RE.match(line.strip())
        if m:
            return (m.group(1).strip(), m.group(2).strip())
    return ("", "")


def _build_customs_fee_description(
    customs_amt: Decimal | None,
    tax_amt: Decimal | None,
    port_amt: Decimal | None,
    other_amt: Decimal | None,
) -> str:
    parts: list[str] = []
    for label, amt in (
        ("报关费", customs_amt),
        ("税额", tax_amt),
        ("港杂费", port_amt),
        ("其他费用", other_amt),
    ):
        if amt is not None and amt != 0:
            parts.append(f"{label} {canonical_decimal_str(amt)}")
    if parts:
        return f"报关结算（{'、'.join(parts)}）"
    return "报关结算"


def _read_independent_customs(
    entry: ArchiveFileEntry,
    spec: SourceSpec,
    grid: SheetGrid,
    ai_service: object | None,
) -> FileReadResult:
    rel_path = normalize_rel_path(entry.relative_path)
    sha256 = entry.sha256 or ""
    col_specs_by_key = {s.field_key: s for s in _CUSTOMS_COLUMNS}
    matched, _ = _match_headers(grid, spec.header_row, _CUSTOMS_COLUMNS)
    missing_tasks = _build_missing_column_tasks(_CUSTOMS_COLUMNS, matched)

    data_rows: list[int] = []
    key_cols_for_skip = tuple(
        matched[k] for k in ("other_info", "pi_order", "original_doc") if k in matched
    )
    for r in range(spec.header_row + 1, grid.max_row + 1):
        skip, stop = _is_non_data_row(grid, r, is_inland=False, key_cols=key_cols_for_skip)
        if stop:
            break
        if not skip:
            data_rows.append(r)

    def scan_row_issues(col_map: Mapping[str, int]) -> list[RowIssueTask]:
        issues: list[RowIssueTask] = []
        for r in data_rows:
            # T3 C3: a row already pending due to unrecognized/broken dedicated 币种 column never goes to LLM
            currency_needs_llm = False
            if "currency" in col_map:
                cur_col = col_map["currency"]
                if grid.is_uncached_formula(r, cur_col) or grid.is_excel_error(r, cur_col):
                    continue
                cur_list, cur_invalid_raw = _parse_dedicated_currency_cell(grid.value(r, cur_col))
                if cur_invalid_raw:
                    continue
                if not cur_list:
                    # T2-B1: blank currency cell always goes to batched LLM with full row cells
                    currency_needs_llm = True

            r_issues: list[str] = []
            details: dict[str, Any] = {}
            priority: list[int] = []
            if "our_amount" in col_map:
                _, st = _parse_scalar_amount(grid, r, col_map["our_amount"])
                if st == "text":
                    r_issues.append("our_amount")
                    priority.append(col_map["our_amount"])
                    details["our_amount_raw"] = grid.cell_text(r, col_map["our_amount"])
            if "source_amount" in col_map:
                _, st = _parse_scalar_amount(grid, r, col_map["source_amount"])
                if st == "text":
                    r_issues.append("source_amount")
                    priority.append(col_map["source_amount"])
                    details["source_amount_raw"] = grid.cell_text(r, col_map["source_amount"])
            if currency_needs_llm:
                r_issues.append("currency")
                priority.append(col_map["currency"])
            if r_issues:
                issues.append(
                    RowIssueTask(
                        row_number=r,
                        issue_types=tuple(r_issues),
                        details=details,
                        evidence_cells=_collect_row_evidence_cells(
                            grid, spec.header_row, r, priority_cols=priority
                        ),
                    )
                )
        return issues

    initial_issues = scan_row_issues(matched)
    llm_calls_used = 0
    fallback = FallbackOutcome()

    if missing_tasks or initial_issues:
        sample_rows = _build_sample_rows_payload(grid, spec.header_row, data_rows) if missing_tasks else []
        fallback = resolve_file_fallback(
            grid,
            source_key=spec.source_key,
            relative_path=rel_path,
            header_row=spec.header_row,
            missing_columns=missing_tasks,
            row_issues=initial_issues,
            existing_mapped_cols=set(matched.values()),
            sample_rows=sample_rows,
            ai_service=ai_service,
        )
        if fallback.called:
            llm_calls_used = 1
        for fk, mapping in fallback.column_mappings.items():
            matched[fk] = mapping.col_index

    notices: list[SummaryNotice] = []
    if fallback.service_error:
        notices.append(
            SummaryNotice(
                level=NOTICE_LEVEL_IMPORTANT,
                code="LLM_FALLBACK_ERROR",
                title="模型辅助读取未完成",
                message=(
                    f"{display_rel_path(rel_path)} 里有需要模型辅助判断的内容，{fallback.service_error}，"
                    "没能确认的项将按待补或缺列处理。"
                ),
                source_display=format_source_display(rel_path, spec.sheet_name),
                source_file=rel_path,
                sheet_name=spec.sheet_name,
                category="recognition",
                kind="uncertain",
            )
        )

    blocking_missing = [
        s for s in _CUSTOMS_COLUMNS if s.role == "blocking" and s.field_key not in matched
    ]
    for s in blocking_missing:
        notices.append(
            _missing_column_notice(entry, spec, s, extra_reason=fallback.failed_columns.get(s.field_key, ""))
        )
    if blocking_missing:
        return FileReadResult(
            relative_path=rel_path,
            source_key=spec.source_key,
            sha256=sha256,
            rows=(),
            notices=tuple(notices),
            skipped_into_summary=True,
            llm_calls_used=llm_calls_used,
        )

    missing_our_amount_col = "our_amount" not in matched
    if missing_our_amount_col:
        notices.append(
            _missing_column_notice(
                entry,
                spec,
                col_specs_by_key["our_amount"],
                extra_reason=fallback.failed_columns.get("our_amount", ""),
            )
        )
    missing_load_date_col = "loading_date" not in matched
    if missing_load_date_col:
        notices.append(
            _missing_column_notice(
                entry,
                spec,
                col_specs_by_key["loading_date"],
                extra_reason=fallback.failed_columns.get("loading_date", ""),
            )
        )

    rb_failures_by_row: dict[int, list[tuple[str, str]]] = {}
    for r_no, issue_t, reason in fallback.readback_failures:
        rb_failures_by_row.setdefault(r_no, []).append((issue_t, reason))

    rows_out: list[SummaryRow] = []
    origin_doc_invoices: dict[str, list[str]] = {}
    origin_doc_labels: dict[str, str] = {}
    extra_cols_order: list[str] = []
    extra_cols_seen: set[str] = set()

    for r in data_rows:
        inv_raw, inv_for_c, inv_status = detect_invoice_status(grid.value(r, matched["invoice"]))
        pi_raw = nfc_text(grid.value(r, matched["pi_order"])).strip() if "pi_order" in matched else ""
        other_info = grid.cell_text(r, matched["other_info"]) if "other_info" in matched else ""
        parsed_doc, parsed_loc = _parse_origin_from_other_info(other_info)
        orig_doc = (
            nfc_text(grid.value(r, matched["original_doc"])).strip()
            if "original_doc" in matched
            else ""
        ) or parsed_doc
        orig_loc = (
            nfc_text(grid.value(r, matched["original_loc"])).strip()
            if "original_loc" in matched
            else ""
        ) or parsed_loc
        load_date = (
            parse_loading_date(grid.value(r, matched["loading_date"]))
            if not missing_load_date_col
            else ""
        )

        # Fee breakdown for description
        c_amt = _parse_scalar_amount(grid, r, matched["customs_fee"])[0] if "customs_fee" in matched else None
        t_amt = _parse_scalar_amount(grid, r, matched["tax_fee"])[0] if "tax_fee" in matched else None
        p_amt = _parse_scalar_amount(grid, r, matched["port_fee"])[0] if "port_fee" in matched else None
        o_amt = _parse_scalar_amount(grid, r, matched["other_fee"])[0] if "other_fee" in matched else None
        fee_desc = _build_customs_fee_description(c_amt, t_amt, p_amt, o_amt)

        notes_parts: list[str] = []
        pending_reasons: list[str] = []
        row_label = inv_raw or f"第 {r} 行"
        src_disp = format_source_display(rel_path, spec.sheet_name, r)

        # Currency (Spec §2, T2-B1: blank -> LLM; T2-B2 & T3-C3: unrecognized -> pending + important, 0 LLM/rate)
        cur_col = matched["currency"]
        currency = ""
        invalid_currency = False
        cur_formula_broken = False
        if grid.is_uncached_formula(r, cur_col):
            cur_formula_broken = True
            pending_reasons.append("“币种”为公式且未保存计算结果")
        elif grid.is_excel_error(r, cur_col):
            cur_formula_broken = True
            pending_reasons.append("“币种”公式计算出错")
        else:
            raw_cur = grid.value(r, cur_col)
            cur_list, cur_invalid_raw = _parse_dedicated_currency_cell(raw_cur)
            if cur_list:
                currency = cur_list[0]
            elif cur_invalid_raw:
                invalid_currency = True
                cur_disp = _format_invalid_currency_display(cur_invalid_raw)
                pending_reasons.append(f"币种填的‘{cur_disp}’认不出")
            else:
                verified_cur = fallback.row_currencies.get(r)
                if verified_cur is not None:
                    currency = str(verified_cur.value)
                    ev_clause = _format_evidence_clause(
                        (VerifiedEvidence(verified_cur.header_text, verified_cur.quote),)
                    )
                    notes_parts.append(
                        f"币种 {currency}，依据{ev_clause}"
                        if ev_clause
                        else "币种已按本行原文确认"
                    )
                elif r in fallback.row_currencies_not_specified:
                    currency = "CNY"
                    notes_parts.append("币种为空，已按人民币计入")
                    notices.append(
                        _currency_defaulted_cny_notice(
                            rel_path=rel_path,
                            spec=spec,
                            row_number=r,
                            row_label=row_label,
                        )
                    )
                else:
                    rb_err = next((msg for it, msg in rb_failures_by_row.get(r, ()) if it == "currency"), "")
                    pending_reasons.append(rb_err or "币种为空，没能从本行其他格确认币种")

        row_skipped_llm = invalid_currency or cur_formula_broken

        # Source amount
        source_amt: Decimal | None = None
        if "source_amount" in matched:
            source_amt, src_st = _parse_scalar_amount(grid, r, matched["source_amount"])
            if not row_skipped_llm and src_st == "text" and (r, "source_amount") in fallback.row_amounts:
                source_amt = fallback.row_amounts[(r, "source_amount")].value

        # Our amount (本行请款金额)
        our_amt: Decimal | None = None
        if missing_our_amount_col:
            pending_reasons.append("缺少“本行请款金额”列")
        else:
            our_amt, our_st = _parse_scalar_amount(grid, r, matched["our_amount"])
            if our_st == "ok":
                if "our_amount" in fallback.column_mappings:
                    hdr_used = fallback.column_mappings["our_amount"].header_text
                    notes_parts.append(f"已按表头“{hdr_used}”读取")
            elif our_st == "empty":
                pending_reasons.append("独立报关“本行请款金额”为空")
            elif our_st == "uncached_formula":
                pending_reasons.append("“本行请款金额”为公式且未保存计算结果")
            elif our_st == "excel_error":
                pending_reasons.append("“本行请款金额”公式计算出错")
            elif our_st == "text":
                if not row_skipped_llm:
                    verified_amt = fallback.row_amounts.get((r, "our_amount"))
                    if verified_amt is not None:
                        our_amt = verified_amt.value
                        ev_clause = _format_evidence_clause(
                            (VerifiedEvidence(verified_amt.header_text, verified_amt.quote),)
                        )
                        notes_parts.append(
                            f"请款金额 {canonical_decimal_str(our_amt)}，依据{ev_clause}"
                            if ev_clause
                            else "请款金额已按本行文字确认"
                        )
                    else:
                        rb_err = next((msg for it, msg in rb_failures_by_row.get(r, ()) if it == "our_amount"), "")
                        pending_reasons.append(rb_err or "“本行请款金额”金额不是数字，没能确认金额")

        cat_amounts = empty_category_amounts()
        row_pending_reasons = (
            [p for p in pending_reasons if p != "缺少“本行请款金额”列"]
            if missing_our_amount_col
            else list(pending_reasons)
        )
        customs_has_uncached_formula = any(
            _UNCACHED_FORMULA_REASON_MARKER in p for p in row_pending_reasons
        )
        customs_pending_action = _build_pending_action_text(
            row_pending_reasons,
            default_action="请在归档目录里的独立报关明细补全或修正后重新汇总。",
            invalid_currency=invalid_currency,
        )
        if invalid_currency:
            customs_pending_code = "INVALID_CURRENCY"
            customs_pending_title = "币种写法无法识别，按待补处理"
        else:
            customs_pending_code = "PENDING_ROW"
            customs_pending_title = "独立报关费用行按待补处理"

        if inv_status == "multi":
            c_inclusion = INCLUSION_MULTI_INVOICE
            inv_for_c = ""
            notes_parts.append("一行含多个 Invoice，未进 C")
            notices.append(
                SummaryNotice(
                    level=NOTICE_LEVEL_IMPORTANT,
                    code="MULTI_INVOICE_ROW",
                    title="一行含多个 Invoice",
                    message=(
                        f"{row_label}：一行含多个 Invoice，未进 C。"
                        "请在归档目录里的独立报关明细改为唯一 Invoice 后重新汇总。"
                    ),
                    source_display=src_disp,
                    source_file=rel_path,
                    sheet_name=spec.sheet_name,
                    row_number=r,
                    category="invoice",
                    kind="conflict",
                )
            )
            if (invalid_currency or customs_has_uncached_formula) and row_pending_reasons:
                notices.append(
                    SummaryNotice(
                        level=NOTICE_LEVEL_IMPORTANT,
                        code=customs_pending_code,
                        title=customs_pending_title,
                        message=f"{src_disp}（{row_label}）：{'；'.join(row_pending_reasons)}。{customs_pending_action}",
                        action=customs_pending_action,
                        source_display=src_disp,
                        source_file=rel_path,
                        sheet_name=spec.sheet_name,
                        row_number=r,
                        category="amount",
                        kind="missing",
                    )
                )
        elif inv_status == "empty":
            c_inclusion = INCLUSION_NO_INVOICE
            inv_for_c = ""
            notes_parts.append("来源发票号空白，只留在本表")
            amt_txt = f" {canonical_decimal_str(our_amt)} {currency}" if our_amt is not None else ""
            notices.append(
                SummaryNotice(
                    level=NOTICE_LEVEL_GENERAL,
                    code="NO_INVOICE_ROW",
                    title="无 Invoice 行只留在大表",
                    message=f"{fee_desc}{amt_txt}：没有 Invoice，只留在本表。",
                    source_display=src_disp,
                    source_file=rel_path,
                    sheet_name=spec.sheet_name,
                    row_number=r,
                    category="invoice",
                    kind="info",
                )
            )
            if (invalid_currency or customs_has_uncached_formula) and row_pending_reasons:
                notices.append(
                    SummaryNotice(
                        level=NOTICE_LEVEL_IMPORTANT,
                        code=customs_pending_code,
                        title=customs_pending_title,
                        message=f"{src_disp}（{row_label}）：{'；'.join(row_pending_reasons)}。{customs_pending_action}",
                        action=customs_pending_action,
                        source_display=src_disp,
                        source_file=rel_path,
                        sheet_name=spec.sheet_name,
                        row_number=r,
                        category="amount",
                        kind="missing",
                    )
                )
        elif pending_reasons:
            c_inclusion = INCLUSION_PENDING
            our_amt = None
            reason_str = "；".join(pending_reasons)
            notes_parts.append(f"{reason_str}，按待补，不计入 C")
            if invalid_currency:
                notes_parts.append(_INVALID_CURRENCY_ACTION_TEXT.rstrip("。"))
            if row_pending_reasons:
                row_reason_str = "；".join(row_pending_reasons)
                msg_prefix = f"{src_disp}（{row_label}）" if (invalid_currency or "币种" in row_reason_str) else row_label
                notices.append(
                    SummaryNotice(
                        level=NOTICE_LEVEL_IMPORTANT,
                        code=customs_pending_code,
                        title=customs_pending_title,
                        message=(
                            f"{msg_prefix}：{row_reason_str}，按待补，不计入 C。"
                            f"{customs_pending_action}"
                        ),
                        action=customs_pending_action,
                        source_display=src_disp,
                        source_file=rel_path,
                        sheet_name=spec.sheet_name,
                        row_number=r,
                        category="amount",
                        kind="missing",
                    )
                )
        else:
            c_inclusion = INCLUSION_INCLUDED
            # All settled items (报关费 + 税额 + 港杂 + 其他费用) go into 报关费 (Spec §2)
            cat_amounts[CAT_CUSTOMS_FEE] = our_amt

        extra_fields, row_extra_cols = _extract_standard_extra_fields(
            grid,
            spec,
            r,
            llm_col_mappings=fallback.column_mappings,
            col_specs_by_key=col_specs_by_key,
        )
        if f"{SHIPMENT_GROUP_PREFIX}行号" not in extra_fields:
            extracted_sr = _extract_shipment_row_from_text(other_info)
            if extracted_sr is not None:
                extra_fields[f"{SHIPMENT_GROUP_PREFIX}行号"] = extracted_sr
                if f"{SHIPMENT_GROUP_PREFIX}行号" not in row_extra_cols:
                    row_extra_cols.append(f"{SHIPMENT_GROUP_PREFIX}行号")

        for col_name in row_extra_cols:
            if col_name not in extra_cols_seen:
                extra_cols_seen.add(col_name)
                extra_cols_order.append(col_name)

        rows_out.append(
            SummaryRow(
                source_key=spec.source_key,
                source_fee_type=spec.fee_type_label,
                invoice_raw=inv_raw,
                invoice_for_c=inv_for_c,
                c_inclusion=c_inclusion,
                fee_description=fee_desc,
                currency=currency,
                source_amount=source_amt,
                our_amount=our_amt,
                pi_order_raw=pi_raw,
                loading_date=load_date,
                exchange_rate=Decimal("1") if is_cny_currency(currency) else None,
                category_amounts=cat_amounts,
                source_detail_file=rel_path,
                source_sheet=spec.sheet_name,
                source_row=r,
                original_doc_name=orig_doc,
                original_doc_location=orig_loc,
                collection_note="；".join(dict.fromkeys(p for p in notes_parts if p)),
                extra_fields=extra_fields,
                split_index=0,
            )
        )
        _register_origin_doc(
            origin_doc_invoices,
            origin_doc_labels,
            orig_doc,
            orig_doc,
            inv_for_c or inv_raw,
        )

    return FileReadResult(
        relative_path=rel_path,
        source_key=spec.source_key,
        sha256=sha256,
        rows=tuple(rows_out),
        notices=tuple(notices),
        origin_doc_invoices=_finalize_origin_map(origin_doc_invoices),
        origin_doc_labels=origin_doc_labels,
        skipped_into_summary=False,
        extra_columns_order=tuple(extra_cols_order),
        llm_calls_used=llm_calls_used,
    )


# ---------------------------------------------------------------------------
# Reader 4: 内陆运输和杂费明细整理 / 报销明细 (报销明细)
# ---------------------------------------------------------------------------

def _normalize_year_month_label(raw_text: str) -> str:
    m = _YEAR_MONTH_PARSE_RE.search(nfc_text(raw_text))
    if not m:
        return nfc_text(raw_text).strip()
    return f"{int(m.group(1))}年{int(m.group(2))}月"


def _extract_inland_metadata(grid: SheetGrid, fallback_ym: str) -> tuple[str, str]:
    """Scan rows 1..5 for ``费用所属年月`` (origin doc key) and ``数据来源：《...》`` (doc name)."""
    month_label = ""
    source_doc_name = ""
    for r in range(1, min(6, grid.max_row + 1)):
        for c in range(1, min(10, grid.max_col + 1)):
            txt = grid.cell_text(r, c)
            if not txt:
                continue
            if not month_label:
                m_month = _INLAND_MONTH_RE.search(txt)
                if m_month:
                    month_label = _normalize_year_month_label(m_month.group(1))
            if not source_doc_name:
                m_src = _INLAND_SOURCE_RE.search(txt)
                if m_src:
                    source_doc_name = m_src.group(1).strip()
    if not month_label and fallback_ym:
        month_label = _normalize_year_month_label(fallback_ym)
    return month_label, source_doc_name


def _read_inland(
    entry: ArchiveFileEntry,
    spec: SourceSpec,
    grid: SheetGrid,
    ai_service: object | None,
) -> FileReadResult:
    rel_path = normalize_rel_path(entry.relative_path)
    sha256 = entry.sha256 or ""
    col_specs_by_key = {s.field_key: s for s in _INLAND_COLUMNS}

    # Locate "原表行号" divider on header row 6 (Spec §2: only read left 7 columns as business cols)
    divider_col: int | None = None
    for c in range(1, grid.max_col + 1):
        if normalize_header(grid.value(spec.header_row, c)) == "原表行号":
            divider_col = c
            break

    matched, _ = _match_headers(
        grid,
        spec.header_row,
        _INLAND_COLUMNS,
        max_col_exclusive=divider_col,
    )
    missing_tasks = _build_missing_column_tasks(
        _INLAND_COLUMNS,
        matched,
        max_col_exclusive=divider_col,
    )

    business_end_col = (divider_col - 1) if divider_col is not None else grid.max_col
    data_rows: list[int] = []
    for r in range(spec.header_row + 1, grid.max_row + 1):
        skip, stop = _is_non_data_row(
            grid,
            r,
            is_inland=True,
            business_end_col=business_end_col,
        )
        if stop:
            break
        if not skip:
            data_rows.append(r)

    def scan_row_issues(col_map: Mapping[str, int]) -> list[RowIssueTask]:
        issues: list[RowIssueTask] = []
        for r in data_rows:
            if "our_amount" in col_map:
                _, st = _parse_scalar_amount(grid, r, col_map["our_amount"])
                if st == "text":
                    issues.append(
                        RowIssueTask(
                            row_number=r,
                            issue_types=("our_amount",),
                            details={"our_amount_raw": grid.cell_text(r, col_map["our_amount"])},
                            evidence_cells=_collect_row_evidence_cells(
                                grid,
                                spec.header_row,
                                r,
                                priority_cols=(col_map["our_amount"],),
                                max_col_exclusive=divider_col,
                            ),
                        )
                    )
        return issues

    initial_issues = scan_row_issues(matched)
    llm_calls_used = 0
    fallback = FallbackOutcome()

    if missing_tasks or initial_issues:
        sample_rows = (
            _build_sample_rows_payload(
                grid, spec.header_row, data_rows, max_col_exclusive=divider_col
            )
            if missing_tasks
            else []
        )
        fallback = resolve_file_fallback(
            grid,
            source_key=spec.source_key,
            relative_path=rel_path,
            header_row=spec.header_row,
            missing_columns=missing_tasks,
            row_issues=initial_issues,
            existing_mapped_cols=set(matched.values()),
            sample_rows=sample_rows,
            ai_service=ai_service,
        )
        if fallback.called:
            llm_calls_used = 1
        for fk, mapping in fallback.column_mappings.items():
            matched[fk] = mapping.col_index

    notices: list[SummaryNotice] = []
    if fallback.service_error:
        notices.append(
            SummaryNotice(
                level=NOTICE_LEVEL_IMPORTANT,
                code="LLM_FALLBACK_ERROR",
                title="模型辅助读取未完成",
                message=(
                    f"{display_rel_path(rel_path)} 里有需要模型辅助判断的内容，{fallback.service_error}，"
                    "没能确认的项将按待补或缺列处理。"
                ),
                source_display=format_source_display(rel_path, spec.sheet_name),
                source_file=rel_path,
                sheet_name=spec.sheet_name,
                category="recognition",
                kind="uncertain",
            )
        )

    blocking_missing = [
        s for s in _INLAND_COLUMNS if s.role == "blocking" and s.field_key not in matched
    ]
    for s in blocking_missing:
        notices.append(
            _missing_column_notice(entry, spec, s, extra_reason=fallback.failed_columns.get(s.field_key, ""))
        )
    if blocking_missing:
        return FileReadResult(
            relative_path=rel_path,
            source_key=spec.source_key,
            sha256=sha256,
            rows=(),
            notices=tuple(notices),
            skipped_into_summary=True,
            llm_calls_used=llm_calls_used,
        )

    missing_our_amount_col = "our_amount" not in matched
    if missing_our_amount_col:
        notices.append(
            _missing_column_notice(
                entry,
                spec,
                col_specs_by_key["our_amount"],
                extra_reason=fallback.failed_columns.get("our_amount", ""),
            )
        )
    missing_load_date_col = "loading_date" not in matched
    if missing_load_date_col:
        notices.append(
            _missing_column_notice(
                entry,
                spec,
                col_specs_by_key["loading_date"],
                extra_reason=fallback.failed_columns.get("loading_date", ""),
            )
        )

    month_key, source_doc_name = _extract_inland_metadata(grid, entry.year_month)
    rb_failures_by_row: dict[int, list[tuple[str, str]]] = {}
    for r_no, issue_t, reason in fallback.readback_failures:
        rb_failures_by_row.setdefault(r_no, []).append((issue_t, reason))

    mapped_col_to_canonical: dict[int, str] = {}
    for fk, mapping in fallback.column_mappings.items():
        if fk in col_specs_by_key:
            mapped_col_to_canonical[mapping.col_index] = col_specs_by_key[fk].expected_header

    rows_out: list[SummaryRow] = []
    origin_doc_invoices: dict[str, list[str]] = {}
    origin_doc_labels: dict[str, str] = {}
    extra_cols_order: list[str] = []
    extra_cols_seen: set[str] = set()

    def register_extra_col(col_name: str) -> None:
        if col_name not in extra_cols_seen:
            extra_cols_seen.add(col_name)
            extra_cols_order.append(col_name)

    for r in data_rows:
        inv_raw, inv_for_c, inv_status = detect_invoice_status(grid.value(r, matched["invoice"]))
        pi_raw = nfc_text(grid.value(r, matched["pi_order"])).strip() if "pi_order" in matched else ""
        fee_detail = nfc_text(grid.value(r, matched["fee_detail"])).strip() if "fee_detail" in matched else ""
        fee_type = nfc_text(grid.value(r, matched["fee_type"])).strip() if "fee_type" in matched else ""
        fee_desc = "／".join(p for p in (fee_detail, fee_type) if p)
        load_date = (
            parse_loading_date(grid.value(r, matched["loading_date"]))
            if not missing_load_date_col
            else ""
        )

        raw_orig_row = grid.value(r, divider_col) if divider_col is not None else None
        ship_row_val = _normalize_shipment_row_val(raw_orig_row)
        orig_loc = f"出货记录 第{ship_row_val}行" if ship_row_val is not None else ""

        notes_parts: list[str] = []
        pending_reasons: list[str] = []

        our_amt: Decimal | None = None
        if missing_our_amount_col:
            pending_reasons.append("缺少“金额（按报价）”列")
        else:
            our_amt, our_st = _parse_scalar_amount(grid, r, matched["our_amount"])
            if our_st == "ok":
                if "our_amount" in fallback.column_mappings:
                    hdr_used = fallback.column_mappings["our_amount"].header_text
                    notes_parts.append(f"已按表头“{hdr_used}”读取")
            elif our_st == "empty":
                pending_reasons.append("内陆报销明细“金额（按报价）”为空")
            elif our_st == "uncached_formula":
                pending_reasons.append("“金额（按报价）”为公式且未保存计算结果")
            elif our_st == "excel_error":
                pending_reasons.append("“金额（按报价）”公式计算出错")
            elif our_st == "text":
                verified_amt = fallback.row_amounts.get((r, "our_amount"))
                if verified_amt is not None:
                    our_amt = verified_amt.value
                    ev_clause = _format_evidence_clause(
                        (VerifiedEvidence(verified_amt.header_text, verified_amt.quote),)
                    )
                    notes_parts.append(
                        f"金额 {canonical_decimal_str(our_amt)}，依据{ev_clause}"
                        if ev_clause
                        else "金额已按本行文字确认"
                    )
                else:
                    rb_err = next((msg for it, msg in rb_failures_by_row.get(r, ()) if it == "our_amount"), "")
                    pending_reasons.append(rb_err or "“金额（按报价）”金额不是数字，没能确认金额")

        cat_amounts = empty_category_amounts()
        row_label = " ".join(p for p in (inv_raw, fee_desc) if p) or f"第 {r} 行"
        src_disp = format_source_display(rel_path, spec.sheet_name, r)
        inland_aux_action = _build_pending_action_text(
            pending_reasons,
            default_action="请在归档目录里的报销明细补全金额后重新汇总。",
        )
        inland_pending_action = _build_pending_action_text(
            pending_reasons,
            default_action="请在归档目录里的报销明细补上金额后重新汇总。",
        )

        if inv_status == "multi":
            c_inclusion = INCLUSION_MULTI_INVOICE
            inv_for_c = ""
            notes_parts.append("一行含多个 Invoice，未进 C")
            notices.append(
                SummaryNotice(
                    level=NOTICE_LEVEL_IMPORTANT,
                    code="MULTI_INVOICE_ROW",
                    title="一行含多个 Invoice",
                    message=(
                        f"{row_label}：一行含多个 Invoice，未进 C。"
                        "请在归档目录里的报销明细改为唯一 Invoice 后重新汇总。"
                    ),
                    source_display=src_disp,
                    source_file=rel_path,
                    sheet_name=spec.sheet_name,
                    row_number=r,
                    category="invoice",
                    kind="conflict",
                )
            )
            if pending_reasons and not missing_our_amount_col:
                notices.append(
                    SummaryNotice(
                        level=NOTICE_LEVEL_IMPORTANT,
                        code="PENDING_ROW",
                        title="内陆费用行待补",
                        message=f"{row_label}：{'；'.join(pending_reasons)}。{inland_aux_action}",
                        action=inland_aux_action,
                        source_display=src_disp,
                        source_file=rel_path,
                        sheet_name=spec.sheet_name,
                        row_number=r,
                        category="amount",
                        kind="missing",
                    )
                )
        elif inv_status == "empty":
            c_inclusion = INCLUSION_NO_INVOICE
            inv_for_c = ""
            notes_parts.append("来源发票号空白，只留在本表")
            amt_txt = f" {canonical_decimal_str(our_amt)} 元" if our_amt is not None else ""
            notices.append(
                SummaryNotice(
                    level=NOTICE_LEVEL_GENERAL,
                    code="NO_INVOICE_ROW",
                    title="无 Invoice 行只留在大表",
                    message=f"{fee_desc or '本行费用'}{amt_txt}：没有 Invoice，只留在本表。",
                    source_display=src_disp,
                    source_file=rel_path,
                    sheet_name=spec.sheet_name,
                    row_number=r,
                    category="invoice",
                    kind="info",
                )
            )
            if pending_reasons and not missing_our_amount_col:
                notices.append(
                    SummaryNotice(
                        level=NOTICE_LEVEL_IMPORTANT,
                        code="PENDING_ROW",
                        title="内陆费用行待补",
                        message=f"{row_label}：{'；'.join(pending_reasons)}。{inland_aux_action}",
                        action=inland_aux_action,
                        source_display=src_disp,
                        source_file=rel_path,
                        sheet_name=spec.sheet_name,
                        row_number=r,
                        category="amount",
                        kind="missing",
                    )
                )
        elif pending_reasons:
            c_inclusion = INCLUSION_PENDING
            our_amt = None
            reason_str = "；".join(pending_reasons)
            notes_parts.append(f"{reason_str}，按待补，不计入 C")
            if not missing_our_amount_col:
                notices.append(
                    SummaryNotice(
                        level=NOTICE_LEVEL_IMPORTANT,
                        code="PENDING_ROW",
                        title="内陆费用行按待补处理",
                        message=f"{row_label}：{reason_str}，按待补，不计入 C。{inland_pending_action}",
                        action=inland_pending_action,
                        source_display=src_disp,
                        source_file=rel_path,
                        sheet_name=spec.sheet_name,
                        row_number=r,
                        category="amount",
                        kind="missing",
                    )
                )
        else:
            c_inclusion = INCLUSION_INCLUDED
            cat_amounts[CAT_INLAND_FREIGHT] = our_amt

        # Build extra_fields: left of divider -> 内陆｜, divider -> 内陆｜原表行号 & 出货记录｜行号, right -> 出货记录｜
        extra_fields: dict[str, Any] = {}
        left_end = (divider_col - 1) if divider_col is not None else grid.max_col
        for c in range(1, min(left_end, grid.max_col) + 1):
            norm_h = normalize_header(grid.value(spec.header_row, c))
            if not norm_h:
                continue
            canonical_h = mapped_col_to_canonical.get(c, norm_h)
            col_key = f"{spec.group_prefix}{canonical_h}"
            register_extra_col(col_key)
            val = _normalize_extra_scalar(
                grid.value(r, c),
                is_date_col=(canonical_h == "日期（按装柜日期）"),
            )
            if val is not None:
                extra_fields[col_key] = val

        if divider_col is not None:
            col_inland_row = f"{spec.group_prefix}原表行号"
            col_ship_row = f"{SHIPMENT_GROUP_PREFIX}行号"
            register_extra_col(col_inland_row)
            register_extra_col(col_ship_row)
            if ship_row_val is not None:
                extra_fields[col_inland_row] = ship_row_val
                extra_fields[col_ship_row] = ship_row_val

            for c in range(divider_col + 1, grid.max_col + 1):
                norm_h = normalize_header(grid.value(spec.header_row, c))
                if not norm_h:
                    continue
                col_key = (
                    norm_h
                    if norm_h.startswith(SHIPMENT_GROUP_PREFIX)
                    else f"{SHIPMENT_GROUP_PREFIX}{norm_h}"
                )
                register_extra_col(col_key)
                val = _normalize_extra_scalar(
                    grid.value(r, c),
                    is_date_col=(col_key == f"{SHIPMENT_GROUP_PREFIX}装柜时间"),
                )
                if val is not None:
                    extra_fields[col_key] = val

        rows_out.append(
            SummaryRow(
                source_key=spec.source_key,
                source_fee_type=spec.fee_type_label,
                invoice_raw=inv_raw,
                invoice_for_c=inv_for_c,
                c_inclusion=c_inclusion,
                fee_description=fee_desc,
                currency="CNY",
                source_amount=our_amt,
                our_amount=our_amt,
                pi_order_raw=pi_raw,
                loading_date=load_date,
                exchange_rate=Decimal("1"),
                category_amounts=cat_amounts,
                source_detail_file=rel_path,
                source_sheet=spec.sheet_name,
                source_row=r,
                original_doc_name=source_doc_name,
                original_doc_location=orig_loc,
                collection_note="；".join(dict.fromkeys(p for p in notes_parts if p)),
                extra_fields=extra_fields,
                split_index=0,
            )
        )
        # Spec §3: 内陆按“费用所属年月”识别同一张原单
        _register_origin_doc(
            origin_doc_invoices,
            origin_doc_labels,
            month_key,
            f"费用所属年月 {month_key}" if month_key else "",
            inv_for_c or inv_raw,
        )

    return FileReadResult(
        relative_path=rel_path,
        source_key=spec.source_key,
        sha256=sha256,
        rows=tuple(rows_out),
        notices=tuple(notices),
        origin_doc_invoices=_finalize_origin_map(origin_doc_invoices),
        origin_doc_labels=origin_doc_labels,
        skipped_into_summary=False,
        extra_columns_order=tuple(extra_cols_order),
        llm_calls_used=llm_calls_used,
    )
