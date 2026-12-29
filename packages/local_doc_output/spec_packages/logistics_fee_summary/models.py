"""Shared data models, constants, serialization helpers, and module contracts
for the cumulative ``logistics_fee_summary`` specification package.

All modules in this package (``discovery``, ``readers``, ``llm_fallback``,
``state_store``, ``rates_and_calc``, ``writers``, ``phase_b_adapter``) build
against the types and constants defined here.
"""

from __future__ import annotations

import copy
import math
import re
import unicodedata
from collections.abc import Mapping
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any


# ---------------------------------------------------------------------------
# Package & Deliverable Constants
# ---------------------------------------------------------------------------

PACKAGE_ID = "logistics_fee_summary"
PACKAGE_VERSION = "0.1.1"
PACKAGE_DISPLAY_NAME = "物流费用汇总"
STATE_SCHEMA_VERSION = "logistics-fee-summary-state:v1"

DELIVERABLE_CUMULATIVE_DETAIL = "cumulative_detail_workbook"
DELIVERABLE_ORIGINAL_CURRENCY = "original_currency_workbook"
DELIVERABLE_C_WORKBOOK = "c_logistics_fee_workbook"
DELIVERABLE_USER_DETAIL_REPORT = "user_detail_report"

CUMULATIVE_DETAIL_FILENAME = "物流费用累计汇总明细.xlsx"
ORIGINAL_CURRENCY_FILENAME = "物流费用原币底表.xlsx"
C_WORKBOOK_FILENAME = "C_物流费用表.xlsx"
USER_DETAIL_REPORT_FILENAME = "user_detail_report.txt"

READ_SCOPE_TEXT = "归档根目录下各年月文件夹里四个来源的明细（规格 §2）"

STATE_RECOVERY_USER_MESSAGE = (
    "当前工作区的汇总记录缺失或无法读取，无法直接继续累计。"
    "请在“结果 → 历史版本与恢复”中恢复之前的正式版本后再开始。"
)

CORRUPTED_STATE_MARKER_KEY = "_corrupted"
CORRUPTED_STATE_REASON_KEY = "_corrupted_reason"


# ---------------------------------------------------------------------------
# Custom Package Exceptions
# ---------------------------------------------------------------------------

class LogisticsSummaryError(RuntimeError):
    """Base error for business/contract blocking conditions with user-facing copy."""

    diagnostic_component = "package"

    def __init__(self, code: str, message: str, *, user_message: str | None = None) -> None:
        self.code = code
        self.detail = message
        self.user_message = user_message or message
        super().__init__(f"{code}: {message}")


class StateCorruptedError(LogisticsSummaryError):
    """Raised at the start of ``execute()`` when formal outputs exist without valid state."""

    def __init__(self, detail: str = "current_state.json is missing or unreadable") -> None:
        super().__init__(
            "SUMMARY_STATE_UNREADABLE",
            detail,
            user_message=STATE_RECOVERY_USER_MESSAGE,
        )


class ArchiveRootUnavailableError(LogisticsSummaryError):
    """Raised when ``archive.list-files`` service is missing or archive root is unreadable."""

    def __init__(self, detail: str, *, user_message: str | None = None) -> None:
        super().__init__(
            "ARCHIVE_ROOT_UNAVAILABLE",
            detail,
            user_message=user_message
            or "归档根目录未设置或无法读取，请先在设置中确认归档根目录可用后再开始。",
        )


class ExchangeRateInvalidError(LogisticsSummaryError):
    """Raised when required foreign-currency exchange rates are missing or invalid."""

    def __init__(self, detail: str, *, user_message: str | None = None) -> None:
        super().__init__(
            "EXCHANGE_RATE_INVALID",
            detail,
            user_message=user_message
            or "存在新的外币明细但未填写有效汇率，本次未生成新结果。请重新开始并填写大于 0 的有效汇率。",
        )


# ---------------------------------------------------------------------------
# Four Upstream Source Definitions (Spec §2)
# ---------------------------------------------------------------------------

@dataclass(frozen=True, slots=True)
class SourceSpec:
    source_key: str
    package_display_name: str
    detail_category_name: str
    fee_type_label: str
    group_prefix: str
    sheet_name: str
    header_row: int = 6


SOURCE_FREIGHT_FORWARDER = "freight_forwarder"
SOURCE_TRUCKING = "trucking"
SOURCE_INDEPENDENT_CUSTOMS = "independent_customs"
SOURCE_INLAND = "inland"

SOURCE_ORDER: tuple[str, ...] = (
    SOURCE_FREIGHT_FORWARDER,
    SOURCE_TRUCKING,
    SOURCE_INDEPENDENT_CUSTOMS,
    SOURCE_INLAND,
)

SOURCE_SPECS: dict[str, SourceSpec] = {
    SOURCE_FREIGHT_FORWARDER: SourceSpec(
        source_key=SOURCE_FREIGHT_FORWARDER,
        package_display_name="货代费用审核与内部请款",
        detail_category_name="审核明细",
        fee_type_label="货代费",
        group_prefix="货代｜",
        sheet_name="完整数据",
        header_row=6,
    ),
    SOURCE_TRUCKING: SourceSpec(
        source_key=SOURCE_TRUCKING,
        package_display_name="月结拖车费核对",
        detail_category_name="本批次月结费用核对明细表",
        fee_type_label="月结拖车费",
        group_prefix="拖车｜",
        sheet_name="完整数据",
        header_row=6,
    ),
    SOURCE_INDEPENDENT_CUSTOMS: SourceSpec(
        source_key=SOURCE_INDEPENDENT_CUSTOMS,
        package_display_name="独立报关费月结账单整理",
        detail_category_name="独立报关费明细",
        fee_type_label="独立报关费",
        group_prefix="独立报关｜",
        sheet_name="费用核对明细",
        header_row=6,
    ),
    SOURCE_INLAND: SourceSpec(
        source_key=SOURCE_INLAND,
        package_display_name="内陆运输和杂费明细整理",
        detail_category_name="报销明细",
        fee_type_label="内陆运输和杂费",
        group_prefix="内陆｜",
        sheet_name="报销明细",
        header_row=6,
    ),
}

SOURCE_BY_FOLDER_PAIR: dict[tuple[str, str], SourceSpec] = {
    (spec.package_display_name, spec.detail_category_name): spec
    for spec in SOURCE_SPECS.values()
}

SHIPMENT_GROUP_PREFIX = "出货记录｜"

EXTRA_GROUP_ORDER: tuple[str, ...] = (
    "货代｜",
    "拖车｜",
    "独立报关｜",
    "内陆｜",
    SHIPMENT_GROUP_PREFIX,
)


# ---------------------------------------------------------------------------
# Five C Categories & Inclusion Statuses (Spec §4, §6)
# ---------------------------------------------------------------------------

CAT_INLAND_FREIGHT = "inland_freight"
CAT_FREIGHT_FORWARDER = "freight_forwarder"
CAT_CUSTOMS_FEE = "customs_fee"
CAT_TRUCKING_TRANSPORT = "trucking_transport"
CAT_LOGISTICS_OTHER = "logistics_other"

CATEGORY_KEYS: tuple[str, ...] = (
    CAT_INLAND_FREIGHT,
    CAT_FREIGHT_FORWARDER,
    CAT_CUSTOMS_FEE,
    CAT_TRUCKING_TRANSPORT,
    CAT_LOGISTICS_OTHER,
)

CATEGORY_LABELS: dict[str, str] = {
    CAT_INLAND_FREIGHT: "内陆运费",
    CAT_FREIGHT_FORWARDER: "货代费用",
    CAT_CUSTOMS_FEE: "报关费",
    CAT_TRUCKING_TRANSPORT: "拖车/运输",
    CAT_LOGISTICS_OTHER: "物流其他费用",
}

CATEGORY_DETAIL_COLUMNS: dict[str, str] = {
    CAT_INLAND_FREIGHT: "内陆运费（计入C原币）",
    CAT_FREIGHT_FORWARDER: "货代费用（计入C原币）",
    CAT_CUSTOMS_FEE: "报关费（计入C原币）",
    CAT_TRUCKING_TRANSPORT: "拖车/运输（计入C原币）",
    CAT_LOGISTICS_OTHER: "物流其他费用（计入C原币）",
}

CATEGORY_C_COLUMNS: dict[str, str] = {
    CAT_INLAND_FREIGHT: "内陆运费RMB",
    CAT_FREIGHT_FORWARDER: "货代费用RMB",
    CAT_CUSTOMS_FEE: "报关费RMB",
    CAT_TRUCKING_TRANSPORT: "拖车/运输RMB",
    CAT_LOGISTICS_OTHER: "物流其他费用RMB",
}

INCLUSION_INCLUDED = "纳入"
INCLUSION_NO_INVOICE = "无 Invoice"
INCLUSION_MULTI_INVOICE = "多票待确认"
INCLUSION_PENDING = "待补"

VALID_INCLUSION_STATUSES: frozenset[str] = frozenset(
    {
        INCLUSION_INCLUDED,
        INCLUSION_NO_INVOICE,
        INCLUSION_MULTI_INVOICE,
        INCLUSION_PENDING,
    }
)

# 22 fixed common columns of 物流费用累计汇总明细.xlsx -> 累计明细 (exact order)
COMMON_DETAIL_COLUMNS: tuple[str, ...] = (
    "来源费用类型",
    "销售 Invoice（来源原文）",
    "销售 Invoice（用于C）",
    "C表归属",
    "收费名称／业务说明",
    "币种",
    "本行来源金额（原币）",
    "本行我方金额（原币）",
    "PI／订单号原文",
    "装柜日期",
    "汇率（1 原币＝人民币）",
    "内陆运费（计入C原币）",
    "货代费用（计入C原币）",
    "报关费（计入C原币）",
    "拖车/运输（计入C原币）",
    "物流其他费用（计入C原币）",
    "来源明细文件",
    "来源工作表",
    "来源明细行",
    "原始单据文件",
    "原件位置",
    "归集备注",
)

# Default 41 right-side extra columns from the template, grouped by prefix
DEFAULT_EXTRA_COLUMNS_BY_GROUP: dict[str, tuple[str, ...]] = {
    "货代｜": (
        "货代｜原文件名",
        "货代｜货代单据号／参考号",
        "货代｜销售 Invoice",
        "货代｜PI",
        "货代｜币种",
        "货代｜收费名称",
        "货代｜费用归类",
        "货代｜原单金额",
        "货代｜本行我方承担额（原币）",
        "货代｜原件位置",
    ),
    "拖车｜": (
        "拖车｜发票号（销售 Invoice）",
        "拖车｜订单号",
        "拖车｜币种",
        "拖车｜账期",
        "拖车｜原费合计",
        "拖车｜我方承担合计",
        "拖车｜分摊说明",
        "拖车｜对应费用／付款说明",
        "拖车｜原文件名",
        "拖车｜原件位置",
    ),
    "独立报关｜": (
        "独立报关｜发票号（销售 Invoice）",
        "独立报关｜订单号",
        "独立报关｜币种",
        "独立报关｜账期",
        "独立报关｜原单金额",
        "独立报关｜报关费",
        "独立报关｜税点／税额",
        "独立报关｜港杂费",
        "独立报关｜其他费用金额",
        "独立报关｜本行请款金额",
        "独立报关｜其他信息",
    ),
    "内陆｜": (
        "内陆｜日期（按装柜日期）",
        "内陆｜发票号",
        "内陆｜PI号",
        "内陆｜费用发生明细（按SO）",
        "内陆｜费用类型（按拖车）",
        "内陆｜金额（按报价）",
        "内陆｜销售",
        "内陆｜原表行号",
    ),
    SHIPMENT_GROUP_PREFIX: (
        "出货记录｜行号",
        "出货记录｜装柜时间",
    ),
}

ORIGINAL_CURRENCY_COLUMNS: tuple[str, ...] = (
    "发票号",
    "币种",
    "内陆运费",
    "货代费用",
    "报关费",
    "拖车/运输",
    "物流其他费用",
)

C_COLUMNS: tuple[str, ...] = (
    "发票号",
    "内陆运费RMB",
    "货代费用RMB",
    "报关费RMB",
    "拖车/运输RMB",
    "物流其他费用RMB",
)


# ---------------------------------------------------------------------------
# Notice Constants
# ---------------------------------------------------------------------------

NOTICE_LEVEL_IMPORTANT = "important"
NOTICE_LEVEL_GENERAL = "general"

NOTICE_LEVEL_LABELS: dict[str, str] = {
    NOTICE_LEVEL_IMPORTANT: "重要",
    NOTICE_LEVEL_GENERAL: "一般",
}

SCOPE_INVOLVED = "involved"
SCOPE_ALL = "all"


# ---------------------------------------------------------------------------
# Normalization, Decimal, Path & Stable-JSON Helpers
# ---------------------------------------------------------------------------

_ISO_DATE_RE = re.compile(r"\A(\d{4})-(\d{2})-(\d{2})\Z")
_SAFE_INT_LIMIT = 9_007_199_254_740_991
_CURRENCY_ALIASES = {
    "CNY": "CNY",
    "RMB": "CNY",
    "人民币": "CNY",
    "元": "CNY",
}


def nfc_text(value: object) -> str:
    """Return an NFC-normalized string (empty string for None)."""
    if value is None:
        return ""
    return unicodedata.normalize("NFC", str(value))


def normalize_rel_path(path: str) -> str:
    """Canonical POSIX relative path with forward slashes and NFC normalization."""
    cleaned = nfc_text(path).strip().replace("\\", "/")
    while "//" in cleaned:
        cleaned = cleaned.replace("//", "/")
    return cleaned.lstrip("/")


def display_rel_path(rel_path: str) -> str:
    """Windows-style backslash relative path for Excel cells and user messages."""
    return normalize_rel_path(rel_path).replace("/", "\\")


def normalize_invoice_text(value: object) -> str:
    """Trim leading/trailing whitespace only; preserve case and inner spaces (Spec §4)."""
    if value is None:
        return ""
    return nfc_text(value).strip()


def normalize_currency(value: object) -> str:
    """Normalize currency code (RMB/人民币 -> CNY; ASCII codes uppercased)."""
    if value is None:
        return ""
    raw = nfc_text(value).strip()
    if not raw:
        return ""
    upper = raw.upper()
    if upper in _CURRENCY_ALIASES:
        return _CURRENCY_ALIASES[upper]
    if raw in _CURRENCY_ALIASES:
        return _CURRENCY_ALIASES[raw]
    return upper


def is_cny_currency(currency: str) -> bool:
    return normalize_currency(currency) == "CNY"


def parse_decimal(value: object) -> Decimal | None:
    """Convert scalar int/float/Decimal/numeric string to finite Decimal, else None."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, Decimal):
        return value if value.is_finite() else None
    if isinstance(value, int):
        return Decimal(value)
    if isinstance(value, float):
        if not math.isfinite(value):
            return None
        return Decimal(str(value))
    if isinstance(value, str):
        text = value.strip().replace(",", "")
        if not text:
            return None
        try:
            d = Decimal(text)
        except InvalidOperation:
            return None
        return d if d.is_finite() else None
    return None


def canonical_decimal_str(value: Decimal | int | float | str | None) -> str | None:
    """Canonical fixed-point decimal string without trailing zeros or scientific notation.

    Examples: Decimal('10.00') -> '10', Decimal('7.20') -> '7.2', Decimal('-0.00') -> '0'.
    """
    d = parse_decimal(value)
    if d is None:
        return None
    if d == 0:
        return "0"
    norm = d.normalize()
    text = format(norm, "f")
    if "." in text:
        text = text.rstrip("0").rstrip(".")
    return "0" if text in ("", "-0") else text


def round_fen(value: Decimal) -> Decimal:
    """Round RMB amount to fen (2 decimal places) with standard HALF_UP rounding."""
    rounded = value.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    return Decimal("0") if rounded == 0 else rounded


def to_excel_number(value: Decimal | int | float | None) -> int | float | None:
    """Return Python int for whole numbers (下游汇总系统 hard rule!), float for decimals, None for empty."""
    d = parse_decimal(value)
    if d is None:
        return None
    if d == 0:
        return 0
    if d == d.to_integral_value():
        return int(d)
    # Use normalized string -> float to avoid trailing binary artifacts
    return float(canonical_decimal_str(d))


def empty_category_amounts() -> dict[str, Decimal | None]:
    """Fresh mapping of all 5 C categories initialized to None (blank cell)."""
    return {key: None for key in CATEGORY_KEYS}


def zero_category_amounts() -> dict[str, Decimal]:
    """Fresh mapping of all 5 C categories initialized to Decimal('0')."""
    return {key: Decimal("0") for key in CATEGORY_KEYS}


def format_source_display(
    relative_path: str,
    sheet_name: str = "",
    row_number: int | None = None,
) -> str:
    """Build plain-Chinese location text (file + sheet + row; never cell coordinate letters)."""
    parts = [display_rel_path(relative_path)] if relative_path else []
    if sheet_name:
        parts.append(nfc_text(sheet_name))
    if row_number is not None:
        parts.append(f"第 {row_number} 行")
    return " ".join(parts)


def serialize_extra_value(value: Any) -> Any:
    """Encode an arbitrary Excel scalar into utf8-json-stable-v1 (no floats, NFC strings)."""
    if value is None or type(value) is bool:
        return value
    if type(value) is int:
        if -_SAFE_INT_LIMIT <= value <= _SAFE_INT_LIMIT:
            return value
        return {"__ldos_type__": "decimal", "value": str(value)}
    if isinstance(value, (Decimal, float)):
        d = parse_decimal(value)
        if d is None:
            return None
        if d == d.to_integral_value():
            as_int = int(d)
            if -_SAFE_INT_LIMIT <= as_int <= _SAFE_INT_LIMIT:
                return as_int
        return {"__ldos_type__": "decimal", "value": canonical_decimal_str(d)}
    if isinstance(value, datetime):
        if value.hour == 0 and value.minute == 0 and value.second == 0 and value.microsecond == 0:
            return {"__ldos_type__": "date", "value": value.date().isoformat()}
        return {"__ldos_type__": "datetime", "value": value.isoformat()}
    if isinstance(value, date):
        return {"__ldos_type__": "date", "value": value.isoformat()}
    return nfc_text(value)


def deserialize_extra_value(value: Any) -> Any:
    """Restore typed Python scalar (int, Decimal, date, datetime, str, None) from stable JSON."""
    if value is None or isinstance(value, (bool, int, str)):
        return value
    if isinstance(value, Mapping) and "__ldos_type__" in value:
        kind = value.get("__ldos_type__")
        raw = value.get("value")
        if kind == "decimal" and isinstance(raw, str):
            d = parse_decimal(raw)
            if d is None:
                raise ValueError(f"invalid decimal marker: {raw!r}")
            return d
        if kind == "date" and isinstance(raw, str) and _ISO_DATE_RE.fullmatch(raw):
            return date.fromisoformat(raw)
        if kind == "datetime" and isinstance(raw, str):
            return datetime.fromisoformat(raw)
        raise ValueError(f"invalid typed extra value: {value!r}")
    raise ValueError(f"unsupported extra value in state: {type(value).__name__}")


def parse_single_iso_date(value: str) -> date | None:
    """If ``value`` is a single ``YYYY-MM-DD`` date string, return ``date``, else None."""
    if not isinstance(value, str):
        return None
    stripped = value.strip()
    if _ISO_DATE_RE.fullmatch(stripped):
        try:
            return date.fromisoformat(stripped)
        except ValueError:
            return None
    return None


# ---------------------------------------------------------------------------
# Core Data Structures
# ---------------------------------------------------------------------------

@dataclass(frozen=True, slots=True)
class ArchiveFileEntry:
    """One item returned by ``archive.list-files`` and optionally matched to a source."""

    relative_path: str
    path: Path
    size_bytes: int | None
    sha256: str | None
    readable: bool
    error: str | None = None
    year_month: str = ""
    source_key: str = ""
    package_display_name: str = ""
    detail_category_name: str = ""


@dataclass(frozen=True, slots=True)
class SummaryNotice:
    """One structured user notice (important or general) with plain-Chinese text."""

    level: str
    code: str
    title: str
    message: str
    action: str = ""
    source_display: str = ""
    source_file: str = ""
    sheet_name: str = ""
    row_number: int | None = None
    category: str = "supplement"
    kind: str = "uncertain"

    def __post_init__(self) -> None:
        if self.level not in (NOTICE_LEVEL_IMPORTANT, NOTICE_LEVEL_GENERAL):
            raise ValueError(f"unsupported notice level: {self.level!r}")

    @property
    def level_label(self) -> str:
        return NOTICE_LEVEL_LABELS[self.level]

    def with_source_file(self, new_relative_path: str) -> SummaryNotice:
        """Return a copy updated for a moved file path."""
        norm = normalize_rel_path(new_relative_path)
        old_disp = display_rel_path(self.source_file) if self.source_file else ""
        new_disp = display_rel_path(norm)
        updated_display = (
            format_source_display(norm, self.sheet_name, self.row_number)
            if self.source_file
            else self.source_display
        )
        updated_message = (
            self.message.replace(old_disp, new_disp)
            if old_disp and old_disp in self.message
            else self.message
        )
        return SummaryNotice(
            level=self.level,
            code=self.code,
            title=self.title,
            message=updated_message,
            action=self.action,
            source_display=updated_display,
            source_file=norm,
            sheet_name=self.sheet_name,
            row_number=self.row_number,
            category=self.category,
            kind=self.kind,
        )

    def to_dict(self) -> dict[str, Any]:
        return {
            "level": nfc_text(self.level),
            "code": nfc_text(self.code),
            "title": nfc_text(self.title),
            "message": nfc_text(self.message),
            "action": nfc_text(self.action),
            "source_display": nfc_text(self.source_display),
            "source_file": normalize_rel_path(self.source_file) if self.source_file else "",
            "sheet_name": nfc_text(self.sheet_name),
            "row_number": self.row_number,
            "category": nfc_text(self.category),
            "kind": nfc_text(self.kind),
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> SummaryNotice:
        if not isinstance(data, Mapping):
            raise ValueError("notice must be a mapping")
        row_num = data.get("row_number")
        if row_num is not None and type(row_num) is not int:
            raise ValueError("notice row_number must be int or None")
        return cls(
            level=str(data["level"]),
            code=str(data["code"]),
            title=str(data["title"]),
            message=str(data["message"]),
            action=str(data.get("action", "")),
            source_display=str(data.get("source_display", "")),
            source_file=normalize_rel_path(str(data.get("source_file", "")))
            if data.get("source_file")
            else "",
            sheet_name=str(data.get("sheet_name", "")),
            row_number=row_num,
            category=str(data.get("category", "supplement")),
            kind=str(data.get("kind", "uncertain")),
        )


@dataclass
class SummaryRow:
    """One row of ``物流费用累计汇总明细.xlsx`` (``累计明细`` sheet) and persisted state."""

    source_key: str
    source_fee_type: str
    invoice_raw: str
    invoice_for_c: str
    c_inclusion: str
    fee_description: str
    currency: str
    source_amount: Decimal | None
    our_amount: Decimal | None
    pi_order_raw: str
    loading_date: str
    exchange_rate: Decimal | None
    category_amounts: dict[str, Decimal | None] = field(default_factory=empty_category_amounts)
    source_detail_file: str = ""
    source_sheet: str = ""
    source_row: int = 0
    original_doc_name: str = ""
    original_doc_location: str = ""
    collection_note: str = ""
    extra_fields: dict[str, Any] = field(default_factory=dict)
    split_index: int = 0

    def __post_init__(self) -> None:
        self.invoice_raw = normalize_invoice_text(self.invoice_raw)
        self.invoice_for_c = normalize_invoice_text(self.invoice_for_c)
        self.currency = normalize_currency(self.currency)
        self.source_detail_file = normalize_rel_path(self.source_detail_file)
        self.source_amount = parse_decimal(self.source_amount)
        self.our_amount = parse_decimal(self.our_amount)
        self.exchange_rate = parse_decimal(self.exchange_rate)
        normalized_cats: dict[str, Decimal | None] = {}
        for key in CATEGORY_KEYS:
            normalized_cats[key] = parse_decimal(self.category_amounts.get(key))
        self.category_amounts = normalized_cats
        if self.c_inclusion not in VALID_INCLUSION_STATUSES:
            raise ValueError(f"unsupported c_inclusion: {self.c_inclusion!r}")
        if is_cny_currency(self.currency) and self.exchange_rate is None:
            self.exchange_rate = Decimal("1")

    def clone(self) -> SummaryRow:
        return SummaryRow(
            source_key=self.source_key,
            source_fee_type=self.source_fee_type,
            invoice_raw=self.invoice_raw,
            invoice_for_c=self.invoice_for_c,
            c_inclusion=self.c_inclusion,
            fee_description=self.fee_description,
            currency=self.currency,
            source_amount=self.source_amount,
            our_amount=self.our_amount,
            pi_order_raw=self.pi_order_raw,
            loading_date=self.loading_date,
            exchange_rate=self.exchange_rate,
            category_amounts=dict(self.category_amounts),
            source_detail_file=self.source_detail_file,
            source_sheet=self.source_sheet,
            source_row=self.source_row,
            original_doc_name=self.original_doc_name,
            original_doc_location=self.original_doc_location,
            collection_note=self.collection_note,
            extra_fields=copy.deepcopy(self.extra_fields),
            split_index=self.split_index,
        )

    def business_rate_key(self) -> tuple[Any, ...]:
        """7-item business-content comparison key for exchange rate reuse (Spec §4, V2-P1).

        Columns compared:
        1. 原始单据文件
        2. 销售 Invoice（来源原文，去掉首尾空白）
        3. 币种
        4. 收费名称／业务说明
        5. 本行来源金额（原币）（数值比）
        6. 本行我方金额（原币）（数值比）
        7. 五类计入原币（数值比）
        """
        return (
            nfc_text(self.original_doc_name).strip(),
            self.invoice_raw,
            self.currency,
            nfc_text(self.fee_description).strip(),
            canonical_decimal_str(self.source_amount),
            canonical_decimal_str(self.our_amount),
            tuple(
                canonical_decimal_str(self.category_amounts.get(key))
                for key in CATEGORY_KEYS
            ),
        )

    def is_foreign_currency_row(self) -> bool:
        """True if this row has a non-empty non-CNY currency."""
        return bool(self.currency) and not is_cny_currency(self.currency)

    def needs_exchange_rate(self) -> bool:
        """True if this foreign-currency row requires an exchange rate for C or tracking."""
        if not self.is_foreign_currency_row():
            return False
        # Every valid/multi-invoice/no-invoice/pending foreign row with a currency carries
        # a row exchange rate in 大表 when included or having an amount; pending rows with
        # no amount (our_amount is None) do not enter C, yet if a foreign-currency row has
        # our_amount or is included it needs a rate. Wait: spec §4 says "本次新读入的外币行，
        # 每个外币问一次，填一个本次汇率". Treating any foreign-currency row (except when
        # currency is blank) as needing a rate ensures 大表's rate column is always populated!
        return True

    def to_dict(self) -> dict[str, Any]:
        return {
            "source_key": nfc_text(self.source_key),
            "source_fee_type": nfc_text(self.source_fee_type),
            "invoice_raw": nfc_text(self.invoice_raw),
            "invoice_for_c": nfc_text(self.invoice_for_c),
            "c_inclusion": nfc_text(self.c_inclusion),
            "fee_description": nfc_text(self.fee_description),
            "currency": nfc_text(self.currency),
            "source_amount": canonical_decimal_str(self.source_amount),
            "our_amount": canonical_decimal_str(self.our_amount),
            "pi_order_raw": nfc_text(self.pi_order_raw),
            "loading_date": nfc_text(self.loading_date),
            "exchange_rate": canonical_decimal_str(self.exchange_rate),
            "category_amounts": {
                key: canonical_decimal_str(self.category_amounts.get(key))
                for key in CATEGORY_KEYS
            },
            "source_detail_file": normalize_rel_path(self.source_detail_file),
            "source_sheet": nfc_text(self.source_sheet),
            "source_row": int(self.source_row),
            "original_doc_name": nfc_text(self.original_doc_name),
            "original_doc_location": nfc_text(self.original_doc_location),
            "collection_note": nfc_text(self.collection_note),
            "extra_fields": {
                nfc_text(k): serialize_extra_value(v)
                for k, v in self.extra_fields.items()
            },
            "split_index": int(self.split_index),
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> SummaryRow:
        if not isinstance(data, Mapping):
            raise ValueError("row must be a mapping")
        raw_cats = data.get("category_amounts")
        if not isinstance(raw_cats, Mapping):
            raise ValueError("row category_amounts must be a mapping")
        raw_extra = data.get("extra_fields", {})
        if not isinstance(raw_extra, Mapping):
            raise ValueError("row extra_fields must be a mapping")
        source_row = data.get("source_row")
        split_index = data.get("split_index", 0)
        if type(source_row) is not int or type(split_index) is not int:
            raise ValueError("row source_row and split_index must be int")
        return cls(
            source_key=str(data["source_key"]),
            source_fee_type=str(data["source_fee_type"]),
            invoice_raw=str(data.get("invoice_raw", "")),
            invoice_for_c=str(data.get("invoice_for_c", "")),
            c_inclusion=str(data["c_inclusion"]),
            fee_description=str(data.get("fee_description", "")),
            currency=str(data.get("currency", "")),
            source_amount=parse_decimal(data.get("source_amount")),
            our_amount=parse_decimal(data.get("our_amount")),
            pi_order_raw=str(data.get("pi_order_raw", "")),
            loading_date=str(data.get("loading_date", "")),
            exchange_rate=parse_decimal(data.get("exchange_rate")),
            category_amounts={
                key: parse_decimal(raw_cats.get(key)) for key in CATEGORY_KEYS
            },
            source_detail_file=str(data.get("source_detail_file", "")),
            source_sheet=str(data.get("source_sheet", "")),
            source_row=source_row,
            original_doc_name=str(data.get("original_doc_name", "")),
            original_doc_location=str(data.get("original_doc_location", "")),
            collection_note=str(data.get("collection_note", "")),
            extra_fields={
                str(k): deserialize_extra_value(v) for k, v in raw_extra.items()
            },
            split_index=split_index,
        )


@dataclass(frozen=True, slots=True)
class FileReadResult:
    """Return value of ``readers.read_detail_file(entry, ai_service=...)``."""

    relative_path: str
    source_key: str
    sha256: str
    rows: tuple[SummaryRow, ...]
    notices: tuple[SummaryNotice, ...] = ()
    origin_doc_invoices: dict[str, tuple[str, ...]] = field(default_factory=dict)
    origin_doc_labels: dict[str, str] = field(default_factory=dict)
    skipped_into_summary: bool = False
    extra_columns_order: tuple[str, ...] = ()
    llm_calls_used: int = 0


@dataclass(frozen=True, slots=True)
class FileRecord:
    """Persisted record of one active archive detail file in ``current_state.json``."""

    relative_path: str
    source_key: str
    sha256: str
    rows: tuple[SummaryRow, ...]
    notices: tuple[SummaryNotice, ...] = ()
    origin_doc_invoices: dict[str, tuple[str, ...]] = field(default_factory=dict)
    origin_doc_labels: dict[str, str] = field(default_factory=dict)
    skipped_into_summary: bool = False
    extra_columns_order: tuple[str, ...] = ()

    def moved_to(self, new_relative_path: str) -> FileRecord:
        """Return a new FileRecord reflecting a path/rename move without re-reading."""
        norm = normalize_rel_path(new_relative_path)
        updated_rows = []
        for row in self.rows:
            cloned = row.clone()
            cloned.source_detail_file = norm
            updated_rows.append(cloned)
        updated_notices = tuple(n.with_source_file(norm) for n in self.notices)
        return FileRecord(
            relative_path=norm,
            source_key=self.source_key,
            sha256=self.sha256,
            rows=tuple(updated_rows),
            notices=updated_notices,
            origin_doc_invoices={k: tuple(v) for k, v in self.origin_doc_invoices.items()},
            origin_doc_labels=dict(self.origin_doc_labels),
            skipped_into_summary=self.skipped_into_summary,
            extra_columns_order=tuple(self.extra_columns_order),
        )

    def with_rows(self, new_rows: tuple[SummaryRow, ...]) -> FileRecord:
        return FileRecord(
            relative_path=self.relative_path,
            source_key=self.source_key,
            sha256=self.sha256,
            rows=tuple(new_rows),
            notices=self.notices,
            origin_doc_invoices={k: tuple(v) for k, v in self.origin_doc_invoices.items()},
            origin_doc_labels=dict(self.origin_doc_labels),
            skipped_into_summary=self.skipped_into_summary,
            extra_columns_order=tuple(self.extra_columns_order),
        )

    def to_dict(self) -> dict[str, Any]:
        return {
            "relative_path": normalize_rel_path(self.relative_path),
            "source_key": nfc_text(self.source_key),
            "sha256": nfc_text(self.sha256),
            "rows": [row.to_dict() for row in self.rows],
            "notices": [notice.to_dict() for notice in self.notices],
            "origin_doc_invoices": {
                nfc_text(k): [nfc_text(inv) for inv in v]
                for k, v in sorted(self.origin_doc_invoices.items())
            },
            "origin_doc_labels": {
                nfc_text(k): nfc_text(v)
                for k, v in sorted(self.origin_doc_labels.items())
            },
            "skipped_into_summary": bool(self.skipped_into_summary),
            "extra_columns_order": [nfc_text(c) for c in self.extra_columns_order],
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> FileRecord:
        if not isinstance(data, Mapping):
            raise ValueError("file record must be a mapping")
        rel_path = normalize_rel_path(str(data["relative_path"]))
        source_key = str(data["source_key"])
        if source_key not in SOURCE_SPECS:
            raise ValueError(f"unknown source_key: {source_key!r}")
        sha256 = str(data["sha256"])
        if not sha256:
            raise ValueError("file record sha256 must be non-empty")
        raw_rows = data.get("rows")
        if type(raw_rows) is not list:
            raise ValueError("file record rows must be a list")
        raw_notices = data.get("notices", [])
        if type(raw_notices) is not list:
            raise ValueError("file record notices must be a list")
        raw_origin = data.get("origin_doc_invoices", {})
        if not isinstance(raw_origin, Mapping):
            raise ValueError("file record origin_doc_invoices must be a mapping")
        raw_labels = data.get("origin_doc_labels", {})
        if not isinstance(raw_labels, Mapping):
            raise ValueError("file record origin_doc_labels must be a mapping")
        raw_extra_cols = data.get("extra_columns_order", [])
        if type(raw_extra_cols) is not list:
            raise ValueError("file record extra_columns_order must be a list")
        skipped = data.get("skipped_into_summary", False)
        if type(skipped) is not bool:
            raise ValueError("file record skipped_into_summary must be bool")
        return cls(
            relative_path=rel_path,
            source_key=source_key,
            sha256=sha256,
            rows=tuple(SummaryRow.from_dict(item) for item in raw_rows),
            notices=tuple(SummaryNotice.from_dict(item) for item in raw_notices),
            origin_doc_invoices={
                str(k): tuple(str(inv) for inv in v)
                for k, v in raw_origin.items()
            },
            origin_doc_labels={str(k): str(v) for k, v in raw_labels.items()},
            skipped_into_summary=skipped,
            extra_columns_order=tuple(str(c) for c in raw_extra_cols),
        )


@dataclass(frozen=True, slots=True)
class CurrencyRateRecord:
    """Last used rate and date for one foreign currency (reference hint only)."""

    currency: str
    rate: Decimal
    updated_date: str

    def to_dict(self) -> dict[str, Any]:
        return {
            "currency": normalize_currency(self.currency),
            "rate": canonical_decimal_str(self.rate),
            "updated_date": nfc_text(self.updated_date),
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> CurrencyRateRecord:
        if not isinstance(data, Mapping):
            raise ValueError("currency rate record must be a mapping")
        currency = normalize_currency(data.get("currency"))
        rate = parse_decimal(data.get("rate"))
        updated_date = str(data.get("updated_date", "")).strip()
        if not currency or rate is None or rate <= 0 or not updated_date:
            raise ValueError("invalid currency rate record")
        return cls(currency=currency, rate=rate, updated_date=updated_date)


@dataclass(frozen=True, slots=True)
class SummaryState:
    """Authoritative cumulative state persisted in ``current_state.json``."""

    files: dict[str, FileRecord] = field(default_factory=dict)
    last_currency_rates: dict[str, CurrencyRateRecord] = field(default_factory=dict)
    schema_version: str = STATE_SCHEMA_VERSION

    def to_dict(self) -> dict[str, Any]:
        return {
            "schema_version": self.schema_version,
            "files": {
                normalize_rel_path(path): record.to_dict()
                for path, record in sorted(self.files.items())
            },
            "last_currency_rates": {
                normalize_currency(curr): rec.to_dict()
                for curr, rec in sorted(self.last_currency_rates.items())
            },
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> SummaryState:
        if not isinstance(data, Mapping):
            raise ValueError("state must be a JSON object")
        if data.get("schema_version") != STATE_SCHEMA_VERSION:
            raise ValueError(f"unsupported state schema_version: {data.get('schema_version')!r}")
        raw_files = data.get("files")
        if not isinstance(raw_files, Mapping):
            raise ValueError("state files must be a mapping")
        raw_rates = data.get("last_currency_rates")
        if not isinstance(raw_rates, Mapping):
            raise ValueError("state last_currency_rates must be a mapping")
        files: dict[str, FileRecord] = {}
        for key, item in raw_files.items():
            rec = FileRecord.from_dict(item)
            if normalize_rel_path(str(key)) != rec.relative_path:
                raise ValueError("state file key does not match record relative_path")
            files[rec.relative_path] = rec
        rates: dict[str, CurrencyRateRecord] = {}
        for key, item in raw_rates.items():
            rec = CurrencyRateRecord.from_dict(item)
            if normalize_currency(str(key)) != rec.currency:
                raise ValueError("state rate key does not match record currency")
            rates[rec.currency] = rec
        return cls(
            files=files,
            last_currency_rates=rates,
            schema_version=STATE_SCHEMA_VERSION,
        )


@dataclass(frozen=True, slots=True)
class DuplicateOriginOverlap:
    """Two or more active detail files share the same original document (Spec §3 V1-P6)."""

    source_key: str
    origin_doc_key: str
    origin_doc_label: str
    files: tuple[str, ...]
    invoices: tuple[str, ...]
    involves_new_file: bool


@dataclass(frozen=True, slots=True)
class DiscoveryPlan:
    """Two-pass classification result of archive files vs prior state (接口约定 附二 ①–④)."""

    unchanged: tuple[tuple[ArchiveFileEntry, FileRecord], ...]
    moved: tuple[tuple[ArchiveFileEntry, FileRecord], ...]
    added_or_modified: tuple[ArchiveFileEntry, ...]
    modified_old_records: dict[str, FileRecord]
    removed_records: tuple[FileRecord, ...]
    absent_records: tuple[FileRecord, ...]
    unreadable_retained: tuple[tuple[ArchiveFileEntry, FileRecord], ...]
    unreadable_new: tuple[ArchiveFileEntry, ...]
    skipped_entries: tuple[tuple[str, str], ...] = ()


@dataclass(frozen=True, slots=True)
class OriginalCurrencyRow:
    """One row of ``物流费用原币底表.xlsx`` (``物流费用（原币）`` sheet)."""

    invoice_no: str
    currency: str
    category_amounts: dict[str, Decimal] = field(default_factory=zero_category_amounts)


@dataclass(frozen=True, slots=True)
class CRow:
    """One row of ``C_物流费用表.xlsx`` (``物流费用表`` sheet)."""

    invoice_no: str
    category_amounts_rmb: dict[str, Decimal] = field(default_factory=zero_category_amounts)
    is_all_zero: bool = False
    zero_reason: str = ""


@dataclass(frozen=True, slots=True)
class NegativeCategoryRecord:
    """One invoice-category whose RMB sum was negative and clamped to 0 in C."""

    invoice_no: str
    category_key: str
    category_label: str
    rmb_total: Decimal
    original_currency_summary: str


@dataclass(frozen=True, slots=True)
class WorkbookBundleInput:
    """Complete immutable input passed to ``writers.write_all_workbooks(bundle, output_dir)``."""

    generated_at: str
    read_scope_text: str
    c_export_scope_label: str
    detail_rows: tuple[SummaryRow, ...]
    extra_columns_by_group: dict[str, tuple[str, ...]]
    original_currency_rows: tuple[OriginalCurrencyRow, ...]
    c_rows: tuple[CRow, ...]
    notices: tuple[SummaryNotice, ...]
    zero_c_invoices: tuple[tuple[str, str], ...]
    negative_categories: tuple[NegativeCategoryRecord, ...]
    duplicate_overlaps: tuple[DuplicateOriginOverlap, ...]


# ---------------------------------------------------------------------------
# Helper to merge discovered extra columns into the 5 fixed right-side groups
# ---------------------------------------------------------------------------

def build_extra_columns_by_group(
    records: tuple[FileRecord, ...] | list[FileRecord],
    rows: tuple[SummaryRow, ...] | list[SummaryRow],
) -> dict[str, tuple[str, ...]]:
    """Keep all 41 default template columns in exact order, appending any extra discovered ones."""
    grouped: dict[str, list[str]] = {
        prefix: list(DEFAULT_EXTRA_COLUMNS_BY_GROUP[prefix])
        for prefix in EXTRA_GROUP_ORDER
    }
    seen: dict[str, set[str]] = {
        prefix: set(cols) for prefix, cols in grouped.items()
    }

    def register(col_name: str) -> None:
        cleaned = nfc_text(col_name).strip()
        if not cleaned:
            return
        for prefix in EXTRA_GROUP_ORDER:
            if cleaned.startswith(prefix):
                if cleaned not in seen[prefix]:
                    grouped[prefix].append(cleaned)
                    seen[prefix].add(cleaned)
                return

    for rec in records:
        for col in rec.extra_columns_order:
            register(col)
    for row in rows:
        for col in row.extra_fields:
            register(col)

    return {prefix: tuple(grouped[prefix]) for prefix in EXTRA_GROUP_ORDER}


def sort_notices(notices: list[SummaryNotice] | tuple[SummaryNotice, ...]) -> tuple[SummaryNotice, ...]:
    """Sort notices with important first, then general, preserving relative order."""
    order = {NOTICE_LEVEL_IMPORTANT: 0, NOTICE_LEVEL_GENERAL: 1}
    return tuple(sorted(notices, key=lambda n: order.get(n.level, 9)))
