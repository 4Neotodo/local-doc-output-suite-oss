"""Deterministic candidate implementation for 已出货采购订单管理表.

The LLM is limited to document understanding.  Identity normalization, schema
validation, matching acceptance, calculations, cumulative state, human-field
protection, workbook rendering, readback, backup, reporting and transactional
replacement are package-owned deterministic operations.
"""

from __future__ import annotations

import copy
import hashlib
import json
import math
import unicodedata
import os
import re
import shutil
import tempfile
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Callable, Iterable, Mapping, Sequence

from openpyxl import load_workbook
from . import currency as _currency
from . import compact_refs as _compact_refs
from . import payment_dates as _payment_dates
from . import order_identity as _orders
from . import pi_references as _pi
from . import logistics as _logistics  # eager: installed packages must not write bytecode later
from openpyxl.styles import PatternFill
from openpyxl.worksheet.filters import AutoFilter

from local_doc_output.ai_structuring import (
    AI_TEXT_GENERATION_CAPABILITY,
    AITextRequest,
    AITextResponse,
    structure_business_input,
)
from local_doc_output.candidate_outputs import CandidateDocument
from local_doc_output.phase_b.table_headers import HeaderIndex, index_table_headers
from local_doc_output.phase_b.workspaces import replace_file
from local_doc_output.source_materials import (
    AITextMaterial,
    parse_canonical_source_row_token,
    serialize_workbook_to_text_material,
    validate_ai_text_materials,
)
from local_doc_output.spec_packages import SpecificationPackageDescriptor
from local_doc_output.workbook_materialization import (
    LegacyWorkbookConverter,
    LibreOfficeWorkbookConverter,
    SUPPORTED_SOURCE_WORKBOOK_SUFFIXES,
    validate_legacy_xls_signature,
)


AI_RESPONSE_SCHEMA_VERSION = "shipped-po-ai-response:v3"
STATE_SCHEMA_VERSION = "shipped-po-state:v2"
MACHINE_LOG_SCHEMA_VERSION = "shipped-po-machine-log:v1"
FIXED_RESPONSE_SERVICE_ID = "shipped-po-fixed-response:v1"

OUTPUT_ONE_FILENAME = "已出货采购订单管理表.xlsx"
OUTPUT_TWO_FILENAME = "B_采购已出货订单报表.xlsx"

OUTPUT_ONE_HEADERS = (
    "下单日期",
    "发票号",
    "销售订单编号",
    "供应商名称",
    "采购订单号",
    "产品",
    "采购数量",
    "采购金额",
    "币种1",
    "是否含税",
    "采购出货数量",
    "采购出货金额",
    "币种2",
    "打托费用RMB",
    "采购其他费用RMB",
    "销售",
    "装柜时间",
    "预付货款",
    "币种3",
    "应付货款",
    "币种4",
    "应付到期日",
    "付款条款",
    "实际付款日期",
    "报关公司抬头",
    "报关公司类型",
)

OUTPUT_TWO_HEADERS = (
    "发票号",
    "销售订单编号",
    "供应商代码",
    "采购订单号",
    "产品",
    "采购出货数量",
    "采购出货金额",
    "币种",
    "是否含税",
    "报关公司抬头",
    "报关公司类型",
    "打托费用RMB",
    "采购其他费用RMB",
)

OUTPUT_TWO_SOURCE_FIELDS = (
    "发票号",
    "销售订单编号",
    "供应商名称",
    "采购订单号",
    "产品",
    "采购出货数量",
    "采购出货金额",
    "币种2",
    "是否含税",
    "报关公司抬头",
    "报关公司类型",
    "打托费用RMB",
    "采购其他费用RMB",
)

MANUAL_FIELDS = (
    "打托费用RMB",
    "采购其他费用RMB",
    "预付货款",
    "币种3",
    "实际付款日期",
)
FORMULA_FIELDS = ("应付货款",)
SYSTEM_FIELDS = tuple(
    field_name
    for field_name in OUTPUT_ONE_HEADERS
    if field_name not in MANUAL_FIELDS and field_name not in FORMULA_FIELDS
)

_TOP_LEVEL_FIELDS = frozenset(
    {
        "schema_version",
        "documents",
        "shipments",
        "purchase_orders",
        "matches",
        "logistics_records",
        "payment_rules",
        "customs_type_rules",
        "historical_rows",
        "unresolved",
    }
)
_DOCUMENT_FIELDS = frozenset(
    {"source_name", "role", "business_identity", "semantic_fingerprint", "issues"}
)
_SHIPMENT_FIELDS = frozenset(
    {"invoice_no", "sales_order_no", "shipment_date", "customer_code", "blocks", "source_refs"}
)
_BLOCK_FIELDS = frozenset(
    {
        "block_id",
        "description",
        "item_no",
        "quantity",
        "purchase_order_no",
        "source_refs",
        "confidence",
        "unresolved_reason",
    }
)
_PURCHASE_ORDER_FIELDS = frozenset(
    {
        "purchase_order_no",
        "sales_order_no",
        "supplier_name",
        "order_date",
        "tax_included",
        "product_short_name",
        "order_quantity",
        "order_amount",
        "currency",
        "lines",
        "source_refs",
    }
)
_PURCHASE_ORDER_LINE_FIELDS = frozenset(
    {
        "line_id",
        "item_no",
        "description",
        "quantity",
        "line_total",
        "currency",
        "base_unit_price",
        "confirmed_unit_components",
        "source_refs",
    }
)
_MATCH_FIELDS = frozenset(
    {
        "invoice_no",
        "shipment_block_id",
        "purchase_order_no",
        "purchase_order_line_id",
        "shipped_quantity",
        "confidence",
        "reason",
    }
)
_LOGISTICS_RECORD_FIELDS = frozenset(
    {
        "record_id",
        "invoice_no",
        "factory_text",
        "factory_names",
        "salesperson",
        "loading_date",
        "loading_status",
        "customs_text",
        "customs_names",
        "scope_note",
        "source_refs",
    }
)
_LOADING_STATUSES = frozenset({"actual", "not_actual", "unclear"})
_CUSTOMS_TYPE_RULE_FIELDS = frozenset(
    {"rule_id", "kind", "company_name", "scope_text", "company_type", "source_refs"}
)
_CUSTOMS_RULE_KINDS = frozenset({"explicit", "fallback"})
_PAYMENT_RULE_FIELDS = frozenset(
    {"supplier_name", "rule_text", "effective_date", "source_refs"}
)
_HISTORICAL_ROW_FIELDS = frozenset({"values", "source_refs"})
_UNRESOLVED_FIELDS = frozenset(
    {"scope", "source_ref", "reason", "suggested_action"}
)

_DOCUMENT_ROLES = frozenset(
    {
        "shipping_document",
        "purchase_order",
        "logistics_record",
        "customs_type_mapping",
        "historical_output_one",
        "payment_rule",
        "unrecognized",
    }
)
_CONFIDENCE_VALUES = frozenset({"high", "unresolved"})
_UNRESOLVED_SCOPES = frozenset({"file", "block", "field", "mapping"})

_DECIMAL_PATTERN = re.compile(r"(?:0|[1-9][0-9]*)(?:\.[0-9]+)?\Z")
_INVOICE_CLEAN_PATTERN = re.compile(r"[^A-Z0-9-]+")
_PRODUCT_CATEGORY_SEPARATOR_PATTERN = re.compile(r"\s*(?:/|／|、|,|，|;|；)\s*")
_MONEY_QUANTUM = Decimal("0.01")
_QUANTITY_QUANTUM = Decimal("0.0001")


class ShippedPOValidationError(ValueError):
    """The package response or workbook violates the confirmed business contract."""

    diagnostic_component = "package"


class ShippedPORunError(RuntimeError):
    """One named package-owned run stage failed without accepting partial state."""

    def __init__(self, stage: str, reason: str) -> None:
        self.stage = stage
        super().__init__(f"shipped PO run failed during {stage}: {reason}")


@dataclass(slots=True)
class FixedResponseAITextService:
    """One-call, zero-network service used by the normal AI structuring path."""

    response: str | Mapping[str, object]
    capabilities: frozenset[str] = field(
        default_factory=lambda: frozenset({AI_TEXT_GENERATION_CAPABILITY}),
        init=False,
    )
    service_id: str = field(default=FIXED_RESPONSE_SERVICE_ID, init=False)
    calls: int = field(default=0, init=False)

    def generate_text(self, request: AITextRequest) -> AITextResponse:
        if not isinstance(request, AITextRequest):
            raise TypeError("request must be an AITextRequest")
        if self.calls:
            raise RuntimeError("fixed response service permits exactly one call")
        self.calls += 1
        content = (
            self.response
            if isinstance(self.response, str)
            else json.dumps(self.response, ensure_ascii=False, sort_keys=True)
        )
        return AITextResponse(content=content)


@dataclass(frozen=True, slots=True)
class ShippedPORunRequest:
    """Caller-owned paths for one cumulative, unpublished local run."""

    source_workbooks: tuple[Path, ...]
    ai_service: object
    document_date: date
    output_directory: Path
    state_directory: Path
    backup_directory: Path
    log_directory: Path
    base_information_workbooks: tuple[Path, ...] = ()
    legacy_workbook_converter: LegacyWorkbookConverter | None = None
    clock: datetime | None = None


@dataclass(frozen=True, slots=True)
class ShippedPORunResult:
    """Committed run facts; no Provider or publication implication is carried."""

    batch_id: str
    output_one_path: Path
    output_two_path: Path
    state_path: Path
    user_report_path: Path
    machine_log_path: Path
    backup_path: Path
    summary: Mapping[str, object]


def _plain_object(value: object, path: str) -> dict[str, object]:
    if type(value) is not dict:
        raise ShippedPOValidationError(f"{path} must be a plain object")
    return value


def _exact_fields(
    value: dict[str, object], expected: frozenset[str], path: str,
    *, optional: frozenset[str] = frozenset(),
) -> None:
    if any(type(key) is not str for key in value):
        raise ShippedPOValidationError(f"{path} contains a non-string field name")
    actual = set(value)
    missing = sorted(expected - actual)
    unknown = sorted(actual - expected - optional)
    if missing or unknown:
        details: list[str] = []
        if missing:
            details.append("missing fields: " + ", ".join(missing))
        if unknown:
            details.append("unknown fields: " + ", ".join(unknown))
        error = ShippedPOValidationError(f"{path} has invalid fields ({'; '.join(details)})")
        error.code = "MODEL_SCHEMA_FIELDS_INVALID"
        error.validation_diagnostic = {
            "kind": "schema_fields", "field": path,
            "missing_fields": missing, "unexpected_field_count": len(unknown),
        }
        raise error


def _array(value: object, path: str) -> list[object]:
    if type(value) is not list:
        raise ShippedPOValidationError(f"{path} must be an array")
    return value


def _string(value: object, path: str) -> str:
    if not isinstance(value, str):
        raise ShippedPOValidationError(f"{path} must be a string")
    normalized = value.strip()
    if not normalized:
        raise ShippedPOValidationError(f"{path} must not be empty")
    return normalized


def _single_line(value: object, path: str) -> str:
    normalized = _string(value, path)
    if "\n" in normalized or "\r" in normalized:
        raise ShippedPOValidationError(f"{path} must be single-line")
    return normalized


def _optional_single_line(value: object, path: str) -> str | None:
    if value is None:
        return None
    return _single_line(value, path)


def _enum(value: object, allowed: frozenset[str], path: str) -> str:
    normalized = _single_line(value, path)
    if normalized not in allowed:
        raise ShippedPOValidationError(
            f"{path} must be one of: {', '.join(sorted(allowed))}"
        )
    return normalized


def _strings(value: object, path: str, *, allow_empty: bool) -> list[str]:
    values = _array(value, path)
    if not values and not allow_empty:
        raise ShippedPOValidationError(f"{path} must not be empty")
    normalized = [_single_line(item, f"{path}[{index}]") for index, item in enumerate(values)]
    if len(normalized) != len(set(normalized)):
        raise ShippedPOValidationError(f"{path} must not contain duplicates")
    return normalized


def _decimal(value: object, path: str, *, optional: bool = True) -> Decimal | None:
    if value is None and optional:
        return None
    if not isinstance(value, str) or _DECIMAL_PATTERN.fullmatch(value) is None:
        raise ShippedPOValidationError(
            f"{path} must be a canonical non-negative decimal string or null"
        )
    try:
        parsed = Decimal(value)
    except InvalidOperation as exc:
        raise ShippedPOValidationError(f"{path} is not a valid decimal") from exc
    if not parsed.is_finite() or parsed < 0:
        raise ShippedPOValidationError(f"{path} must be finite and non-negative")
    return parsed


def _date_value(value: object, path: str, *, optional: bool = True) -> date | None:
    if value is None and optional:
        return None
    if not isinstance(value, str):
        raise ShippedPOValidationError(f"{path} must be YYYY-MM-DD or null")
    try:
        parsed = date.fromisoformat(value)
    except ValueError as exc:
        raise ShippedPOValidationError(f"{path} must be YYYY-MM-DD or null") from exc
    if parsed.isoformat() != value:
        raise ShippedPOValidationError(f"{path} must use canonical YYYY-MM-DD")
    return parsed


def _strict_json_loads(content: str) -> dict[str, object]:
    def reject_duplicates(pairs: list[tuple[str, object]]) -> dict[str, object]:
        result: dict[str, object] = {}
        for key, value in pairs:
            if key in result:
                raise ShippedPOValidationError(f"JSON contains duplicate field {key!r}")
            result[key] = value
        return result

    try:
        value = json.loads(content, object_pairs_hook=reject_duplicates)
    except json.JSONDecodeError as exc:
        raise ShippedPOValidationError(
            f"AI response is not valid JSON at line {exc.lineno}, column {exc.colno}: {exc.msg}"
        ) from exc
    return _plain_object(value, "$")


def normalize_invoice_no(value: object) -> str:
    normalized = _INVOICE_CLEAN_PATTERN.sub("", _single_line(value, "invoice_no").upper())
    if not normalized or not any(character.isdigit() for character in normalized):
        raise ShippedPOValidationError("invoice_no is not a usable business identity")
    return normalized


def normalize_purchase_order_no(value: object) -> str:
    # 工厂段由模型按正文确定。标点也可能属于行键，不能删掉后合并两单。
    return _single_line(value, "purchase_order_no").upper()


def normalize_sales_order_no(value: object) -> str:
    return _single_line(value, "sales_order_no")


def _sales_fields(item, path):
    return {name: _optional_single_line(item[name], f"{path}.{name}")
            for name in ("sales_order_no", "sales_order_base") if name in item}


def _order_key(value):
    if not value:
        return None
    return ''.join(c for c in value.casefold()
                   if not c.isspace() and unicodedata.category(c)[0] != 'P') or None


def _shipping_identity(block, shipment):
    return block if block.get("sales_order_no") or block.get("sales_order_base") else shipment


def _names_order(text, number):
    """一处单号原文是否写出了另一个完整单号，如“C02026001（即E02926001）”。"""
    if not text or not number or not any(char.isdigit() for char in number):
        return False
    return re.search(r"(?<![0-9a-z])" + re.escape(number.casefold()) + r"(?![0-9a-z])", text.casefold()) is not None


def _order_agreement(shipping, po):
    """只用已确认的两边基础号判冲突；原号相同，或一方单据写明两个号是同一单，可提供正向线索。"""
    left, right = (_order_key(item.get("sales_order_base")) for item in (shipping, po))
    if left and right:
        if left == right:
            return True
        one, two = shipping.get("sales_order_no"), po.get("sales_order_no")
        return _names_order(one, two) or _names_order(two, one)
    left = left or _order_key(shipping.get('sales_order_no'))
    right = right or _order_key(po.get('sales_order_no'))
    return True if left and left == right else None


def _select_sales_order(shipment, matched_blocks, po):
    """整行只选一个来源层级，原号、比较依据和引用一起传给写表和追溯。"""
    sources = [block for block in matched_blocks if block.get('sales_order_no')]
    origin = 'block'
    if not sources and shipment.get('sales_order_no'):
        sources, origin = [shipment], 'shipment'
    values = {item['sales_order_no'] for item in sources}
    if len(values) > 1:
        return {'conflict': sorted(values)}
    if po and po.get('sales_order_no'):
        base = _order_key(po.get('sales_order_base'))
        if not sources or (base and _order_key(po['sales_order_no']) != base and all(
                _order_key(item.get('sales_order_base')) == base == _order_key(item['sales_order_no'])
                for item in sources)):
            sources, origin = [po], 'purchase_order'
    if not sources:
        return {}
    return {'origin': origin, 'value': sources[0]['sales_order_no'],
            'source_refs': sorted({ref for item in sources for ref in item['source_refs']})}


def _check_sales_sources(sources, rows, materials, unresolved, previous, same_order_shipments):
    # 只回读筛选后所引行的值（含公式缓存），不在文件名、公式、坐标或别行找号。
    wanted = {ref for item in sources.values() for ref in item.get('source_refs', [])}
    wanted.update(ref for shipment in same_order_shipments.values() for ref in shipment['source_refs'])
    cells = {}
    for material in materials:
        ref = None
        for line in material.content.splitlines():
            if line.startswith('SOURCE_ROW_TOKEN '):
                ref = line.removeprefix('SOURCE_ROW_TOKEN ')
                if ref in wanted:
                    cells[ref] = []
            elif line == 'SOURCE_ROW_END':
                ref = None
            elif ref in cells and '\t' in line:
                parts = line.split('\t')
                if parts[1] == 'FORMULA' and len(parts) != 5:
                    continue
                text = json.loads(parts[-1]) if parts[-2] in ('STRING', 'CACHED_STRING') else parts[-1]
                cells[ref].append(' '.join(text.splitlines()))
    def evidence_for(refs, value):
        return [{'source_ref': ref, 'text': text}
                for ref in refs for text in cells.get(ref, []) if _contains_literal(text, value)]

    # 未重算的历史行只保留原证据和待核提示，不用同名新文件重验。
    refreshed = set(sources)
    sources.update({key: item for key, item in previous.items() if key in rows and key not in refreshed})
    for key, item in sources.items():
        if not item:
            continue
        reason = None
        if 'conflict' in item:
            reason = '出货明细列出多个销售订单，无法确定本行编号：' + '、'.join(item['conflict'])
        else:
            value = item['value']
            refs = item['source_refs']
            if key in refreshed and any(cells.get(ref) for ref in refs):
                item['evidence'] = evidence_for(refs, value)
            elif key in refreshed:
                prior = previous.get(key, {})
                if prior.get('value') == value and prior.get('source_refs') == refs and 'evidence' in prior:
                    item['evidence'] = prior['evidence']
            if not item.get('evidence') and key in same_order_shipments:
                shipment = same_order_shipments[key]
                shared_refs = sorted(set(shipment['source_refs']))
                evidence = evidence_for(shared_refs, value)
                if evidence:
                    item.update(origin='shipment', value=shipment['sales_order_no'],
                                source_refs=shared_refs, evidence=evidence)
            if not item.get('evidence'):
                reason = f'所引原件位置无法核实销售订单编号“{value}”，请核对原件'
                if 'evidence' in item:
                    rows[key]['销售订单编号'] = None
        if reason:
            unresolved.append({'scope': 'field', 'field': '销售订单编号', 'row_key': key,
                               'source_ref': (item.get('source_refs') or [key])[0],
                               'notice_level': 'important' if 'conflict' in item else 'general',
                               'notice_category': 'identity', 'notice_title': '销售订单编号待核', 'reason': reason,
                               'suggested_action': '请核对出货单据和采购订单上的原号及对应明细'})


def _contains_literal(text, value):
    # 原字不能只是另一串连续字母数字的一部分。
    start = text.find(value)
    while start >= 0:
        end = start + len(value)
        if not (start and text[start - 1].isalnum()) and not text[end:end + 1].isalnum():
            return True
        start = text.find(value, start + 1)
    return False


def _sales_order_records(structured: Mapping[str, object]) -> list[dict[str, object]]:
    records = []
    objects = []
    for index, shipment in enumerate(structured.get("shipments", [])):
        objects.append((f"$.shipments[{index}].sales_order_no", shipment))
        for block_index, block in enumerate(shipment.get("blocks", [])):
            objects.append((f"$.shipments[{index}].blocks[{block_index}].sales_order_no", block))
    for index, purchase_order in enumerate(structured.get("purchase_orders", [])):
        objects.append((f"$.purchase_orders[{index}].sales_order_no", purchase_order))
    for field_path, item in objects:
        value = item.get("sales_order_no")
        if value is None:
            continue
        base = item.get('sales_order_base')
        records.append({'field': field_path, 'raw_value': value, 'sales_order_base': base,
                        'comparison_key': _order_key(base or value), 'source_refs': list(item['source_refs'])})
    return records


def normalize_customer_code(value: object) -> str:
    normalized = re.sub(r"[^A-Z0-9]", "", _single_line(value, "customer_code").upper())
    if not normalized:
        raise ShippedPOValidationError("customer_code is not usable")
    return normalized


def _normalize_tax_included(value: object, path: str) -> str | None:
    text = _optional_single_line(value, path)
    if text is None:
        return None
    normalized = re.sub(r"[\s_-]+", "", text).casefold()
    if normalized in {
        "是",
        "含税",
        "已含税",
        "包含税",
        "有税",
        "yes",
        "true",
        "1",
        "taxincluded",
        "inclusiveoftax",
    }:
        return "是"
    if normalized in {
        "否",
        "不含税",
        "未税",
        "未含税",
        "无税",
        "no",
        "false",
        "0",
        "taxexcluded",
        "exclusiveoftax",
    }:
        return "否"
    raise ShippedPOValidationError(
        f"{path} must semantically resolve to the template value '是' or '否'"
    )


def _normalize_product_short_name(value: object, path: str) -> str | None:
    """Canonicalize model-authored PO product categories without inventing one.

    Category semantics remain model-owned because descriptions and layouts drift.
    Deterministic code only makes the visible multi-category contract stable:
    trim, de-duplicate in first-appearance order, and join with ``/``.
    """

    text = _optional_single_line(value, path)
    if text is None:
        return None
    categories: list[str] = []
    seen: set[str] = set()
    for raw in _PRODUCT_CATEGORY_SEPARATOR_PATTERN.split(text):
        category = raw.strip()
        if not category:
            continue
        identity = category.casefold()
        if identity in seen:
            continue
        seen.add(identity)
        categories.append(category)
    if not categories:
        raise ShippedPOValidationError(f"{path} contains no usable product category")
    return "/".join(categories)


def _supplier_aliases(value: str) -> tuple[str, ...]:
    aliases = {value.strip()}
    bracket_contents = re.findall(r"[（(]([^）)]+)[）)]", value)
    without_brackets = re.sub(r"[（(][^）)]*[）)]", "", value).strip()
    if without_brackets:
        aliases.add(without_brackets)
    for part in (*bracket_contents, *re.split(r"[/、,，;；]", value)):
        stripped = part.strip()
        if stripped:
            aliases.add(stripped)
    return tuple(sorted(aliases))


def _supplier_match_key(value: str) -> str:
    return re.sub(r"[^0-9a-z\u4e00-\u9fff]", "", value.casefold())


def _canonical_supplier_name(
    supplier_name: str | None,
    payment_rules: Sequence[Mapping[str, object]],
) -> str | None:
    """Use the base-information supplier label when it is uniquely identifiable.

    The PO remains the authority for supplier identity.  Payment-rule labels are
    only used as the controlled business vocabulary for the visible short name.
    """

    if supplier_name is None:
        return None
    raw_key = _supplier_match_key(supplier_name)
    canonical_names = sorted(
        {
            str(rule["supplier_name"])
            for rule in payment_rules
            if rule.get("supplier_name") not in (None, "")
        }
    )
    exact = [
        name
        for name in canonical_names
        if name.casefold() == supplier_name.casefold()
    ]
    if len(exact) == 1:
        return exact[0]

    matches: list[tuple[int, str]] = []
    for name in canonical_names:
        alias_keys = {
            _supplier_match_key(alias)
            for alias in _supplier_aliases(name)
            if len(_supplier_match_key(alias)) >= 2
        }
        matching_lengths = {
            len(alias_key)
            for alias_key in alias_keys
            if alias_key in raw_key or raw_key in alias_key
        }
        if matching_lengths:
            matches.append((max(matching_lengths), name))
    if not matches:
        return supplier_name
    # A longer textual overlap is not evidence that two supplier identities are one.
    best = sorted({name for _, name in matches})
    return best[0] if len(best) == 1 else None


def _customer_code_from_sales_order(value: str | None, mappings=()) -> str | None:
    """Legacy fallback uses the current master, never a sample code length."""
    if value is None:
        return None
    try:
        order = normalize_sales_order_no(value).upper()
    except ShippedPOValidationError:
        return None
    candidates = set()
    for mapping in mappings:
        code = normalize_customer_code(mapping["customer_code"])
        # The documented sample-order marker is only an alternate spelling of
        # an actual master code, never authority to truncate an unknown code.
        prefixes = (code, code[0] + "S" + code[1:])
        if any(order.startswith(prefix) for prefix in prefixes):
            candidates.add(code)
    return next(iter(candidates)) if len(candidates) == 1 else None


def _money(value: Decimal | None) -> str | None:
    if value is None:
        return None
    return format(value.quantize(_MONEY_QUANTUM, rounding=ROUND_HALF_UP), ".2f")


def _quantity(value: Decimal | None) -> str | None:
    if value is None:
        return None
    normalized = value.quantize(_QUANTITY_QUANTUM, rounding=ROUND_HALF_UP).normalize()
    return format(normalized, "f")


def _row_key(values: Mapping[str, object]) -> str:
    invoice = normalize_invoice_no(values.get("发票号"))
    po_value = values.get("采购订单号")
    po = "<placeholder>" if po_value in (None, "") else normalize_purchase_order_no(po_value)
    return f"{invoice}|{po}"


def _json_value(value: object) -> object:
    if isinstance(value, (date, datetime)):
        return value.isoformat()
    if isinstance(value, Decimal):
        return format(value, "f")
    if type(value) in (str, int, float, bool) or value is None:
        return value
    raise TypeError(f"unsupported state value type {type(value).__name__}")


def _normalized_cell(value: object) -> object:
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, Decimal):
        return format(value, "f")
    if type(value) is float:
        return format(Decimal(str(value)).normalize(), "f")
    if type(value) is int:
        return str(value)
    if isinstance(value, str):
        stripped = value.strip()
        return stripped or None
    if value is None:
        return None
    return str(value)


def _normalize_historical_values(value: object, path: str) -> dict[str, object]:
    values = _plain_object(value, path)
    expected = frozenset(OUTPUT_ONE_HEADERS)
    _exact_fields(values, expected, path)
    normalized = {header: _normalized_cell(values[header]) for header in OUTPUT_ONE_HEADERS}
    for field in ("币种1", "币种2", "币种3", "币种4"):
        normalized[field] = _currency.normalize(normalized[field])
    normalize_invoice_no(normalized["发票号"])
    if normalized["采购订单号"] not in (None, ""):
        normalized["采购订单号"] = normalize_purchase_order_no(normalized["采购订单号"])
    return normalized


def _normalize_response(
    value: dict[str, object],
    *,
    source_material_names: tuple[str, ...] | None,
) -> dict[str, object]:
    _exact_fields(value, _TOP_LEVEL_FIELDS, "$")
    if value["schema_version"] != AI_RESPONSE_SCHEMA_VERSION:
        raise ShippedPOValidationError(
            f"$.schema_version must equal {AI_RESPONSE_SCHEMA_VERSION!r}"
        )

    result: dict[str, object] = {"schema_version": AI_RESPONSE_SCHEMA_VERSION}

    documents: list[dict[str, object]] = []
    document_names: set[str] = set()
    for index, raw in enumerate(_array(value["documents"], "$.documents")):
        path = f"$.documents[{index}]"
        document = _plain_object(raw, path)
        _exact_fields(document, _DOCUMENT_FIELDS, path)
        source_name = _single_line(document["source_name"], f"{path}.source_name")
        if source_name in document_names:
            raise ShippedPOValidationError(f"{path}.source_name is duplicated")
        document_names.add(source_name)
        documents.append(
            {
                "source_name": source_name,
                "role": _enum(document["role"], _DOCUMENT_ROLES, f"{path}.role"),
                "business_identity": _optional_single_line(
                    document["business_identity"], f"{path}.business_identity"
                ),
                "semantic_fingerprint": _single_line(
                    document["semantic_fingerprint"], f"{path}.semantic_fingerprint"
                ),
                "issues": _strings(document["issues"], f"{path}.issues", allow_empty=True),
            }
        )
    if source_material_names is not None:
        expected = set(source_material_names)
        if document_names != expected:
            missing = sorted(expected - document_names)
            unknown = sorted(document_names - expected)
            raise ShippedPOValidationError(
                "$.documents must represent every bound source exactly once "
                f"(missing={missing}, unknown={unknown})"
            )
    result["documents"] = documents

    shipments: list[dict[str, object]] = []
    shipments_by_invoice: dict[str, dict[str, object]] = {}
    blocks_by_id: dict[str, tuple[str, dict[str, object]]] = {}
    for index, raw in enumerate(_array(value["shipments"], "$.shipments")):
        path = f"$.shipments[{index}]"
        shipment = _plain_object(raw, path)
        _exact_fields(shipment, _SHIPMENT_FIELDS, path, optional=frozenset({'sales_order_base', 'document_kind'}))
        invoice_no = normalize_invoice_no(shipment["invoice_no"])
        if invoice_no in shipments_by_invoice:
            raise ShippedPOValidationError(f"{path}.invoice_no duplicates {invoice_no!r}")
        customer_code = shipment["customer_code"]
        normalized_customer = (
            None if customer_code is None else normalize_customer_code(customer_code)
        )
        blocks: list[dict[str, object]] = []
        raw_blocks = _array(shipment["blocks"], f"{path}.blocks")
        if not raw_blocks:
            raise ShippedPOValidationError(f"{path}.blocks must not be empty")
        for block_index, block_raw in enumerate(raw_blocks):
            block_path = f"{path}.blocks[{block_index}]"
            block = _plain_object(block_raw, block_path)
            _exact_fields(
                block, _BLOCK_FIELDS, block_path,
                optional=frozenset({"sales_order_no", "sales_order_base", "quantity_partition", "pi_refs", "quantity_cell"}),
            )
            block_id = _single_line(block["block_id"], f"{block_path}.block_id")
            if block_id in blocks_by_id:
                from local_doc_output.ai_structuring import SafeFailureDiagnostic
                error = ShippedPOValidationError(f"{block_path}.block_id is duplicated")
                error.code = "PACKAGE_INTERNAL_ID_INVALID"
                error.safe_diagnostic = SafeFailureDiagnostic("STRUCTURE_INVALID", "$")
                error.validation_diagnostic = {"kind": "internal_identity",
                    "field": f"{block_path}.block_id", "reason": "duplicate_block_id"}
                raise error
            purchase_order_value = block["purchase_order_no"]
            normalized_po = (
                None
                if purchase_order_value is None
                else normalize_purchase_order_no(purchase_order_value)
            )
            confidence = _enum(
                block["confidence"], _CONFIDENCE_VALUES, f"{block_path}.confidence"
            )
            unresolved_reason = _optional_single_line(
                block["unresolved_reason"], f"{block_path}.unresolved_reason"
            )
            if confidence == "unresolved" and unresolved_reason is None:
                raise ShippedPOValidationError(
                    f"{block_path}.unresolved_reason is required for unresolved confidence"
                )
            normalized_block = {
                "block_id": block_id,
                "description": _optional_single_line(
                    block["description"], f"{block_path}.description"
                ),
                "item_no": _optional_single_line(block["item_no"], f"{block_path}.item_no"),
                "quantity": _decimal(block["quantity"], f"{block_path}.quantity"),
                "purchase_order_no": normalized_po,
                "source_refs": _strings(
                    block["source_refs"], f"{block_path}.source_refs", allow_empty=False
                ),
                "confidence": confidence,
                "unresolved_reason": unresolved_reason,
            }
            normalized_block.update(_sales_fields(block, block_path))
            if block.get('pi_refs'):
                normalized_block['pi_refs'] = _strings(block['pi_refs'], f'{block_path}.pi_refs', allow_empty=True)
            if block.get("quantity_partition") is not None:
                partition = _plain_object(block["quantity_partition"], f"{block_path}.quantity_partition")
                _exact_fields(partition, frozenset({"source_ref", "total_quantity"}), f"{block_path}.quantity_partition")
                source_ref = _single_line(partition["source_ref"], f"{block_path}.quantity_partition.source_ref")
                if source_ref not in normalized_block["source_refs"]:
                    raise ShippedPOValidationError("quantity partition must bind its physical source row")
                _decimal(partition["total_quantity"], f"{block_path}.quantity_partition.total_quantity", optional=False)
                normalized_block["quantity_partition"] = dict(partition)
            blocks.append(normalized_block)
            blocks_by_id[block_id] = (invoice_no, normalized_block)
        normalized_shipment = {
            "invoice_no": invoice_no,
            "document_kind": shipment.get("document_kind", "packing_list"),
            **_sales_fields(shipment, path),
            "shipment_date": _date_value(
                shipment["shipment_date"], f"{path}.shipment_date"
            ),
            "customer_code": normalized_customer,
            "blocks": blocks,
            "source_refs": _strings(
                shipment["source_refs"], f"{path}.source_refs", allow_empty=False
            ),
        }
        shipments.append(normalized_shipment)
        shipments_by_invoice[invoice_no] = normalized_shipment
    partitions = {}
    for shipment in shipments:
        for block in shipment["blocks"]:
            if partition := block.get("quantity_partition"):
                partitions.setdefault(partition["source_ref"], []).append(block)
    for partition_blocks in partitions.values():
        totals = {Decimal(block["quantity_partition"]["total_quantity"]) for block in partition_blocks}
        quantities = [block["quantity"] for block in partition_blocks]
        if (len(partition_blocks) < 2 or len(totals) != 1 or any(q is None for q in quantities)
                or sum(quantities, Decimal(0)) != next(iter(totals))):
            raise ShippedPOValidationError("explicit order quantity shares must be complete and conserve the source total")
    result["shipments"] = shipments

    purchase_orders: list[dict[str, object]] = []
    purchase_orders_by_no: dict[str, dict[str, object]] = {}
    purchase_order_lines: dict[str, tuple[str, dict[str, object]]] = {}
    for index, raw in enumerate(_array(value["purchase_orders"], "$.purchase_orders")):
        path = f"$.purchase_orders[{index}]"
        purchase_order = _plain_object(raw, path)
        _exact_fields(purchase_order, _PURCHASE_ORDER_FIELDS, path,
                      optional=frozenset({"customer_code", "sales_order_base"}))
        purchase_order_no = normalize_purchase_order_no(purchase_order["purchase_order_no"])
        if purchase_order_no in purchase_orders_by_no:
            raise ShippedPOValidationError(
                f"{path}.purchase_order_no duplicates {purchase_order_no!r}"
            )
        lines: list[dict[str, object]] = []
        for line_index, line_raw in enumerate(
            _array(purchase_order["lines"], f"{path}.lines")
        ):
            line_path = f"{path}.lines[{line_index}]"
            line = _plain_object(line_raw, line_path)
            _exact_fields(line, _PURCHASE_ORDER_LINE_FIELDS, line_path, optional=frozenset({'pi_refs', 'sales_order_no'}))
            line_id = _single_line(line["line_id"], f"{line_path}.line_id")
            if line_id in purchase_order_lines:
                from local_doc_output.ai_structuring import SafeFailureDiagnostic
                error = ShippedPOValidationError(f"{line_path}.line_id is duplicated")
                error.code = "PACKAGE_INTERNAL_ID_INVALID"
                error.safe_diagnostic = SafeFailureDiagnostic("STRUCTURE_INVALID", "$")
                error.validation_diagnostic = {"kind": "internal_identity",
                    "field": f"{line_path}.line_id", "reason": "duplicate_line_id"}
                raise error
            normalized_line = {
                "currency": _currency.normalize(line["currency"]),
                "line_id": line_id,
                "item_no": _optional_single_line(line["item_no"], f"{line_path}.item_no"),
                "description": _optional_single_line(
                    line["description"], f"{line_path}.description"
                ),
                "quantity": _decimal(line["quantity"], f"{line_path}.quantity"),
                "line_total": _decimal(
                    line["line_total"], f"{line_path}.line_total"
                ),
                "base_unit_price": _decimal(
                    line["base_unit_price"], f"{line_path}.base_unit_price"
                ),
                "confirmed_unit_components": [
                    _decimal(component, f"{line_path}.confirmed_unit_components[{component_index}]", optional=False)
                    for component_index, component in enumerate(
                        _array(
                            line["confirmed_unit_components"],
                            f"{line_path}.confirmed_unit_components",
                        )
                    )
                ],
                "source_refs": _strings(
                    line["source_refs"], f"{line_path}.source_refs", allow_empty=False
                ),
            }
            normalized_line.update(_sales_fields(line, line_path))
            if line.get('pi_refs'):
                normalized_line['pi_refs'] = _strings(line['pi_refs'], f'{line_path}.pi_refs', allow_empty=True)
            lines.append(normalized_line)
            purchase_order_lines[line_id] = (purchase_order_no, normalized_line)
        normalized_purchase_order = {
            **({"customer_code": None if purchase_order["customer_code"] is None
                else normalize_customer_code(purchase_order["customer_code"])}
               if "customer_code" in purchase_order else {}),
            "currency": _currency.normalize(purchase_order["currency"]),
            "purchase_order_no": purchase_order_no,
            **_sales_fields(purchase_order, path),
            "supplier_name": _optional_single_line(
                purchase_order["supplier_name"], f"{path}.supplier_name"
            ),
            "order_date": _date_value(purchase_order["order_date"], f"{path}.order_date"),
            "tax_included": _normalize_tax_included(
                purchase_order["tax_included"], f"{path}.tax_included"
            ),
            "product_short_name": _normalize_product_short_name(
                purchase_order["product_short_name"], f"{path}.product_short_name"
            ),
            "order_quantity": _decimal(
                purchase_order["order_quantity"], f"{path}.order_quantity"
            ),
            "order_amount": _decimal(
                purchase_order["order_amount"], f"{path}.order_amount"
            ),
            "lines": lines,
            "source_refs": _strings(
                purchase_order["source_refs"], f"{path}.source_refs", allow_empty=False
            ),
        }
        purchase_orders.append(normalized_purchase_order)
        purchase_orders_by_no[purchase_order_no] = normalized_purchase_order
    result["purchase_orders"] = purchase_orders

    matches: list[dict[str, object]] = []
    match_identities: set[tuple[str, str, str, str | None]] = set()
    for index, raw in enumerate(_array(value["matches"], "$.matches")):
        path = f"$.matches[{index}]"
        match = _plain_object(raw, path)
        _exact_fields(match, _MATCH_FIELDS, path)
        invoice_no = normalize_invoice_no(match["invoice_no"])
        block_id = _single_line(match["shipment_block_id"], f"{path}.shipment_block_id")
        purchase_order_no = normalize_purchase_order_no(match["purchase_order_no"])
        line_id = _optional_single_line(
            match["purchase_order_line_id"], f"{path}.purchase_order_line_id"
        )
        if invoice_no not in shipments_by_invoice:
            raise ShippedPOValidationError(f"{path}.invoice_no references no shipment")
        if block_id not in blocks_by_id or blocks_by_id[block_id][0] != invoice_no:
            error = ShippedPOValidationError(
                f"{path}.shipment_block_id does not belong to the referenced Invoice"
            )
            error.validation_diagnostic = {
                "kind": "schema_reference", "field": f"{path}.shipment_block_id",
                "reason": "block_not_found" if block_id not in blocks_by_id else "block_owner_mismatch",
                "match_index": index,
            }
            raise error
        if purchase_order_no not in purchase_orders_by_no:
            raise ShippedPOValidationError(
                f"{path}.purchase_order_no references no purchase order"
            )
        if line_id is not None:
            line_owner = purchase_order_lines.get(line_id)
            if line_owner is None or line_owner[0] != purchase_order_no:
                raise ShippedPOValidationError(
                    f"{path}.purchase_order_line_id does not belong to the referenced PO"
                )
        identity = (invoice_no, block_id, purchase_order_no, line_id)
        if identity in match_identities:
            raise ShippedPOValidationError(f"{path} duplicates an existing match")
        match_identities.add(identity)
        confidence = _enum(match["confidence"], _CONFIDENCE_VALUES, f"{path}.confidence")
        reason = _optional_single_line(match["reason"], f"{path}.reason")
        if confidence == "unresolved" and reason is None:
            raise ShippedPOValidationError(f"{path}.reason is required when unresolved")
        block = blocks_by_id[block_id][1]
        shipped_quantity = _decimal(match["shipped_quantity"], f"{path}.shipped_quantity")
        shipping = _shipping_identity(block, shipments_by_invoice[invoice_no])
        po = purchase_orders_by_no[purchase_order_no]
        number = _orders.printed_no(purchase_order_no)
        if _pi.zero(block):
            continue
        if line_id and (line_pi := purchase_order_lines[line_id][1].get('sales_order_no')):
            po = {**po, 'sales_order_no': line_pi, 'sales_order_base': line_pi}
        named = _orders.names_purchase_order(block['purchase_order_no'], po)
        if confidence == 'high' and block['purchase_order_no'] is not None and not named:
            confidence = 'unresolved'
            reason = (f"明细写的是工厂采购订单“{block['purchase_order_no']}”，与配对的“{number}”"
                      "归属不一致，未计入；请核对该明细的采购订单")
        # 出货单据写明了工厂采购单号、且这个号只有一张时，两边销售订单写成不同的号也按采购单号对应。
        elif (confidence == 'high' and _order_agreement(shipping, po) is False
                and not (named and not _orders.is_shared(purchase_order_no))):
            confidence = 'unresolved'
            reason = (f"出货单据的销售订单“{shipping.get('sales_order_no') or shipping['sales_order_base']}”"
                      f"与采购订单上的“{po.get('sales_order_no') or po['sales_order_base']}”归属不一致，"
                      "未计入；请核对对应订单")
        if (confidence == "high" and shipped_quantity is not None
                and (block["quantity"] is None or shipped_quantity > block["quantity"])):
            # A relation may copy or take a noted share of a known quantity, never exceed it.
            confidence = "unresolved"
            reason = ("这部分出货的关联数量与明细依据不一致，暂未计入；请核对对应出货明细。"
                      "原件无误时，请到技术维护页下载处理记录交给维护人员")
        matches.append(
            {
                "invoice_no": invoice_no,
                "shipment_block_id": block_id,
                "purchase_order_no": purchase_order_no,
                "purchase_order_line_id": line_id,
                "shipped_quantity": shipped_quantity,
                "confidence": confidence,
                "reason": reason,
            }
        )
    # 一条明细可按单据写明的数量分给几张订单；没写各自数量或合计超过本行时不选、不分。
    consumers: dict[tuple[str, str], list[dict[str, object]]] = {}
    for match in matches:
        if match["confidence"] == "high":
            key = (str(match["invoice_no"]), str(match["shipment_block_id"]))
            consumers.setdefault(key, []).append(match)
    for (_, block_id), block_matches in consumers.items():
        shares = [match["shipped_quantity"] for match in block_matches]
        if len(block_matches) > 1 and (None in shares or sum(shares) > blocks_by_id[block_id][1]["quantity"]):
            for match in block_matches:
                match["confidence"] = "unresolved"
                match["reason"] = ("同一出货明细对应了多条采购记录，无法确认归属，暂未计入；"
                                   "请核对对应订单。原件无误时，请到技术维护页下载处理记录交给维护人员")
    result["matches"] = matches

    payment_rules: list[dict[str, object]] = []
    for index, raw in enumerate(_array(value["payment_rules"], "$.payment_rules")):
        path = f"$.payment_rules[{index}]"
        rule = _plain_object(raw, path)
        _exact_fields(rule, _PAYMENT_RULE_FIELDS | ({"due_rule"} if "due_rule" in rule else set()), path)
        from .payment_dates import validate as validate_due_rule
        payment_rules.append(
            {
                "supplier_name": _single_line(rule["supplier_name"], f"{path}.supplier_name"),
                "rule_text": _single_line(rule["rule_text"], f"{path}.rule_text"),
                **({"due_rule": validate_due_rule(rule["due_rule"], error=ShippedPOValidationError)}
                   if "due_rule" in rule else {}),
                "effective_date": _date_value(rule["effective_date"], f"{path}.effective_date"),
                "source_refs": _strings(
                    rule["source_refs"], f"{path}.source_refs", allow_empty=False
                ),
            }
        )
    result["payment_rules"] = payment_rules
    for purchase_order in purchase_orders:
        purchase_order["supplier_name"] = _canonical_supplier_name(
            purchase_order["supplier_name"], payment_rules
        )

    logistics_records: list[dict[str, object]] = []
    logistics_ids: set[str] = set()
    for index, raw in enumerate(_array(value["logistics_records"], "$.logistics_records")):
        path = f"$.logistics_records[{index}]"
        record = _plain_object(raw, path)
        _exact_fields(record, _LOGISTICS_RECORD_FIELDS, path)
        record_id = _single_line(record["record_id"], f"{path}.record_id")
        base_id, suffix = record_id, 2
        while record_id in logistics_ids:  # model-internal id; staged groups may reuse it
            record_id, suffix = f"{base_id}#{suffix}", suffix + 1
        logistics_ids.add(record_id)
        logistics_records.append(
            {
                "record_id": record_id,
                "invoice_no": normalize_invoice_no(record["invoice_no"]),
                "factory_text": _optional_single_line(record["factory_text"], f"{path}.factory_text"),
                "factory_names": _strings(record["factory_names"], f"{path}.factory_names", allow_empty=True),
                "salesperson": _optional_single_line(record["salesperson"], f"{path}.salesperson"),
                "loading_date": _date_value(record["loading_date"], f"{path}.loading_date"),
                "loading_status": _enum(record["loading_status"], _LOADING_STATUSES, f"{path}.loading_status"),
                "customs_text": _optional_single_line(record["customs_text"], f"{path}.customs_text"),
                "customs_names": _strings(record["customs_names"], f"{path}.customs_names", allow_empty=True),
                "scope_note": _optional_single_line(record["scope_note"], f"{path}.scope_note"),
                "source_refs": _strings(record["source_refs"], f"{path}.source_refs", allow_empty=False),
            }
        )
    result["logistics_records"] = logistics_records

    customs_type_rules: list[dict[str, object]] = []
    rule_ids: set[str] = set()
    for index, raw in enumerate(_array(value["customs_type_rules"], "$.customs_type_rules")):
        path = f"$.customs_type_rules[{index}]"
        rule = _plain_object(raw, path)
        _exact_fields(rule, _CUSTOMS_TYPE_RULE_FIELDS, path)
        rule_id = _single_line(rule["rule_id"], f"{path}.rule_id")
        base_id, suffix = rule_id, 2
        while rule_id in rule_ids:  # model-internal id; staged groups may reuse it
            rule_id, suffix = f"{base_id}#{suffix}", suffix + 1
        rule_ids.add(rule_id)
        kind = _enum(rule["kind"], _CUSTOMS_RULE_KINDS, f"{path}.kind")
        company_name = _optional_single_line(rule["company_name"], f"{path}.company_name")
        if kind == "explicit" and company_name is None:
            raise ShippedPOValidationError(f"{path}.company_name is required for an explicit rule")
        customs_type_rules.append(
            {
                "rule_id": rule_id,
                "kind": kind,
                "company_name": company_name,
                "scope_text": _single_line(rule["scope_text"], f"{path}.scope_text"),
                "company_type": _optional_single_line(rule["company_type"], f"{path}.company_type"),
                "source_refs": _strings(rule["source_refs"], f"{path}.source_refs", allow_empty=False),
            }
        )
    result["customs_type_rules"] = customs_type_rules

    historical_rows: list[dict[str, object]] = []
    historical_keys: set[str] = set()
    for index, raw in enumerate(_array(value["historical_rows"], "$.historical_rows")):
        path = f"$.historical_rows[{index}]"
        historical = _plain_object(raw, path)
        _exact_fields(historical, _HISTORICAL_ROW_FIELDS, path)
        values = _normalize_historical_values(historical["values"], f"{path}.values")
        key = _row_key(values)
        if key in historical_keys:
            raise ShippedPOValidationError(f"{path} duplicates historical key {key!r}")
        historical_keys.add(key)
        historical_rows.append(
            {
                "values": values,
                "source_refs": _strings(
                    historical["source_refs"], f"{path}.source_refs", allow_empty=False
                ),
            }
        )
    result["historical_rows"] = historical_rows

    unresolved: list[dict[str, object]] = []
    for index, raw in enumerate(_array(value["unresolved"], "$.unresolved")):
        path = f"$.unresolved[{index}]"
        item = _plain_object(raw, path)
        _exact_fields(item, _UNRESOLVED_FIELDS, path)
        unresolved.append(
            {
                "scope": _enum(item["scope"], _UNRESOLVED_SCOPES, f"{path}.scope"),
                "source_ref": _single_line(item["source_ref"], f"{path}.source_ref"),
                "reason": _single_line(item["reason"], f"{path}.reason"),
                "suggested_action": _optional_single_line(
                    item["suggested_action"], f"{path}.suggested_action"
                ),
            }
        )
    result["unresolved"] = unresolved
    return result


def _effective_choice(
    entries: Sequence[Mapping[str, object]],
    *,
    event_date: date | None,
    value_fields: tuple[str, ...],
) -> tuple[Mapping[str, object] | None, str | None]:
    dated = [
        entry
        for entry in entries
        if isinstance(entry.get("effective_date"), date)
        and event_date is not None
        and entry["effective_date"] <= event_date
    ]
    if dated:
        chosen_date = max(entry["effective_date"] for entry in dated)
        candidates = [entry for entry in dated if entry["effective_date"] == chosen_date]
    else:
        candidates = [entry for entry in entries if entry.get("effective_date") is None]
    if not candidates:
        return None, "no applicable mapping"
    identities = {
        tuple(str(candidate.get(field_name) or "") for field_name in value_fields)
        for candidate in candidates
    }
    if len(identities) != 1:
        return None, "conflicting mappings at the same priority"
    return candidates[0], None


def _calculate_due_date(shipment_date: date | None, due_rule: Mapping | None) -> date | None:
    """Only execute structured semantics. Text interpretation belongs to the model."""
    from .payment_dates import calculate
    if due_rule is not None and not isinstance(due_rule, Mapping):
        return None
    return calculate(shipment_date, due_rule)


def _effective_unit_price(line: Mapping[str, object] | None) -> Decimal | None:
    if line is None:
        return None
    quantity = line.get("quantity")
    total = line.get("line_total")
    if isinstance(quantity, Decimal) and quantity > 0 and isinstance(total, Decimal):
        return total / quantity
    base = line.get("base_unit_price")
    components = line.get("confirmed_unit_components")
    if isinstance(base, Decimal) and isinstance(components, list) and all(
        isinstance(component, Decimal) for component in components
    ):
        return base + sum(components, Decimal("0"))
    return None


def _select_payment_rule(
    rules: Sequence[Mapping[str, object]],
    supplier_name: str | None,
    shipment_date: date | None,
) -> tuple[str | None, str | None]:
    selected, issue = _select_payment_rule_entry(rules, supplier_name, shipment_date)
    return (None, issue) if selected is None else (str(selected["rule_text"]), None)


def _select_payment_rule_entry(rules, supplier_name, shipment_date):
    if supplier_name is None:
        return None, "supplier unavailable"
    applicable = [
        {**rule, "_due_rule_identity": json.dumps(rule["due_rule"], sort_keys=True)
         if "due_rule" in rule else "legacy"}
        for rule in rules
        if str(rule.get("supplier_name", "")).casefold() == supplier_name.casefold()
    ]
    selected, issue = _effective_choice(
        applicable, event_date=shipment_date, value_fields=("rule_text", "_due_rule_identity")
    )
    return selected, issue


def _resolve_payment(rules, supplier_name, shipment_date):
    selected, issue = _select_payment_rule_entry(rules, supplier_name, shipment_date)
    if selected is None:
        return None, None, issue
    text = str(selected["rule_text"])
    due = _calculate_due_date(shipment_date, selected.get("due_rule"))
    return text, due, None


def _blank_row() -> dict[str, object]:
    return {header: None for header in OUTPUT_ONE_HEADERS}


def _manual_values(source: Mapping[str, object] | None) -> dict[str, object]:
    if source is None:
        return {field_name: None for field_name in MANUAL_FIELDS}
    return {field_name: _normalized_cell(source.get(field_name)) for field_name in MANUAL_FIELDS}


def _payable_amount(values: Mapping[str, object]) -> str | None:
    return _currency.payable(values)


def row_type(row, known=None):
    """占位行：没有采购单号，或只有采购单信息、还没有本票产品和出货数量金额。"""
    if known:
        return known
    return "placeholder" if row.get("采购订单号") in (None, "") or all(
        row.get(field) in (None, "") for field in ("产品", "采购出货数量", "采购出货金额")) else "formal"


def _state_rows(state: Mapping[str, object] | None) -> tuple[dict[str, dict[str, object]], list[str]]:
    if state is None:
        return {}, []
    if state.get("schema_version") != STATE_SCHEMA_VERSION:
        raise ShippedPOValidationError("state schema is unsupported or damaged")
    raw_rows = state.get("rows")
    raw_order = state.get("row_order")
    if type(raw_rows) is not dict or type(raw_order) is not list:
        raise ShippedPOValidationError("state row registry is damaged")
    rows: dict[str, dict[str, object]] = {}
    for key, entry_raw in raw_rows.items():
        if not isinstance(key, str) or type(entry_raw) is not dict:
            raise ShippedPOValidationError("state row registry is damaged")
        values_raw = entry_raw.get("values")
        values = _normalize_historical_values(values_raw, f"state.rows[{key!r}].values")
        if _row_key(values) != key:
            raise ShippedPOValidationError("state row key does not match row values")
        rows[key] = values
    order = [str(key) for key in raw_order]
    if len(order) != len(set(order)) or set(order) != set(rows):
        raise ShippedPOValidationError("state row_order does not match row registry")
    return rows, order


def _documents_state(
    documents: Sequence[Mapping[str, object]],
    source_hashes: Mapping[str, str] | None,
) -> dict[str, object]:
    return {
        str(document["source_name"]): {
            "role": document["role"],
            "business_identity": document["business_identity"],
            "semantic_fingerprint": document["semantic_fingerprint"],
            "content_sha256": None
            if source_hashes is None
            else source_hashes.get(str(document["source_name"])),
        }
        for document in documents
    }


def _serialize_state_row(values: Mapping[str, object]) -> dict[str, object]:
    return {header: _json_value(values.get(header)) for header in OUTPUT_ONE_HEADERS}


def _output_two_rows(rows: Sequence[Mapping[str, object]]) -> list[dict[str, object]]:
    return [
        {
            target: row.get(source)
            for target, source in zip(OUTPUT_TWO_HEADERS, OUTPUT_TWO_SOURCE_FIELDS, strict=True)
        }
        for row in rows
    ]


def _quantity_difference_issues(structured: Mapping[str, object]) -> list[dict[str, object]]:
    """Compare current retained facts; never change or cap shipped quantities."""
    unresolved: list[dict[str, object]] = []
    purchase_orders = {str(po["purchase_order_no"]): po for po in structured["purchase_orders"]}
    purchase_order_lines = {str(line["line_id"]): line
                            for po in structured["purchase_orders"] for line in po["lines"]}
    blocks = {str(block["block_id"]): block
              for shipment in structured["shipments"] for block in shipment["blocks"]}
    # Quantity differences do not negate a supported business relationship.
    # Report them after association; keep the original shipped quantities.
    shipped_by_line: dict[tuple[str, str], Decimal] = {}
    for match in structured["matches"]:
        if match["confidence"] != "high":
            continue
        po_no = str(match["purchase_order_no"])
        po = purchase_orders[po_no]
        line_id = match["purchase_order_line_id"]
        if line_id is None and len(po["lines"]) == 1:
            line_id = po["lines"][0]["line_id"]
        if line_id is None:
            continue
        quantity = match["shipped_quantity"]
        if quantity is None:
            quantity = blocks[str(match["shipment_block_id"])]["quantity"]
        if isinstance(quantity, Decimal):
            line_key = (po_no, str(line_id))
            shipped_by_line[line_key] = shipped_by_line.get(line_key, Decimal("0")) + quantity
    for (po_no, line_id), quantity in shipped_by_line.items():
        line = purchase_order_lines[line_id]
        ordered = line["quantity"]
        if isinstance(ordered, Decimal) and quantity > ordered:
            item = line.get("item_no") or "该采购明细"
            unresolved.append({
                "scope": "field", "source_ref": po_no,
                "notice_level": "important", "notice_category": "quantity", "notice_title": "累计出货数量超过采购明细数量",
                "reason": (f"{item}：累计出货数量{_quantity(quantity)}超过采购明细数量"
                           f"{_quantity(ordered)}；已按出货明细保留数量和金额"),
                "suggested_action": "请核对相关出货单和采购单，确认是否超量或资料需要更正；本次结果可继续检查使用",
            })

    return unresolved


def _unassigned_blocks(shipment, matches):
    """还有货没归到采购单的明细及其数量；没写数量的明细只由提示说明。"""
    assigned: dict[str, Decimal | None] = {}
    for match in matches:
        block_id = str(match["shipment_block_id"])
        share = match["shipped_quantity"]
        assigned[block_id] = None if share is None or assigned.get(block_id, 0) is None else (
            assigned.get(block_id, Decimal(0)) + share)
    result = []
    for block in shipment["blocks"]:
        used = assigned.get(str(block["block_id"]), Decimal(0))
        if block["quantity"] and used is not None and used < block["quantity"]:
            result.append((block, block["quantity"] - used))
    return result


def _build_document_data(
    structured: Mapping[str, object],
    *,
    current_rows: Sequence[Mapping[str, object]],
    prior_state: Mapping[str, object] | None,
    source_hashes: Mapping[str, str] | None,
    batch_id: str,
    quantity_context: Mapping[str, object] | None = None,
    materials: Sequence[AITextMaterial] = (),
    apply_logistics_fields: bool = True,
    logistics_service=None,
) -> dict[str, object]:
    structured = _pi.shipped(structured)
    prior_rows, prior_order = _state_rows(prior_state)
    events: list[dict[str, object]] = []
    unresolved = [dict(item) for item in structured["unresolved"]]

    current_by_key: dict[str, dict[str, object]] = {}
    current_order: list[str] = []
    for index, raw in enumerate(current_rows):
        values = _normalize_historical_values(dict(raw), f"current_rows[{index}]")
        key = _row_key(values)
        if key in current_by_key:
            raise ShippedPOValidationError(f"current output contains duplicate row key {key!r}")
        current_by_key[key] = values
        current_order.append(key)

    baseline = {key: dict(values) for key, values in prior_rows.items()}
    baseline_order = list(prior_order)
    for key, prior in prior_rows.items():
        current = current_by_key.get(key)
        if current is None:
            events.append({"type": "row_restored", "row_key": key})
            continue
        for field_name in MANUAL_FIELDS:
            prior[field_name] = current.get(field_name)
        changed_system_fields = [
            field_name
            for field_name in SYSTEM_FIELDS
            if _normalized_cell(current.get(field_name)) != _normalized_cell(prior.get(field_name))
        ]
        if changed_system_fields:
            events.append(
                {
                    "type": "system_fields_restored",
                    "row_key": key,
                    "fields": changed_system_fields,
                }
            )
        baseline[key] = prior

    historical_keys: list[str] = []
    for historical in structured["historical_rows"]:
        values = dict(historical["values"])
        key = _row_key(values)
        historical_keys.append(key)
        existing = baseline.get(key)
        if existing is None:
            baseline[key] = values
            baseline_order.append(key)
            events.append({"type": "historical_row_imported", "row_key": key})
        else:
            for field_name in MANUAL_FIELDS:
                existing[field_name] = values.get(field_name)
            events.append({"type": "historical_manual_fields_imported", "row_key": key})

    shipments = structured["shipments"]
    affected_invoices = {str(shipment["invoice_no"]) for shipment in shipments}
    for key in list(baseline):
        invoice = key.split("|", 1)[0]
        if invoice in affected_invoices:
            baseline.pop(key)

    purchase_orders = {
        str(purchase_order["purchase_order_no"]): purchase_order
        for purchase_order in structured["purchase_orders"]
    }
    purchase_order_lines = {
        str(line["line_id"]): line
        for purchase_order in structured["purchase_orders"]
        for line in purchase_order["lines"]
    }
    blocks = {
        str(block["block_id"]): block
        for shipment in shipments
        for block in shipment["blocks"]
    }
    high_matches_by_invoice: dict[str, list[Mapping[str, object]]] = {}
    open_reasons: dict[str, list[str]] = {}
    for match in structured["matches"]:
        if match["confidence"] != "high":
            reasons = open_reasons.setdefault(str(match["shipment_block_id"]), [])
            reason = str(match.get("reason") or "match unresolved")
            if reason not in reasons:
                reasons.append(reason)
            continue
        high_matches_by_invoice.setdefault(str(match["invoice_no"]), []).append(match)
    # 一行货可能属于几张采购单时只提示一次。
    unresolved.extend({"scope": "block", "source_ref": block_id, "reason": "；".join(reasons), "suggested_action": None}
                      for block_id, reasons in open_reasons.items())

    unresolved.extend(_quantity_difference_issues(
        structured if quantity_context is None else quantity_context))

    prior_manual = {
        key: _manual_values(current_by_key.get(key) or prior_rows.get(key) or baseline.get(key))
        for key in set(current_by_key) | set(prior_rows) | set(baseline)
    }

    for key, manual in prior_manual.items():
        if key in prior_rows and key not in historical_keys:
            manual["币种3"] = prior_rows[key].get("币种3")

    sales_sources = {}
    same_order_shipments = {}
    generated_keys: list[str] = []
    row_types = {key: entry.get("row_type") for key, entry in ((prior_state or {}).get("rows") or {}).items()}
    partial_placeholders: dict[str, set[str]] = {}
    for shipment in shipments:
        invoice_no = str(shipment["invoice_no"])
        shipment_date = shipment["shipment_date"]
        matches = high_matches_by_invoice.get(invoice_no, [])
        matches_by_po: dict[str, list[Mapping[str, object]]] = {}
        for match in matches:
            matches_by_po.setdefault(str(match["purchase_order_no"]), []).append(match)
        # 行键是发票号＋采购单号；同一张发票里两张采购单同号时无法各占一行，不合并、不挑选。
        printed = [_orders.printed_no(number) for number in matches_by_po]
        for number in sorted({number for number in printed if printed.count(number) > 1}):
            clashing = [key for key in matches_by_po if _orders.printed_no(key) == number]
            for block_id in dict.fromkeys(str(match["shipment_block_id"]) for key in clashing for match in matches_by_po[key]):
                unresolved.append({"scope": "block", "source_ref": block_id, "notice_level": "important",
                                   "reason": f"发票“{invoice_no}”里有两张采购单都用 {number} 这个号，无法分成两行，暂未计入",
                                   "suggested_action": "请与工厂确认并改正其中一张采购单的编号后重新处理"})
            for key in clashing:
                del matches_by_po[key]
        matches = [match for items in matches_by_po.values() for match in items]

        for number, items in matches_by_po.items():
            order = purchase_orders[number]
            for block in {str(match["shipment_block_id"]): blocks[match["shipment_block_id"]] for match in items}.values():
                if _order_agreement(_shipping_identity(block, shipment), order) is not False:
                    continue
                written = _shipping_identity(block, shipment)
                unresolved.append({
                    "scope": "block", "source_ref": str(block["block_id"]), "notice_level": "important",
                    "notice_category": "identity", "notice_title": "两边销售订单号写法不同，已按采购单号对应",
                    "reason": (f"出货单据写的销售订单是“{written.get('sales_order_no') or written['sales_order_base']}”，"
                               f"采购单写的是“{order.get('sales_order_no') or order['sales_order_base']}”；"
                               f"出货单据这一行写明了采购单号 {number}，已按这张采购单计入"),
                    "suggested_action": "请确认两个号是同一单；是则无需处理，不是请改正出货单据上的采购单号后重新处理"})

        remaining = _unassigned_blocks(shipment, matches)
        for block, left in remaining if matches_by_po else ():
            if left < block["quantity"]:
                unresolved.append({
                    "scope": "block", "source_ref": str(block["block_id"]), "notice_level": "important",
                    "notice_category": "quantity", "notice_title": "出货明细只对应上一部分",
                    "reason": (f"发票“{invoice_no}”的“{block['item_no'] or block['description']}”共 {_quantity(block['quantity'])}，"
                               f"其中 {_quantity(left)} 没有找到对应的采购单，暂未计入"),
                    "suggested_action": "请补充对应的采购单，或在出货单据该行旁写明采购单号和数量后重新处理"})
        settled = {str(match["shipment_block_id"]) for match in matches}
        left_ids = {str(block["block_id"]) for block, _ in remaining}
        waiting, covered = _orders.waiting_orders(
            shipment, [block for block in shipment["blocks"]
                       if block["block_id"] in left_ids or block["block_id"] not in settled],
            structured["matches"], purchase_orders, matches_by_po)

        for purchase_order_no in [*sorted(matches_by_po), *waiting]:
            purchase_order = purchase_orders[purchase_order_no]
            # 可能的采购单先占一行：采购单自己的信息照填，产品和出货数量、金额要对上明细才填。
            formal = purchase_order_no in matches_by_po
            po_matches = matches_by_po.get(purchase_order_no, [])
            row = _blank_row()
            key = f"{invoice_no}|{_orders.printed_no(purchase_order_no)}"
            row_types[key] = "formal" if formal else "placeholder"
            selection = _select_sales_order(
                shipment if formal else {}, [blocks[match['shipment_block_id']] for match in po_matches], purchase_order)
            sales_sources[key] = selection
            # 块重复整票标题时，仅允许逐字相同的原号共用标题证据，不参与配对。
            if selection.get('origin') == 'block' and selection['value'] == shipment.get('sales_order_no'):
                same_order_shipments[key] = shipment
            manual = prior_manual.get(key, {field_name: None for field_name in MANUAL_FIELDS})
            row.update(manual)
            row["下单日期"] = (
                None
                if purchase_order["order_date"] is None
                else purchase_order["order_date"].isoformat()
            )
            row["发票号"] = invoice_no
            row["销售订单编号"] = sales_sources[key].get('value')
            row["供应商名称"] = purchase_order["supplier_name"]
            row["采购订单号"] = _orders.printed_no(purchase_order_no)
            row["产品"] = purchase_order["product_short_name"] if formal else None
            row["采购数量"] = _quantity(purchase_order["order_quantity"])
            po_currency = _currency.po_currency(purchase_order)
            row["币种1"] = row["币种2"] = row["币种4"] = po_currency
            _currency.bind_prepaid(row, po_currency)
            row["采购金额"] = _money(purchase_order["order_amount"]) if po_currency else None
            row["是否含税"] = purchase_order["tax_included"]

            quantities: list[Decimal] = []
            amount_total = Decimal("0")
            amount_complete = formal and po_currency is not None
            for match in po_matches:
                block = blocks[str(match["shipment_block_id"])]
                shipped_quantity = match["shipped_quantity"]
                if shipped_quantity is None:
                    shipped_quantity = block["quantity"]
                if isinstance(shipped_quantity, Decimal):
                    quantities.append(shipped_quantity)
                line = (
                    None
                    if match["purchase_order_line_id"] is None
                    else purchase_order_lines[str(match["purchase_order_line_id"])]
                )
                if line is None and len(purchase_order["lines"]) == 1:
                    line = purchase_order["lines"][0]
                unit_price = _effective_unit_price(line) if line and line.get("currency") == po_currency else None
                if not isinstance(shipped_quantity, Decimal) or unit_price is None:
                    amount_complete = False
                else:
                    amount_total += shipped_quantity * unit_price
            row["采购出货数量"] = _quantity(sum(quantities, Decimal("0"))) if quantities else None
            row["采购出货金额"] = _money(amount_total) if amount_complete else None
            # 销售、装柜时间、付款与报关字段由当前物流表及基础档统一派生（logistics.apply_logistics）。
            _currency.report_row(row, unresolved)
            row["应付货款"] = _payable_amount(row)
            baseline[key] = row
            generated_keys.append(key)
            if not formal:
                events.append({"type": "placeholder_created", "invoice_no": invoice_no, "row_key": key})

        rows_by_po = (*matches_by_po, *waiting)
        if not rows_by_po or left_ids - covered:
            # 还有货找不到可能的采购单时，另留一条只有发票信息的占位行，让用户在表里就能看到这票没有出全。
            row = _blank_row()
            row["发票号"] = invoice_no
            key = _row_key(row)
            row_types[key] = "placeholder"
            sales_sources[key] = _select_sales_order(shipment, [], None)
            row["销售订单编号"] = sales_sources[key].get("value")
            baseline[key] = row
            generated_keys.append(key)
            if rows_by_po:
                partial_placeholders[key] = {f"{invoice_no}|{_orders.printed_no(number)}" for number in rows_by_po}
            events.append({"type": "placeholder_created", "invoice_no": invoice_no})

    row_types = {key: row_type(row, row_types.get(key)) for key, row in baseline.items()}
    previous_sources = (prior_state or {}).get('sales_order_sources', {})
    _check_sales_sources(sales_sources, baseline, materials, unresolved, previous_sources, same_order_shipments)
    logistics_outcome = None
    if apply_logistics_fields:
        history_keys = set((prior_state or {}).get("history_row_keys", []) or []) | set(historical_keys)
        logistics_outcome = _logistics.apply_logistics(
            baseline, structured, prior_state, unresolved, service=logistics_service,
            import_authority=lambda key: key in history_keys,
            placeholders={key for key, kind in row_types.items() if kind == "placeholder"},
        )
        for row in baseline.values():
            row["应付货款"] = _payable_amount(row)

    all_keys = set(baseline)
    ordered_keys = [key for key in baseline_order if key in all_keys]
    ordered_keys.extend(key for key in generated_keys if key not in ordered_keys)
    ordered_keys.extend(sorted(all_keys - set(ordered_keys)))
    rows = [baseline[key] for key in ordered_keys]

    prior_comparable = {
        key: _serialize_state_row(value) for key, value in prior_rows.items()
    }
    current_comparable = {
        key: _serialize_state_row(value) for key, value in baseline.items()
    }
    added = sorted(set(current_comparable) - set(prior_comparable))
    removed = sorted(set(prior_comparable) - set(current_comparable))
    updated = sorted(
        key
        for key in set(current_comparable) & set(prior_comparable)
        if current_comparable[key] != prior_comparable[key]
    )
    unchanged = sorted(
        key
        for key in set(current_comparable) & set(prior_comparable)
        if current_comparable[key] == prior_comparable[key]
    )
    blank_fields = sum(
        1
        for row in rows
        for field_name in SYSTEM_FIELDS
        if row.get(field_name) in (None, "")
    )
    placeholder_count = sum(kind == "placeholder" for kind in row_types.values())
    restored_count = sum(1 for event in events if event["type"] == "row_restored")

    state = {
        "schema_version": STATE_SCHEMA_VERSION,
        "last_successful_batch_id": batch_id,
        "documents": _documents_state(structured["documents"], source_hashes),
        "rows": {
            key: {
                "row_type": row_types[key],
                "values": _serialize_state_row(values),
                "system_snapshot": {
                    field_name: _json_value(values.get(field_name)) for field_name in SYSTEM_FIELDS
                },
                "manual_snapshot": {
                    field_name: _json_value(values.get(field_name)) for field_name in MANUAL_FIELDS
                },
                "last_successful_batch_id": batch_id,
            }
            for key, values in baseline.items()
        },
        "row_order": ordered_keys,
        'sales_order_sources': sales_sources,
    }
    if logistics_outcome is not None:
        _logistics.persist(state, logistics_outcome)
        state["history_row_keys"] = sorted(key for key in history_keys if key in baseline)
    summary = {
        "status": "success" if not unresolved else "partial",
        "recognized_file_count": sum(
            1 for document in structured["documents"] if document["role"] != "unrecognized"
        ),
        "unrecognized_file_count": sum(
            1 for document in structured["documents"] if document["role"] == "unrecognized"
        ),
        "added_row_count": len(added),
        "updated_row_count": len(updated),
        "removed_row_count": len(removed),
        "unchanged_row_count": len(unchanged),
        "placeholder_row_count": placeholder_count,
        "restored_row_count": restored_count,
        "blank_system_field_count": blank_fields,
        "unresolved_count": len(unresolved),
        "row_count": len(rows),
    }
    return {
        "output_one_rows": rows,
        "output_two_rows": _output_two_rows(rows),
        "logistics_trace": {} if logistics_outcome is None else logistics_outcome.trace,
        "state": state,
        "summary": summary,
        "events": events,
        "unresolved": unresolved,
        "partial_placeholders": partial_placeholders,
        "recalculated_invoices": affected_invoices,
    }


def _validation_error(detail: str, *, user_message: str | None = None) -> ShippedPOValidationError:
    err = ShippedPOValidationError(detail)
    if user_message:
        err.user_message = user_message
    return err


def _validate_headers(worksheet: object, expected: tuple[str, ...], label: str) -> None:
    actual = tuple(worksheet.cell(row=1, column=index).value for index in range(1, len(expected) + 1))
    if actual != expected or worksheet.max_column != len(expected):
        raise ShippedPOValidationError(
            f"{label} header contract mismatch: expected {expected!r}, got {actual!r}"
        )


def _last_non_empty_data_row(worksheet: object, columns: Iterable[int]) -> int:
    col_list = sorted(set(columns))
    if not col_list:
        col_list = list(range(1, worksheet.max_column + 1))
    last_row = 1
    for row_index in range(2, worksheet.max_row + 1):
        if any(
            _normalized_cell(worksheet.cell(row=row_index, column=col_index).value) not in (None, "")
            for col_index in col_list
        ):
            last_row = row_index
    return last_row


def _index_controlled_headers(
    worksheet: object,
    canonical_headers: tuple[str, ...],
    *,
    code_label: str,
    table_label: str,
    allow_legacy: bool = False,
    is_historical_import: bool = False,
) -> tuple[HeaderIndex, tuple[str, ...], bool, int]:
    headers = canonical_headers
    legacy = False
    prelim = index_table_headers(
        worksheet, header_row=1, required=headers, source=table_label
    )
    if allow_legacy and any(issue.kind == "missing_header" for issue in prelim.issues):
        candidate_legacy = _currency.legacy_headers(canonical_headers)
        legacy_prelim = index_table_headers(
            worksheet, header_row=1, required=candidate_legacy, source=table_label
        )
        if not any(issue.kind == "missing_header" for issue in legacy_prelim.issues):
            headers = candidate_legacy
            legacy = True
            prelim = legacy_prelim
    last_data_row = _last_non_empty_data_row(worksheet, prelim.columns.values())
    data_rows = (2, last_data_row) if last_data_row >= 2 else None
    header_index = index_table_headers(
        worksheet,
        header_row=1,
        required=headers,
        source=table_label,
        data_rows=data_rows,
    )
    if header_index.issues:
        duplicates: list[str] = []
        missing: list[str] = []
        merged: list[str] = []
        for issue in header_index.issues:
            if issue.kind == "duplicate_header":
                cols = "、".join(f"第 {col} 列" for col in issue.columns)
                entry = f"“{issue.header}”（{cols}）"
                if entry not in duplicates:
                    duplicates.append(entry)
            elif issue.kind == "missing_header":
                entry = f"“{issue.header}”"
                if entry not in missing:
                    missing.append(entry)
            elif issue.kind == "merged_required_field":
                entry = f"{issue.location}（列“{issue.header}”）"
                if entry not in merged:
                    merged.append(entry)
        parts: list[str] = []
        if duplicates:
            parts.append("存在重复列名：" + "，".join(duplicates))
        if missing:
            parts.append("缺少必要列：" + "、".join(missing))
        if merged:
            parts.append("表头或数据区存在合并单元格：" + "，".join(merged))
        guidance = (
            "请修正该历史导入表格的表头或取消合并单元格后，在“工作”页重新导入并开始。"
            if is_historical_import
            else "请修正该表格的表头或取消合并单元格后再开始；如需找回修改前的正式版本，可在“结果 → 历史版本与恢复”中查看或恢复。"
        )
        user_msg = (
            f"《{table_label}》（工作表“{worksheet.title}”）"
            + "；".join(parts)
            + f"，已停止读取该表以防字段错位或数据静默变空。{guidance}"
        )
        raise _validation_error(
            f"{code_label} header contract mismatch: {user_msg}",
            user_message=user_msg,
        )
    return header_index, headers, legacy, last_data_row


def _read_output_one(
    path: Path,
    *,
    allow_legacy: bool = False,
    table_label: str = OUTPUT_ONE_FILENAME,
    is_historical_import: bool = False,
) -> list[dict[str, object]]:
    workbook = load_workbook(path, data_only=False, read_only=False, keep_links=False)
    try:
        if len(workbook.worksheets) != 1:
            msg = (
                f"《{table_label}》包含 {len(workbook.worksheets)} 个工作表，按规范只能包含 1 个工作表。"
                + (
                    "请只保留唯一数据工作表后在“工作”页重新导入。"
                    if is_historical_import
                    else "请修正该表格，或在“结果 → 历史版本与恢复”中恢复之前的正式版本后再试。"
                )
            )
            raise _validation_error("output one must contain exactly one worksheet", user_message=msg)
        worksheet = workbook.worksheets[0]
        header_index, headers, legacy, last_data_row = _index_controlled_headers(
            worksheet,
            OUTPUT_ONE_HEADERS,
            code_label="output one",
            table_label=table_label,
            allow_legacy=allow_legacy,
            is_historical_import=is_historical_import,
        )
        col_by_header = header_index.columns
        rows: list[dict[str, object]] = []
        seen: set[str] = set()
        for row_index in range(2, last_data_row + 1):
            values = {
                header: _normalized_cell(worksheet.cell(row=row_index, column=col_by_header[header]).value)
                for header in headers
            }
            if all(value in (None, "") for value in values.values()):
                continue
            if legacy:
                values = _currency.legacy_row(values, OUTPUT_ONE_HEADERS)
            for field in ("币种1", "币种2", "币种3", "币种4"):
                values[field] = _currency.normalize(values[field])
            values["应付货款"] = _payable_amount(values)
            key = _row_key(values)
            if key in seen:
                raise _validation_error(
                    f"output one contains duplicate row key {key!r}",
                    user_message=(
                        f"《{table_label}》存在重复的“发票号 + 采购订单号”记录（{_user_row_identity(key)}），"
                        "请核对并合并重复行后再试。"
                    ),
                )
            seen.add(key)
            rows.append(values)
        return rows
    finally:
        workbook.close()


def _validate_existing_output_two(
    path: Path,
    *,
    allow_legacy: bool = False,
    table_label: str = OUTPUT_TWO_FILENAME,
) -> None:
    workbook = load_workbook(path, data_only=False, read_only=False, keep_links=False)
    try:
        if len(workbook.worksheets) != 1:
            msg = (
                f"《{table_label}》包含 {len(workbook.worksheets)} 个工作表，按规范只能包含 1 个工作表。"
                "请修正该表格，或在“结果 → 历史版本与恢复”中恢复之前的正式版本后再试。"
            )
            raise _validation_error("output two must contain exactly one worksheet", user_message=msg)
        ws = workbook.worksheets[0]
        _index_controlled_headers(
            ws,
            OUTPUT_TWO_HEADERS,
            code_label="output two",
            table_label=table_label,
            allow_legacy=allow_legacy,
            is_historical_import=False,
        )
    finally:
        workbook.close()


def _row_style_snapshot(
    worksheet: object,
    source_row: int,
    columns: int,
) -> tuple[object, ...]:
    return tuple(
        copy.copy(worksheet.cell(row=source_row, column=column_index)._style)
        for column_index in range(1, columns + 1)
    )


def _apply_row_style(
    worksheet: object,
    styles: tuple[object, ...],
    target_row: int,
) -> None:
    for column_index, style in enumerate(styles, start=1):
        worksheet.cell(row=target_row, column=column_index)._style = copy.copy(style)


def _excel_value(field_name: str, value: object) -> object:
    if value in (None, ""):
        return None
    if field_name in {"下单日期", "装柜时间", "应付到期日", "实际付款日期"}:
        if isinstance(value, date):
            return value
        if isinstance(value, str):
            try:
                return date.fromisoformat(value)
            except ValueError:
                return value
    if field_name in {
        "采购数量",
        "采购金额",
        "采购出货数量",
        "采购出货金额",
        "打托费用RMB",
        "采购其他费用RMB",
        "预付货款",
        "应付货款",
    }:
        try:
            return float(Decimal(str(value)))
        except InvalidOperation:
            return value
    return value


def _configure_output_table(
    worksheet: object,
    headers: tuple[str, ...],
    row_count: int,
) -> None:
    last_column = worksheet.cell(row=1, column=len(headers)).column_letter
    header_ref = f"A1:{last_column}1"
    last_print_row = max(1, row_count + 1)
    worksheet.print_area = f"A1:{last_column}{last_print_row}"
    worksheet.page_setup.orientation = "landscape"
    worksheet.page_setup.scale = None
    worksheet.page_setup.fitToWidth = 1
    worksheet.page_setup.fitToHeight = 0
    # Output one has 26 fixed columns.  Letter/A4 paper makes a one-page-wide
    # printout too small to read, so use A3 landscape for that report while the
    # 13-column projection remains on A4 landscape.
    worksheet.page_setup.paperSize = "8" if headers == OUTPUT_ONE_HEADERS else "9"
    worksheet.sheet_properties.pageSetUpPr.fitToPage = True
    worksheet.print_title_rows = "1:1"
    worksheet.page_margins.left = 0.25
    worksheet.page_margins.right = 0.25
    worksheet.page_margins.top = 0.4
    worksheet.page_margins.bottom = 0.4
    worksheet.page_margins.header = 0.2
    worksheet.page_margins.footer = 0.2
    table_names = tuple(worksheet.tables.keys())
    tables = tuple(worksheet.tables.values())
    if len(tables) != 1:
        raise ShippedPOValidationError(
            f"template worksheet must contain exactly one table, found {len(tables)}"
        )
    table = tables[0]
    table_headers = tuple(column.name for column in table.tableColumns)
    if table_headers != headers:
        raise ShippedPOValidationError("template table column contract mismatch")

    if row_count == 0:
        for table_name in table_names:
            del worksheet.tables[table_name]
        worksheet.auto_filter.ref = header_ref
        return

    table_ref = f"A1:{last_column}{row_count + 1}"
    table.ref = table_ref
    table.autoFilter = AutoFilter(ref=table_ref)
    table.tableStyleInfo.showRowStripes = False  # 底色只表示批次，不再逐行深浅相间。
    worksheet.auto_filter.ref = None


def _fit_wrapped_row(worksheet: object, row: int, base_height: float) -> None:
    """Grow wrapped text in template-height multiples; keep short rows unchanged."""
    required = base_height
    for cell in worksheet[row]:
        if not cell.alignment.wrap_text or not isinstance(cell.value, str) or cell.data_type == "f":
            continue
        font_size = float(cell.font.sz or 10)
        width = float(worksheet.column_dimensions[cell.column_letter].width or 13)
        capacity = max(1, (width - 1) * 11 / font_size)
        lines = sum(max(1, math.ceil(sum(
            2 if unicodedata.east_asian_width(char) in {"F", "W"} else 1
            for char in paragraph) / capacity)) for paragraph in cell.value.split("\n"))
        required = max(required, lines * font_size * 1.3 + 2)
    worksheet.row_dimensions[row].height = base_height * math.ceil(required / base_height)


# 每批一种浅底色、两种交替，与应付明细表同色；没有批次记录的旧行和导入的历史行不加底色。
BATCH_FILLS = tuple(PatternFill("solid", fgColor=color) for color in ("FFF2E6", "EEF7EA"))


def assign_batch_tones(state, prior_state, imported=()):
    """本批新增或内容有更新的行用新底色，其余沿用原来的；没有任何行变化时不换色。"""
    prior_state = prior_state or {}
    prior = prior_state.get("rows", {})
    changed = {key for key, entry in state["rows"].items() if key not in imported
               and (key not in prior or entry["system_snapshot"] != prior[key].get("system_snapshot"))}
    tone = prior_state.get("last_batch_tone")
    if changed:
        tone = 1 - tone if tone in (0, 1) else 0
    if tone is not None:
        state["last_batch_tone"] = tone
    for key, entry in state["rows"].items():
        value = tone if key in changed else prior.get(key, {}).get("batch_tone")
        if value in (0, 1):
            entry["batch_tone"] = value


def _render_table(
    template_path: Path,
    destination_path: Path,
    headers: tuple[str, ...],
    rows: Sequence[Mapping[str, object]],
    *,
    output_one: bool,
    state_rows: Mapping[str, object] | None = None,
) -> None:
    workbook = load_workbook(template_path, data_only=False, read_only=False, keep_links=False)
    try:
        if len(workbook.worksheets) != 1:
            raise ShippedPOValidationError(f"template {template_path.name!r} must have one worksheet")
        worksheet = workbook.worksheets[0]
        _validate_headers(worksheet, headers, template_path.name)
        style_source_row = 2 if worksheet.max_row >= 2 else 1
        row_styles = _row_style_snapshot(worksheet, style_source_row, len(headers))
        row_height = worksheet.row_dimensions[style_source_row].height
        if worksheet.max_row > 1:
            worksheet.delete_rows(2, worksheet.max_row - 1)
        for row_offset, values in enumerate(rows, start=2):
            _apply_row_style(worksheet, row_styles, row_offset)
            tone = state_rows.get(_row_key(values), {}).get("batch_tone") if state_rows else None
            if tone in (0, 1):
                for column_index in range(1, len(headers) + 1):
                    worksheet.cell(row=row_offset, column=column_index).fill = BATCH_FILLS[tone]
            if row_height is not None:
                worksheet.row_dimensions[row_offset].height = row_height
            for column_index, field_name in enumerate(headers, start=1):
                cell = worksheet.cell(row=row_offset, column=column_index)
                if output_one and field_name == "应付货款":
                    cell.value = _currency.formula(row_offset)
                else:
                    cell.value = _excel_value(field_name, values.get(field_name))
                if field_name in {"下单日期", "装柜时间", "应付到期日", "实际付款日期"}:
                    cell.number_format = "yyyy-mm-dd"
                elif field_name.endswith("RMB") or field_name in _currency.AMOUNT_FIELDS:
                    cell.number_format = "0.00"
                elif field_name in {"采购数量", "采购出货数量"}:
                    cell.number_format = "General"
            _fit_wrapped_row(worksheet, row_offset, float(row_height or worksheet.sheet_format.defaultRowHeight or 15))
        worksheet.freeze_panes = "A2"
        _configure_output_table(worksheet, headers, len(rows))
        destination_path.parent.mkdir(parents=True, exist_ok=True)
        workbook.save(destination_path)
    finally:
        workbook.close()


def _readback_table(
    path: Path,
    headers: tuple[str, ...],
    expected_rows: Sequence[Mapping[str, object]],
    *,
    output_one: bool,
) -> None:
    workbook = load_workbook(path, data_only=False, read_only=False, keep_links=False)
    try:
        if len(workbook.worksheets) != 1:
            raise ShippedPOValidationError(f"{path.name!r} must contain one worksheet")
        worksheet = workbook.worksheets[0]
        _validate_headers(worksheet, headers, path.name)
        actual_row_count = max(0, worksheet.max_row - 1)
        if actual_row_count != len(expected_rows):
            raise ShippedPOValidationError(
                f"{path.name!r} row count mismatch: {actual_row_count} != {len(expected_rows)}"
            )
        last_column = worksheet.cell(row=1, column=len(headers)).column_letter
        expected_print_area = (
            f"'{worksheet.title}'!$A$1:${last_column}${len(expected_rows) + 1}"
        )
        if (
            str(worksheet.print_area) != expected_print_area
            or worksheet.page_setup.orientation != "landscape"
            or worksheet.page_setup.fitToWidth != 1
            or worksheet.page_setup.fitToHeight != 0
            or str(worksheet.page_setup.paperSize)
            != ("8" if headers == OUTPUT_ONE_HEADERS else "9")
            or not worksheet.sheet_properties.pageSetUpPr.fitToPage
            or worksheet.print_title_rows != "$1:$1"
            or worksheet.page_margins.left != 0.25
            or worksheet.page_margins.right != 0.25
            or worksheet.page_margins.top != 0.4
            or worksheet.page_margins.bottom != 0.4
        ):
            raise ShippedPOValidationError(
                f"{path.name!r} print-layout contract mismatch"
            )
        if expected_rows:
            expected_ref = f"A1:{last_column}{len(expected_rows) + 1}"
            tables = tuple(worksheet.tables.values())
            if (
                len(tables) != 1
                or tables[0].ref != expected_ref
                or tables[0].autoFilter is None
                or tables[0].autoFilter.ref != expected_ref
                or worksheet.auto_filter.ref is not None
            ):
                raise ShippedPOValidationError(
                    f"{path.name!r} table/filter contract mismatch"
                )
        elif worksheet.tables or worksheet.auto_filter.ref != f"A1:{last_column}1":
            raise ShippedPOValidationError(
                f"{path.name!r} empty-table filter contract mismatch"
            )
        for row_offset, expected in enumerate(expected_rows, start=2):
            for column_index, field_name in enumerate(headers, start=1):
                actual = worksheet.cell(row=row_offset, column=column_index).value
                if output_one and field_name == "应付货款":
                    if actual != _currency.formula(row_offset):
                        raise ShippedPOValidationError(
                            f"{path.name!r}!{worksheet.cell(row=row_offset, column=column_index).coordinate} "
                            "does not contain the protected payable formula"
                        )
                    continue
                expected_value = _excel_value(field_name, expected.get(field_name))
                if isinstance(actual, datetime):
                    actual = actual.date()
                if actual != expected_value:
                    raise ShippedPOValidationError(
                        f"{path.name!r} readback mismatch at row {row_offset}, field {field_name!r}"
                    )
    finally:
        workbook.close()


def _render_and_verify(
    data: Mapping[str, object],
    output_one_path: Path,
    output_two_path: Path,
) -> None:
    package_directory = Path(__file__).resolve().parent
    template_directory = package_directory / "templates"
    output_one_rows = data["output_one_rows"]
    output_two_rows = data["output_two_rows"]
    state_rows = data["state"]["rows"]
    _render_table(
        template_directory / OUTPUT_ONE_FILENAME,
        output_one_path,
        OUTPUT_ONE_HEADERS,
        output_one_rows,
        output_one=True,
        state_rows=state_rows,
    )
    _render_table(
        template_directory / OUTPUT_TWO_FILENAME,
        output_two_path,
        OUTPUT_TWO_HEADERS,
        output_two_rows,
        output_one=False,
        state_rows=state_rows,
    )
    _readback_table(
        output_one_path, OUTPUT_ONE_HEADERS, output_one_rows, output_one=True
    )
    _readback_table(
        output_two_path, OUTPUT_TWO_HEADERS, output_two_rows, output_one=False
    )


def _sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        while chunk := stream.read(1024 * 1024):
            digest.update(chunk)
    return digest.hexdigest()


def _serialize_sources(
    source_workbooks: tuple[Path, ...],
    *,
    workspace: Path,
    converter: LegacyWorkbookConverter | None,
) -> tuple[tuple[AITextMaterial, ...], dict[str, str]]:
    materials: list[AITextMaterial] = []
    hashes: dict[str, str] = {}
    seen_names: set[str] = set()
    active_converter = converter
    for index, source in enumerate(source_workbooks, start=1):
        if not isinstance(source, Path) or source.suffix.lower() not in SUPPORTED_SOURCE_WORKBOOK_SUFFIXES:
            raise ShippedPOValidationError(
                f"source_workbooks[{index - 1}] must be an .xls or .xlsx Path"
            )
        if source.is_symlink() or not source.is_file():
            raise ShippedPOValidationError(
                f"source_workbooks[{index - 1}] must be an existing non-symlink file"
            )
        if source.name in seen_names:
            raise ShippedPOValidationError(f"source workbook name is duplicated: {source.name!r}")
        seen_names.add(source.name)
        before = _sha256_file(source)
        materialized = source
        if source.suffix.lower() == ".xls":
            validate_legacy_xls_signature(source)
            if active_converter is None:
                active_converter = LibreOfficeWorkbookConverter.discover()
            destination = workspace / f"legacy-{index:04d}"
            destination.mkdir()
            materialized = active_converter.convert(source, destination)
            material = serialize_workbook_to_text_material(
                materialized, source_name=source.name
            )
        else:
            material = serialize_workbook_to_text_material(source)
        after = _sha256_file(source)
        if before != after:
            raise ShippedPOValidationError(f"source workbook changed while reading: {source.name!r}")
        materials.append(material)
        hashes[source.name] = before
    return tuple(materials), hashes


def _load_state(path: Path) -> dict[str, object] | None:
    if not path.exists():
        return None
    try:
        value = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, UnicodeError, json.JSONDecodeError) as exc:
        raise ShippedPOValidationError("machine state is unreadable; historical baseline recovery is required") from exc
    if type(value) is not dict or value.get("schema_version") != STATE_SCHEMA_VERSION:
        raise ShippedPOValidationError("machine state is invalid; historical baseline recovery is required")
    _state_rows(value)
    return value


def _next_batch_id(now: datetime, backup_root: Path) -> tuple[str, Path]:
    prefix = now.strftime("%Y%m%d_%H%M%S")
    sequence = 1
    while True:
        batch_id = f"{prefix}_batch-{sequence:02d}"
        path = backup_root / batch_id
        if not path.exists():
            return batch_id, path
        sequence += 1


def _backup_assets(
    destination: Path,
    assets: Iterable[Path],
) -> None:
    destination.mkdir(parents=True, exist_ok=False)
    used_names: set[str] = set()
    for index, asset in enumerate(assets, start=1):
        if not asset.exists():
            continue
        if asset.is_symlink() or not asset.is_file():
            raise ShippedPOValidationError(f"backup asset is not a regular file: {asset}")
        name = asset.name
        if name in used_names:
            name = f"{index:02d}-{name}"
        used_names.add(name)
        shutil.copy2(asset, destination / name)


def _stage_for_target(source: Path, target: Path, transaction_id: str) -> Path:
    target.parent.mkdir(parents=True, exist_ok=True)
    staged = target.parent / f".{target.name}.{transaction_id}.tmp"
    if staged.exists() or staged.is_symlink():
        staged.unlink()
    shutil.copy2(source, staged)
    return staged


def _transactional_replace(
    replacements: Sequence[tuple[Path, Path]],
    *,
    replace: Callable[[Path, Path], None] = replace_file,
) -> None:
    transaction_id = hashlib.sha256(
        "|".join(str(target) for _, target in replacements).encode("utf-8")
    ).hexdigest()[:16]
    staged_pairs: list[tuple[Path, Path]] = []
    rollback_paths: dict[Path, Path | None] = {}
    replaced_targets: list[Path] = []
    try:
        for source, target in replacements:
            staged_pairs.append((_stage_for_target(source, target, transaction_id), target))
            if target.exists():
                rollback = target.parent / f".{target.name}.{transaction_id}.rollback"
                if rollback.exists() or rollback.is_symlink():
                    rollback.unlink()
                shutil.copy2(target, rollback)
                rollback_paths[target] = rollback
            else:
                rollback_paths[target] = None
        for staged, target in staged_pairs:
            replace(staged, target)
            replaced_targets.append(target)
    except Exception:
        for target in reversed(replaced_targets):
            rollback = rollback_paths[target]
            if rollback is None:
                try:
                    target.unlink(missing_ok=True)
                except OSError:
                    pass
            elif rollback.exists():
                try:
                    replace_file(rollback, target)
                except OSError:
                    shutil.copy2(rollback, target)
        raise
    finally:
        for staged, _ in staged_pairs:
            try:
                staged.unlink(missing_ok=True)
            except OSError:
                pass
        for rollback in rollback_paths.values():
            if rollback is not None:
                try:
                    rollback.unlink(missing_ok=True)
                except OSError:
                    pass


def _default_unresolved_action(
    item: Mapping[str, object],
    structured: Mapping[str, object],
) -> str:
    roles = {
        str(document["source_name"]): str(document["role"])
        for document in structured.get("documents", [])
        if isinstance(document, Mapping)
        and isinstance(document.get("source_name"), str)
        and isinstance(document.get("role"), str)
    }
    role = None
    try:
        identity = parse_canonical_source_row_token(str(item.get("source_ref", "")))
        role = roles.get(identity.source_name)
    except ValueError:
        pass
    reason = str(item.get("reason", ""))
    mentions_invoice = "发票" in reason or "invoice" in reason.casefold()
    if role == "logistics_record":
        return "请核对物流出货记录表中该行的发票号、工厂、装柜时间、销售或报关信息；不得从相邻行推断"
    if role == "customs_type_mapping":
        return "请核对报关公司抬头与类型对应表中该行的抬头、适用范围或类型"
    return "请根据上述原因补充或修正对应来源材料后重试"


_USER_ROLE_LABELS = {
    "shipping_document": "出货材料", "purchase_order": "采购订单", "logistics_record": "物流出货记录表",
    "historical_output_one": "历史报表", "customs_type_mapping": "报关公司抬头与类型对应表",
    "payment_rule": "付款条款对应表", "unrecognized": "暂未识别用途",
}


def _user_row_identity(value: object) -> str:
    text = str(value or "相关材料")
    if text.endswith("|<placeholder>"):
        return text.removesuffix("|<placeholder>") + "（采购订单待确认）"
    return text.replace("|", " / ")


def _user_issue_text(value: object) -> str:
    text = str(value or "请核对相关材料")
    fixed = {
        "match unresolved": "暂时不能确认对应的采购订单",
        "payment rule text is not deterministically calculable": "付款条款暂时无法用于计算到期日",
        "payment rule has no unique supported date semantics": "付款条款尚未明确唯一的日期计算依据，应付到期日留空",
        "review the payment-rule wording": "请在付款条款对应表中写明到期日的计算方法",
        "同一文档角色和业务身份出现多个语义版本；已分别保留并禁止静默合并":
            "同一编号有不同内容，已分开保留供核对；请核对下列原文件的编号和内容，改正后重新处理",
        "核对相关采购订单正文中的工厂 PO 号、销售订单归属和版本，修正后重新执行":
            "请核对相关采购单的单号和销售订单号，修改对应原文件并保留原文件名，再重新处理；如已保存过该批次，仅移走文件不会撤销累计资料",
    }
    if text in fixed:
        return fixed[text]
    text = _orders.readable(text)
    purchase_conflict = re.fullmatch(
        r"工厂采购订单 ([^\r\n]+) 在本批次存在多个不同语义版本，"
        r"(?:不能可靠确定归属|已阻止静默合并和业务行生成)", text,
    )
    if purchase_conflict:
        return f"采购单 {purchase_conflict[1]} 有多个内容不同的版本，相关采购信息暂未写入报表"
    prefixes = {"payment rule": "付款条款", "customs type": "报关公司类型", "logistics": "物流出货记录"}
    reasons = {
        "customer code unavailable": "缺少客户代码",
        "supplier unavailable": "缺少供应商名称",
        "no applicable mapping": "未找到适用记录",
        "conflicting mappings at the same priority": "有多条同样适用但内容不同的记录",
        "no customs mapping": "未找到对应记录",
        "conflicting customs mappings": "对应记录的内容互相冲突",
    }
    prefix, separator, reason = text.partition(": ")
    if separator and prefix in prefixes and reason in reasons:
        return prefixes[prefix] + "：" + reasons[reason]
    return text


def _user_source_location(value: object) -> str:
    try:
        identity = parse_canonical_source_row_token(str(value))
        return f"{identity.source_name} / {identity.worksheet_name} / 第 {identity.physical_row} 行"
    except ValueError:
        # Non-row business identifiers are still useful; diagnostic codes remain
        # in the machine report, not a requirement for the user to understand.
        return _user_row_identity(value)


def _user_report(
    batch_id: str,
    structured: Mapping[str, object],
    data: Mapping[str, object],
) -> str:
    summary = data["summary"]
    current_issues = list(data["unresolved"])
    early_issues = list(structured["unresolved"])
    for observation in early_issues:
        if observation in current_issues:
            current_issues.remove(observation)
    early_count = len(early_issues) + sum(len(doc["issues"]) for doc in structured["documents"])
    blocks_by_id = {block["block_id"]: block
                    for shipment in structured["shipments"] for block in shipment["blocks"]}
    def issue_location(value: object) -> str:
        block = blocks_by_id.get(str(value))
        if block is None:
            return _user_source_location(value)
        location = "、".join(_user_source_location(ref) for ref in block["source_refs"])
        return location + (f"（货号 {block['item_no']}）" if block.get("item_no") else "")

    lines = [
        "# 已出货采购订单管理表执行报告",
        "",
        "- 结果：" + ("已生成，请检查并确认保存。" if summary["status"] == "success" else "已生成，部分事项需要核对。"),
        f"- 识别文件：{summary['recognized_file_count']}",
        f"- 未识别文件：{summary['unrecognized_file_count']}",
        f"- 新增行：{summary['added_row_count']}",
        f"- 更新行：{summary['updated_row_count']}",
        f"- 待补资料记录：{summary['placeholder_row_count']}",
        f"- 恢复行：{summary['restored_row_count']}",
        f"- 未能填写的项目：{summary['blank_system_field_count']}",
        f"- 生成阶段待核事项：{len(current_issues)}",
        f"- 前期识别观察（待核）：{early_count}",
        "",
        "## 文档处理",
        "",
    ]
    for document in structured["documents"]:
        lines.append(
            f"- {document['source_name']}：{_USER_ROLE_LABELS.get(document['role'], '待核对材料')}"
        )
    for title, field in (("资料去向", "source_dispositions"), ("出货明细处理", "block_dispositions")):
        entries = data.get(field, [])
        if entries:
            lines.extend(("", "## " + title, ""))
            for entry in entries:
                identity = entry.get("source_name") or "、".join(entry.get("source_names", [])) or "相关出货明细"
                if field == "block_dispositions" and entry.get("block_id") in blocks_by_id:
                    block = blocks_by_id[entry["block_id"]]
                    identity = "、".join(_user_source_location(ref) for ref in block["source_refs"]) or identity
                    if block.get("item_no"):
                        identity += f"（货号 {block['item_no']}）"
                if entry["disposition"] == "not-used":
                    lines.append(f"- {identity}：{entry['reason']}")
                    continue
                keys = "、".join(_user_row_identity(key) for key in entry.get("row_keys", [])) or "暂无对应报表行"
                action = entry.get("suggested_action")
                lines.append(
                    f"- {identity}：" + ({'formed':'已写入报表','same-key-merged':'已合并到同一报表行','not-formed':'暂未写入报表','reference-only':'作为基础资料使用'}.get(entry['disposition'],'需要核对') if entry.get('role') != 'logistics_record' else '作为物流补充来源使用') + f"；{keys}；{_user_issue_text(entry['reason'])}"
                    + (f"；建议：{_user_issue_text(action)}" if action else "")
                )
    lines.extend(("", "## 需要复核的事项", ""))
    if current_issues:
        for item in current_issues:
            action = item.get("suggested_action") or _default_unresolved_action(
                item, structured
            )
            lines.append(
                f"- {issue_location(item['source_ref'])}：{_user_issue_text(item['reason'])}；建议：{_user_issue_text(action)}"
            )
    else:
        lines.append("- 无。")
    if early_count:
        lines.extend(("", "## 前期识别观察（待核）", "",
                      "以下记录产生于最终关联和计算之前。请结合上方资料去向及生成文件核对，不能据此直接认定仍缺资料；尚未自动判定这些观察已解决。", ""))
        for document in structured["documents"]:
            for observation in document["issues"]:
                lines.append(f"- {document['source_name']}：{_user_issue_text(observation)}")
        for observation in early_issues:
            action = observation.get("suggested_action") or _default_unresolved_action(observation, structured)
            lines.append(
                f"- {issue_location(observation['source_ref'])}：{_user_issue_text(observation['reason'])}"
                + (f"；当时建议（请结合最终结果核对）：{_user_issue_text(action)}" if action else "")
            )
    lines.extend(("", "请核对以上事项及生成文件，确认保存后才会更新正式结果。", ""))
    return "\n".join(lines)


def _machine_log(
    batch_id: str,
    now: datetime,
    source_hashes: Mapping[str, str],
    structured: Mapping[str, object],
    data: Mapping[str, object],
) -> dict[str, object]:
    return {
        "schema_version": MACHINE_LOG_SCHEMA_VERSION,
        "batch_id": batch_id,
        "timestamp": now.isoformat(),
        "terminal_state": "SUCCESS" if data["summary"]["status"] == "success" else "PARTIAL",
        "provider_calls": 0,
        "network_tokenization_calls": 0,
        "external_business_network_calls": 0,
        "api_key_reads": 0,
        "source_files": [
            {
                "source_name": document["source_name"],
                "role": document["role"],
                "content_sha256": source_hashes.get(str(document["source_name"])),
                "semantic_fingerprint": document["semantic_fingerprint"],
                "business_identity": document["business_identity"],
            }
            for document in structured["documents"]
        ],
        "summary": data["summary"],
        "events": data["events"],
        "unresolved": data["unresolved"],
    }


class ShippedPurchaseOrderManagementSpecificationPackage:
    """Loaded package and package-owned cumulative execution boundary."""

    def __init__(self, descriptor: SpecificationPackageDescriptor) -> None:
        self.descriptor = descriptor
        self._source_material_names: tuple[str, ...] | None = None
        self._pending_verification: tuple[
            tuple[tuple[str, str, Path], ...], dict[str, object]
        ] | None = None

    def build_ai_request(
        self, source_materials: tuple[AITextMaterial, ...]
    ) -> AITextRequest:
        materials = validate_ai_text_materials(source_materials)
        self._source_material_names = tuple(material.source_name for material in materials)
        prompt = Path(__file__).with_name("prompt.txt").read_text(encoding="utf-8").rstrip()
        from .compact_refs import encode
        materials, self._source_ref_aliases = encode(materials)
        sections = ["SOURCE MATERIALS BEGIN"]
        for index, material in enumerate(materials, start=1):
            encoded_name = json.dumps(material.source_name, ensure_ascii=False)
            slot = (getattr(self, "_runtime_input_slots", None) or {}).get(material.source_name)
            sections.extend(
                (
                    f"FILE BEGIN {index} {encoded_name}",
                    *((f"DECLARED_INPUT_SLOT: {slot}（用户放入的入口，仅作辅助；角色仍按内容判断）",) if slot else ()),
                    material.content,
                    f"FILE END {index} {encoded_name}",
                )
            )
        sections.append("SOURCE MATERIALS END")
        return AITextRequest(prompt + "\n\n" + "\n".join(sections),
                             images=tuple(image for material in materials for image in material.images),
                             reasoning_effort="low")

    def parse_ai_response(self, response: AITextResponse) -> dict[str, object]:
        if not isinstance(response, AITextResponse):
            raise TypeError("response must be an AITextResponse")
        return _normalize_response(
            _strict_json_loads(response.content),
            source_material_names=self._source_material_names,
        )

    def prepare_document_data(
        self,
        structured_result: dict[str, object],
        document_date: date,
        *,
        current_rows: Sequence[Mapping[str, object]] = (),
        prior_state: Mapping[str, object] | None = None,
        source_hashes: Mapping[str, str] | None = None,
        batch_id: str = "candidate",
    ) -> dict[str, object]:
        if type(document_date) is not date:
            raise ShippedPOValidationError("document_date must be a datetime.date")
        structured = _normalize_response(
            _plain_object(structured_result, "$"),
            source_material_names=self._source_material_names,
        )
        return _build_document_data(
            structured,
            current_rows=current_rows,
            prior_state=prior_state,
            source_hashes=source_hashes,
            batch_id=batch_id,
        )

    def create_candidate_documents(
        self,
        structured_result: dict[str, object],
        candidate_directory: Path,
        document_date: date,
    ) -> tuple[CandidateDocument, ...]:
        data = self.prepare_document_data(structured_result, document_date)
        output_one_path = candidate_directory / OUTPUT_ONE_FILENAME
        output_two_path = candidate_directory / OUTPUT_TWO_FILENAME
        _render_and_verify(data, output_one_path, output_two_path)
        documents = (
            CandidateDocument(
                role="shipped-po-management",
                filename=OUTPUT_ONE_FILENAME,
                path=output_one_path,
            ),
            CandidateDocument(
                role="shipped-po-profit-interface",
                filename=OUTPUT_TWO_FILENAME,
                path=output_two_path,
            ),
        )
        self._pending_verification = (
            tuple((item.role, item.filename, item.path.resolve()) for item in documents),
            data,
        )
        return documents

    def verify_candidate_documents(
        self,
        structured_result: dict[str, object],
        candidate_documents: tuple[CandidateDocument, ...],
        document_date: date,
    ) -> None:
        del structured_result, document_date
        pending = self._pending_verification
        self._pending_verification = None
        if pending is None:
            raise ShippedPOValidationError(
                "verification requires the immediately preceding candidate generation"
            )
        expected_identity, data = pending
        actual_identity = tuple(
            (item.role, item.filename, item.path.resolve()) for item in candidate_documents
        )
        if actual_identity != expected_identity:
            raise ShippedPOValidationError("candidate identity changed before verification")
        by_role = {item.role: item for item in candidate_documents}
        if set(by_role) != {
            "shipped-po-management",
            "shipped-po-profit-interface",
        }:
            raise ShippedPOValidationError("candidate roles do not match the package contract")
        _readback_table(
            by_role["shipped-po-management"].path,
            OUTPUT_ONE_HEADERS,
            data["output_one_rows"],
            output_one=True,
        )
        _readback_table(
            by_role["shipped-po-profit-interface"].path,
            OUTPUT_TWO_HEADERS,
            data["output_two_rows"],
            output_one=False,
        )

    def execute_cumulative_run(self, request: ShippedPORunRequest) -> ShippedPORunResult:
        if not isinstance(request, ShippedPORunRequest):
            raise TypeError("request must be a ShippedPORunRequest")
        if not request.source_workbooks:
            raise ShippedPORunError("request-validation", "source_workbooks must not be empty")
        if type(request.document_date) is not date:
            raise ShippedPORunError("request-validation", "document_date must be a datetime.date")
        for directory in (
            request.output_directory,
            request.state_directory,
            request.backup_directory,
            request.log_directory,
        ):
            if not isinstance(directory, Path):
                raise ShippedPORunError("request-validation", "all directories must be pathlib.Path values")
            directory.mkdir(parents=True, exist_ok=True)

        output_one_path = request.output_directory / OUTPUT_ONE_FILENAME
        output_two_path = request.output_directory / OUTPUT_TWO_FILENAME
        state_path = request.state_directory / "state.json"
        now = request.clock or datetime.now().astimezone()
        batch_id, backup_path = _next_batch_id(now, request.backup_directory)
        user_report_path = request.log_directory / "user_reports" / f"{batch_id}.md"
        machine_log_path = request.log_directory / "machine" / f"{batch_id}.json"

        try:
            prior_state = _load_state(state_path)
            current_rows = _read_output_one(output_one_path) if output_one_path.exists() else []
            if output_two_path.exists():
                _validate_existing_output_two(output_two_path)
        except Exception as exc:
            raise ShippedPORunError("structure-validation", str(exc)) from exc

        try:
            with tempfile.TemporaryDirectory(
                prefix=".shipped-po-run-", dir=request.state_directory
            ) as temporary_directory:
                workspace = Path(temporary_directory)
                materials, source_hashes = _serialize_sources(
                    request.source_workbooks,
                    workspace=workspace,
                    converter=request.legacy_workbook_converter,
                )
                structured = structure_business_input(self, request.ai_service, materials)
                if prior_state is None and current_rows and not structured["historical_rows"]:
                    raise ShippedPOValidationError(
                        "machine state is absent while a current output exists; provide a legal "
                        "historical output one to rebuild the baseline"
                    )
                data = self.prepare_document_data(
                    structured,
                    request.document_date,
                    current_rows=current_rows,
                    prior_state=prior_state,
                    source_hashes=source_hashes,
                    batch_id=batch_id,
                )

                candidate_output_one = workspace / OUTPUT_ONE_FILENAME
                candidate_output_two = workspace / OUTPUT_TWO_FILENAME
                _render_and_verify(data, candidate_output_one, candidate_output_two)

                state_candidate = workspace / "state.json"
                state_candidate.write_text(
                    json.dumps(data["state"], ensure_ascii=False, indent=2, sort_keys=True) + "\n",
                    encoding="utf-8",
                )
                report_candidate = workspace / "user_report.md"
                report_candidate.write_text(
                    _user_report(batch_id, structured, data), encoding="utf-8"
                )
                machine_candidate = workspace / "machine_log.json"
                machine_candidate.write_text(
                    json.dumps(
                        _machine_log(batch_id, now, source_hashes, structured, data),
                        ensure_ascii=False,
                        indent=2,
                        sort_keys=True,
                    )
                    + "\n",
                    encoding="utf-8",
                )

                try:
                    _backup_assets(
                        backup_path,
                        (
                            output_one_path,
                            output_two_path,
                            *request.base_information_workbooks,
                        ),
                    )
                except Exception as exc:
                    raise ShippedPORunError("backup", str(exc)) from exc

                try:
                    _transactional_replace(
                        (
                            (candidate_output_one, output_one_path),
                            (candidate_output_two, output_two_path),
                            (state_candidate, state_path),
                            (report_candidate, user_report_path),
                            (machine_candidate, machine_log_path),
                        )
                    )
                except Exception as exc:
                    raise ShippedPORunError("atomic-replacement", str(exc)) from exc

                return ShippedPORunResult(
                    batch_id=batch_id,
                    output_one_path=output_one_path.resolve(),
                    output_two_path=output_two_path.resolve(),
                    state_path=state_path.resolve(),
                    user_report_path=user_report_path.resolve(),
                    machine_log_path=machine_log_path.resolve(),
                    backup_path=backup_path.resolve(),
                    summary=data["summary"],
                )
        except ShippedPORunError:
            raise
        except Exception as exc:
            raise ShippedPORunError("business-processing", str(exc)) from exc
