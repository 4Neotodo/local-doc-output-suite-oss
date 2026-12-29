"""S2/S3 开票记录识别、程序选中行枚举与校验模块（C1、C3、C4、C5、C6、C9 记录侧）。

本模块严格基于 S1 ``facts.WorkbookFacts``（已裁剪至 A:K）执行：
1. S2（每工作簿 1 次调用）：识别有内容工作表、有效表块、表头行、各语义列及待处理栏；
   随后由程序按“去空白后恰为大写 Y”确定性枚举选中行并收集非大写标记，并以 C5 校验
   是否有落在已识别待处理栏之外的大写 Y 格（最多重问 2 次）。
2. S3（每个含 Y 行的工作表 1 次调用）：按策略前后上下文窗口传给模型解释选中记录的合同号
   及来源（self/merged/continuation）、单号、工厂、品名、数量拆解、金额及作用范围、
   辅助报关日期，以及其余非空 A:K 格覆盖说明；程序执行 C1/C3/C4/C6/C9 校验与定向重问。
"""
from __future__ import annotations

import json
import re
import time
from dataclasses import dataclass, field, replace
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Mapping, Sequence

from openpyxl.utils.cell import column_index_from_string, coordinate_from_string, get_column_letter

from local_doc_output.ai_structuring import (
    AITextRequest,
    AITextResponse,
    AITextService,
    StructuredResultError,
    structure_business_input,
)
from local_doc_output.extraction import completeness, evaluation, evidence, reask, replay
from local_doc_output.phase_b.errors import request_diagnostic_context
from local_doc_output.source_materials import AITextMaterial
from local_doc_output.spec_packages import SpecificationPackageDescriptor

from .candidate import make_evidence, make_field_value, plain_place
from .facts import INVOICE_MAX_COLUMN, BatchFacts, CellFact, WorkbookFacts, WorksheetFacts, load_policy, serialize_workbook_facts_to_model_text

PROMPT_PATH = Path(__file__).with_name("prompt_ledger.txt")

_SEMANTIC_COLUMNS = frozenset(
    {
        "seq",
        "contract_no",
        "order_no",
        "factory",
        "product_name",
        "quantity",
        "amount",
        "pending",
        "customs_usd_amount",
        "customs_date",
        "salesperson",
    }
)
_CONTRACT_MODES = frozenset({"self", "merged", "continuation", "missing", "conflict"})
_AMOUNT_SCOPES = frozenset({"single", "shared", "missing"})
_COORD_RE = re.compile(r"^\$?([A-Z]{1,3})\$?([1-9][0-9]*)$")
_RANGE_RE = re.compile(r"^\$?([A-Z]{1,3})\$?([1-9][0-9]*):\$?([A-Z]{1,3})\$?([1-9][0-9]*)$")
_STATE_TO_EVAL = {
    "通过": "passed",
    "待复核": "review",
    "缺失": "missing",
    "冲突": "conflict",
}
_HANDFILL_ACTION = (
    "也可直接在生成文件手填：在购销合同补填明细金额、缺少的单价、合计和大写。送货单明细金额随合同更新，只需另填送货单合计。"
)


# ---------------------------------------------------------------------------
# 数据结构
# ---------------------------------------------------------------------------


@dataclass(frozen=True, slots=True)
class ColumnBinding:
    """S2 识别出的单列语义映射及其表头格证据。"""

    field_key: str
    column: str
    header_cell: str | None
    header_text: str

    def to_dict(self) -> dict[str, Any]:
        return {
            "field_key": self.field_key,
            "column": self.column,
            "header_cell": self.header_cell,
            "header_text": self.header_text,
        }


@dataclass(frozen=True, slots=True)
class TableBlockLayout:
    """工作表内的单个开票记录表块。"""

    block_id: str
    header_row: int | None
    data_start_row: int
    data_end_row: int
    columns: Mapping[str, ColumnBinding]

    def column_of(self, field_key: str) -> str | None:
        binding = self.columns.get(field_key)
        return binding.column if binding is not None else None

    def to_dict(self) -> dict[str, Any]:
        return {
            "block_id": self.block_id,
            "header_row": self.header_row,
            "data_start_row": self.data_start_row,
            "data_end_row": self.data_end_row,
            "columns": {k: v.to_dict() for k, v in self.columns.items()},
        }


@dataclass(frozen=True, slots=True)
class SheetStructure:
    """单个工作表的 S2 结构识别结论。"""

    source_name: str
    sheet: str
    has_invoice_table: bool
    blocks: tuple[TableBlockLayout, ...]
    ignore_reason: str | None = None

    def to_dict(self) -> dict[str, Any]:
        return {
            "source_name": self.source_name,
            "sheet": self.sheet,
            "has_invoice_table": self.has_invoice_table,
            "blocks": [b.to_dict() for b in self.blocks],
            "ignore_reason": self.ignore_reason,
        }


@dataclass(frozen=True, slots=True)
class SelectedRowLocation:
    """程序在已识别待处理栏中确定性枚举出的 Y 选中行。"""

    source_name: str
    sheet: str
    row: int
    cell: str
    block_id: str
    pending_column: str
    contract_no_hint: str | None = None

    def to_candidate_dict(self) -> dict[str, Any]:
        return {
            "source_name": self.source_name,
            "sheet": self.sheet,
            "row": self.row,
            "cell": self.cell,
            "contract_no_hint": self.contract_no_hint,
        }


@dataclass(frozen=True, slots=True)
class NonUppercaseMarker:
    """待处理栏中非空、非 N、非大写 Y 的错写标记（P7 一般提示）。"""

    source_name: str
    sheet: str
    row: int
    cell: str
    raw_value: str

    def to_candidate_dict(self) -> dict[str, Any]:
        return {
            "source_name": self.source_name,
            "sheet": self.sheet,
            "row": self.row,
            "cell": self.cell,
            "raw_value": self.raw_value,
        }


@dataclass(frozen=True, slots=True)
class QuantitySubItem:
    """数量单元格拆解后的单条商品数量项。"""

    item_index: int
    product_name: str | None
    quantity_text: str | None
    unit: str | None
    evidence: tuple[dict[str, str], ...]
    state: str
    notes: tuple[str, ...] = ()

    @property
    def quantity_decimal(self) -> Decimal | None:
        if self.quantity_text is None:
            return None
        try:
            return Decimal(self.quantity_text)
        except InvalidOperation:
            return None

    def to_dict(self) -> dict[str, Any]:
        return {
            "item_index": self.item_index,
            "product_name": self.product_name,
            "quantity_text": self.quantity_text,
            "unit": self.unit,
            "evidence": [dict(e) for e in self.evidence],
            "state": self.state,
            "notes": list(self.notes),
        }


@dataclass(frozen=True, slots=True)
class SharedAmountDeclaration:
    """单条选中行对共享金额格的一次声明（用于 S6 校验同锚格全部声明覆盖行一致）。"""

    declared_row: int
    anchor_cell: str
    scope_range: str
    scope_rows: tuple[int, ...]
    block_id: str | None = None

    def to_dict(self) -> dict[str, Any]:
        return {
            "declared_row": self.declared_row,
            "anchor_cell": self.anchor_cell,
            "scope_range": self.scope_range,
            "scope_rows": list(self.scope_rows),
            "block_id": self.block_id,
        }


@dataclass(frozen=True, slots=True)
class SharedAmountWeightRow:
    """共享金额覆盖范围内单行的报关金额比例依据（含未选中行，原件中立事实）。"""

    row: int
    cell: str | None
    raw_text: str | None
    display_text: str | None = None
    value_source: str | None = None
    missing_reason: str | None = None
    merged_range: str | None = None
    is_selected: bool = False
    readback: str = "已核对"

    def to_dict(self) -> dict[str, Any]:
        return {
            "row": self.row,
            "cell": self.cell,
            "raw_text": self.raw_text,
            "display_text": self.display_text,
            "value_source": self.value_source,
            "missing_reason": self.missing_reason,
            "merged_range": self.merged_range,
            "is_selected": self.is_selected,
            "readback": self.readback,
        }


@dataclass(frozen=True, slots=True)
class SharedAmountGroup:
    """多行共享或复合未拆分的组级金额事实（程序保证只计一次、部分选中不归入）。"""

    shared_id: str
    source_name: str
    sheet: str
    anchor_cell: str
    scope_range: str
    scope_rows: tuple[int, ...]
    selected_rows: tuple[int, ...]
    is_fully_selected: bool
    raw_value_text: str | None
    value_source: str
    missing_reason: str | None
    formula_text: str | None
    recalculated_tool_version: str | None
    recalculated_derived_sha256: str | None
    state: str
    evidence: tuple[dict[str, str], ...]
    notes: tuple[str, ...] = ()
    block_id: str | None = None
    block_data_start_row: int | None = None
    block_data_end_row: int | None = None
    scope_in_same_block: bool | None = None
    amount_column: str | None = None
    anchor_column: str | None = None
    amount_in_amount_column: bool | None = None
    weight_column: str | None = None
    weight_header_cell: str | None = None
    weight_header_text: str | None = None
    weight_rows: tuple[SharedAmountWeightRow, ...] = ()
    weight_unavailable_reason: str | None = None
    declarations: tuple[SharedAmountDeclaration, ...] = ()
    is_compound: bool = False

    @property
    def applicable_amount_decimal(self) -> Decimal | None:
        if not self.is_fully_selected or self.raw_value_text is None:
            return None
        try:
            return Decimal(self.raw_value_text)
        except InvalidOperation:
            return None

    def to_dict(self) -> dict[str, Any]:
        return {
            "shared_id": self.shared_id,
            "source_name": self.source_name,
            "sheet": self.sheet,
            "anchor_cell": self.anchor_cell,
            "scope_range": self.scope_range,
            "scope_rows": list(self.scope_rows),
            "selected_rows": list(self.selected_rows),
            "is_fully_selected": self.is_fully_selected,
            "raw_value_text": self.raw_value_text,
            "value_source": self.value_source,
            "missing_reason": self.missing_reason,
            "formula_text": self.formula_text,
            "recalculated_tool_version": self.recalculated_tool_version,
            "recalculated_derived_sha256": self.recalculated_derived_sha256,
            "state": self.state,
            "evidence": [dict(e) for e in self.evidence],
            "notes": list(self.notes),
            "block_id": self.block_id,
            "block_data_start_row": self.block_data_start_row,
            "block_data_end_row": self.block_data_end_row,
            "scope_in_same_block": self.scope_in_same_block,
            "amount_column": self.amount_column,
            "anchor_column": self.anchor_column,
            "amount_in_amount_column": self.amount_in_amount_column,
            "weight_column": self.weight_column,
            "weight_header_cell": self.weight_header_cell,
            "weight_header_text": self.weight_header_text,
            "weight_rows": [w.to_dict() for w in self.weight_rows],
            "weight_unavailable_reason": self.weight_unavailable_reason,
            "declarations": [d.to_dict() for d in self.declarations],
            "is_compound": self.is_compound,
        }


@dataclass(frozen=True, slots=True)
class LedgerRecord:
    """单条已选开票记录的结构化解释与核对结果。"""

    source_name: str
    sheet: str
    row: int
    pending_cell: str
    block_id: str
    contract_no: dict[str, Any]
    contract_source_mode: str
    contract_anchor_cell: str | None
    contract_inheritance_reason: str | None
    order_no: dict[str, Any] | None
    factory: dict[str, Any]
    product_name: dict[str, Any]
    quantity_items: tuple[QuantitySubItem, ...]
    quantity_raw: dict[str, Any]
    amount: dict[str, Any]
    amount_scope: str  # single | shared | compound_unallocated | missing
    amount_scope_range: str | None
    amount_shared_id: str | None
    amount_raw_lexeme: str | None
    amount_value_source: str | None
    amount_missing_reason: str | None
    amount_formula_text: str | None
    amount_recalculated_tool_version: str | None
    amount_recalculated_derived_sha256: str | None
    customs_date: dict[str, Any] | None
    customs_usd_amount: dict[str, Any] | None
    notes: tuple[str, ...] = ()

    def to_dict(self) -> dict[str, Any]:
        return {
            "source_name": self.source_name,
            "sheet": self.sheet,
            "row": self.row,
            "pending_cell": self.pending_cell,
            "block_id": self.block_id,
            "contract_no": self.contract_no,
            "contract_source_mode": self.contract_source_mode,
            "contract_anchor_cell": self.contract_anchor_cell,
            "contract_inheritance_reason": self.contract_inheritance_reason,
            "order_no": self.order_no,
            "factory": self.factory,
            "product_name": self.product_name,
            "quantity_items": [item.to_dict() for item in self.quantity_items],
            "quantity_raw": self.quantity_raw,
            "amount": self.amount,
            "amount_scope": self.amount_scope,
            "amount_scope_range": self.amount_scope_range,
            "amount_shared_id": self.amount_shared_id,
            "amount_raw_lexeme": self.amount_raw_lexeme,
            "amount_value_source": self.amount_value_source,
            "amount_missing_reason": self.amount_missing_reason,
            "amount_formula_text": self.amount_formula_text,
            "amount_recalculated_tool_version": self.amount_recalculated_tool_version,
            "amount_recalculated_derived_sha256": self.amount_recalculated_derived_sha256,
            "customs_date": self.customs_date,
            "customs_usd_amount": self.customs_usd_amount,
            "notes": list(self.notes),
        }


@dataclass(frozen=True, slots=True)
class UnassignedLedgerRow:
    """S3 经重问后仍未覆盖的选中行。"""

    source_name: str
    sheet: str
    row: int
    cell: str
    contract_no: str | None
    factory: str | None
    product_name: str | None
    reason: str

    def to_candidate_dict(self) -> dict[str, Any]:
        return {
            "source_name": self.source_name,
            "sheet": self.sheet,
            "row": self.row,
            "cell": self.cell,
            "contract_no": self.contract_no,
            "factory": self.factory,
            "product_name": self.product_name,
            "reason": self.reason,
        }


@dataclass(frozen=True, slots=True)
class LedgerBatchResult:
    """S2+S3 批次级开票记录识别汇总。"""

    workbook_structures: tuple[SheetStructure, ...]
    selected_rows: tuple[SelectedRowLocation, ...]
    non_uppercase_y_markers: tuple[NonUppercaseMarker, ...]
    records: tuple[LedgerRecord, ...]
    shared_amounts: tuple[SharedAmountGroup, ...]
    unassigned: tuple[UnassignedLedgerRow, ...]
    notices: tuple[dict[str, Any], ...]
    blocked: bool
    block_reason: str | None
    stage_seconds: Mapping[str, float]
    provider_calls: Mapping[str, int]
    diagnostics: Mapping[str, Any]

    def unique_selected_amount_total(self) -> Decimal:
        """计算本批已选记录的已知唯一总额（单行金额＋完整选中的共享金额，不重复计、部分选中不计）。"""
        total = Decimal("0")
        for rec in self.records:
            if rec.amount_scope == "single" and rec.amount.get("value") is not None:
                try:
                    total += Decimal(str(rec.amount["value"]))
                except InvalidOperation:
                    pass
        for grp in self.shared_amounts:
            val = grp.applicable_amount_decimal
            if val is not None:
                total += val
        return total

    def to_dict(self) -> dict[str, Any]:
        return {
            "workbook_structures": [s.to_dict() for s in self.workbook_structures],
            "selected_rows": [r.to_candidate_dict() for r in self.selected_rows],
            "non_uppercase_y_markers": [m.to_candidate_dict() for m in self.non_uppercase_y_markers],
            "records": [r.to_dict() for r in self.records],
            "shared_amounts": [g.to_dict() for g in self.shared_amounts],
            "unassigned": [u.to_candidate_dict() for u in self.unassigned],
            "notices": [dict(n) for n in self.notices],
            "blocked": self.blocked,
            "block_reason": self.block_reason,
            "stage_seconds": dict(self.stage_seconds),
            "provider_calls": dict(self.provider_calls),
            "diagnostics": dict(self.diagnostics),
        }


# ---------------------------------------------------------------------------
# 提示词加载与 A3 调用封装
# ---------------------------------------------------------------------------


def load_ledger_prompts(prompt_path: Path | None = None) -> tuple[str, str, str]:
    """读取 prompt_ledger.txt 中的共享说明、S2 提示与 S3 提示。"""
    raw = (prompt_path or PROMPT_PATH).read_text(encoding="utf-8")
    sections: dict[str, list[str]] = {}
    current: str | None = None
    for line in raw.splitlines():
        stripped = line.strip()
        if stripped.startswith("===") and stripped.endswith("==="):
            current = stripped.strip("=").strip()
            sections[current] = []
        elif current is not None:
            sections[current].append(line)
    shared = "\n".join(sections.get("SHARED_CONTEXT", [])).strip()
    s2 = "\n".join(sections.get("S2_PROMPT", [])).strip()
    s3 = "\n".join(sections.get("S3_PROMPT", [])).strip()
    if not shared or not s2 or not s3:
        raise ValueError("prompt_ledger.txt must contain SHARED_CONTEXT, S2_PROMPT and S3_PROMPT sections")
    return shared, s2, s3


def _default_descriptor() -> SpecificationPackageDescriptor:
    return SpecificationPackageDescriptor(
        contract_version=1,
        package_id="factory_invoice_contract_delivery",
        package_version="0.2.0",
        display_name="购销合同和送货单（工厂开票）",
        required_kernel_capabilities=("ai.text.generate",),
        provided_business_capabilities=("factory-invoice.contract-and-delivery",),
    )


def _normalize_reasoning_effort(value: str | None) -> str | None:
    if value in ("low", "high", "max"):
        return value
    return None


def _normalize_thinking_policy(value: str | None) -> str | None:
    if value == "disabled":
        return "disabled"
    return None


def _parse_json_object(content: str) -> dict[str, Any]:
    text = content.strip()
    if text.startswith("```"):
        text = re.sub(r"^```[a-zA-Z0-9_-]*\s*", "", text)
        text = re.sub(r"\s*```$", "", text).strip()
    start = text.find("{")
    if start < 0:
        raise ValueError("模型返回未包含顶层 JSON 对象")
    parsed, _ = json.JSONDecoder(parse_float=str).raw_decode(text[start:])
    if not isinstance(parsed, dict):
        raise ValueError("模型返回顶层必须为 JSON 对象")
    return parsed


class _AIStepPackage:
    """适配 kernel structure_business_input 的单次模型调用包装器。"""

    def __init__(
        self,
        descriptor: SpecificationPackageDescriptor,
        *,
        prompt_text: str,
        stage_cfg: Mapping[str, Any],
        call_mode: reask.CallMode | None,
    ) -> None:
        self.descriptor = descriptor
        self.prompt_text = prompt_text
        self.stage_cfg = stage_cfg
        self.call_mode = call_mode

    def build_ai_request(self, source_materials: tuple[AITextMaterial, ...]) -> AITextRequest:
        effort = _normalize_reasoning_effort(self.stage_cfg.get("reasoning_effort"))
        thinking = _normalize_thinking_policy(self.stage_cfg.get("thinking_policy"))
        timeout = self.stage_cfg.get("timeout_seconds")
        deadline: float | None = None
        if self.call_mode is not None:
            effort, thinking = self.call_mode.apply(effort, thinking)
            if self.call_mode.wait_seconds is not None:
                timeout = self.call_mode.wait_seconds
            deadline = self.call_mode.deadline_monotonic
        attempt_timeout = float(timeout) if isinstance(timeout, (int, float)) and timeout > 0 else None
        payload = self.prompt_text + "\n\n" + "\n\n".join(m.content for m in source_materials)
        return AITextRequest(
            prompt=payload,
            reasoning_effort=effort,
            thinking_policy=thinking,
            attempt_timeout_seconds=attempt_timeout,
            deadline_monotonic=deadline,
        )

    def parse_ai_response(self, response: AITextResponse) -> dict[str, Any]:
        return _parse_json_object(response.content)


def _invoke_model_step(
    ai_service: AITextService,
    descriptor: SpecificationPackageDescriptor,
    *,
    source_name: str,
    stage_label: str,
    group_id: str,
    prompt_text: str,
    material_text: str,
    stage_cfg: Mapping[str, Any],
    call_mode: reask.CallMode | None,
) -> dict[str, Any]:
    pkg = _AIStepPackage(descriptor, prompt_text=prompt_text, stage_cfg=stage_cfg, call_mode=call_mode)
    material = AITextMaterial(source_name=source_name, content=material_text)
    with request_diagnostic_context(source_names=(source_name,), stage=stage_label, group_id=group_id):
        return structure_business_input(pkg, ai_service, (material,))


# ---------------------------------------------------------------------------
# 坐标与原件事实辅助
# ---------------------------------------------------------------------------


def _parse_coord(coord: object) -> tuple[str, int] | None:
    if not isinstance(coord, str):
        return None
    m = _COORD_RE.fullmatch(coord.strip().upper())
    if not m:
        return None
    return m.group(1), int(m.group(2))


def _canonical_coord(coord: object) -> str | None:
    parsed = _parse_coord(coord)
    return f"{parsed[0]}{parsed[1]}" if parsed else None


def _parse_range_rows(scope_range: object) -> tuple[str, int, int] | None:
    if not isinstance(scope_range, str):
        return None
    text = scope_range.strip().upper()
    m = _RANGE_RE.fullmatch(text)
    if m:
        col1, r1, col2, r2 = m.group(1), int(m.group(2)), m.group(3), int(m.group(4))
        if col1 != col2:
            return None
        return col1, min(r1, r2), max(r1, r2)
    single = _parse_coord(text)
    if single:
        return single[0], single[1], single[1]
    return None


def _parse_decimal(value: object) -> Decimal | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, Decimal):
        return value if value.is_finite() else None
    if isinstance(value, int):
        return Decimal(value)
    if isinstance(value, float):
        return Decimal(str(value)) if Decimal(str(value)).is_finite() else None
    if isinstance(value, str):
        cleaned = value.strip().replace(",", "")
        if not cleaned:
            return None
        try:
            d = Decimal(cleaned)
            return d if d.is_finite() else None
        except InvalidOperation:
            return None
    return None


def _format_decimal_str(value: Decimal) -> str:
    if value == value.to_integral_value():
        return str(int(value))
    text = format(value, "f").rstrip("0").rstrip(".")
    return text or "0"


def _cell_raw_number_text(cell: CellFact) -> str | None:
    if cell.value_source == "缺失" or cell.effective_value is None:
        return None
    if cell.raw_lexeme is not None:
        return cell.raw_lexeme
    if isinstance(cell.effective_value, Decimal):
        return _format_decimal_str(cell.effective_value)
    if isinstance(cell.effective_value, (int, float)) and not isinstance(cell.effective_value, bool):
        return str(cell.effective_value)
    return str(cell.effective_value).strip() or None


def _cell_matches_claimed_text(cell: CellFact, claimed: str) -> bool:
    """C1 回读比较：支持日期 ISO、数字字面量/容差、文本 NFKC 去空白包含。"""
    wanted = evidence.normalize_text(claimed)
    if not wanted:
        return False
    candidates: list[str] = []
    if cell.raw_lexeme is not None:
        candidates.append(cell.raw_lexeme)
    if cell.display_text:
        candidates.append(cell.display_text)
    if isinstance(cell.effective_value, (datetime, date)):
        iso_date = cell.effective_value.date().isoformat() if isinstance(cell.effective_value, datetime) else cell.effective_value.isoformat()
        candidates.extend([iso_date, iso_date.replace("-", "/"), iso_date.replace("-", "")])
    if cell.formula_text:
        candidates.append(cell.formula_text)

    for text in candidates:
        if wanted in evidence.normalize_text(text):
            return True

    # 数值格兼容小数尾数/四舍五入差异（如 37652.64 vs 37652.639999999999）
    claimed_num = _parse_decimal(claimed)
    actual_num = _parse_decimal(cell.raw_lexeme) or _parse_decimal(cell.effective_value)
    if claimed_num is not None and actual_num is not None:
        if abs(claimed_num - actual_num) <= Decimal("0.01"):
            return True
    return False


def _vertical_merge_span(ws: WorksheetFacts, coord: str) -> tuple[str, int, int] | None:
    """若坐标位于纵向跨行合并区内，返回 (锚格坐标, 起始行, 结束行)。"""
    parsed = _parse_coord(coord)
    if parsed is None:
        return None
    col_letter, row = parsed
    col_idx = column_index_from_string(col_letter)
    for r_str in ws.merged_ranges:
        m = _RANGE_RE.fullmatch(r_str.upper())
        if not m:
            continue
        c1 = column_index_from_string(m.group(1))
        r1 = int(m.group(2))
        c2 = column_index_from_string(m.group(3))
        r2 = int(m.group(4))
        if c1 <= col_idx <= c2 and r1 <= row <= r2 and r2 > r1:
            return f"{m.group(1)}{r1}", r1, r2
    return None


def _build_notice(
    *,
    level: str,
    category: str,
    kind: str,
    title: str,
    message: str,
    effect: str,
    action: str,
    sources: Sequence[Mapping[str, Any]],
    affected_files: Sequence[str] = (),
    group_key: str | None = None,
) -> dict[str, Any]:
    return {
        "level": level,
        "category": category,
        "kind": kind,
        "title": title[:20],
        "message": message[:240],
        "effect": effect,
        "action": action,
        "sources": [dict(s) for s in sources],
        "affected_files": list(affected_files),
        "group_key": group_key,
    }


# ---------------------------------------------------------------------------
# S2: 工作簿结构识别 + C5 + Y 确定性枚举
# ---------------------------------------------------------------------------


def _build_s2_prompt(shared_prompt: str, s2_prompt: str, findings: Sequence[reask.Finding] = ()) -> str:
    parts = [shared_prompt, s2_prompt]
    if findings:
        lines = "\n".join(f"- [{f.code}] {f.message}" for f in findings)
        parts.append(
            "【定向重问：请仅修正下列结构或待处理栏识别问题，其余已准确工作表保持不变】\n" + lines
        )
    return "\n\n".join(parts)


def _parse_and_validate_s2(
    wb_facts: WorkbookFacts,
    payload: Mapping[str, Any],
) -> tuple[dict[str, SheetStructure], list[reask.Finding]]:
    findings: list[reask.Finding] = []
    max_col = wb_facts.max_column or INVOICE_MAX_COLUMN

    if not isinstance(payload, Mapping) or not isinstance(payload.get("sheets"), list):
        findings.append(
            reask.Finding("$.sheets", "S2_INVALID_SCHEMA", "顶层必须包含 sheets 数组", ("$.sheets",))
        )
        return {}, findings

    ws_map = {ws.worksheet_name: ws for ws in wb_facts.worksheets}
    parsed_sheets: dict[str, SheetStructure] = {}
    seen_names: set[str] = set()

    for idx, raw_sheet in enumerate(payload["sheets"]):
        if not isinstance(raw_sheet, Mapping):
            findings.append(
                reask.Finding(f"$.sheets[{idx}]", "S2_SHEET_NOT_OBJECT", "sheets 元素必须为 JSON 对象", (f"$.sheets[{idx}]",))
            )
            continue
        sname = raw_sheet.get("sheet")
        if not isinstance(sname, str) or sname not in ws_map:
            findings.append(
                reask.Finding(
                    f"$.sheets[{idx}].sheet",
                    "S2_UNKNOWN_SHEET",
                    f"工作表名 {sname!r} 不存在于工作簿 {wb_facts.source_name}",
                    (f"$.sheets[{idx}]",),
                )
            )
            continue
        if sname in seen_names:
            findings.append(
                reask.Finding(f"$.sheets[{idx}].sheet", "S2_DUPLICATE_SHEET", f"工作表「{sname}」重复返回", (f"$.sheets[{idx}]",))
            )
            continue
        seen_names.add(sname)

        ws = ws_map[sname]
        has_table = bool(raw_sheet.get("has_invoice_table"))
        ignore_reason = raw_sheet.get("ignore_reason")
        raw_blocks = raw_sheet.get("blocks") or []
        if not has_table:
            parsed_sheets[sname] = SheetStructure(
                source_name=wb_facts.source_name,
                sheet=sname,
                has_invoice_table=False,
                blocks=(),
                ignore_reason=str(ignore_reason) if ignore_reason else None,
            )
            continue

        if not isinstance(raw_blocks, list) or not raw_blocks:
            findings.append(
                reask.Finding(
                    f"$.sheets[{sname}].blocks",
                    "S2_BLOCKS_EMPTY",
                    f"工作表「{sname}」声明有开票表但 blocks 为空",
                    (f"$.sheets[{sname}]",),
                )
            )
            continue

        blocks: list[TableBlockLayout] = []
        for b_idx, raw_block in enumerate(raw_blocks):
            if not isinstance(raw_block, Mapping):
                findings.append(
                    reask.Finding(
                        f"$.sheets[{sname}].blocks[{b_idx}]",
                        "S2_BLOCK_INVALID",
                        f"工作表「{sname}」表块对象格式无效",
                        (f"$.sheets[{sname}]",),
                    )
                )
                continue
            block_id = str(raw_block.get("block_id") or f"B{b_idx + 1}")
            header_row = raw_block.get("header_row")
            if header_row is not None and (type(header_row) is not int or header_row < 1):
                findings.append(
                    reask.Finding(
                        f"$.sheets[{sname}].blocks[{b_idx}].header_row",
                        "S2_HEADER_ROW_INVALID",
                        f"工作表「{sname}」表块 {block_id} 的 header_row 必须为正整数或 null",
                        (f"$.sheets[{sname}]",),
                    )
                )
                continue
            start_row = raw_block.get("data_start_row")
            end_row = raw_block.get("data_end_row")
            if type(start_row) is not int or type(end_row) is not int or start_row < 1 or end_row < start_row:
                findings.append(
                    reask.Finding(
                        f"$.sheets[{sname}].blocks[{b_idx}]",
                        "S2_ROW_RANGE_INVALID",
                        f"工作表「{sname}」表块 {block_id} 的 data_start_row/data_end_row 无效",
                        (f"$.sheets[{sname}]",),
                    )
                )
                continue

            raw_cols = raw_block.get("columns")
            if not isinstance(raw_cols, Mapping):
                findings.append(
                    reask.Finding(
                        f"$.sheets[{sname}].blocks[{b_idx}].columns",
                        "S2_COLUMNS_INVALID",
                        f"工作表「{sname}」表块 {block_id} 缺少 columns 映射",
                        (f"$.sheets[{sname}]",),
                    )
                )
                continue

            bindings: dict[str, ColumnBinding] = {}
            for key, spec in raw_cols.items():
                if key not in _SEMANTIC_COLUMNS or spec is None:
                    continue
                if not isinstance(spec, Mapping):
                    findings.append(
                        reask.Finding(
                            f"$.sheets[{sname}].blocks[{b_idx}].columns.{key}",
                            "S2_COLUMN_SPEC_INVALID",
                            f"工作表「{sname}」字段 {key} 列定义必须为对象或 null",
                            (f"$.sheets[{sname}]",),
                        )
                    )
                    continue
                col_str = str(spec.get("column") or "").strip().upper()
                try:
                    col_idx = column_index_from_string(col_str)
                except ValueError:
                    col_idx = 0
                if not (1 <= col_idx <= max_col):
                    findings.append(
                        reask.Finding(
                            f"$.sheets[{sname}].blocks[{b_idx}].columns.{key}",
                            "S2_COLUMN_OUT_OF_BOUNDS",
                            f"工作表「{sname}」字段 {key} 列号 {col_str!r} 超出有效范围 A:{get_column_letter(max_col)}",
                            (f"$.sheets[{sname}]",),
                        )
                    )
                    continue

                header_cell = _canonical_coord(spec.get("header_cell"))
                if header_cell is None and header_row is not None:
                    header_cell = f"{col_str}{header_row}"
                header_text = str(spec.get("header_text") or "").strip()
                if header_cell is not None:
                    cell_fact = wb_facts.read_cell(sname, header_cell)
                    if cell_fact is None or not cell_fact.display_text.strip():
                        findings.append(
                            reask.Finding(
                                f"$.sheets[{sname}].blocks[{b_idx}].columns.{key}",
                                "C1_HEADER_CELL_EMPTY",
                                f"工作表「{sname}」{key} 声明的表头格 {header_cell} 不存在或为空",
                                (f"$.sheets[{sname}]",),
                            )
                        )
                        continue
                    if header_text and not _cell_matches_claimed_text(cell_fact, header_text):
                        findings.append(
                            reask.Finding(
                                f"$.sheets[{sname}].blocks[{b_idx}].columns.{key}",
                                "C1_HEADER_TEXT_MISMATCH",
                                f"工作表「{sname}」表头格 {header_cell} 原文为 {cell_fact.display_text!r}，与声明 {header_text!r} 不符",
                                (f"$.sheets[{sname}]",),
                            )
                        )
                        continue
                bindings[key] = ColumnBinding(
                    field_key=key,
                    column=col_str,
                    header_cell=header_cell,
                    header_text=header_text,
                )

            blocks.append(
                TableBlockLayout(
                    block_id=block_id,
                    header_row=header_row,
                    data_start_row=start_row,
                    data_end_row=end_row,
                    columns=bindings,
                )
            )

        parsed_sheets[sname] = SheetStructure(
            source_name=wb_facts.source_name,
            sheet=sname,
            has_invoice_table=True,
            blocks=tuple(blocks),
            ignore_reason=None,
        )

    # 完整性：所有非空工作表必须被 S2 覆盖
    for ws in wb_facts.worksheets:
        if ws.non_empty_rows and ws.worksheet_name not in parsed_sheets:
            findings.append(
                reask.Finding(
                    f"$.sheets[{ws.worksheet_name}]",
                    "S2_MISSING_NONEMPTY_SHEET",
                    f"工作簿 {wb_facts.source_name} 的非空工作表「{ws.worksheet_name}」未在识别结果中出现",
                    (f"$.sheets[{ws.worksheet_name}]",),
                )
            )

    # C5 校验：A:K 内非表头单元格中去空白恰为大写 "Y" 的格，必须落在已识别表块的待处理栏内
    for ws in wb_facts.worksheets:
        if not ws.non_empty_rows:
            continue
        struct = parsed_sheets.get(ws.worksheet_name)
        blocks = struct.blocks if struct and struct.has_invoice_table else ()
        header_rows = {b.header_row for b in blocks if b.header_row is not None}
        uncovered_y: list[str] = []
        for cell in sorted(ws.cells.values(), key=lambda c: (c.row, c.column)):
            if cell.row in header_rows:
                continue
            if cell.display_text.strip() != "Y":
                continue
            covered = any(
                b.column_of("pending") == cell.column_letter and b.data_start_row <= cell.row <= b.data_end_row
                for b in blocks
            )
            if not covered:
                uncovered_y.append(cell.coordinate)
        if uncovered_y:
            cur_pending = [
                f"{b.block_id}:{b.column_of('pending') or '未识别'}({b.data_start_row}-{b.data_end_row})"
                for b in blocks
            ]
            findings.append(
                reask.Finding(
                    f"$.sheets[{ws.worksheet_name}]",
                    "C5_UNCOVERED_Y_CELL",
                    (
                        f"工作表「{ws.worksheet_name}」在单元格 {', '.join(uncovered_y[:10])} 出现大写 \"Y\"，"
                        f"但未落在已识别的待处理栏范围内（当前：{', '.join(cur_pending) or '无表块'}）。"
                        "请重新判断该工作表的表块范围、表头行、各语义列及待处理栏。"
                    ),
                    (f"$.sheets[{ws.worksheet_name}]",),
                )
            )

    return parsed_sheets, findings


def _merge_s2_payload(current: Mapping[str, Any], patch: Mapping[str, Any]) -> dict[str, Any]:
    existing = {
        s["sheet"]: s
        for s in (current.get("sheets") or [])
        if isinstance(s, Mapping) and isinstance(s.get("sheet"), str)
    }
    for s in patch.get("sheets") or []:
        if isinstance(s, Mapping) and isinstance(s.get("sheet"), str):
            existing[s["sheet"]] = dict(s)
    return {"sheets": list(existing.values())}


def _enumerate_pending_markers(
    wb_facts: WorkbookFacts,
    structures: Mapping[str, SheetStructure],
) -> tuple[list[SelectedRowLocation], list[NonUppercaseMarker]]:
    """程序确定性枚举已识别待处理栏的大写 Y 行及非大写标记。"""
    selected: list[SelectedRowLocation] = []
    non_upper: list[NonUppercaseMarker] = []
    seen_selected_cells: set[tuple[str, str]] = set()
    seen_marker_cells: set[tuple[str, str]] = set()

    for ws in wb_facts.worksheets:
        struct = structures.get(ws.worksheet_name)
        if struct is None or not struct.has_invoice_table:
            continue
        header_rows = {b.header_row for b in struct.blocks if b.header_row is not None}
        for block in struct.blocks:
            pending_col = block.column_of("pending")
            if pending_col is None:
                continue
            contract_col = block.column_of("contract_no")
            for row in ws.non_empty_rows:
                if row < block.data_start_row or row > block.data_end_row or row in header_rows:
                    continue
                coord = f"{pending_col}{row}"
                cell = ws.cells.get(coord)
                if cell is None:
                    continue
                raw_text = cell.display_text
                stripped = raw_text.strip()
                if stripped == "Y":
                    if (ws.worksheet_name, coord) in seen_selected_cells:
                        continue
                    seen_selected_cells.add((ws.worksheet_name, coord))
                    hint: str | None = None
                    if contract_col is not None:
                        c_fact = wb_facts.read_cell(ws.worksheet_name, f"{contract_col}{row}")
                        if c_fact is not None and c_fact.display_text.strip():
                            hint = c_fact.display_text.strip()
                    selected.append(
                        SelectedRowLocation(
                            source_name=wb_facts.source_name,
                            sheet=ws.worksheet_name,
                            row=row,
                            cell=coord,
                            block_id=block.block_id,
                            pending_column=pending_col,
                            contract_no_hint=hint,
                        )
                    )
                elif stripped not in ("", "N"):
                    if (ws.worksheet_name, coord) in seen_marker_cells:
                        continue
                    seen_marker_cells.add((ws.worksheet_name, coord))
                    non_upper.append(
                        NonUppercaseMarker(
                            source_name=wb_facts.source_name,
                            sheet=ws.worksheet_name,
                            row=row,
                            cell=coord,
                            raw_value=raw_text,
                        )
                    )
    return selected, non_upper


def _run_s2_workbook(
    wb_facts: WorkbookFacts,
    *,
    ai_service: AITextService,
    descriptor: SpecificationPackageDescriptor,
    shared_prompt: str,
    s2_prompt: str,
    policy: Mapping[str, Any],
    controller: reask.DegradationController,
) -> tuple[
    dict[str, SheetStructure],
    list[SelectedRowLocation],
    list[NonUppercaseMarker],
    list[reask.Finding],
    int,
    dict[str, Any],
]:
    stages = policy.get("stages", {})
    s2_cfg = stages.get("ledger_structure", {})
    reask_cfg = stages.get("reask", s2_cfg)
    max_reask = int(policy.get("reask_max_attempts", 2))

    material_text = serialize_workbook_facts_to_model_text(wb_facts, expand_merges=True)
    calls = 0
    first_mode = controller.mode(reask.KIND_FIRST_PASS)
    initial_payload: dict[str, Any] = {"sheets": []}
    initial_error: str | None = None

    try:
        calls += 1
        initial_payload = _invoke_model_step(
            ai_service,
            descriptor,
            source_name=wb_facts.source_name,
            stage_label="LEDGER_S2",
            group_id=f"s2:{wb_facts.source_name}",
            prompt_text=_build_s2_prompt(shared_prompt, s2_prompt),
            material_text=material_text,
            stage_cfg=s2_cfg,
            call_mode=first_mode,
        )
    except StructuredResultError as exc:
        initial_error = str(exc.__cause__ or exc)

    parsed_sheets, findings = _parse_and_validate_s2(wb_facts, initial_payload)
    if initial_error and not findings:
        findings.append(reask.Finding("$.sheets", "S2_JSON_INVALID", initial_error, ("$.sheets",)))

    reask_diag: dict[str, Any] | None = None
    if findings:
        state_holder: dict[str, Any] = {"parsed": parsed_sheets}

        def ask(current: dict[str, Any], open_findings: Sequence[reask.Finding], mode: reask.CallMode, attempt: int) -> dict[str, Any]:
            nonlocal calls
            calls += 1
            try:
                return _invoke_model_step(
                    ai_service,
                    descriptor,
                    source_name=wb_facts.source_name,
                    stage_label="LEDGER_S2_REASK",
                    group_id=f"s2:{wb_facts.source_name}:reask-{attempt}",
                    prompt_text=_build_s2_prompt(shared_prompt, s2_prompt, open_findings),
                    material_text=material_text,
                    stage_cfg=reask_cfg,
                    call_mode=mode,
                )
            except StructuredResultError:
                return {}

        def merge(current: dict[str, Any], patch: dict[str, Any]) -> dict[str, Any]:
            return _merge_s2_payload(current, patch)

        def validate(candidate: dict[str, Any]) -> list[reask.Finding]:
            parsed, next_findings = _parse_and_validate_s2(wb_facts, candidate)
            state_holder["parsed"] = parsed
            return next_findings

        def keep(cur: dict[str, Any], cur_f: Sequence[reask.Finding], cand: dict[str, Any], cand_f: Sequence[reask.Finding]) -> bool:
            return len(cand_f) <= len(cur_f)

        outcome = reask.run_targeted_reask(
            value=initial_payload,
            findings=findings,
            ask=ask,
            merge=merge,
            validate=validate,
            controller=controller,
            kind=reask.KIND_REASK,
            max_attempts=max_reask,
            keep=keep,
        )
        parsed_sheets, findings = _parse_and_validate_s2(wb_facts, outcome.value)
        reask_diag = outcome.to_dict()

    selected, non_upper = _enumerate_pending_markers(wb_facts, parsed_sheets)
    diag = {
        "source_name": wb_facts.source_name,
        "calls": calls,
        "unresolved_findings": [f.to_dict() for f in findings],
        "reask": reask_diag,
    }
    return parsed_sheets, selected, non_upper, findings, calls, diag


# ---------------------------------------------------------------------------
# S3: 已选记录解释 + C1/C3/C4/C6/C9 校验与定向重问
# ---------------------------------------------------------------------------


def _build_s3_row_filter(
    ws: WorksheetFacts,
    selected_rows: Sequence[SelectedRowLocation],
    struct: SheetStructure,
    policy: Mapping[str, Any],
) -> set[tuple[str, int]]:
    win = policy.get("context_window_rows", {})
    before = int(win.get("before", 20))
    after = int(win.get("after", 15))
    rows: set[int] = set()
    for block in struct.blocks:
        if block.header_row is not None:
            rows.add(block.header_row)
    for sel in selected_rows:
        for r in range(max(1, sel.row - before), sel.row + after + 1):
            rows.add(r)
        # 若该行有跨窗口纵向合并锚格，一并保留锚格所在行
        for coord, anchor in ws.merged_anchors.items():
            parsed_child = _parse_coord(coord)
            parsed_anchor = _parse_coord(anchor)
            if parsed_child and parsed_anchor and parsed_child[1] == sel.row:
                rows.add(parsed_anchor[1])
    return {(ws.worksheet_name, r) for r in rows}


def _build_s3_prompt(
    shared_prompt: str,
    s3_prompt: str,
    *,
    wb_facts: WorkbookFacts,
    struct: SheetStructure,
    selected_rows: Sequence[SelectedRowLocation],
    findings: Sequence[reask.Finding] = (),
) -> str:
    layout_summary = [b.to_dict() for b in struct.blocks]
    target_summary = [
        {"row": s.row, "pending_cell": s.cell, "block_id": s.block_id}
        for s in selected_rows
    ]
    meta = (
        f"【目标工作簿与工作表】\n"
        f"- 工作簿：{wb_facts.source_name}\n"
        f"- 工作表：{struct.sheet}（其余工作表已过滤，只输出本表目标选中行）\n"
        f"- S2 识别表块与列映射：{json.dumps(layout_summary, ensure_ascii=False)}\n"
        f"- 本次目标选中行（仅输出以下行号）：{json.dumps(target_summary, ensure_ascii=False)}"
    )
    parts = [shared_prompt, s3_prompt, meta]
    if findings:
        lines = "\n".join(f"- [{f.code}] {f.message}" for f in findings)
        parts.append(
            "【定向重问：请重点修正以下校验未通过的字段或漏行/漏格，返回修正后的 records 与完整 coverage_declarations】\n"
            + lines
        )
    return "\n\n".join(parts)


def _ws_selected_row_cells(ws: WorksheetFacts, selected_rows: Sequence[int]) -> dict[int, list[completeness.SourceCell]]:
    """从 WorksheetFacts (A:K) 构造供 completeness.uncovered_by_column 使用的 SourceCell 映射。"""
    rows_map: dict[int, list[completeness.SourceCell]] = {}
    for row in sorted(set(selected_rows)):
        row_cells: list[completeness.SourceCell] = []
        seen_anchors: set[str] = set()
        cols = sorted(
            {c.column for c in ws.cells.values() if c.row == row}
            | {
                column_index_from_string(_parse_coord(coord)[0])
                for coord in ws.merged_anchors
                if (_parse_coord(coord) or ("", 0))[1] == row
            }
        )
        for col_idx in cols:
            col_letter = get_column_letter(col_idx)
            coord = f"{col_letter}{row}"
            anchor_coord = ws.merged_anchors.get(coord)
            if anchor_coord is not None:
                if anchor_coord in seen_anchors:
                    continue
                seen_anchors.add(anchor_coord)
                parsed_anchor = _parse_coord(anchor_coord)
                if parsed_anchor and parsed_anchor[1] == row:
                    continue  # 同行横向合并，锚格会在本行直接处理
                anchor_cell = ws.cells.get(anchor_coord)
                if anchor_cell is None or not anchor_cell.display_text.strip():
                    continue
                text = re.sub(r"\s+", " ", anchor_cell.display_text).strip()[:60]
                row_cells.append(completeness.SourceCell(coord, text, anchor_coord))
            else:
                if coord in seen_anchors:
                    continue
                seen_anchors.add(coord)
                cell = ws.cells.get(coord)
                if cell is None:
                    continue
                display = cell.formula_text if (cell.is_formula and cell.value_source == "缺失") else cell.display_text
                if not display or not display.strip():
                    continue
                text = re.sub(r"\s+", " ", display).strip()[:60]
                row_cells.append(completeness.SourceCell(coord, text, None))
        rows_map[row] = row_cells
    return rows_map


def _block_for_row(struct: SheetStructure, row: int, block_id: str | None = None) -> TableBlockLayout | None:
    if block_id:
        for b in struct.blocks:
            if b.block_id == block_id:
                return b
    for b in struct.blocks:
        if b.data_start_row <= row <= b.data_end_row:
            return b
    return struct.blocks[0] if struct.blocks else None


def _normalized_order_text(wb_facts: WorkbookFacts, sheet: str, order_col: str, row: int) -> tuple[str, str | None]:
    """读取某行单号列的值与合并锚点（用于 C3 续行边界核对）。"""
    coord = f"{order_col}{row}"
    ws = wb_facts.get_worksheet(sheet)
    anchor = ws.merged_anchors.get(coord, coord) if ws else coord
    cell = wb_facts.read_cell(sheet, coord)
    if cell is None:
        return "", None
    return evidence.normalize_text(cell.display_text), anchor


def _check_c3_inheritance(
    wb_facts: WorkbookFacts,
    ws: WorksheetFacts,
    struct: SheetStructure,
    sel: SelectedRowLocation,
    contract_obj: Mapping[str, Any],
) -> tuple[str, str | None, list[reask.Finding]]:
    """校验合同号继承边界（C3），返回 (规范化模式, 锚格, findings)。"""
    findings: list[reask.Finding] = []
    mode = str(contract_obj.get("source_mode") or "").strip()
    val = contract_obj.get("value")
    anchor_coord = _canonical_coord(contract_obj.get("anchor_cell"))
    ev_list = contract_obj.get("evidence") or []
    if anchor_coord is None and isinstance(ev_list, list) and ev_list and isinstance(ev_list[0], Mapping):
        anchor_coord = _canonical_coord(ev_list[0].get("cell"))

    block = _block_for_row(struct, sel.row, sel.block_id)
    contract_col = block.column_of("contract_no") if block else None
    order_col = block.column_of("order_no") if block else None

    if mode not in _CONTRACT_MODES:
        findings.append(
            reask.Finding(
                f"$.records[row={sel.row}].contract_no",
                "C3_INVALID_SOURCE_MODE",
                f"第 {sel.row} 行合同号 source_mode={mode!r} 无效，必须为 self/merged/continuation/missing/conflict",
                (f"$.records[row={sel.row}].contract_no",),
            )
        )
        return "missing", None, findings

    if mode in {"missing", "conflict"}:
        return mode, None, findings

    if val is None or not str(val).strip():
        findings.append(
            reask.Finding(
                f"$.records[row={sel.row}].contract_no",
                "C3_EMPTY_CONTRACT_VALUE",
                f"第 {sel.row} 行合同号声明为 {mode} 但 value 为空",
                (f"$.records[row={sel.row}].contract_no",),
            )
        )
        return mode, anchor_coord, findings

    if anchor_coord is None:
        findings.append(
            reask.Finding(
                f"$.records[row={sel.row}].contract_no",
                "C1_CONTRACT_ANCHOR_MISSING",
                f"第 {sel.row} 行合同号缺少有效单元格坐标",
                (f"$.records[row={sel.row}].contract_no",),
            )
        )
        return mode, None, findings

    parsed_anchor = _parse_coord(anchor_coord)
    assert parsed_anchor is not None
    anchor_col, anchor_row = parsed_anchor
    anchor_cell = ws.cells.get(anchor_coord)
    if anchor_cell is None or not _cell_matches_claimed_text(anchor_cell, str(val)):
        findings.append(
            reask.Finding(
                f"$.records[row={sel.row}].contract_no",
                "C1_CONTRACT_TEXT_MISMATCH",
                f"第 {sel.row} 行合同号声明值 {val!r} 与单元格 {anchor_coord} 原文不一致",
                (f"$.records[row={sel.row}].contract_no",),
            )
        )
        return mode, anchor_coord, findings

    # 若模型将合并锚格本身标记为 merged，规范为 self
    if mode == "merged" and anchor_row == sel.row:
        mode = "self"

    if mode == "self":
        if anchor_row != sel.row:
            findings.append(
                reask.Finding(
                    f"$.records[row={sel.row}].contract_no",
                    "C3_SELF_WRONG_ROW",
                    f"第 {sel.row} 行合同号声明为 self，但证据单元格 {anchor_coord} 不在本行",
                    (f"$.records[row={sel.row}].contract_no",),
                )
            )
        return mode, anchor_coord, findings

    if mode == "merged":
        target_coord = f"{anchor_col}{sel.row}"
        actual_anchor = ws.merged_anchors.get(target_coord)
        if actual_anchor != anchor_coord:
            findings.append(
                reask.Finding(
                    f"$.records[row={sel.row}].contract_no",
                    "C3_MERGE_NOT_COVERING",
                    f"第 {sel.row} 行合同号声明为 merged 继承 {anchor_coord}，但工作表合并区域并未覆盖 {target_coord}",
                    (f"$.records[row={sel.row}].contract_no",),
                )
            )
        return mode, anchor_coord, findings

    # mode == "continuation"
    if contract_col is not None and anchor_col != contract_col:
        findings.append(
            reask.Finding(
                f"$.records[row={sel.row}].contract_no",
                "C3_CONTINUATION_WRONG_COLUMN",
                f"第 {sel.row} 行续行继承锚格 {anchor_coord} 不在合同号列 {contract_col}",
                (f"$.records[row={sel.row}].contract_no",),
            )
        )
        return mode, anchor_coord, findings

    if anchor_row >= sel.row:
        findings.append(
            reask.Finding(
                f"$.records[row={sel.row}].contract_no",
                "C3_CONTINUATION_NOT_ABOVE",
                f"第 {sel.row} 行续行继承锚格 {anchor_coord} 必须位于当前行上方",
                (f"$.records[row={sel.row}].contract_no",),
            )
        )
        return mode, anchor_coord, findings

    own_cell = ws.cells.get(f"{anchor_col}{sel.row}")
    if own_cell is not None and own_cell.display_text.strip():
        findings.append(
            reask.Finding(
                f"$.records[row={sel.row}].contract_no",
                "C3_CONTINUATION_OWN_CELL_NONEMPTY",
                f"第 {sel.row} 行 {anchor_col}{sel.row} 本身已有非空值 {own_cell.display_text!r}，不得按续行继承 {anchor_coord}",
                (f"$.records[row={sel.row}].contract_no",),
            )
        )
        return mode, anchor_coord, findings

    # 中间不能隔着别的非空合同号
    for mid_row in range(anchor_row + 1, sel.row):
        mid_cell = wb_facts.read_cell(struct.sheet, f"{anchor_col}{mid_row}")
        if mid_cell is not None and mid_cell.display_text.strip():
            findings.append(
                reask.Finding(
                    f"$.records[row={sel.row}].contract_no",
                    "C3_CONTINUATION_INTERVENING_CONTRACT",
                    f"第 {sel.row} 行与 {anchor_coord} 之间第 {mid_row} 行存在其他非空合同号 {mid_cell.display_text!r}，不能跨越继承",
                    (f"$.records[row={sel.row}].contract_no",),
                )
            )
            return mode, anchor_coord, findings

    # 本行或中间行出现新的单号分隔时不能续行继承
    if order_col is not None:
        anchor_order, anchor_order_loc = _normalized_order_text(wb_facts, struct.sheet, order_col, anchor_row)
        for check_row in range(anchor_row + 1, sel.row + 1):
            cur_order, cur_order_loc = _normalized_order_text(wb_facts, struct.sheet, order_col, check_row)
            if cur_order and cur_order_loc != anchor_order_loc and cur_order != anchor_order:
                findings.append(
                    reask.Finding(
                        f"$.records[row={sel.row}].contract_no",
                        "C3_CONTINUATION_NEW_ORDER_SEPARATOR",
                        (
                            f"第 {check_row} 行单号列出现新单号（与锚行 {anchor_row} 单号不同），"
                            f"第 {sel.row} 行不得跨单号继承 {anchor_coord}；若无依据请将合同号标为 missing"
                        ),
                        (f"$.records[row={sel.row}].contract_no",),
                    )
                )
                return mode, anchor_coord, findings

    return mode, anchor_coord, findings


def _validate_simple_field(
    wb_facts: WorkbookFacts,
    ws: WorksheetFacts,
    row: int,
    field_key: str,
    raw_obj: Any,
    *,
    required_when_cell_present: bool,
    expected_col: str | None,
) -> tuple[list[reask.Finding], set[str]]:
    """校验单值字段的 C1 证据回读，返回 (findings, referenced_coords)。"""
    findings: list[reask.Finding] = []
    refs: set[str] = set()
    if raw_obj is None:
        if required_when_cell_present and expected_col:
            c_fact = wb_facts.read_cell(ws.worksheet_name, f"{expected_col}{row}")
            if c_fact is not None and c_fact.display_text.strip():
                findings.append(
                    reask.Finding(
                        f"$.records[row={row}].{field_key}",
                        "C1_FIELD_MISSING",
                        f"第 {row} 行单元格 {expected_col}{row} 有内容 {c_fact.display_text!r}，但未抽取 {field_key}",
                        (f"$.records[row={row}].{field_key}",),
                    )
                )
        return findings, refs

    if not isinstance(raw_obj, Mapping):
        findings.append(
            reask.Finding(
                f"$.records[row={row}].{field_key}",
                "C1_FIELD_NOT_OBJECT",
                f"第 {row} 行 {field_key} 必须为对象或 null",
                (f"$.records[row={row}].{field_key}",),
            )
        )
        return findings, refs

    val = raw_obj.get("value")
    if val is None or str(val).strip() == "":
        return findings, refs

    ev_list = raw_obj.get("evidence") or []
    if not isinstance(ev_list, list) or not ev_list:
        findings.append(
            reask.Finding(
                f"$.records[row={row}].{field_key}",
                "C1_EVIDENCE_MISSING",
                f"第 {row} 行 {field_key}={val!r} 缺少证据格",
                (f"$.records[row={row}].{field_key}",),
            )
        )
        return findings, refs

    for ev in ev_list:
        if not isinstance(ev, Mapping):
            continue
        coord = _canonical_coord(ev.get("cell"))
        orig = str(ev.get("original_text") or "")
        if coord is None:
            findings.append(
                reask.Finding(
                    f"$.records[row={row}].{field_key}",
                    "C1_COORD_INVALID",
                    f"第 {row} 行 {field_key} 证据坐标 {ev.get('cell')!r} 无效",
                    (f"$.records[row={row}].{field_key}",),
                )
            )
            continue
        cell = wb_facts.read_cell(ws.worksheet_name, coord)
        if cell is None:
            findings.append(
                reask.Finding(
                    f"$.records[row={row}].{field_key}",
                    "C1_CELL_NOT_FOUND",
                    f"第 {row} 行 {field_key} 引用的单元格 {coord} 在工作表「{ws.worksheet_name}」不存在或为空",
                    (f"$.records[row={row}].{field_key}",),
                )
            )
            continue
        check_text = orig if orig.strip() else str(val)
        if not _cell_matches_claimed_text(cell, check_text):
            findings.append(
                reask.Finding(
                    f"$.records[row={row}].{field_key}",
                    "C1_READBACK_MISMATCH",
                    f"第 {row} 行 {field_key} 声明原文 {check_text!r} 未出现在 {coord}（实际：{cell.display_text!r}）",
                    (f"$.records[row={row}].{field_key}",),
                )
            )
            continue
        refs.add(cell.coordinate)
        refs.add(coord)
    return findings, refs


def _validate_s3_payload(
    wb_facts: WorkbookFacts,
    ws: WorksheetFacts,
    struct: SheetStructure,
    selected_rows: Sequence[SelectedRowLocation],
    payload: Mapping[str, Any],
) -> tuple[dict[int, dict[str, Any]], completeness.CoverageDeclarations, list[reask.Finding]]:
    findings: list[reask.Finding] = []
    sel_by_row = {s.row: s for s in selected_rows}
    target_row_set = set(sel_by_row)

    if not isinstance(payload, Mapping) or not isinstance(payload.get("records"), list):
        findings.append(
            reask.Finding("$.records", "S3_INVALID_SCHEMA", "S3 顶层必须包含 records 数组", ("$.records",))
        )
        return {}, completeness.CoverageDeclarations(), findings

    records_by_row: dict[int, dict[str, Any]] = {}
    referenced: dict[int, set[str]] = {s.row: {s.cell} for s in selected_rows}

    for idx, rec in enumerate(payload["records"]):
        if not isinstance(rec, Mapping):
            continue
        r_num = rec.get("row")
        if type(r_num) is not int or r_num not in target_row_set:
            # 绝不把未选行输出为业务记录
            continue
        if r_num in records_by_row:
            findings.append(
                reask.Finding(
                    f"$.records[row={r_num}]",
                    "C4_DUPLICATE_SELECTED_ROW",
                    f"选中行第 {r_num} 行在返回中重复出现",
                    (f"$.records[row={r_num}]",),
                )
            )
            continue
        records_by_row[r_num] = dict(rec)
        sel = sel_by_row[r_num]
        block = _block_for_row(struct, r_num, sel.block_id)

        # 1. C3 + C1: 合同号
        c_obj = rec.get("contract_no")
        if not isinstance(c_obj, Mapping):
            findings.append(
                reask.Finding(
                    f"$.records[row={r_num}].contract_no",
                    "C3_CONTRACT_MISSING_OBJECT",
                    f"第 {r_num} 行缺少 contract_no 对象",
                    (f"$.records[row={r_num}].contract_no",),
                )
            )
        else:
            mode, anchor_coord, c3_findings = _check_c3_inheritance(wb_facts, ws, struct, sel, c_obj)
            findings.extend(c3_findings)
            if anchor_coord and not c3_findings:
                referenced[r_num].add(anchor_coord)
                c_cell = wb_facts.read_cell(ws.worksheet_name, anchor_coord)
                if c_cell is not None:
                    referenced[r_num].add(c_cell.coordinate)
                if mode == "merged" and block and block.column_of("contract_no"):
                    referenced[r_num].add(f"{block.column_of('contract_no')}{r_num}")

        # 2. C1: 单号、工厂、品名、报关日期、辅助美元
        for fk, col_key, req in (
            ("order_no", "order_no", False),
            ("factory", "factory", True),
            ("product_name", "product_name", True),
            ("customs_date", "customs_date", False),
            ("customs_usd_amount", "customs_usd_amount", False),
        ):
            exp_col = block.column_of(col_key) if block else None
            f_list, f_refs = _validate_simple_field(
                wb_facts,
                ws,
                r_num,
                fk,
                rec.get(fk),
                required_when_cell_present=req,
                expected_col=exp_col,
            )
            findings.extend(f_list)
            referenced[r_num].update(f_refs)

        # 3. C1: 数量拆解
        q_items = rec.get("quantity_items")
        if not isinstance(q_items, list) or not q_items:
            findings.append(
                reask.Finding(
                    f"$.records[row={r_num}].quantity_items",
                    "C1_QUANTITY_ITEMS_EMPTY",
                    f"第 {r_num} 行缺少 quantity_items 数量拆解列表",
                    (f"$.records[row={r_num}].quantity_items",),
                )
            )
        else:
            for q_idx, q_item in enumerate(q_items):
                if not isinstance(q_item, Mapping):
                    findings.append(
                        reask.Finding(
                            f"$.records[row={r_num}].quantity_items[{q_idx}]",
                            "C1_QUANTITY_ITEM_INVALID",
                            f"第 {r_num} 行 quantity_items[{q_idx}] 必须为对象",
                            (f"$.records[row={r_num}].quantity_items",),
                        )
                    )
                    continue
                q_coord = _canonical_coord(q_item.get("cell"))
                snippet = str(q_item.get("original_snippet") or "")
                q_val = q_item.get("quantity")
                if q_coord is None:
                    findings.append(
                        reask.Finding(
                            f"$.records[row={r_num}].quantity_items[{q_idx}]",
                            "C1_QUANTITY_COORD_INVALID",
                            f"第 {r_num} 行数量子项缺少有效单元格坐标",
                            (f"$.records[row={r_num}].quantity_items",),
                        )
                    )
                    continue
                q_cell = wb_facts.read_cell(ws.worksheet_name, q_coord)
                if q_cell is None:
                    findings.append(
                        reask.Finding(
                            f"$.records[row={r_num}].quantity_items[{q_idx}]",
                            "C1_QUANTITY_CELL_NOT_FOUND",
                            f"第 {r_num} 行数量证据单元格 {q_coord} 不存在或为空",
                            (f"$.records[row={r_num}].quantity_items",),
                        )
                    )
                    continue
                if q_cell.value_source != "缺失":
                    q_dec = _parse_decimal(q_val)
                    if q_dec is None or q_dec < 0:
                        findings.append(
                            reask.Finding(
                                f"$.records[row={r_num}].quantity_items[{q_idx}].quantity",
                                "C1_QUANTITY_VALUE_INVALID",
                                f"第 {r_num} 行数量子项 quantity={q_val!r} 必须为非负数值（如 11.5万 应转为 115000）",
                                (f"$.records[row={r_num}].quantity_items",),
                            )
                        )
                        continue
                    if not snippet.strip() or not _cell_matches_claimed_text(q_cell, snippet):
                        findings.append(
                            reask.Finding(
                                f"$.records[row={r_num}].quantity_items[{q_idx}].original_snippet",
                                "C1_QUANTITY_SNIPPET_MISMATCH",
                                f"第 {r_num} 行数量原文片段 {snippet!r} 未出现在 {q_coord}（实际：{q_cell.display_text!r}）",
                                (f"$.records[row={r_num}].quantity_items",),
                            )
                        )
                        continue
                referenced[r_num].add(q_cell.coordinate)
                referenced[r_num].add(q_coord)

        # 4. C1 + C9: 金额及共享范围
        a_obj = rec.get("amount")
        if not isinstance(a_obj, Mapping):
            findings.append(
                reask.Finding(
                    f"$.records[row={r_num}].amount",
                    "C1_AMOUNT_MISSING_OBJECT",
                    f"第 {r_num} 行缺少 amount 对象",
                    (f"$.records[row={r_num}].amount",),
                )
            )
        else:
            scope = str(a_obj.get("scope") or "").strip()
            anchor = _canonical_coord(a_obj.get("anchor_cell"))
            if anchor is None and isinstance(a_obj.get("evidence"), list) and a_obj["evidence"]:
                first_ev = a_obj["evidence"][0]
                if isinstance(first_ev, Mapping):
                    anchor = _canonical_coord(first_ev.get("cell"))
            if scope not in _AMOUNT_SCOPES:
                findings.append(
                    reask.Finding(
                        f"$.records[row={r_num}].amount",
                        "C9_AMOUNT_SCOPE_INVALID",
                        f"第 {r_num} 行金额 scope={scope!r} 无效，必须为 single/shared/missing",
                        (f"$.records[row={r_num}].amount",),
                    )
                )
            elif scope != "missing":
                if anchor is None:
                    findings.append(
                        reask.Finding(
                            f"$.records[row={r_num}].amount",
                            "C1_AMOUNT_ANCHOR_MISSING",
                            f"第 {r_num} 行金额缺少有效单元格坐标",
                            (f"$.records[row={r_num}].amount",),
                        )
                    )
                else:
                    a_cell = wb_facts.read_cell(ws.worksheet_name, anchor)
                    if a_cell is None:
                        findings.append(
                            reask.Finding(
                                f"$.records[row={r_num}].amount",
                                "C1_AMOUNT_CELL_NOT_FOUND",
                                f"第 {r_num} 行金额单元格 {anchor} 不存在或为空",
                                (f"$.records[row={r_num}].amount",),
                            )
                        )
                    else:
                        referenced[r_num].add(a_cell.coordinate)
                        referenced[r_num].add(anchor)
                        if a_cell.value_source != "缺失":
                            claimed_a = a_obj.get("value")
                            if claimed_a is None or not _cell_matches_claimed_text(a_cell, str(claimed_a)):
                                findings.append(
                                    reask.Finding(
                                        f"$.records[row={r_num}].amount.value",
                                        "C1_AMOUNT_READBACK_MISMATCH",
                                        f"第 {r_num} 行金额 {claimed_a!r} 与单元格 {anchor} 原值 {a_cell.display_text!r} 不符",
                                        (f"$.records[row={r_num}].amount",),
                                    )
                                )
                        merge_span = _vertical_merge_span(ws, anchor)
                        if scope == "single" and merge_span is not None:
                            findings.append(
                                reask.Finding(
                                    f"$.records[row={r_num}].amount",
                                    "C9_MERGED_AMOUNT_MUST_BE_SHARED",
                                    (
                                        f"第 {r_num} 行金额单元格 {anchor} 属于跨行合并区域 "
                                        f"{merge_span[0]}:{a_cell.column_letter}{merge_span[2]}（第 {merge_span[1]}–{merge_span[2]} 行），"
                                        "不能标为 single，请标为 shared 并给出完整 scope_range 与 scope_rows"
                                    ),
                                    (f"$.records[row={r_num}].amount",),
                                )
                            )
                        elif scope == "shared":
                            parsed_range = _parse_range_rows(a_obj.get("scope_range"))
                            raw_scope_rows = a_obj.get("scope_rows")
                            scope_rows = (
                                sorted({int(x) for x in raw_scope_rows if type(x) is int and x >= 1})
                                if isinstance(raw_scope_rows, list)
                                else (list(range(parsed_range[1], parsed_range[2] + 1)) if parsed_range else [])
                            )
                            if len(scope_rows) < 2 or r_num not in scope_rows:
                                findings.append(
                                    reask.Finding(
                                        f"$.records[row={r_num}].amount",
                                        "C9_SHARED_SCOPE_INVALID",
                                        f"第 {r_num} 行共享金额必须给出至少包含 2 行（且含第 {r_num} 行）的 scope_rows/scope_range",
                                        (f"$.records[row={r_num}].amount",),
                                    )
                                )
                            else:
                                for sr in scope_rows:
                                    if sr == a_cell.row:
                                        continue
                                    sr_cell = ws.cells.get(f"{a_cell.column_letter}{sr}")
                                    if sr_cell is not None and sr_cell.display_text.strip():
                                        findings.append(
                                            reask.Finding(
                                                f"$.records[row={r_num}].amount",
                                                "C9_SHARED_CELL_CONFLICT",
                                                f"第 {r_num} 行声称共享金额覆盖第 {sr} 行，但 {a_cell.column_letter}{sr} 本身已有非空值 {sr_cell.display_text!r}",
                                                (f"$.records[row={r_num}].amount",),
                                            )
                                        )
                                        break
            elif block and block.column_of("amount"):
                amt_col = block.column_of("amount")
                amt_cell = wb_facts.read_cell(ws.worksheet_name, f"{amt_col}{r_num}")
                if amt_cell is not None and (amt_cell.is_formula or amt_cell.display_text.strip()):
                    findings.append(
                        reask.Finding(
                            f"$.records[row={r_num}].amount",
                            "C1_AMOUNT_OMITTED",
                            f"第 {r_num} 行金额列 {amt_col}{r_num} 非空，不能标为 missing",
                            (f"$.records[row={r_num}].amount",),
                        )
                    )

    # 5. C4: 选中行全覆盖检查
    missing_rows = sorted(target_row_set - set(records_by_row))
    if missing_rows:
        findings.append(
            reask.Finding(
                "$.records",
                completeness.ROW_UNLISTED,
                f"工作表「{ws.worksheet_name}」仍有目标选中行未返回记录：{missing_rows}",
                ("$.records",),
            )
        )

    # 6. C6: 格级覆盖检查（选中行 A:K 非空单元格）
    declarations = completeness.parse_coverage_declarations(
        payload.get("coverage_declarations"),
        ws.worksheet_name,
    )
    rows_cells = _ws_selected_row_cells(ws, [s.row for s in selected_rows])
    # 仅对已返回的记录行检查 C6（漏行已由 C4 触发重问）
    check_rows_cells = {r: cells for r, cells in rows_cells.items() if r in records_by_row}
    col_gaps = completeness.uncovered_by_column(
        document=wb_facts.source_name,
        sheet=ws.worksheet_name,
        rows=check_rows_cells,
        referenced=referenced,
        declarations=declarations,
    )
    for gap in col_gaps:
        g = gap.to_gap(location=f"{wb_facts.source_name} / {ws.worksheet_name}")
        findings.append(
            reask.Finding(
                f"$.coverage[{ws.worksheet_name}!{gap.column}]",
                completeness.CELL_UNCOVERED,
                g.message + "；请在记录中绑定该列字段或在 coverage_declarations 中说明与本次输出无关的理由。",
                ("$.records", "$.coverage_declarations"),
            )
        )

    return records_by_row, declarations, findings


def _merge_s3_payload(current: Mapping[str, Any], patch: Mapping[str, Any]) -> dict[str, Any]:
    by_row: dict[int, dict[str, Any]] = {}
    for rec in current.get("records") or []:
        if isinstance(rec, Mapping) and type(rec.get("row")) is int:
            by_row[rec["row"]] = dict(rec)
    for rec in patch.get("records") or []:
        if isinstance(rec, Mapping) and type(rec.get("row")) is int:
            by_row[rec["row"]] = dict(rec)

    decls: list[dict[str, Any]] = []
    for src in (current.get("coverage_declarations") or [], patch.get("coverage_declarations") or []):
        for item in src:
            if isinstance(item, Mapping):
                decls.append(dict(item))
    return {
        "sheet": patch.get("sheet") or current.get("sheet"),
        "records": [by_row[r] for r in sorted(by_row)],
        "coverage_declarations": decls,
    }


def _materialize_simple_field(
    wb_facts: WorkbookFacts,
    sheet: str,
    raw_obj: Any,
    *,
    blocked_by_finding: bool,
    finding_note: str | None,
) -> dict[str, Any]:
    if not isinstance(raw_obj, Mapping) or raw_obj.get("value") is None or str(raw_obj.get("value")).strip() == "":
        return make_field_value(
            None,
            state="缺失",
            source="原件抽取",
            notes=[finding_note] if finding_note else (),
        )
    if blocked_by_finding:
        return make_field_value(
            None,
            state="缺失",
            source="原件抽取",
            notes=[finding_note] if finding_note else (),
        )
    val_raw = raw_obj["value"]
    ev_objs: list[dict[str, str]] = []
    for ev in raw_obj.get("evidence") or []:
        if not isinstance(ev, Mapping):
            continue
        coord = _canonical_coord(ev.get("cell"))
        if coord is None:
            continue
        cell = wb_facts.read_cell(sheet, coord)
        if cell is None:
            continue
        orig = cell.raw_lexeme if cell.raw_lexeme is not None else cell.display_text
        ev_objs.append(make_evidence(wb_facts.source_name, f"{sheet}!{cell.coordinate}", orig, "已核对"))
    if isinstance(val_raw, str):
        val_clean: Any = val_raw.strip()
    else:
        val_clean = val_raw
    return make_field_value(
        val_clean,
        state="通过" if ev_objs else "待复核",
        source="原件抽取",
        evidence=ev_objs,
    )


def _collect_shared_amount_proportion_facts(
    wb_facts: WorkbookFacts,
    ws: WorksheetFacts,
    struct: SheetStructure,
    sel: SelectedRowLocation,
    anchor_cell: CellFact,
    scope_rows: tuple[int, ...],
    selected_row_set: set[int],
) -> dict[str, Any]:
    """登记共享金额所属表块、工厂开票金额栏与范围内各行（含未选中行）报关金额比例依据。"""
    block = _block_for_row(struct, sel.row, sel.block_id)
    anchor_col = anchor_cell.column_letter
    if block is None:
        return {
            "block_id": sel.block_id,
            "block_data_start_row": None,
            "block_data_end_row": None,
            "scope_in_same_block": False,
            "amount_column": None,
            "anchor_column": anchor_col,
            "amount_in_amount_column": False,
            "weight_column": None,
            "weight_header_cell": None,
            "weight_header_text": None,
            "weight_rows": (),
            "weight_unavailable_reason": "missing_table_block",
        }

    in_block = (
        bool(scope_rows)
        and all(block.data_start_row <= r <= block.data_end_row for r in scope_rows)
        and (block.data_start_row <= anchor_cell.row <= block.data_end_row)
    )
    amt_col = block.column_of("amount")
    in_amount_col = bool(amt_col and anchor_col == amt_col)

    weight_binding = block.columns.get("customs_usd_amount")
    if weight_binding is None:
        return {
            "block_id": block.block_id,
            "block_data_start_row": block.data_start_row,
            "block_data_end_row": block.data_end_row,
            "scope_in_same_block": in_block,
            "amount_column": amt_col,
            "anchor_column": anchor_col,
            "amount_in_amount_column": in_amount_col,
            "weight_column": None,
            "weight_header_cell": None,
            "weight_header_text": None,
            "weight_rows": (),
            "weight_unavailable_reason": "missing_weight_column",
        }

    w_col = weight_binding.column
    w_rows: list[SharedAmountWeightRow] = []
    for r in scope_rows:
        coord = f"{w_col}{r}"
        # 读取前先用 _vertical_merge_span 检查是否跨行合并，避免 read_cell 自动跳到锚格。
        v_merge = _vertical_merge_span(ws, coord)
        if v_merge is not None:
            m_anchor, _m_r1, m_r2 = v_merge
            parsed_anchor = _parse_coord(m_anchor)
            m_col = parsed_anchor[0] if parsed_anchor else w_col
            w_rows.append(
                SharedAmountWeightRow(
                    row=r,
                    cell=coord,
                    raw_text=None,
                    display_text=None,
                    value_source="合并跨行",
                    missing_reason="merged_vertical",
                    merged_range=f"{m_anchor}:{m_col}{m_r2}",
                    is_selected=(r in selected_row_set),
                    readback="已核对",
                )
            )
            continue
        w_cell = wb_facts.read_cell(struct.sheet, coord)
        raw_txt = _cell_raw_number_text(w_cell) if w_cell is not None else None
        disp_txt = (w_cell.display_text.strip() or None) if w_cell is not None else None
        w_rows.append(
            SharedAmountWeightRow(
                row=r,
                cell=coord,
                raw_text=raw_txt,
                display_text=disp_txt,
                value_source=w_cell.value_source if w_cell is not None else "缺失",
                missing_reason=w_cell.missing_reason if w_cell is not None else None,
                merged_range=None,
                is_selected=(r in selected_row_set),
                readback="已核对",
            )
        )

    return {
        "block_id": block.block_id,
        "block_data_start_row": block.data_start_row,
        "block_data_end_row": block.data_end_row,
        "scope_in_same_block": in_block,
        "amount_column": amt_col,
        "anchor_column": anchor_col,
        "amount_in_amount_column": in_amount_col,
        "weight_column": w_col,
        "weight_header_cell": weight_binding.header_cell,
        "weight_header_text": weight_binding.header_text,
        "weight_rows": tuple(w_rows),
        "weight_unavailable_reason": None,
    }


def _materialize_s3_sheet(
    wb_facts: WorkbookFacts,
    ws: WorksheetFacts,
    struct: SheetStructure,
    selected_rows: Sequence[SelectedRowLocation],
    records_by_row: Mapping[int, dict[str, Any]],
    findings: Sequence[reask.Finding],
) -> tuple[list[LedgerRecord], list[SharedAmountGroup], list[UnassignedLedgerRow], list[dict[str, Any]]]:
    """根据最终通过/遗留的校验结论生成 LedgerRecord、SharedAmountGroup、Unassigned 与提示。"""
    records: list[LedgerRecord] = []
    unassigned: list[UnassignedLedgerRow] = []
    notices: list[dict[str, Any]] = []
    shared_registry: dict[str, SharedAmountGroup] = {}
    selected_row_set = {s.row for s in selected_rows}

    # 按行索引遗留 findings
    row_findings: dict[int, list[reask.Finding]] = {}
    c6_findings: list[reask.Finding] = []
    for f in findings:
        m = re.search(r"row=(\d+)", f.path)
        if m:
            row_findings.setdefault(int(m.group(1)), []).append(f)
        elif f.code == completeness.CELL_UNCOVERED:
            c6_findings.append(f)

    if c6_findings:
        notices.append(
            _build_notice(
                level="important",
                category="recognition",
                kind="uncertain",
                title=f"{struct.sheet}存在未覆盖列",
                message="；".join(f.message for f in c6_findings)[:235],
                effect=f"《{wb_facts.source_name}》工作表「{struct.sheet}」部分 A:K 非空列在重问后仍未确认绑定或无关说明。",
                action="请核对开票记录对应列是否含重要数量、金额或补充说明。",
                sources=[{"file": wb_facts.source_name, "sheet": struct.sheet}],
                group_key=f"c6_uncovered:{wb_facts.source_name}:{struct.sheet}",
            )
        )

    for sel in selected_rows:
        raw = records_by_row.get(sel.row)
        if raw is None:
            # C4 漏行入 unassigned 并发重要提示
            block = _block_for_row(struct, sel.row, sel.block_id)
            f_col = block.column_of("factory") if block else None
            p_col = block.column_of("product_name") if block else None
            f_cell = wb_facts.read_cell(struct.sheet, f"{f_col}{sel.row}") if f_col else None
            p_cell = wb_facts.read_cell(struct.sheet, f"{p_col}{sel.row}") if p_col else None
            unassigned.append(
                UnassignedLedgerRow(
                    source_name=wb_facts.source_name,
                    sheet=struct.sheet,
                    row=sel.row,
                    cell=sel.cell,
                    contract_no=sel.contract_no_hint,
                    factory=f_cell.display_text.strip() if f_cell else None,
                    product_name=p_cell.display_text.strip() if p_cell else None,
                    reason="模型重判后仍未返回该选中行的记录解释",
                )
            )
            notices.append(
                _build_notice(
                    level="important",
                    category="recognition",
                    kind="uncertain",
                    title=f"{struct.sheet}第{sel.row}行未覆盖",
                    message=f"《{wb_facts.source_name}》工作表「{struct.sheet}」第 {sel.row} 行已标大写 Y，但重问后仍未取得有效识别结果。",
                    effect="该行已列入未生成清单，未产出合同或送货单。",
                    action=f"请核对 {struct.sheet}!第{sel.row}行原件内容后重跑。",
                    sources=[{"file": wb_facts.source_name, "sheet": struct.sheet, "cell_range": sel.cell}],
                    group_key=f"c4_unassigned:{wb_facts.source_name}:{struct.sheet}",
                )
            )
            continue

        r_findings = row_findings.get(sel.row, [])
        contract_bad = [f for f in r_findings if f.path.endswith(".contract_no")]
        notes: list[str] = []

        # 1. 合同号
        raw_c = raw.get("contract_no") if isinstance(raw.get("contract_no"), Mapping) else {}
        c_mode = str(raw_c.get("source_mode") or "missing").strip()
        c_anchor = _canonical_coord(raw_c.get("anchor_cell"))
        if c_anchor is None and isinstance(raw_c.get("evidence"), list) and raw_c["evidence"]:
            if isinstance(raw_c["evidence"][0], Mapping):
                c_anchor = _canonical_coord(raw_c["evidence"][0].get("cell"))
        if c_mode == "merged" and c_anchor and (_parse_coord(c_anchor) or ("", 0))[1] == sel.row:
            c_mode = "self"
        c_reason = str(raw_c.get("reason") or "").strip() or None

        if contract_bad or c_mode in {"missing", "conflict"} or raw_c.get("value") is None:
            final_mode = "conflict" if c_mode == "conflict" else "missing"
            err_msg = "；".join(f.message for f in contract_bad) if contract_bad else (c_reason or "合同号缺失")
            contract_fv = make_field_value(
                None,
                state="冲突" if final_mode == "conflict" else "缺失",
                source="原件抽取",
                notes=[err_msg],
            )
            if contract_bad:
                notes.append(err_msg)
                notices.append(
                    _build_notice(
                        level="important",
                        category="identity",
                        kind="missing",
                        title=f"{struct.sheet}第{sel.row}行缺合同号",
                        message=err_msg,
                        effect=f"《{wb_facts.source_name}》{struct.sheet} 第 {sel.row} 行合同号未采用继承，已留空处理。",
                        action=f"请在开票记录 {struct.sheet} 第 {sel.row} 行补填明确合同号后重跑。",
                        sources=[{"file": wb_facts.source_name, "sheet": struct.sheet, "cell_range": f"row:{sel.row}"}],
                        group_key=f"c3_contract_missing:{wb_facts.source_name}:{struct.sheet}:{sel.row}",
                    )
                )
            c_anchor_out = None
        else:
            c_cell = wb_facts.read_cell(struct.sheet, c_anchor) if c_anchor else None
            c_ev = (
                [make_evidence(wb_facts.source_name, f"{struct.sheet}!{c_cell.coordinate}", c_cell.display_text, "已核对")]
                if c_cell is not None
                else []
            )
            contract_fv = make_field_value(
                str(raw_c["value"]).strip(),
                state="通过" if c_ev else "待复核",
                source="原件抽取",
                evidence=c_ev,
                notes=[c_reason] if c_reason else (),
            )
            final_mode = c_mode
            c_anchor_out = c_cell.coordinate if c_cell is not None else c_anchor

        # 2. 简单字段（C1 失败字段置缺失，不静默留错值）
        def _field_err(fk: str) -> tuple[bool, str | None]:
            hits = [f.message for f in r_findings if f".{fk}" in f.path]
            return bool(hits), ("；".join(hits) if hits else None)

        order_fv = _materialize_simple_field(wb_facts, struct.sheet, raw.get("order_no"), blocked_by_finding=_field_err("order_no")[0], finding_note=_field_err("order_no")[1]) if raw.get("order_no") else None
        factory_fv = _materialize_simple_field(wb_facts, struct.sheet, raw.get("factory"), blocked_by_finding=_field_err("factory")[0], finding_note=_field_err("factory")[1])
        product_fv = _materialize_simple_field(wb_facts, struct.sheet, raw.get("product_name"), blocked_by_finding=_field_err("product_name")[0], finding_note=_field_err("product_name")[1])
        cdate_fv = _materialize_simple_field(wb_facts, struct.sheet, raw.get("customs_date"), blocked_by_finding=_field_err("customs_date")[0], finding_note=_field_err("customs_date")[1]) if raw.get("customs_date") else None
        cusd_fv = _materialize_simple_field(wb_facts, struct.sheet, raw.get("customs_usd_amount"), blocked_by_finding=_field_err("customs_usd_amount")[0], finding_note=_field_err("customs_usd_amount")[1]) if raw.get("customs_usd_amount") else None

        # 3. 数量拆解
        q_bad = [f for f in r_findings if ".quantity_items" in f.path]
        q_items_out: list[QuantitySubItem] = []
        raw_q_cell_coord: str | None = None
        if not q_bad:
            for q_idx, qi in enumerate(raw.get("quantity_items") or [], start=1):
                if not isinstance(qi, Mapping):
                    continue
                q_coord = _canonical_coord(qi.get("cell"))
                raw_q_cell_coord = raw_q_cell_coord or q_coord
                q_cell = wb_facts.read_cell(struct.sheet, q_coord) if q_coord else None
                snippet = str(qi.get("original_snippet") or "").strip()
                q_dec = _parse_decimal(qi.get("quantity"))
                if q_cell is not None and q_cell.value_source == "缺失":
                    q_items_out.append(
                        QuantitySubItem(
                            item_index=q_idx,
                            product_name=str(qi.get("product_name")).strip() if qi.get("product_name") else None,
                            quantity_text=None,
                            unit=str(qi.get("unit")).strip() if qi.get("unit") else None,
                            evidence=(make_evidence(wb_facts.source_name, f"{struct.sheet}!{q_cell.coordinate}", q_cell.formula_text or "", "已核对"),),
                            state="缺失",
                            notes=(f"数量公式格 {q_cell.coordinate} 缺少缓存且隔离重算不可用（{q_cell.missing_reason}）",),
                        )
                    )
                elif q_cell is not None and q_dec is not None:
                    q_items_out.append(
                        QuantitySubItem(
                            item_index=q_idx,
                            product_name=str(qi.get("product_name")).strip() if qi.get("product_name") else None,
                            quantity_text=_format_decimal_str(q_dec),
                            unit=str(qi.get("unit")).strip() if qi.get("unit") else None,
                            evidence=(make_evidence(wb_facts.source_name, f"{struct.sheet}!{q_cell.coordinate}", snippet or q_cell.display_text, "已核对"),),
                            state="通过",
                        )
                    )
        else:
            q_err = "；".join(f.message for f in q_bad)
            notes.append(q_err)
            notices.append(
                _build_notice(
                    level="important",
                    category="quantity",
                    kind="missing",
                    title=f"{struct.sheet}第{sel.row}行数量核对失败",
                    message=q_err,
                    effect=f"《{wb_facts.source_name}》{struct.sheet} 第 {sel.row} 行数量未通过原格回读核对，已留空。",
                    action=f"请核对 {struct.sheet} 第 {sel.row} 行数量单元格后重跑。",
                    sources=[{"file": wb_facts.source_name, "sheet": struct.sheet, "cell_range": f"row:{sel.row}"}],
                    group_key=f"c1_qty_mismatch:{wb_facts.source_name}:{struct.sheet}:{sel.row}",
                )
            )

        q_cell_fact = wb_facts.read_cell(struct.sheet, raw_q_cell_coord) if raw_q_cell_coord else None
        q_raw_fv = make_field_value(
            q_cell_fact.display_text if (q_cell_fact and q_cell_fact.value_source != "缺失") else None,
            state="缺失" if (not q_items_out or any(i.state == "缺失" for i in q_items_out)) else "通过",
            source="原件抽取",
            evidence=[make_evidence(wb_facts.source_name, f"{struct.sheet}!{q_cell_fact.coordinate}", q_cell_fact.display_text, "已核对")] if q_cell_fact else [],
        )

        # 4. 金额与 C9 记录侧（共享金额 / 部分选中 / 复合数量不分摊）
        raw_a = raw.get("amount") if isinstance(raw.get("amount"), Mapping) else {}
        a_bad = [f for f in r_findings if ".amount" in f.path]
        a_scope = str(raw_a.get("scope") or "missing").strip()
        a_anchor = _canonical_coord(raw_a.get("anchor_cell"))
        if a_anchor is None and isinstance(raw_a.get("evidence"), list) and raw_a["evidence"]:
            if isinstance(raw_a["evidence"][0], Mapping):
                a_anchor = _canonical_coord(raw_a["evidence"][0].get("cell"))

        a_cell: CellFact | None = wb_facts.read_cell(struct.sheet, a_anchor) if a_anchor else None
        a_raw_lexeme: str | None = _cell_raw_number_text(a_cell) if a_cell else None
        a_val_source: str | None = a_cell.value_source if a_cell else None
        a_miss_reason: str | None = a_cell.missing_reason if a_cell else None
        a_formula_text: str | None = a_cell.formula_text if a_cell else None
        a_recalc_ver: str | None = a_cell.recalculated_tool_version if a_cell else None
        a_recalc_sha: str | None = a_cell.recalculated_derived_sha256 if a_cell else None

        # 程序强制兜底：若物理合并区跨多行，绝不允许按 single 归给单行
        merge_span = _vertical_merge_span(ws, a_cell.coordinate) if a_cell else None
        if merge_span is not None:
            a_scope = "shared"
            scope_range = f"{merge_span[0]}:{a_cell.column_letter}{merge_span[2]}"
            scope_rows = tuple(range(merge_span[1], merge_span[2] + 1))
        elif a_scope == "shared":
            parsed_r = _parse_range_rows(raw_a.get("scope_range"))
            raw_rows = raw_a.get("scope_rows")
            if isinstance(raw_rows, list) and all(type(x) is int for x in raw_rows):
                scope_rows = tuple(sorted(set(raw_rows)))
            elif parsed_r is not None:
                scope_rows = tuple(range(parsed_r[1], parsed_r[2] + 1))
            else:
                scope_rows = (sel.row,)
            if parsed_r is not None:
                scope_range = f"{parsed_r[0]}{parsed_r[1]}:{parsed_r[0]}{parsed_r[2]}"
            elif a_cell is not None:
                scope_range = f"{a_cell.column_letter}{scope_rows[0]}:{a_cell.column_letter}{scope_rows[-1]}"
            else:
                scope_range = None
        else:
            scope_rows = (sel.row,)
            scope_range = a_cell.coordinate if a_cell else None

        a_ev = (
            [
                make_evidence(
                    wb_facts.source_name,
                    f"{struct.sheet}!{a_cell.coordinate}",
                    a_raw_lexeme if a_raw_lexeme is not None else (a_formula_text or ""),
                    "已核对",
                )
            ]
            if a_cell is not None
            else []
        )
        if a_cell is not None and a_cell.value_source == "缺失":
            # 缺缓存且隔离重算不可用（覆盖单行与共享锚格两种情况）
            is_multi_row_missing = (merge_span is not None) or (
                a_scope == "shared" and len(scope_rows) > 1
            )
            cell_disp = scope_range if (is_multi_row_missing and scope_range) else a_cell.coordinate
            effect_text = (
                "受影响明细行金额、单价及所在合同合计、大写已留空，不推测或替代。"
                if is_multi_row_missing
                else f"第 {sel.row} 行明细金额、单价及所在合同合计、大写已留空，不推测或替代。"
            )
            amount_fv = make_field_value(
                None,
                state="缺失",
                source="原件抽取",
                evidence=a_ev,
                notes=[f"公式格 {cell_disp} 缺少缓存且隔离重算不可用（{a_miss_reason}）"],
            )
            final_a_scope = "missing"
            shared_id_out = None
            notices.append(
                _build_notice(
                    level="important",
                    category="amount",
                    kind="missing",
                    title="金额公式没有算好的结果",
                    message=f"《{wb_facts.source_name}》{plain_place(struct.sheet + '!' + cell_disp)}是公式（{a_formula_text}），文件里没有存下算好的结果，也没能重算（{a_miss_reason}）。",
                    effect=effect_text,
                    action="请在原工作簿重算保存后重跑；" + _HANDFILL_ACTION,
                    sources=[{"file": wb_facts.source_name, "sheet": struct.sheet, "cell_range": cell_disp}],
                    group_key=f"missing_formula_cache:{wb_facts.source_name}:{struct.sheet}:{a_cell.coordinate}",
                )
            )
        elif a_bad or a_scope == "missing" or a_cell is None or a_raw_lexeme is None:
            err_a = "；".join(f.message for f in a_bad) if a_bad else "开票金额缺失"
            amount_fv = make_field_value(None, state="缺失", source="原件抽取", notes=[err_a])
            final_a_scope = "missing"
            shared_id_out = None
            if a_bad:
                notes.append(err_a)
                notices.append(
                    _build_notice(
                        level="important",
                        category="amount",
                        kind="missing",
                        title=f"{struct.sheet}第{sel.row}行金额无效",
                        message=err_a,
                        effect=f"《{wb_facts.source_name}》{struct.sheet} 第 {sel.row} 行开票金额未通过核对，已留空。",
                        action=f"请核对 {struct.sheet} 第 {sel.row} 行开票金额后重跑。",
                        sources=[{"file": wb_facts.source_name, "sheet": struct.sheet, "cell_range": f"row:{sel.row}"}],
                        group_key=f"c1_amount_mismatch:{wb_facts.source_name}:{struct.sheet}:{sel.row}",
                    )
                )
        elif a_scope == "shared":
            # C9 共享金额：按“文件＋工作表＋范围”建组，同键追加每次声明供 S6 核对（R2-P1）；
            # 不在 S3 发 partial_shared_amount 提示，由 S6 统一分摊与出提示。
            assert scope_range is not None
            shared_id = f"{wb_facts.source_name}::{struct.sheet}::{scope_range}"
            covered_selected = tuple(sorted(r for r in scope_rows if r in selected_row_set))
            is_full = set(scope_rows).issubset(selected_row_set)
            decl = SharedAmountDeclaration(
                declared_row=sel.row,
                anchor_cell=a_cell.coordinate,
                scope_range=scope_range,
                scope_rows=scope_rows,
                block_id=sel.block_id,
            )
            if shared_id not in shared_registry:
                prop_facts = _collect_shared_amount_proportion_facts(
                    wb_facts,
                    ws,
                    struct,
                    sel,
                    a_cell,
                    scope_rows,
                    selected_row_set,
                )
                shared_registry[shared_id] = SharedAmountGroup(
                    shared_id=shared_id,
                    source_name=wb_facts.source_name,
                    sheet=struct.sheet,
                    anchor_cell=a_cell.coordinate,
                    scope_range=scope_range,
                    scope_rows=scope_rows,
                    selected_rows=covered_selected,
                    is_fully_selected=is_full,
                    raw_value_text=a_raw_lexeme,
                    value_source=a_cell.value_source,
                    missing_reason=a_miss_reason,
                    formula_text=a_formula_text,
                    recalculated_tool_version=a_recalc_ver,
                    recalculated_derived_sha256=a_recalc_sha,
                    state="通过" if is_full else "缺失",
                    evidence=tuple(a_ev),
                    notes=(
                        ()
                        if is_full
                        else (f"共享金额范围 {scope_range} 仅选中部分行 {list(covered_selected)}，不得把整笔总额 {a_raw_lexeme} 归给选中子集",)
                    ),
                    declarations=(decl,),
                    is_compound=False,
                    **prop_facts,
                )
            else:
                existing_sg = shared_registry[shared_id]
                merged_selected = tuple(
                    sorted(set(existing_sg.selected_rows) | set(covered_selected) | {sel.row})
                )
                shared_registry[shared_id] = replace(
                    existing_sg,
                    selected_rows=merged_selected,
                    declarations=(*existing_sg.declarations, decl),
                )
            amount_fv = make_field_value(
                None,
                state="缺失",
                source="原件抽取",
                notes=[f"属于共享金额范围 {plain_place(struct.sheet + '!' + scope_range)}（总额 {a_raw_lexeme}）"],
            )
            final_a_scope = "shared"
            shared_id_out = shared_id
        elif len(q_items_out) >= 2:
            # C9 复合数量拆分多商品且无分项金额依据：绝不分摊金额！
            shared_id = f"{wb_facts.source_name}::{struct.sheet}::row{sel.row}:{a_cell.coordinate}"
            if shared_id not in shared_registry:
                shared_registry[shared_id] = SharedAmountGroup(
                    shared_id=shared_id,
                    source_name=wb_facts.source_name,
                    sheet=struct.sheet,
                    anchor_cell=a_cell.coordinate,
                    scope_range=a_cell.coordinate,
                    scope_rows=(sel.row,),
                    selected_rows=(sel.row,),
                    is_fully_selected=True,
                    raw_value_text=a_raw_lexeme,
                    value_source=a_cell.value_source,
                    missing_reason=a_miss_reason,
                    formula_text=a_formula_text,
                    recalculated_tool_version=a_recalc_ver,
                    recalculated_derived_sha256=a_recalc_sha,
                    state="通过",
                    evidence=tuple(a_ev),
                    notes=(f"第 {sel.row} 行数量拆出 {len(q_items_out)} 项商品但仅有一笔总额 {a_raw_lexeme}，未提供分项金额，程序不按比例分摊",),
                    block_id=sel.block_id,
                    anchor_column=a_cell.column_letter,
                    is_compound=True,
                )
            notices.append(
                _build_notice(
                    level="important",
                    category="amount",
                    kind="missing",
                    title=f"{struct.sheet}第{sel.row}行复合数量无分项金额",
                    message=(
                        f"《{wb_facts.source_name}》{struct.sheet} 第 {sel.row} 行数量拆出 {len(q_items_out)} 个商品"
                        f"（{'、'.join(i.product_name or str(i.quantity_text) for i in q_items_out)}），但 {a_cell.coordinate} 仅有一笔总额 {a_raw_lexeme}。"
                    ),
                    effect="各拆出商品数量照常保留，分行金额和单价均已留空，不擅自按比例分摊。",
                    action="请在开票记录把各商品分行并分别填写开票金额后重跑；" + _HANDFILL_ACTION,
                    sources=[{"file": wb_facts.source_name, "sheet": struct.sheet, "cell_range": a_cell.coordinate}],
                    group_key=f"compound_unallocated:{shared_id}",
                )
            )
            amount_fv = make_field_value(
                None,
                state="缺失",
                source="原件抽取",
                notes=[f"复合数量拆出 {len(q_items_out)} 项且仅一笔总额 {a_raw_lexeme}，未提供分项依据，留空不分摊"],
            )
            final_a_scope = "compound_unallocated"
            shared_id_out = shared_id
        else:
            # 正常单行单商品金额
            extra_notes: list[str] = []
            if a_cell.value_source == "隔离重算":
                extra_notes.append(f"公式 {a_formula_text} 缺原件缓存，由隔离重算（{a_recalc_ver}）取得结果")
            amount_fv = make_field_value(
                a_raw_lexeme,
                state="通过",
                source="原件抽取",
                evidence=a_ev,
                notes=extra_notes,
            )
            final_a_scope = "single"
            shared_id_out = None

        records.append(
            LedgerRecord(
                source_name=wb_facts.source_name,
                sheet=struct.sheet,
                row=sel.row,
                pending_cell=sel.cell,
                block_id=sel.block_id,
                contract_no=contract_fv,
                contract_source_mode=final_mode,
                contract_anchor_cell=c_anchor_out,
                contract_inheritance_reason=c_reason,
                order_no=order_fv,
                factory=factory_fv,
                product_name=product_fv,
                quantity_items=tuple(q_items_out),
                quantity_raw=q_raw_fv,
                amount=amount_fv,
                amount_scope=final_a_scope,
                amount_scope_range=scope_range,
                amount_shared_id=shared_id_out,
                amount_raw_lexeme=a_raw_lexeme,
                amount_value_source=a_val_source,
                amount_missing_reason=a_miss_reason,
                amount_formula_text=a_formula_text,
                amount_recalculated_tool_version=a_recalc_ver,
                amount_recalculated_derived_sha256=a_recalc_sha,
                customs_date=cdate_fv,
                customs_usd_amount=cusd_fv,
                notes=tuple(notes),
            )
        )

    return records, list(shared_registry.values()), unassigned, notices


def _run_s3_worksheet(
    wb_facts: WorkbookFacts,
    ws: WorksheetFacts,
    struct: SheetStructure,
    selected_rows: Sequence[SelectedRowLocation],
    *,
    ai_service: AITextService,
    descriptor: SpecificationPackageDescriptor,
    shared_prompt: str,
    s3_prompt: str,
    policy: Mapping[str, Any],
    controller: reask.DegradationController,
) -> tuple[
    list[LedgerRecord],
    list[SharedAmountGroup],
    list[UnassignedLedgerRow],
    list[dict[str, Any]],
    int,
    dict[str, Any],
]:
    stages = policy.get("stages", {})
    s3_cfg = stages.get("ledger_rows", {})
    reask_cfg = stages.get("reask", s3_cfg)
    max_reask = int(policy.get("reask_max_attempts", 2))

    row_filter = _build_s3_row_filter(ws, selected_rows, struct, policy)
    window_text = serialize_workbook_facts_to_model_text(wb_facts, expand_merges=True, row_filter=row_filter)
    calls = 0
    first_mode = controller.mode(reask.KIND_FIRST_PASS)
    initial_payload: dict[str, Any] = {"sheet": struct.sheet, "records": [], "coverage_declarations": []}
    initial_error: str | None = None

    try:
        calls += 1
        initial_payload = _invoke_model_step(
            ai_service,
            descriptor,
            source_name=wb_facts.source_name,
            stage_label="LEDGER_S3",
            group_id=f"s3:{wb_facts.source_name}:{struct.sheet}",
            prompt_text=_build_s3_prompt(
                shared_prompt,
                s3_prompt,
                wb_facts=wb_facts,
                struct=struct,
                selected_rows=selected_rows,
            ),
            material_text=window_text,
            stage_cfg=s3_cfg,
            call_mode=first_mode,
        )
    except StructuredResultError as exc:
        initial_error = str(exc.__cause__ or exc)

    records_by_row, _decls, findings = _validate_s3_payload(wb_facts, ws, struct, selected_rows, initial_payload)
    if initial_error and not findings:
        findings.append(reask.Finding("$.records", "S3_JSON_INVALID", initial_error, ("$.records",)))

    reask_diag: dict[str, Any] | None = None
    if findings:
        def ask(current: dict[str, Any], open_findings: Sequence[reask.Finding], mode: reask.CallMode, attempt: int) -> dict[str, Any]:
            nonlocal calls
            calls += 1
            try:
                return _invoke_model_step(
                    ai_service,
                    descriptor,
                    source_name=wb_facts.source_name,
                    stage_label="LEDGER_S3_REASK",
                    group_id=f"s3:{wb_facts.source_name}:{struct.sheet}:reask-{attempt}",
                    prompt_text=_build_s3_prompt(
                        shared_prompt,
                        s3_prompt,
                        wb_facts=wb_facts,
                        struct=struct,
                        selected_rows=selected_rows,
                        findings=open_findings,
                    ),
                    material_text=window_text,
                    stage_cfg=reask_cfg,
                    call_mode=mode,
                )
            except StructuredResultError:
                return {}

        def merge(current: dict[str, Any], patch: dict[str, Any]) -> dict[str, Any]:
            return _merge_s3_payload(current, patch)

        def validate(candidate: dict[str, Any]) -> list[reask.Finding]:
            return _validate_s3_payload(wb_facts, ws, struct, selected_rows, candidate)[2]

        def keep(cur: dict[str, Any], cur_f: Sequence[reask.Finding], cand: dict[str, Any], cand_f: Sequence[reask.Finding]) -> bool:
            return len(cand_f) <= len(cur_f)

        outcome = reask.run_targeted_reask(
            value=initial_payload,
            findings=findings,
            ask=ask,
            merge=merge,
            validate=validate,
            controller=controller,
            kind=reask.KIND_REASK,
            max_attempts=max_reask,
            keep=keep,
        )
        records_by_row, _decls, findings = _validate_s3_payload(wb_facts, ws, struct, selected_rows, outcome.value)
        reask_diag = outcome.to_dict()

    records, shared_groups, unassigned, notices = _materialize_s3_sheet(
        wb_facts,
        ws,
        struct,
        selected_rows,
        records_by_row,
        findings,
    )
    diag = {
        "source_name": wb_facts.source_name,
        "sheet": struct.sheet,
        "selected_rows": [s.row for s in selected_rows],
        "calls": calls,
        "unresolved_findings": [f.to_dict() for f in findings],
        "reask": reask_diag,
    }
    return records, shared_groups, unassigned, notices, calls, diag


# ---------------------------------------------------------------------------
# 对外入口：run_ledger_stage & 评测字段投影
# ---------------------------------------------------------------------------


def _non_upper_y_notice(markers: Sequence[NonUppercaseMarker]) -> dict[str, Any]:
    locs = [f"{m.source_name} {plain_place(m.sheet + '!' + m.cell)}（{m.raw_value.strip()}）" for m in markers]
    prefix = "待处理栏以下位置填有非大写“Y”的标记，未计入本次处理："
    chosen: list[str] = []
    budget = 200 - len(prefix)
    for loc in locs:
        add_len = len(loc) + (1 if chosen else 0)
        if chosen and add_len > budget:
            break
        chosen.append(loc)
        budget -= add_len
    suffix = f" 等共 {len(locs)} 处。" if len(chosen) < len(locs) else "。"
    return _build_notice(
        level="general",
        category="supplement",
        kind="info",
        title="待处理栏存在非大写Y标记",
        message=f"{prefix}{'、'.join(chosen)}{suffix}",
        effect="这些行本次未生成合同，仅处理了标有大写“Y”的行。",
        action="如需处理这些行，请将对应单元格改为大写“Y”后重新运行。",
        sources=[
            {"file": m.source_name, "sheet": m.sheet, "cell_range": m.cell}
            for m in markers
        ],
        affected_files=[],
        group_key="non_upper_y_markers",
    )


def run_ledger_stage(
    invoice_workbooks: BatchFacts | Sequence[WorkbookFacts],
    ai_service: AITextService,
    *,
    policy: Mapping[str, Any] | None = None,
    controller: reask.DegradationController | None = None,
    descriptor: SpecificationPackageDescriptor | None = None,
) -> LedgerBatchResult:
    """执行完整 S2 + S3 开票记录识别与校验。"""
    workbooks = (
        invoice_workbooks.invoice_workbooks
        if isinstance(invoice_workbooks, BatchFacts)
        else tuple(invoice_workbooks)
    )
    policy_obj = policy or load_policy()
    max_attempts = int(policy_obj.get("reask_max_attempts", 2))
    ctrl = controller or reask.DegradationController(reask.WaitPolicy(max_attempts=max_attempts))
    desc = descriptor or _default_descriptor()
    shared_prompt, s2_prompt, s3_prompt = load_ledger_prompts()

    all_structures: list[SheetStructure] = []
    all_selected: list[SelectedRowLocation] = []
    all_non_upper: list[NonUppercaseMarker] = []
    all_records: list[LedgerRecord] = []
    all_shared: list[SharedAmountGroup] = []
    all_unassigned: list[UnassignedLedgerRow] = []
    all_notices: list[dict[str, Any]] = []
    s2_diags: list[dict[str, Any]] = []
    s3_diags: list[dict[str, Any]] = []
    s2_calls = 0
    s3_calls = 0

    # --- S2: 每本工作簿 1 次调用 ---
    t_s2_start = time.monotonic()
    wb_structures: dict[str, dict[str, SheetStructure]] = {}
    wb_selected: dict[str, list[SelectedRowLocation]] = {}

    for wb in workbooks:
        if wb.error_code or not any(ws.non_empty_rows for ws in wb.worksheets):
            continue
        parsed_sheets, selected, non_upper, s2_findings, calls, s2_diag = _run_s2_workbook(
            wb,
            ai_service=ai_service,
            descriptor=desc,
            shared_prompt=shared_prompt,
            s2_prompt=s2_prompt,
            policy=policy_obj,
            controller=ctrl,
        )
        s2_calls += calls
        s2_diags.append(s2_diag)
        wb_structures[wb.source_name] = parsed_sheets
        wb_selected[wb.source_name] = selected
        all_structures.extend(parsed_sheets.values())
        all_selected.extend(selected)
        all_non_upper.extend(non_upper)
        if s2_findings:
            all_notices.append(
                _build_notice(
                    level="important",
                    category="recognition",
                    kind="uncertain",
                    title=f"{wb.source_name}待处理栏核对异常"[:20],
                    message="；".join(f.message for f in s2_findings)[:235],
                    effect=f"《{wb_facts_name(wb)}》重判后仍存在未被已识别待处理栏覆盖的大写 Y 或结构问题。",
                    action="请检查开票记录工作表的待处理栏表头和 Y 标记位置后重跑。",
                    sources=[{"file": wb.source_name}],
                    group_key=f"c5_s2_unresolved:{wb.source_name}",
                )
            )
    s2_seconds = round(time.monotonic() - t_s2_start, 3)

    if all_non_upper:
        all_notices.append(_non_upper_y_notice(all_non_upper))

    # 全批 0 个 Y 行：直接返回零选中阻断状态（0 次 S3 调用）
    if not all_selected:
        block_reason = "本批开票记录未选中任何待处理行（需在待处理栏标大写 Y）"
        all_notices.insert(
            0,
            _build_notice(
                level="important",
                category="supplement",
                kind="missing",
                title="本批没有标Y的记录",
                message="开票记录表中未找到去掉空白后为大写“Y”的待处理行。",
                effect="本次未生成购销合同与送货单，已有正式输出保持不变，已保留检查报告。",
                action="请在开票记录待处理栏把需要处理的行标为大写“Y”后重新运行。",
                sources=[{"file": wb.source_name} for wb in workbooks] or [{"file": "开票记录"}],
                affected_files=[],
                group_key="no_uppercase_y_selected",
            ),
        )
        return LedgerBatchResult(
            workbook_structures=tuple(all_structures),
            selected_rows=(),
            non_uppercase_y_markers=tuple(all_non_upper),
            records=(),
            shared_amounts=(),
            unassigned=(),
            notices=tuple(all_notices),
            blocked=True,
            block_reason=block_reason,
            stage_seconds={"S2": s2_seconds, "S3": 0.0},
            provider_calls={"S2": s2_calls, "S3": 0},
            diagnostics={"s2": s2_diags, "s3": [], "controller": ctrl.to_dict()},
        )

    # --- S3: 每个含 Y 行的工作表 1 次调用 ---
    t_s3_start = time.monotonic()
    for wb in workbooks:
        sel_list = wb_selected.get(wb.source_name, [])
        if not sel_list:
            continue
        by_sheet: dict[str, list[SelectedRowLocation]] = {}
        for sel in sel_list:
            by_sheet.setdefault(sel.sheet, []).append(sel)
        for sname, sheet_selected in by_sheet.items():
            ws = wb.get_worksheet(sname)
            struct = wb_structures[wb.source_name].get(sname)
            if ws is None or struct is None:
                continue
            recs, shared_grps, unass, sheet_notices, calls, s3_diag = _run_s3_worksheet(
                wb,
                ws,
                struct,
                sheet_selected,
                ai_service=ai_service,
                descriptor=desc,
                shared_prompt=shared_prompt,
                s3_prompt=s3_prompt,
                policy=policy_obj,
                controller=ctrl,
            )
            s3_calls += calls
            s3_diags.append(s3_diag)
            all_records.extend(recs)
            all_shared.extend(shared_grps)
            all_unassigned.extend(unass)
            all_notices.extend(sheet_notices)
    s3_seconds = round(time.monotonic() - t_s3_start, 3)

    return LedgerBatchResult(
        workbook_structures=tuple(all_structures),
        selected_rows=tuple(all_selected),
        non_uppercase_y_markers=tuple(all_non_upper),
        records=tuple(all_records),
        shared_amounts=tuple(all_shared),
        unassigned=tuple(all_unassigned),
        notices=tuple(all_notices),
        blocked=False,
        block_reason=None,
        stage_seconds={"S2": s2_seconds, "S3": s3_seconds},
        provider_calls={"S2": s2_calls, "S3": s3_calls},
        diagnostics={"s2": s2_diags, "s3": s3_diags, "controller": ctrl.to_dict()},
    )


def wb_facts_name(wb: WorkbookFacts) -> str:
    return wb.source_name


def ledger_eval_fields(result_or_diagnostics: LedgerBatchResult | Mapping[str, Any]) -> dict[str, evaluation.FieldResult]:
    """将 S2+S3 结果（或 machine_diagnostics['ledger']）投影为 eval_runner 计分字段。"""
    data = (
        result_or_diagnostics.to_dict()
        if isinstance(result_or_diagnostics, LedgerBatchResult)
        else dict(result_or_diagnostics.get("ledger", result_or_diagnostics))
    )
    shared_by_id = {
        g["shared_id"]: g for g in data.get("shared_amounts") or [] if isinstance(g, Mapping)
    }
    fields: dict[str, evaluation.FieldResult] = {}
    for rec in data.get("records") or []:
        prefix = f"{rec['source_name']}!{rec['sheet']}!{rec['row']}"
        c_obj = rec["contract_no"]
        c_status = _STATE_TO_EVAL.get(c_obj.get("state", "缺失"), "missing")
        fields[f"{prefix}.contract_no"] = evaluation.FieldResult(c_obj.get("value"), c_status)
        fields[f"{prefix}.contract_source_mode"] = evaluation.FieldResult(rec.get("contract_source_mode"), c_status)
        fields[f"{prefix}.contract_anchor"] = evaluation.FieldResult(rec.get("contract_anchor_cell"), c_status)

        f_obj = rec["factory"]
        fields[f"{prefix}.factory"] = evaluation.FieldResult(
            f_obj.get("value"),
            _STATE_TO_EVAL.get(f_obj.get("state", "缺失"), "missing"),
        )
        p_obj = rec["product_name"]
        fields[f"{prefix}.product_name"] = evaluation.FieldResult(
            p_obj.get("value"),
            _STATE_TO_EVAL.get(p_obj.get("state", "缺失"), "missing"),
        )

        q_items = rec.get("quantity_items") or []
        q_states = [_STATE_TO_EVAL.get(q.get("state", "缺失"), "missing") for q in q_items]
        q_overall = "missing" if not q_items else ("review" if any(s != "passed" for s in q_states) else "passed")
        if len(q_items) == 1:
            q0 = q_items[0]
            q_summary = f"{q0.get('quantity_text') or ''}:{q0.get('unit') or ''}" if q0.get("unit") else (q0.get("quantity_text") or "")
        else:
            q_summary = "|".join(
                f"{q.get('product_name') or ''}:{q.get('quantity_text') or ''}:{q.get('unit') or ''}"
                for q in q_items
            )
        fields[f"{prefix}.quantity_items"] = evaluation.FieldResult(q_summary or None, q_overall)
        fields[f"{prefix}.quantity_item_count"] = evaluation.FieldResult(str(len(q_items)), q_overall)

        a_obj = rec["amount"]
        a_scope = rec.get("amount_scope") or "missing"
        a_range = rec.get("amount_scope_range") or ""
        shared_id = rec.get("amount_shared_id")
        shared_grp = shared_by_id.get(shared_id) if shared_id else None

        if a_scope == "single":
            a_val = a_obj.get("value")
            a_status = _STATE_TO_EVAL.get(a_obj.get("state", "缺失"), "missing")
        elif shared_grp is not None:
            a_val = shared_grp.get("raw_value_text") if shared_grp.get("is_fully_selected") else None
            a_status = "passed" if shared_grp.get("is_fully_selected") else "missing"
        else:
            a_val = None
            a_status = "missing"

        fields[f"{prefix}.amount"] = evaluation.FieldResult(None if a_val is None else str(a_val), a_status)
        fields[f"{prefix}.amount_scope"] = evaluation.FieldResult(
            f"{a_scope}:{a_range}" if a_range else a_scope,
            "passed" if (a_scope != "shared" or (shared_grp and shared_grp.get("is_fully_selected"))) else "missing",
        )

    for u in data.get("unassigned") or []:
        prefix = f"{u['source_name']}!{u['sheet']}!{u['row']}"
        fields[f"{prefix}.contract_no"] = evaluation.FieldResult(None, "missing")
        fields[f"{prefix}.amount"] = evaluation.FieldResult(None, "missing")
    return fields
