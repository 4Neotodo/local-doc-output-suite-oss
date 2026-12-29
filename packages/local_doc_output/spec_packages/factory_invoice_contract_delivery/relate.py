"""S5 业务关联模块：基础档中性解析、按合同号并发关联及 C2/C8/C13 校验与有界重问。

职责边界（依据 AGENTS.md §14–16 与开发方案第 2、6 节）：
1. 完整读取公司基础档（company_master）与工厂基础档（factory_master）全部工作表与全部列
   （含隐藏列 G–L 及 M 列独立货源地），绝不按 A:K 裁剪，过滤“看订单”等来源占位词；
2. 对 S4 报关单执行基于 SHA-256 的副本去重与跨文件版本差异检测（C8）；
3. 按合同协议号并发调用模型完成 S5 关联（每合同号 1 次首判 + 最多 2 次定向重问）；
4. 程序执行 C1（基础档单元格回读）、C2（证据位置门禁）、C8（同报关项不跨组复用/防重）
   与 C13（供方同法人行及产品级货源地/同简称多法人歧义不猜选）校验，仍违规则留空或列候选并发提示。
"""
from __future__ import annotations

import copy
import json
import re
import time
import unicodedata
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Mapping, Sequence

from openpyxl.utils.cell import column_index_from_string

from local_doc_output.ai_structuring import (
    AIInvocationError,
    AITextRequest,
    AITextResponse,
    AITextService,
    StructuredResultError,
    structure_business_input,
)
from local_doc_output.extraction import evidence, reask, replay
from local_doc_output.phase_b.errors import request_diagnostic_context
from local_doc_output.source_materials import AITextMaterial
from local_doc_output.spec_packages import SpecificationPackageDescriptor

from .candidate import make_evidence, make_field_value
from .declarations import DeclarationBatchResult, DeclarationItem, ExtractedDeclaration
from .facts import BatchFacts, CellFact, WorkbookFacts, WorksheetFacts, load_policy
from .ledger import (
    LedgerBatchResult,
    LedgerRecord,
    QuantitySubItem,
    SheetStructure,
    TableBlockLayout,
)
from .notice_adapter import build_catalog_notice

PROMPT_PATH = Path(__file__).with_name("prompt_relate.txt")

_COORD_RE = re.compile(r"^\$?([A-Z]{1,3})\$?([1-9][0-9]*)$")
_RANGE_RE = re.compile(r"^\$?([A-Z]{1,3})\$?([1-9][0-9]*):\$?([A-Z]{1,3})\$?([1-9][0-9]*)$")

_PLACEHOLDER_LITERALS = frozenset(
    {
        "看订单",
        "见订单",
        "按订单",
        "详见订单",
        "按客户订单",
        "不确定",
        "待定",
        "待确认",
        "暂无",
        "无",
        "-",
        "/",
        "\\",
        "—",
    }
)
_INVALID_BUYER_LOCATION_TOKENS = (
    "境内发货人",
    "发货人",
    "代理",
    "申报单位",
    "报关行",
    "文件名",
    "工作表",
    "sheet",
)

_DEFAULT_DESCRIPTOR = SpecificationPackageDescriptor(
    contract_version=1,
    package_id="factory_invoice_contract_delivery",
    package_version="0.2.0",
    display_name="购销合同和送货单（工厂开票）",
    required_kernel_capabilities=("ai.text.generate",),
    provided_business_capabilities=("factory-invoice.contract-and-delivery",),
)


# ---------------------------------------------------------------------------
# 通用文本与坐标工具
# ---------------------------------------------------------------------------


def _norm_text(value: object) -> str:
    if value is None:
        return ""
    text = unicodedata.normalize("NFKC", str(value))
    return re.sub(r"\s+", "", text).casefold()


def _norm_contract(value: object) -> str:
    return _norm_text(value)


def _alnum_core(value: object) -> str:
    return re.sub(r"[^A-Za-z0-9\u4e00-\u9fff]+", "", _norm_text(value))


def is_placeholder_text(value: object) -> bool:
    """判断是否为“看订单”“不确定”等来源占位词（绝不能充当型号或货源地）。"""
    if value is None:
        return True
    raw = unicodedata.normalize("NFKC", str(value)).strip()
    if not raw:
        return True
    cleaned = re.sub(r"[\s:：()（）【】\[\]]+", "", raw).casefold()
    return cleaned in _PLACEHOLDER_LITERALS or any(
        cleaned == p or cleaned.startswith(p) for p in ("看订单", "见订单", "按订单", "详见订单")
    )


def _canonical_coord(coord: object) -> str | None:
    if not isinstance(coord, str):
        return None
    m = _COORD_RE.fullmatch(coord.strip().upper())
    return f"{m.group(1)}{int(m.group(2))}" if m else None


def _parse_coord(coord: object) -> tuple[str, int] | None:
    if not isinstance(coord, str):
        return None
    m = _COORD_RE.fullmatch(coord.strip().upper())
    return (m.group(1), int(m.group(2))) if m else None


def _cell_row_span(ws: WorksheetFacts, coord: str) -> tuple[int, int]:
    """返回单元格（含纵向合并区域）覆盖的起止行号。"""
    parsed = _parse_coord(coord)
    if parsed is None:
        return (0, 0)
    col_idx = column_index_from_string(parsed[0])
    row = parsed[1]
    for rng in ws.merged_ranges:
        m = _RANGE_RE.fullmatch(rng.upper())
        if not m:
            continue
        c1 = column_index_from_string(m.group(1))
        r1 = int(m.group(2))
        c2 = column_index_from_string(m.group(3))
        r2 = int(m.group(4))
        if c1 <= col_idx <= c2 and r1 <= row <= r2:
            return (r1, r2)
    return (row, row)


def _same_entity_row(ws: WorksheetFacts, coord_a: str, coord_b: str) -> bool:
    """检查两个坐标是否属于同一数据行（含合并区域行交集）。"""
    span_a = _cell_row_span(ws, coord_a)
    span_b = _cell_row_span(ws, coord_b)
    if span_a == (0, 0) or span_b == (0, 0):
        return False
    return max(span_a[0], span_b[0]) <= min(span_a[1], span_b[1])


def _read_cell_matches(cell: CellFact | None, claimed: object) -> bool:
    if cell is None or cell.value_source == "缺失":
        return False
    wanted = evidence.normalize_text(claimed)
    if not wanted:
        return False
    candidates = [cell.display_text]
    if cell.raw_lexeme is not None:
        candidates.append(cell.raw_lexeme)
    return any(wanted in evidence.normalize_text(txt) for txt in candidates if txt)


# ---------------------------------------------------------------------------
# 基础档中性解析数据结构与解析器（保留全列含隐藏列与 M+ 列，绝不裁剪 A:K）
# ---------------------------------------------------------------------------


@dataclass(frozen=True, slots=True)
class MasterCellView:
    """基础档单个非空（或合并展开）单元格视图。"""

    coordinate: str
    anchor_coordinate: str
    row: int
    column_letter: str
    column_index: int
    raw_text: str
    clean_value: str | None
    is_hidden: bool
    is_placeholder: bool


@dataclass(frozen=True, slots=True)
class MasterRowView:
    """基础档单行完整单元格视图（按列序保留全部列）。"""

    source_name: str
    sheet: str
    row: int
    cells: Mapping[str, MasterCellView]  # col_letter -> MasterCellView

    def non_empty_values(self) -> tuple[str, ...]:
        return tuple(c.clean_value for c in self.cells.values() if c.clean_value)


@dataclass(frozen=True, slots=True)
class MasterSheetView:
    """基础档单个工作表的中性结构视图。"""

    source_name: str
    sheet: str
    hidden_columns: tuple[str, ...]
    max_column_index: int
    rows: tuple[MasterRowView, ...]


@dataclass(frozen=True, slots=True)
class MasterIndex:
    """公司或工厂基础档整批中性索引（支持 C1 精确回读与无硬编码检索）。"""

    kind: str  # company_master | factory_master
    workbooks: Mapping[str, WorkbookFacts]
    sheets: tuple[MasterSheetView, ...]

    def read_cell(self, source_name: str, sheet: str, coord: str) -> CellFact | None:
        wb = self.workbooks.get(source_name)
        if wb is None:
            return None
        return wb.read_cell(sheet, coord)

    def get_worksheet(self, source_name: str, sheet: str) -> WorksheetFacts | None:
        wb = self.workbooks.get(source_name)
        return wb.get_worksheet(sheet) if wb is not None else None


def parse_master_workbooks(
    workbooks: Sequence[WorkbookFacts],
    *,
    kind: str,
) -> MasterIndex:
    """中性解析公司或工厂基础档全部工作表与全部列（含隐藏列及 M+ 列）。"""
    wb_map: dict[str, WorkbookFacts] = {}
    sheet_views: list[MasterSheetView] = []

    for wb in workbooks:
        if wb.error_code:
            continue
        wb_map[wb.source_name] = wb
        for ws in wb.worksheets:
            if not ws.non_empty_rows:
                continue
            hidden_set = set(ws.hidden_columns)

            # 收集每个数据行上的显式单元格和合并子格
            rows_cells: dict[int, dict[str, MasterCellView]] = {}
            max_col_idx = 0

            def _put_cell(row_no: int, col_letter: str, col_idx: int, coord: str, anchor: CellFact) -> None:
                nonlocal max_col_idx
                max_col_idx = max(max_col_idx, col_idx)
                raw_txt = anchor.display_text.strip()
                if not raw_txt:
                    return
                placeholder = is_placeholder_text(raw_txt)
                rows_cells.setdefault(row_no, {})[col_letter] = MasterCellView(
                    coordinate=coord,
                    anchor_coordinate=anchor.coordinate,
                    row=row_no,
                    column_letter=col_letter,
                    column_index=col_idx,
                    raw_text=raw_txt,
                    clean_value=None if placeholder else raw_txt,
                    is_hidden=col_letter in hidden_set or anchor.hidden_column,
                    is_placeholder=placeholder,
                )

            for cell in sorted(ws.cells.values(), key=lambda c: (c.row, c.column)):
                _put_cell(cell.row, cell.column_letter, cell.column, cell.coordinate, cell)

            for child_coord, anchor_coord in ws.merged_anchors.items():
                parsed_child = _parse_coord(child_coord)
                if parsed_child is None:
                    continue
                col_letter, row_no = parsed_child
                if col_letter in rows_cells.get(row_no, {}):
                    continue
                anchor_cell = ws.cells.get(anchor_coord)
                if anchor_cell is None or not anchor_cell.display_text.strip():
                    continue
                _put_cell(row_no, col_letter, column_index_from_string(col_letter), child_coord, anchor_cell)

            row_views = tuple(
                MasterRowView(
                    source_name=wb.source_name,
                    sheet=ws.worksheet_name,
                    row=r_no,
                    cells={
                        k: v
                        for k, v in sorted(rows_cells[r_no].items(), key=lambda kv: kv[1].column_index)
                    },
                )
                for r_no in sorted(rows_cells)
                if rows_cells[r_no]
            )
            sheet_views.append(
                MasterSheetView(
                    source_name=wb.source_name,
                    sheet=ws.worksheet_name,
                    hidden_columns=ws.hidden_columns,
                    max_column_index=max_col_idx,
                    rows=row_views,
                )
            )

    return MasterIndex(kind=kind, workbooks=wb_map, sheets=tuple(sheet_views))


def serialize_master_index_for_model(index: MasterIndex) -> str:
    """将基础档中性索引序列化为带完整格坐标与隐藏/占位标注的模型输入文本。"""
    if not index.sheets:
        label = "公司开票信息表" if index.kind == "company_master" else "工厂开票信息表"
        return f"【{label}】未提供或工作簿为空"

    label = "公司开票信息表（company_master）" if index.kind == "company_master" else "工厂开票信息表（factory_master，含全部列及隐藏列）"
    lines: list[str] = [f"=== {label} ==="]
    for sv in index.sheets:
        hidden_info = f" | 隐藏列: {','.join(sv.hidden_columns)}" if sv.hidden_columns else ""
        lines.append(f"FILE {json.dumps(sv.source_name, ensure_ascii=False)} | SHEET {json.dumps(sv.sheet, ensure_ascii=False)}{hidden_info}")
        for rv in sv.rows:
            cell_parts: list[str] = []
            for cv in rv.cells.values():
                tags: list[str] = []
                if cv.is_hidden:
                    tags.append("隐藏")
                if cv.is_placeholder:
                    tags.append("来源占位")
                if cv.anchor_coordinate != cv.coordinate:
                    tags.append(f"合并自{cv.anchor_coordinate}")
                tag_str = f"[{','.join(tags)}]" if tags else ""
                cell_parts.append(f"{cv.coordinate}{tag_str}({json.dumps(cv.raw_text, ensure_ascii=False)})")
            lines.append(f"ROW {rv.row}: " + " | ".join(cell_parts))
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# S5 结果数据结构
# ---------------------------------------------------------------------------


@dataclass(frozen=True, slots=True)
class SupplierMatch:
    """供方工厂基础档匹配结果（含同简称多法人候选）。"""

    short_name: str
    status: str  # matched | missing | ambiguous
    name: dict[str, Any]
    address: dict[str, Any]
    candidates: tuple[dict[str, Any], ...] = ()
    reason: str = ""
    lookup_sources: tuple[dict[str, str], ...] = ()

    def to_dict(self) -> dict[str, Any]:
        payload: dict[str, Any] = {
            "short_name": self.short_name,
            "status": self.status,
            "name": self.name,
            "address": self.address,
            "reason": self.reason,
        }
        if self.candidates:
            payload["candidates"] = [dict(c) for c in self.candidates]
        return payload


@dataclass(frozen=True, slots=True)
class BuyerMatch:
    """需方公司匹配结果（C2 要求双证据：报关生产销售单位 + 公司基础档）。"""

    status: str  # matched | missing | conflict
    name: dict[str, Any]
    address: dict[str, Any]
    declaration_buyer_text: str | None = None
    reason: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "status": self.status,
            "name": self.name,
            "address": self.address,
            "declaration_buyer_text": self.declaration_buyer_text,
            "reason": self.reason,
        }


@dataclass(frozen=True, slots=True)
class MatchedLedgerRef:
    """指向单条开票记录（及复合数量拆解子项序号）的引用。"""

    source_name: str
    sheet: str
    row: int
    quantity_item_index: int = 1

    def key(self) -> tuple[str, str, int, int]:
        return (self.source_name, self.sheet, self.row, self.quantity_item_index)

    def to_dict(self) -> dict[str, Any]:
        return {
            "source_name": self.source_name,
            "sheet": self.sheet,
            "row": self.row,
            "quantity_item_index": self.quantity_item_index,
        }


@dataclass(frozen=True, slots=True)
class RelatedLineMatch:
    """单个合同组内一条已匹配报关商品项及其来源开票记录与工厂产品证据。"""

    declaration_id: str
    declaration_source_name: str
    declaration_sha256: str
    page: int
    item_no: int
    region: str | None
    declaration_item: DeclarationItem
    ledger_refs: tuple[MatchedLedgerRef, ...]
    master_origin: dict[str, Any]
    master_unit: dict[str, Any] | None = None
    rejected_item_fields: tuple[str, ...] = ()
    conflicted_item_fields: tuple[str, ...] = ()
    reason: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "declaration_id": self.declaration_id,
            "declaration_source_name": self.declaration_source_name,
            "declaration_sha256": self.declaration_sha256,
            "page": self.page,
            "item_no": self.item_no,
            "region": self.region,
            "declaration_item": self.declaration_item.to_dict(),
            "ledger_refs": [r.to_dict() for r in self.ledger_refs],
            "master_origin": self.master_origin,
            "master_unit": self.master_unit,
            "rejected_item_fields": list(self.rejected_item_fields),
            "conflicted_item_fields": list(self.conflicted_item_fields),
            "reason": self.reason,
        }


@dataclass(frozen=True, slots=True)
class RelatedContractGroup:
    """S5 输出的单个（合同 + 工厂）关联组。"""

    contract_key: str
    contract_no: dict[str, Any]
    declaration_date: dict[str, Any]
    supplier: SupplierMatch
    buyer: BuyerMatch
    lines: tuple[RelatedLineMatch, ...]
    declaration_sources: tuple[str, ...] = ()
    has_version_conflict: bool = False
    pending_items: dict[tuple[str, str, int], list[str]] = field(default_factory=dict)

    def to_dict(self) -> dict[str, Any]:
        return {
            "contract_key": self.contract_key,
            "contract_no": self.contract_no,
            "declaration_date": self.declaration_date,
            "supplier": self.supplier.to_dict(),
            "buyer": self.buyer.to_dict(),
            "lines": [line.to_dict() for line in self.lines],
            "declaration_sources": list(self.declaration_sources),
            "has_version_conflict": self.has_version_conflict,
        }


@dataclass(frozen=True, slots=True)
class RelateUnassignedItem:
    """S5 中未能归入可用合同组的开票记录。"""

    source_name: str
    sheet: str
    row: int
    cell: str | None
    contract_no: str | None
    factory: str | None
    product_name: str | None
    reason: str
    candidates: tuple[dict[str, Any], ...] = ()
    factory_uncertain: bool = False

    def to_candidate_dict(self) -> dict[str, Any]:
        payload: dict[str, Any] = {
            "source_name": self.source_name,
            "sheet": self.sheet,
            "row": self.row,
            "cell": self.cell,
            "contract_no": self.contract_no,
            "factory": self.factory,
            "product_name": self.product_name,
            "reason": self.reason,
        }
        if self.candidates:
            payload["candidates"] = [dict(c) for c in self.candidates]
        return payload

    def to_dict(self) -> dict[str, Any]:
        payload = self.to_candidate_dict()
        payload["factory_uncertain"] = self.factory_uncertain
        return payload


@dataclass(frozen=True, slots=True)
class RelateBatchResult:
    """S5 关联步骤整批输出。"""

    groups: tuple[RelatedContractGroup, ...]
    unassigned: tuple[RelateUnassignedItem, ...]
    notices: tuple[dict[str, Any], ...]
    provider_calls: int
    elapsed_seconds: float
    blocked: bool = False
    block_reason: str | None = None
    duplicate_sha_sources: tuple[tuple[str, tuple[str, ...]], ...] = ()
    diagnostics: Mapping[str, Any] = field(default_factory=dict)

    def to_dict(self) -> dict[str, Any]:
        return {
            "groups": [g.to_dict() for g in self.groups],
            "unassigned": [u.to_candidate_dict() for u in self.unassigned],
            "notices": [dict(n) for n in self.notices],
            "provider_calls": self.provider_calls,
            "elapsed_seconds": round(self.elapsed_seconds, 3),
            "blocked": self.blocked,
            "block_reason": self.block_reason,
            "duplicate_sha_sources": [
                {"sha256": sha, "sources": list(names)}
                for sha, names in self.duplicate_sha_sources
            ],
            "diagnostics": dict(self.diagnostics),
        }


# ---------------------------------------------------------------------------
# 提示词加载与模型调用封装
# ---------------------------------------------------------------------------


def load_relate_prompt(prompt_path: Path | None = None) -> str:
    return (prompt_path or PROMPT_PATH).read_text(encoding="utf-8")


def _normalize_reasoning_effort(value: object) -> str | None:
    return value if value in ("low", "high", "max") else None


def _normalize_thinking_policy(value: object) -> str | None:
    return "disabled" if value == "disabled" else None


def _parse_json_object(content: str) -> dict[str, Any]:
    text = (content or "").strip()
    if text.startswith("```"):
        text = re.sub(r"^```(?:json)?\s*", "", text, flags=re.IGNORECASE)
        text = re.sub(r"\s*```\s*$", "", text).strip()
    start = text.find("{")
    if start < 0:
        raise ValueError("S5 模型返回未包含顶层 JSON 对象")
    parsed, _ = json.JSONDecoder(parse_float=str).raw_decode(text[start:])
    if not isinstance(parsed, dict):
        raise ValueError("S5 模型返回顶层必须为 JSON 对象")
    # 兼容 gateway {"type":"json_object","content"/"value":...} 封装
    if parsed.get("type") == "json_object" and "groups" not in parsed:
        inner = parsed.get("content") if parsed.get("content") is not None else parsed.get("value")
        if isinstance(inner, dict):
            return inner
        if isinstance(inner, str) and inner.strip():
            return _parse_json_object(inner)
    return parsed


class _RelateStepPackage:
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
        self.last_response = ""

    def build_ai_request(self, source_materials: tuple[AITextMaterial, ...]) -> AITextRequest:
        effort = _normalize_reasoning_effort(self.stage_cfg.get("reasoning_effort"))
        thinking = _normalize_thinking_policy(self.stage_cfg.get("thinking_policy"))
        timeout = self.stage_cfg.get("timeout_seconds")
        deadline: float | None = None
        if self.call_mode is not None:
            effort, thinking = self.call_mode.apply(effort, thinking)
            if self.call_mode.wait_seconds is not None:
                timeout = float(self.call_mode.wait_seconds)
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
        self.last_response = response.content
        return _parse_json_object(response.content)


def _invoke_relate_step(
    ai_service: AITextService,
    descriptor: SpecificationPackageDescriptor,
    *,
    contract_key: str,
    stage_label: str,
    prompt_text: str,
    material_text: str,
    stage_cfg: Mapping[str, Any],
    call_mode: reask.CallMode | None,
) -> tuple[dict[str, Any], str]:
    pkg = _RelateStepPackage(descriptor, prompt_text=prompt_text, stage_cfg=stage_cfg, call_mode=call_mode)
    material = AITextMaterial(source_name=f"contract:{contract_key}", content=material_text)
    with request_diagnostic_context(source_names=(contract_key,), stage=stage_label, group_id=f"s5:{contract_key}"):
        parsed = structure_business_input(pkg, ai_service, (material,))
    return parsed, pkg.last_response


# ---------------------------------------------------------------------------
# C8 报关单去重与跨版本实质差异检测
# ---------------------------------------------------------------------------


def _deduplicate_declarations_by_sha(
    declarations: Sequence[ExtractedDeclaration],
    upstream_dup_shas: Sequence[tuple[str, tuple[str, ...]]] = (),
) -> tuple[tuple[ExtractedDeclaration, ...], tuple[tuple[str, tuple[str, ...]], ...]]:
    """按 SHA-256 对报关单文件去重（同一文件多页多份报关保留，不同文件名同哈希只计一次）。"""
    sha_sources: dict[str, list[str]] = {}
    for sha, names in upstream_dup_shas:
        bucket = sha_sources.setdefault(sha, [])
        for name in names:
            if name not in bucket:
                bucket.append(name)

    kept_source_by_sha: dict[str, str] = {}
    kept_decls: list[ExtractedDeclaration] = []
    seen_ids: set[tuple[str, str]] = set()

    for decl in declarations:
        sha = decl.sha256 or decl.source_name
        bucket = sha_sources.setdefault(sha, [])
        if decl.source_name not in bucket:
            bucket.append(decl.source_name)
        first_source = kept_source_by_sha.setdefault(sha, decl.source_name)
        if decl.source_name != first_source:
            continue
        key = (sha, decl.declaration_id)
        if key in seen_ids:
            continue
        seen_ids.add(key)
        kept_decls.append(decl)

    duplicates = tuple((sha, tuple(names)) for sha, names in sha_sources.items() if len(names) > 1)
    return tuple(kept_decls), duplicates


def _detect_declaration_differences(decls: Sequence[ExtractedDeclaration]) -> list[dict[str, Any]]:
    """比较同一合同下多份不同 SHA 报关单的实质业务差异。"""
    if len(decls) < 2:
        return []
    base = decls[0]
    diffs: list[dict[str, Any]] = []
    for other in decls[1:]:
        d1 = base.declaration_date.get("value")
        d2 = other.declaration_date.get("value")
        if _norm_text(d1) != _norm_text(d2):
            diffs.append(
                {
                    "field": "declaration_date",
                    "first_source": f"{base.source_name} 申报日期",
                    "first_value": str(d1 or "缺失"),
                    "second_source": f"{other.source_name} 申报日期",
                    "second_value": str(d2 or "缺失"),
                }
            )
        b1 = base.buyer_unit.get("value")
        b2 = other.buyer_unit.get("value")
        if _norm_text(b1) != _norm_text(b2):
            diffs.append(
                {
                    "field": "buyer_unit",
                    "first_source": f"{base.source_name} 生产销售单位",
                    "first_value": str(b1 or "缺失"),
                    "second_source": f"{other.source_name} 生产销售单位",
                    "second_value": str(b2 or "缺失"),
                }
            )
        items1 = {it.item_no: it for it in base.items}
        items2 = {it.item_no: it for it in other.items}
        for item_no in sorted(set(items1) | set(items2)):
            it1 = items1.get(item_no)
            it2 = items2.get(item_no)
            if it1 is None or it2 is None:
                diffs.append(
                    {
                        "field": f"item_{item_no}",
                        "first_source": f"{base.source_name} 第{item_no}项",
                        "first_value": it1.product_name.get("value") if it1 else "无此项",
                        "second_source": f"{other.source_name} 第{item_no}项",
                        "second_value": it2.product_name.get("value") if it2 else "无此项",
                    }
                )
                continue
            for fname, cname in (
                ("product_name", "品名"),
                ("specification", "规格型号"),
                ("unit", "成交单位"),
                ("quantity", "成交数量"),
                ("origin", "境内货源地"),
                ("declared_amount", "报关总价"),
                ("currency", "币制"),
            ):
                v1 = getattr(it1, fname).get("value")
                v2 = getattr(it2, fname).get("value")
                if _norm_text(v1) != _norm_text(v2):
                    diffs.append(
                        {
                            "field": f"item_{item_no}.{fname}",
                            "first_source": f"{base.source_name} 第{item_no}项{cname}",
                            "first_value": str(v1 if v1 is not None else "空"),
                            "second_source": f"{other.source_name} 第{item_no}项{cname}",
                            "second_value": str(v2 if v2 is not None else "空"),
                        }
                    )
    return diffs


def _match_candidate_declarations(
    contract_display: str,
    declarations: Sequence[ExtractedDeclaration],
) -> tuple[ExtractedDeclaration, ...]:
    target_norm = _norm_contract(contract_display)
    target_core = _alnum_core(contract_display)
    exact: list[ExtractedDeclaration] = []
    fuzzy_or_missing: list[ExtractedDeclaration] = []

    for decl in declarations:
        cval = decl.contract_no.get("value")
        if cval is None or not str(cval).strip():
            fuzzy_or_missing.append(decl)
            continue
        if _norm_contract(cval) == target_norm:
            exact.append(decl)
        elif target_core and _alnum_core(cval) == target_core:
            fuzzy_or_missing.append(decl)

    if exact:
        return tuple(exact)
    return tuple(fuzzy_or_missing)


# ---------------------------------------------------------------------------
# C13 工厂基础档多法人歧义识别辅助（完全中性、无列位硬编码）
# ---------------------------------------------------------------------------


@dataclass(frozen=True, slots=True)
class _SupplierRow:
    source_name: str
    sheet: str
    name: CellFact
    address: CellFact | None

    @property
    def position(self) -> tuple[str, str, str]:
        return self.source_name, self.sheet, self.name.coordinate

    @property
    def identity(self) -> tuple[str, str]:
        return _norm_text(self.name.display_text), _norm_text(self.address.display_text if self.address else "")

    def as_candidate(self) -> dict[str, Any]:
        cells = (self.name, self.address) if self.address else (self.name,)
        return {
            "name": self.name.display_text,
            "address": self.address.display_text if self.address else None,
            "evidence": [
                make_evidence(self.source_name, f"{self.sheet}!{cell.coordinate}", cell.display_text, "已核对")
                for cell in cells
            ],
        }


def _whole_supplier_cell_matches(cell: CellFact | None, claimed: object) -> bool:
    return (
        cell is not None and cell.value_source != "缺失"
        and not is_placeholder_text(claimed) and _norm_text(cell.display_text) == _norm_text(claimed)
    )


def _read_supplier_row(
    index: MasterIndex,
    claim: Mapping[str, Any],
    *,
    source_name: str = "",
    sheet: str = "",
) -> _SupplierRow | None:
    source_name = str(claim.get("source_name") or source_name).strip()
    sheet = str(claim.get("sheet") or sheet).strip()
    ws = index.get_worksheet(source_name, sheet)
    name_coord = _canonical_coord(claim.get("name_cell"))
    if ws is None or name_coord is None:
        return None
    name = index.read_cell(source_name, sheet, name_coord)
    claimed_name = claim.get("legal_name") or claim.get("name")
    if name is None or not _whole_supplier_cell_matches(name, claimed_name):
        return None
    address = None
    address_coord = _canonical_coord(claim.get("address_cell"))
    claimed_address = claim.get("address")
    if address_coord and not is_placeholder_text(claimed_address) and _same_entity_row(ws, name_coord, address_coord):
        fact = index.read_cell(source_name, sheet, address_coord)
        if _whole_supplier_cell_matches(fact, claimed_address):
            address = fact
    return _SupplierRow(source_name, sheet, name, address)


def _read_supplier_candidates(index: MasterIndex, supplier: Mapping[str, Any]) -> list[_SupplierRow]:
    claims = supplier.get("candidates")
    rows: list[_SupplierRow] = []
    for claim in claims if isinstance(claims, list) else ():
        if isinstance(claim, Mapping):
            row = _read_supplier_row(
                index, claim, source_name=str(supplier.get("source_name") or ""),
                sheet=str(supplier.get("sheet") or ""),
            )
            if row is not None:
                rows.append(row)
    return rows


def _matches_supplier_alias(value: object, alias: str) -> bool:
    """核对已归一化的简称与整格或完整括注，不能用法人名称中的子串绑定。"""
    text = _norm_text(value)
    if not alias or not text:
        return False
    if text == alias:
        return True
    return f"({alias})" in text


def _supplier_rows(index: MasterIndex, supplier: Mapping[str, Any], short_name: str) -> tuple[_SupplierRow, ...]:
    """按模型的名称、地址位置回读候选，并保留同一列中的相同简称。"""
    rows: dict[tuple[str, str], _SupplierRow] = {}
    selected = _read_supplier_row(index, supplier)
    if selected is not None:
        rows[selected.identity] = selected
    for row in _read_supplier_candidates(index, supplier):
        rows.setdefault(row.identity, row)

    alias = _norm_text(short_name)
    if selected is None or not alias:
        return tuple(rows.values())
    ws = index.get_worksheet(selected.source_name, selected.sheet)
    assert ws is not None
    view = next(s for s in index.sheets if s.source_name == selected.source_name and s.sheet == selected.sheet)
    alias_columns = {
        cell.column_letter
        for row in view.rows for cell in row.cells.values()
        if _matches_supplier_alias(cell.clean_value, alias)
        and _same_entity_row(ws, selected.name.coordinate, cell.coordinate)
    }
    for row in view.rows:
        if not any(_matches_supplier_alias(row.cells[col].clean_value, alias) for col in alias_columns & row.cells.keys()):
            continue
        name_view = row.cells.get(selected.name.column_letter)
        if name_view is None or not name_view.clean_value:
            continue
        address_view = row.cells.get(selected.address.column_letter) if selected.address else None
        candidate = _read_supplier_row(
            index,
            {
                "legal_name": name_view.clean_value, "name_cell": name_view.coordinate,
                "address": address_view.clean_value if address_view else None,
                "address_cell": address_view.coordinate if address_view else None,
            },
            source_name=selected.source_name, sheet=selected.sheet,
        )
        if candidate is not None:
            rows.setdefault(candidate.identity, candidate)
    return tuple(rows.values())


def _factory_default_origin_claims(group: Mapping[str, Any]) -> list[Any]:
    supplier = group.get("supplier")
    containers = (group, supplier) if isinstance(supplier, Mapping) else (group,)
    return [obj["factory_default_origin"] for obj in containers if obj.get("factory_default_origin") is not None]


def _factory_default_origin(index: MasterIndex, group: Mapping[str, Any]) -> CellFact | None:
    """组与本组供方可承载同一证据；多处引用须回读到同一个实际货源地格。"""
    origin = None
    for claim in _factory_default_origin_claims(group):
        cell = _read_factory_origin_claim(index, group, claim)
        if cell is None or (origin is not None and cell != origin):
            return None
        origin = cell
    return origin


def _read_factory_origin_claim(index: MasterIndex, group: Mapping[str, Any], claim: object) -> CellFact | None:
    supplier = group.get("supplier")
    if not isinstance(claim, Mapping) or not isinstance(supplier, Mapping) or supplier.get("status") == "ambiguous":
        return None
    source = str(supplier.get("source_name") or "")
    sheet = str(supplier.get("sheet") or "")
    ws = index.get_worksheet(source, sheet)
    anchor = _canonical_coord(claim.get("factory_cell"))
    coord = _canonical_coord(claim.get("origin_cell"))
    if ws is None or not anchor or not coord or anchor == coord or not _same_entity_row(ws, anchor, coord):
        return None
    factory = index.read_cell(source, sheet, anchor)
    origin = index.read_cell(source, sheet, coord)
    if factory is None or not _whole_supplier_cell_matches(origin, claim.get("origin_original_text")):
        return None
    if _whole_supplier_cell_matches(factory, supplier.get("legal_name")):
        return origin
    if not _matches_supplier_alias(factory.display_text, _norm_text(group.get("factory_short_name"))):
        return None
    selected = _read_supplier_row(index, supplier)
    if selected is not None and not _same_entity_row(ws, anchor, selected.name.coordinate):
        return None
    return origin


def _supplier_lookup_sources(
    index: MasterIndex, supplier: Mapping[str, Any], short_name: str,
) -> tuple[dict[str, str], ...]:
    """缺主体时指回模型引用且可回读的简称格，未定位到行时只列实际基础档。"""
    source = str(supplier.get("source_name") or "")
    sheet = str(supplier.get("sheet") or "")
    coord = _canonical_coord(supplier.get("short_name_cell"))
    if coord:
        cell = index.read_cell(source, sheet, coord)
        alias = _norm_text(short_name)
        text = _norm_text(cell.display_text) if cell is not None else ""
        if alias and (alias == text or alias in re.findall(r"\w+", text)) and cell is not None:
            return ({"file": source, "sheet": sheet, "cell_range": cell.coordinate},)
    if index.get_worksheet(source, sheet) is not None:
        return ({"file": source, "sheet": sheet},)
    return tuple({"file": name} for name in index.workbooks)


def _supplier_alias_problem(index: MasterIndex, supplier: Mapping[str, Any], short_name: str) -> str | None:
    alias = _norm_text(short_name)
    selected = _read_supplier_row(index, supplier)
    if not alias or selected is None:
        return None
    if supplier.get("short_name_cell"):
        coord = _canonical_coord(supplier["short_name_cell"])
        sheet = index.get_worksheet(selected.source_name, selected.sheet)
        cell = index.read_cell(selected.source_name, selected.sheet, coord) if coord else None
        if coord is None or cell is None or not _matches_supplier_alias(cell.display_text, alias) or (
            sheet is not None and not _same_entity_row(sheet, selected.name.coordinate, coord)
        ):
            return "所引简称格与已选法人行或简称原文不一致。"

    cited = _read_supplier_candidates(index, supplier)
    selected_sheet = (selected.source_name, selected.sheet)
    missing = []
    for view in index.sheets:
        if (view.source_name, view.sheet) == selected_sheet:
            continue
        sheet = index.get_worksheet(view.source_name, view.sheet)
        assert sheet is not None
        cited_names = [
            row.name.coordinate for row in cited
            if (row.source_name, row.sheet) == (view.source_name, view.sheet)
        ]
        for row in view.rows:
            for cell in row.cells.values():
                if _matches_supplier_alias(cell.clean_value, alias) and not any(
                    _same_entity_row(sheet, coord, cell.coordinate) for coord in cited_names
                ):
                    missing.append(f"{view.source_name}!{view.sheet}!{cell.anchor_coordinate}")
    if missing:
        return "其他工作表的同简称位置尚无对应的法人行引用：" + "、".join(dict.fromkeys(missing)) + "。"
    return None


def _supplier_distinction(
    index: MasterIndex,
    supplier: Mapping[str, Any],
    rows: Sequence[_SupplierRow],
    matched_items: Mapping[tuple[str, int], DeclarationItem],
    matched_records: Sequence[LedgerRecord],
) -> list[dict[str, Any]] | None:
    """回读模型指定的区分证据。候选缺少比较值时保留为可能。"""
    if len(rows) < 2:
        return []
    selected = _read_supplier_row(index, supplier)
    if selected is None:
        return None

    for record in matched_records:
        field = record.factory
        if _norm_text(field.get("value")) == _norm_text(selected.name.display_text):
            if field.get("state") in {"通过", "待复核"} and field.get("evidence"):
                return list(field["evidence"])

    proof = supplier.get("distinguishing_evidence")
    if not isinstance(proof, list) or not proof:
        return None
    by_position = {row.position: row for row in rows}
    possible = set(by_position)
    evidence_out: list[dict[str, Any]] = []
    for comparison in proof:
        if not isinstance(comparison, Mapping):
            return None
        item_no = comparison.get("item_no")
        item = matched_items.get((str(comparison.get("declaration_id") or ""), item_no)) if type(item_no) is int else None
        field_name = comparison.get("field")
        if item is None or field_name not in ("origin", "product_name"):
            return None
        field = getattr(item, field_name)
        declared_text = _norm_text(field.get("value"))
        quoted_text = _norm_text(comparison.get("declaration_text"))
        if not declared_text or not quoted_text or field.get("state") not in {"通过", "待复核"}:
            return None
        cited_evidence = [
            ev for ev in field.get("evidence") or ()
            if quoted_text in _norm_text(ev.get("original_text"))
        ]
        if not cited_evidence:
            return None

        cells = comparison.get("master_cells")
        if not isinstance(cells, list):
            return None
        supported: dict[tuple[str, str, str], str] = {}
        exclusion_cells: dict[tuple[str, str, str], str] = {}
        compared_positions: set[tuple[str, str, str]] = set()
        evidence_out.extend(cited_evidence)
        for citation in cells:
            if not isinstance(citation, Mapping):
                return None
            source_name = str(citation.get("source_name") or "")
            sheet = str(citation.get("sheet") or "")
            name_coord = _canonical_coord(citation.get("name_cell"))
            cell_coord = _canonical_coord(citation.get("cell"))
            ws = index.get_worksheet(source_name, sheet)
            if ws is None or name_coord is None or cell_coord is None or not _same_entity_row(ws, name_coord, cell_coord):
                return None
            name_fact = index.read_cell(source_name, sheet, name_coord)
            cell = index.read_cell(source_name, sheet, cell_coord)
            if name_fact is None or cell is None or is_placeholder_text(cell.display_text):
                return None
            position = (source_name, sheet, name_fact.coordinate)
            if position not in by_position or position in compared_positions:
                return None
            text = _norm_text(cell.display_text)
            if not text or text != _norm_text(citation.get("original_text")):
                return None
            cited_text = _norm_text(citation.get("distinguishing_text"))
            relation = citation.get("relation")
            if not cited_text or cited_text not in text:
                return None
            if field_name == "origin" and not any(character.isalpha() for character in cited_text):
                return None
            if relation == "supports" and cited_text in declared_text and cited_text in quoted_text:
                supported[position] = cited_text
            elif relation == "excludes" and cited_text not in declared_text and not any(
                cited_text in _norm_text(ev.get("original_text")) for ev in cited_evidence
            ):
                exclusion_cells[position] = text
            else:
                return None
            compared_positions.add(position)
            evidence_out.append(make_evidence(source_name, f"{sheet}!{cell.coordinate}", cell.display_text, "已核对"))
        selected_cue = supported.get(selected.position)
        if not selected_cue:
            return None
        possible.difference_update(position for position, text in exclusion_cells.items() if selected_cue not in text)

    return evidence_out if possible == {selected.position} else None


def _supplier_group_sources(
    line_matches: Sequence[object],
    records: Mapping[tuple[str, str, int], LedgerRecord],
    declarations: Mapping[str, Mapping[int, DeclarationItem]],
) -> tuple[dict[tuple[str, int], DeclarationItem], list[LedgerRecord]]:
    items: dict[tuple[str, int], DeclarationItem] = {}
    related_records: list[LedgerRecord] = []
    for line in line_matches:
        if not isinstance(line, Mapping) or line.get("match_status") != "matched":
            continue
        declaration_id = str(line.get("declaration_id") or "")
        item_no = line.get("item_no")
        item = declarations.get(declaration_id, {}).get(item_no) if type(item_no) is int else None
        if item is None:
            continue
        for ref in line.get("ledger_refs") or ():
            if not isinstance(ref, Mapping) or type(ref.get("row")) is not int:
                continue
            record = records.get((str(ref.get("source_name") or ""), str(ref.get("sheet") or ""), ref["row"]))
            if record is None:
                continue
            quantity_index = ref.get("quantity_item_index", 1)
            expected = {qi.item_index for qi in record.quantity_items} or {1}
            if type(quantity_index) is not int or quantity_index not in expected:
                continue
            items[(declaration_id, item_no)] = item
            if record not in related_records:
                related_records.append(record)
    return items, related_records


# ---------------------------------------------------------------------------
# 3.5.3 工厂一致核对（行原值提取 + 三步判同一家）与 3.5.9 / 3.5.10 工具
# ---------------------------------------------------------------------------


def _parse_decimal_norm(value: object) -> Decimal | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, Decimal):
        return value if value.is_finite() else None
    if isinstance(value, int):
        return Decimal(value)
    if isinstance(value, float):
        if value != value or value in (float("inf"), float("-inf")):
            return None
        return Decimal(str(value))
    text = unicodedata.normalize("NFKC", str(value)).strip().replace(",", "")
    if not text:
        return None
    try:
        dec = Decimal(text)
        return dec if dec.is_finite() else None
    except InvalidOperation:
        return None


def _cell_matches_factory_text(cell: CellFact | None, target: object, target_norm: str) -> bool:
    if cell is None or cell.value_source == "缺失":
        return False
    if _whole_supplier_cell_matches(cell, target):
        return True
    return not is_placeholder_text(cell.display_text) and _matches_supplier_alias(cell.display_text, target_norm)


def _resolve_supplier_row_from_any(
    index: MasterIndex,
    supplier: SupplierMatch | Mapping[str, Any] | None,
) -> _SupplierRow | None:
    if supplier is None:
        return None
    if isinstance(supplier, Mapping):
        if str(supplier.get("status") or "").strip() != "matched":
            return None
        return _read_supplier_row(index, supplier)
    if isinstance(supplier, SupplierMatch):
        if supplier.status != "matched":
            return None
        legal_name = supplier.name.get("value")
        if not legal_name or not str(legal_name).strip():
            return None
        for ev in supplier.name.get("evidence") or ():
            if not isinstance(ev, Mapping):
                continue
            src = str(ev.get("source_name") or "").strip()
            loc = str(ev.get("location") or "").strip()
            if src not in index.workbooks or "!" not in loc:
                continue
            sh, coord = loc.rsplit("!", 1)
            row = _read_supplier_row(
                index,
                {"source_name": src, "sheet": sh, "name_cell": coord, "legal_name": legal_name},
            )
            if row is not None:
                return row
    return None


def is_same_factory_for_supplier(
    factory_text: str | None,
    supplier: SupplierMatch | Mapping[str, Any] | None,
    factory_index: MasterIndex | None = None,
    *,
    group_factory: str | None = None,
) -> bool:
    """三步判断开票记录工厂原值与合同组工厂是否为同一家（3.5.3 / 3.5.4 共用）。

    1. 与组工厂简称双向 ``_matches_supplier_alias`` 直接比较；
    2. 组唯一命中基础档行（``_read_supplier_row``）时，用 ``_whole_supplier_cell_matches``
       和 ``_same_entity_row`` 查同一法人行（及同名法人行）的任一名称或简称格；
    3. 组未唯一命中基础档时，查 ``factory_index`` 是否恰有唯一一个法人行同时匹配两者。
    """
    row_norm = _norm_text(factory_text)
    if not row_norm or is_placeholder_text(factory_text):
        return False

    if group_factory is None and isinstance(supplier, SupplierMatch):
        group_factory = supplier.short_name
    group_norm = _norm_text(group_factory)

    # 第 1 步：行工厂原值与组工厂简称双向直接比较
    if group_norm and (
        _matches_supplier_alias(factory_text, group_norm)
        or _matches_supplier_alias(group_factory, row_norm)
    ):
        return True

    if factory_index is None:
        if isinstance(supplier, SupplierMatch) and supplier.status == "matched":
            lname = supplier.name.get("value")
            lname_norm = _norm_text(lname)
            if lname_norm and (
                _matches_supplier_alias(factory_text, lname_norm)
                or _matches_supplier_alias(lname, row_norm)
            ):
                return True
        return False

    # 第 2 步：组唯一命中基础档行时，查同一法人行（及同名法人行）的任一名称或简称格
    selected = _resolve_supplier_row_from_any(factory_index, supplier)
    if selected is not None:
        if _cell_matches_factory_text(selected.name, factory_text, row_norm):
            return True
        selected_name_norm = _norm_text(selected.name.display_text)
        for sv in factory_index.sheets:
            ws = factory_index.get_worksheet(sv.source_name, sv.sheet)
            if ws is None:
                continue
            entity_coords: list[str] = []
            if (sv.source_name, sv.sheet) == (selected.source_name, selected.sheet):
                entity_coords.append(selected.name.coordinate)
            for rv in sv.rows:
                for cv in rv.cells.values():
                    if cv.clean_value and _norm_text(cv.clean_value) == selected_name_norm:
                        entity_coords.append(cv.coordinate)
            if not entity_coords:
                continue
            for rv in sv.rows:
                for cv in rv.cells.values():
                    if not cv.clean_value:
                        continue
                    if not any(_same_entity_row(ws, ec, cv.coordinate) for ec in entity_coords):
                        continue
                    fact = factory_index.read_cell(sv.source_name, sv.sheet, cv.coordinate)
                    if _cell_matches_factory_text(fact, factory_text, row_norm):
                        return True
        return False

    # 第 3 步：组工厂没有唯一命中基础档时，查 factory_index 是否恰有唯一一个法人行同时匹配两者
    if not group_norm:
        return False
    matched_entities: set[tuple[str, str, tuple[str, ...], tuple[str, ...]]] = set()
    for sv in factory_index.sheets:
        if factory_index.get_worksheet(sv.source_name, sv.sheet) is None:
            continue
        for rv in sv.rows:
            row_hits: list[str] = []
            grp_hits: list[str] = []
            for cv in rv.cells.values():
                if not cv.clean_value:
                    continue
                fact = factory_index.read_cell(sv.source_name, sv.sheet, cv.coordinate)
                if _cell_matches_factory_text(fact, factory_text, row_norm):
                    row_hits.append(cv.anchor_coordinate)
                if _cell_matches_factory_text(fact, group_factory, group_norm):
                    grp_hits.append(cv.anchor_coordinate)
            if row_hits and grp_hits:
                matched_entities.add(
                    (sv.source_name, sv.sheet, tuple(sorted(set(row_hits))), tuple(sorted(set(grp_hits))))
                )
    return len(matched_entities) == 1


def _find_record_block(
    rec: LedgerRecord,
    structures_by_sheet: Mapping[tuple[str, str], SheetStructure],
) -> TableBlockLayout | None:
    struct = structures_by_sheet.get((rec.source_name, rec.sheet))
    if struct is None or not struct.has_invoice_table:
        return None
    for blk in struct.blocks:
        if blk.block_id == rec.block_id:
            return blk
    matching = [blk for blk in struct.blocks if blk.data_start_row <= rec.row <= blk.data_end_row]
    return matching[0] if len(matching) == 1 else None


def _resolve_inherited_factory_from_evidence(
    *,
    rec: LedgerRecord,
    wb: WorkbookFacts,
    block: TableBlockLayout,
    factory_col: str,
) -> str | None:
    evs = rec.factory.get("evidence") if isinstance(rec.factory, Mapping) else None
    if not isinstance(evs, (list, tuple)) or not evs:
        return None
    contract_col_raw = block.column_of("contract_no")
    contract_col = contract_col_raw.strip().upper() if contract_col_raw else None
    target_contract = _norm_contract(rec.contract_no.get("value")) if isinstance(rec.contract_no, Mapping) else ""
    if not contract_col or not target_contract:
        return None

    valid_values: list[str] = []
    for ev in evs:
        if not isinstance(ev, Mapping):
            continue
        if str(ev.get("source_name") or "").strip() != rec.source_name:
            continue
        loc = str(ev.get("location") or "").strip()
        if "!" not in loc:
            continue
        ev_sheet, ev_coord_raw = loc.rsplit("!", 1)
        if ev_sheet != rec.sheet:
            continue
        parsed = _parse_coord(ev_coord_raw)
        if parsed is None:
            continue
        ev_col, ev_row = parsed
        if ev_col != factory_col:
            continue
        if not (block.data_start_row <= ev_row <= block.data_end_row):
            continue
        if ev_row >= rec.row:
            continue
        crossed_other_contract = False
        for r in range(ev_row, rec.row + 1):
            c_cell = wb.read_cell(rec.sheet, f"{contract_col}{r}")
            if c_cell is not None and c_cell.value_source != "缺失" and c_cell.display_text.strip():
                if _norm_contract(c_cell.display_text) != target_contract:
                    crossed_other_contract = True
                    break
        if crossed_other_contract:
            continue
        ev_c_cell = wb.read_cell(rec.sheet, f"{contract_col}{ev_row}")
        if ev_c_cell is None or ev_c_cell.value_source == "缺失" or not ev_c_cell.display_text.strip():
            prev_contract: str | None = None
            for r in range(ev_row - 1, block.data_start_row - 1, -1):
                c_cell = wb.read_cell(rec.sheet, f"{contract_col}{r}")
                if c_cell is not None and c_cell.value_source != "缺失" and c_cell.display_text.strip():
                    prev_contract = _norm_contract(c_cell.display_text)
                    break
            if prev_contract != target_contract:
                continue

        ev_fact = wb.read_cell(rec.sheet, f"{ev_col}{ev_row}")
        if ev_fact is None or ev_fact.value_source == "缺失" or not ev_fact.display_text.strip():
            continue
        valid_values.append(ev_fact.display_text.strip())

    unique_norm = {_norm_text(v): v for v in valid_values}
    return next(iter(unique_norm.values())) if len(unique_norm) == 1 else None


def _extract_row_factory_raw(
    ledger_result: LedgerBatchResult,
    batch_facts: BatchFacts | None,
) -> tuple[dict[tuple[str, str, int], str | None], list[dict[str, Any]]]:
    """按方案 3.5.3 从开票记录原件计算每条记录的工厂原值，返回 (映射, 无从核对行诊断列表)。"""
    row_map: dict[tuple[str, str, int], str | None] = {}
    unverifiable: list[dict[str, Any]] = []
    if batch_facts is None or not batch_facts.invoice_workbooks:
        return row_map, unverifiable

    wb_by_source = {wb.source_name: wb for wb in batch_facts.invoice_workbooks if not wb.error_code}
    struct_by_sheet = {(s.source_name, s.sheet): s for s in ledger_result.workbook_structures}

    for rec in ledger_result.records:
        rk = (rec.source_name, rec.sheet, rec.row)
        if rk in row_map:
            continue
        wb = wb_by_source.get(rec.source_name)
        block = _find_record_block(rec, struct_by_sheet)
        factory_col = block.column_of("factory") if block is not None else None
        if wb is None or block is None or not factory_col:
            row_map[rk] = None
            unverifiable.append(
                {
                    "source_name": rec.source_name,
                    "sheet": rec.sheet,
                    "row": rec.row,
                    "reason": "missing_workbook_or_factory_column",
                }
            )
            continue

        factory_col_upper = factory_col.strip().upper()
        coord = f"{factory_col_upper}{rec.row}"
        ws = wb.get_worksheet(rec.sheet)
        cell = wb.read_cell(rec.sheet, coord)
        if cell is not None and cell.value_source != "缺失" and cell.display_text.strip():
            row_map[rk] = cell.display_text.strip()
            continue

        if ws is not None and coord in ws.merged_anchors:
            row_map[rk] = None
            unverifiable.append(
                {
                    "source_name": rec.source_name,
                    "sheet": rec.sheet,
                    "row": rec.row,
                    "cell": coord,
                    "reason": "merged_factory_cell_empty",
                }
            )
            continue

        inherited_val = _resolve_inherited_factory_from_evidence(
            rec=rec,
            wb=wb,
            block=block,
            factory_col=factory_col_upper,
        )
        row_map[rk] = inherited_val
        if inherited_val is None:
            unverifiable.append(
                {
                    "source_name": rec.source_name,
                    "sheet": rec.sheet,
                    "row": rec.row,
                    "cell": coord,
                    "reason": "blank_factory_without_valid_inheritance_evidence",
                }
            )
    return row_map, unverifiable


def _ledger_ref_product_and_qty(
    rec: LedgerRecord | None,
    quantity_item_index: int,
) -> tuple[str | None, Decimal | None, str | None]:
    """按 quantity_item_index 取子项品名与数量（取不到退回整行）。"""
    if rec is None:
        return None, None, None
    sub = next((qi for qi in rec.quantity_items if qi.item_index == quantity_item_index), None)
    prod_raw = (
        str(sub.product_name).strip()
        if (sub is not None and sub.product_name and str(sub.product_name).strip())
        else None
    )
    if not prod_raw:
        pval = rec.product_name.get("value") if isinstance(rec.product_name, Mapping) else None
        prod_raw = str(pval).strip() if pval is not None and str(pval).strip() else None

    qty_text: str | None = None
    qty_dec: Decimal | None = None
    if sub is not None and sub.quantity_text is not None and str(sub.quantity_text).strip():
        qty_text = str(sub.quantity_text).strip()
        qty_dec = sub.quantity_decimal
    else:
        qval = rec.quantity_raw.get("value") if isinstance(rec.quantity_raw, Mapping) else None
        if qval is not None and str(qval).strip():
            qty_text = str(qval).strip()
            qty_dec = _parse_decimal_norm(qty_text)
    return prod_raw, qty_dec, qty_text


def _canonical_fpe_key(fpe: Mapping[str, Any]) -> tuple[str, str, tuple[tuple[str, str], ...]] | None:
    src = str(fpe.get("source_name") or "").strip()
    sheet = str(fpe.get("sheet") or "").strip()
    coords: list[tuple[str, str]] = []
    for key in ("product_cell", "unit_cell", "origin_cell"):
        c = _canonical_coord(fpe.get(key))
        if c:
            coords.append((key, c))
    if not src or not sheet or not coords:
        return None
    return (src, sheet, tuple(sorted(coords)))


def _pair_interchangeable_candidates(
    payload: Mapping[str, Any],
    records: Sequence[LedgerRecord],
    candidate_decls: Sequence[ExtractedDeclaration],
) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    """3.5.9（V8）：同组内可互换的 ambiguous 候选按序一对一改写为 matched，并返回诊断列表。"""
    if not isinstance(payload, Mapping) or payload.get("_truncated") or not isinstance(payload.get("groups"), list):
        return (dict(payload) if isinstance(payload, Mapping) else {}), []

    rec_by_row_key = {(r.source_name, r.sheet, r.row): r for r in records}
    decl_items_by_id: dict[str, dict[int, DeclarationItem]] = {
        d.declaration_id: {it.item_no: it for it in d.items} for d in candidate_decls
    }

    # 先收集本合同所有组中已被 matched 占用的报关商品项
    used_items: set[tuple[str, int]] = set()
    for grp in payload.get("groups") or ():
        if not isinstance(grp, Mapping):
            continue
        for lm in grp.get("line_matches") or ():
            if not isinstance(lm, Mapping) or str(lm.get("match_status") or "matched").strip() != "matched":
                continue
            d_id = str(lm.get("declaration_id") or "").strip()
            i_no = lm.get("item_no")
            if d_id in decl_items_by_id and type(i_no) is int and i_no in decl_items_by_id[d_id]:
                used_items.add((d_id, i_no))

    out_payload = copy.deepcopy(dict(payload))
    pairings_diag: list[dict[str, Any]] = []

    for grp in out_payload.get("groups") or ():
        if not isinstance(grp, dict) or not isinstance(grp.get("line_matches"), list):
            continue
        raw_lms = grp["line_matches"]

        # R4-A1：预建“本组同归一开票品名 -> 规范化格位集合 -> factory_product_evidence”查找表
        fpe_by_prod: dict[str, dict[tuple[str, str, tuple[tuple[str, str], ...]], dict[str, Any]]] = {}
        for lm in raw_lms:
            if not isinstance(lm, Mapping):
                continue
            fpe = lm.get("factory_product_evidence")
            if not isinstance(fpe, Mapping):
                continue
            fkey = _canonical_fpe_key(fpe)
            if fkey is None:
                continue
            for lr in lm.get("ledger_refs") or ():
                if not isinstance(lr, Mapping):
                    continue
                rk = (str(lr.get("source_name") or ""), str(lr.get("sheet") or ""), int(lr.get("row") or 0))
                qidx = int(lr.get("quantity_item_index") or 1)
                prod_raw, _, _ = _ledger_ref_product_and_qty(rec_by_row_key.get(rk), qidx)
                pnorm = _norm_text(prod_raw)
                if pnorm:
                    fpe_by_prod.setdefault(pnorm, {})[fkey] = copy.deepcopy(dict(fpe))

        # 步骤 1：取本组 ambiguous 且 candidate_items 至少 2 项的 line_match，按候选集合分堆
        buckets: dict[frozenset[tuple[str, int]], list[int]] = {}
        bucket_order: list[frozenset[tuple[str, int]]] = []
        for l_idx, lm in enumerate(raw_lms):
            if not isinstance(lm, Mapping):
                continue
            if str(lm.get("match_status") or "").strip() != "ambiguous":
                continue
            cand_raw = lm.get("candidate_items")
            if not isinstance(cand_raw, list) or len(cand_raw) < 2:
                continue
            cand_pairs: set[tuple[str, int]] = set()
            valid_cands = True
            for c in cand_raw:
                if not isinstance(c, Mapping):
                    valid_cands = False
                    break
                d_id = str(c.get("declaration_id") or "").strip()
                i_no = c.get("item_no")
                if not d_id or type(i_no) is not int or i_no < 1:
                    valid_cands = False
                    break
                cand_pairs.add((d_id, i_no))
            if not valid_cands or len(cand_pairs) < 2:
                continue
            refs_raw = lm.get("ledger_refs")
            if not isinstance(refs_raw, list) or not refs_raw or not all(isinstance(r, Mapping) for r in refs_raw):
                continue
            bkey = frozenset(cand_pairs)
            if bkey not in buckets:
                buckets[bkey] = []
                bucket_order.append(bkey)
            buckets[bkey].append(l_idx)

        replacements: dict[int, list[dict[str, Any]]] = {}
        drop_indices: set[int] = set()

        for bkey in bucket_order:
            lm_indices = buckets[bkey]
            # 汇总 R：每项保留 (ref_key, orig_fpe)
            r_entries: list[tuple[tuple[str, str, int, int], dict[str, Any] | None]] = []
            r_seen: set[tuple[str, str, int, int]] = set()
            r_valid = True
            for l_idx in lm_indices:
                lm = raw_lms[l_idx]
                raw_fpe = lm.get("factory_product_evidence")
                orig_fpe = (
                    copy.deepcopy(dict(raw_fpe))
                    if isinstance(raw_fpe, Mapping) and _canonical_fpe_key(raw_fpe) is not None
                    else None
                )
                for lr in lm.get("ledger_refs") or ():
                    src = str(lr.get("source_name") or "")
                    sh = str(lr.get("sheet") or "")
                    r_no = lr.get("row")
                    q_idx = lr.get("quantity_item_index", 1)
                    if not src or not sh or type(r_no) is not int or r_no < 1 or type(q_idx) is not int or q_idx < 1:
                        r_valid = False
                        break
                    rkey = (src, sh, r_no, q_idx)
                    if rkey in r_seen or (src, sh, r_no) not in rec_by_row_key:
                        r_valid = False
                        break
                    r_seen.add(rkey)
                    r_entries.append((rkey, orig_fpe))
                if not r_valid:
                    break
            if not r_valid or len(r_entries) != len(bkey):
                continue

            # 检查 C 各项都在候选报关单里且未被任何组的 matched 占用
            if any(
                d_id not in decl_items_by_id or i_no not in decl_items_by_id[d_id] or (d_id, i_no) in used_items
                for d_id, i_no in bkey
            ):
                continue

            # 判定子条件 R：各行单行金额且品名、数量、金额都相同
            r_sigs: set[tuple[str, Decimal, Decimal]] = set()
            r_all_single_and_present = True
            for rkey, _ in r_entries:
                rec = rec_by_row_key[rkey[:3]]
                if rec.amount_scope != "single":
                    r_all_single_and_present = False
                    break
                prod_raw, q_dec, _ = _ledger_ref_product_and_qty(rec, rkey[3])
                pnorm = _norm_text(prod_raw)
                amt_state = rec.amount.get("state") if isinstance(rec.amount, Mapping) else None
                amt_dec = _parse_decimal_norm(rec.amount.get("value") if isinstance(rec.amount, Mapping) else None)
                if not pnorm or q_dec is None or amt_dec is None or amt_state in {"缺失", "冲突"}:
                    r_all_single_and_present = False
                    break
                r_sigs.add((pnorm, q_dec, amt_dec))
            r_equal = r_all_single_and_present and len(r_sigs) == 1

            # 判定子条件 C：各项品名、规格型号、单位、成交数量、货源地都相同
            c_sigs: set[tuple[str, str, str, Decimal, str]] = set()
            c_all_valid = True
            for d_id, i_no in bkey:
                item = decl_items_by_id[d_id][i_no]
                if any(
                    getattr(item, fn).get("state") == "冲突"
                    for fn in ("product_name", "specification", "unit", "quantity", "origin")
                ):
                    c_all_valid = False
                    break
                c_prod = _norm_text(item.product_name.get("value"))
                c_spec = _norm_text(item.specification.get("value"))
                c_unit = _norm_text(item.unit.get("value"))
                c_qty = _parse_decimal_norm(item.quantity.get("value"))
                c_orig = _norm_text(item.origin.get("value"))
                if not c_prod or not c_unit or c_qty is None:
                    c_all_valid = False
                    break
                c_sigs.add((c_prod, c_spec, c_unit, c_qty, c_orig))
            c_equal = c_all_valid and len(c_sigs) == 1

            if not (r_equal or c_equal):
                continue

            # 步骤 3：排序后一一改写为 matched
            sorted_r = sorted(r_entries, key=lambda x: x[0])
            sorted_c = sorted(bkey, key=lambda x: (x[0], x[1]))
            new_lms: list[dict[str, Any]] = []
            diag_pairs: list[dict[str, Any]] = []

            for (rkey, orig_fpe), (d_id, i_no) in zip(sorted_r, sorted_c):
                resolved_fpe = orig_fpe
                inherited_fpe = False
                if resolved_fpe is None:
                    rec = rec_by_row_key[rkey[:3]]
                    prod_raw, _, _ = _ledger_ref_product_and_qty(rec, rkey[3])
                    pnorm = _norm_text(prod_raw)
                    cand_fpes = fpe_by_prod.get(pnorm)
                    if cand_fpes and len(cand_fpes) == 1:
                        resolved_fpe = copy.deepcopy(next(iter(cand_fpes.values())))
                        inherited_fpe = True
                new_lms.append(
                    {
                        "match_status": "matched",
                        "ledger_refs": [
                            {
                                "source_name": rkey[0],
                                "sheet": rkey[1],
                                "row": rkey[2],
                                "quantity_item_index": rkey[3],
                            }
                        ],
                        "declaration_id": d_id,
                        "item_no": i_no,
                        "factory_product_evidence": resolved_fpe,
                        "item_fields": None,
                        "candidate_items": [],
                        "reason": "可互换候选按顺序对应",
                    }
                )
                used_items.add((d_id, i_no))
                diag_pairs.append(
                    {
                        "source_name": rkey[0],
                        "sheet": rkey[1],
                        "row": rkey[2],
                        "quantity_item_index": rkey[3],
                        "declaration_id": d_id,
                        "item_no": i_no,
                        "inherited_fpe": inherited_fpe,
                    }
                )

            first_idx = lm_indices[0]
            replacements[first_idx] = new_lms
            for idx in lm_indices[1:]:
                drop_indices.add(idx)

            basis = "both_equal" if (r_equal and c_equal) else ("ledger_equal" if r_equal else "declaration_equal")
            pairings_diag.append(
                {
                    "factory_short_name": str(grp.get("factory_short_name") or ""),
                    "match_basis": basis,
                    "pairs": diag_pairs,
                }
            )

        if replacements or drop_indices:
            rebuilt: list[Any] = []
            for idx, lm in enumerate(raw_lms):
                if idx in replacements:
                    rebuilt.extend(replacements[idx])
                elif idx not in drop_indices:
                    rebuilt.append(lm)
            grp["line_matches"] = rebuilt

    return out_payload, pairings_diag


def _format_candidate_items_phrase(
    cands: Sequence[Mapping[str, Any]],
    decl_by_id: Mapping[str, ExtractedDeclaration],
    decl_items_by_id: Mapping[str, Mapping[int, DeclarationItem]],
) -> tuple[str | None, int]:
    """将候选项格式化为业务中文（去重升序；两项“第1项或第2项”，三项+“第1、2或3项”，跨报关单带文件名）。"""
    valid: list[tuple[str, int]] = []
    seen: set[tuple[str, int]] = set()
    for c in cands:
        if not isinstance(c, Mapping):
            continue
        d_id = str(c.get("declaration_id") or "").strip()
        i_raw = c.get("item_no")
        if type(i_raw) is int and i_raw >= 1:
            i_no = i_raw
        elif isinstance(i_raw, str) and i_raw.strip().isdigit() and int(i_raw.strip()) >= 1:
            i_no = int(i_raw.strip())
        else:
            continue
        decl = decl_by_id.get(d_id)
        if decl is None or i_no not in decl_items_by_id.get(d_id, {}):
            continue
        pair = (decl.source_name, i_no)
        if pair not in seen:
            seen.add(pair)
            valid.append(pair)
    if not valid:
        return None, 0

    by_file: dict[str, list[int]] = {}
    for src, ino in valid:
        by_file.setdefault(src, []).append(ino)

    if len(by_file) == 1:
        nums = sorted(set(next(iter(by_file.values()))))
        if len(nums) == 1:
            return f"第{nums[0]}项", 1
        if len(nums) == 2:
            return f"第{nums[0]}项或第{nums[1]}项", 2
        return f"第{'、'.join(str(n) for n in nums[:-1])}或{nums[-1]}项", len(nums)

    file_parts: list[str] = []
    for fname in sorted(by_file):
        for n in sorted(set(by_file[fname])):
            file_parts.append(f"《{fname}》第{n}项")
    if len(file_parts) == 2:
        return f"{file_parts[0]}或{file_parts[1]}", 2
    return f"{'、'.join(file_parts[:-1])}或{file_parts[-1]}", len(file_parts)


def _format_ledger_ref_paren(rec: LedgerRecord | None, quantity_item_index: int) -> str:
    parts: list[str] = []
    if rec is not None:
        fval = rec.factory.get("value") if isinstance(rec.factory, Mapping) else None
        if fval is not None and str(fval).strip():
            parts.append(str(fval).strip())
    prod_raw, _, qty_text = _ledger_ref_product_and_qty(rec, quantity_item_index)
    if prod_raw:
        parts.append(prod_raw)
    if qty_text:
        parts.append(f"数量 {qty_text}")
    return f"（{' '.join(parts)}）" if parts else ""


def _build_unmatched_business_sentence(
    refs: Sequence[MatchedLedgerRef],
    rec_by_row_key: Mapping[tuple[str, str, int], LedgerRecord],
    cands: Sequence[Mapping[str, Any]],
    decl_by_id: Mapping[str, ExtractedDeclaration],
    decl_items_by_id: Mapping[str, Mapping[int, DeclarationItem]],
    *,
    fallback_contract: str = "",
) -> str:
    """按方案 3.5.10 拼接纯业务未匹配原因句（不含末尾句号，不拼模型 reason 原文）。"""
    if not refs:
        head = f"合同 {fallback_contract} 的部分开票记录" if fallback_contract else "部分开票记录"
    elif len(refs) == 1:
        ref = refs[0]
        rec = rec_by_row_key.get((ref.source_name, ref.sheet, ref.row))
        sheet = ref.sheet or (rec.sheet if rec else "")
        paren = _format_ledger_ref_paren(rec, ref.quantity_item_index)
        head = f"开票记录{sheet}表第{ref.row}行{paren}"
    else:
        by_sheet: dict[str, list[MatchedLedgerRef]] = {}
        for ref in refs:
            rec = rec_by_row_key.get((ref.source_name, ref.sheet, ref.row))
            sh = ref.sheet or (rec.sheet if rec else "")
            by_sheet.setdefault(sh, []).append(ref)
        chunks: list[str] = []
        for sh, sh_refs in by_sheet.items():
            row_nos = sorted({r.row for r in sh_refs})
            rows_str = "、".join(str(n) for n in row_nos)
            parens = list(
                dict.fromkeys(
                    p
                    for r in sh_refs
                    for p in [_format_ledger_ref_paren(rec_by_row_key.get((r.source_name, r.sheet, r.row)), r.quantity_item_index)]
                    if p
                )
            )
            paren_str = parens[0] if len(parens) == 1 else "、".join(parens)
            chunks.append(f"{sh}表第{rows_str}行{paren_str}")
        head = "开票记录" + "、".join(chunks)

    cand_phrase, cand_count = _format_candidate_items_phrase(cands, decl_by_id, decl_items_by_id)
    if cand_phrase is None:
        return f"{head}尚未能确定对应的报关商品项"
    if cand_count >= 2:
        return f"{head}可对应报关单{cand_phrase}，分不出是哪一项"
    return f"{head}可对应报关单{cand_phrase}，尚未能确定是否对应"


# ---------------------------------------------------------------------------
# S5 上下文构造与 C2/C8/C13 校验
# ---------------------------------------------------------------------------


def _expected_ledger_ref_keys(records: Sequence[LedgerRecord]) -> list[tuple[str, str, int, int]]:
    keys: list[tuple[str, str, int, int]] = []
    for rec in records:
        if rec.quantity_items:
            for qi in rec.quantity_items:
                keys.append((rec.source_name, rec.sheet, rec.row, qi.item_index))
        else:
            keys.append((rec.source_name, rec.sheet, rec.row, 1))
    return keys


def _unselected_rows_by_contract(
    ledger: LedgerBatchResult, batch: BatchFacts | None, contracts: set[str],
) -> dict[str, list[dict[str, Any]]]:
    """按已识别的表块和合同号栏摘录原文，不推断空白续行或报关项归属。"""
    rows: dict[str, list[dict[str, Any]]] = {}
    if batch is None:
        return rows
    selected = {(s.source_name, s.sheet, s.row) for s in ledger.selected_rows}
    books = {wb.source_name: wb for wb in batch.invoice_workbooks}
    for structure in ledger.workbook_structures:
        wb = books.get(structure.source_name)
        sheet = structure.sheet
        ws = wb.get_worksheet(sheet) if wb else None
        if not structure.has_invoice_table or wb is None or ws is None:
            continue
        for block in structure.blocks:
            contract_col = block.column_of("contract_no")
            if not contract_col:
                continue
            for row in ws.non_empty_rows:
                if not block.data_start_row <= row <= block.data_end_row or (wb.source_name, sheet, row) in selected:
                    continue
                contract = wb.read_cell(sheet, f"{contract_col}{row}")
                key = _norm_contract(contract.display_text) if contract else ""
                if not key or key not in contracts:
                    continue
                entry = {"source_name": wb.source_name, "sheet": sheet, "row": row}
                for field in ("order_no", "factory", "product_name", "quantity", "amount"):
                    col = block.column_of(field)
                    if col:
                        cell = wb.read_cell(sheet, f"{col}{row}")
                        entry[field] = cell.display_text if cell else ""
                rows.setdefault(key, []).append(entry)
    return rows


def _serialize_contract_context(
    contract_display: str,
    records: Sequence[LedgerRecord],
    candidate_decls: Sequence[ExtractedDeclaration],
    company_index: MasterIndex,
    factory_index: MasterIndex,
    unselected_rows: Sequence[Mapping[str, Any]] = (),
) -> str:
    lines: list[str] = [
        f"=== 待关联目标合同号：{contract_display} ===",
        "=== 一、已选开票记录 ===",
    ]
    for rec in records:
        q_desc = [
            {
                "quantity_item_index": qi.item_index,
                "product_name": qi.product_name,
                "quantity": qi.quantity_text,
                "unit": qi.unit,
                "evidence": qi.evidence,
            }
            for qi in rec.quantity_items
        ]
        rec_obj = {
            "source_name": rec.source_name,
            "sheet": rec.sheet,
            "row": rec.row,
            "contract_no": rec.contract_no.get("value"),
            "order_no": rec.order_no.get("value") if rec.order_no else None,
            "factory": rec.factory.get("value"),
            "product_name": rec.product_name.get("value"),
            "quantity_items": q_desc,
            "amount_scope": rec.amount_scope,
            "amount_value": rec.amount.get("value"),
            "customs_date": rec.customs_date.get("value") if rec.customs_date else None,
        }
        lines.append(json.dumps(rec_obj, ensure_ascii=False))

    if unselected_rows:
        lines.append("=== 同合同未选中的开票行（只供判断归属，不输出） ===")
        lines.extend(json.dumps(row, ensure_ascii=False) for row in unselected_rows)

    lines.append("=== 二、候选报关单 ===")
    for decl in candidate_decls:
        decl_obj = {
            "declaration_id": decl.declaration_id,
            "source_name": decl.source_name,
            "sha256": decl.sha256,
            "pages": list(decl.pages),
            "customs_no": decl.customs_no,
            "incomplete": decl.incomplete,
            "contract_no": decl.contract_no,
            "declaration_date": decl.declaration_date,
            "buyer_unit": decl.buyer_unit,
            "items": [it.to_dict() for it in decl.items],
        }
        lines.append(json.dumps(decl_obj, ensure_ascii=False))

    lines.append(serialize_master_index_for_model(company_index))
    lines.append(serialize_master_index_for_model(factory_index))
    return "\n".join(lines)


def _extract_item_field_claims(line_match: Mapping[str, Any]) -> dict[str, Any]:
    """收集模型可能直接或通过 item_fields 返回的商品字段声明（供 C2 严格门禁检查）。"""
    claims: dict[str, Any] = {}
    nested = line_match.get("item_fields") or line_match.get("item_evidence_overrides")
    if isinstance(nested, Mapping):
        for fname in ("product_name", "specification", "unit", "quantity"):
            if nested.get(fname) is not None:
                claims[fname] = nested[fname]
    for fname in ("product_name", "specification", "unit", "quantity"):
        if line_match.get(fname) is not None:
            claims[fname] = line_match[fname]
    return claims


def _pending_items(payload: Mapping[str, Any], declarations: Sequence[ExtractedDeclaration]):
    """返回选用报关单中未交代或未确认归属的项，由模型区分未选项。"""
    assessment = payload.get("declaration_assessment") or {}
    selected = set(assessment.get("selected_declaration_ids") or ())
    matched = {
        (lm.get("declaration_id"), lm.get("item_no"))
        for group in payload.get("groups") or () if isinstance(group, Mapping)
        for lm in group.get("line_matches") or () if isinstance(lm, Mapping)
        if lm.get("match_status", "matched") == "matched" and lm.get("ledger_refs")
    }
    selected.update(d for d, _ in matched)
    other = {
        (entry.get("declaration_id"), entry.get("item_no")): entry
        for entry in payload.get("other_items") or () if isinstance(entry, Mapping)
    }
    for decl in declarations:
        if len(declarations) > 1 and selected and decl.declaration_id not in selected:
            continue
        for item in decl.items:
            key = decl.declaration_id, item.item_no
            entry = other.get(key, {})
            if key not in matched and entry.get("status") != "outside_batch":
                yield decl, item, entry


def validate_relate_contract(
    payload: Mapping[str, Any],
    *,
    records: Sequence[LedgerRecord],
    candidate_decls: Sequence[ExtractedDeclaration],
    company_index: MasterIndex,
    factory_index: MasterIndex,
    row_factory_raw: Mapping[tuple[str, str, int], str | None] | None = None,
) -> list[reask.Finding]:
    """执行 S5 合同级 C1/C2/C8/C13 校验，返回定向重问 Finding 列表。"""
    findings: list[reask.Finding] = []
    if not isinstance(payload, Mapping) or payload.get("_truncated") or payload.get("_parse_error"):
        findings.append(
            reask.Finding(
                path="$",
                code="RELATE_OUTPUT_INVALID",
                message="上次关联输出被截断或格式不合法，请重新输出完整关联 JSON 对象。",
                allowed_scope=("buyer", "groups", "unmatched_ledger_rows"),
            )
        )
        return findings

    if not isinstance(payload.get("groups"), list):
        findings.append(
            reask.Finding("$.groups", "RELATE_GROUPS_MISSING", "顶层必须包含 groups 数组。", ("groups",))
        )
        return findings

    decl_by_id = {d.declaration_id: d for d in candidate_decls}
    decl_sources = {d.source_name for d in candidate_decls}
    decl_items_by_id: dict[str, dict[int, DeclarationItem]] = {
        d.declaration_id: {it.item_no: it for it in d.items} for d in candidate_decls
    }

    # --- 1. C2: 需方（必须同时含报关单生产销售单位 + 公司基础档行）---
    buyer_obj = payload.get("buyer")
    if isinstance(buyer_obj, Mapping) and str(buyer_obj.get("status") or "") == "matched":
        b_name = str(buyer_obj.get("name") or "").strip()
        b_addr = str(buyer_obj.get("address") or "").strip() if buyer_obj.get("address") is not None else ""
        decl_ev = buyer_obj.get("declaration_evidence")
        mast_ev = buyer_obj.get("master_evidence")

        if not b_name:
            findings.append(
                reask.Finding(
                    "$.buyer.name",
                    "C2_BUYER_EMPTY",
                    "buyer.status 为 matched 但 name 为空。",
                    ("buyer",),
                    ("buyer",),
                )
            )
        if not isinstance(decl_ev, Mapping):
            findings.append(
                reask.Finding(
                    "$.buyer.declaration_evidence",
                    "C2_BUYER_DECL_EVIDENCE_MISSING",
                    "需方匹配必须提供报关单“生产销售单位”证据（declaration_evidence），绝不能仅凭基础档或文件名。",
                    ("buyer",),
                    ("buyer",),
                )
            )
        else:
            d_src = str(decl_ev.get("source_name") or "").strip()
            d_id = str(decl_ev.get("declaration_id") or "").strip()
            d_loc = str(decl_ev.get("location") or decl_ev.get("region") or "").strip()
            d_orig = str(decl_ev.get("original_text") or "").strip()
            loc_lower = f"{d_loc} {buyer_obj.get('reason', '')}".casefold()

            if d_src not in decl_sources and d_id not in decl_by_id:
                findings.append(
                    reask.Finding(
                        "$.buyer.declaration_evidence",
                        "C2_BUYER_DECL_SOURCE_INVALID",
                        f"需方报关证据来源 {d_src!r} 不在候选报关单中（不能使用开票记录、文件名或工作表名充需方）。",
                        ("buyer",),
                        ("buyer",),
                    )
                )
            elif any(tok in d_loc.casefold() for tok in _INVALID_BUYER_LOCATION_TOKENS):
                findings.append(
                    reask.Finding(
                        "$.buyer.declaration_evidence",
                        "C2_BUYER_INVALID_DECLARATION_ROLE",
                        f"需方证据位置 {d_loc!r} 疑似来自境内发货人/代理/文件名/工作表名，必须取报关单“生产销售单位”。",
                        ("buyer",),
                        ("buyer",),
                    )
                )
            else:
                # 核对原文不能冒充生产销售单位（若报关单已明确抽到生产销售单位，必须与之一致）
                ref_decl = decl_by_id.get(d_id) or next((d for d in candidate_decls if d.source_name == d_src), None)
                if ref_decl is not None and ref_decl.buyer_unit.get("value"):
                    actual_bu = str(ref_decl.buyer_unit["value"]).strip()
                    actual_bu_orig = " ".join(
                        str(e.get("original_text") or "") for e in ref_decl.buyer_unit.get("evidence", ())
                    )
                    if _norm_text(d_orig) and _norm_text(actual_bu) not in _norm_text(d_orig) and _norm_text(d_orig) not in _norm_text(actual_bu) and _norm_text(d_orig) not in _norm_text(actual_bu_orig):
                        findings.append(
                            reask.Finding(
                                "$.buyer.declaration_evidence",
                                "C2_BUYER_MISMATCH_PRODUCTION_UNIT",
                                f"需方报关证据原文 {d_orig!r} 与报关单生产销售单位 {actual_bu!r} 不符（严禁以境内发货人或代理充需方）。",
                                ("buyer",),
                                ("buyer",),
                            )
                        )
                    elif b_name and _norm_text(b_name) != _norm_text(actual_bu) and _norm_text(actual_bu) not in _norm_text(b_name) and _norm_text(b_name) not in _norm_text(actual_bu):
                        # 同时检查非生产销售单位误判
                        if "境内发货人" in loc_lower or not company_index.workbooks:
                            pass
                        findings.append(
                            reask.Finding(
                                "$.buyer.name",
                                "C2_BUYER_MISMATCH_PRODUCTION_UNIT",
                                f"需方名称 {b_name!r} 与报关单生产销售单位 {actual_bu!r} 不一致，请核对后修正或标为 missing。",
                                ("buyer",),
                                ("buyer",),
                            )
                        )

        if not isinstance(mast_ev, Mapping):
            findings.append(
                reask.Finding(
                    "$.buyer.master_evidence",
                    "C2_BUYER_MASTER_EVIDENCE_MISSING",
                    "需方匹配必须提供公司基础档（company_master）单元格证据。",
                    ("buyer",),
                    ("buyer",),
                )
            )
        else:
            m_src = str(mast_ev.get("source_name") or "").strip()
            m_sheet = str(mast_ev.get("sheet") or "").strip()
            name_cell_coord = _canonical_coord(mast_ev.get("name_cell"))
            addr_cell_coord = _canonical_coord(mast_ev.get("address_cell"))
            ws_m = company_index.get_worksheet(m_src, m_sheet)
            if ws_m is None or name_cell_coord is None:
                findings.append(
                    reask.Finding(
                        "$.buyer.master_evidence",
                        "C2_BUYER_COMPANY_MASTER_NOT_FOUND",
                        f"需方公司基础档来源 {m_src!r} / {m_sheet!r} / {mast_ev.get('name_cell')!r} 不存在（不能用工厂基础档或文件名）。",
                        ("buyer",),
                        ("buyer",),
                    )
                )
            else:
                name_fact = company_index.read_cell(m_src, m_sheet, name_cell_coord)
                if not _read_cell_matches(name_fact, b_name):
                    findings.append(
                        reask.Finding(
                            "$.buyer.master_evidence",
                            "C1_BUYER_MASTER_READBACK_MISMATCH",
                            f"需方名称 {b_name!r} 未在公司基础档 {m_sheet}!{name_cell_coord} 回读到。",
                            ("buyer",),
                            ("buyer",),
                        )
                    )
                if b_addr:
                    if addr_cell_coord is None:
                        findings.append(
                            reask.Finding(
                                "$.buyer.master_evidence",
                                "C2_BUYER_ADDRESS_CELL_MISSING",
                                "需方给出了地址但缺少公司基础档 address_cell 证据。",
                                ("buyer",),
                                ("buyer",),
                            )
                        )
                    else:
                        addr_fact = company_index.read_cell(m_src, m_sheet, addr_cell_coord)
                        if not _read_cell_matches(addr_fact, b_addr) or not _same_entity_row(ws_m, name_cell_coord, addr_cell_coord):
                            findings.append(
                                reask.Finding(
                                    "$.buyer.master_evidence",
                                    "C2_BUYER_ADDRESS_MISMATCH",
                                    f"需方地址 {b_addr!r} 在公司基础档 {m_sheet}!{addr_cell_coord} 回读失败或与名称不在同一公司行。",
                                    ("buyer",),
                                    ("buyer",),
                                )
                            )

    # --- 2. 逐组检验供方（C2/C13）、商品行（C2/C8/C13）与全覆盖 ---
    expected_keys = set(_expected_ledger_ref_keys(records))
    selected_rows = {key[:3] for key in expected_keys}

    def check_refs(entry: Mapping[str, Any], path: str) -> None:
        for ref in entry.get("ledger_refs") or ():
            if not isinstance(ref, Mapping):
                continue
            key = (str(ref.get("source_name") or ""), str(ref.get("sheet") or ""), int(ref.get("row") or 0))
            if key not in selected_rows:
                findings.append(reask.Finding(
                    path, "RELATE_LEDGER_ROW_NOT_SELECTED",
                    f"《{key[0]}》{key[1]} 第{key[2]}行不在本合同已选开票记录中，不能引用。请重新核对归属。",
                    ("groups", "other_items"),
                ))
                break

    for idx, entry in enumerate(payload.get("other_items") or ()):
        if isinstance(entry, Mapping):
            check_refs(entry, f"$.other_items[{idx}]")

    seen_ledger_keys: set[tuple[str, str, int, int]] = set()
    # (decl_sha, decl_id, item_no) -> set of factory short names (C8 跨组防复用)
    item_group_claims: dict[tuple[str, str, int], set[str]] = {}

    for g_idx, grp in enumerate(payload["groups"]):
        if not isinstance(grp, Mapping):
            continue
        short_name = str(grp.get("factory_short_name") or "").strip()
        sup_obj = grp.get("supplier")
        line_matches = grp.get("line_matches") or []

        # 2a. 供方（C2 + C13）
        sup_source = ""
        sup_sheet = ""
        sup_name_coord: str | None = None
        sup_legal_name = ""

        if isinstance(sup_obj, Mapping):
            sup_status = str(sup_obj.get("status") or "missing").strip()
            sup_source = str(sup_obj.get("source_name") or "").strip()
            sup_sheet = str(sup_obj.get("sheet") or "").strip()
            sup_legal_name = str(sup_obj.get("legal_name") or "").strip()
            sup_addr = str(sup_obj.get("address") or "").strip() if sup_obj.get("address") is not None else ""
            sup_name_coord = _canonical_coord(sup_obj.get("name_cell"))
            sup_addr_coord = _canonical_coord(sup_obj.get("address_cell"))

            if sup_status == "matched":
                ws_f = factory_index.get_worksheet(sup_source, sup_sheet)
                if ws_f is None or sup_name_coord is None or not sup_legal_name:
                    findings.append(
                        reask.Finding(
                            f"$.groups[{g_idx}].supplier",
                            "C2_SUPPLIER_NOT_FROM_FACTORY_MASTER",
                            f"供方 {short_name!r} 的全称证据必须在工厂基础档中且定位到有效单元格（不能用简称或开票记录充全称）。",
                            (f"groups[{g_idx}].supplier",),
                            ("supplier",),
                        )
                    )
                else:
                    name_fact = factory_index.read_cell(sup_source, sup_sheet, sup_name_coord)
                    if not _whole_supplier_cell_matches(name_fact, sup_legal_name):
                        findings.append(
                            reask.Finding(
                                f"$.groups[{g_idx}].supplier.name_cell",
                                "C1_SUPPLIER_NAME_MISMATCH",
                                f"供方全称 {sup_legal_name!r} 未在工厂基础档 {sup_sheet}!{sup_name_coord} 回读到或为占位词。",
                                (f"groups[{g_idx}].supplier",),
                                ("supplier",),
                            )
                        )
                    if sup_addr:
                        if sup_addr_coord is None:
                            findings.append(
                                reask.Finding(
                                    f"$.groups[{g_idx}].supplier.address_cell",
                                    "C2_SUPPLIER_ADDRESS_CELL_MISSING",
                                    f"供方 {short_name!r} 填了地址但缺少工厂基础档 address_cell。",
                                    (f"groups[{g_idx}].supplier",),
                                    ("supplier",),
                                )
                            )
                        else:
                            addr_fact = factory_index.read_cell(sup_source, sup_sheet, sup_addr_coord)
                            if not _whole_supplier_cell_matches(addr_fact, sup_addr):
                                findings.append(
                                    reask.Finding(
                                        f"$.groups[{g_idx}].supplier.address_cell",
                                        "C1_SUPPLIER_ADDRESS_MISMATCH",
                                        f"供方地址 {sup_addr!r} 未在工厂基础档 {sup_sheet}!{sup_addr_coord} 回读到。",
                                        (f"groups[{g_idx}].supplier",),
                                        ("supplier",),
                                    )
                                )
                            elif not _same_entity_row(ws_f, sup_name_coord, sup_addr_coord):
                                findings.append(
                                    reask.Finding(
                                        f"$.groups[{g_idx}].supplier",
                                        "C13_SUPPLIER_NAME_ADDR_CROSS_ROW",
                                        f"供方名称（{sup_name_coord}）与地址（{sup_addr_coord}）未出自工厂基础档同一法人行。",
                                        (f"groups[{g_idx}].supplier",),
                                        ("supplier",),
                                    )
                                )

                    rows = _supplier_rows(factory_index, sup_obj, short_name)
                    alias_problem = _supplier_alias_problem(factory_index, sup_obj, short_name)
                    if not alias_problem and len(rows) > 1:
                        records_by_key = {(r.source_name, r.sheet, r.row): r for r in records}
                        items, matched_records = _supplier_group_sources(line_matches, records_by_key, decl_items_by_id)
                        if _supplier_distinction(factory_index, sup_obj, rows, items, matched_records) is None:
                            names = "、".join(row.name.display_text for row in rows)
                            alias_problem = f"简称「{short_name}」对应多个已回读法人（{names}），缺少有效区分依据。"
                    if alias_problem:
                        findings.append(
                            reask.Finding(
                                f"$.groups[{g_idx}].supplier",
                                "C13_AMBIGUOUS_SUPPLIER_NOT_DISAMBIGUATED",
                                alias_problem + "请引用所选与备选法人行的区分依据，或设为 ambiguous 并清空全称和地址。",
                                (f"groups[{g_idx}].supplier",),
                                ("supplier",),
                            )
                        )

            if sup_status in {"matched", "ambiguous"}:
                candidates = sup_obj.get("candidates")
                if sup_status == "ambiguous" and (not isinstance(candidates, list) or len(candidates) < 2):
                    findings.append(
                        reask.Finding(
                            f"$.groups[{g_idx}].supplier.candidates",
                            "C13_AMBIGUOUS_CANDIDATES_MISSING",
                            f"供方 {short_name!r} 标为 ambiguous 时必须在 candidates 中保留至少 2 个候选法人。",
                            (f"groups[{g_idx}].supplier",),
                            ("supplier",),
                        )
                    )
                for c_idx, candidate in enumerate(candidates if isinstance(candidates, list) else ()):
                    path = f"$.groups[{g_idx}].supplier.candidates[{c_idx}]"
                    scope = (f"groups[{g_idx}].supplier",)
                    row = _read_supplier_row(
                        factory_index, candidate, source_name=sup_source, sheet=sup_sheet,
                    ) if isinstance(candidate, Mapping) else None
                    if row is None:
                        findings.append(reask.Finding(path, "C1_CANDIDATE_NOT_IN_MASTER", "候选法人名称在所引基础档格回读失败。", scope, ("supplier",)))
                    elif candidate.get("address") and row.address is None:
                        findings.append(reask.Finding(path, "C13_CANDIDATE_CROSS_ROW", "候选地址未在与名称同一法人行的所引格回读到。", scope, ("supplier",)))

        if _factory_default_origin_claims(grp) and _factory_default_origin(factory_index, grp) is None:
            path = f"groups[{g_idx}].factory_default_origin"
            findings.append(reask.Finding(
                "$." + path, "C1_ORIGIN_READBACK_MISMATCH",
                "请核对本组与供方声明的默认货源地，同一工厂行及货源地必须能回读到一致的原格；无法定位时请留空。",
                (path,), ("origin",),
            ))

        # 2b. 明细行匹配（C2 商品来源门禁 + C8 防跨组复用 + C13 产品级货源地绑定）
        group_sup_unique = (
            isinstance(sup_obj, Mapping)
            and str(sup_obj.get("status") or "").strip() == "matched"
            and not any(f.path.startswith(f"$.groups[{g_idx}].supplier") for f in findings)
        )
        effective_sup = sup_obj if group_sup_unique else None
        group_factory_known = bool(short_name) and short_name != "未识别工厂"
        factory_mismatch_descs: list[str] = []
        seen_factory_check_rows: set[tuple[str, str, int]] = set()

        for l_idx, lm in enumerate(line_matches if isinstance(line_matches, list) else ()):
            if not isinstance(lm, Mapping):
                continue
            check_refs(lm, f"$.groups[{g_idx}].line_matches[{l_idx}]")
            m_status = str(lm.get("match_status") or "matched").strip()
            for lr in lm.get("ledger_refs") or ():
                if not isinstance(lr, Mapping):
                    continue
                lr_src = str(lr.get("source_name") or "")
                lr_sh = str(lr.get("sheet") or "")
                lr_row = int(lr.get("row") or 0)
                lkey = (
                    lr_src,
                    lr_sh,
                    lr_row,
                    int(lr.get("quantity_item_index") or 1),
                )
                seen_ledger_keys.add(lkey)
                if row_factory_raw is not None and lr_row >= 1:
                    rk = (lr_src, lr_sh, lr_row)
                    if rk not in seen_factory_check_rows:
                        seen_factory_check_rows.add(rk)
                        raw_fac = row_factory_raw.get(rk)
                        if raw_fac and raw_fac.strip():
                            same_fac = group_factory_known and is_same_factory_for_supplier(
                                raw_fac,
                                effective_sup,
                                factory_index,
                                group_factory=short_name,
                            )
                            if not same_fac:
                                factory_mismatch_descs.append(f"{lr_sh}第{lr_row}行（工厂原值：{raw_fac.strip()}）")

            if m_status != "matched":
                continue

            d_id = str(lm.get("declaration_id") or "").strip()
            i_no = lm.get("item_no")
            decl = decl_by_id.get(d_id)
            decl_item = decl_items_by_id.get(d_id, {}).get(i_no) if type(i_no) is int else None
            if decl is None or decl_item is None:
                findings.append(
                    reask.Finding(
                        f"$.groups[{g_idx}].line_matches[{l_idx}]",
                        "C2_DECLARATION_ITEM_NOT_FOUND",
                        f"匹配引用的报关单 {d_id!r} 第 {i_no!r} 项不存在。",
                        (f"groups[{g_idx}].line_matches[{l_idx}]",),
                    )
                )
                continue

            # C8 跨组复用登记
            item_key = (decl.sha256, decl.declaration_id, decl_item.item_no)
            item_group_claims.setdefault(item_key, set()).add(short_name or f"group_{g_idx}")

            # C2 检查模型是否试图用基础档“看订单”或非报关来源充当品名/型号/单位/数量
            claims = _extract_item_field_claims(lm)
            for fname, fclaim in claims.items():
                if not isinstance(fclaim, Mapping):
                    if fname == "specification" and isinstance(fclaim, str) and is_placeholder_text(fclaim):
                        findings.append(
                            reask.Finding(
                                f"$.groups[{g_idx}].line_matches[{l_idx}].{fname}",
                                "C2_ITEM_EVIDENCE_NOT_ON_DECLARATION",
                                f"规格型号 {fclaim!r} 属于来源占位词（如“看订单”），不能作为型号，请置 null。",
                                (f"groups[{g_idx}].line_matches[{l_idx}]",),
                                (fname,),
                            )
                        )
                    continue
                c_val = fclaim.get("value")
                c_src = str(fclaim.get("source_name") or "").strip()
                c_orig = str(fclaim.get("original_text") or "").strip()
                c_loc = str(fclaim.get("location") or fclaim.get("region") or "").strip()
                if c_val is None and not c_orig:
                    continue
                bad_source = bool(c_src and c_src != decl.source_name)
                bad_placeholder = is_placeholder_text(c_val) or is_placeholder_text(c_orig)
                bad_loc = "基础档" in c_loc or "看订单" in c_loc or "开票记录" in c_loc
                if bad_source or bad_placeholder or bad_loc:
                    findings.append(
                        reask.Finding(
                            f"$.groups[{g_idx}].line_matches[{l_idx}].{fname}",
                            "C2_ITEM_EVIDENCE_NOT_ON_DECLARATION",
                            (
                                f"商品字段 {fname} 的证据必须在报关单《{decl.source_name}》上，"
                                f"严禁引用 {c_src or c_loc or '基础档'} 或“{c_val or c_orig}”占位词。"
                            ),
                            (f"groups[{g_idx}].line_matches[{l_idx}]",),
                            (fname,),
                        )
                    )

            # C13 产品级基础档货源地与单位行一致性检查
            fpe = lm.get("factory_product_evidence")
            if isinstance(fpe, Mapping):
                p_src = str(fpe.get("source_name") or "").strip()
                p_sheet = str(fpe.get("sheet") or "").strip()
                ws_p = factory_index.get_worksheet(p_src, p_sheet)
                prod_coord = _canonical_coord(fpe.get("product_cell"))
                unit_coord = _canonical_coord(fpe.get("unit_cell"))
                orig_coord = _canonical_coord(fpe.get("origin_cell"))
                p_orig_txt = str(fpe.get("origin_original_text") or "").strip()

                if p_orig_txt and is_placeholder_text(p_orig_txt):
                    findings.append(
                        reask.Finding(
                            f"$.groups[{g_idx}].line_matches[{l_idx}].factory_product_evidence",
                            "C13_ORIGIN_PLACEHOLDER_INVALID",
                            f"货源地引用了来源占位词 {p_orig_txt!r}，不能作为有效货源地。",
                            (f"groups[{g_idx}].line_matches[{l_idx}].factory_product_evidence",),
                            ("origin",),
                        )
                    )
                elif ws_p is not None and (prod_coord or orig_coord or unit_coord):
                    anchor_coord = prod_coord or orig_coord or unit_coord
                    assert anchor_coord is not None
                    if orig_coord is not None:
                        o_fact = factory_index.read_cell(p_src, p_sheet, orig_coord)
                        if o_fact is None or is_placeholder_text(o_fact.display_text):
                            findings.append(
                                reask.Finding(
                                    f"$.groups[{g_idx}].line_matches[{l_idx}].factory_product_evidence",
                                    "C1_ORIGIN_CELL_INVALID",
                                    f"货源地单元格 {p_sheet}!{orig_coord} 为空或占位词。",
                                    (f"groups[{g_idx}].line_matches[{l_idx}].factory_product_evidence",),
                                    ("origin",),
                                )
                            )
                        elif p_orig_txt and not _read_cell_matches(o_fact, p_orig_txt):
                            findings.append(
                                reask.Finding(
                                    f"$.groups[{g_idx}].line_matches[{l_idx}].factory_product_evidence",
                                    "C1_ORIGIN_READBACK_MISMATCH",
                                    f"货源地原文 {p_orig_txt!r} 与 {p_sheet}!{orig_coord} 不符。",
                                    (f"groups[{g_idx}].line_matches[{l_idx}].factory_product_evidence",),
                                    ("origin",),
                                )
                            )
                        elif prod_coord and not _same_entity_row(ws_p, prod_coord, orig_coord):
                            findings.append(
                                reask.Finding(
                                    f"$.groups[{g_idx}].line_matches[{l_idx}].factory_product_evidence",
                                    "C13_ORIGIN_PRODUCT_CROSS_ROW",
                                    f"产品单元格 {prod_coord} 与货源地单元格 {orig_coord} 不在同一产品行（不可跨产品行借用货源地）。",
                                    (f"groups[{g_idx}].line_matches[{l_idx}].factory_product_evidence",),
                                    ("origin",),
                                )
                            )
                    if prod_coord and unit_coord and not _same_entity_row(ws_p, prod_coord, unit_coord):
                        findings.append(
                            reask.Finding(
                                f"$.groups[{g_idx}].line_matches[{l_idx}].factory_product_evidence",
                                "C13_UNIT_PRODUCT_CROSS_ROW",
                                f"产品单元格 {prod_coord} 与单位单元格 {unit_coord} 不在同一产品行。",
                                (f"groups[{g_idx}].line_matches[{l_idx}].factory_product_evidence",),
                                ("unit",),
                            )
                        )
                    # 若同工作表有供方法人名，检查产品行上的法人名不能冲突
                    if sup_name_coord and sup_legal_name and p_src == sup_source and p_sheet == sup_sheet:
                        sup_col = _parse_coord(sup_name_coord)
                        anc_parsed = _parse_coord(anchor_coord)
                        if sup_col and anc_parsed:
                            row_legal = factory_index.read_cell(p_src, p_sheet, f"{sup_col[0]}{anc_parsed[1]}")
                            if row_legal and row_legal.display_text.strip() and _norm_text(row_legal.display_text) != _norm_text(sup_legal_name):
                                findings.append(
                                    reask.Finding(
                                        f"$.groups[{g_idx}].line_matches[{l_idx}].factory_product_evidence",
                                        "C13_PRODUCT_ROW_WRONG_LEGAL_ENTITY",
                                        f"产品证据行 {anchor_coord} 属于法人 {row_legal.display_text!r}，与已选供方 {sup_legal_name!r} 不符。",
                                        (f"groups[{g_idx}].line_matches[{l_idx}].factory_product_evidence",),
                                        ("origin",),
                                    )
                                )

        if factory_mismatch_descs:
            grp_label = short_name if group_factory_known else "未写明"
            findings.append(
                reask.Finding(
                    f"$.groups[{g_idx}].factory_consistency",
                    "RELATE_GROUP_FACTORY_MISMATCH",
                    (
                        f"组「{grp_label}」中包含工厂原值与组工厂不一致的开票记录："
                        f"{'、'.join(factory_mismatch_descs)}；同一合同不同工厂必须拆分为独立组。"
                    ),
                    ("groups", "unmatched_ledger_rows"),
                )
            )

    # C8 检查：同一报关项跨组复用
    for (_sha, d_id, item_no), owners in item_group_claims.items():
        if len(owners) > 1:
            findings.append(
                reask.Finding(
                    f"$.c8[{d_id}#{item_no}]",
                    "C8_DECLARATION_ITEM_REUSED",
                    f"报关单 {d_id} 第 {item_no} 项被多个不同工厂组同时引用（{sorted(owners)}）；同一报关项绝不能被两组重复使用。",
                    ("groups", "unmatched_ledger_rows"),
                )
            )

    missing_items = [
        f"{decl.source_name} 第{item.item_no}项"
        for decl, item, entry in _pending_items(payload, candidate_decls)
        if entry.get("status") != "uncertain"
    ]
    if missing_items:
        findings.append(reask.Finding(
            "$.other_items", "RELATE_DECLARATION_ITEM_UNCOVERED",
            "请核对以下未说明去向的报关项，归属明确时补到对应开票行，不确定或明确不属本批时列入 other_items："
            + "、".join(missing_items), ("groups", "other_items"),
        ))

    # 未匹配列覆盖检查
    for u_item in payload.get("unmatched_ledger_rows") or ():
        if not isinstance(u_item, Mapping):
            continue
        seen_ledger_keys.add(
            (
                str(u_item.get("source_name") or ""),
                str(u_item.get("sheet") or ""),
                int(u_item.get("row") or 0),
                int(u_item.get("quantity_item_index") or 1),
            )
        )
    missing_refs = sorted(expected_keys - seen_ledger_keys)
    if missing_refs:
        findings.append(
            reask.Finding(
                "$.coverage",
                "RELATE_LEDGER_ROW_UNCOVERED",
                f"仍有开票记录未出现在 groups.line_matches 或 unmatched_ledger_rows 中：{missing_refs}",
                ("groups", "unmatched_ledger_rows"),
            )
        )

    return findings


def _merge_relate_payload(current: dict[str, Any], patch: object) -> dict[str, Any]:
    if not isinstance(patch, Mapping):
        return current
    if patch.get("_truncated") or patch.get("_parse_error"):
        return {**current, "_truncated": True, "_parse_error": patch.get("_parse_error")}
    merged = copy.deepcopy(current)
    merged.pop("_truncated", None)
    merged.pop("_parse_error", None)
    for key in ("contract_no", "declaration_assessment", "buyer", "groups", "unmatched_ledger_rows", "other_items"):
        if key in patch and patch[key] is not None:
            merged[key] = copy.deepcopy(patch[key])
    return merged


# ---------------------------------------------------------------------------
# 最终结果物化与留空/提示落地
# ---------------------------------------------------------------------------


def _build_field_from_evidences(
    value: Any,
    *,
    source: str,
    evidences: Sequence[Mapping[str, Any]],
    forced_state: str | None = None,
    notes: Sequence[str] = (),
) -> dict[str, Any]:
    if value is None or (isinstance(value, str) and not value.strip()):
        return make_field_value(
            None,
            state=forced_state if forced_state in {"缺失", "冲突"} else "缺失",
            source=source,
            evidence=evidences,
            notes=notes,
        )
    readbacks = [ev.get("readback") for ev in evidences]
    state = forced_state or "通过"
    if state == "通过":
        if source in {"原件抽取", "基础档"} and not evidences:
            state = "待复核"
        elif any(rb in {"看图识别", "不符"} for rb in readbacks):
            state = "待复核"
    return make_field_value(value, state=state, source=source, evidence=evidences, notes=notes)


def _materialize_contract_result(
    contract_display: str,
    payload: Mapping[str, Any],
    remaining_findings: Sequence[reask.Finding],
    *,
    records: Sequence[LedgerRecord],
    candidate_decls: Sequence[ExtractedDeclaration],
    company_index: MasterIndex,
    factory_index: MasterIndex,
    all_decl_claims_out: dict[tuple[str, str, int], str],
    row_factory_raw: Mapping[tuple[str, str, int], str | None] | None = None,
) -> tuple[list[RelatedContractGroup], list[RelateUnassignedItem], list[dict[str, Any]]]:
    """依据最终校验状态把合同关联结果物化为组、未匹配行与目录提示。"""
    groups_out: list[RelatedContractGroup] = []
    unassigned_out: list[RelateUnassignedItem] = []
    notices_out: list[dict[str, Any]] = []

    rec_by_row_key = {(r.source_name, r.sheet, r.row): r for r in records}
    decl_by_id = {d.declaration_id: d for d in candidate_decls}
    decl_items_by_id: dict[str, dict[int, DeclarationItem]] = {
        d.declaration_id: {it.item_no: it for it in d.items} for d in candidate_decls
    }

    # 若重问后仍存在截断/完全无效结构，整合同入 unassigned 并报重要提示
    if payload.get("_truncated") or not isinstance(payload.get("groups"), list):
        for rec in records:
            unassigned_out.append(
                RelateUnassignedItem(
                    source_name=rec.source_name,
                    sheet=rec.sheet,
                    row=rec.row,
                    cell=rec.pending_cell,
                    contract_no=contract_display,
                    factory=rec.factory.get("value"),
                    product_name=rec.product_name.get("value"),
                    reason="关联调用结果被截断或未形成合法结构",
                )
            )
        trunc_sources = [
            {"file": src, "sheet": sh, "row": rno}
            for src, sh, rno in dict.fromkeys(
                (r.source_name, r.sheet, r.row)
                for r in records
                if r.source_name and r.sheet and r.row >= 1
            )
        ]
        notices_out.append(
            build_catalog_notice(
                "unreadable_or_truncated",
                title=f"{contract_display}关联未完整"[:20],
                message=f"合同 {contract_display} 在关联重判后仍未取得完整结构化结果，受影响行未生成合同。",
                effect=f"合同 {contract_display} 共 {len(records)} 行已列入未生成清单。",
                action="请核对相关报关单及基础档内容后重新运行。",
                sources=trunc_sources,
                group_key=f"unreadable_relate:{contract_display}",
            )
        )
        return groups_out, unassigned_out, notices_out

    # 重问后仍引用未选行的对应不采用，保留原索引，交由既有的未覆盖行、归属未定处理。
    rejected = {f.path for f in remaining_findings if f.code == "RELATE_LEDGER_ROW_NOT_SELECTED"}
    if rejected:
        payload = dict(payload)
        payload["groups"] = [
            dict(group, line_matches=[
                None if f"$.groups[{i}].line_matches[{j}]" in rejected else line
                for j, line in enumerate(group.get("line_matches") or ())
            ]) if isinstance(group, Mapping) else group
            for i, group in enumerate(payload["groups"])
        ]
        payload["other_items"] = [entry for i, entry in enumerate(payload.get("other_items") or ())
                                  if f"$.other_items[{i}]" not in rejected]

    # 1. C8 重复副本 / 版本冲突检测与提示
    det_diffs = _detect_declaration_differences(candidate_decls)
    assess = payload.get("declaration_assessment") if isinstance(payload.get("declaration_assessment"), Mapping) else {}
    assess_kind = str(assess.get("duplicate_or_conflict") or "none").strip()
    model_diffs = [d for d in (assess.get("differences") or ()) if isinstance(d, Mapping)]
    all_diffs = det_diffs or model_diffs

    has_version_conflict = bool(all_diffs) or assess_kind == "version_conflict"
    is_duplicate_decl = (not has_version_conflict) and (len(candidate_decls) > 1 or assess_kind == "duplicate")

    conflicted_decl_header_fields: set[str] = set()
    conflicted_decl_item_fields: dict[int, set[str]] = {}
    if has_version_conflict:
        diff_desc_parts: list[str] = []
        for diff in all_diffs:
            f = str(diff.get("field") or "")
            if f in {"declaration_date", "buyer_unit"}:
                conflicted_decl_header_fields.add(f)
            elif f.startswith("item_") and "." in f:
                ino_part, fname_part = f[5:].split(".", 1)
                if ino_part.isdigit():
                    conflicted_decl_item_fields.setdefault(int(ino_part), set()).add(fname_part)
            s1 = str(diff.get("first_source") or "")
            v1 = str(diff.get("first_value") or "")
            s2 = str(diff.get("second_source") or "")
            v2 = str(diff.get("second_value") or "")
            diff_desc_parts.append(f"{s1}为“{v1}”对 {s2}为“{v2}”")
        diff_text = "；".join(diff_desc_parts) or str(assess.get("conflict_summary") or "两份报关单关键内容存在实质差异")
        notices_out.append(
            build_catalog_notice(
                "duplicate_or_version_conflict_declaration",
                title=f"{contract_display}报关单版本冲突"[:20],
                message=f"合同 {contract_display} 存在多份版本冲突报关单：{diff_text}。",
                effect="未重复计量；存在差异的字段已标为冲突并留空，避免误用旧版本。",
                action="请仅保留有效的那一份报关单文件后重新运行。",
                sources=[{"file": d.source_name, "page": d.pages[0] if d.pages else 1, "region": "报关单版本"} for d in candidate_decls],
                group_key=f"dup_decl_conflict:{contract_display}",
            )
        )
    elif is_duplicate_decl:
        names = "、".join(dict.fromkeys(d.source_name for d in candidate_decls))
        notices_out.append(
            build_catalog_notice(
                "duplicate_or_version_conflict_declaration",
                title=f"{contract_display}报关单重复"[:20],
                message=f"合同 {contract_display} 在《{names}》中重复出现且核心内容一致。",
                effect="只按一份报关单计入合同，未重复计量。",
                action="可移除多余的重复报关单副本以免下次继续提示。",
                sources=[{"file": d.source_name, "page": d.pages[0] if d.pages else 1, "region": "报关单"} for d in candidate_decls],
                group_key=f"dup_decl_same:{contract_display}",
            )
        )

    # 2. 索引剩余未闭合 Findings
    buyer_findings = [f for f in remaining_findings if f.path.startswith("$.buyer")]
    c8_reused_keys: set[tuple[str, str, int]] = set()
    for f in remaining_findings:
        if f.code == "C8_DECLARATION_ITEM_REUSED" and f.path.startswith("$.c8["):
            inner = f.path[5:-1]
            if "#" in inner:
                parts = inner.rsplit("#", 1)
                if len(parts) == 2 and parts[1].isdigit() and parts[0] in decl_by_id:
                    d_obj = decl_by_id[parts[0]]
                    c8_reused_keys.add((d_obj.sha256, d_obj.declaration_id, int(parts[1])))

    # 同时检查跨合同全局 C8（绝不允许已被其他合同占用的同一报关项再次落入本合同组）
    raw_groups = [g for g in payload.get("groups") or () if isinstance(g, Mapping)]
    # 预先统计本合同内部跨组冲突的 item_key
    local_claims: dict[tuple[str, str, int], set[int]] = {}
    for g_idx, grp in enumerate(raw_groups):

        for lm in grp.get("line_matches") or ():
            if not isinstance(lm, Mapping) or str(lm.get("match_status") or "matched") != "matched":
                continue
            d_id = str(lm.get("declaration_id") or "")
            i_no = lm.get("item_no")
            decl = decl_by_id.get(d_id)
            if decl and type(i_no) is int and i_no in decl_items_by_id.get(d_id, {}):
                local_claims.setdefault((decl.sha256, decl.declaration_id, i_no), set()).add(g_idx)
    for k, owners in local_claims.items():
        if len(owners) > 1 or k in all_decl_claims_out:
            c8_reused_keys.add(k)

    # 只限制可能受影响的开票行。未能定位时，同合同各组均须核实。
    pending_items: dict[tuple[str, str, int], list[str]] = {}
    for decl, item, entry in _pending_items(payload, candidate_decls):
        refs = {
            (ref.get("source_name"), ref.get("sheet"), ref.get("row"))
            for ref in entry.get("ledger_refs") or () if isinstance(ref, Mapping)
        }
        targets = refs.intersection(rec_by_row_key) or rec_by_row_key.keys()
        label = f"{decl.source_name} 第{item.item_no}项 {item.specification.get('value') or item.product_name.get('value') or ''}"
        for row_key in targets:
            pending_items.setdefault(row_key, []).append(label)

    # 3. 需方物化（C2）
    buyer_obj = payload.get("buyer") if isinstance(payload.get("buyer"), Mapping) else {}
    primary_decl = candidate_decls[0] if candidate_decls else None
    decl_buyer_raw = primary_decl.buyer_unit.get("value") if primary_decl else None

    if "buyer_unit" in conflicted_decl_header_fields:
        all_bu_evs = [
            ev
            for d in candidate_decls
            for ev in d.buyer_unit.get("evidence", ())
        ]
        buyer_match = BuyerMatch(
            status="conflict",
            name=make_field_value(None, state="冲突", source="基础档", evidence=all_bu_evs),
            address=make_field_value(None, state="冲突", source="基础档", evidence=[]),
            declaration_buyer_text=str(decl_buyer_raw) if decl_buyer_raw else None,
            reason="多份报关单生产销售单位不一致",
        )
    elif buyer_findings or str(buyer_obj.get("status") or "") != "matched":
        decl_bu_evs = list(primary_decl.buyer_unit.get("evidence", ())) if primary_decl else []
        reason = (
            "；".join(f.message for f in buyer_findings)
            if buyer_findings
            else str(buyer_obj.get("reason") or "报关单生产销售单位未在公司基础档找到匹配记录")
        )
        buyer_match = BuyerMatch(
            status="missing",
            name=make_field_value(None, state="缺失", source="基础档", evidence=[]),
            address=make_field_value(None, state="缺失", source="基础档", evidence=[]),
            declaration_buyer_text=str(decl_buyer_raw) if decl_buyer_raw else None,
            reason=reason,
        )
    else:
        decl_ev_raw = buyer_obj.get("declaration_evidence") or {}
        mast_ev_raw = buyer_obj.get("master_evidence") or {}
        b_name = str(buyer_obj.get("name") or "").strip()
        b_addr = str(buyer_obj.get("address") or "").strip() if buyer_obj.get("address") is not None else None

        # 组装双证据：报关单生产销售单位 + 公司基础档
        ref_decl = decl_by_id.get(str(decl_ev_raw.get("declaration_id") or "")) or primary_decl
        decl_evs: list[dict[str, str]] = []
        if ref_decl is not None and ref_decl.buyer_unit.get("evidence"):
            decl_evs.extend(dict(e) for e in ref_decl.buyer_unit["evidence"])
        elif decl_ev_raw.get("source_name"):
            decl_evs.append(
                make_evidence(
                    str(decl_ev_raw["source_name"]),
                    str(decl_ev_raw.get("location") or "生产销售单位"),
                    str(decl_ev_raw.get("original_text") or b_name),
                    "已核对",
                )
            )
        m_src = str(mast_ev_raw.get("source_name") or "")
        m_sheet = str(mast_ev_raw.get("sheet") or "")
        m_nc = _canonical_coord(mast_ev_raw.get("name_cell"))
        m_ac = _canonical_coord(mast_ev_raw.get("address_cell"))
        m_name_fact = company_index.read_cell(m_src, m_sheet, m_nc) if m_nc else None
        m_addr_fact = company_index.read_cell(m_src, m_sheet, m_ac) if m_ac else None

        name_evs = list(decl_evs)
        if m_nc:
            name_evs.append(
                make_evidence(
                    m_src,
                    f"{m_sheet}!{m_nc}",
                    m_name_fact.display_text if m_name_fact else b_name,
                    "已核对",
                )
            )
        addr_evs = (
            [
                make_evidence(
                    m_src,
                    f"{m_sheet}!{m_ac}",
                    m_addr_fact.display_text if m_addr_fact else (b_addr or ""),
                    "已核对",
                )
            ]
            if (m_ac and b_addr)
            else []
        )
        buyer_match = BuyerMatch(
            status="matched",
            name=_build_field_from_evidences(b_name, source="基础档", evidences=name_evs),
            address=(
                _build_field_from_evidences(b_addr, source="基础档", evidences=addr_evs)
                if b_addr
                else make_field_value(None, state="缺失", source="基础档", evidence=[])
            ),
            declaration_buyer_text=str(decl_buyer_raw) if decl_buyer_raw else b_name,
            reason=str(buyer_obj.get("reason") or ""),
        )

    # 4. 逐组物化供方（C2/C13）与明细行（C2/C8/C13）
    covered_ledger_keys: set[tuple[str, str, int, int]] = set()
    for g_idx, grp in enumerate(raw_groups):
        short_name = str(grp.get("factory_short_name") or "").strip() or "未识别工厂"
        g_findings = [f for f in remaining_findings if f.path.startswith(f"$.groups[{g_idx}]")]
        sup_findings = [f for f in g_findings if ".supplier" in f.path]
        sup_obj = grp.get("supplier") if isinstance(grp.get("supplier"), Mapping) else {}
        sup_status = str(sup_obj.get("status") or "missing").strip()

        # 若触发 C13 多法人歧义未消解，强制回退到 ambiguous 并保留完整基础档候选
        c13_ambig = any(f.code == "C13_AMBIGUOUS_SUPPLIER_NOT_DISAMBIGUATED" for f in sup_findings)
        if c13_ambig or sup_status == "ambiguous":
            cands_clean = [row.as_candidate() for row in _supplier_rows(factory_index, sup_obj, short_name)]

            supplier_match = SupplierMatch(
                short_name=short_name,
                status="ambiguous",
                name=make_field_value(None, state="冲突", source="基础档", evidence=[]),
                address=make_field_value(None, state="冲突", source="基础档", evidence=[]),
                candidates=tuple(cands_clean),
                reason=str(sup_obj.get("reason") or f"简称“{short_name}”在工厂基础档可能对应多家公司"),
            )
        elif sup_findings or sup_status != "matched":
            reason = "；".join(f.message for f in sup_findings) if sup_findings else str(sup_obj.get("reason") or "工厂基础档无全称和地址")
            supplier_match = SupplierMatch(
                short_name=short_name,
                status="missing",
                name=make_field_value(None, state="缺失", source="基础档", evidence=[]),
                address=make_field_value(None, state="缺失", source="基础档", evidence=[]),
                reason=reason,
                lookup_sources=_supplier_lookup_sources(factory_index, sup_obj, short_name),
            )
        else:
            s_src = str(sup_obj.get("source_name") or "")
            s_sheet = str(sup_obj.get("sheet") or "")
            s_nc = _canonical_coord(sup_obj.get("name_cell"))
            s_ac = _canonical_coord(sup_obj.get("address_cell"))
            s_lname = str(sup_obj.get("legal_name") or "").strip()
            s_addr = str(sup_obj.get("address") or "").strip() or None
            n_fact = factory_index.read_cell(s_src, s_sheet, s_nc) if s_nc else None
            a_fact = factory_index.read_cell(s_src, s_sheet, s_ac) if s_ac else None

            if n_fact is not None:
                s_lname = n_fact.display_text
            if a_fact is not None and s_addr:
                s_addr = a_fact.display_text
            n_evs = [make_evidence(s_src, f"{s_sheet}!{s_nc}", s_lname, "已核对")] if s_nc else []
            a_evs = [make_evidence(s_src, f"{s_sheet}!{s_ac}", s_addr, "已核对")] if s_ac and s_addr else []
            rows = _supplier_rows(factory_index, sup_obj, short_name)
            items, matched_records = _supplier_group_sources(grp.get("line_matches") or (), rec_by_row_key, decl_items_by_id)
            distinction = _supplier_distinction(factory_index, sup_obj, rows, items, matched_records) or []
            supplier_match = SupplierMatch(
                short_name=short_name,
                status="matched",
                name=_build_field_from_evidences(s_lname, source="基础档", evidences=n_evs + distinction),
                address=(
                    _build_field_from_evidences(s_addr, source="基础档", evidences=a_evs + distinction)
                    if s_addr
                    else make_field_value(None, state="缺失", source="基础档", evidence=[])
                ),
                reason=str(sup_obj.get("reason") or ""),
                lookup_sources=() if s_addr else _supplier_lookup_sources(factory_index, sup_obj, short_name),
            )

        default_origin = _factory_default_origin(factory_index, grp) if not sup_findings else None

        # 3.5.3（V2 + R4-P1）：重判 2 次仍存在工厂对不上时，按报关商品项计算转出范围
        raw_lms_indexed = [
            (idx, lm)
            for idx, lm in enumerate(grp.get("line_matches") or ())
            if isinstance(lm, Mapping)
        ]
        raw_short_name = str(grp.get("factory_short_name") or "").strip()
        group_factory_known = bool(raw_short_name) and raw_short_name != "未识别工厂"
        group_fac_label = raw_short_name if group_factory_known else "未写明"
        effective_sup_for_group = sup_obj if supplier_match.status == "matched" else None

        matched_factory_rows: set[tuple[str, str, int]] = set()
        mismatched_factory_rows: dict[tuple[str, str, int], str] = {}
        if row_factory_raw is not None:
            for _l_idx, lm in raw_lms_indexed:
                for lr in lm.get("ledger_refs") or ():
                    if not isinstance(lr, Mapping):
                        continue
                    rk = (str(lr.get("source_name") or ""), str(lr.get("sheet") or ""), int(lr.get("row") or 0))
                    if rk[2] < 1:
                        continue
                    raw_fac = row_factory_raw.get(rk)
                    if not raw_fac or not raw_fac.strip():
                        continue
                    raw_fac_clean = raw_fac.strip()
                    if group_factory_known and is_same_factory_for_supplier(
                        raw_fac_clean,
                        effective_sup_for_group,
                        factory_index,
                        group_factory=raw_short_name,
                    ):
                        matched_factory_rows.add(rk)
                    else:
                        mismatched_factory_rows[rk] = raw_fac_clean

        evicted_lm_indices: set[int] = set()
        if mismatched_factory_rows:
            if group_factory_known and matched_factory_rows:
                tainted_item_keys: set[tuple[str, str, int]] = set()
                for l_idx, lm in raw_lms_indexed:
                    lm_rks = [
                        (str(lr.get("source_name") or ""), str(lr.get("sheet") or ""), int(lr.get("row") or 0))
                        for lr in (lm.get("ledger_refs") or ())
                        if isinstance(lr, Mapping)
                    ]
                    if any(rk in mismatched_factory_rows for rk in lm_rks):
                        evicted_lm_indices.add(l_idx)
                        if str(lm.get("match_status") or "matched").strip() == "matched":
                            d_id = str(lm.get("declaration_id") or "")
                            i_no = lm.get("item_no")
                            decl = decl_by_id.get(d_id)
                            if decl is not None and type(i_no) is int and i_no in decl_items_by_id.get(d_id, {}):
                                tainted_item_keys.add((decl.sha256, decl.declaration_id, i_no))
                # R4-P1：本组凡引用 tainted_item_keys 的 line_match 全部一起转出
                if tainted_item_keys:
                    for l_idx, lm in raw_lms_indexed:
                        if l_idx in evicted_lm_indices:
                            continue
                        if str(lm.get("match_status") or "matched").strip() != "matched":
                            continue
                        d_id = str(lm.get("declaration_id") or "")
                        i_no = lm.get("item_no")
                        decl = decl_by_id.get(d_id)
                        if decl is not None and type(i_no) is int and i_no in decl_items_by_id.get(d_id, {}):
                            if (decl.sha256, decl.declaration_id, i_no) in tainted_item_keys:
                                evicted_lm_indices.add(l_idx)
                # 转出后若没有剩下的干净明细，则整组转出
                has_clean_remaining = False
                for l_idx, lm in raw_lms_indexed:
                    if l_idx in evicted_lm_indices:
                        continue
                    if str(lm.get("match_status") or "matched").strip() != "matched":
                        continue
                    d_id = str(lm.get("declaration_id") or "")
                    i_no = lm.get("item_no")
                    decl = decl_by_id.get(d_id)
                    if decl is not None and type(i_no) is int and i_no in decl_items_by_id.get(d_id, {}):
                        if (decl.sha256, decl.declaration_id, i_no) not in c8_reused_keys:
                            has_clean_remaining = True
                            break
                if not has_clean_remaining:
                    evicted_lm_indices = {idx for idx, _ in raw_lms_indexed}
            else:
                evicted_lm_indices = {idx for idx, _ in raw_lms_indexed}

        if evicted_lm_indices:
            evicted_refs: list[MatchedLedgerRef] = []
            seen_evicted_ref_keys: set[tuple[str, str, int, int]] = set()
            for l_idx, lm in raw_lms_indexed:
                if l_idx not in evicted_lm_indices:
                    continue
                for lr in lm.get("ledger_refs") or ():
                    if not isinstance(lr, Mapping):
                        continue
                    ref = MatchedLedgerRef(
                        source_name=str(lr.get("source_name") or ""),
                        sheet=str(lr.get("sheet") or ""),
                        row=int(lr.get("row") or 0),
                        quantity_item_index=int(lr.get("quantity_item_index") or 1),
                    )
                    covered_ledger_keys.add(ref.key())
                    if ref.key() not in seen_evicted_ref_keys:
                        seen_evicted_ref_keys.add(ref.key())
                        evicted_refs.append(ref)

            mismatch_facs_text = "、".join(dict.fromkeys(mismatched_factory_rows.values()))
            evicted_sources: list[dict[str, Any]] = []
            seen_evicted_src: set[tuple[str, str, int]] = set()
            evicted_row_descs: list[str] = []

            for ref in evicted_refs:
                rk = (ref.source_name, ref.sheet, ref.row)
                rec = rec_by_row_key.get(rk)
                raw_fac_row = (row_factory_raw.get(rk) if row_factory_raw else None) or (
                    str(rec.factory.get("value")).strip() if (rec and rec.factory.get("value")) else None
                )
                row_fac_label = raw_fac_row.strip() if raw_fac_row and raw_fac_row.strip() else "未写明"
                if rk in mismatched_factory_rows:
                    u_reason = f"不能确定归属：开票记录工厂为 {mismatched_factory_rows[rk]}，所在合同工厂为 {group_fac_label}"
                else:
                    u_reason = (
                        f"不能确定归属：开票记录工厂为 {row_fac_label}，所在合同工厂为 {group_fac_label}"
                        f"（与工厂为 {mismatch_facs_text} 的行共用同一报关商品项）"
                    )
                unassigned_out.append(
                    RelateUnassignedItem(
                        source_name=ref.source_name,
                        sheet=ref.sheet,
                        row=ref.row,
                        cell=rec.pending_cell if rec else None,
                        contract_no=contract_display,
                        factory=raw_fac_row.strip() if raw_fac_row and raw_fac_row.strip() else None,
                        product_name=rec.product_name.get("value") if rec else None,
                        reason=u_reason,
                        factory_uncertain=True,
                    )
                )
                if rk not in seen_evicted_src and ref.source_name and ref.sheet and ref.row >= 1:
                    seen_evicted_src.add(rk)
                    evicted_sources.append({"file": ref.source_name, "sheet": ref.sheet, "row": ref.row})
                    evicted_row_descs.append(f"{ref.sheet}第{ref.row}行（开票记录工厂：{row_fac_label}）")

            whole_group_evicted = len(evicted_lm_indices) == len(raw_lms_indexed)
            row_pronoun = "这一行" if len(evicted_sources) <= 1 else "这几行"
            eff_text = (
                "本组开票记录没有放进合同，列在检查报告“总览”的未生成行里。"
                if whole_group_evicted
                else f"{row_pronoun}没有放进合同，列在检查报告“总览”的未生成行里，该合同其余明细照常生成。"
            )
            notices_out.append(
                build_catalog_notice(
                    "unmatched_line",
                    title=f"{contract_display}工厂归属不明"[:20],
                    message=(
                        f"合同 {contract_display}（所在合同工厂：{group_fac_label}）以下开票记录不能确定归属："
                        f"{'、'.join(evicted_row_descs)}，与所在合同工厂不一致。"
                    ),
                    effect=eff_text,
                    action="请核对开票记录中的工厂名称与合同归属后重新运行。",
                    sources=evicted_sources or [{"file": contract_display}],
                    group_key=f"unmatched_factory_mismatch:{contract_display}:{group_fac_label}:{g_idx}",
                )
            )

        # 物化本组明细行
        lines_out: list[RelatedLineMatch] = []
        merged_line_by_item: dict[tuple[str, str, int], RelatedLineMatch] = {}

        for l_idx, lm in raw_lms_indexed:
            if l_idx in evicted_lm_indices:
                continue
            m_status = str(lm.get("match_status") or "matched").strip()
            refs: list[MatchedLedgerRef] = []
            for lr in lm.get("ledger_refs") or ():
                if not isinstance(lr, Mapping):
                    continue
                lr_src = str(lr.get("source_name") or "")
                lr_sh = str(lr.get("sheet") or "")
                lr_row = int(lr.get("row") or 0)
                lr_qidx = int(lr.get("quantity_item_index") or 1)
                rec_hint = rec_by_row_key.get((lr_src, lr_sh, lr_row))
                if rec_hint is None and lr_row >= 1:
                    cands_rec = [
                        r for r in records
                        if r.row == lr_row
                        and (not lr_src or r.source_name == lr_src)
                        and (not lr_sh or r.sheet == lr_sh)
                    ]
                    if len(cands_rec) == 1:
                        rec_hint = cands_rec[0]
                ref = MatchedLedgerRef(
                    source_name=lr_src or (rec_hint.source_name if rec_hint else ""),
                    sheet=lr_sh or (rec_hint.sheet if rec_hint else ""),
                    row=lr_row or (rec_hint.row if rec_hint else 0),
                    quantity_item_index=lr_qidx,
                )
                refs.append(ref)
                covered_ledger_keys.add(ref.key())

            d_id = str(lm.get("declaration_id") or "")
            i_no = lm.get("item_no")
            decl = decl_by_id.get(d_id)
            decl_item = decl_items_by_id.get(d_id, {}).get(i_no) if type(i_no) is int else None

            if m_status != "matched" or decl is None or decl_item is None:
                cands = tuple(dict(c) for c in (lm.get("candidate_items") or ()) if isinstance(c, Mapping))
                for ref in refs:
                    rec = rec_by_row_key.get((ref.source_name, ref.sheet, ref.row))
                    row_reason = _build_unmatched_business_sentence(
                        (ref,),
                        rec_by_row_key,
                        cands,
                        decl_by_id,
                        decl_items_by_id,
                        fallback_contract=contract_display,
                    )
                    unassigned_out.append(
                        RelateUnassignedItem(
                            source_name=ref.source_name,
                            sheet=ref.sheet,
                            row=ref.row,
                            cell=rec.pending_cell if rec else None,
                            contract_no=contract_display,
                            factory=(rec.factory.get("value") if rec else None) or (raw_short_name or None),
                            product_name=rec.product_name.get("value") if rec else None,
                            reason=row_reason,
                            candidates=cands,
                        )
                    )
                msg_sentence = _build_unmatched_business_sentence(
                    refs,
                    rec_by_row_key,
                    cands,
                    decl_by_id,
                    decl_items_by_id,
                    fallback_contract=contract_display,
                )
                distinct_rows = {(r.source_name, r.sheet, r.row) for r in refs if r.source_name and r.sheet and r.row >= 1}
                row_pronoun = "这几行" if len(distinct_rows) > 1 else "这一行"
                lm_sources = [
                    {"file": src, "sheet": sh, "row": rno}
                    for src, sh, rno in dict.fromkeys(
                        (r.source_name, r.sheet, r.row)
                        for r in refs
                        if r.source_name and r.sheet and r.row >= 1
                    )
                ]
                notices_out.append(
                    build_catalog_notice(
                        "unmatched_line",
                        title=f"{contract_display}商品项未匹配"[:20],
                        message=f"{msg_sentence.rstrip('。')}。",
                        effect=f"{row_pronoun}没有放进合同，列在检查报告“总览”的未生成行里。",
                        action="请在开票记录写清品名或数量后重新处理，或对照可能对应的报关明细逐项核对。",
                        sources=lm_sources or [{"file": contract_display}],
                        group_key=f"unmatched:{contract_display}:{short_name}:{l_idx}",
                    )
                )
                continue

            item_key = (decl.sha256, decl.declaration_id, decl_item.item_no)
            if item_key in c8_reused_keys:
                # 跨组/跨合同冲突：禁止重复计量，退入未生成并给提示（3.5.4 追加冲突开票行，3.5.10 去“（C8）”）
                for ref in refs:
                    rec = rec_by_row_key.get((ref.source_name, ref.sheet, ref.row))
                    unassigned_out.append(
                        RelateUnassignedItem(
                            source_name=ref.source_name,
                            sheet=ref.sheet,
                            row=ref.row,
                            cell=rec.pending_cell if rec else None,
                            contract_no=contract_display,
                            factory=(rec.factory.get("value") if rec else None) or (raw_short_name or None),
                            product_name=rec.product_name.get("value") if rec else None,
                            reason=f"报关单 {decl.source_name} 第{decl_item.item_no}项与其他组发生重复引用冲突，未重复计量",
                            candidates=({"declaration_id": decl.declaration_id, "item_no": decl_item.item_no},),
                        )
                    )
                c8_sources: list[dict[str, Any]] = [
                    {"file": decl.source_name, "page": decl_item.page, "region": f"第{decl_item.item_no}项"}
                ]
                for src, sh, rno in dict.fromkeys(
                    (r.source_name, r.sheet, r.row)
                    for r in refs
                    if r.source_name and r.sheet and r.row >= 1
                ):
                    c8_sources.append({"file": src, "sheet": sh, "row": rno})
                notices_out.append(
                    build_catalog_notice(
                        "unmatched_line",
                        title=f"{contract_display}报关项冲突"[:20],
                        message=f"合同 {contract_display}（{short_name}）与另一组同时引用《{decl.source_name}》第 {decl_item.item_no} 项，重判后仍未区分。",
                        effect="为防止同一报关项重复计量，冲突行已列入未生成清单。",
                        action="请在开票记录核对品名与工厂对应关系后重新运行。",
                        sources=c8_sources,
                        group_key=f"unmatched_c8:{decl.source_name}:{decl_item.item_no}",
                    )
                )
                continue

            # 校验该行是否存在未闭合的 C2 / C13 发现
            line_prefix = f"$.groups[{g_idx}].line_matches[{l_idx}]"
            line_findings = [f for f in g_findings if f.path.startswith(line_prefix)]
            rejected_fields = tuple(
                sorted(
                    {
                        fn
                        for f in line_findings
                        if f.code == "C2_ITEM_EVIDENCE_NOT_ON_DECLARATION"
                        for fn in (f.fields or ("specification",))
                    }
                )
            )
            fpe_bad = any("factory_product_evidence" in f.path or "ORIGIN" in f.code for f in line_findings)

            # 提取工厂基础档独立货源地（若 C13/C1 失败则留空）
            master_origin_fv = make_field_value(None, state="缺失", source="基础档", evidence=[])
            master_unit_fv: dict[str, Any] | None = None
            fpe = lm.get("factory_product_evidence")
            if not fpe_bad and isinstance(fpe, Mapping):
                p_src = str(fpe.get("source_name") or "")
                p_sheet = str(fpe.get("sheet") or "")
                orig_coord = _canonical_coord(fpe.get("origin_cell"))
                unit_coord = _canonical_coord(fpe.get("unit_cell"))
                if p_src and p_sheet and orig_coord:
                    o_fact = factory_index.read_cell(p_src, p_sheet, orig_coord)
                    if o_fact is not None and not is_placeholder_text(o_fact.display_text):
                        o_val = o_fact.display_text.strip()
                        master_origin_fv = make_field_value(
                            o_val,
                            state="通过",
                            source="基础档",
                            evidence=[make_evidence(p_src, f"{p_sheet}!{o_fact.coordinate}", o_val, "已核对")],
                        )
                if p_src and p_sheet and unit_coord:
                    u_fact = factory_index.read_cell(p_src, p_sheet, unit_coord)
                    if u_fact is not None and not is_placeholder_text(u_fact.display_text):
                        u_val = u_fact.display_text.strip()
                        master_unit_fv = make_field_value(
                            u_val,
                            state="通过",
                            source="基础档",
                            evidence=[make_evidence(p_src, f"{p_sheet}!{u_fact.coordinate}", u_val, "已核对")],
                        )

            if fpe is None and default_origin is not None:
                value = default_origin.display_text.strip()
                master_origin_fv = make_field_value(
                    value, state="通过", source="基础档",
                    evidence=[make_evidence(default_origin.source_name,
                                            f"{default_origin.worksheet_name}!{default_origin.coordinate}",
                                            value, "已核对")],
                )

            conflicted_item_fields_tuple = tuple(sorted(conflicted_decl_item_fields.get(decl_item.item_no, ())))

            if item_key in merged_line_by_item:
                existing = merged_line_by_item[item_key]
                combined_refs = existing.ledger_refs + tuple(r for r in refs if r not in existing.ledger_refs)
                merged_line_by_item[item_key] = RelatedLineMatch(
                    declaration_id=existing.declaration_id,
                    declaration_source_name=existing.declaration_source_name,
                    declaration_sha256=existing.declaration_sha256,
                    page=existing.page,
                    item_no=existing.item_no,
                    region=existing.region,
                    declaration_item=existing.declaration_item,
                    ledger_refs=combined_refs,
                    master_origin=existing.master_origin if existing.master_origin.get("value") else master_origin_fv,
                    master_unit=existing.master_unit or master_unit_fv,
                    rejected_item_fields=tuple(sorted(set(existing.rejected_item_fields) | set(rejected_fields))),
                    conflicted_item_fields=tuple(sorted(set(existing.conflicted_item_fields) | set(conflicted_item_fields_tuple))),
                    reason=existing.reason or str(lm.get("reason") or ""),
                )
            else:
                merged_line_by_item[item_key] = RelatedLineMatch(
                    declaration_id=decl.declaration_id,
                    declaration_source_name=decl.source_name,
                    declaration_sha256=decl.sha256,
                    page=decl_item.page,
                    item_no=decl_item.item_no,
                    region=decl_item.region or f"第{decl_item.item_no}项",
                    declaration_item=decl_item,
                    ledger_refs=tuple(refs),
                    master_origin=master_origin_fv,
                    master_unit=master_unit_fv,
                    rejected_item_fields=rejected_fields,
                    conflicted_item_fields=conflicted_item_fields_tuple,
                    reason=str(lm.get("reason") or ""),
                )

        lines_out = sorted(merged_line_by_item.values(), key=lambda x: (x.page, x.item_no))
        if lines_out:
            for line in lines_out:
                all_decl_claims_out[(line.declaration_sha256, line.declaration_id, line.item_no)] = short_name

            # 组装合同号与申报日期字段（合并双方证据与版本冲突态）
            first_decl = decl_by_id.get(lines_out[0].declaration_id) or primary_decl
            c_evs: list[dict[str, str]] = []
            for rec in records:
                if _norm_text(rec.factory.get("value")) == _norm_text(short_name) or len(raw_groups) == 1:
                    c_evs.extend(dict(e) for e in rec.contract_no.get("evidence", ()))
            if first_decl is not None:
                c_evs.extend(dict(e) for e in first_decl.contract_no.get("evidence", ()))
            c_val = str(first_decl.contract_no.get("value") or contract_display) if first_decl else contract_display
            contract_fv = _build_field_from_evidences(c_val, source="原件抽取", evidences=c_evs)

            if "declaration_date" in conflicted_decl_header_fields:
                d_evs = [dict(e) for d in candidate_decls for e in d.declaration_date.get("evidence", ())]
                decl_date_fv = make_field_value(None, state="冲突", source="原件抽取", evidence=d_evs)
            elif first_decl is not None:
                decl_date_fv = dict(first_decl.declaration_date)
            else:
                decl_date_fv = make_field_value(None, state="缺失", source="原件抽取", evidence=[])

            groups_out.append(
                RelatedContractGroup(
                    contract_key=contract_display,
                    contract_no=contract_fv,
                    declaration_date=decl_date_fv,
                    supplier=supplier_match,
                    buyer=buyer_match,
                    lines=tuple(lines_out),
                    declaration_sources=tuple(dict.fromkeys(line.declaration_source_name for line in lines_out)),
                    has_version_conflict=has_version_conflict,
                    pending_items=pending_items,
                )
            )

    # 5. 处理模型显式返回与漏盖的 unmatched_ledger_rows（3.5.4 补齐行位，3.5.10 纯业务话）
    for u_item in payload.get("unmatched_ledger_rows") or ():
        if not isinstance(u_item, Mapping):
            continue
        raw_src = str(u_item.get("source_name") or "")
        raw_sh = str(u_item.get("sheet") or "")
        raw_row = int(u_item.get("row") or 0)
        raw_qidx = int(u_item.get("quantity_item_index") or 1)
        rec = rec_by_row_key.get((raw_src, raw_sh, raw_row))
        if rec is None and raw_row >= 1:
            matched_recs = [
                r for r in records
                if r.row == raw_row
                and (not raw_src or r.source_name == raw_src)
                and (not raw_sh or r.sheet == raw_sh)
            ]
            if len(matched_recs) == 1:
                rec = matched_recs[0]
        u_source = raw_src or (rec.source_name if rec else "")
        u_sheet = raw_sh or (rec.sheet if rec else "")
        u_row = raw_row or (rec.row if rec else 1)
        resolved_key = (u_source, u_sheet, u_row, raw_qidx)
        raw_key = (raw_src, raw_sh, raw_row, raw_qidx)
        if resolved_key in covered_ledger_keys or raw_key in covered_ledger_keys:
            continue
        covered_ledger_keys.add(resolved_key)
        covered_ledger_keys.add(raw_key)
        cands = tuple(dict(c) for c in (u_item.get("candidates") or ()) if isinstance(c, Mapping))
        u_ref = MatchedLedgerRef(
            source_name=u_source,
            sheet=u_sheet,
            row=u_row,
            quantity_item_index=raw_qidx,
        )
        u_reason = _build_unmatched_business_sentence(
            (u_ref,),
            rec_by_row_key,
            cands,
            decl_by_id,
            decl_items_by_id,
            fallback_contract=contract_display,
        )
        unassigned_out.append(
            RelateUnassignedItem(
                source_name=u_source,
                sheet=u_sheet,
                row=u_row,
                cell=rec.pending_cell if rec else None,
                contract_no=contract_display,
                factory=rec.factory.get("value") if rec else None,
                product_name=rec.product_name.get("value") if rec else None,
                reason=u_reason,
                candidates=cands,
            )
        )
        u_sources = (
            [{"file": u_source, "sheet": u_sheet, "row": u_row}]
            if (u_source and u_sheet and u_row >= 1)
            else []
        )
        notices_out.append(
            build_catalog_notice(
                "unmatched_line",
                title=f"{contract_display}记录未匹配"[:20],
                message=f"{u_reason.rstrip('。')}。",
                effect="这一行没有放进合同，列在检查报告“总览”的未生成行里。",
                action="请在开票记录核对品名和数量后重跑。",
                sources=u_sources,
                group_key=f"unmatched:{contract_display}:{u_source}:{u_sheet}:{u_row}",
            )
        )

    for missing_key in sorted(set(_expected_ledger_ref_keys(records)) - covered_ledger_keys):
        rec = rec_by_row_key.get(missing_key[:3])
        unassigned_out.append(
            RelateUnassignedItem(
                source_name=missing_key[0],
                sheet=missing_key[1],
                row=missing_key[2],
                cell=rec.pending_cell if rec else None,
                contract_no=contract_display,
                factory=rec.factory.get("value") if rec else None,
                product_name=rec.product_name.get("value") if rec else None,
                reason="重判后仍未被关联结果覆盖",
            )
        )
        notices_out.append(
            build_catalog_notice(
                "unmatched_line",
                title=f"{contract_display}行未覆盖"[:20],
                message=f"合同 {contract_display}《{missing_key[0]}》{missing_key[1]} 第 {missing_key[2]} 行未被关联覆盖。",
                effect="该行未生成合同，已列入未生成清单。",
                action="请核对开票记录与报关单后重跑。",
                sources=[{"file": missing_key[0], "sheet": missing_key[1], "row": missing_key[2]}],
                group_key=f"unmatched_uncovered:{contract_display}:{missing_key[2]}",
            )
        )

    return groups_out, unassigned_out, notices_out


# ---------------------------------------------------------------------------
# 对外入口：run_relate_stage（按合同号并发，每合同号 1 次首判 + 最多 2 次定向重问）
# ---------------------------------------------------------------------------


def _run_single_contract_relate(
    contract_display: str,
    records: Sequence[LedgerRecord],
    candidate_decls: Sequence[ExtractedDeclaration],
    *,
    company_index: MasterIndex,
    factory_index: MasterIndex,
    ai_service: AITextService,
    descriptor: SpecificationPackageDescriptor,
    prompt_text: str,
    policy: Mapping[str, Any],
    controller: reask.DegradationController,
    unselected_rows: Sequence[Mapping[str, Any]] = (),
    row_factory_raw: Mapping[tuple[str, str, int], str | None] | None = None,
) -> tuple[dict[str, Any], list[reask.Finding], int, dict[str, Any]]:
    stages = policy.get("stages", {})
    relate_cfg = stages.get("relate", {})
    reask_cfg = stages.get("reask", relate_cfg)
    max_reask = int(policy.get("reask_max_attempts", 2))

    material_text = _serialize_contract_context(
        contract_display,
        records,
        candidate_decls,
        company_index,
        factory_index,
        unselected_rows,
    )
    calls = 0
    raw_answers: list[str] = []
    first_mode = controller.mode(reask.KIND_FIRST_PASS)
    payload: dict[str, Any] = {"contract_no": contract_display, "groups": [], "unmatched_ledger_rows": [], "_truncated": True}

    try:
        calls += 1
        payload, raw = _invoke_relate_step(
            ai_service,
            descriptor,
            contract_key=contract_display,
            stage_label="RELATE_S5",
            prompt_text=prompt_text,
            material_text=material_text,
            stage_cfg=relate_cfg,
            call_mode=first_mode,
        )
        if raw:
            raw_answers.append(raw)
    except StructuredResultError as exc:
        payload = {"_truncated": True, "_parse_error": str(exc.__cause__ or exc)}
    except AIInvocationError as exc:
        if reask.is_cancel(exc):
            raise
        payload = {"_truncated": True, "_parse_error": type(exc.__cause__ or exc).__name__}

    payload, first_pairings = _pair_interchangeable_candidates(payload, records, candidate_decls)
    pairings_by_obj_id: dict[int, list[dict[str, Any]]] = {id(payload): first_pairings}

    findings = validate_relate_contract(
        payload,
        records=records,
        candidate_decls=candidate_decls,
        company_index=company_index,
        factory_index=factory_index,
        row_factory_raw=row_factory_raw,
    )
    reask_diag: dict[str, Any] | None = None

    if findings and max_reask > 0:
        def _ask(
            current: dict[str, Any],
            open_findings: Sequence[reask.Finding],
            mode: reask.CallMode,
            _attempt: int,
        ) -> dict[str, Any]:
            nonlocal calls
            calls += 1
            problems = json.dumps([f.to_dict() for f in open_findings], ensure_ascii=False, indent=1)
            reask_prompt = (
                prompt_text
                + "\n\n【定向重问：请仅修正下列 C1/C2/C8/C13 或覆盖问题，保留已正确的部分，输出完整合法 JSON】\n"
                + problems
            )
            if not current.get("_truncated"):
                reask_prompt += "\n\n上次输出如下（请在此基础上修正）：\n" + json.dumps(current, ensure_ascii=False)
            try:
                res, raw = _invoke_relate_step(
                    ai_service,
                    descriptor,
                    contract_key=contract_display,
                    stage_label="RELATE_S5_REASK",
                    prompt_text=reask_prompt,
                    material_text=material_text,
                    stage_cfg=reask_cfg,
                    call_mode=mode,
                )
                if raw:
                    raw_answers.append(raw)
                return res
            except StructuredResultError as exc:
                return {"_truncated": True, "_parse_error": str(exc.__cause__ or exc)}
            except AIInvocationError as exc:
                if reask.is_cancel(exc):
                    raise
                return {"_truncated": True, "_parse_error": type(exc.__cause__ or exc).__name__}

        def _active_matched_pairs(doc: Mapping[str, Any]) -> set[tuple[str, str, int, int, str, int]]:
            pairs_set: set[tuple[str, str, int, int, str, int]] = set()
            for grp in doc.get("groups") or ():
                if not isinstance(grp, Mapping):
                    continue
                for lm in grp.get("line_matches") or ():
                    if not isinstance(lm, Mapping) or str(lm.get("match_status") or "matched").strip() != "matched":
                        continue
                    d_id = str(lm.get("declaration_id") or "").strip()
                    i_no = lm.get("item_no")
                    if not d_id or type(i_no) is not int:
                        continue
                    for lr in lm.get("ledger_refs") or ():
                        if isinstance(lr, Mapping):
                            pairs_set.add(
                                (
                                    str(lr.get("source_name") or ""),
                                    str(lr.get("sheet") or ""),
                                    int(lr.get("row") or 0),
                                    int(lr.get("quantity_item_index") or 1),
                                    d_id,
                                    i_no,
                                )
                            )
            return pairs_set

        def _merge_and_pair(current: dict[str, Any], patch: object) -> dict[str, Any]:
            merged = _merge_relate_payload(current, patch)
            if not merged.get("_truncated") and isinstance(merged.get("groups"), list):
                merged, new_pairings = _pair_interchangeable_candidates(merged, records, candidate_decls)
                active_pairs = _active_matched_pairs(merged)
                inherited = [
                    entry
                    for entry in pairings_by_obj_id.get(id(current), ())
                    if entry.get("pairs")
                    and all(
                        (
                            p["source_name"],
                            p["sheet"],
                            p["row"],
                            p["quantity_item_index"],
                            p["declaration_id"],
                            p["item_no"],
                        )
                        in active_pairs
                        for p in entry["pairs"]
                    )
                ]
                pairings_by_obj_id[id(merged)] = inherited + new_pairings
            else:
                pairings_by_obj_id[id(merged)] = []
            return merged

        def _keep(
            cur: dict[str, Any],
            cur_f: Sequence[reask.Finding],
            cand: dict[str, Any],
            cand_f: Sequence[reask.Finding],
        ) -> bool:
            if cand.get("_truncated") and not cur.get("_truncated"):
                return False
            return len(cand_f) <= len(cur_f) or bool(cur.get("_truncated"))

        outcome = reask.run_targeted_reask(
            value=payload,
            findings=findings,
            ask=_ask,
            merge=_merge_and_pair,
            validate=lambda val: validate_relate_contract(
                val,
                records=records,
                candidate_decls=candidate_decls,
                company_index=company_index,
                factory_index=factory_index,
                row_factory_raw=row_factory_raw,
            ),
            controller=controller,
            kind=reask.KIND_REASK,
            max_attempts=max_reask,
            keep=_keep,
        )
        payload = outcome.value
        findings = outcome.findings
        reask_diag = outcome.to_dict()

    diag: dict[str, Any] = {
        "contract_no": contract_display,
        "calls": calls,
        "unresolved_findings": [f.to_dict() for f in findings],
        "reask": reask_diag,
    }
    final_pairings = pairings_by_obj_id.get(id(payload), [])
    if final_pairings:
        diag["interchangeable_pairings"] = final_pairings
    return payload, findings, calls, diag


def run_relate_stage(
    *,
    ledger_result: LedgerBatchResult,
    declaration_result: DeclarationBatchResult,
    company_masters: Sequence[WorkbookFacts] = (),
    factory_masters: Sequence[WorkbookFacts] = (),
    batch_facts: BatchFacts | None = None,
    ai_service: AITextService | None = None,
    policy: Mapping[str, Any] | None = None,
    controller: reask.DegradationController | None = None,
    descriptor: SpecificationPackageDescriptor | None = None,
    max_concurrency: int | None = None,
    replay_log: ReplayLog | None = None,
    prompt_text: str | None = None,
) -> RelateBatchResult:
    """执行 S5 关联步骤（基础档中性解析 + 按合同号并发调用 + C2/C8/C13 校验）。"""
    started = time.monotonic()
    policy_obj = policy or load_policy()
    comp_wbs = tuple(company_masters) if company_masters else (batch_facts.company_masters if batch_facts else ())
    fact_wbs = tuple(factory_masters) if factory_masters else (batch_facts.factory_masters if batch_facts else ())

    company_index = parse_master_workbooks(comp_wbs, kind="company_master")
    factory_index = parse_master_workbooks(fact_wbs, kind="factory_master")

    dedup_decls, dup_sha_sources = _deduplicate_declarations_by_sha(
        declaration_result.declarations,
        declaration_result.duplicate_sha_sources,
    )

    all_notices: list[dict[str, Any]] = []
    for sha, names in dup_sha_sources:
        joined = "、".join(names)
        all_notices.append(
            build_catalog_notice(
                "duplicate_or_version_conflict_declaration",
                title="重复报关单已去重"[:20],
                message=f"报关单文件《{joined}》内容完全相同，已按同一份文件处理，不重复计量。",
                effect="仅采用首份文件参与关联与输出，未重复计算明细。",
                action="可清理多余的重复文件副本。",
                sources=[{"file": n, "page": 1, "region": "报关单"} for n in names],
                group_key=f"dup_decl_sha:{sha}",
            )
        )

    if ledger_result.blocked or not ledger_result.records:
        return RelateBatchResult(
            groups=(),
            unassigned=(),
            notices=tuple(all_notices),
            provider_calls=0,
            elapsed_seconds=round(time.monotonic() - started, 3),
            blocked=ledger_result.blocked,
            block_reason=ledger_result.block_reason,
            duplicate_sha_sources=dup_sha_sources,
        )

    # 1. 按合同号整理开票记录
    unassigned_out: list[RelateUnassignedItem] = []
    contracts_order: list[str] = []
    records_by_contract: dict[str, list[LedgerRecord]] = {}
    display_by_contract: dict[str, str] = {}

    for rec in ledger_result.records:
        cval = rec.contract_no.get("value")
        cstate = rec.contract_no.get("state")
        if cval is None or not str(cval).strip() or cstate in {"缺失", "冲突"}:
            unassigned_out.append(
                RelateUnassignedItem(
                    source_name=rec.source_name,
                    sheet=rec.sheet,
                    row=rec.row,
                    cell=rec.pending_cell,
                    contract_no=None,
                    factory=rec.factory.get("value"),
                    product_name=rec.product_name.get("value"),
                    reason="开票记录缺少可确认的合同号，无法关联报关单",
                )
            )
            all_notices.append(
                build_catalog_notice(
                    "missing_declaration",
                    title=f"{rec.sheet}第{rec.row}行缺合同"[:20],
                    message=f"《{rec.source_name}》{rec.sheet} 第 {rec.row} 行缺少可确认合同号，无法匹配报关单。",
                    effect="该行未生成合同，已列入未生成清单。",
                    action=f"请在 {rec.sheet} 第 {rec.row} 行补填明确合同号后重新运行。",
                    sources=[{"file": rec.source_name, "sheet": rec.sheet, "row": rec.row}],
                    group_key=f"c3_contract_missing:{rec.source_name}:{rec.sheet}:{rec.row}",
                )
            )
            continue

        c_disp = str(cval).strip()
        ckey = _norm_contract(c_disp)
        if ckey not in records_by_contract:
            records_by_contract[ckey] = []
            display_by_contract[ckey] = c_disp
            contracts_order.append(ckey)
        records_by_contract[ckey].append(rec)

    # 2. 筛出有候选报关单的合同任务；缺报关单的合同零调用直出未生成与提示
    pending_tasks: list[tuple[str, str, list[LedgerRecord], tuple[ExtractedDeclaration, ...]]] = []
    for ckey in contracts_order:
        c_disp = display_by_contract[ckey]
        c_records = records_by_contract[ckey]
        c_decls = _match_candidate_declarations(c_disp, dedup_decls)
        if not c_decls:
            for rec in c_records:
                unassigned_out.append(
                    RelateUnassignedItem(
                        source_name=rec.source_name,
                        sheet=rec.sheet,
                        row=rec.row,
                        cell=rec.pending_cell,
                        contract_no=c_disp,
                        factory=rec.factory.get("value"),
                        product_name=rec.product_name.get("value"),
                        reason=f"未找到对应合同号 {c_disp} 的报关单",
                    )
                )
            all_notices.append(
                build_catalog_notice(
                    "missing_declaration",
                    title=f"{c_disp}缺少报关单"[:20],
                    message=f"开票记录中合同 {c_disp} 在本批报关单中未找到匹配文件。",
                    effect=f"合同 {c_disp} 共 {len(c_records)} 行未生成合同与送货单，其余合同照常处理。",
                    action=f"请放入合同 {c_disp} 对应的报关单后重新运行。",
                    sources=[
                        {"file": r.source_name, "sheet": r.sheet, "row": r.row}
                        for r in c_records
                    ],
                    group_key=f"missing_decl:{c_disp}",
                )
            )
            continue
        pending_tasks.append((ckey, c_disp, c_records, c_decls))

    row_factory_raw_map, unverifiable_factory_rows = _extract_row_factory_raw(ledger_result, batch_facts)
    row_factory_raw_arg: Mapping[tuple[str, str, int], str | None] | None = (
        row_factory_raw_map if row_factory_raw_map else None
    )

    groups_out: list[RelatedContractGroup] = []
    total_calls = 0
    contract_diags: list[dict[str, Any]] = []

    if pending_tasks:
        if ai_service is None:
            raise ValueError("ai_service is required when candidate declarations exist for S5 relate")
        service: AITextService = (
            ai_service
            if replay_log is None or isinstance(ai_service, replay.RecordingAIService)
            else replay.RecordingAIService(ai_service, replay_log)
        )
        desc = descriptor or _DEFAULT_DESCRIPTOR
        prompt = prompt_text if prompt_text is not None else load_relate_prompt()
        reask_limit = int(policy_obj.get("reask_max_attempts", 2))
        relate_timeout = (policy_obj.get("stages") or {}).get("relate", {}).get("timeout_seconds", 180)
        reask_timeout = (policy_obj.get("stages") or {}).get("reask", {}).get("timeout_seconds", 180)
        ctrl = controller or reask.DegradationController(
            reask.WaitPolicy(
                first_pass_seconds=float(relate_timeout),
                reask_seconds=float(reask_timeout),
                max_attempts=reask_limit,
            )
        )
        workers = max(1, min(len(pending_tasks), int(max_concurrency or policy_obj.get("max_concurrency", 8))))

        unselected = _unselected_rows_by_contract(ledger_result, batch_facts, {t[0] for t in pending_tasks})

        def _exec(task: tuple[str, str, list[LedgerRecord], tuple[ExtractedDeclaration, ...]]):
            _ck, c_disp, c_recs, c_decls = task
            return _run_single_contract_relate(
                c_disp,
                c_recs,
                c_decls,
                company_index=company_index,
                factory_index=factory_index,
                ai_service=service,
                descriptor=desc,
                prompt_text=prompt,
                policy=policy_obj,
                controller=ctrl,
                unselected_rows=unselected.get(_ck, ()),
                row_factory_raw=row_factory_raw_arg,
            )

        if workers > 1:
            with ThreadPoolExecutor(max_workers=workers) as executor:
                task_results = list(executor.map(_exec, pending_tasks))
        else:
            task_results = [_exec(t) for t in pending_tasks]

        global_decl_claims: dict[tuple[str, str, int], str] = {}
        for (_ck, c_disp, c_recs, c_decls), (payload, findings, calls, diag) in zip(pending_tasks, task_results):
            total_calls += calls
            contract_diags.append(diag)
            c_groups, c_unassigned, c_notices = _materialize_contract_result(
                c_disp,
                payload,
                findings,
                records=c_recs,
                candidate_decls=c_decls,
                company_index=company_index,
                factory_index=factory_index,
                all_decl_claims_out=global_decl_claims,
                row_factory_raw=row_factory_raw_arg,
            )
            groups_out.extend(c_groups)
            unassigned_out.extend(c_unassigned)
            all_notices.extend(c_notices)

    batch_diags: dict[str, Any] = {"contracts": contract_diags}
    if unverifiable_factory_rows:
        batch_diags["unverifiable_factory_rows"] = unverifiable_factory_rows

    return RelateBatchResult(
        groups=tuple(groups_out),
        unassigned=tuple(unassigned_out),
        notices=tuple(all_notices),
        provider_calls=total_calls,
        elapsed_seconds=round(time.monotonic() - started, 3),
        blocked=False,
        block_reason=None,
        duplicate_sha_sources=dup_sha_sources,
        diagnostics=batch_diags,
    )


__all__ = [
    "BuyerMatch",
    "MasterCellView",
    "MasterIndex",
    "MasterRowView",
    "MasterSheetView",
    "MatchedLedgerRef",
    "PROMPT_PATH",
    "RelateBatchResult",
    "RelateUnassignedItem",
    "RelatedContractGroup",
    "RelatedLineMatch",
    "SupplierMatch",
    "is_placeholder_text",
    "is_same_factory_for_supplier",
    "load_relate_prompt",
    "parse_master_workbooks",
    "run_relate_stage",
    "serialize_master_index_for_model",
    "validate_relate_contract",
]
