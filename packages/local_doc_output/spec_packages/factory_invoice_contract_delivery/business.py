"""S6 确定性业务计算、守恒校验、字段状态汇总、候选数据组装与分级提示模块（零模型调用）。

职责边界（依据 AGENTS.md §14–16、开发方案第 2、4、5.4、6 节及 Q1/Q5/Q6）：
1. 消费 S1/S2+S3/S4/S5 结构化产出，执行全部确定性计算（模型绝不输出计算值）：
   - 按“报关合同协议号 + 已识别工厂主体（未识别时用开票记录简称）”分组；
   - 严格按已匹配报关项保持真实分行（报关两项保留两行；单行长型号换行不拆行）；
   - C9 组级金额守恒（共享/复合数量未分项时绝不分摊，留空并标“只有组级总额”或“只有已知小计”）；
   - C10 + Q6 数量一致性（默认 ``use_declaration`` 采用报关单成交数量并重算单价标待复核；
     备选 ``leave_blank`` 留空，均出重要提示并列双方数字）；
   - C11 确定性算术（Decimal 单价最多 4 位小数、合计、人民币大写、声明日减 45/减 3 自然日）；
   - C12 + Q1 金额精度（IEEE-754 浮点尾差还原后 <=2 位小数直接规范化且不出提示；真实超分位默认
     ``round_half_up`` 四舍五入到分＋一般提示，备选 ``keep_raw``/``preserve_unrounded`` 保留原值不出大写＋重要提示）；
   - 货源地原文比对（含空白处理，但绝不因行政层级包含关系放过；缺基础档货源地另发重要提示）。
2. 组装完全符合 ``candidate.schema.json`` 与 ``notice_adapter`` 的候选数据并调用 ``assert_valid_candidate``。
"""
from __future__ import annotations

import hashlib
import re
import time
import unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Any, Mapping, Sequence

from .candidate import (
    plain_place,
    CANDIDATE_SCHEMA_VERSION,
    assert_valid_candidate,
    make_evidence,
    make_field_value,
)
from .declarations import DeclarationBatchResult
from .facts import BatchFacts, load_policy
from .ledger import (
    _HANDFILL_ACTION,
    LedgerBatchResult,
    LedgerRecord,
    SharedAmountDeclaration,
    SharedAmountGroup,
    SharedAmountWeightRow,
)
from .notice_adapter import (
    build_catalog_notice,
    clamp_message,
    clamp_title,
    sanitize_business_text,
)
from .relate import (
    RelateBatchResult,
    RelatedContractGroup,
    RelatedLineMatch,
    is_same_factory_for_supplier,
    parse_master_workbooks,
)
from .workbooks import build_output_filename, money_to_chinese_upper

_HEX64_RE = re.compile(r"^[0-9a-f]{64}$")
_CELL_RANGE_RE = re.compile(r"^[A-Z]{1,3}[1-9][0-9]*(?::[A-Z]{1,3}[1-9][0-9]*)?$")
_RANGE_PARTS_RE = re.compile(r"^\$?([A-Z]{1,3})\$?([1-9][0-9]*):\$?([A-Z]{1,3})\$?([1-9][0-9]*)$")
_COORD_RE = re.compile(r"^\$?([A-Z]{1,3})\$?([1-9][0-9]*)$")
_WEIGHT_CURRENCY_PREFIX_RE = re.compile(r"^\s*(?:US\$|USD|RMB|CNY|[$¥￥])\s*", re.IGNORECASE)

ALLOCATED_LINE_NOTE_TAG = "金额按报关金额比例分摊"
ALLOCATED_AMOUNT_NOTE = "按报关金额比例分摊"
ALLOCATED_DETAIL_NOTE_PREFIX = "共享金额分摊明细（"
_ALLOCATED_ACTION = "工厂另有分项金额的，在开票记录分行填写开票金额后重跑。"
_MATERIAL_ROLES = {
    "invoice_records": "primary_input",
    "declarations": "primary_input",
    "company_master": "reference",
    "factory_master": "reference",
}


# ---------------------------------------------------------------------------
# C11 / C12 确定性算术、日期与货源地比较工具
# ---------------------------------------------------------------------------


@dataclass(frozen=True, slots=True)
class AmountPrecisionResult:
    """C12 + Q1 金额精度解析结果。"""

    raw_text: str
    raw_decimal: Decimal
    adopted_decimal: Decimal
    adopted_text: str
    is_ieee_tail_only: bool
    is_real_subcent: bool
    rounded: bool
    keep_raw: bool


def _format_decimal_plain(value: Decimal) -> str:
    if value == value.to_integral_value():
        return str(int(value))
    text = format(value.normalize(), "f")
    return text.rstrip("0").rstrip(".") if "." in text else text


def _parse_decimal(value: object) -> Decimal | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, Decimal):
        return value if value.is_finite() else None
    text = str(value).strip().replace(",", "")
    if not text:
        return None
    try:
        dec = Decimal(text)
        return dec if dec.is_finite() else None
    except InvalidOperation:
        return None


def _is_two_decimals_or_fewer(dec: Decimal) -> bool:
    return dec.quantize(Decimal("0.01")) == dec


def analyze_amount_precision(
    raw_value: object,
    *,
    effective_value: object = None,
    subcent_mode: str = "round_half_up",
) -> AmountPrecisionResult | None:
    """C12 + Q1：区分 IEEE-754 浮点尾差与真实超过分位的小数金额。"""
    raw_dec = _parse_decimal(raw_value)
    if raw_dec is None:
        raw_dec = _parse_decimal(effective_value)
    if raw_dec is None:
        return None

    raw_text = str(raw_value).strip() if raw_value is not None else _format_decimal_plain(raw_dec)

    if _is_two_decimals_or_fewer(raw_dec):
        q2 = raw_dec.quantize(Decimal("0.01"))
        return AmountPrecisionResult(
            raw_text=raw_text,
            raw_decimal=raw_dec,
            adopted_decimal=q2,
            adopted_text=f"{q2:.2f}",
            is_ieee_tail_only=False,
            is_real_subcent=False,
            rounded=False,
            keep_raw=False,
        )

    # 先尝试按 IEEE-754 二进制浮点最短往返串还原尾差（如 37652.639999999999 -> 37652.64）
    if abs(raw_dec) < Decimal("1e13"):
        try:
            restored = Decimal(str(float(raw_dec)))
            if _is_two_decimals_or_fewer(restored) and abs(restored - raw_dec) < Decimal("1e-9"):
                q2 = restored.quantize(Decimal("0.01"))
                return AmountPrecisionResult(
                    raw_text=raw_text,
                    raw_decimal=raw_dec,
                    adopted_decimal=q2,
                    adopted_text=f"{q2:.2f}",
                    is_ieee_tail_only=True,
                    is_real_subcent=False,
                    rounded=False,
                    keep_raw=False,
                )
        except (ValueError, OverflowError, InvalidOperation):
            pass

    # 真实超分位（> 2 位小数）
    mode = str(subcent_mode or "round_half_up").strip().lower()
    if mode in {"keep_raw", "preserve_unrounded"}:
        return AmountPrecisionResult(
            raw_text=raw_text,
            raw_decimal=raw_dec,
            adopted_decimal=raw_dec,
            adopted_text=_format_decimal_plain(raw_dec),
            is_ieee_tail_only=False,
            is_real_subcent=True,
            rounded=False,
            keep_raw=True,
        )

    rounded_dec = raw_dec.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    return AmountPrecisionResult(
        raw_text=raw_text,
        raw_decimal=raw_dec,
        adopted_decimal=rounded_dec,
        adopted_text=f"{rounded_dec:.2f}",
        is_ieee_tail_only=False,
        is_real_subcent=True,
        rounded=True,
        keep_raw=False,
    )


def format_unit_price(amount: Decimal, quantity: Decimal) -> str:
    """C11：计算单价并规范化为最多 4 位小数显示值。"""
    if quantity <= 0:
        raise ValueError("quantity must be positive")
    raw_price = amount / quantity
    rounded = raw_price.quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
    return _format_decimal_plain(rounded)


def allocate_shared_amount(
    total_amount: Decimal,
    weights: Sequence[Decimal],
) -> tuple[Decimal, ...] | None:
    """U10 纯函数：按报关金额比例将已确定到分的共享总额分摊到各行。

    - 要求 ``total_amount`` 精确到分（<=2 位小数）且非负，``weights`` 至少 2 项且均为有限正数；
    - 前 n-1 行按 ``total_amount * weight / sum(weights)`` 以 ``ROUND_HALF_UP`` 取到分；
    - 尾差计入范围内行序最后一行，使各行份额之和严格等于 ``total_amount``；
    - 若任一份额小于 0，返回 ``None``（按规格不分摊）。
    """
    if not isinstance(total_amount, Decimal) or not total_amount.is_finite():
        return None
    if not _is_two_decimals_or_fewer(total_amount):
        return None
    total_q2 = total_amount.quantize(Decimal("0.01"))
    if total_q2 < Decimal("0"):
        return None
    if len(weights) < 2:
        return None
    for w in weights:
        if not isinstance(w, Decimal) or not w.is_finite() or w <= Decimal("0"):
            return None
    weight_sum = sum(weights, Decimal("0"))
    if weight_sum <= Decimal("0"):
        return None

    shares: list[Decimal] = []
    for w in weights[:-1]:
        share = ((total_q2 * w) / weight_sum).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        shares.append(share)
    last_share = (total_q2 - sum(shares, Decimal("0"))).quantize(Decimal("0.01"))
    shares.append(last_share)
    if any(s < Decimal("0") for s in shares):
        return None
    return tuple(shares)


def _parse_coord_col_row(coord: object) -> tuple[str, int] | None:
    if not isinstance(coord, str):
        return None
    m = _COORD_RE.fullmatch(coord.strip().upper())
    if not m:
        return None
    return m.group(1), int(m.group(2))


def _norm_identity(value: object) -> str:
    if value is None:
        return ""
    text = unicodedata.normalize("NFKC", str(value))
    return re.sub(r"\s+", "", text).casefold()


def _format_comma_2dp(dec: Decimal) -> str:
    return f"{dec.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP):,.2f}"


def _format_comma_plain(dec: Decimal) -> str:
    plain = _format_decimal_plain(dec)
    sign = ""
    if plain.startswith("-"):
        sign = "-"
        plain = plain[1:]
    if "." in plain:
        int_part, frac_part = plain.split(".", 1)
        return f"{sign}{int(int_part):,}.{frac_part}"
    return f"{sign}{int(plain):,}"


def _parse_weight_precision(raw_text: object) -> AmountPrecisionResult | None:
    """R2-P2：按原值（keep_raw）解析报关金额权重，只还原浮点尾差、不舍入到分。"""
    if raw_text is None or isinstance(raw_text, bool):
        return None
    text = unicodedata.normalize("NFKC", str(raw_text)).strip()
    if not text:
        return None
    cleaned = _WEIGHT_CURRENCY_PREFIX_RE.sub("", text, count=1).strip()
    if not cleaned:
        return None
    return analyze_amount_precision(cleaned, subcent_mode="keep_raw")


@dataclass(frozen=True, slots=True)
class SharedAllocationRowDetail:
    """单笔共享金额覆盖范围内单行的分摊明细（含未选中行）。"""

    row: int
    weight_cell: str | None
    weight_raw_text: str | None
    weight_decimal: Decimal | None
    share_decimal: Decimal | None
    is_selected: bool


@dataclass(frozen=True, slots=True)
class SharedAllocationDecision:
    """以（文件＋工作表＋金额格）为键的共享金额 U10 核对与分摊结果。"""

    anchor_key: tuple[str, str, str]
    shared_ids: tuple[str, ...]
    primary_sg: SharedAmountGroup
    scope_range: str
    scope_rows: tuple[int, ...]
    selected_rows: tuple[int, ...]
    status: str  # allocated | failed
    fail_reason_code: str | None = None
    fail_reason_detail: str = ""
    scope_trustworthy: bool = True
    total_precision: AmountPrecisionResult | None = None
    total_decimal: Decimal | None = None
    total_text: str | None = None
    total_rounded: bool = False
    needs_review: bool = False
    row_details: tuple[SharedAllocationRowDetail, ...] = ()
    shares_by_row: Mapping[int, Decimal] = field(default_factory=dict)
    all_evidence: tuple[dict[str, str], ...] = ()


def _extract_single_anchor_cell(rec: LedgerRecord) -> str | None:
    if rec.amount_scope_range:
        parsed = _parse_coord_col_row(rec.amount_scope_range)
        if parsed:
            return f"{parsed[0]}{parsed[1]}"
    evs = rec.amount.get("evidence") or ()
    if evs and isinstance(evs[0], Mapping):
        loc = str(evs[0].get("location") or "")
        coord = loc.split("!", 1)[1] if "!" in loc else loc
        parsed = _parse_coord_col_row(coord)
        if parsed:
            return f"{parsed[0]}{parsed[1]}"
    return None


def _evaluate_shared_allocations(
    *,
    ledger_result: LedgerBatchResult,
    relate_result: RelateBatchResult,
    rec_by_key: Mapping[tuple[str, str, int], LedgerRecord],
    unassigned_out: Sequence[Mapping[str, Any]],
    subcent_mode: str,
) -> tuple[
    dict[tuple[str, str, str], SharedAllocationDecision],
    dict[str, tuple[str, str, str]],
    set[str],
    set[tuple[str, str, int]],
]:
    """先于逐组装配，以“文件＋工作表＋金额格”为键统一核对 7 条规则并计算份额。"""
    existing_ledger_gks = {str(n.get("group_key") or "") for n in ledger_result.notices}
    compound_shared_ids: set[str] = set()
    for rec in ledger_result.records:
        if rec.amount_scope == "compound_unallocated" and rec.amount_shared_id:
            compound_shared_ids.add(rec.amount_shared_id)
    for sg in ledger_result.shared_amounts:
        if sg.is_compound or f"compound_unallocated:{sg.shared_id}" in existing_ledger_gks:
            compound_shared_ids.add(sg.shared_id)

    # 索引选中行归属的合同组与合同/工厂信息（含 unassigned 选中行）
    row_group_indices: dict[tuple[str, str, int], set[int]] = {}
    group_contract_factory: dict[int, tuple[str, str, str, str]] = {}
    for g_idx, rgrp in enumerate(relate_result.groups):
        c_disp = str(rgrp.contract_no.get("value") or rgrp.contract_key or "").strip()
        f_disp = str(rgrp.supplier.short_name or "").strip()
        group_contract_factory[g_idx] = (
            _norm_identity(c_disp),
            _norm_identity(f_disp),
            c_disp,
            f_disp,
        )
        for rline in rgrp.lines:
            for lref in rline.ledger_refs:
                rk = (lref.source_name, lref.sheet, lref.row)
                row_group_indices.setdefault(rk, set()).add(g_idx)

    unassigned_by_key: dict[tuple[str, str, int], Mapping[str, Any]] = {
        (str(u["source_name"]), str(u["sheet"]), int(u["row"])): u for u in unassigned_out
    }
    selected_loc_by_key: dict[tuple[str, str, int], Any] = {
        (s.source_name, s.sheet, s.row): s for s in ledger_result.selected_rows
    }

    # 按（文件＋工作表＋金额格）归并全部非复合共享金额组
    anchor_to_groups: dict[tuple[str, str, str], list[SharedAmountGroup]] = {}
    shared_id_to_anchor: dict[str, tuple[str, str, str]] = {}
    for sg in ledger_result.shared_amounts:
        if sg.shared_id in compound_shared_ids:
            continue
        anchor_parsed = _parse_coord_col_row(sg.anchor_cell)
        anchor_norm = f"{anchor_parsed[0]}{anchor_parsed[1]}" if anchor_parsed else sg.anchor_cell.strip().upper()
        akey = (sg.source_name, sg.sheet, anchor_norm)
        anchor_to_groups.setdefault(akey, []).append(sg)
        shared_id_to_anchor[sg.shared_id] = akey

    # 检查是否存在 single 记录引用同一金额锚格（同一金额格既作单行又作共享 -> 第 1 步冲突）
    single_collisions_by_anchor: dict[tuple[str, str, str], list[LedgerRecord]] = {}
    conflicting_single_rows: set[tuple[str, str, int]] = set()
    for rec in ledger_result.records:
        if rec.amount_scope != "single":
            continue
        s_anchor = _extract_single_anchor_cell(rec)
        if not s_anchor:
            continue
        akey = (rec.source_name, rec.sheet, s_anchor)
        if akey in anchor_to_groups:
            single_collisions_by_anchor.setdefault(akey, []).append(rec)
            conflicting_single_rows.add((rec.source_name, rec.sheet, rec.row))

    decisions: dict[tuple[str, str, str], SharedAllocationDecision] = {}

    for akey, sgs in anchor_to_groups.items():
        source_name, sheet, anchor_cell = akey
        primary_sg = sgs[0]
        shared_ids = tuple(sg.shared_id for sg in sgs)

        # 汇总该锚格全部声明（R1-P1 + R2-P1）
        all_decls: list[SharedAmountDeclaration] = []
        for sg in sgs:
            if sg.declarations:
                all_decls.extend(sg.declarations)
            else:
                all_decls.append(
                    SharedAmountDeclaration(
                        declared_row=(sg.selected_rows[0] if sg.selected_rows else (sg.scope_rows[0] if sg.scope_rows else 0)),
                        anchor_cell=anchor_cell,
                        scope_range=sg.scope_range,
                        scope_rows=tuple(sorted(set(sg.scope_rows))),
                        block_id=sg.block_id,
                    )
                )
        single_cols = single_collisions_by_anchor.get(akey, [])

        # 汇总选中行（兼容全量 selected_rows 与手工构造）
        all_scope_union: set[int] = set()
        for d in all_decls:
            all_scope_union.update(d.scope_rows)
        for rec in single_cols:
            all_scope_union.add(rec.row)
        union_rows = tuple(sorted(all_scope_union))

        sel_from_sgs: set[int] = set()
        for sg in sgs:
            sel_from_sgs.update(sg.selected_rows)
        for d in all_decls:
            if d.declared_row > 0:
                sel_from_sgs.add(d.declared_row)
        for rec in single_cols:
            sel_from_sgs.add(rec.row)
        for s_src, s_sh, s_row in selected_loc_by_key:
            if s_src == source_name and s_sh == sheet and s_row in all_scope_union:
                sel_from_sgs.add(s_row)
        selected_rows_union = tuple(sorted(r for r in sel_from_sgs if r in all_scope_union))

        # 核对 1：引用同一金额格的全部声明，覆盖行必须完全一致
        decl_row_tuples: list[tuple[int, ...]] = [tuple(sorted(set(d.scope_rows))) for d in all_decls]
        for rec in single_cols:
            decl_row_tuples.append((rec.row,))
        unique_row_tuples = list(dict.fromkeys(decl_row_tuples))
        if len(unique_row_tuples) != 1 or len(unique_row_tuples[0]) < 2:
            desc_parts = [
                f"第{d.declared_row}行({d.scope_range}:第{','.join(map(str, d.scope_rows))}行)"
                for d in all_decls
            ] + [f"第{r.row}行(单行)" for r in single_cols]
            decisions[akey] = SharedAllocationDecision(
                anchor_key=akey,
                shared_ids=shared_ids,
                primary_sg=primary_sg,
                scope_range=primary_sg.scope_range,
                scope_rows=union_rows,
                selected_rows=selected_rows_union,
                status="failed",
                fail_reason_code="inconsistent_scope",
                fail_reason_detail=f"同一金额格{plain_place(sheet + '!' + anchor_cell)} 各行给出的覆盖范围不一致（{'；'.join(desc_parts)}）",
                scope_trustworthy=False,
            )
            continue

        scope_rows = unique_row_tuples[0]
        selected_rows = tuple(sorted(r for r in selected_rows_union if r in scope_rows))
        anchor_parsed = _parse_coord_col_row(anchor_cell)
        anchor_col = primary_sg.anchor_column or (anchor_parsed[0] if anchor_parsed else "")
        anchor_row = anchor_parsed[1] if anchor_parsed else scope_rows[0]
        canonical_scope_range = (
            primary_sg.scope_range
            if len({sg.scope_range for sg in sgs}) == 1
            else f"{anchor_col}{scope_rows[0]}:{anchor_col}{scope_rows[-1]}"
        )

        # 核对 2：覆盖行都在同一表块内；金额格在该表块的工厂开票金额栏
        block_ids = {d.block_id for d in all_decls if d.block_id} | {sg.block_id for sg in sgs if sg.block_id}
        block_invalid_reasons: list[str] = []
        if len(block_ids) > 1:
            block_invalid_reasons.append(f"覆盖行跨多个表块（{','.join(sorted(block_ids))}）")
        if any(sg.scope_in_same_block is False for sg in sgs):
            block_invalid_reasons.append("覆盖行超出所在表块数据行范围")
        elif primary_sg.block_data_start_row is not None and primary_sg.block_data_end_row is not None:
            b_start, b_end = primary_sg.block_data_start_row, primary_sg.block_data_end_row
            if any(not (b_start <= r <= b_end) for r in scope_rows) or not (b_start <= anchor_row <= b_end):
                block_invalid_reasons.append(f"覆盖行超出表块数据行范围（{b_start}–{b_end}）")
        if any(sg.amount_in_amount_column is False for sg in sgs):
            block_invalid_reasons.append(f"金额格 {anchor_cell} 不在该表块的工厂开票金额栏")
        elif primary_sg.amount_column is not None and anchor_col and anchor_col != primary_sg.amount_column:
            block_invalid_reasons.append(
                f"金额格 {anchor_cell} 位于 {anchor_col} 列，与表块工厂开票金额栏 {primary_sg.amount_column} 列不符"
            )
        elif primary_sg.block_id is not None and primary_sg.amount_column is None:
            block_invalid_reasons.append("所在表块未认出工厂开票金额栏")

        if block_invalid_reasons:
            decisions[akey] = SharedAllocationDecision(
                anchor_key=akey,
                shared_ids=shared_ids,
                primary_sg=primary_sg,
                scope_range=canonical_scope_range,
                scope_rows=scope_rows,
                selected_rows=selected_rows,
                status="failed",
                fail_reason_code="block_or_amount_col_invalid",
                fail_reason_detail="；".join(dict.fromkeys(block_invalid_reasons)),
                scope_trustworthy=False,
            )
            continue

        # 核对 3：认出报关金额栏，且表头格与所读的栏同栏
        w_col_raw = next((sg.weight_column for sg in sgs if sg.weight_column), None)
        w_hcell_raw = next((sg.weight_header_cell for sg in sgs if sg.weight_header_cell), None)
        w_col = w_col_raw.strip().upper() if isinstance(w_col_raw, str) and w_col_raw.strip() else None
        w_hcell = w_hcell_raw.strip().upper() if isinstance(w_hcell_raw, str) and w_hcell_raw.strip() else None
        if not w_col:
            decisions[akey] = SharedAllocationDecision(
                anchor_key=akey,
                shared_ids=shared_ids,
                primary_sg=primary_sg,
                scope_range=canonical_scope_range,
                scope_rows=scope_rows,
                selected_rows=selected_rows,
                status="failed",
                fail_reason_code="missing_or_mismatched_weight_column",
                fail_reason_detail="开票记录所在表块未认出报关金额栏",
                scope_trustworthy=True,
            )
            continue
        h_parsed = _parse_coord_col_row(w_hcell)
        if h_parsed is None or h_parsed[0] != w_col:
            decisions[akey] = SharedAllocationDecision(
                anchor_key=akey,
                shared_ids=shared_ids,
                primary_sg=primary_sg,
                scope_range=canonical_scope_range,
                scope_rows=scope_rows,
                selected_rows=selected_rows,
                status="failed",
                fail_reason_code="missing_or_mismatched_weight_column",
                fail_reason_detail=(
                    f"报关金额栏为 {w_col} 列，但表头格为 {w_hcell or '缺失'}，与所读栏不一致"
                ),
                scope_trustworthy=True,
            )
            continue

        # 核对 4：每行报关金额按 keep_raw 取值后为正数，且不是跨行合并格（R2-P2）
        weight_by_row: dict[int, SharedAmountWeightRow] = {}
        for sg in sgs:
            for wr in sg.weight_rows:
                if wr.row not in weight_by_row:
                    weight_by_row[wr.row] = wr
        parsed_weights: list[tuple[SharedAmountWeightRow, AmountPrecisionResult]] = []
        weight_errors: list[str] = []
        for r in scope_rows:
            wr = weight_by_row.get(r)
            coord = (wr.cell if wr and wr.cell else f"{w_col}{r}")
            if wr is None:
                weight_errors.append(f"{coord} 报关金额为空")
                continue
            if wr.merged_range or wr.missing_reason == "merged_vertical":
                m_rng = wr.merged_range or coord
                weight_errors.append(f"{m_rng} 几行共用一个合并的报关金额格")
                continue
            if wr.raw_text is None:
                if wr.value_source == "缺失" and wr.missing_reason:
                    weight_errors.append(f"{coord} 报关金额无法取值（{wr.missing_reason}）")
                elif wr.display_text:
                    weight_errors.append(f"{coord}（{wr.display_text}）不是有效数值")
                else:
                    weight_errors.append(f"{coord} 报关金额为空")
                continue
            w_prec = _parse_weight_precision(wr.raw_text)
            if w_prec is None:
                weight_errors.append(f"{coord}（{wr.display_text or wr.raw_text}）不是有效数值")
                continue
            if w_prec.adopted_decimal <= Decimal("0"):
                weight_errors.append(f"{coord}（{wr.raw_text}）不大于 0")
                continue
            parsed_weights.append((wr, w_prec))

        if weight_errors:
            decisions[akey] = SharedAllocationDecision(
                anchor_key=akey,
                shared_ids=shared_ids,
                primary_sg=primary_sg,
                scope_range=canonical_scope_range,
                scope_rows=scope_rows,
                selected_rows=selected_rows,
                status="failed",
                fail_reason_code="invalid_weight_values",
                fail_reason_detail="；".join(dict.fromkeys(weight_errors)),
                scope_trustworthy=True,
            )
            continue

        # 核对 5：本次选中的行同属一份合同（同合同号、同工厂），含未归入任何合同组的选中行
        referenced_groups: set[int] = set()
        cf_pairs: set[tuple[str, str]] = set()
        cf_display: list[str] = []
        cross_contract_problem = False
        for r in selected_rows:
            rk = (source_name, sheet, r)
            g_set = row_group_indices.get(rk, set())
            referenced_groups.update(g_set)
            if len(g_set) > 1:
                cross_contract_problem = True
                for gi in sorted(g_set):
                    _nc, _nf, dc, df = group_contract_factory[gi]
                    cf_display.append(f"{dc}/{df}")
                continue
            if len(g_set) == 1:
                gi = next(iter(g_set))
                nc, nf, dc, df = group_contract_factory[gi]
                if not nc or not nf:
                    cross_contract_problem = True
                else:
                    cf_pairs.add((nc, nf))
                    cf_display.append(f"{dc}/{df}")
            else:
                rec = rec_by_key.get(rk)
                u_item = unassigned_by_key.get(rk)
                sel_loc = selected_loc_by_key.get(rk)
                c_val = (
                    (rec.contract_no.get("value") if rec else None)
                    or (u_item.get("contract_no") if u_item else None)
                    or (sel_loc.contract_no_hint if sel_loc else None)
                )
                f_val = (
                    (rec.factory.get("value") if rec else None)
                    or (u_item.get("factory") if u_item else None)
                )
                nc, nf = _norm_identity(c_val), _norm_identity(f_val)
                if not nc or not nf:
                    cross_contract_problem = True
                    cf_display.append(f"第{r}行({c_val or '合同号空'}/{f_val or '工厂空'})")
                else:
                    cf_pairs.add((nc, nf))
                    cf_display.append(f"{str(c_val).strip()}/{str(f_val).strip()}")

        if selected_rows and (cross_contract_problem or len(referenced_groups) > 1 or len(cf_pairs) != 1):
            uniq_cf = list(dict.fromkeys(cf_display))
            decisions[akey] = SharedAllocationDecision(
                anchor_key=akey,
                shared_ids=shared_ids,
                primary_sg=primary_sg,
                scope_range=canonical_scope_range,
                scope_rows=scope_rows,
                selected_rows=selected_rows,
                status="failed",
                fail_reason_code="cross_contract_selected",
                fail_reason_detail=f"本次选中行分属不同合同或缺少合同归属（{'、'.join(uniq_cf)}），按规定不跨合同分摊",
                scope_trustworthy=True,
            )
            continue

        # 核对 6：共享总额已确定到分（keep_raw 未到分不分摊）
        if primary_sg.raw_value_text is None or primary_sg.value_source == "缺失":
            decisions[akey] = SharedAllocationDecision(
                anchor_key=akey,
                shared_ids=shared_ids,
                primary_sg=primary_sg,
                scope_range=canonical_scope_range,
                scope_rows=scope_rows,
                selected_rows=selected_rows,
                status="failed",
                fail_reason_code="missing_or_unconfirmed_total",
                fail_reason_detail=f"{plain_place(sheet + '!' + anchor_cell)} 共享总额缺失或公式缺缓存无法确定",
                scope_trustworthy=True,
            )
            continue
        total_prec = analyze_amount_precision(primary_sg.raw_value_text, subcent_mode=subcent_mode)
        if total_prec is None:
            decisions[akey] = SharedAllocationDecision(
                anchor_key=akey,
                shared_ids=shared_ids,
                primary_sg=primary_sg,
                scope_range=canonical_scope_range,
                scope_rows=scope_rows,
                selected_rows=selected_rows,
                status="failed",
                fail_reason_code="missing_or_unconfirmed_total",
                fail_reason_detail=f"{plain_place(sheet + '!' + anchor_cell)} 共享总额（{primary_sg.raw_value_text}）无法解析为有效金额",
                scope_trustworthy=True,
            )
            continue
        if total_prec.keep_raw:
            decisions[akey] = SharedAllocationDecision(
                anchor_key=akey,
                shared_ids=shared_ids,
                primary_sg=primary_sg,
                scope_range=canonical_scope_range,
                scope_rows=scope_rows,
                selected_rows=selected_rows,
                status="failed",
                fail_reason_code="total_not_to_cent_keep_raw",
                fail_reason_detail=f"{plain_place(sheet + '!' + anchor_cell)} 共享总额原值 {total_prec.raw_text} 超过分位，保留原值模式未确定到分",
                scope_trustworthy=True,
                total_precision=total_prec,
            )
            continue

        # 核对 7：纯函数按 ROUND_HALF_UP 计算份额，尾差给最后一行，负份额不分摊
        shares = allocate_shared_amount(
            total_prec.adopted_decimal,
            [w_prec.adopted_decimal for _wr, w_prec in parsed_weights],
        )
        if shares is None:
            decisions[akey] = SharedAllocationDecision(
                anchor_key=akey,
                shared_ids=shared_ids,
                primary_sg=primary_sg,
                scope_range=canonical_scope_range,
                scope_rows=scope_rows,
                selected_rows=selected_rows,
                status="failed",
                fail_reason_code="negative_share",
                fail_reason_detail=f"{plain_place(sheet + '!' + canonical_scope_range)} 总额 {total_prec.adopted_text} 按尾差规则会出现负数份额",
                scope_trustworthy=True,
                total_precision=total_prec,
            )
            continue

        row_details: list[SharedAllocationRowDetail] = []
        shares_by_row: dict[int, Decimal] = {}
        ev_list: list[dict[str, str]] = [dict(e) for e in primary_sg.evidence]
        selected_set = set(selected_rows)
        all_readback_ok = bool(ev_list) and all(e.get("readback") == "已核对" for e in ev_list)

        for (wr, w_prec), share_dec in zip(parsed_weights, shares):
            cell_coord = wr.cell or f"{w_col}{wr.row}"
            rb = wr.readback if wr.readback in {"已核对", "看图识别", "不符"} else "看图识别"
            if rb != "已核对":
                all_readback_ok = False
            ev_item = make_evidence(
                source_name,
                f"{sheet}!{cell_coord}",
                str(wr.raw_text if wr.raw_text is not None else w_prec.adopted_text),
                rb,
            )
            if ev_item not in ev_list:
                ev_list.append(ev_item)
            shares_by_row[wr.row] = share_dec
            row_details.append(
                SharedAllocationRowDetail(
                    row=wr.row,
                    weight_cell=cell_coord,
                    weight_raw_text=wr.raw_text,
                    weight_decimal=w_prec.adopted_decimal,
                    share_decimal=share_dec,
                    is_selected=(wr.row in selected_set),
                )
            )

        decisions[akey] = SharedAllocationDecision(
            anchor_key=akey,
            shared_ids=shared_ids,
            primary_sg=primary_sg,
            scope_range=canonical_scope_range,
            scope_rows=scope_rows,
            selected_rows=selected_rows,
            status="allocated",
            fail_reason_code=None,
            fail_reason_detail="",
            scope_trustworthy=True,
            total_precision=total_prec,
            total_decimal=total_prec.adopted_decimal,
            total_text=total_prec.adopted_text,
            total_rounded=total_prec.rounded,
            needs_review=(not all_readback_ok) or total_prec.rounded,
            row_details=tuple(row_details),
            shares_by_row=shares_by_row,
            all_evidence=tuple(ev_list),
        )

    return decisions, shared_id_to_anchor, compound_shared_ids, conflicting_single_rows


def _format_allocation_detail_note(decision: SharedAllocationDecision) -> str:
    """按与 report.py 约定的“共享金额分摊明细（...”格式生成完整分摊明细。"""
    _src, sheet, _anchor = decision.anchor_key
    total_comma = _format_comma_2dp(decision.total_decimal or Decimal("0"))
    extra = ""
    if decision.total_rounded and decision.total_precision is not None:
        extra = f"，原值 {decision.total_precision.raw_text} 四舍五入到分"
    header = (
        f"{ALLOCATED_DETAIL_NOTE_PREFIX}{plain_place(sheet + '!' + decision.scope_range)}，"
        f"共享总额 {total_comma}{extra}，共 {len(decision.row_details)} 行）："
    )
    body_lines = [header]
    for rd in decision.row_details:
        w_txt = _format_comma_plain(rd.weight_decimal) if rd.weight_decimal is not None else str(rd.weight_raw_text or "")
        s_txt = _format_comma_2dp(rd.share_decimal) if rd.share_decimal is not None else ""
        sel_txt = "本次选中" if rd.is_selected else "未选中，仅参与比例"
        body_lines.append(
            f"第{rd.row}行：{rd.weight_cell} 报关金额 {w_txt} → 份额 {s_txt}（{sel_txt}）"
        )
    return "\n".join(body_lines)


def _build_allocated_notice_message(
    decision: SharedAllocationDecision,
    used_rows: Sequence[int],
) -> str:
    """构造紧凑的 <=240 字分摊一般提示正文（不含长文件名，含金额格、总额、分得行摘要）。"""
    _src, sheet, _anchor = decision.anchor_key
    total_comma = _format_comma_2dp(decision.total_decimal or Decimal("0"))
    total_n = len(decision.row_details)
    used_sorted = sorted(set(used_rows))
    has_unselected = any(not rd.is_selected for rd in decision.row_details)
    is_partial_used = len(used_sorted) < total_n
    scope_prefix = f"开票记录{plain_place(sheet + '!' + decision.scope_range)}"
    if has_unselected or is_partial_used:
        scope_prefix += f"（共{total_n}行）"
    head = f"{scope_prefix} 共享总额 {total_comma} 已按报关金额比例分摊，本次分得"
    tail_full = (
        "（未选行仅参与比例）。各行报关金额与份额明细见检查报告“说明”。"
        if has_unselected
        else "。各行报关金额与份额明细见检查报告“说明”。"
    )

    row_tokens = [
        f"第{r}行({_format_comma_2dp(decision.shares_by_row[r])})"
        for r in used_sorted
        if r in decision.shares_by_row
    ]
    full_candidate = f"{head}{'、'.join(row_tokens)}{tail_full}"
    if len(full_candidate) <= 235:
        return full_candidate

    # 6 行以上自动紧凑摘要，绝不超 240 字或截断关键信息
    suffix = f"等共{len(used_sorted)}行（全范围{total_n}行）。各行报关金额与份额明细见检查报告“说明”。"
    picked: list[str] = []
    for tok in row_tokens:
        trial = f"{head}{'、'.join([*picked, tok])}{suffix}"
        if len(trial) <= 235:
            picked.append(tok)
        else:
            break
    if not picked:
        return f"{head}共{len(used_sorted)}行（全范围{total_n}行）。各行报关金额与份额明细见检查报告“说明”。"
    return f"{head}{'、'.join(picked)}{suffix}"


def _build_failed_shared_action(fail_reason_code: str | None) -> str:
    """按人类规格 §6 第 6 条原因表构造对应重跑做法与完整两张表手填做法。"""
    if fail_reason_code == "missing_or_mismatched_weight_column":
        prefix = "请在开票记录补上各行报关金额后重跑；"
    elif fail_reason_code == "invalid_weight_values":
        prefix = "请在开票记录补上或拆开各行报关金额后重跑；"
    elif fail_reason_code in {"inconsistent_scope", "block_or_amount_col_invalid", "cross_contract_selected"}:
        prefix = "请核对这几行的合同号、工厂和金额格范围后重跑；"
    elif fail_reason_code == "negative_share":
        prefix = "请在开票记录分行填写开票金额后重跑；"
    elif fail_reason_code == "missing_or_unconfirmed_total":
        prefix = "请在原工作簿重算保存后重跑；"
    elif fail_reason_code == "total_not_to_cent_keep_raw":
        prefix = "请在开票记录确认精确到分的金额或分行填写开票金额后重跑；"
    else:
        prefix = "请在开票记录分行填写开票金额后重跑；"
    return prefix + _HANDFILL_ACTION


def normalize_iso_date(value: object) -> str | None:
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    text = unicodedata.normalize("NFKC", str(value)).strip()
    if not text:
        return None
    if "T" in text:
        text = text.split("T", 1)[0].strip()
    m = re.match(r"^\s*(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?\s*$", text)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3))).isoformat()
        except ValueError:
            return None
    digits = re.sub(r"[^0-9]", "", text)
    if len(digits) == 8:
        try:
            return date(int(digits[:4]), int(digits[4:6]), int(digits[6:8])).isoformat()
        except ValueError:
            return None
    return None


def compute_contract_dates(
    declaration_date_value: object,
    *,
    contract_offset_days: int = -45,
    delivery_offset_days: int = -3,
) -> tuple[str | None, str | None]:
    """C11：按自然日从报关单申报日期计算签订日期（-45天）与交货期（-3天）。"""
    iso_decl = normalize_iso_date(declaration_date_value)
    if iso_decl is None:
        return None, None
    decl_dt = date.fromisoformat(iso_decl)
    signing_dt = decl_dt + timedelta(days=contract_offset_days)
    delivery_dt = decl_dt + timedelta(days=delivery_offset_days)
    return signing_dt.isoformat(), delivery_dt.isoformat()


def _norm_origin(value: object) -> str:
    if value is None:
        return ""
    text = unicodedata.normalize("NFKC", str(value))
    return re.sub(r"\s+", "", text)


def compare_origins(master_origin: object, declaration_origin: object) -> bool | None:
    """货源地原文比对：只做空白归一化，绝不因行政层级包含关系判同。"""
    m_norm = _norm_origin(master_origin)
    d_norm = _norm_origin(declaration_origin)
    if not m_norm or not d_norm:
        return None
    return m_norm == d_norm


def _json_quantity_value(dec: Decimal) -> int | str:
    if dec == dec.to_integral_value():
        return int(dec)
    return _format_decimal_plain(dec)


def _derive_field_state(
    value: Any,
    *,
    source: str,
    evidences: Sequence[Mapping[str, Any]],
    preferred_state: str = "通过",
) -> str:
    if value is None or (isinstance(value, str) and not value.strip()):
        return preferred_state if preferred_state in {"缺失", "冲突"} else "缺失"
    readbacks = [ev.get("readback") for ev in evidences]
    if any(rb in {"看图识别", "不符"} for rb in readbacks):
        return "待复核"
    if preferred_state == "通过" and source in {"原件抽取", "基础档"} and not evidences:
        return "待复核"
    return preferred_state


def _make_checked_field(
    value: Any,
    *,
    source: str,
    evidence: Sequence[Mapping[str, Any]] = (),
    preferred_state: str = "通过",
    optional_empty: bool = False,
    notes: Sequence[str] = (),
) -> dict[str, Any]:
    state = _derive_field_state(
        value,
        source=source,
        evidences=evidence,
        preferred_state=preferred_state,
    )
    return make_field_value(
        value,
        state=state,
        source=source,
        evidence=evidence,
        optional_empty=optional_empty,
        notes=notes,
    )


def _safe_sha256(sha: str | None, fallback_seed: str) -> str:
    if isinstance(sha, str) and _HEX64_RE.fullmatch(sha):
        return sha
    return hashlib.sha256(fallback_seed.encode("utf-8")).hexdigest()


def _sanitize_notice_sources(sources: Sequence[Mapping[str, Any]]) -> list[dict[str, Any]]:
    cleaned: list[dict[str, Any]] = []
    for raw in sources:
        if not isinstance(raw, Mapping):
            continue
        item = dict(raw)
        cr = item.get("cell_range")
        if isinstance(cr, str) and cr.startswith("row:") and cr[4:].isdigit():
            item.pop("cell_range", None)
            item["row"] = int(cr[4:])
        elif isinstance(cr, str):
            norm_cr = cr.replace("$", "").strip().upper()
            if _CELL_RANGE_RE.fullmatch(norm_cr):
                item["cell_range"] = norm_cr
            else:
                item.pop("cell_range", None)
        if item not in cleaned:
            cleaned.append(item)
    return cleaned


def _normalize_forwarded_notice(
    raw_notice: Mapping[str, Any],
    *,
    extra_files: Sequence[str] = (),
) -> dict[str, Any]:
    level = str(raw_notice.get("level") or "general")
    if level not in {"important", "general"}:
        level = "general"
    category = str(raw_notice.get("category") or "supplement")
    if category not in {"identity", "quantity", "amount", "supplement", "recognition"}:
        category = "supplement"
    affected = list(dict.fromkeys([*(str(f) for f in (raw_notice.get("affected_files") or ()) if str(f).strip()), *extra_files]))
    return {
        "level": level,
        "category": category,
        "kind": str(raw_notice.get("kind") or "uncertain"),
        "title": clamp_title(str(raw_notice.get("title") or "待核对事项")),
        "message": clamp_message(str(raw_notice.get("message") or "请核对相关原件内容。")),
        "effect": sanitize_business_text(str(raw_notice.get("effect") or "相关字段已按规则处理。")),
        "action": sanitize_business_text(str(raw_notice.get("action") or "请核对对应原件后按需处理。")),
        "sources": _sanitize_notice_sources(raw_notice.get("sources") or ()),
        "affected_files": affected,
        "group_key": raw_notice.get("group_key"),
    }


def _collect_blank_amount_evidence(
    contrib_records: Sequence[LedgerRecord],
    shared_by_id: Mapping[str, SharedAmountGroup],
) -> list[dict[str, str]]:
    """3.5.7：明细金额因共享未分摊、复合数量或公式缺缓存留空时，保留开票金额格或共享锚格证据。"""
    evs: list[dict[str, str]] = []
    for rec in contrib_records:
        rec_evs = [dict(e) for e in (rec.amount.get("evidence") or ()) if isinstance(e, Mapping)]
        if rec_evs:
            for ev in rec_evs:
                if ev not in evs:
                    evs.append(ev)
            continue
        if rec.amount_shared_id and rec.amount_shared_id in shared_by_id:
            sg = shared_by_id[rec.amount_shared_id]
            if sg.evidence:
                for ev in sg.evidence:
                    ev_copy = dict(ev)
                    if ev_copy not in evs:
                        evs.append(ev_copy)
                continue
            if sg.anchor_cell:
                ev_fb = make_evidence(
                    sg.source_name,
                    f"{sg.sheet}!{sg.anchor_cell}",
                    str(sg.raw_value_text or sg.formula_text or ""),
                    "已核对",
                )
                if ev_fb not in evs:
                    evs.append(ev_fb)
                continue
        if rec.amount_raw_lexeme is not None or rec.amount_formula_text is not None:
            anchor = _extract_single_anchor_cell(rec)
            if anchor:
                ev_fb = make_evidence(
                    rec.source_name,
                    f"{rec.sheet}!{anchor}",
                    str(rec.amount_raw_lexeme if rec.amount_raw_lexeme is not None else (rec.amount_formula_text or "")),
                    "已核对",
                )
                if ev_fb not in evs:
                    evs.append(ev_fb)
    return evs


@dataclass
class ItemSplit:
    """同一开票行分给各报关项的金额和共用的比例依据。"""

    shares: dict[tuple[str, int], Decimal]
    evidence: list[dict[str, Any]]
    detail: str
    review: bool


def _split_items(
    rec: LedgerRecord,
    lines: list[RelatedLineMatch],
    row_allocation: SharedAllocationDecision | None,
    shared_by_id: Mapping[str, SharedAmountGroup],
    subcent_mode: str,
) -> ItemSplit | None:
    """规格 §6。先取一次开票行金额，再按所对应报关项的同币种总价分到分。"""
    rounded_from = ""
    if row_allocation:
        total = row_allocation.shares_by_row[rec.row]
        evidence = list(row_allocation.all_evidence)
        review = row_allocation.needs_review
    else:
        if rec.amount_scope == "compound_unallocated":
            raw = shared_by_id[rec.amount_shared_id].raw_value_text
        elif rec.amount_scope == "single":
            raw = rec.amount.get("value")
        else:
            return None
        precision = analyze_amount_precision(rec.amount_raw_lexeme or raw, effective_value=raw, subcent_mode=subcent_mode)
        if not precision or precision.keep_raw or raw is None:
            return None
        total = precision.adopted_decimal
        if precision.is_real_subcent:
            rounded_from = f"（原值 {precision.raw_text} 已舍入到分）"
        evidence = _collect_blank_amount_evidence([rec], shared_by_id)
        review = precision.is_real_subcent

    weights = []
    currencies = set()
    for line in lines:
        item = line.declaration_item
        weight = _parse_decimal(item.declared_amount.get("value"))
        currency = str(item.currency.get("value") or "").strip()
        if weight is None or not currency:
            return None
        for source in (item.declared_amount, item.currency):
            if not source.get("evidence") or any(ev["readback"] == "不符" for ev in source["evidence"]):
                return None
            evidence.extend(source["evidence"])
            review |= source.get("state") != "通过"
        weights.append(weight)
        currencies.add(currency)
    if len(currencies) != 1:
        return None
    shares = allocate_shared_amount(total, weights)
    if shares is None:
        return None
    detail = [f"{ALLOCATED_DETAIL_NOTE_PREFIX}{rec.sheet} 第{rec.row}行，开票金额 {total:,.2f}{rounded_from}，报关币种 {currencies.pop()}）"]
    by_item = {}
    for line, weight, share in zip(lines, weights, shares):
        by_item[line.declaration_id, line.item_no] = share
        detail.append(f"第{line.item_no}项 报关总价 {_format_comma_plain(weight)} → 份额 {share:,.2f}")
    return ItemSplit(by_item, evidence, "\n".join(detail), review)


def _extract_notice_source_rows(src: Mapping[str, Any]) -> list[tuple[str, str, int]]:
    """从提示的单个 source 字典解析出所有涉及的 (source_name, sheet, row) 行位。"""
    fname = str(src.get("file") or src.get("source_name") or "").strip()
    sh = str(src.get("sheet") or src.get("worksheet_name") or "").strip()
    if not fname or not sh:
        return []
    cr = str(src.get("cell_range") or src.get("range") or src.get("cell") or "").strip()
    if cr:
        if cr.startswith("row:") and cr[4:].isdigit():
            return [(fname, sh, int(cr[4:]))]
        m_rng = _RANGE_PARTS_RE.fullmatch(cr.upper())
        if m_rng:
            r1, r2 = int(m_rng.group(2)), int(m_rng.group(4))
            lo, hi = min(r1, r2), max(r1, r2)
            # 保护极端超大区间，仅展开合理范围
            if hi - lo <= 500:
                return [(fname, sh, r) for r in range(lo, hi + 1)]
            return [(fname, sh, lo), (fname, sh, hi)]
        m_cell = _COORD_RE.fullmatch(cr.upper())
        if m_cell:
            return [(fname, sh, int(m_cell.group(2)))]
        m_r = re.search(r"([1-9][0-9]*)", cr)
        if m_r:
            return [(fname, sh, int(m_r.group(1)))]
    r_no = src.get("row")
    if type(r_no) is int and r_no >= 1:
        return [(fname, sh, r_no)]
    return []


def _collect_batch_inputs(
    batch_facts: BatchFacts | None,
    ledger_result: LedgerBatchResult,
    declaration_result: DeclarationBatchResult,
) -> list[dict[str, str]]:
    inputs: list[dict[str, str]] = []
    seen: set[tuple[str, str, str]] = set()

    def _add(source_name: str, sha: str | None, material_id: str) -> None:
        if not source_name:
            return
        safe_sha = _safe_sha256(sha, f"{material_id}:{source_name}")
        key = (material_id, source_name, safe_sha)
        if key in seen:
            return
        seen.add(key)
        inputs.append(
            {
                "source_name": source_name,
                "sha256": safe_sha,
                "material_id": material_id,
                "role": _MATERIAL_ROLES.get(material_id, "primary_input"),
            }
        )

    if batch_facts is not None:
        for wb in batch_facts.invoice_workbooks:
            _add(wb.source_name, wb.sha256, "invoice_records")
        for doc in batch_facts.declarations:
            _add(doc.source_name, doc.sha256, "declarations")
        for wb in batch_facts.company_masters:
            _add(wb.source_name, wb.sha256, "company_master")
        for wb in batch_facts.factory_masters:
            _add(wb.source_name, wb.sha256, "factory_master")
    else:
        for s in ledger_result.workbook_structures:
            _add(s.source_name, None, "invoice_records")
        for r in ledger_result.records:
            _add(r.source_name, None, "invoice_records")
        for d in declaration_result.documents:
            _add(d.source_name, d.sha256, "declarations")
        for d in declaration_result.declarations:
            _add(d.source_name, d.sha256, "declarations")

    return inputs


# ---------------------------------------------------------------------------
# S6 核心入口：run_business_stage
# ---------------------------------------------------------------------------


def run_business_stage(
    *,
    batch_facts: BatchFacts | None = None,
    ledger_result: LedgerBatchResult,
    declaration_result: DeclarationBatchResult,
    relate_result: RelateBatchResult,
    policy: Mapping[str, Any] | None = None,
) -> dict[str, Any]:
    """执行 S6 确定性业务计算、守恒校验与分级提示汇总，返回通过 schema 校验的候选数据。"""
    started = time.monotonic()
    policy_obj = policy or load_policy()
    subcent_mode = str(policy_obj.get("subcent_amount_mode", "round_half_up")).strip()
    qty_mismatch_mode = str(policy_obj.get("quantity_mismatch_mode", "use_declaration")).strip()
    date_offsets = policy_obj.get("date_offsets_days") or {}
    contract_offset_days = int(date_offsets.get("contract_date", -45))
    delivery_offset_days = int(date_offsets.get("delivery_date", -3))
    default_signing_place = str(policy_obj.get("default_signing_place", "示例签约地"))

    rec_by_key: dict[tuple[str, str, int], LedgerRecord] = {
        (r.source_name, r.sheet, r.row): r for r in ledger_result.records
    }
    shared_by_id: dict[str, SharedAmountGroup] = {
        sg.shared_id: sg for sg in ledger_result.shared_amounts
    }

    # 统计每个开票行与每个共享金额组被多少条关联行/多少个组引用（C9 不跨行重复分配）
    rec_line_usage: dict[tuple[str, str, int], int] = {}
    shared_id_group_indices: dict[str, set[int]] = {}
    for g_idx, rgrp in enumerate(relate_result.groups):
        for rline in rgrp.lines:
            seen_rows_in_line: set[tuple[str, str, int]] = set()
            for lref in rline.ledger_refs:
                rk = (lref.source_name, lref.sheet, lref.row)
                if rk not in seen_rows_in_line:
                    seen_rows_in_line.add(rk)
                    rec_line_usage[rk] = rec_line_usage.get(rk, 0) + 1
                rec = rec_by_key.get(rk)
                if rec is not None and rec.amount_shared_id:
                    shared_id_group_indices.setdefault(rec.amount_shared_id, set()).add(g_idx)

    # 汇总未生成行（S3 unassigned + S5 unassigned）
    unassigned_out: list[dict[str, Any]] = [u.to_candidate_dict() for u in ledger_result.unassigned]
    seen_unassigned_keys = {(u["source_name"], u["sheet"], u["row"]) for u in unassigned_out}
    unassigned_shared_ids: set[str] = set()
    for u in unassigned_out:
        rec = rec_by_key.get((u["source_name"], u["sheet"], u["row"]))
        if rec and rec.amount_shared_id:
            unassigned_shared_ids.add(rec.amount_shared_id)
    for ru in relate_result.unassigned:
        rec = rec_by_key.get((ru.source_name, ru.sheet, ru.row))
        if rec and rec.amount_shared_id:
            unassigned_shared_ids.add(rec.amount_shared_id)
        uk = (ru.source_name, ru.sheet, ru.row)
        if uk not in seen_unassigned_keys:
            seen_unassigned_keys.add(uk)
            unassigned_out.append(ru.to_candidate_dict())

    # U10：先于逐组装配，以“文件＋工作表＋金额格”为键统一核对 7 条规则并计算分摊份额
    (
        alloc_decisions,
        shared_id_to_anchor,
        compound_shared_ids,
        conflicting_single_rows,
    ) = _evaluate_shared_allocations(
        ledger_result=ledger_result,
        relate_result=relate_result,
        rec_by_key=rec_by_key,
        unassigned_out=unassigned_out,
        subcent_mode=subcent_mode,
    )

    groups_out: list[dict[str, Any]] = []
    generated_group_meta: list[tuple[str, str, Any]] = []
    business_notices: list[dict[str, Any]] = []
    used_filenames: set[str] = set()
    used_group_ids: set[str] = set()

    # 用于把 S3/S4/S5/U10 提示绑定到具体输出文件名
    decl_source_to_files: dict[str, list[str]] = {}
    contract_to_files: dict[str, list[str]] = {}
    shared_id_to_files: dict[str, list[str]] = {}
    ledger_row_to_files: dict[tuple[str, str, int], list[str]] = {}
    allocated_anchor_to_files: dict[tuple[str, str, str], list[str]] = {}
    allocated_anchor_used_rows: dict[tuple[str, str, str], set[int]] = {}
    allocated_anchor_contracts: dict[tuple[str, str, str], list[str]] = {}
    failed_anchor_to_files: dict[tuple[str, str, str], list[str]] = {}
    failed_anchor_contracts: dict[tuple[str, str, str], list[str]] = {}
    resolved_compound_ids: set[str] = set()

    for g_idx, rgrp in enumerate(relate_result.groups):
        contract_str = str(rgrp.contract_no.get("value") or rgrp.contract_key or "").strip() or rgrp.contract_key
        short_name = rgrp.supplier.short_name
        output_filename = build_output_filename(contract_str, short_name, used_names=used_filenames)

        base_gid = f"{contract_str}__{short_name}"
        gid = base_gid
        suffix = 2
        while gid in used_group_ids:
            gid = f"{base_gid}__{suffix}"
            suffix += 1
        used_group_ids.add(gid)

        for dsrc in rgrp.declaration_sources:
            decl_source_to_files.setdefault(dsrc, []).append(output_filename)
        contract_to_files.setdefault(contract_str, []).append(output_filename)

        # 1. 供方 & 需方主体检查及提示
        sup_dict = rgrp.supplier.to_dict()
        supplier_out: dict[str, Any] = {
            "short_name": short_name,
            "name": sup_dict["name"],
            "address": sup_dict["address"],
        }
        if rgrp.supplier.status == "ambiguous" and rgrp.supplier.candidates:
            supplier_out["candidates"] = [dict(c) for c in rgrp.supplier.candidates]
            cand_desc = "；".join(
                f"{c['name']}（{c.get('address') or '地址空'}）" for c in rgrp.supplier.candidates
            )
            cand_sources = []
            for c in rgrp.supplier.candidates:
                for ev in c.get("evidence") or ():
                    loc = str(ev.get("location") or "")
                    if "!" in loc:
                        sh, cell = loc.split("!", 1)
                        cand_sources.append({"file": ev["source_name"], "sheet": sh, "cell_range": cell})
            business_notices.append(
                build_catalog_notice(
                    "ambiguous_supplier",
                    title=f"{short_name}同简称多法人"[:20],
                    message=f"《工厂开票信息表》中简称“{short_name}”对应多个法人，现有资料无法区分：{cand_desc}。",
                    effect=f"{output_filename} 中供方名称与地址已留空，未猜选。",
                    action=f"请确认实际法人后在《{output_filename}》购销合同 B4、B5 及送货单 A2 手填，或在基础档补充区分说明。",
                    sources=cand_sources,
                    affected_files=[output_filename],
                    group_key=f"ambiguous_supplier:{short_name}",
                )
            )
        elif (
            rgrp.supplier.name.get("value") is None
            or rgrp.supplier.address.get("value") is None
        ):
            missing_parts = []
            if rgrp.supplier.name.get("value") is None:
                missing_parts.append("全称")
            if rgrp.supplier.address.get("value") is None:
                missing_parts.append("地址")
            part_label = "和".join(missing_parts)
            business_notices.append(
                build_catalog_notice(
                    "missing_supplier",
                    title=f"{short_name}缺{part_label}"[:20],
                    message=f"《工厂开票信息表》中未查到“{short_name}”的有效{part_label}。",
                    effect=f"{output_filename} 中供方{part_label}已留空。",
                    action=f"请在《工厂开票信息表》补全“{short_name}”{part_label}后重新导入运行，或在生成文件购销合同 B4、B5 及送货单 A2 手填。",
                    sources=list(rgrp.supplier.lookup_sources),
                    affected_files=[output_filename],
                    group_key=f"missing_supplier:{short_name}",
                )
            )

        buyer_out = {
            "name": dict(rgrp.buyer.name),
            "address": dict(rgrp.buyer.address),
        }
        if rgrp.buyer.name.get("value") is None and rgrp.buyer.status != "conflict":
            decl_bu = rgrp.buyer.declaration_buyer_text or "报关单生产销售单位"
            business_notices.append(
                build_catalog_notice(
                    "missing_buyer",
                    title=f"{contract_str}需方未匹配"[:20],
                    message=f"报关单生产销售单位“{decl_bu}”在《公司开票信息表》中没有找到对得上的公司。",
                    effect=f"{output_filename} 中需方名称与地址已留空。",
                    action=f"请在《公司开票信息表》补充“{decl_bu}”的全称与地址后重新导入运行，或在文件手填。",
                    sources=[],
                    affected_files=[output_filename],
                    group_key=f"missing_buyer:{decl_bu}",
                )
            )

        # 2. 日期计算与冲突检查（C11）
        decl_date_obj = dict(rgrp.declaration_date)
        decl_date_val = normalize_iso_date(decl_date_obj.get("value")) if decl_date_obj.get("state") not in {"缺失", "冲突"} else None
        signing_place_fv = make_field_value(default_signing_place, state="通过", source="程序计算", evidence=[])

        if decl_date_val is not None:
            decl_date_obj["value"] = decl_date_val
            signing_iso, delivery_iso = compute_contract_dates(
                decl_date_val,
                contract_offset_days=contract_offset_days,
                delivery_offset_days=delivery_offset_days,
            )
            date_evs = list(decl_date_obj.get("evidence") or ())
            date_state = "通过" if decl_date_obj.get("state") == "通过" else "待复核"
            signing_date_fv = _make_checked_field(signing_iso, source="程序计算", evidence=date_evs, preferred_state=date_state)
            delivery_date_fv = _make_checked_field(delivery_iso, source="程序计算", evidence=date_evs, preferred_state=date_state)

            # 检查开票表辅助日期是否与报关申报日期冲突
            seen_date_pairs: set[tuple[str, str]] = set()
            for rline in rgrp.lines:
                for lref in rline.ledger_refs:
                    rec = rec_by_key.get((lref.source_name, lref.sheet, lref.row))
                    if rec is None or not rec.customs_date:
                        continue
                    led_date = normalize_iso_date(rec.customs_date.get("value"))
                    if led_date and led_date != decl_date_val and (led_date, decl_date_val) not in seen_date_pairs:
                        seen_date_pairs.add((led_date, decl_date_val))
                        led_srcs = []
                        for ev in rec.customs_date.get("evidence") or ():
                            loc = str(ev.get("location") or "")
                            if "!" in loc:
                                sh, cell = loc.split("!", 1)
                                led_srcs.append({"file": ev["source_name"], "sheet": sh, "cell_range": cell})
                        business_notices.append(
                            build_catalog_notice(
                                "date_conflict",
                                title=f"{contract_str}日期不一致"[:20],
                                message=f"开票记录日期为 {led_date}，报关单申报日期为 {decl_date_val}，两者不同。",
                                effect=f"已按报关单申报日期 {decl_date_val} 计算签订日期（{signing_iso}）与交货期（{delivery_iso}）。",
                                action="无需操作；如报关单日期有误，请更换正确报关单后重新运行。",
                                sources=led_srcs,
                                affected_files=[output_filename],
                                group_key=f"date_conflict:{contract_str}:{led_date}:{decl_date_val}",
                            )
                        )
        else:
            signing_date_fv = make_field_value(None, state="缺失", source="程序计算", evidence=[])
            delivery_date_fv = make_field_value(None, state="缺失", source="程序计算", evidence=[])
            if decl_date_obj.get("state") != "冲突":
                decl_date_obj = make_field_value(None, state="缺失", source="原件抽取", evidence=decl_date_obj.get("evidence") or ())
                # 检查是否只有开票表日期
                ledger_dates = sorted(
                    {
                        d
                        for rline in rgrp.lines
                        for lref in rline.ledger_refs
                        for rec in [rec_by_key.get((lref.source_name, lref.sheet, lref.row))]
                        if rec and rec.customs_date
                        for d in [normalize_iso_date(rec.customs_date.get("value"))]
                        if d
                    }
                )
                hint = f"（开票记录辅助日期为 {'、'.join(ledger_dates)}，不能替代申报日期）" if ledger_dates else ""
                business_notices.append(
                    build_catalog_notice(
                        "missing_declaration_date",
                        title=f"{contract_str}缺申报日期"[:20],
                        message=f"报关单缺少可确认的申报日期{hint}。",
                        effect=f"{output_filename} 中签订日期与交货期已留空，未以开票表日期倒推。",
                        action="请补充含清晰申报日期的报关单后重新运行，或在文件手填签订日期与交货期。",
                        sources=[],
                        affected_files=[output_filename],
                        group_key=f"missing_decl_date:{contract_str}",
                    )
                )

        # 3. 逐行明细计算（C9 / C10 + Q6 / C11 / C12 + Q1）
        lines_out: list[dict[str, Any]] = []
        group_line_decimals: list[Decimal | None] = []
        group_line_amt_states: list[str] = []
        group_has_keep_raw_subcent = False
        group_unallocated_shared_ids: set[str] = set()
        group_ledger_row_keys: set[tuple[str, str, int]] = set()
        qty_by_unit: dict[str, Decimal] = {}
        unit_order: list[str] = []

        # 货源地逐行收集
        master_origins: list[tuple[str, list[dict[str, Any]]]] = []
        decl_origins: list[tuple[str, list[dict[str, Any]]]] = []
        any_origin_diff = False
        any_origin_missing_master = False
        any_origin_missing_decl = False

        def _rec_alloc_decision(rec_obj: LedgerRecord) -> SharedAllocationDecision | None:
            if rec_obj.amount_scope != "shared" or not rec_obj.amount_shared_id:
                return None
            ak = shared_id_to_anchor.get(rec_obj.amount_shared_id)
            if ak is None:
                return None
            dec = alloc_decisions.get(ak)
            if dec is not None and dec.status == "allocated" and rec_obj.row in dec.shares_by_row:
                return dec
            return None

        # 先按开票行核对归属和可用总额。同一数量子项覆盖多项时只比较一次合计。
        row_lines = {}
        quantity_lines = {}
        for line in rgrp.lines:
            for ref in line.ledger_refs:
                quantity_lines.setdefault(ref.key(), []).append(line)
            for row_key in {ref.key()[:3] for ref in line.ledger_refs}:
                row_lines.setdefault(row_key, []).append(line)

        splits = {}
        held_rows = set()
        for row_key, lines in row_lines.items():
            rec = rec_by_key.get(row_key)
            if rec is None:
                continue
            pending = rgrp.pending_items.get(row_key)
            if not pending and rec_line_usage[row_key] == 1:
                continue
            allocation = _rec_alloc_decision(rec)
            scope = f"{rec.sheet} 第{rec.row}行"
            sources = [{"file": rec.source_name, "sheet": rec.sheet, "row": rec.row}]
            split = None
            if pending:
                reason = "以下报关项无法确认工厂或开票行归属：" + "、".join(pending)
            elif (
                rec_line_usage[row_key] != len(lines)
                or row_key in seen_unassigned_keys or row_key in conflicting_single_rows
                or rgrp.supplier.status != "matched" or rgrp.has_version_conflict
                or any(len({ref.key()[:3] for ref in line.ledger_refs}) != 1 for line in lines)
                or any(row_key + (q.item_index,) not in quantity_lines for q in rec.quantity_items)
            ):
                reason = "多条报关明细的工厂或金额范围无法确认"
            else:
                split = _split_items(rec, lines, allocation, shared_by_id, subcent_mode)
                reason = "对应多条报关明细，缺少可分摊的金额或同币种的有效报关总价"

            if split:
                splits[row_key] = split
                if rec.amount_scope == "compound_unallocated":
                    resolved_compound_ids.add(rec.amount_shared_id)
                business_notices.append(build_catalog_notice(
                    "shared_amount_allocated", title=f"{contract_str}开票金额已分项"[:20],
                    message=f"开票记录 {scope} 已按报关单各项总价比例分摊。" + ("分摊依据待核对。" if split.review else ""),
                    effect=f"{output_filename} 按 {len(lines)} 条报关明细生成，分摊明细见检查报告“说明”。",
                    action="请核对报关单各项总价、币种与工厂归属。" if split.review else _ALLOCATED_ACTION,
                    sources=sources, affected_files=[output_filename],
                    group_key=f"shared_amount_allocated:items:{rec.source_name}:{rec.sheet}:{rec.row}",
                    level_override="important" if split.review else "general",
                ))
            else:
                held_rows.add(row_key)
                if not pending and rec.amount_scope == "compound_unallocated":
                    continue  # 沿用登记复合数量时的缺项提示
                business_notices.append(build_catalog_notice(
                    "unmatched_line" if pending else "shared_or_compound_amount",
                    title=f"{contract_str}明细归属待核对"[:20] if pending else f"{contract_str}开票金额未拆分"[:20],
                    message=f"开票记录 {scope}，{reason}。",
                    effect=f"{output_filename} 只保留已确认明细，受影响的金额、单价、合计和大写留空。",
                    action="请核对各报关项所属工厂、总价和币种，在开票记录分行写明各项金额后重跑。",
                    sources=sources, affected_files=[output_filename],
                    group_key=f"item_pending:{rec.source_name}:{rec.sheet}:{rec.row}",
                ))

        for line_idx, rline in enumerate(rgrp.lines, start=1):
            d_item = rline.declaration_item
            rejected = set(rline.rejected_item_fields)
            conflicted = set(rline.conflicted_item_fields)

            def _decl_item_field(fname: str, *, optional_empty: bool = False) -> dict[str, Any]:
                raw_fv = getattr(d_item, fname)
                zh_labels = {
                    "product_name": "品名",
                    "specification": "规格型号",
                    "unit": "成交单位",
                    "quantity": "成交数量",
                    "origin": "境内货源地",
                }
                zh_name = zh_labels.get(fname, "字段")
                if fname in rejected:
                    return make_field_value(
                        None,
                        state="缺失",
                        source="原件抽取",
                        evidence=[],
                        notes=[f"已拒绝非报关单来源（如基础档占位词），{zh_name}已留空"],
                    )
                if fname in conflicted:
                    return make_field_value(
                        None,
                        state="冲突",
                        source="原件抽取",
                        evidence=raw_fv.get("evidence") or (),
                        notes=[f"多份报关单版本之间{zh_name}存在差异"],
                    )
                return dict(raw_fv)

            prod_fv = _decl_item_field("product_name")
            spec_fv = _decl_item_field("specification", optional_empty=True)
            unit_fv = _decl_item_field("unit")

            # 记录 ledger_rows 元数据
            ledger_rows_meta: list[dict[str, Any]] = []
            seen_lr_meta: set[tuple[str, str, int]] = set()
            contrib_records: list[LedgerRecord] = []
            ledger_qty_total = Decimal("0")
            ledger_qty_valid = True
            ledger_qty_evidences: list[dict[str, Any]] = []
            ledger_unit_conflicts: list[str] = []

            decl_unit_val = str(unit_fv.get("value") or "").strip()

            for lref in rline.ledger_refs:
                rk = (lref.source_name, lref.sheet, lref.row)
                ledger_row_to_files.setdefault(rk, []).append(output_filename)
                group_ledger_row_keys.add(rk)
                rec = rec_by_key.get(rk)
                if rec is None:
                    ledger_qty_valid = False
                    if rk not in seen_lr_meta:
                        seen_lr_meta.add(rk)
                        ledger_rows_meta.append(
                            {
                                "source_name": lref.source_name,
                                "sheet": lref.sheet,
                                "row": lref.row,
                                "amount_cell": None,
                                "qty_cell": None,
                            }
                        )
                    continue

                if rec not in contrib_records:
                    contrib_records.append(rec)
                if rec.amount_shared_id:
                    shared_id_to_files.setdefault(rec.amount_shared_id, []).append(output_filename)
                    akey_for_sid = shared_id_to_anchor.get(rec.amount_shared_id)
                    dec_for_sid = alloc_decisions.get(akey_for_sid) if akey_for_sid else None
                    if dec_for_sid is not None and dec_for_sid.status == "failed":
                        # R1-A2 ②：仅将未能分摊的共享金额加入组内未拆分集合
                        group_unallocated_shared_ids.add(rec.amount_shared_id)
                        assert akey_for_sid is not None
                        failed_anchor_to_files.setdefault(akey_for_sid, []).append(output_filename)
                        failed_anchor_contracts.setdefault(akey_for_sid, []).append(contract_str)
                    elif dec_for_sid is None:
                        group_unallocated_shared_ids.add(rec.amount_shared_id)
                elif rk in conflicting_single_rows:
                    s_anchor = _extract_single_anchor_cell(rec)
                    if s_anchor:
                        ckey = (rec.source_name, rec.sheet, s_anchor)
                        if ckey in alloc_decisions:
                            failed_anchor_to_files.setdefault(ckey, []).append(output_filename)
                            failed_anchor_contracts.setdefault(ckey, []).append(contract_str)

                amt_cell = None
                if rec.amount.get("evidence"):
                    loc = str(rec.amount["evidence"][0].get("location") or "")
                    amt_cell = loc.split("!", 1)[1] if "!" in loc else loc
                qty_cell = None
                if rec.quantity_raw.get("evidence"):
                    loc = str(rec.quantity_raw["evidence"][0].get("location") or "")
                    qty_cell = loc.split("!", 1)[1] if "!" in loc else loc

                if rk not in seen_lr_meta:
                    seen_lr_meta.add(rk)
                    ledger_rows_meta.append(
                        {
                            "source_name": rec.source_name,
                            "sheet": rec.sheet,
                            "row": rec.row,
                            "amount_cell": amt_cell,
                            "qty_cell": qty_cell,
                        }
                    )

                # 查找匹配的拆解数量子项
                q_item = next(
                    (qi for qi in rec.quantity_items if qi.item_index == lref.quantity_item_index),
                    rec.quantity_items[0] if rec.quantity_items else None,
                )
                if q_item is not None and q_item.quantity_decimal is not None:
                    ledger_qty_total += q_item.quantity_decimal
                    ledger_qty_evidences.extend(dict(e) for e in q_item.evidence)
                    if q_item.unit and decl_unit_val and q_item.unit.strip() != decl_unit_val:
                        ledger_unit_conflicts.append(f"开票单位“{q_item.unit}”与报关单位“{decl_unit_val}”不一致")
                else:
                    ledger_qty_valid = False

            note_tags: list[str] = []

            # C10 + Q6 数量一致性
            decl_qty_fv = _decl_item_field("quantity")
            decl_qty_dec = _parse_decimal(decl_qty_fv.get("value"))
            decl_qty_evs = [dict(e) for e in (decl_qty_fv.get("evidence") or ())]
            all_qty_evs = decl_qty_evs + ledger_qty_evidences

            compare_qty = decl_qty_dec
            qty_label = f"报关单第{rline.item_no}项成交数量"
            related = quantity_lines[rline.ledger_refs[0].key()] if len(rline.ledger_refs) == 1 else [rline]
            if len(related) > 1:
                amounts = [_parse_decimal(other.declaration_item.quantity.get("value")) for other in related]
                units = {other.declaration_item.unit.get("value") for other in related}
                qty_label = "报关单第" + "、".join(str(other.item_no) for other in related) + "项成交数量合计"
                if None not in amounts and len(units) == 1 and decl_unit_val:
                    compare_qty = sum(amounts, Decimal(0))
                else:
                    compare_qty = None
                    ledger_unit_conflicts.append("成交数量不全或单位不同，无法合计")

            if decl_qty_dec is None:
                qty_fv = make_field_value(
                    None,
                    state=decl_qty_fv.get("state") if decl_qty_fv.get("state") in {"缺失", "冲突"} else "缺失",
                    source="原件抽取",
                    evidence=all_qty_evs,
                )
                adopted_qty_dec: Decimal | None = None
            elif ledger_qty_valid and ledger_qty_total == compare_qty and not ledger_unit_conflicts:
                qty_fv = _make_checked_field(
                    _json_quantity_value(decl_qty_dec),
                    source="原件抽取",
                    evidence=all_qty_evs,
                    preferred_state=str(decl_qty_fv.get("state") or "通过"),
                )
                adopted_qty_dec = decl_qty_dec
            elif not ledger_qty_valid:
                # 开票数量公式缺缓存或未读取到时，采用报关成交数量并标待复核
                qty_fv = _make_checked_field(
                    _json_quantity_value(decl_qty_dec),
                    source="原件抽取",
                    evidence=all_qty_evs,
                    preferred_state="待复核",
                    notes=["开票记录数量缺失，已暂采用报关单成交数量并标待复核"],
                )
                adopted_qty_dec = decl_qty_dec
            else:
                # 数量或单位不一致（C10 + Q6）
                led_qty_str = _format_decimal_plain(ledger_qty_total)
                decl_qty_str = _format_decimal_plain(decl_qty_dec)
                prod_label = str(prod_fv.get("value") or f"第{line_idx}项")
                conflict_detail = (
                    f"开票记录数量 {led_qty_str} 与{qty_label}"
                    f" {_format_decimal_plain(compare_qty) + decl_unit_val if compare_qty is not None else '无法核对'} 不一致"
                )
                if ledger_unit_conflicts:
                    conflict_detail += f"（{'；'.join(ledger_unit_conflicts)}）"

                if qty_mismatch_mode == "leave_blank":
                    qty_fv = make_field_value(
                        None,
                        state="冲突",
                        source="原件抽取",
                        evidence=all_qty_evs,
                        notes=[conflict_detail + "；已按留空模式留空"],
                    )
                    adopted_qty_dec = None
                    note_tags.append("数量与报关单不一致已留空，见检查报告")
                    effect_txt = f"{output_filename} 第{line_idx}行（{prod_label}）数量与单价已留空。"
                else:
                    # 默认 Q6 已确认：use_declaration
                    qty_fv = make_field_value(
                        _json_quantity_value(decl_qty_dec),
                        state="待复核",
                        source="原件抽取",
                        evidence=all_qty_evs,
                        notes=[conflict_detail + f"；已采用报关单数量 {decl_qty_str}"],
                    )
                    adopted_qty_dec = decl_qty_dec
                    note_tags.append("数量与报关单不一致，见检查报告")
                    effect_txt = (
                        f"{output_filename} 第{line_idx}行（{prod_label}）已采用报关单成交数量 {decl_qty_str}{decl_unit_val}，"
                        "单价已据此重算并标为待核对。"
                    )

                mismatch_sources = []
                for ev in ledger_qty_evidences:
                    loc = str(ev.get("location") or "")
                    if "!" in loc:
                        sh, cell = loc.split("!", 1)
                        mismatch_sources.append({"file": ev["source_name"], "sheet": sh, "cell_range": cell})
                if len(related) > 1:
                    effect_txt = f"{output_filename} 按报关项分别列示，数量和单价请核对。"
                if rline is related[0]:
                    mismatch_sources.extend({"file": other.declaration_source_name, "page": other.page, "region": f"第{other.item_no}项 成交数量"} for other in related)
                    business_notices.append(
                        build_catalog_notice(
                            "quantity_mismatch",
                            title=f"{contract_str}第{line_idx}行数量不一致"[:20],
                            message=f"《{output_filename}》{prod_label}：{conflict_detail}。",
                            effect=effect_txt,
                            action="请核对开票记录与报关单成交数量并确认，必要时在生成文件调整后同步核对合计。",
                            sources=mismatch_sources,
                            affected_files=[output_filename],
                            group_key=f"qty_mismatch:{contract_str}:{short_name}:{line_idx}",
                        )
                    )

            if adopted_qty_dec is not None and decl_unit_val:
                if decl_unit_val not in qty_by_unit:
                    qty_by_unit[decl_unit_val] = Decimal("0")
                    unit_order.append(decl_unit_val)
                qty_by_unit[decl_unit_val] += adopted_qty_dec

            # C9 + U10 + C12 + Q1 金额处理

            def _rec_can_supply_amount(rec_obj: LedgerRecord) -> bool:
                rk_obj = (rec_obj.source_name, rec_obj.sheet, rec_obj.row)
                if rk_obj in held_rows:
                    return False
                if rk_obj in splits:
                    return True
                usage = rec_line_usage.get(rk_obj, 0)
                if (
                    rec_obj.amount_scope == "single"
                    and rec_obj.amount.get("value") is not None
                    and rk_obj not in conflicting_single_rows
                    and usage == 1
                ):
                    return True
                if _rec_alloc_decision(rec_obj) is not None and usage == 1 and len(rec_obj.quantity_items) <= 1:
                    return True
                return False

            can_compute_line_amount = bool(contrib_records) and all(
                _rec_can_supply_amount(rec) for rec in contrib_records
            )
            if can_compute_line_amount:
                line_amt_sum = Decimal("0")
                line_amt_evs: list[dict[str, Any]] = []
                line_amt_notes: list[str] = []
                line_is_keep_raw = False
                line_is_subcent_rounded = False
                line_has_allocated = False
                line_alloc_needs_review = False
                used_alloc_decisions: list[SharedAllocationDecision] = []
                all_parsed = True

                for rec in contrib_records:
                    alloc_dec = _rec_alloc_decision(rec)
                    split = splits.get((rec.source_name, rec.sheet, rec.row))
                    if split:
                        line_amt_sum += split.shares[rline.declaration_id, rline.item_no]
                        line_has_allocated = True
                        line_alloc_needs_review |= split.review
                        line_amt_evs.extend(split.evidence)
                        line_amt_notes.append(split.detail)
                        if not alloc_dec:
                            continue
                    if alloc_dec is not None:
                        if not split:
                            line_amt_sum += alloc_dec.shares_by_row[rec.row]
                        line_has_allocated = True
                        if alloc_dec.needs_review:
                            line_alloc_needs_review = True
                        for ev in alloc_dec.all_evidence:
                            ev_copy = dict(ev)
                            if ev_copy not in line_amt_evs:
                                line_amt_evs.append(ev_copy)
                        if all(d.anchor_key != alloc_dec.anchor_key for d in used_alloc_decisions):
                            used_alloc_decisions.append(alloc_dec)
                        allocated_anchor_to_files.setdefault(alloc_dec.anchor_key, []).append(output_filename)
                        allocated_anchor_used_rows.setdefault(alloc_dec.anchor_key, set()).add(rec.row)
                        allocated_anchor_contracts.setdefault(alloc_dec.anchor_key, []).append(contract_str)
                        continue

                    prec = analyze_amount_precision(
                        rec.amount_raw_lexeme if rec.amount_raw_lexeme is not None else rec.amount.get("value"),
                        effective_value=rec.amount.get("value"),
                        subcent_mode=subcent_mode,
                    )
                    if prec is None:
                        all_parsed = False
                        break
                    line_amt_sum += prec.adopted_decimal
                    for ev in (rec.amount.get("evidence") or ()):
                        ev_copy = dict(ev)
                        if ev_copy not in line_amt_evs:
                            line_amt_evs.append(ev_copy)
                    line_amt_notes.extend(rec.amount.get("notes") or ())

                    if prec.is_real_subcent:
                        loc_str = f"{plain_place(rec.sheet + '!' + rec.amount['evidence'][0]['location'].split('!', 1)[1])}" if rec.amount.get("evidence") and "!" in str(rec.amount["evidence"][0].get("location")) else f"{rec.sheet}第{rec.row}行"
                        src_cell = loc_str.split("!", 1)[1] if "!" in loc_str else None
                        src_item = (
                            {"file": rec.source_name, "sheet": rec.sheet, "cell_range": src_cell}
                            if src_cell
                            else {"file": rec.source_name, "sheet": rec.sheet, "row": rec.row}
                        )
                        if prec.keep_raw:
                            line_is_keep_raw = True
                            group_has_keep_raw_subcent = True
                            line_amt_notes.append(f"{loc_str} 原值 {prec.raw_text} 超过分位，按保留原值模式未舍入")
                            business_notices.append(
                                build_catalog_notice(
                                    "subcent_amount",
                                    title=f"{contract_str}金额超分位待确认"[:20],
                                    message=f"开票记录 {rec.source_name} {loc_str} 金额为 {prec.raw_text}，超过两位小数。",
                                    effect=f"{output_filename} 已保留原值 {prec.adopted_text}，未生成确定人民币大写。",
                                    action="请在生成文件确认精确到分的金额与大写后再发出。",
                                    sources=[src_item],
                                    affected_files=[output_filename],
                                    group_key=f"subcent_amount:raw:{rec.source_name}:{rec.sheet}:{rec.row}",
                                    level_override="important",
                                )
                            )
                        else:
                            line_is_subcent_rounded = True
                            line_amt_notes.append(f"{loc_str} 原值 {prec.raw_text}，已四舍五入采用 {prec.adopted_text}")
                            business_notices.append(
                                build_catalog_notice(
                                    "subcent_amount",
                                    title=f"{contract_str}金额已舍入到分"[:20],
                                    message=f"开票记录 {rec.source_name} {loc_str} 原值为 {prec.raw_text}，超分位已按四舍五入采用 {prec.adopted_text}。",
                                    effect=f"{output_filename} 已按 {prec.adopted_text} 生成明细金额、合计与大写。",
                                    action="请核对原值与采用值；如需不同尾数精度，可在生成文件后微调。",
                                    sources=[src_item],
                                    affected_files=[output_filename],
                                    group_key=f"subcent_amount:round:{rec.source_name}:{rec.sheet}:{rec.row}",
                                )
                            )

                if all_parsed:
                    amt_text = _format_decimal_plain(line_amt_sum) if line_is_keep_raw else f"{line_amt_sum.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP):.2f}"
                    amt_pref_state = (
                        "待复核"
                        if (line_is_keep_raw or line_is_subcent_rounded or line_alloc_needs_review)
                        else "通过"
                    )
                    if line_has_allocated:
                        final_amt_notes: list[str] = [ALLOCATED_AMOUNT_NOTE]
                        for dec_item in used_alloc_decisions:
                            detail_note = _format_allocation_detail_note(dec_item)
                            if detail_note not in final_amt_notes:
                                final_amt_notes.append(detail_note)
                        for extra_note in line_amt_notes:
                            if extra_note not in final_amt_notes:
                                final_amt_notes.append(extra_note)
                        if ALLOCATED_LINE_NOTE_TAG not in note_tags:
                            note_tags.append(ALLOCATED_LINE_NOTE_TAG)
                        amt_source = "程序计算"
                    else:
                        final_amt_notes = line_amt_notes
                        amt_source = "原件抽取"

                    amount_fv = _make_checked_field(
                        amt_text,
                        source=amt_source,
                        evidence=line_amt_evs,
                        preferred_state=amt_pref_state,
                        notes=final_amt_notes,
                    )
                    group_line_decimals.append(line_amt_sum)
                    group_line_amt_states.append(amount_fv["state"])

                    if adopted_qty_dec is not None and adopted_qty_dec > 0:
                        up_text = format_unit_price(line_amt_sum, adopted_qty_dec)
                        up_state = (
                            "通过"
                            if (amount_fv["state"] == "通过" and qty_fv["state"] == "通过")
                            else "待复核"
                        )
                        unit_price_fv = make_field_value(up_text, state=up_state, source="程序计算", evidence=[])
                    else:
                        unit_price_fv = make_field_value(None, state="缺失", source="程序计算", evidence=[])
                else:
                    blank_evs = _collect_blank_amount_evidence(contrib_records, shared_by_id)
                    amount_fv = make_field_value(None, state="缺失", source="原件抽取", evidence=blank_evs)
                    unit_price_fv = make_field_value(None, state="缺失", source="程序计算", evidence=[])
                    group_line_decimals.append(None)
                    group_line_amt_states.append("缺失")
            else:
                # 无法分摊的共享金额 / 一行对应多条报关明细 / 复合数量未拆分 / 缺缓存公式：留空并加标记
                amt_notes: list[str] = []
                for rec in contrib_records:
                    rk_obj = (rec.source_name, rec.sheet, rec.row)
                    if rk_obj in held_rows:
                        note_tags.append("明细金额待核对，见检查报告")
                    elif rk_obj in conflicting_single_rows:
                        tag = "金额待补（与共享金额范围冲突）"
                        if tag not in note_tags:
                            note_tags.append(tag)
                        amt_notes.append(tag)
                    elif rec.amount_shared_id and rec.amount_shared_id in shared_by_id:
                        sg = shared_by_id[rec.amount_shared_id]
                        if rec.amount_scope == "compound_unallocated":
                            tag = f"金额待补（复合数量共享总额 {sg.raw_value_text}）"
                        else:
                            tag = f"金额待补（共享总额 {sg.raw_value_text}）"
                        if tag not in note_tags:
                            note_tags.append(tag)
                        amt_notes.append(tag)
                    elif rec.amount.get("notes"):
                        amt_notes.extend(rec.amount["notes"])
                blank_evs = _collect_blank_amount_evidence(contrib_records, shared_by_id)
                amount_fv = make_field_value(None, state="缺失", source="原件抽取", evidence=blank_evs, notes=amt_notes)
                unit_price_fv = make_field_value(None, state="缺失", source="程序计算", evidence=[])
                group_line_decimals.append(None)
                group_line_amt_states.append("缺失")

            # 货源地逐行收集与比对
            m_orig_fv = dict(rline.master_origin)
            d_orig_fv = _decl_item_field("origin")
            m_orig_val = m_orig_fv.get("value")
            d_orig_val = d_orig_fv.get("value")
            prod_label = str(prod_fv.get("value") or f"第{line_idx}项")

            if m_orig_val is None or not str(m_orig_val).strip():
                any_origin_missing_master = True
                d_txt = str(d_orig_val or "空")
                business_notices.append(
                    build_catalog_notice(
                        "missing_master_origin",
                        title=f"{short_name}缺货源地"[:20],
                        message=f"《工厂开票信息表》未维护“{short_name}（{prod_label}）”的独立货源地，报关单第{rline.item_no}项境内货源地为“{d_txt}”。",
                        effect=f"{output_filename} 无法核对货源地是否一致，已列出报关单原文。",
                        action="请在《工厂开票信息表》补全该产品的货源地；未列名的产品可填写该厂默认货源地，再重新导入运行。",
                        sources=[{"file": rline.declaration_source_name, "page": rline.page, "region": f"第{rline.item_no}项 境内货源地"}],
                        affected_files=[output_filename],
                        group_key=f"missing_origin:{short_name}:{prod_label}",
                    )
                )
            else:
                master_origins.append((str(m_orig_val).strip(), list(m_orig_fv.get("evidence") or ())))

            if d_orig_val is None or not str(d_orig_val).strip():
                any_origin_missing_decl = True
            else:
                decl_origins.append((str(d_orig_val).strip(), list(d_orig_fv.get("evidence") or ())))

            orig_cmp = compare_origins(m_orig_val, d_orig_val)
            if orig_cmp is False:
                any_origin_diff = True
                m_str = str(m_orig_val).strip()
                d_str = str(d_orig_val).strip()
                origin_srcs = []
                for ev in m_orig_fv.get("evidence") or ():
                    loc = str(ev.get("location") or "")
                    if "!" in loc:
                        sh, cell = loc.split("!", 1)
                        origin_srcs.append({"file": ev["source_name"], "sheet": sh, "cell_range": cell})
                origin_srcs.append({"file": rline.declaration_source_name, "page": rline.page, "region": f"第{rline.item_no}项 境内货源地"})
                business_notices.append(
                    build_catalog_notice(
                        "origin_diff",
                        title=f"{contract_str}货源地不一致"[:20],
                        message=f"{contract_str}（{short_name} {prod_label}）基础档货源地为“{m_str}”，报关单第{rline.item_no}项境内货源地为“{d_str}”。",
                        effect="合同不直接展示货源地，检查报告已并列双方原文，未自动修改基础档。",
                        action="请核对两边是否一致；如基础档需要修改，请改后重新导入。",
                        sources=origin_srcs,
                        affected_files=[output_filename],
                        group_key=f"origin_diff:{contract_str}:{short_name}:{line_idx}",
                    )
                )

            line_entry: dict[str, Any] = {
                "line_index": line_idx,
                "product_name": prod_fv,
                "specification": spec_fv,
                "unit": unit_fv,
                "quantity": qty_fv,
                "unit_price": unit_price_fv,
                "amount": amount_fv,
                "declaration_ref": {
                    "source_name": rline.declaration_source_name,
                    "page": rline.page,
                    "item_no": rline.item_no,
                    "region": rline.region or f"第{rline.item_no}项",
                },
                "ledger_rows": ledger_rows_meta,
            }
            if note_tags:
                line_entry["note_tags"] = note_tags
            lines_out.append(line_entry)

        # 4. 组装 totals（按单位数量汇总 + 金额合计与大写 + nature 判定）
        if unit_order:
            qty_summary_list = [
                {"unit": u, "quantity": _json_quantity_value(qty_by_unit[u])}
                for u in unit_order
            ]
        else:
            first_unit = next(
                (str(l["unit"].get("value") or "").strip() for l in lines_out if l["unit"].get("value")),
                "数量",
            )
            qty_summary_list = [{"unit": first_unit, "quantity": ""}]

        all_lines_have_amount = bool(group_line_decimals) and all(d is not None for d in group_line_decimals)
        if all_lines_have_amount and not group_has_keep_raw_subcent:
            total_dec = sum((d for d in group_line_decimals if d is not None), Decimal("0")).quantize(
                Decimal("0.01"), rounding=ROUND_HALF_UP
            )
            total_str = f"{total_dec:.2f}"
            cap_str = money_to_chinese_upper(total_dec)
            tot_state = "通过" if all(s == "通过" for s in group_line_amt_states) else "待复核"
            totals_out: dict[str, Any] = {
                "quantity_by_unit": qty_summary_list,
                "amount_total": make_field_value(total_str, state=tot_state, source="程序计算", evidence=[]),
                "amount_capital": make_field_value(cap_str, state=tot_state, source="程序计算", evidence=[]),
                "nature": "完整",
                "shared_group_amount": None,
            }
        elif all_lines_have_amount and group_has_keep_raw_subcent:
            raw_sum = sum((d for d in group_line_decimals if d is not None), Decimal("0"))
            totals_out = {
                "quantity_by_unit": qty_summary_list,
                "amount_total": make_field_value(_format_decimal_plain(raw_sum), state="待复核", source="程序计算", evidence=[]),
                "amount_capital": make_field_value(None, state="缺失", source="程序计算", evidence=[]),
                "nature": "只有已知小计",
                "shared_group_amount": None,
            }
        else:
            # 缺分项金额：检查是否唯一完整覆盖某个未能分摊的共享/复合总额（C9；R2 细节 1：第 1/2 步不可信时不显示组级总额）
            only_sg: SharedAmountGroup | None = None
            if len(group_unallocated_shared_ids) == 1 and not any(d is not None for d in group_line_decimals):
                cand_sid = next(iter(group_unallocated_shared_ids))
                sg = shared_by_id.get(cand_sid)
                cand_akey = shared_id_to_anchor.get(cand_sid)
                cand_dec = alloc_decisions.get(cand_akey) if cand_akey else None
                scope_trustworthy = True if cand_dec is None else cand_dec.scope_trustworthy
                if (
                    sg is not None
                    and scope_trustworthy
                    and sg.is_fully_selected
                    and cand_sid not in unassigned_shared_ids
                    and shared_id_group_indices.get(cand_sid) == {g_idx}
                ):
                    sg_rows = {(sg.source_name, sg.sheet, r) for r in sg.scope_rows}
                    if sg_rows and sg_rows.issubset(group_ledger_row_keys):
                        only_sg = sg

            if only_sg is not None and only_sg.raw_value_text is not None:
                sg_prec = analyze_amount_precision(only_sg.raw_value_text, subcent_mode=subcent_mode)
                sg_amt_str = sg_prec.adopted_text if sg_prec else str(only_sg.raw_value_text)
                if sg_prec and sg_prec.is_real_subcent and not sg_prec.keep_raw:
                    business_notices.append(
                        build_catalog_notice(
                            "subcent_amount",
                            title=f"{contract_str}总额已舍入到分"[:20],
                            message=f"开票记录 {only_sg.source_name}{plain_place(only_sg.sheet + '!' + only_sg.anchor_cell)} 总额原值为 {sg_prec.raw_text}，已按四舍五入采用 {sg_amt_str}。",
                            effect=f"{output_filename} 组级共享总额已记为 {sg_amt_str}。",
                            action="请核对原值与采用值。",
                            sources=[{"file": only_sg.source_name, "sheet": only_sg.sheet, "cell_range": only_sg.anchor_cell}],
                            affected_files=[output_filename],
                            group_key=f"subcent_amount:round:{only_sg.source_name}:{only_sg.sheet}:{only_sg.anchor_cell}",
                        )
                    )
                totals_out = {
                    "quantity_by_unit": qty_summary_list,
                    "amount_total": make_field_value(None, state="缺失", source="程序计算", evidence=[]),
                    "amount_capital": make_field_value(None, state="缺失", source="程序计算", evidence=[]),
                    "nature": "只有组级总额",
                    "shared_group_amount": {
                        "amount": sg_amt_str,
                        "scope_description": f"开票记录 {only_sg.sheet} {only_sg.scope_range} 共享总额，未提供分项依据",
                        "evidence": [dict(e) for e in only_sg.evidence],
                    },
                }
                existing_ledger_gks = {str(n.get("group_key") or "") for n in ledger_result.notices}
                is_compound = (
                    only_sg.shared_id in compound_shared_ids
                    or f"compound_unallocated:{only_sg.shared_id}" in existing_ledger_gks
                )
                if not is_compound and only_sg.shared_id not in shared_id_to_anchor:
                    business_notices.append(
                        build_catalog_notice(
                            "shared_or_compound_amount",
                            title=f"{contract_str}共享金额未拆分"[:20],
                            message=f"开票记录{plain_place(only_sg.sheet + '!' + only_sg.scope_range)} 为组级共享总额 {sg_amt_str}，未给出各商品分项金额。",
                            effect=f"{output_filename} 各明细行单价与金额已留空，合计与大写留空，未擅自分摊。",
                            action="请在开票记录分行填写开票金额后重跑；" + _HANDFILL_ACTION,
                            sources=[{"file": only_sg.source_name, "sheet": only_sg.sheet, "cell_range": only_sg.scope_range}],
                            affected_files=[output_filename],
                            group_key=f"shared_amount:{only_sg.shared_id}",
                        )
                    )
            else:
                totals_out = {
                    "quantity_by_unit": qty_summary_list,
                    "amount_total": make_field_value(None, state="缺失", source="程序计算", evidence=[]),
                    "amount_capital": make_field_value(None, state="缺失", source="程序计算", evidence=[]),
                    "nature": "只有已知小计",
                    "shared_group_amount": None,
                }
                existing_ledger_gks = {str(n.get("group_key") or "") for n in ledger_result.notices}
                uncovered_shared_ids = [
                    sid
                    for sid in sorted(group_unallocated_shared_ids)
                    if sid not in shared_id_to_anchor
                    and sid not in compound_shared_ids
                    and f"partial_shared_amount:{sid}" not in existing_ledger_gks
                    and f"compound_unallocated:{sid}" not in existing_ledger_gks
                ]
                if uncovered_shared_ids:
                    business_notices.append(
                        build_catalog_notice(
                            "shared_or_compound_amount",
                            title=f"{contract_str}部分金额未拆分"[:20],
                            message=f"{output_filename} 含共享或复合数量总额且无法安全归集分项金额。",
                            effect="受影响明细行金额与单价已留空，合计与大写留空。",
                            action="请在开票记录分行填写开票金额后重跑；" + _HANDFILL_ACTION,
                            sources=[],
                            affected_files=[output_filename],
                            group_key=f"shared_amount:{contract_str}:{short_name}",
                        )
                    )

        # 5. 组装组级 origin_check
        unique_m_vals = list(dict.fromkeys(v for v, _ in master_origins))
        unique_m_evs = [dict(ev) for _, evs in master_origins for ev in evs]
        unique_d_vals = list(dict.fromkeys(v for v, _ in decl_origins))
        unique_d_evs = [dict(ev) for _, evs in decl_origins for ev in evs]

        m_origin_fv = (
            _make_checked_field("；".join(unique_m_vals), source="基础档", evidence=unique_m_evs)
            if unique_m_vals
            else make_field_value(None, state="缺失", source="基础档", evidence=[])
        )
        d_origin_fv = (
            _make_checked_field("；".join(unique_d_vals), source="原件抽取", evidence=unique_d_evs)
            if unique_d_vals
            else make_field_value(None, state="缺失", source="原件抽取", evidence=[])
        )
        if any_origin_diff:
            same_flag: bool | None = False
        elif any_origin_missing_master or any_origin_missing_decl or not unique_m_vals or not unique_d_vals:
            same_flag = None
        else:
            same_flag = True

        generated_group_meta.append((output_filename, contract_str, rgrp.supplier))
        groups_out.append(
            {
                "group_id": gid,
                "output_filename": output_filename,
                "contract_no": dict(rgrp.contract_no),
                "supplier": supplier_out,
                "buyer": buyer_out,
                "signing_place": signing_place_fv,
                "signing_date": signing_date_fv,
                "delivery_date": delivery_date_fv,
                "declaration_date": decl_date_obj,
                "lines": lines_out,
                "totals": totals_out,
                "origin_check": {
                    "master_origin": m_origin_fv,
                    "declaration_origin": d_origin_fv,
                    "same": same_flag,
                },
            }
        )

    # 5.5 U10 共享金额统一提示收口（每个共享金额按锚格最多发一条分摊一般提示或一条失败重要提示）
    for akey, dec in alloc_decisions.items():
        src_name, sh_name, anch_cell = akey
        if dec.status == "allocated":
            files = list(dict.fromkeys(allocated_anchor_to_files.get(akey, ())))
            used_rows = sorted(allocated_anchor_used_rows.get(akey, ()))
            # 所有选中行都没生成合同时不发分摊一般提示
            if not files or not used_rows:
                continue
            c_label = (allocated_anchor_contracts.get(akey) or [sh_name])[0]
            business_notices.append(
                build_catalog_notice(
                    "shared_amount_allocated",
                    title=f"{c_label}共享金额已分摊"[:20],
                    message=_build_allocated_notice_message(dec, used_rows),
                    effect=(
                        f"{'、'.join(files)} 已按报关金额比例分摊并写入明细金额和单价，"
                        "各行报关金额与份额明细见检查报告“说明”。"
                    ),
                    action=_ALLOCATED_ACTION,
                    sources=[{"file": src_name, "sheet": sh_name, "cell_range": dec.scope_range}],
                    affected_files=files,
                    group_key=f"shared_amount_allocated:{src_name}:{sh_name}:{anch_cell}",
                )
            )
            if dec.total_rounded and dec.total_precision is not None:
                business_notices.append(
                    build_catalog_notice(
                        "subcent_amount",
                        title=f"{c_label}总额已舍入到分"[:20],
                        message=(
                            f"开票记录 {src_name}{plain_place(sh_name + '!' + anch_cell)} 共享总额原值为 "
                            f"{dec.total_precision.raw_text}，超分位已按四舍五入采用 {dec.total_text} 后再分摊。"
                        ),
                        effect=f"{'、'.join(files)} 已按 {dec.total_text} 分摊并标为待核对。",
                        action="请核对原值与采用值；如需不同尾数精度，可在生成文件后微调。",
                        sources=[{"file": src_name, "sheet": sh_name, "cell_range": anch_cell}],
                        affected_files=files,
                        group_key=f"subcent_amount:round:{src_name}:{sh_name}:{anch_cell}",
                    )
                )
        else:
            files = list(dict.fromkeys(failed_anchor_to_files.get(akey, ())))
            if not files:
                continue
            c_label = (failed_anchor_contracts.get(akey) or [sh_name])[0]
            amt_hint = f"（总额 {dec.primary_sg.raw_value_text}）" if dec.primary_sg.raw_value_text else ""
            business_notices.append(
                build_catalog_notice(
                    "shared_or_compound_amount",
                    title=f"{c_label}共享金额未分摊"[:20],
                    message=(
                        f"开票记录{plain_place(sh_name + '!' + dec.scope_range)}{amt_hint}未能按报关金额比例分摊："
                        f"{dec.fail_reason_detail}。"
                    ),
                    effect=f"{'、'.join(files)} 受影响明细行金额与单价已留空，合计与大写留空。",
                    action=_build_failed_shared_action(dec.fail_reason_code),
                    sources=[{"file": src_name, "sheet": sh_name, "cell_range": dec.scope_range}],
                    affected_files=files,
                    group_key=f"shared_amount:{src_name}:{sh_name}:{anch_cell}",
                )
            )

    # 5.6 3.5.4：按 unassigned 建立“未生成行 → 受影响文件”表（P2 规则 ①②）
    factory_index = (
        parse_master_workbooks(batch_facts.factory_masters, kind="factory_master")
        if (batch_facts is not None and batch_facts.factory_masters)
        else None
    )
    unassigned_row_to_files: dict[tuple[str, str, int], list[str]] = {}

    def _register_unassigned_row(
        src_name: str,
        sh_name: str,
        r_no: int,
        c_no: str | None,
        fac_name: str | None,
        *,
        factory_uncertain: bool,
    ) -> None:
        norm_c = _norm_identity(c_no)
        if not norm_c:
            return
        rk_u = (src_name, sh_name, r_no)
        fac_text = str(fac_name or "").strip()
        for out_fname, grp_contract, grp_supplier in generated_group_meta:
            if _norm_identity(grp_contract) != norm_c:
                continue
            if factory_uncertain:
                # 规则 ②：工厂不能确定的行，挂同一合同号的每份已生成文件
                unassigned_row_to_files.setdefault(rk_u, []).append(out_fname)
            elif fac_text and is_same_factory_for_supplier(fac_text, grp_supplier, factory_index):
                # 规则 ①：合同号和工厂都与某份已生成文件相同，挂该文件
                unassigned_row_to_files.setdefault(rk_u, []).append(out_fname)

    for lu in ledger_result.unassigned:
        _register_unassigned_row(
            lu.source_name,
            lu.sheet,
            lu.row,
            lu.contract_no,
            lu.factory,
            factory_uncertain=False,
        )
    for ru in relate_result.unassigned:
        _register_unassigned_row(
            ru.source_name,
            ru.sheet,
            ru.row,
            ru.contract_no,
            ru.factory,
            factory_uncertain=bool(getattr(ru, "factory_uncertain", False)),
        )

    # 6. 合并来自 S3、S4、S5、S6 的全部提示，并为 S3/S4/S5 提示补全 affected_files
    notices_out: list[dict[str, Any]] = []

    for n in ledger_result.notices:
        gk = str(n.get("group_key") or "")
        extra_files: list[str] = []
        if gk.startswith("compound_unallocated:") and gk.split(":", 1)[1] in resolved_compound_ids:
            continue
        if gk.startswith("compound_unallocated:") or gk.startswith("partial_shared_amount:"):
            sid = gk.split(":", 1)[1]
            extra_files.extend(shared_id_to_files.get(sid, ()))
        for src in n.get("sources") or ():
            if isinstance(src, Mapping):
                for rk_src in _extract_notice_source_rows(src):
                    extra_files.extend(ledger_row_to_files.get(rk_src, ()))
                    extra_files.extend(unassigned_row_to_files.get(rk_src, ()))
        # S3 零 Y 提示直接对齐目录 no_selected_y
        if gk == "no_uppercase_y_selected":
            copied = dict(n)
            copied["group_key"] = "no_selected_y"
            notices_out.append(_normalize_forwarded_notice(copied, extra_files=extra_files))
        else:
            notices_out.append(_normalize_forwarded_notice(n, extra_files=extra_files))

    for n in declaration_result.notices:
        extra_files = []
        for src in n.get("sources") or ():
            if isinstance(src, Mapping):
                fname = str(src.get("file") or "")
                extra_files.extend(decl_source_to_files.get(fname, ()))
        notices_out.append(_normalize_forwarded_notice(n, extra_files=extra_files))

    for n in relate_result.notices:
        gk = str(n.get("group_key") or "")
        extra_files = []
        if gk.startswith("dup_decl_conflict:") or gk.startswith("dup_decl_same:"):
            cno = gk.split(":", 1)[1]
            extra_files.extend(contract_to_files.get(cno, ()))
        elif gk.startswith("dup_decl_sha:"):
            for src in n.get("sources") or ():
                if isinstance(src, Mapping):
                    extra_files.extend(decl_source_to_files.get(str(src.get("file") or ""), ()))
        for src in n.get("sources") or ():
            if isinstance(src, Mapping):
                for rk_src in _extract_notice_source_rows(src):
                    extra_files.extend(ledger_row_to_files.get(rk_src, ()))
                    extra_files.extend(unassigned_row_to_files.get(rk_src, ()))
        notices_out.append(_normalize_forwarded_notice(n, extra_files=extra_files))

    notices_out.extend(business_notices)

    # 7. 批级阻断判定（仅无任何 Y 或没有任何一组可用输出时阻断）
    selected_count = len(ledger_result.selected_rows) or len(ledger_result.records)
    if ledger_result.blocked:
        blocked = True
        block_reason = sanitize_business_text(
            ledger_result.block_reason or "本批开票记录未选中任何大写 Y 待处理行"
        )
        if not any(n.get("group_key") == "no_selected_y" for n in notices_out):
            notices_out.insert(
                0,
                build_catalog_notice(
                    "no_selected_y",
                    title="本批未选中任何Y行",
                    message="在本次放入的开票记录中，待处理栏未发现去掉首尾空白后为大写 Y 的记录。",
                    effect="本次未生成合同与送货单，已有正式输出保持不变，已生成制作检查报告。",
                    action="请在开票记录表的待处理栏将需要处理的行标为大写 Y 后重新运行。",
                    group_key="no_selected_y",
                ),
            )
    elif not groups_out:
        blocked = True
        reasons = list(dict.fromkeys(u.get("reason") or "" for u in unassigned_out if u.get("reason")))
        summary_reason = "；".join(reasons[:3]) if reasons else "所选开票记录均缺少匹配报关单或未能形成可用合同"
        block_reason = sanitize_business_text(summary_reason)
        if not any(n.get("group_key") == "no_usable_groups" for n in notices_out):
            notices_out.append(
                build_catalog_notice(
                    "no_usable_groups",
                    title="本批没有可生成合同",
                    message=f"本次虽选中 {selected_count} 行，但均未能形成可生成合同：{summary_reason}。",
                    effect="本次未生成合同与送货单，已有正式输出保持不变，已保留制作检查报告。",
                    action="请打开《制作检查报告.xlsx》查看各合同具体原因并补齐对应材料后重新运行。",
                    group_key="no_usable_groups",
                )
            )
    else:
        blocked = False
        block_reason = None

    s6_seconds = round(time.monotonic() - started, 3)
    stage_seconds: dict[str, float] = {}
    for k, v in (ledger_result.stage_seconds or {}).items():
        stage_seconds[str(k)] = round(float(v), 3)
    stage_seconds["S4"] = round(float(declaration_result.elapsed_seconds), 3)
    stage_seconds["S5"] = round(float(relate_result.elapsed_seconds), 3)
    stage_seconds["S6"] = s6_seconds

    provider_calls: dict[str, int] = {}
    for k, v in (ledger_result.provider_calls or {}).items():
        provider_calls[str(k)] = int(v)
    provider_calls["S4"] = int(declaration_result.provider_calls)
    provider_calls["S5"] = int(relate_result.provider_calls)

    candidate: dict[str, Any] = {
        "schema_version": CANDIDATE_SCHEMA_VERSION,
        "blocked": blocked,
        "block_reason": block_reason,
        "batch": {
            "inputs": _collect_batch_inputs(batch_facts, ledger_result, declaration_result),
            "selected_row_count": selected_count,
            "selected_row_locations": [s.to_candidate_dict() for s in ledger_result.selected_rows],
            "non_uppercase_y_markers": [m.to_candidate_dict() for m in ledger_result.non_uppercase_y_markers],
            "stage_seconds": stage_seconds,
            "provider_calls": provider_calls,
        },
        "groups": groups_out,
        "unassigned": unassigned_out,
        "notices": notices_out,
    }
    assert_valid_candidate(candidate)
    return candidate


__all__ = [
    "ALLOCATED_AMOUNT_NOTE",
    "ALLOCATED_DETAIL_NOTE_PREFIX",
    "ALLOCATED_LINE_NOTE_TAG",
    "AmountPrecisionResult",
    "allocate_shared_amount",
    "analyze_amount_precision",
    "compare_origins",
    "compute_contract_dates",
    "format_unit_price",
    "normalize_iso_date",
    "run_business_stage",
]
