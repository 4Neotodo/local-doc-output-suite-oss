"""候选数据结构与校验（依据开发方案第 4 节）。

candidate.json 是 S2–S6 产出的唯一中间合同，S7 渲染与检查报告只读候选数据，
不再回读原件或执行任何匹配逻辑。
"""
from __future__ import annotations

import json
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Mapping

import jsonschema

CANDIDATE_SCHEMA_VERSION = "factory-contract-candidate:v2"
SCHEMA_PATH = Path(__file__).with_name("candidate.schema.json")

FIELD_STATES = frozenset({"通过", "待复核", "缺失", "冲突"})
FIELD_SOURCES = frozenset({"原件抽取", "程序计算", "基础档"})
READBACK_STATES = frozenset({"已核对", "看图识别", "不符"})
TOTAL_NATURES = frozenset({"完整", "只有已知小计", "只有组级总额"})

_KEY_GROUP_FIELDS = (
    "contract_no",
    "signing_date",
    "delivery_date",
    "declaration_date",
)
_KEY_PARTY_FIELDS = ("name", "address")
_KEY_LINE_FIELDS = (
    "product_name",
    "specification",
    "unit",
    "quantity",
    "unit_price",
    "amount",
)


class CandidateValidationError(ValueError):
    """候选数据不满足 schema 或字段状态不变量。"""

    def __init__(self, errors: list[str]) -> None:
        self.errors = errors
        super().__init__("; ".join(errors[:5]))


@dataclass(frozen=True, slots=True)
class CandidateFieldRef:
    """便于遍历校验单字段位置的轻量视图。"""

    path: str
    payload: Mapping[str, Any]
    key_field: bool


def load_candidate_schema() -> dict[str, Any]:
    return json.loads(SCHEMA_PATH.read_text(encoding="utf-8"))


def _is_empty_value(value: object) -> bool:
    if value is None:
        return True
    if isinstance(value, str) and value.strip() == "":
        return True
    return False


_CELL_PLACE = re.compile(r"^(.+)!([A-Z]{1,3})(\d+)(?::([A-Z]{1,3})(\d+))?$")


def plain_place(place: str) -> str:
    """把 ``表名!F4`` 写成“‘表名’表第 4 行 F 列”；其他写法原样返回。"""
    m = _CELL_PLACE.match(place)
    if not m:
        return place
    sheet, c1, r1, c2, r2 = m.groups()
    rows = r1 if r2 in (None, r1) else f"{r1}～{r2}"
    cols = c1 if c2 in (None, c1) else f"{c1}～{c2}"
    return f"‘{sheet}’表第 {rows} 行 {cols} 列"


def make_evidence(
    source_name: str,
    location: str,
    original_text: str,
    readback: str = "已核对",
) -> dict[str, str]:
    """构造单条标准证据对象。"""
    if readback not in READBACK_STATES:
        raise ValueError(f"unsupported readback state: {readback!r}")
    return {
        "source_name": str(source_name),
        "location": str(location),
        "original_text": str(original_text),
        "readback": readback,
    }


def make_field_value(
    value: Any,
    *,
    state: str,
    source: str,
    evidence: list[dict[str, str]] | tuple[dict[str, str], ...] = (),
    optional_empty: bool = False,
    notes: list[str] | tuple[str, ...] = (),
) -> dict[str, Any]:
    """构造标准字段值对象。"""
    if state not in FIELD_STATES:
        raise ValueError(f"unsupported field state: {state!r}")
    if source not in FIELD_SOURCES:
        raise ValueError(f"unsupported field source: {source!r}")
    payload: dict[str, Any] = {
        "value": value,
        "state": state,
        "source": source,
        "evidence": [dict(item) for item in evidence],
    }
    if optional_empty:
        payload["optional_empty"] = True
    if notes:
        payload["notes"] = [str(item) for item in notes]
    return payload


def iter_group_fields(group: Mapping[str, Any], prefix: str) -> list[CandidateFieldRef]:
    """收集单个组内所有 FieldValue 及其是否为关键字段的标记。"""
    refs: list[CandidateFieldRef] = []
    for name in _KEY_GROUP_FIELDS:
        if name in group and isinstance(group[name], Mapping):
            refs.append(CandidateFieldRef(f"{prefix}.{name}", group[name], True))
    if isinstance(group.get("signing_place"), Mapping):
        refs.append(CandidateFieldRef(f"{prefix}.signing_place", group["signing_place"], False))
    for party in ("supplier", "buyer"):
        party_obj = group.get(party)
        if isinstance(party_obj, Mapping):
            for fname in _KEY_PARTY_FIELDS:
                if isinstance(party_obj.get(fname), Mapping):
                    refs.append(CandidateFieldRef(f"{prefix}.{party}.{fname}", party_obj[fname], True))
    for idx, line in enumerate(group.get("lines", ())):
        if not isinstance(line, Mapping):
            continue
        for fname in _KEY_LINE_FIELDS:
            if isinstance(line.get(fname), Mapping):
                refs.append(CandidateFieldRef(f"{prefix}.lines[{idx}].{fname}", line[fname], True))
    totals = group.get("totals")
    if isinstance(totals, Mapping):
        for fname in ("amount_total", "amount_capital"):
            if isinstance(totals.get(fname), Mapping):
                refs.append(CandidateFieldRef(f"{prefix}.totals.{fname}", totals[fname], True))
    origin = group.get("origin_check")
    if isinstance(origin, Mapping):
        for fname in ("master_origin", "declaration_origin"):
            if isinstance(origin.get(fname), Mapping):
                refs.append(CandidateFieldRef(f"{prefix}.origin_check.{fname}", origin[fname], False))
    return refs


def _validate_field_invariants(ref: CandidateFieldRef, errors: list[str]) -> None:
    payload = ref.payload
    value = payload.get("value")
    state = payload.get("state")
    source = payload.get("source")
    evidence = payload.get("evidence", [])
    readbacks = [item.get("readback") for item in evidence if isinstance(item, Mapping)]

    if _is_empty_value(value):
        if state not in {"缺失", "冲突"}:
            errors.append(f"{ref.path}: value 为空时 state 只能是“缺失”或“冲突”，实际为 {state!r}")
        return

    if state == "通过":
        if any(rb != "已核对" for rb in readbacks):
            errors.append(f"{ref.path}: state 为“通过”要求全部证据均为“已核对”，实际 readback={readbacks}")
        if source in {"原件抽取", "基础档"} and not evidence:
            errors.append(f"{ref.path}: 来源为 {source!r} 且 state 为“通过”时必须至少有一条证据")

    if any(rb == "不符" for rb in readbacks) and state == "通过":
        errors.append(f"{ref.path}: 存在 readback='不符' 的证据时 state 不能为“通过”")

    if ref.key_field and any(rb == "看图识别" for rb in readbacks) and state == "通过":
        errors.append(f"{ref.path}: 关键字段含“看图识别”证据时 state 不能为“通过”（应为“待复核”或“冲突”）")


def _validate_group_totals_invariants(group: Mapping[str, Any], prefix: str, errors: list[str]) -> None:
    totals = group.get("totals")
    lines = group.get("lines")
    if not isinstance(totals, Mapping) or not isinstance(lines, list):
        return
    nature = totals.get("nature")
    amount_total = totals.get("amount_total", {})
    amount_capital = totals.get("amount_capital", {})
    line_amounts_present = [not _is_empty_value(line.get("amount", {}).get("value")) for line in lines if isinstance(line, Mapping)]

    if nature == "完整":
        if not all(line_amounts_present):
            errors.append(f"{prefix}.totals: nature='完整' 时所有明细行金额必须非空")
        if _is_empty_value(amount_total.get("value")) or _is_empty_value(amount_capital.get("value")):
            errors.append(f"{prefix}.totals: nature='完整' 时合计与大写金额必须非空")
    elif nature in {"只有已知小计", "只有组级总额"}:
        if not _is_empty_value(amount_capital.get("value")):
            errors.append(f"{prefix}.totals: 金额不完整（nature={nature!r}）时不得生成确定大写金额")
        if nature == "只有组级总额":
            if not _is_empty_value(amount_total.get("value")):
                errors.append(f"{prefix}.totals: nature='只有组级总额' 时 amount_total 应留空，组级总额放 shared_group_amount")
            if not isinstance(totals.get("shared_group_amount"), Mapping):
                errors.append(f"{prefix}.totals: nature='只有组级总额' 时必须提供 shared_group_amount")


def validate_candidate_data(data: Mapping[str, Any]) -> list[str]:
    """校验候选数据是否满足 schema 与全部业务不变量；返回错误列表（空列表表示通过）。"""
    errors: list[str] = []
    schema = load_candidate_schema()
    validator = jsonschema.Draft202012Validator(schema)
    for err in sorted(validator.iter_errors(data), key=lambda e: list(e.path)):
        loc = ".".join(str(p) for p in err.path) or "$"
        errors.append(f"schema[{loc}]: {err.message}")
    if errors:
        return errors

    seen_group_ids: set[str] = set()
    for idx, group in enumerate(data.get("groups", ())):
        prefix = f"groups[{idx}]"
        gid = group.get("group_id")
        if gid in seen_group_ids:
            errors.append(f"{prefix}.group_id: 重复的 group_id {gid!r}")
        seen_group_ids.add(gid)
        for ref in iter_group_fields(group, prefix):
            _validate_field_invariants(ref, errors)
        _validate_group_totals_invariants(group, prefix, errors)

    return errors


def assert_valid_candidate(data: Mapping[str, Any]) -> None:
    errors = validate_candidate_data(data)
    if errors:
        raise CandidateValidationError(errors)
