"""字段状态与来源三态（识别抽取路线 v1.1 第 2 节第 2 项、第 5 节⑤）。

来源三态：
- EXTRACTED：原件直接抽取，只由模型从原件选取并附证据；
- CALCULATED：程序计算（合计、托内/散箱、换汇等），状态取决于全部输入；
- ENRICHED：主数据补充（基础档、规则字典）。

字段状态：通过、待复核、缺失、冲突。判定规则只看事实与校验结果，不看业务含义：
- 有冲突 → 冲突；
- 必需字段无值 → 缺失；
- 有未闭合的校验发现、证据不一致、或复核因超时/降级未完成 → 待复核；
- 原件抽取的关键字段，证据无一能回读核对 → 待复核（不能标为通过）；
- 计算字段任一输入非“通过” → 待复核；
- 值因未闭合的发现被留空（如口径冲突时成品不留错值） → 待复核，不记为缺失；
- 其余 → 通过。

过程记录（notes）：守卫命中、复核结果等经过记录随字段保存，不改变状态（P1 遗留项 2026-11-09）。
"""
from __future__ import annotations

from collections import Counter
from dataclasses import dataclass, field
from enum import Enum
from typing import Iterable, Sequence

from .evidence import Evidence, ReadbackResult, ReadbackStatus


class FieldStatus(str, Enum):
    PASSED = "passed"
    REVIEW = "review"
    MISSING = "missing"
    CONFLICT = "conflict"


class SourceKind(str, Enum):
    EXTRACTED = "extracted"
    CALCULATED = "calculated"
    ENRICHED = "enriched"


STATUS_TEXT = {FieldStatus.PASSED: "通过", FieldStatus.REVIEW: "待复核",
               FieldStatus.MISSING: "缺失", FieldStatus.CONFLICT: "冲突"}
SOURCE_TEXT = {SourceKind.EXTRACTED: "原件抽取", SourceKind.CALCULATED: "程序计算", SourceKind.ENRICHED: "主数据补充"}


@dataclass(frozen=True, slots=True)
class FieldState:
    path: str
    status: FieldStatus
    source: SourceKind
    key: bool = False
    value: str | None = None
    evidence: tuple[Evidence, ...] = ()
    readback: tuple[ReadbackResult, ...] = ()
    reasons: tuple[str, ...] = ()
    notes: tuple[str, ...] = ()

    def to_dict(self) -> dict[str, object]:
        result = {"path": self.path, "status": self.status.value, "source": self.source.value, "key": self.key,
                  "value": self.value, "reasons": list(self.reasons),
                  "evidence": [e.to_dict() for e in self.evidence],
                  "readback": [r.status.value for r in self.readback]}
        if self.notes:
            result["notes"] = list(self.notes)
        return result


def decide_status(*, source: SourceKind, value_present: bool, required: bool = False, key: bool = False,
                  readback: Sequence[ReadbackResult] = (), open_findings: Sequence[str] = (),
                  conflict: bool = False, input_statuses: Sequence[FieldStatus] = (),
                  review_incomplete: bool = False, withheld: bool = False) -> tuple[FieldStatus, tuple[str, ...]]:
    """返回 (状态, 原因码)。原因码为稳定英文标识，便于评测聚合。

    withheld：调用方声明该值因未闭合的发现被有意留空；有发现时记待复核而不是缺失。"""
    reasons: list[str] = []
    if conflict:
        return FieldStatus.CONFLICT, ("conflict",)
    if not value_present:
        if withheld and open_findings:
            return FieldStatus.REVIEW, ("value_withheld", *(f"finding:{code}" for code in open_findings))
        return (FieldStatus.MISSING, ("required_value_missing",)) if required else (FieldStatus.PASSED, ("empty_not_required",))
    if open_findings:
        reasons.extend(f"finding:{code}" for code in open_findings)
    if review_incomplete:
        reasons.append("review_incomplete")
    if any(r.status is ReadbackStatus.MISMATCH for r in readback):
        reasons.append("readback_mismatch")
    if source is SourceKind.EXTRACTED and key and not any(r.verified for r in readback):
        reasons.append("key_field_not_readback_verified")
    if source is SourceKind.CALCULATED and any(s is not FieldStatus.PASSED for s in input_statuses):
        reasons.append("calculation_input_not_passed")
    return (FieldStatus.REVIEW, tuple(reasons)) if reasons else (FieldStatus.PASSED, ())


@dataclass
class FieldStateBook:
    """一次运行的字段状态台账；只汇总，不改变业务结果。"""

    states: list[FieldState] = field(default_factory=list)

    def add(self, state: FieldState) -> FieldState:
        self.states.append(state)
        return state

    def extend(self, states: Iterable[FieldState]) -> None:
        self.states.extend(states)

    def summary(self) -> dict[str, object]:
        status = Counter(s.status.value for s in self.states)
        source = Counter(s.source.value for s in self.states)
        key_review = sum(1 for s in self.states if s.key and s.status is FieldStatus.REVIEW)
        reasons = Counter(r for s in self.states for r in s.reasons)
        notes = Counter(n for s in self.states for n in s.notes)
        result = {"fields": len(self.states), "by_status": dict(sorted(status.items())),
                  "by_source": dict(sorted(source.items())), "key_fields_review": key_review,
                  "reasons": dict(sorted(reasons.items()))}
        if notes:
            result["notes"] = dict(sorted(notes.items()))
        return result

    def to_dict(self, *, limit: int | None = None) -> dict[str, object]:
        rows = self.states if limit is None else self.states[:limit]
        return {"summary": self.summary(), "states": [s.to_dict() for s in rows],
                "truncated": limit is not None and len(self.states) > limit}
