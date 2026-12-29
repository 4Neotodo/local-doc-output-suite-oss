"""校验→定向重问公共机制与复核超时降级（识别抽取路线 v1.1 第 6 节第 3、9 项）。

- 规格包声明校验项；校验失败时生成“字段路径＋错误信息＋允许修改的范围”，只请模型
  重抽这些字段，最多 2 次；仍不通过就交规格包标为待复核、缺失或冲突，绝不静默放行。
- 每类调用都有等待上限（``AITextRequest.deadline_monotonic`` 收窄 Provider 等待）。
- 复核和定向重问在同一次运行中超时累计达到 2 次后，剩余的复核改为低推理、短上限；
  再超时就不再复核。超时计入“最多 2 次”的次数。受影响字段由规格包标为待复核，
  文件照常生成，不留空，也不阻断输出。

控制器在一次运行内共享（分组并发路线下各文件共用同一计数），线程安全。
"""
from __future__ import annotations

import contextvars
import socket
import threading
import time
from contextlib import contextmanager
from dataclasses import dataclass, field
from typing import Callable, Generic, Iterator, Sequence, TypeVar

T = TypeVar("T")

KIND_FIRST_PASS = "first_pass"
KIND_REVIEW = "review"
KIND_REASK = "reask"
REVIEW_KINDS = frozenset({KIND_REVIEW, KIND_REASK})


@dataclass(frozen=True, slots=True)
class Finding:
    """一条未闭合的校验发现：字段路径＋错误信息＋允许修改的范围。"""

    path: str
    code: str
    message: str
    allowed_scope: tuple[str, ...] = ()
    fields: tuple[str, ...] = ()

    def to_dict(self) -> dict[str, object]:
        return {"path": self.path, "code": self.code, "message": self.message,
                "allowed_scope": list(self.allowed_scope), "fields": list(self.fields)}


@dataclass(frozen=True, slots=True)
class WaitPolicy:
    """各类调用的等待上限（秒，None 表示沿用 Provider 配置）与降级阈值。

    上限按“每次物理请求”计：一次请求从发出到拿到完整回答最多等这么久；Provider 配置的
    备用模型另有自己的一次上限。规格包把它放进 ``AITextRequest.attempt_timeout_seconds``。
    """

    first_pass_seconds: float | None = None
    review_seconds: float | None = None
    reask_seconds: float | None = None
    other_seconds: float | None = None  # 其他类别（如分组路线的关系请求）
    degraded_seconds: float = 120.0
    timeout_degrade_after: int = 2
    max_attempts: int = 2


@dataclass(frozen=True, slots=True)
class CallMode:
    """一次调用的执行方式：降级时改为低推理、关思考、短上限。"""

    kind: str
    degraded: bool
    deadline_monotonic: float | None
    reasoning_effort: str | None = None
    thinking_policy: str | None = None
    wait_seconds: float | None = None

    def apply(self, reasoning_effort: str | None, thinking_policy: str | None) -> tuple[str | None, str | None]:
        """规格包原本的推理设置经本模式调整后的结果。"""
        if self.degraded:
            return "low", "disabled"
        return reasoning_effort, thinking_policy


_current_call: contextvars.ContextVar[CallMode | None] = contextvars.ContextVar("ldos_extraction_call", default=None)


def current_call_mode() -> CallMode | None:
    return _current_call.get()


@contextmanager
def call_mode_context(mode: CallMode | None) -> Iterator[None]:
    token = _current_call.set(mode)
    try:
        yield
    finally:
        _current_call.reset(token)


def is_timeout(error: BaseException | None) -> bool:
    """沿异常因果链判断是否为等待超时；不读取异常文本中的业务内容。"""
    seen: set[int] = set()
    current = error
    while current is not None and id(current) not in seen and len(seen) < 12:
        seen.add(id(current))
        if isinstance(current, (TimeoutError, socket.timeout)) or type(current).__name__ in {"TimeoutExpired", "ReadTimeout"}:
            return True
        operation = getattr(current, "operation_diagnostic", None)
        if isinstance(operation, dict) and operation.get("category") == "timeout":
            return True  # 应用侧 Provider 已按异常链归类为超时
        reason = getattr(current, "reason", None)
        if isinstance(reason, BaseException) and isinstance(reason, (TimeoutError, socket.timeout)):
            return True
        current = current.__cause__ or current.__context__ or (reason if isinstance(reason, BaseException) else None)
    return False


def is_cancel(error: BaseException) -> bool:
    return "cancel" in (type(error).__name__ + " " + str(error)).lower()


@dataclass
class DegradationController:
    """一次运行内的复核超时计数与降级决定。"""

    policy: WaitPolicy = field(default_factory=WaitPolicy)
    clock: Callable[[], float] = time.monotonic
    review_timeouts: int = 0
    degraded_timeouts: int = 0
    skipped_reviews: int = 0
    events: list[dict[str, object]] = field(default_factory=list)
    _lock: threading.Lock = field(default_factory=threading.Lock, repr=False)

    @property
    def degraded(self) -> bool:
        return self.review_timeouts >= self.policy.timeout_degrade_after

    @property
    def stopped(self) -> bool:
        """降级后再超时：本次运行不再复核。"""
        return self.degraded and self.degraded_timeouts > 0

    def mode(self, kind: str) -> CallMode | None:
        """返回本次调用方式；复核已停止时返回 None（调用方跳过，并把字段标为待复核）。"""
        with self._lock:
            if kind in REVIEW_KINDS and self.stopped:
                self.skipped_reviews += 1
                self.events.append({"event": "review_skipped", "kind": kind})
                return None
            degraded = kind in REVIEW_KINDS and self.degraded
            if degraded:
                seconds = self.policy.degraded_seconds
            else:
                seconds = {KIND_FIRST_PASS: self.policy.first_pass_seconds, KIND_REVIEW: self.policy.review_seconds,
                           KIND_REASK: self.policy.reask_seconds}.get(kind, self.policy.other_seconds)
            deadline = None if seconds is None else self.clock() + float(seconds)
            return CallMode(kind, degraded, deadline, "low" if degraded else None,
                            "disabled" if degraded else None, seconds)

    def record_timeout(self, mode: CallMode) -> None:
        if mode.kind not in REVIEW_KINDS:
            return
        with self._lock:
            if mode.degraded:
                self.degraded_timeouts += 1
            else:
                self.review_timeouts += 1
            self.events.append({"event": "timeout", "kind": mode.kind, "degraded": mode.degraded,
                                "review_timeouts": self.review_timeouts, "degraded_timeouts": self.degraded_timeouts})

    def to_dict(self) -> dict[str, object]:
        with self._lock:
            return {"review_timeouts": self.review_timeouts, "degraded_timeouts": self.degraded_timeouts,
                    "degraded": self.degraded, "stopped": self.stopped, "skipped_reviews": self.skipped_reviews,
                    "policy": {"review_seconds": _whole(self.policy.review_seconds), "reask_seconds": _whole(self.policy.reask_seconds),
                               "degraded_seconds": _whole(self.policy.degraded_seconds),
                               "timeout_degrade_after": self.policy.timeout_degrade_after,
                               "max_attempts": self.policy.max_attempts},
                    "events": list(self.events)}


def _whole(value: float | None) -> int | None:
    """机器诊断为稳定 JSON（不收浮点数）：秒数取整。"""
    return None if value is None else round(value)


@dataclass
class AttemptRecord:
    attempt: int
    kind: str
    degraded: bool
    findings: int
    outcome: str  # 'answered' | 'timeout' | 'failed' | 'skipped'
    remaining: int | None = None
    error: str | None = None

    def to_dict(self) -> dict[str, object]:
        return {k: v for k, v in self.__dict__.items() if v is not None}


@dataclass
class ReaskOutcome(Generic[T]):
    value: T
    findings: list[Finding]
    attempts: list[AttemptRecord]
    stop_reason: str  # resolved | max_attempts | no_progress | review_stopped | failed
    incomplete: bool  # 有发现因超时、降级停止或失败而未得到复核

    def to_dict(self) -> dict[str, object]:
        return {"stop_reason": self.stop_reason, "incomplete": self.incomplete,
                "remaining": [_finding_dict(f) for f in self.findings], "attempts": [a.to_dict() for a in self.attempts]}


def _finding_dict(value: object) -> object:
    """发现对象由规格包定义：Finding、字典或元组均可，日志里按原样可序列化。"""
    if hasattr(value, "to_dict"):
        return value.to_dict()
    if isinstance(value, tuple):
        return list(value)
    return value


def run_targeted_reask(*, value: T, findings: Sequence[object], ask: Callable[[T, Sequence[object], CallMode, int], object],
                       merge: Callable[[T, object], T], validate: Callable[[T], Sequence[object]],
                       controller: DegradationController, kind: str = KIND_REVIEW,
                       max_attempts: int | None = None,
                       keep: Callable[[T, Sequence[Finding], T, Sequence[Finding]], bool] | None = None,
                       progress: Callable[[Sequence[Finding], Sequence[Finding], int], bool] | None = None,
                       failure: Callable[[BaseException], str] | None = None) -> ReaskOutcome[T]:
    """校验→定向重问，最多 max_attempts 次（默认取 policy.max_attempts）。

    发现对象由规格包定义（``Finding``、字典或元组均可），本函数只计数并原样传给 ask。

    - ``ask(当前值, 发现, 调用方式, 第几次)`` 只请模型重答这些发现，返回补丁；
    - ``merge(当前值, 补丁)`` 合并，``validate(新值)`` 重新校验；
    - ``keep`` 决定是否采用新值（默认采用）；``progress`` 决定是否继续下一次
      （默认：仍有发现即继续）；
    - 超时计入次数并交控制器计数；取消直接抛出；其他失败停止重问并保留当前值。
    """
    limit = controller.policy.max_attempts if max_attempts is None else max_attempts
    current, open_findings = value, list(findings)
    attempts: list[AttemptRecord] = []
    stop = "resolved"
    incomplete = False
    for attempt in range(1, limit + 1):
        if not open_findings:
            stop = "resolved"
            break
        # 进展判断只针对上一次已得到回答的情形；上一次超时没有回答，不算“无进展”。
        if (attempt > 1 and progress is not None and attempts and attempts[-1].outcome == "answered"
                and not progress(previous, open_findings, attempt)):
            stop = "no_progress"
            break
        mode = controller.mode(kind)
        if mode is None:
            attempts.append(AttemptRecord(attempt, kind, True, len(open_findings), "skipped"))
            stop, incomplete = "review_stopped", True
            break
        previous = list(open_findings)
        try:
            with call_mode_context(mode):
                patch = ask(current, open_findings, mode, attempt)
        except Exception as exc:
            if is_cancel(exc):
                raise
            if is_timeout(exc):
                controller.record_timeout(mode)
                attempts.append(AttemptRecord(attempt, kind, mode.degraded, len(open_findings), "timeout"))
                stop, incomplete = "max_attempts", True
                continue
            attempts.append(AttemptRecord(attempt, kind, mode.degraded, len(open_findings), "failed",
                                          error=failure(exc) if failure else type(exc).__name__))
            stop, incomplete = "failed", True
            break
        candidate = merge(current, patch)
        candidate_findings = list(validate(candidate))
        if keep is None or keep(current, open_findings, candidate, candidate_findings):
            current, open_findings = candidate, candidate_findings
        attempts.append(AttemptRecord(attempt, kind, mode.degraded, len(previous), "answered", remaining=len(open_findings)))
        incomplete = False
        stop = "resolved" if not open_findings else "max_attempts"
    else:
        if open_findings:
            stop = stop if stop in {"max_attempts", "failed"} else "max_attempts"
    if not open_findings and stop != "failed":
        stop, incomplete = "resolved", False
    return ReaskOutcome(current, open_findings, attempts, stop, incomplete and bool(open_findings))
