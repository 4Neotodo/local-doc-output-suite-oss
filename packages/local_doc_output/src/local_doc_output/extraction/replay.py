"""可回放日志（识别抽取路线 v1.1 第 6 节第 6、9 项）。

每次模型调用记录：调用类别、分组、提示词版本与哈希、请求字数与图片数、原始响应、
耗时、输出 token、输出速度（token/秒取整，端到端口径：输出 token ÷ 整次调用耗时；
机器诊断按稳定 JSON 只存整数）、
是否超时、是否降级、失败类别。日志随本次运行的机器诊断保存在本地运行目录，不进仓库。

运行汇总给出总耗时、调用数、超时数、降级调用数和输出速度中位数，用来区分
“模型当天慢”和“代码慢”。

``RecordingAIService`` 包装内核提供的 AI 文本服务，只计量，不改请求也不改响应。
"""
from __future__ import annotations

import hashlib
import json
import statistics
import threading
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, Mapping

from .reask import current_call_mode, is_timeout

REPLAY_SCHEMA = "ldos-extraction-replay:v1"


def _context() -> dict[str, object]:
    try:
        from ..phase_b.errors import current_request_context
        return dict(current_request_context())
    except Exception:
        return {}


@dataclass
class ReplayLog:
    prompt_version: str | None = None
    keep_text: bool = True
    clock: Callable[[], float] = time.monotonic
    entries: list[dict[str, object]] = field(default_factory=list)
    events: list[dict[str, object]] = field(default_factory=list)
    started: float | None = None
    _lock: threading.Lock = field(default_factory=threading.Lock, repr=False)

    def begin(self) -> None:
        if self.started is None:
            self.started = self.clock()

    def record(self, entry: dict[str, object]) -> None:
        with self._lock:
            entry["sequence"] = len(self.entries) + 1
            self.entries.append(entry)

    def note(self, event: str, **detail: object) -> None:
        """记录校验决策、重问、降级等非调用事件。"""
        with self._lock:
            self.events.append({"event": event, **detail})

    def summary(self) -> dict[str, object]:
        with self._lock:
            entries = list(self.entries)
        speeds = [e["tokens_per_second"] for e in entries if isinstance(e.get("tokens_per_second"), (int, float))]
        elapsed = [e["elapsed_ms"] for e in entries if isinstance(e.get("elapsed_ms"), int)]
        output = [e["output_tokens"] for e in entries if isinstance(e.get("output_tokens"), int)]
        by_kind: dict[str, dict[str, int]] = {}
        for e in entries:
            row = by_kind.setdefault(str(e.get("kind") or "unclassified"), {"calls": 0, "elapsed_ms": 0, "timeouts": 0})
            row["calls"] += 1
            row["elapsed_ms"] += int(e.get("elapsed_ms") or 0)
            row["timeouts"] += bool(e.get("timeout"))
        return {
            "calls": len(entries),
            "timeouts": sum(bool(e.get("timeout")) for e in entries),
            "degraded_calls": sum(bool(e.get("degraded")) for e in entries),
            "failures": sum(e.get("outcome") != "succeeded" for e in entries),
            "call_elapsed_ms_total": sum(elapsed),
            "wall_elapsed_ms": None if self.started is None else round((self.clock() - self.started) * 1000),
            "output_tokens_total": sum(output),
            "tokens_per_second_median": round(statistics.median(speeds)) if speeds else None,
            "by_kind": by_kind,
        }

    def to_dict(self) -> dict[str, object]:
        with self._lock:
            entries = [dict(e) for e in self.entries]
            events = list(self.events)
        return {"schema": REPLAY_SCHEMA, "prompt_version": self.prompt_version, "summary": self.summary(),
                "calls": entries, "events": events}

    def write(self, path: Path) -> Path:
        """写到本地运行目录（调用方负责路径在运行目录内）。"""
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(self.to_dict(), ensure_ascii=False, indent=1), encoding="utf-8")
        return path


class RecordingAIService:
    """AI 文本服务计量包装：转发全部属性，逐次调用写入 ReplayLog。"""

    def __init__(self, inner: object, log: ReplayLog) -> None:
        self._inner = inner
        self._log = log
        self.capabilities = getattr(inner, "capabilities", frozenset())
        log.begin()

    def __getattr__(self, name: str):
        return getattr(self._inner, name)

    @property
    def replay_log(self) -> ReplayLog:
        return self._log

    def generate_text(self, request):
        context = _context()
        mode = current_call_mode()
        prompt = getattr(request, "prompt", "") or ""
        entry: dict[str, object] = {
            "kind": mode.kind if mode else context.get("kind") or "unclassified",
            "degraded": bool(mode and mode.degraded),
            # The request's own cap when the package narrowed it (e.g. a small first pass).
            "wait_seconds": (round(request.attempt_timeout_seconds) if getattr(request, "attempt_timeout_seconds", None)
                             else None if mode is None or mode.wait_seconds is None else round(mode.wait_seconds)),
            "group": context.get("group_id"),
            "source_names": list(context.get("source_names") or ()),
            "prompt_version": self._log.prompt_version,
            "prompt_sha256": hashlib.sha256(prompt.encode("utf-8")).hexdigest(),
            "prompt_characters": len(prompt),
            "images": len(getattr(request, "images", ()) or ()),
            "reasoning_effort": getattr(request, "reasoning_effort", None),
            "thinking_policy": getattr(request, "thinking_policy", None),
        }
        started = self._log.clock()
        try:
            response = self._inner.generate_text(request)
        except BaseException as exc:
            entry["elapsed_ms"] = round((self._log.clock() - started) * 1000)
            entry["outcome"] = "timeout" if is_timeout(exc) else ("interrupted" if not isinstance(exc, Exception) else "failed")
            entry["timeout"] = entry["outcome"] == "timeout"
            entry["exception_type"] = type(exc).__name__
            self._log.record(entry)
            raise
        elapsed = self._log.clock() - started
        usage = getattr(response, "usage", None)
        output_tokens = getattr(usage, "output_tokens", None)
        entry.update(elapsed_ms=round(elapsed * 1000), outcome="succeeded", timeout=False,
                     input_tokens=getattr(usage, "input_tokens", None), output_tokens=output_tokens,
                     response_characters=len(getattr(response, "content", "") or ""))
        if isinstance(output_tokens, int) and elapsed > 0:
            entry["tokens_per_second"] = round(output_tokens / elapsed)
        if self._log.keep_text:
            entry["response_text"] = getattr(response, "content", None)
        self._log.record(entry)
        return response


def merge_provider_attempts(log: dict[str, object], snapshot: Mapping[str, object] | None) -> dict[str, object]:
    """若 Provider 自带逐次物理请求计量（应用侧 operational_snapshot），附在日志旁对照。

    同一 Provider 服务被多次运行共用时（并行评测），调用方用请求诊断上下文的 run_group
    标出本次运行；此时只保留 run_group 相同的物理请求，不混入同时运行的其他记录。"""
    from ..phase_b.errors import current_request_context

    if not isinstance(snapshot, Mapping):
        return log
    attempts = snapshot.get("attempts")
    group = current_request_context().get("run_group")
    if isinstance(attempts, list):
        rows = [a for a in attempts if isinstance(a, Mapping)]
        log = {**log, "provider_attempts": [
            {k: a.get(k) for k in ("sequence", "group_id", "run_group", "model", "outcome", "elapsed_ms", "timeout_ms", "output_tokens",
                                    "requested_reasoning_effort") if k in a}
            for a in rows if group is None or a.get("run_group") == group]}
        if group is not None and rows and not any("run_group" in a for a in rows):
            # The Provider did not label its attempts: none can be attributed to this run,
            # so the empty list says why instead of looking like a run without calls.
            log["provider_attempts_unattributed"] = len(rows)
    return log
