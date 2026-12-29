"""Read-only activity aggregation and evidence-bound ETA range rules."""

from __future__ import annotations

import json
import os
import statistics
import tempfile
from dataclasses import asdict, dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Iterable, Mapping

ACTIVITY_STORE_SCHEMA = "ldos-desktop-activity-store:v2"
LEGACY_ACTIVITY_STORE_SCHEMA = "ldos-desktop-activity-store:v1"
MAX_LOCAL_EVENTS = 200
MIN_ESTIMATE_SAMPLES = 3
MAX_ESTIMATE_SAMPLES = 12
MAX_RELATIVE_MAD = 0.35
MAX_RANGE_RATIO = 2.5
_DISPOSITION_LABELS = {
    "COMMITTED": "已保存",
    "DISCARDED": "已放弃",
    "FAILED": "未完成",
    "FAILED_CLOSED": "已关闭失败记录",
    "RECOVERED": "已恢复",
    "RECOVERING": "正在恢复",
    "RECOVERY_FAILED": "恢复未完成",
    "SETTLED": "已完成收尾",
}


@dataclass(frozen=True, slots=True)
class ActivityEvent:
    event_id: str
    occurred_at: str
    category: str
    status: str
    title: str
    detail: str
    next_action: str | None
    source_path: str | None
    elapsed_seconds: float | None
    package_id: str | None
    function_id: str | None = None
    data_bucket: str | None = None
    stage: str | None = None
    app_version: str | None = None
    runtime_version: str | None = None


@dataclass(frozen=True, slots=True)
class OperationEstimate:
    estimated_seconds: float | None
    lower_seconds: float | None
    upper_seconds: float | None
    remaining_lower_seconds: float | None
    remaining_upper_seconds: float | None
    reliable: bool
    overrun: bool
    basis: str
    sample_count: int


def _utc_now() -> str:
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat()


def _stable_bytes(value: object) -> bytes:
    return (json.dumps(value, ensure_ascii=False, sort_keys=True, indent=2) + "\n").encode("utf-8")


def _atomic_json(path: Path, value: object) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    descriptor, name = tempfile.mkstemp(prefix=f".{path.name}.", suffix=".tmp", dir=path.parent)
    temporary = Path(name)
    try:
        with os.fdopen(descriptor, "wb") as stream:
            stream.write(_stable_bytes(value))
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temporary, path)
    finally:
        temporary.unlink(missing_ok=True)


def activity_store_path(control_home: Path) -> Path:
    return control_home / "activity" / "events.json"


def _event_from_dict(value: object) -> ActivityEvent:
    if type(value) is not dict:
        raise ValueError("activity event fields are invalid")
    legacy = {
        "event_id", "occurred_at", "category", "status", "title", "detail",
        "next_action", "source_path", "elapsed_seconds", "package_id",
    }
    current = set(ActivityEvent.__dataclass_fields__)
    if set(value) == legacy:
        value = {**value, "function_id": None, "data_bucket": None, "stage": None, "app_version": None, "runtime_version": None}
    if set(value) != current:
        raise ValueError("activity event fields are invalid")
    for key in ("event_id", "occurred_at", "category", "status", "title", "detail"):
        if type(value[key]) is not str or not value[key] or len(value[key]) > 500:
            raise ValueError(f"activity {key} is invalid")
    for key in ("next_action", "source_path", "package_id", "function_id", "data_bucket", "stage", "app_version", "runtime_version"):
        if value[key] is not None and (type(value[key]) is not str or not value[key] or len(value[key]) > 500):
            raise ValueError(f"activity {key} is invalid")
    elapsed = value["elapsed_seconds"]
    if elapsed is not None and (type(elapsed) not in {int, float} or elapsed < 0):
        raise ValueError("activity elapsed_seconds is invalid")
    return ActivityEvent(**value)


def read_local_events(control_home: Path) -> tuple[ActivityEvent, ...]:
    path = activity_store_path(control_home)
    if not path.exists():
        return ()
    if path.is_symlink() or not path.is_file():
        raise ValueError("activity store is indirect")
    raw = json.loads(path.read_text(encoding="utf-8"))
    if type(raw) is not dict or set(raw) != {"schema_version", "events"}:
        raise ValueError("activity store fields are invalid")
    if raw["schema_version"] not in {ACTIVITY_STORE_SCHEMA, LEGACY_ACTIVITY_STORE_SCHEMA} or type(raw["events"]) is not list:
        raise ValueError("activity store schema is invalid")
    return tuple(_event_from_dict(item) for item in raw["events"])


def record_local_event(control_home: Path, event: ActivityEvent) -> None:
    event = _event_from_dict(asdict(event))
    events = list(read_local_events(control_home))
    events.append(event)
    events = sorted(events, key=lambda item: (item.occurred_at, item.event_id))[-MAX_LOCAL_EVENTS:]
    _atomic_json(activity_store_path(control_home), {"schema_version": ACTIVITY_STORE_SCHEMA, "events": [asdict(item) for item in events]})


def new_event(
    *,
    event_id: str,
    category: str,
    status: str,
    title: str,
    detail: str,
    next_action: str | None = None,
    source_path: Path | None = None,
    elapsed_seconds: float | None = None,
    package_id: str | None = None,
    function_id: str | None = None,
    data_bucket: str | None = None,
    stage: str | None = None,
    app_version: str | None = None,
    runtime_version: str | None = None,
) -> ActivityEvent:
    return ActivityEvent(
        event_id,
        _utc_now(),
        category,
        status,
        title,
        detail,
        next_action,
        None if source_path is None else str(source_path.resolve()),
        elapsed_seconds,
        package_id,
        function_id,
        data_bucket,
        stage,
        app_version,
        runtime_version,
    )


def data_volume_bucket(total_bytes: int, material_count: int) -> str:
    if type(total_bytes) is not int or total_bytes < 0 or type(material_count) is not int or material_count < 0:
        raise ValueError("data volume inputs are invalid")
    if total_bytes < 5 * 1024 * 1024 and material_count <= 5:
        return "small"
    if total_bytes < 50 * 1024 * 1024 and material_count <= 30:
        return "medium"
    return "large"


def _safe_json(path: Path) -> Mapping[str, Any] | None:
    try:
        if path.is_symlink() or not path.is_file():
            return None
        value = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, UnicodeError, json.JSONDecodeError):
        return None
    return value if type(value) is dict else None


def _timestamp(value: Mapping[str, Any], path: Path) -> str:
    for key in ("settled_at", "completed_at", "updated_at", "created_at", "started_at"):
        candidate = value.get(key)
        if type(candidate) is str and candidate:
            return candidate
    return datetime.fromtimestamp(path.stat().st_mtime, timezone.utc).replace(microsecond=0).isoformat()


def _elapsed(value: Mapping[str, Any]) -> float | None:
    for key in ("elapsed_seconds", "duration_seconds"):
        candidate = value.get(key)
        if type(candidate) in {int, float} and candidate >= 0:
            return float(candidate)
    return None


def phase_b_events(workspaces_root: Path) -> tuple[ActivityEvent, ...]:
    events: list[ActivityEvent] = []
    if not workspaces_root.is_dir() or workspaces_root.is_symlink():
        return ()
    for workspace in sorted(workspaces_root.iterdir()):
        if not workspace.is_dir() or workspace.is_symlink():
            continue
        workspace_record = _safe_json(workspace / ".ldos" / "workspace.json") or {}
        package_id = workspace_record.get("package_id") if type(workspace_record.get("package_id")) is str else None
        for history in sorted((workspace / "history").glob("*.json")) if (workspace / "history").is_dir() else ():
            value = _safe_json(history)
            if value is None:
                continue
            disposition = str(value.get("disposition", "UNKNOWN"))
            performance = _performance_for_run(workspace / "runs" / history.stem)
            elapsed = _elapsed(value)
            dimensions = (None, None, None, None, None)
            effective_package_id = package_id
            if performance is not None:
                effective_package_id = str(performance["package_id"])
                if type(performance.get("elapsed_seconds")) in {int, float}:
                    elapsed = float(performance["elapsed_seconds"])
                dimensions = (
                    str(performance["function_id"]),
                    str(performance["data_bucket"]),
                    str(performance["stage"]),
                    str(performance["app_version"]),
                    str(performance["runtime_version"]),
                )
            events.append(ActivityEvent(
                f"history:{workspace.name}:{history.stem}", _timestamp(value, history), "run", disposition,
                "处理已保存" if disposition == "COMMITTED" else "处理已结束",
                f"工作区 {workspace.name} · {_DISPOSITION_LABELS.get(disposition, disposition)}", None, str(history.resolve()), elapsed, effective_package_id,
                *dimensions,
            ))
        for settlement in sorted((workspace / "runs").glob("*/settlement.json")) if (workspace / "runs").is_dir() else ():
            value = _safe_json(settlement)
            if value is None:
                continue
            result = str(value.get("disposition", value.get("result", "SETTLED")))
            performance = _performance_for_run(settlement.parent)
            elapsed = _elapsed(value)
            dimensions = (None, None, None, None, None)
            effective_package_id = package_id
            if performance is not None:
                effective_package_id = str(performance["package_id"])
                if type(performance.get("elapsed_seconds")) in {int, float}:
                    elapsed = float(performance["elapsed_seconds"])
                dimensions = (
                    str(performance["function_id"]),
                    str(performance["data_bucket"]),
                    str(performance["stage"]),
                    str(performance["app_version"]),
                    str(performance["runtime_version"]),
                )
            events.append(ActivityEvent(
                f"settlement:{workspace.name}:{settlement.parent.name}", _timestamp(value, settlement), "settlement", result,
                "保存与收尾记录", f"工作区 {workspace.name} · {_DISPOSITION_LABELS.get(result, result)}", None, str(settlement.resolve()), elapsed, effective_package_id,
                *dimensions,
            ))
    unique = {event.event_id: event for event in events}
    return tuple(sorted(unique.values(), key=lambda item: (item.occurred_at, item.event_id), reverse=True))


def collect_activity(control_home: Path, workspaces_root: Path) -> tuple[ActivityEvent, ...]:
    values = (*read_local_events(control_home), *phase_b_events(workspaces_root))
    unique = {item.event_id: item for item in values}
    return tuple(sorted(unique.values(), key=lambda item: (item.occurred_at, item.event_id), reverse=True))


def estimate_operation(
    events: Iterable[ActivityEvent],
    *,
    category: str,
    package_id: str | None,
    function_id: str | None = None,
    data_bucket: str | None = None,
    stage: str | None = None,
    app_version: str | None = None,
    runtime_version: str | None = None,
    preflight_complete: bool = False,
    elapsed_seconds: float | None = None,
) -> OperationEstimate:
    dimensions = (package_id, function_id, data_bucket, stage, app_version, runtime_version)
    if not preflight_complete or any(value is None for value in dimensions):
        return OperationEstimate(None, None, None, None, None, False, False, "完成处理前检查并统计文件大小后才提供预计耗时", 0)
    samples = [
        float(item.elapsed_seconds)
        for item in events
        if item.category == category
        and item.elapsed_seconds is not None
        and item.status.upper() in {"COMMITTED", "SUCCEEDED", "UPDATED", "INSTALLED", "UNINSTALLED", "SETTLED"}
        and (item.package_id, item.function_id, item.data_bucket, item.stage, item.app_version, item.runtime_version) == dimensions
    ][:MAX_ESTIMATE_SAMPLES]
    if len(samples) < MIN_ESTIMATE_SAMPLES:
        return OperationEstimate(None, None, None, None, None, False, False, "相同版本、功能和文件规模的成功记录不足，暂无可靠预计", len(samples))
    median = float(statistics.median(samples))
    mad = float(statistics.median(abs(value - median) for value in samples))
    lower, upper = min(samples), max(samples)
    relative_mad = mad / median if median > 0 else float("inf")
    range_ratio = upper / max(lower, 0.001)
    if relative_mad > MAX_RELATIVE_MAD or range_ratio > MAX_RANGE_RATIO:
        return OperationEstimate(None, None, None, None, None, False, False, "历史用时波动过大，暂无可靠预计", len(samples))
    elapsed = 0.0 if elapsed_seconds is None else max(0.0, float(elapsed_seconds))
    remaining_lower = max(0.0, lower - elapsed)
    remaining_upper = max(0.0, upper - elapsed)
    overrun = elapsed > upper
    basis = f"参考最近 {len(samples)} 次相同版本、功能和文件规模的成功记录"
    if overrun:
        basis += "；当前已超过历史用时范围，仍在处理中"
    return OperationEstimate(median, lower, upper, remaining_lower, remaining_upper, True, overrun, basis, len(samples))

RUN_PERFORMANCE_SCHEMA = "ldos-run-performance:v1"
PENDING_PERFORMANCE_SCHEMA = "ldos-pending-run-performance:v1"
RUN_PERFORMANCE_FILENAME = "app_performance.json"


def _parse_utc(value: str) -> datetime:
    parsed = datetime.fromisoformat(value.replace("Z", "+00:00"))
    if parsed.tzinfo is None:
        raise ValueError("timestamp must include timezone")
    return parsed.astimezone(timezone.utc)


def pending_performance_path(control_home: Path) -> Path:
    return control_home / "activity" / "pending-run-performance.json"


def prepare_run_performance_context(
    control_home: Path,
    *,
    package_id: str,
    function_id: str,
    data_bucket: str,
    stage: str,
    app_version: str,
    runtime_version: str,
    total_bytes: int,
    material_count: int,
    operation_started_at: str | None = None,
) -> Mapping[str, Any]:
    """Persist non-business preflight dimensions before a run mutation starts."""

    values = (package_id, function_id, data_bucket, stage, app_version, runtime_version)
    if any(type(value) is not str or not value for value in values):
        raise ValueError("performance dimensions are incomplete")
    if type(total_bytes) is not int or total_bytes < 0 or type(material_count) is not int or material_count < 0:
        raise ValueError("performance volume is invalid")
    started = operation_started_at or _utc_now()
    _parse_utc(started)
    payload = {
        "schema_version": PENDING_PERFORMANCE_SCHEMA,
        "package_id": package_id,
        "function_id": function_id,
        "data_bucket": data_bucket,
        "stage": stage,
        "app_version": app_version,
        "runtime_version": runtime_version,
        "total_bytes": total_bytes,
        "material_count": material_count,
        "preflight_complete": True,
        "operation_started_at": started,
    }
    _atomic_json(pending_performance_path(control_home), payload)
    return payload


def read_pending_performance(control_home: Path) -> Mapping[str, Any] | None:
    value = _safe_json(pending_performance_path(control_home))
    if value is None or value.get("schema_version") != PENDING_PERFORMANCE_SCHEMA:
        return None
    required = {
        "package_id", "function_id", "data_bucket", "stage", "app_version", "runtime_version",
        "total_bytes", "material_count", "preflight_complete", "operation_started_at",
    }
    if not required.issubset(value) or value.get("preflight_complete") is not True:
        return None
    try:
        _parse_utc(str(value["operation_started_at"]))
    except (ValueError, TypeError):
        return None
    return value


def _active_run_location(workspaces_root: Path) -> tuple[Path, Mapping[str, Any]] | None:
    if not workspaces_root.is_dir() or workspaces_root.is_symlink():
        return None
    found: list[tuple[Path, Mapping[str, Any]]] = []
    for workspace in sorted(workspaces_root.iterdir()):
        if not workspace.is_dir() or workspace.is_symlink():
            continue
        active = _safe_json(workspace / ".ldos" / "active-run.json")
        if active is None:
            continue
        run_id = active.get("run_id")
        if type(run_id) is not str or not run_id:
            continue
        found.append((workspace / "runs" / run_id, active))
    return found[0] if len(found) == 1 else None


def bind_active_run_performance(control_home: Path, workspaces_root: Path, *, observed_at: str | None = None) -> Mapping[str, Any] | None:
    """Bind the pending preflight dimensions to the durable Phase B run identity."""

    pending = read_pending_performance(control_home)
    location = _active_run_location(workspaces_root)
    if pending is None or location is None:
        return None
    run_root, active_record = location
    run_id = active_record.get("run_id")
    run_record = _safe_json(run_root / "run.json") or active_record
    if run_record.get("package_id") != pending.get("package_id"):
        return None
    path = run_root / "diagnostics" / RUN_PERFORMANCE_FILENAME
    existing = _safe_json(path)
    now = observed_at or _utc_now()
    _parse_utc(now)
    started = pending["operation_started_at"]
    if existing is not None and existing.get("schema_version") == RUN_PERFORMANCE_SCHEMA:
        started = existing.get("started_at", started)
    state = str(run_record.get("state", "UNKNOWN"))
    completed = state in {"AWAITING_COMMIT", "SUCCEEDED", "FAILED", "IDLE"}
    completed_at: str | None = None
    elapsed: float | None = None
    if completed:
        if existing is not None and type(existing.get("candidate_ready_at")) is str:
            completed_at = str(existing["candidate_ready_at"])
            stored_elapsed = existing.get("elapsed_seconds")
            elapsed = (
                float(stored_elapsed)
                if type(stored_elapsed) in {int, float} and stored_elapsed >= 0
                else max(0.0, (_parse_utc(completed_at) - _parse_utc(str(started))).total_seconds())
            )
        elif state == "AWAITING_COMMIT" and observed_at is None:
            observed = completed_candidate_observation(control_home, run_record)
            if observed is None:
                return existing
            completed_at, elapsed = observed["completed_at"], observed["elapsed_ms"] / 1000
        else:
            completed_at = now
            elapsed = max(0.0, (_parse_utc(now) - _parse_utc(str(started))).total_seconds())
    payload = {
        "schema_version": RUN_PERFORMANCE_SCHEMA,
        "run_id": run_id,
        "package_id": pending["package_id"],
        "function_id": pending["function_id"],
        "data_bucket": pending["data_bucket"],
        "stage": pending["stage"],
        "app_version": pending["app_version"],
        "runtime_version": pending["runtime_version"],
        "total_bytes": pending["total_bytes"],
        "material_count": pending["material_count"],
        "preflight_complete": True,
        "started_at": started,
        "observed_at": now,
        "candidate_ready_at": completed_at,
        "elapsed_seconds": elapsed,
        "contains_business_content": False,
    }
    _atomic_json(path, payload)
    return payload


def current_run_performance(workspaces_root: Path) -> Mapping[str, Any] | None:
    location = _active_run_location(workspaces_root)
    if location is None:
        return None
    run_root, _record = location
    value = _safe_json(run_root / "diagnostics" / RUN_PERFORMANCE_FILENAME)
    if value is None or value.get("schema_version") != RUN_PERFORMANCE_SCHEMA:
        return None
    return value


def completed_candidate_observation(control_home: Path, run: Mapping[str, Any]) -> Mapping[str, Any] | None:
    """Recover the finished click only for this exact package, workspace and run."""
    from .feedback import read_observations
    identities = ("package_id", "workspace_id", "run_id")
    if not all(run.get(key) for key in identities):
        return None
    return next((item for item in read_observations(control_home, limit=200)
                 if item.get("stage") == "AWAITING_COMMIT" and item.get("completed_at")
                 and type(item.get("elapsed_ms")) is int
                 and all(item.get(key) == run[key] for key in identities)), None)


def durable_elapsed_seconds(performance: Mapping[str, Any], *, now: str | None = None) -> float:
    if performance.get("schema_version") != RUN_PERFORMANCE_SCHEMA:
        raise ValueError("run performance schema is invalid")
    started = performance.get("started_at")
    if type(started) is not str:
        raise ValueError("run performance start time is invalid")
    completed_at = performance.get("candidate_ready_at")
    stored_elapsed = performance.get("elapsed_seconds")
    if type(completed_at) is str and type(stored_elapsed) in {int, float} and stored_elapsed >= 0:
        return float(stored_elapsed)
    end = completed_at if isinstance(completed_at, str) else now or _utc_now()
    return max(0.0, (_parse_utc(end) - _parse_utc(started)).total_seconds())


def _performance_for_run(run_root: Path) -> Mapping[str, Any] | None:
    value = _safe_json(run_root / "diagnostics" / RUN_PERFORMANCE_FILENAME)
    if value is None or value.get("schema_version") != RUN_PERFORMANCE_SCHEMA:
        return None
    required = ("package_id", "function_id", "data_bucket", "stage", "app_version", "runtime_version")
    if any(type(value.get(key)) is not str or not value.get(key) for key in required):
        return None
    return value
