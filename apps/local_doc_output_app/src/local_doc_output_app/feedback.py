"""Bounded support observations beside the existing application activity records.

These records never authorize a run, commit, retry or recovery. Phase B remains
that authority. In particular a preflight failure has no invented run identity.
"""

from __future__ import annotations

import json
import os
import re
from datetime import datetime, timezone
from pathlib import Path
from threading import Lock
from typing import Mapping

from local_doc_output.phase_b.errors import (
    _safe_chain_rows, operational_diagnostic, safe_attempt, safe_diagnostic_text, safe_conversion_recovery,
)

SCHEMA = "ldos-operation-observation:v1"
_IDENTIFIER = re.compile(r"[A-Za-z0-9][A-Za-z0-9_-]{0,127}\Z")
_MAX_BYTES = 2 * 1024 * 1024
_WRITE_LOCK = Lock()
_STAGE_COPY = {
    "WAITING": "正在等待本机操作结束", "PREFLIGHT": "正在检查文件",
    "CONVERTING": "正在转换文件", "PREPARING": "正在准备本次处理", "EXECUTING": "正在处理文件",
    "STRUCTURING": "正在等待智能服务识别", "RELATING": "正在核对材料关联",
    "RENDERING": "正在生成文件", "VALIDATING": "正在检查生成结果",
    "AWAITING_COMMIT": "结果已生成，等待你确认", "FAILED": "本次处理未完成",
    "PACKAGE_UPDATE": "更新功能未完成",
    "BUSY": "另一项本机操作正在进行", "INTERRUPTED": "上次处理已中断",
    "STOPPED": "本次处理已停止",
}


def _utc_now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="milliseconds")


def _direct(path: Path) -> bool:
    isjunction = getattr(os.path, "isjunction", None)
    return not path.is_symlink() and not (isjunction is not None and isjunction(path))


def observation_path(control_home: Path, operation_id: str) -> Path:
    if not _IDENTIFIER.fullmatch(operation_id):
        raise ValueError("operation identifier is invalid")
    root = Path(os.path.abspath(control_home))
    directory = root / "activity" / "operations"
    # Do not follow an indirect activity directory into business data or an
    # arbitrary external file. This store contains diagnostics only.
    for component in (root, root / "activity", directory):
        if not _direct(component):
            raise ValueError("operation observation directory is indirect")
    path = directory / f"{operation_id}.json"
    if not _direct(path):
        raise ValueError("operation observation is indirect")
    return path


def _numeric_mapping(value: object) -> dict[str, int]:
    if not isinstance(value, Mapping):
        return {}
    return {key: number for key, number in value.items()
            if type(key) is str and _IDENTIFIER.fullmatch(key)
            and type(number) is int and number >= 0}


def sanitize_observation(value: Mapping[str, object]) -> dict[str, object]:
    """An allowlist for the same bytes shown, copied and downloaded by the UI."""
    result: dict[str, object] = {"schema_version": SCHEMA}
    for key in ("operation_id", "run_id", "package_id", "workspace_id"):
        item = value.get(key)
        if item is not None and (type(item) is not str or not _IDENTIFIER.fullmatch(item)):
            raise ValueError(f"{key} is invalid")
        result[key] = item
    if result["operation_id"] is None:
        raise ValueError("operation_id is required")
    for key in ("started_at", "observed_at", "completed_at", "stage", "failure_stage", "package_identity",
                "manifest_identity", "config_identity", "app_version", "runtime_version"):
        result[key] = safe_diagnostic_text(value.get(key), limit=200)
    for key in ("elapsed_ms", "producer_pid", "material_count", "material_bytes", "model_concurrency", "estimate_lower_ms", "estimate_upper_ms", "estimate_samples"):
        item = value.get(key)
        result[key] = item if type(item) is int and item >= 0 else None
    result["stage_elapsed_ms"] = _numeric_mapping(value.get("stage_elapsed_ms"))
    result["counters"] = _numeric_mapping(value.get("counters"))
    result["observation_only"] = True
    result["contains_credentials"] = False
    result["contains_request_or_response_body"] = False
    result["preflight_complete"] = value.get("preflight_complete") is True
    result["regeneration_requested"] = value.get("regeneration_requested") is True
    for key in ("source_names", "tool_paths"):
        rows = value.get(key)
        result[key] = [text for item in rows
                       if (text := safe_diagnostic_text(item)) is not None] if type(rows) in {tuple, list} else []
    attempts = value.get("attempts")
    result["attempts"] = [safe for item in attempts if (safe := safe_attempt(item)) is not None] if type(attempts) in {tuple, list} else []
    recoveries = value.get("conversion_recoveries")
    result["conversion_recoveries"] = [safe for item in recoveries
        if (safe := safe_conversion_recovery(item)) is not None] if type(recoveries) is list else []
    skipped = value.get("skipped_inputs")
    result["skipped_inputs"] = []
    for row in skipped if type(skipped) is list else ():
        if not isinstance(row, dict):
            continue
        proxy = RuntimeError()
        proxy.operation_diagnostic = {key: row.get(key) for key in (
            "component", "category", "source_names", "material_label", "original_name", "external_source",
            "stage", "substep", "tool_path", "timeout_ms", "elapsed_ms", "conversion_attempts")}
        safe = operational_diagnostic(proxy)
        safe["exception_chain"] = _safe_chain_rows(row.get("exception_chain"))
        if safe["responsibility"] == "input" or (safe["component"] in ("material_io", "conversion") and safe["exception_chain"]):
            result["skipped_inputs"].append(safe)
    diagnostic = value.get("diagnostic")
    if type(diagnostic) is dict:
        # Reuse the shared allowlist even when reading a previously persisted
        # record. Do not pass arbitrary JSON through to support downloads.
        proxy = RuntimeError()
        proxy.operation_diagnostic = diagnostic
        safe = operational_diagnostic(proxy, stage=diagnostic.get("stage") or result["stage"])
        safe["exception_chain"] = _safe_chain_rows(diagnostic.get("exception_chain", []))
        result["diagnostic"] = safe
    else:
        result["diagnostic"] = None
    return result


def observation_bytes(value: Mapping[str, object]) -> bytes:
    return (json.dumps(sanitize_observation(value), ensure_ascii=False, sort_keys=True, indent=2) + "\n").encode("utf-8")


def write_observation(control_home: Path, value: Mapping[str, object]) -> Path:
    from .activity import _atomic_json
    payload = sanitize_observation(value)
    data = observation_bytes(payload)
    if len(data) > _MAX_BYTES:
        raise ValueError("operation observation exceeds its support bound")
    with _WRITE_LOCK:
        path = observation_path(control_home, str(payload["operation_id"]))
        _atomic_json(path, payload)
    return path


def read_observations(control_home: Path, *, limit: int = 30) -> tuple[dict[str, object], ...]:
    if type(limit) is not int or not 1 <= limit <= 200:
        raise ValueError("observation display limit is invalid")
    directory = observation_path(control_home, "read-probe").parent
    if not directory.is_dir():
        return ()
    results = []
    for path in sorted(directory.glob("*.json"), key=lambda item: item.name, reverse=True):
        try:
            if not _direct(path) or not path.is_file() or path.stat().st_size > _MAX_BYTES:
                continue
            value = json.loads(path.read_text(encoding="utf-8"))
            if type(value) is not dict or value.get("schema_version") != SCHEMA or value.get("operation_id") != path.stem:
                continue
            results.append(sanitize_observation(value))
        except (OSError, ValueError, UnicodeError):
            continue
    results.sort(key=lambda item: str(item.get("started_at") or ""), reverse=True)
    return tuple(results[:limit])


def stage_copy(stage: object) -> str:
    return _STAGE_COPY.get(str(stage), "正在处理；阶段详情见技术维护")


def failure_copy(diagnostic: Mapping[str, object] | None) -> str:
    from local_doc_output.phase_b.errors import user_failure_message
    return user_failure_message(dict(diagnostic) if isinstance(diagnostic, Mapping) else None)
