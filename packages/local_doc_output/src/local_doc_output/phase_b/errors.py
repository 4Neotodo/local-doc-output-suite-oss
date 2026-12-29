"""Stable, non-sensitive Phase B error contracts."""

from __future__ import annotations

import math
import re
from contextlib import contextmanager
from contextvars import ContextVar
from pathlib import PurePath
from urllib.parse import urlsplit, urlunsplit


class PhaseBError(RuntimeError):
    """Base error with a stable machine-readable code."""

    def __init__(self, code: str, message: str) -> None:
        if not isinstance(code, str) or not code:
            raise ValueError("code must be a non-empty string")
        if not isinstance(message, str) or not message:
            raise ValueError("message must be a non-empty string")
        self.code = code
        self.detail = message
        super().__init__(f"{code}: {message}")


class StableJsonError(PhaseBError):
    """A value or byte sequence violates ``utf8-json-stable-v1``."""


class ManifestContractError(PhaseBError):
    """A Phase B specification-package manifest is invalid."""


class PackageArtifactError(PhaseBError):
    """A local ``.ldospkg`` artifact or installation is invalid."""


class WorkspaceContractError(PhaseBError):
    """A workspace identity or containment invariant is invalid."""


class MaterialIngressError(PhaseBError):
    """A material cannot enter the controlled snapshot boundary."""


class MaterialFileError(MaterialIngressError, ValueError):
    """An identified defect of the input itself, never an adapter failure."""

    def __init__(self, category: str, *, code: str = "UNREADABLE_MATERIAL") -> None:
        self.category = category
        self.operation_diagnostic = {"component": "material_io", "category": category}
        super().__init__(code, input_file_reason(category))


def input_file_reason(category: str) -> str:
    from local_doc_output.source_materials import MAX_AI_IMAGES
    return {
        "worksheet_page_limit": f"表格太大，转成页面后超过 {MAX_AI_IMAGES} 页",
        "external_data": "文件里有指向其他文件或网络的数据链接",
        "invalid_document": "文件已加密或损坏，无法打开",
    }[category]


class RunContractError(PhaseBError):
    """A run request, transition, candidate, commit, or recovery is invalid."""


class RunInputCancelled(RuntimeError):
    """经办人在运行中填写弹窗取消或等待超时，用于安静结束本次运行并回到空闲。"""


# This is an additive diagnostic, not a run/transaction state or a log platform.
# Raw exception messages, request/response bodies, headers and credentials are
# deliberately not in this contract. Existing SafeFailureDiagnostic is unchanged.
OPERATION_DIAGNOSTIC_SCHEMA = "phase-b-operation-diagnostic:v1"
_COMPONENTS = frozenset({"provider", "conversion", "material_io", "transaction", "package", "application", "unknown"})
_SAFE_IDENTIFIER = re.compile(r"[A-Za-z_][A-Za-z0-9_.:-]{0,199}\Z")
_SECRET_TEXT = re.compile(
    r"(?i)(?:bearer\s+\S+|\b(?:sk|ghp|github_pat)[-_][A-Za-z0-9_-]+|"
    r"\b(?:api[_-]?key|authorization|password|secret|token)\s*[=:]\s*[^\s,;]+)"
)


def safe_diagnostic_text(value: object, *, limit: int = 500) -> str | None:
    """Bound/redact explicit metadata, never use this to admit arbitrary payloads."""
    if type(value) is not str or not value:
        return None
    value = _SECRET_TEXT.sub("[REDACTED]", value)
    value = "".join(character if ord(character) >= 32 and ord(character) != 127 else " " for character in value)
    return value[:limit]


def safe_endpoint(value: object) -> str | None:
    """Keep the actual service host/path, never userinfo, query or fragment."""
    if type(value) is not str:
        return None
    try:
        parsed = urlsplit(value)
        host = parsed.hostname
        if parsed.scheme not in {"http", "https"} or not host:
            return None
        if ":" in host:
            host = f"[{host}]"
        port = parsed.port
        return safe_diagnostic_text(urlunsplit((parsed.scheme, host if port is None else f"{host}:{port}", parsed.path, "", "")))
    except ValueError:
        return None


def elapsed_milliseconds(seconds: object) -> int | None:
    """Canonical JSON stores integer timings; unavailable is not measured zero."""
    if type(seconds) not in {int, float} or not math.isfinite(seconds) or seconds < 0:
        return None
    return round(seconds * 1000)


def safe_validation_detail(value: object) -> dict[str, object] | None:
    if type(value) is not dict:
        return None
    if value.get("kind") == "material":
        reason = value.get("reason")
        if type(reason) is not str or not _SAFE_IDENTIFIER.fullmatch(reason):
            return None
        return {"kind": "material", "reason": reason}
    if value.get("kind") == "internal_identity":
        field, reason = value.get("field"), value.get("reason")
        patterns = {
            "duplicate_block_id": r"\$\.shipments\[\d+\]\.blocks\[\d+\]\.block_id",
            "duplicate_line_id": r"\$\.purchase_orders\[\d+\]\.lines\[\d+\]\.line_id",
            "ambiguous_reference": r"\$\.unresolved\[\d+\]\.source_ref",
            "block_reference_invalid": r"\$\.matches\[\d+\]\.shipment_block_id",
            "line_reference_invalid": r"\$\.matches\[\d+\]\.purchase_order_line_id",
            "po_reference_invalid": r"\$\.matches\[\d+\]\.purchase_order_no",
        }
        if (type(reason) is not str or reason not in patterns or type(field) is not str
                or len(field) > 300 or not re.fullmatch(patterns[reason], field)):
            return None
        return {"kind": "internal_identity", "field": field, "reason": reason}
    if value.get("kind") == "schema_reference":
        index = value.get("match_index")
        reason = value.get("reason")
        if (type(index) is not int or not 0 <= index <= 2**31 - 1
                or type(reason) is not str or reason not in {"block_not_found", "block_owner_mismatch"}
                or value.get("field") != f"$.matches[{index}].shipment_block_id"):
            return None
        return {"kind": "schema_reference", "field": f"$.matches[{index}].shipment_block_id",
                "reason": reason, "match_index": index}
    if value.get("kind") != "schema_fields":
        return None
    field = value.get("field")
    if type(field) is not str or not re.fullmatch(r"\$(?:\.[A-Za-z_][A-Za-z0-9_]*|\[\d+\])*", field) or len(field) > 300:
        return None
    result = {"kind": "schema_fields", "field": field}
    missing = value.get("missing_fields")
    if type(missing) in {list, tuple}:
        result["missing_fields"] = [name for name in missing[:64]
                                    if type(name) is str and re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]{0,99}", name)]
    count = value.get("unexpected_field_count")
    if type(count) is int and count >= 0:
        result["unexpected_field_count"] = count
    return result


def exception_chain(error: BaseException) -> list[dict[str, object]]:
    """Retain causal types/codes/system errors, without serializing str(error).

    Explicit ``raise ... from None`` still leaves a useful in-process context.
    URLError.reason can itself be an exception. Both are inspected, bounded and
    cycle-safe. Traceback locations refer to code, not local variable values.
    """
    seen: set[int] = set()
    result: list[dict[str, object]] = []
    current: BaseException | None = error
    while current is not None and id(current) not in seen and len(result) < 16:
        seen.add(id(current))
        row: dict[str, object] = {"exception_type": type(current).__name__}
        code = getattr(current, "code", None)
        if type(code) is str and _SAFE_IDENTIFIER.fullmatch(code):
            row["code"] = code
        elif type(code) is int and 100 <= code <= 599:
            row["status_code"] = code
        diagnostic = getattr(current, "safe_diagnostic", None)
        diagnostic_code = getattr(diagnostic, "code", None)
        if type(diagnostic_code) is str and _SAFE_IDENTIFIER.fullmatch(diagnostic_code):
            row.setdefault("code", diagnostic_code)
        field = getattr(diagnostic, "field", None)
        if type(field) is str and re.fullmatch(r"\$(?:\.[A-Za-z_][A-Za-z0-9_]*|\[\d+\])*", field):
            row["field"] = field[:300]
        for key in ("errno", "winerror", "returncode"):
            value = getattr(current, key, None)
            if type(value) is int:
                row[key] = value
        validation = safe_validation_detail(getattr(current, "validation_diagnostic", None))
        if validation is not None:
            row["validation"] = validation
        trace = current.__traceback__
        if trace is not None:
            while trace.tb_next is not None:
                trace = trace.tb_next
            row["location"] = {
                "file": safe_diagnostic_text(PurePath(trace.tb_frame.f_code.co_filename).name),
                "function": safe_diagnostic_text(trace.tb_frame.f_code.co_name),
                "line": trace.tb_lineno,
            }
        result.append(row)
        reason = getattr(current, "reason", None)
        current = current.__cause__ or current.__context__ or (reason if isinstance(reason, BaseException) else None)
    return result


def safe_schema_recovery(value: object) -> dict[str, object] | None:
    """Small bounded schema-recovery evidence; never admit response/exception text."""
    if type(value) is not dict:
        return None
    result = {}
    for key in ("policy_version", "terminal_status", "failure_category", "request_mode", "failed_response_disposition"):
        text = value.get(key)
        if type(text) is str and _SAFE_IDENTIFIER.fullmatch(text):
            result[key] = text
    for key in ("max_retries", "retry_count", "attempt_index", "elapsed_ms"):
        if type(value.get(key)) is int and value[key] >= 0:
            result[key] = value[key]
    for key in ("called", "selected", "retry_eligible"):
        if type(value.get(key)) is bool:
            result[key] = value[key]
    for key in ("error_chain", "initial_error_chain", "recovery_error_chain"):
        if type(value.get(key)) is list:
            result[key] = _safe_chain_rows(value[key])
    repair = value.get("schema_repair")
    if type(repair) is dict:
        result["schema_repair"] = {key: text for key, text in repair.items()
            if key in {"source_request_prompt_sha256", "effective_request_prompt_sha256",
                       "response_sha256_received", "response_sha256_delivered"}
            and type(text) is str and re.fullmatch(r"[a-f0-9]{64}", text)}
    if type(value.get("attempts")) is list:
        result["attempts"] = [safe_schema_recovery({k: v for k, v in row.items() if k != "attempts"})
                              for row in value["attempts"][:2] if type(row) is dict]
    return result or None


def safe_response_metadata(value: object) -> dict[str, object] | None:
    """Only bounded numbers and closed enums; no headers, text or JSON keys."""
    if type(value) is not dict:
        return None
    result = {}
    for key in ("body_bytes", "declared_bytes", "body_characters", "json_error_character",
                "json_error_line", "json_error_column", "max_response_bytes",
                "input_tokens", "output_tokens", "total_tokens", "reasoning_tokens"):
        number = value.get(key)
        if type(number) is int and 0 <= number <= 2**63 - 1:
            result[key] = number
    for key in ("requested_model", "returned_model"):
        text = safe_diagnostic_text(value.get(key), limit=200)
        if text is not None:
            result[key] = text
    if type(value.get("model_name_matches")) is bool:
        result["model_name_matches"] = value["model_name_matches"]
    enums = {
        "framing": {"content_length", "chunked", "other_transfer_encoding", "close_delimited", "invalid_length"},
        "content_encoding": {"identity", "gzip", "deflate", "br", "other"},
        "length_check": {"matched", "short_read", "overread", "interrupted", "unverified", "not_applicable"},
        "finish_reason": {"stop", "length", "content_filter", "tool_calls", "function_call"},
        "parse_status": {"valid_json", "invalid_size", "invalid_utf8", "json_syntax", "duplicate_key",
                         "nonfinite_number", "too_deep", "other_json_error"},
    }
    for key, allowed in enums.items():
        item = value.get(key)
        if type(item) is str and item in allowed:
            result[key] = item
    return result or None


def safe_attempt(value: object) -> dict[str, object] | None:
    """Admit only measured, non-business request/transport metadata."""
    if type(value) is not dict:
        return None
    result: dict[str, object] = {}
    # run_group (one run's own label, already a safe diagnostic text) attributes the attempts
    # of a Provider shared by parallel evaluation runs; without it the per-run filter in
    # extraction.replay.merge_provider_attempts dropped every attempt (P1 run3).
    for key in ("request_identity", "group_id", "run_group", "stage", "model", "outcome", "exception_type",
                "provider_error_code", "provider_error_type", "provider_error_param", "provider_error_message"):
        text = safe_diagnostic_text(value.get(key), limit=200)
        if text is not None:
            result[key] = text
    for key in ("attempt", "sequence", "elapsed_ms", "timeout_ms", "status_code", "input_tokens", "output_tokens", "total_tokens", "requested_max_tokens"):
        number = value.get(key)
        if type(number) is int and number >= 0:
            result[key] = number
    request_body_sha256 = value.get("request_body_sha256")
    if type(request_body_sha256) is str and re.fullmatch(r"[0-9a-f]{64}", request_body_sha256):
        result["request_body_sha256"] = request_body_sha256
    effort = value.get("requested_reasoning_effort")
    if type(effort) is str and effort in {"low", "high", "max"}:
        result["requested_reasoning_effort"] = effort
    effort_source = value.get("reasoning_effort_source")
    if type(effort_source) is str and effort_source in {"omitted", "explicit", "explicit_omit", "application_policy", "package_request"}:
        result["reasoning_effort_source"] = effort_source
    if value.get("requested_thinking_policy") in {"disabled", "omit"}:
        result["requested_thinking_policy"] = value["requested_thinking_policy"]
    if value.get("reasoning_effort_policy") in {"agent-plan-kimi-k3-low:v1", "supported-request-effort:v1", "supported-request-thinking:v1"}:
        result["reasoning_effort_policy"] = value["reasoning_effort_policy"]
    response = safe_response_metadata(value.get("response"))
    if response is not None:
        result["response"] = response
    if type(value.get("source_names")) in {list, tuple}:
        result["source_names"] = [text for name in value["source_names"]
                                  if (text := safe_diagnostic_text(name)) is not None]
    if type(value.get("exception_chain")) is list:
        result["exception_chain"] = _safe_chain_rows(value["exception_chain"])
    return result or None


def _safe_chain_rows(rows: object) -> list[dict[str, object]]:
    if type(rows) not in {list, tuple}:
        return []
    result = []
    for row in rows[:16]:
        if type(row) is not dict:
            continue
        item = {}
        for key in ("exception_type", "code"):
            text = row.get(key)
            if type(text) is str and _SAFE_IDENTIFIER.fullmatch(text):
                item[key] = text
        field = row.get("field")
        if type(field) is str and len(field) <= 300 and re.fullmatch(r"\$(?:\.[A-Za-z_][A-Za-z0-9_]*|\[\d+\])*", field):
            item["field"] = field
        for key in ("errno", "winerror", "returncode", "status_code"):
            if type(row.get(key)) is int:
                item[key] = row[key]
        validation = safe_validation_detail(row.get("validation"))
        if validation is not None:
            item["validation"] = validation
        location = row.get("location")
        if type(location) is dict and type(location.get("line")) is int:
            item["location"] = {"file": safe_diagnostic_text(location.get("file")),
                                "function": safe_diagnostic_text(location.get("function")), "line": location["line"]}
        if item:
            result.append(item)
    return result


def operational_diagnostic(error: BaseException, *, component: str = "unknown", stage: str | None = None) -> dict[str, object]:
    """Separate responsibility from stage and reuse explicitly attached evidence."""
    source = component if component in _COMPONENTS else "unknown"
    result: dict[str, object] = {
        "schema_version": OPERATION_DIAGNOSTIC_SCHEMA,
        "component": source,
        "stage": safe_diagnostic_text(stage, limit=100),
        "exception_chain": exception_chain(error),
    }
    current: BaseException | None = error
    seen: set[int] = set()
    while current is not None and id(current) not in seen and len(seen) < 16:
        seen.add(id(current))
        owner = getattr(current, "diagnostic_component", None)
        if owner in _COMPONENTS - {"unknown"}:
            result["component"] = owner
        elif result["component"] == "unknown" and isinstance(current, MaterialIngressError):
            result["component"] = "material_io"
        elif result["component"] == "unknown" and isinstance(current, OSError):
            result["component"] = "material_io"
        attached = getattr(current, "operation_diagnostic", None)
        if type(attached) is dict:
            if attached.get("component") in _COMPONENTS - {"unknown"}:
                result["component"] = attached["component"]
            actual_stage = safe_diagnostic_text(attached.get("stage"), limit=100)
            if actual_stage is not None:
                result["stage"] = actual_stage
            for key in ("tool_path", "tool_version", "model", "category", "request_identity", "group_id", "worksheet", "substep"):
                text = safe_diagnostic_text(attached.get(key))
                if text is not None:
                    result.setdefault(key, text)
            if attached.get("component") == "material_io" and attached.get("category") in (
                    "worksheet_page_limit", "external_data", "invalid_document"):
                for key in ("material_label", "original_name"):
                    text = safe_diagnostic_text(attached.get(key))
                    if text:
                        result.setdefault(key, text)
                result["external_source"] = attached.get("external_source") is True
                result["responsibility"] = "input"
            if type(attached.get("source_names")) in {list, tuple}:
                result.setdefault("source_names", [text for name in attached["source_names"][:100]
                                                   if (text := safe_diagnostic_text(name)) is not None])
            if type(attached.get("group_index")) is int and attached["group_index"] >= 0:
                result.setdefault("group_index", attached["group_index"])
            endpoint = safe_endpoint(attached.get("endpoint"))
            if endpoint is not None:
                result.setdefault("endpoint", endpoint)
            for key in ("elapsed_ms", "timeout_ms", "provider_calls_used", "provider_call_budget", "invocations", "status_code"):
                value = attached.get(key)
                if type(value) is int and value >= 0:
                    result.setdefault(key, value)
            conversions = attached.get("conversion_attempts")
            if type(conversions) is list:
                safe_conversions = []
                for entry in conversions[:2]:
                    if type(entry) is not dict:
                        continue
                    safe_entry = {key: entry[key] for key in ("attempt", "elapsed_ms", "timeout_ms", "stdout_bytes", "stderr_bytes", "returncode")
                                  if type(entry.get(key)) is int}
                    for key in ("substep", "outcome", "cleanup_status"):
                        text = safe_diagnostic_text(entry.get(key), limit=100)
                        if text is not None:
                            safe_entry[key] = text
                    safe_conversions.append(safe_entry)
                result.setdefault("conversion_attempts", safe_conversions)
            recovery = safe_schema_recovery(attached.get("schema_recovery"))
            if recovery is not None:
                result.setdefault("schema_recovery", recovery)
            attempts = attached.get("attempts")
            if type(attempts) in {list, tuple}:
                result.setdefault("attempts", [safe for item in attempts if (safe := safe_attempt(item)) is not None])
        reason = getattr(current, "reason", None)
        current = current.__cause__ or current.__context__ or (reason if isinstance(reason, BaseException) else None)
    result.setdefault("responsibility", "package" if result["component"] == "package" else (
        "unknown" if result["component"] == "unknown" else "service"
    ))
    return result


_REQUEST_CONTEXT: ContextVar[dict | None] = ContextVar("ldos_request_diagnostic_context", default=None)


def current_request_context() -> dict[str, object]:
    """Read metadata local to the current worker, never a mutable package object."""
    return dict(_REQUEST_CONTEXT.get() or {})


@contextmanager
def request_diagnostic_context(*, source_names=(), stage=None, group_id=None, run_group=None):
    """Bind an existing material group to its requests, with exception-safe reset.

    run_group marks one whole run (e.g. one evaluation run sharing a Provider service with
    others); unlike group_id, inner package groups do not replace it."""
    value = current_request_context()
    if source_names:
        value["source_names"] = tuple(text for name in source_names
                                      if (text := safe_diagnostic_text(name)) is not None)
    if stage is not None:
        value["stage"] = safe_diagnostic_text(stage, limit=100)
    if group_id is not None:
        value["group_id"] = safe_diagnostic_text(group_id, limit=200)
    if run_group is not None:
        value["run_group"] = safe_diagnostic_text(run_group, limit=200)
    token = _REQUEST_CONTEXT.set(value)
    try:
        yield
    finally:
        _REQUEST_CONTEXT.reset(token)


def safe_conversion_recovery(value: object) -> dict[str, object] | None:
    """Only structural metadata for an Office export recovered by one retry."""
    if type(value) is not dict:
        return None
    proxy = RuntimeError()
    proxy.operation_diagnostic = value
    safe = operational_diagnostic(proxy, component="conversion", stage="CONVERTING")
    # Reuse the diagnostic allowlist without inventing a failure on success.
    return {key: safe[key] for key in (
        "component", "category", "stage", "source_names", "worksheet", "substep",
        "tool_path", "timeout_ms", "conversion_attempts") if key in safe}


_CONVERSION_OBSERVER: ContextVar[object] = ContextVar("ldos_conversion_recovery_observer", default=None)


@contextmanager
def conversion_recovery_observer(observer):
    token = _CONVERSION_OBSERVER.set(observer)
    try:
        yield
    finally:
        _CONVERSION_OBSERVER.reset(token)


def emit_conversion_recovery(value: dict) -> None:
    observer = _CONVERSION_OBSERVER.get()
    if callable(observer):
        try:
            observer(safe_conversion_recovery(value))
        except Exception:
            pass  # Support recording cannot undo a recovered conversion.


_STAGE_OBSERVER: ContextVar[object] = ContextVar("ldos_operation_stage_observer", default=None)
_STAGE_NAME: ContextVar[str | None] = ContextVar("ldos_operation_stage", default=None)


@contextmanager
def operation_stage_observer(observer):
    """An optional observational adapter; the persistent run remains authority."""
    if not callable(observer):
        raise TypeError("observer must be callable")
    token = _STAGE_OBSERVER.set(observer)
    try:
        yield
    finally:
        _STAGE_OBSERVER.reset(token)


def emit_operation_stage(stage: str, *, run_id: str | None = None) -> None:
    observer = _STAGE_OBSERVER.get()
    if callable(observer):
        try:
            observer(stage, run_id=run_id)
        except Exception:
            # Observability never replaces a tool, package or transaction result.
            # The adapter owns its diagnostic-write failure, not the business run.
            pass


@contextmanager
def diagnostic_stage(stage: str):
    """Measure a nested tool/render phase without changing business run state."""
    previous = _STAGE_NAME.get()
    token = _STAGE_NAME.set(stage)
    emit_operation_stage(stage)
    try:
        yield
    except Exception as error:
        attached = getattr(error, "operation_diagnostic", None)
        evidence = dict(attached) if type(attached) is dict else {}
        evidence.setdefault("stage", stage)
        error.operation_diagnostic = evidence
        raise
    finally:
        _STAGE_NAME.reset(token)
        if previous is not None:
            emit_operation_stage(previous)


_PERSISTED_ERROR_CODE_PREFIXES = (
    "INVALID_ROW_SELECTION",
    "FORMAL_IDENTITY_UNCONFIRMED",
    "FORMAL_IDENTITY_CHANGED",
    "CANDIDATE_IDENTITY_CHANGED",
    "RUN_SETTLEMENT_PENDING",
    "ROW_SELECTION_REQUIRED",
    "CANDIDATE_ACTION_NOT_AVAILABLE",
    "ROLLBACK_FAILED",
    "RECOVERY_EVIDENCE_MISSING",
    "PACKAGE_IDENTITY_CHANGED",
    "WORKSPACE_IDENTITY_INVALID",
    "HISTORY_RESTORE_FAILED",
)

# Exact-match display mapping for persisted kernel strings (never scans/replaces substrings).
# Storage writes always keep baseline values; display maps only exact whole values or anchored templates.
_PERSISTED_ERROR_DISPLAY_MAP: dict[str, str] = {
    "输出目的不能定位到独立目录。": "该输出项无法对应到独立的保存位置。",
    "候选不属于声明的目的目录。": "本次结果文件不属于预设的保存位置，无法保存。",
    "该目的没有可保存的候选。": "该输出项没有可保存的本次结果。",
    "原目的目录备份身份发生变化。": "原保存位置的备份文件在恢复前已被改动，已停止覆盖以保护现有文件。",
    "目的目录与提交前和候选版本均不一致。": "保存位置里的文件既不是保存前的原文件，也不是本次生成的结果，已保留现有文件，请先核对。",
    "该目的的既有文件已变化，保留现场。": "该输出项保存位置里原有的文件在核对后已被修改，已保留现有文件未覆盖。",
    "候选文件已变化，请恢复核对时的文件。": "本次结果文件在核对后已被修改，请先恢复为核对时的文件再保存。",
    "目的目录在交换时被修改。": "保存位置里的文件在保存过程中被其他操作修改，已停止覆盖，请先核对。",
    "请先恢复进行中的目的保存。": "有正在进行中的保存未完成，请先按页面提示恢复。",
    "请选择已就绪的输出目的。": "请至少选择一项已准备好的结果再保存。",
    "各输出目的必须使用不同目录。": "不同输出项必须对应不同的保存位置。",
    "当前候选已变化，请重新核对。": "本次结果已发生变化，请重新核对后再操作。",
    "请先恢复未完成的提交。": "请先按页面提示恢复未完成的保存。",
    "交换期间发现新的人工保存，已保留，未覆盖。": "保存过程中发现新的人工修改，已保留您的修改，未覆盖。",
    "交换期间累计登记变化，已保留，停止自动恢复。": "保存过程中累计登记发生变化，已保留现场，未自动恢复。",
    "事务期间发现新的人工修改；当前文件、原文件及备份均保留，未自动覆盖。": "保存过程中发现新的人工修改；当前文件、原文件及备份均已保留，未自动覆盖。",
    "至少选择一个已就绪的输出目的": "请至少选择一项已准备好的结果再保存。",
    "事务期间发生人工修改，原件及备份已保留；请通过工作区管理保留现场，不能自动覆盖。": "保存过程中发生了人工修改，原文件及备份均已保留；请通过工作区管理查看并核对，应用不会自动覆盖。",
    "绑定的累计工作区或安装版本已变化，请重新绑定。": "关联的数据工作区或已安装功能版本已发生变化，请重新绑定。",
    "绑定的累计工作区身份不符。": "关联的数据工作区与原记录不一致，请重新确认。",
    "历史版本校验失败；当前文件未覆盖。": "历史备份核对未通过，当前文件未被覆盖。",
    "当前文件已变化，未将人工修改冒充提交后检查点。": "当前文件已被修改，未将人工修改当作本次保存的备份版本。",
    "提交后备份来源已变化，已保存结果不回滚，请保留现场核对。": "保存后的备份来源文件已发生变化，不会撤回已保存的结果，请保留当前文件并核对。",
    "受保护版本校验失败，保留当前报表并停止轮换": "受保护的历史备份核对未通过，已保留当前报表并停止更新备份",
    "受保护版本校验失败": "受保护的历史备份核对未通过",
    "旧版Excel缺少已校验转换副本": "旧版Excel缺少已核对的转换副本",
}
_USER_FAILURE_EXACT_DISPLAY_MAP: dict[str, str] = {
    "文件转换等待超时。可以重新处理；若仍失败，请从技术维护下载本次诊断。": "文件转换等待超时。可以重新处理；若仍失败，请到技术维护下载本次处理记录。",
    "有输入文件无法读取或格式不符。请先确认文件能正常打开，必要时另存为页面要求的格式后重试；仍失败可从技术维护下载诊断。": "有输入文件无法读取或格式不符。请先确认文件能正常打开，必要时另存为页面要求的格式后重试；仍失败可到技术维护下载处理记录。",
    "结果保存或恢复没有完成。请按页面提示恢复；需要帮助时可从技术维护下载诊断。": "结果保存或恢复没有完成。请按页面提示恢复；需要帮助时可到技术维护下载处理记录。",
    "本次识别结果未通过核对。请查看当前功能的具体提示；如文件内容无误，请从技术维护下载诊断并联系维护人员。": "本次识别结果未通过核对。请查看当前功能的具体提示；如文件内容无误，请到技术维护下载处理记录并联系维护人员。",
    "本次操作没有完成。请从技术维护下载本次诊断，交给维护人员处理。": "本次操作没有完成。请到技术维护下载本次处理记录，交给维护人员处理。",
}
_PERSISTED_EXACT_DISPLAY_MAP: dict[str, str] = {
    **_PERSISTED_ERROR_DISPLAY_MAP,
    "已保存的目的继续有效。部分正式文件仍被占用，释放后自动完成整批核对。": "已保存的结果继续有效。部分正式文件仍被其他程序占用，关闭占用后会自动完成最终核对。",
}

_PERSISTED_CODED_ERROR_RE = re.compile(
    r"\A(?:" + "|".join(_PERSISTED_ERROR_CODE_PREFIXES) + r"):\s+([^\r\n]+)\Z"
)
_SAVED_PURPOSE_MODIFIED_RE = re.compile(
    r"\A(?:FORMAL_IDENTITY_CHANGED:\s+)?已保存目的 ([^\r\n]+?) 被修改，请核对。\Z"
)
_PURPOSE_RECOVERY_NEEDED_RE = re.compile(r"\A原目的目录需要恢复：([^\r\n]+)\Z")
_PURPOSE_RECOVERY_PENDING_RE = re.compile(r"\A恢复待处理：([^\r\n]+)\Z")


def _map_exact_kernel_error(text: str) -> str:
    """Exact-match a single kernel error sentence (optional PhaseBError code prefix) or saved-purpose template."""
    exact = _PERSISTED_EXACT_DISPLAY_MAP.get(text)
    if exact is not None:
        return exact
    coded_match = _PERSISTED_CODED_ERROR_RE.fullmatch(text)
    if coded_match is not None:
        inner = coded_match.group(1)
        mapped = _PERSISTED_ERROR_DISPLAY_MAP.get(inner)
        if mapped is not None:
            return mapped
    modified_match = _SAVED_PURPOSE_MODIFIED_RE.fullmatch(text)
    if modified_match is not None:
        return f"已保存的“{modified_match.group(1)}”在保存后被修改，请先核对。"
    return text


def display_persisted_text(text: str | None) -> str:
    """Exact-value / fullmatch-only display mapping for single shared-app persisted kernel fields."""
    if not text:
        return ""
    mapped = _map_exact_kernel_error(text)
    if mapped != text:
        return mapped
    recovery_match = _PURPOSE_RECOVERY_NEEDED_RE.fullmatch(text)
    if recovery_match is not None:
        inner = recovery_match.group(1)
        return f"原保存位置需要恢复：{_map_exact_kernel_error(inner)}"
    pending_match = _PURPOSE_RECOVERY_PENDING_RE.fullmatch(text)
    if pending_match is not None:
        inner = pending_match.group(1)
        mapped_inner = _map_exact_kernel_error(inner)
        if mapped_inner != inner:
            return f"恢复待处理：{mapped_inner}"
    from local_doc_output.ai_structuring import display_safe_failure_text
    return display_safe_failure_text(text)


def input_file_message(value: dict) -> str:
    name = (value.get("source_names") or ["输入文件"])[0]
    label = value.get("material_label") or "输入材料"
    original = value.get("original_name")
    previous = f"（原名 {original}）" if original and original != name else ""
    action = ("请修正后另存，再重新选择。" if value.get("external_source") else
              "不需要时，请在“检查工作区 → 输入文件夹 → 打开”里删除这份副本；需要时，请修正后另存，再导入或手动添加。")
    return f"{label}：《{name}》{previous}未能处理：{input_file_reason(value['category'])}，本次没有使用这份文件。{action}"


def persisted_user_failure_message(diagnostic: dict | None) -> str:
    """Baseline persisted user failure wording for disk reports (user_feedback.json / user_detail.txt)."""
    value = diagnostic if isinstance(diagnostic, dict) else {}
    if value.get("responsibility") == "input" and value.get("category") in (
            "worksheet_page_limit", "external_data", "invalid_document"):
        return input_file_message(value)
    code = str(value.get("code", ""))
    component = value.get("component")
    chains = _safe_chain_rows(value.get("exception_chain"))
    attempts = value.get("attempts", [])
    # The last failure determines the next user action. Earlier fallback reasons
    # remain in the technical diagnostic, but must not mislabel the final error.
    if isinstance(attempts, list) and attempts and isinstance(attempts[-1], dict):
        chains = _safe_chain_rows(attempts[-1].get("exception_chain")) or chains
        value = dict(value, category=attempts[-1].get("outcome", value.get("category")))
    types = {row.get("exception_type") for row in chains}
    statuses = {row.get("status_code") for row in chains}
    codes = {code, *(row.get("code") for row in chains)}
    if component == "provider" or code.startswith("PROVIDER_"):
        if types & {"TimeoutError", "SocketTimeout"}:
            return "智能服务等待超时。请稍后重试，或在设置中更换模型、调整等待时间。无需因此修改输入文件。"
        if statuses & {401, 403} or code == "PROVIDER_CONFIG_INVALID":
            return "智能服务配置无法使用。请到设置中检查服务地址、模型名称和密钥。"
        if 429 in statuses:
            return "智能服务暂时限制了请求。请稍后重试，或在设置中降低同时处理数量。"
        if value.get("category") == "response" or codes & {"PROVIDER_INCOMPLETE", "PROVIDER_RESPONSE_INVALID", "PROVIDER_USAGE_INVALID", "PROVIDER_MODEL_MISMATCH"}:
            return "智能服务未返回完整可用的结果。请重试或在设置中选择其他可用模型；无需修改输入文件。"
        return "智能服务连接中断或请求未完成。请稍后重试；无需修改输入文件。"
    if "WORKSHEET_SELECTION_UNSUPPORTED" in codes:
        return "当前 LibreOffice 无法正确读取这份多工作表文件。请在设置中更新 LibreOffice 或选择较新版本后重试，无需修改输入文件。"
    if component == "conversion" or code == "VISUAL_SOURCE_INVALID":
        if "TimeoutExpired" in types:
            return "文件转换等待超时。可以重新处理；若仍失败，请到技术维护下载本次处理记录。"
        return "文件转换没有完成。请到设置中确认转换工具已就绪，并关闭正在占用这些文件的程序后重试。"
    if codes & {"MATERIAL_TYPE_UNSUPPORTED", "MATERIAL_TYPE_MISMATCH", "UNREADABLE_MATERIAL"} and component != "conversion":
        return "有输入文件无法读取或格式不符。请先确认文件能正常打开，必要时另存为页面要求的格式后重试；仍失败可到技术维护下载处理记录。"
    if component == "material_io":
        return "文件未能读取或保存。请确认文件已复制完成、没有被占用，且保存文件夹可以使用。"
    if component == "transaction":
        return "结果保存或恢复没有完成。请按页面提示恢复；需要帮助时可到技术维护下载处理记录。"
    if component == "package" or code in {"STRUCTURE_INVALID", "NUMERIC_SOURCE_CONFLICT"}:
        return "本次识别结果未通过核对。请查看当前功能的具体提示；如文件内容无误，请到技术维护下载处理记录并联系维护人员。"
    return "本次操作没有完成。请到技术维护下载本次处理记录，交给维护人员处理。"


def user_failure_message(diagnostic: dict | None) -> str:
    """Common failures belong to the runtime; package business copy is separate."""
    message = persisted_user_failure_message(diagnostic)
    return _USER_FAILURE_EXACT_DISPLAY_MAP.get(message, message)
