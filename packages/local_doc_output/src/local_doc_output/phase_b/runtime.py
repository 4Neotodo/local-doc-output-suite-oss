"""One persistent Phase B run entry for both supported lifecycles."""

from __future__ import annotations

import hashlib
import os
import shutil
import stat
import uuid
import time
from threading import Event, Lock, Thread
from collections.abc import Callable, Mapping
from contextvars import copy_context
from dataclasses import dataclass, replace
from enum import Enum
from pathlib import Path
from typing import Protocol, runtime_checkable

from openpyxl import load_workbook

from local_doc_output.ai_structuring import (
    AI_TEXT_GENERATION_CAPABILITY,
    AITextRequest,
    AITextResponse,
    AITextService,
    SafeFailureDiagnostic,
    safe_failure_diagnostic,
    diagnostic_from_value,
)

from .canonical_json import parse_strict_json, stable_json_bytes, stable_json_identity
from .errors import (
    PhaseBError, RunContractError, RunInputCancelled, StableJsonError, WorkspaceContractError,
    operational_diagnostic, exception_chain, elapsed_milliseconds, emit_operation_stage,
)
from .manifest import DeliverableDeclaration, PhaseBManifest
from .materials import MaterialSnapshot
from .packages import ActivePackage, PhaseBPackageManager, validate_package_relative_path
from .workspaces import (
    WorkspaceLayout,
    _has_any_candidate_dir,
    _is_link_or_junction,
    _is_valid_candidate_dir_name,
    atomic_write_json,
    cleanup_residual_candidates,
    ensure_contained,
    ensure_regular_file,
    exclusive_write_json,
    is_workspace_stable_idle,
    read_stable_json,
    regular_tree_files,
    replace_directory,
    replace_file,
    validate_workspace,
    workspace_mutation_lock,
)


MULTI_FILE_DELIVERABLES_CAPABILITY = "outputs.multiple-files-per-deliverable"
RELATIVE_DIRECTORIES_CAPABILITY = "outputs.relative-directories"

RUN_SCHEMA = "phase-b-run:v1"
SETTLEMENT_SCHEMA = "phase-b-run-settlement:v1"
HISTORY_SCHEMA = "phase-b-run-history:v1"


class RunState(str, Enum):
    IDLE = "IDLE"
    PREPARING = "PREPARING"
    EXECUTING = "EXECUTING"
    VALIDATING = "VALIDATING"
    AWAITING_COMMIT = "AWAITING_COMMIT"
    COMMITTING = "COMMITTING"
    SUCCEEDED = "SUCCEEDED"
    FAILED = "FAILED"
    RECOVERING = "RECOVERING"


_ALLOWED_TRANSITIONS = {
    RunState.IDLE: frozenset({RunState.PREPARING}),
    RunState.PREPARING: frozenset({RunState.EXECUTING, RunState.FAILED}),
    RunState.EXECUTING: frozenset({RunState.VALIDATING, RunState.FAILED}),
    RunState.VALIDATING: frozenset(
        {RunState.AWAITING_COMMIT, RunState.FAILED}
    ),
    RunState.AWAITING_COMMIT: frozenset(
        {RunState.COMMITTING, RunState.IDLE, RunState.FAILED}
    ),
    RunState.COMMITTING: frozenset({RunState.SUCCEEDED, RunState.FAILED}),
    RunState.SUCCEEDED: frozenset({RunState.IDLE}),
    RunState.FAILED: frozenset(
        {RunState.PREPARING, RunState.RECOVERING, RunState.IDLE}
    ),
    RunState.RECOVERING: frozenset({RunState.IDLE, RunState.FAILED}),
}


def validate_run_transition(current: RunState, target: RunState) -> None:
    if not isinstance(current, RunState) or not isinstance(target, RunState):
        raise TypeError("current and target must be RunState values")
    if target not in _ALLOWED_TRANSITIONS[current]:
        raise RunContractError(
            "ILLEGAL_RUN_TRANSITION",
            f"{current.value} cannot transition to {target.value}",
        )


@dataclass(frozen=True, slots=True)
class RunAuthorization:
    provider_call_budget: int
    config_identity: str

    def __post_init__(self) -> None:
        if type(self.provider_call_budget) is not int or self.provider_call_budget < 0:
            raise TypeError("provider_call_budget must be a non-negative integer")
        if not isinstance(self.config_identity, str) or not self.config_identity:
            raise ValueError("config_identity must be a non-empty string")


@dataclass(frozen=True, slots=True)
class KernelServiceBundle:
    capabilities: frozenset[str]
    services: Mapping[str, object]

    def __post_init__(self) -> None:
        if type(self.capabilities) is not frozenset or any(
            type(item) is not str or not item for item in self.capabilities
        ):
            raise TypeError("capabilities must be a frozenset of non-empty strings")
        if not isinstance(self.services, Mapping):
            raise TypeError("services must be a mapping")


_PUBLIC_HOLIDAY_SEARCH = "public.holidays.search"
_STOP_REQUESTED = "run.stop-requested"


class BudgetedAITextService:
    """Enforce the run-owned external Provider budget around one AI service."""

    def __init__(self, service: AITextService, provider_call_budget: int, stop_requested=None) -> None:
        if not isinstance(service, AITextService):
            raise RunContractError(
                "KERNEL_SERVICE_INVALID",
                "ai.text.generate does not satisfy AITextService",
            )
        if type(provider_call_budget) is not int or provider_call_budget < 0:
            raise TypeError("provider_call_budget must be a non-negative integer")
        raw_cost = getattr(service, "provider_call_cost", 1)
        if type(raw_cost) is not int or raw_cost not in {0, 1}:
            raise RunContractError(
                "KERNEL_SERVICE_INVALID",
                "AI service provider_call_cost must be zero or one",
            )
        self._service = service
        self._accounting_lock = Lock()
        self.provider_call_budget = provider_call_budget
        self.provider_call_cost = raw_cost
        self.provider_calls_used = 0
        self.invocations = 0
        self.capabilities = service.capabilities
        self.public_search: BudgetedPublicHolidaySearch | None = None
        self._stop_requested = stop_requested

    def _reserve_call(self) -> None:
        self._reserve_external_call(self.provider_call_cost)

    def _reserve_external_call(self, cost: int) -> None:
        # Reserve before transport. Neither this lock nor the invocation counter
        # encloses network I/O; primary and fallback both consume actual calls.
        with self._accounting_lock:
            projected = self.provider_calls_used + cost
            if projected > self.provider_call_budget:
                raise RunContractError(
                    "PROVIDER_CALL_BUDGET_EXHAUSTED",
                    "the authorized Provider call budget is exhausted",
                )
            self.provider_calls_used = projected

    def operational_snapshot(self) -> dict[str, object]:
        with self._accounting_lock:
            counters = {"provider_call_budget": self.provider_call_budget,
                        "provider_calls_used": self.provider_calls_used,
                        "invocations": self.invocations}
        # Never acquire an adapter lock while holding the kernel counter lock:
        # the adapter calls the reservation callback in the opposite direction.
        snapshot = getattr(self._service, "operational_snapshot", None)
        detail = snapshot() if callable(snapshot) else {}
        if self.public_search is not None:
            detail = {**detail, "public_search": self.public_search.operational_snapshot()}
        return {**detail, **counters}

    def generate_text(self, request: AITextRequest) -> AITextResponse:
        stop = self._stop_requested
        if stop is None:
            return self._generate(request)
        if stop():
            raise RunInputCancelled("the user stopped this run")
        # A blocked read cannot be interrupted from outside. The request runs on
        # its own daemon thread, so stopping leaves it behind instead of waiting
        # minutes for an answer nobody will use.
        outcome: dict[str, object] = {}
        finished = Event()
        context = copy_context()

        def work() -> None:
            try:
                outcome["value"] = context.run(self._generate, request)
            except BaseException as exc:
                outcome["error"] = exc
            finally:
                finished.set()

        Thread(target=work, name="ldos-model-request", daemon=True).start()
        while not finished.wait(0.5):
            if stop():
                raise RunInputCancelled("the user stopped this run")
        if "error" in outcome:
            raise outcome["error"]
        return outcome["value"]

    def _generate(self, request: AITextRequest) -> AITextResponse:
        accounted = getattr(self._service, "generate_text_with_call_accounting", None)
        if callable(accounted):
            with self._accounting_lock:
                if self.provider_calls_used + self.provider_call_cost > self.provider_call_budget:
                    raise RunContractError(
                        "PROVIDER_CALL_BUDGET_EXHAUSTED",
                        "the authorized Provider call budget is exhausted",
                    )
                self.invocations += 1
            # Each physical primary/fallback request still reserves atomically.
            return accounted(request, self._reserve_call)
        self._reserve_call()
        with self._accounting_lock:
            self.invocations += 1
        return self._service.generate_text(request)


def _execution_diagnostics(service, started, execution_started, validation_started):
    """Measurements alongside the existing report, never a second run state."""
    now = time.monotonic()
    timings = {"kernel_total_ms": elapsed_milliseconds(now - started),
               "preparing_ms": elapsed_milliseconds((execution_started or now) - started),
               "execution_ms": None if execution_started is None else elapsed_milliseconds(
                   (validation_started or now) - execution_started),
               "validation_ms": None if validation_started is None else elapsed_milliseconds(now - validation_started)}
    # Package execute() must have joined its owned futures before returning or
    # raising. Snapshot after that boundary includes successful in-flight calls.
    try:
        provider = None if service is None else service.operational_snapshot()
    except Exception:
        provider = {"observation_unavailable": True}
    return {"timings": timings, "provider": provider}


class BudgetedPublicHolidaySearch:
    """Share physical-request reservations with the run's existing AI budget."""

    def __init__(self, service, budget: BudgetedAITextService) -> None:
        self._service = service
        self._budget = budget
        self._cost = getattr(service, "provider_call_cost", 1)
        if type(self._cost) is not int or self._cost not in {0, 1}:
            raise RunContractError("KERNEL_SERVICE_INVALID", "invalid search call cost")
        if not callable(getattr(service, "search_year_with_call_accounting", None)):
            raise RunContractError("KERNEL_SERVICE_INVALID", "invalid public holiday search service")

    def search_year(self, year: int):
        return self._service.search_year_with_call_accounting(
            year, lambda: self._budget._reserve_external_call(self._cost)
        )

    def operational_snapshot(self) -> dict[str, object]:
        snapshot = getattr(self._service, "operational_snapshot", None)
        return snapshot() if callable(snapshot) else {}


def _budget_services(
    services: KernelServiceBundle,
    authorization: RunAuthorization,
) -> tuple[KernelServiceBundle, BudgetedAITextService | None]:
    if AI_TEXT_GENERATION_CAPABILITY not in services.capabilities:
        if _PUBLIC_HOLIDAY_SEARCH in services.services:
            raise RunContractError("KERNEL_SERVICE_INVALID", "public search requires a shared AI request budget")
        return services, None
    raw_service = services.services.get(AI_TEXT_GENERATION_CAPABILITY)
    if raw_service is None:
        raise RunContractError(
            "KERNEL_SERVICE_MISSING",
            "ai.text.generate capability has no injected service",
        )
    budgeted = BudgetedAITextService(raw_service, authorization.provider_call_budget,
                                     services.services.get(_STOP_REQUESTED))
    values = dict(services.services)
    values[AI_TEXT_GENERATION_CAPABILITY] = budgeted
    if _PUBLIC_HOLIDAY_SEARCH in values:
        search = BudgetedPublicHolidaySearch(values[_PUBLIC_HOLIDAY_SEARCH], budgeted)
        values[_PUBLIC_HOLIDAY_SEARCH] = search
        budgeted.public_search = search
    return KernelServiceBundle(services.capabilities, values), budgeted


@dataclass(frozen=True, slots=True)
class CandidateArtifact:
    deliverable_id: str
    path: Path


@dataclass(frozen=True, slots=True)
class PackageExecutionResult:
    artifacts: tuple[CandidateArtifact, ...]
    state_value: dict[str, object] | None
    user_summary: str
    user_detail: str
    machine_diagnostics: dict[str, object]


def _optional_notice_fallback(diagnostics: object) -> object:
    """Drop only noncanonical optional notices; retain all other contract checks."""
    if type(diagnostics) is not dict:
        return diagnostics
    retained = dict(diagnostics)
    scopes = [retained]
    feedback = retained.get("run_feedback")
    if type(feedback) is dict:
        retained["run_feedback"] = dict(feedback)
        scopes.append(retained["run_feedback"])
    for scope in scopes:
        if "user_notices" not in scope:
            continue
        try:
            stable_json_bytes(scope["user_notices"])
        except StableJsonError:
            # The original user_detail remains available as the display fallback.
            del scope["user_notices"]
    return retained


def _with_package_feedback(runner: object, result: PackageExecutionResult) -> PackageExecutionResult:
    """An additive report hook; old packages keep their unchanged result contract."""
    if isinstance(result, PackageExecutionResult):
        result = replace(result, machine_diagnostics=_optional_notice_fallback(result.machine_diagnostics))
    callback = getattr(runner, "run_feedback", None)
    if callback is None or not isinstance(result, PackageExecutionResult):
        return result
    if not callable(callback):
        raise RunContractError("PACKAGE_FEEDBACK_INVALID", "run_feedback must be callable")
    feedback = callback()
    if (type(feedback) is not dict or set(feedback) != {"user_detail", "machine_diagnostics"}
            or type(feedback["user_detail"]) is not str
            or type(feedback["machine_diagnostics"]) is not dict):
        raise RunContractError("PACKAGE_FEEDBACK_INVALID", "run_feedback must contain report text and metadata")
    feedback_diagnostics = _optional_notice_fallback(feedback["machine_diagnostics"])
    stable_json_bytes(feedback_diagnostics)
    return replace(result,
        user_detail=result.user_detail + ("\n" + feedback["user_detail"] if feedback["user_detail"] else ""),
        machine_diagnostics={**result.machine_diagnostics, "run_feedback": feedback_diagnostics})


@dataclass(frozen=True, slots=True)
class PackageRunContext:
    run_id: str
    manifest: PhaseBManifest
    workspace: WorkspaceLayout
    candidate_directory: Path
    material_snapshots: tuple[MaterialSnapshot, ...]
    services: KernelServiceBundle
    authorization: RunAuthorization
    current_state: dict[str, object] | None


@runtime_checkable
class PackageRunner(Protocol):
    def execute(self, context: PackageRunContext) -> PackageExecutionResult:
        """Execute package-owned business logic through injected kernel services."""


@dataclass(frozen=True, slots=True)
class _RunnerBinding:
    runner: PackageRunner
    package_identity: str
    manifest_identity: str
    workspace_id: str
    entrypoint: str
    entrypoint_sha256: str
    binding_kind: str

    def as_dict(self) -> dict[str, object]:
        return {
            "package_identity": self.package_identity,
            "manifest_identity": self.manifest_identity,
            "workspace_id": self.workspace_id,
            "entrypoint": self.entrypoint,
            "entrypoint_sha256": self.entrypoint_sha256,
            "binding_kind": self.binding_kind,
        }


@dataclass(frozen=True, slots=True)
class RunSnapshot:
    run_id: str
    state: RunState
    package_id: str
    workspace_id: str
    candidate_artifacts: tuple[CandidateArtifact, ...]


def _sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        while chunk := stream.read(1024 * 1024):
            digest.update(chunk)
    return digest.hexdigest()


def _safe_remove_tree(path: Path, root: Path) -> None:
    if not path.exists():
        return
    ensure_contained(root, path, must_exist=True)
    if path.is_symlink() or not path.is_dir():
        raise RunContractError(
            "RUN_PATH_INVALID",
            f"refusing to remove indirect run path {path.name!r}",
        )
    shutil.rmtree(path)


def _cleanup_residual_candidates(layout: WorkspaceLayout) -> tuple[Path, ...]:
    """Best-effort delete recorded residual candidate dirs for settled runs.

    Caller must hold workspace_mutation_lock(layout). Never raises or blocks
    any user action.
    """
    return cleanup_residual_candidates(layout, remove_tree=_safe_remove_tree)


def _transaction_paths(layout: WorkspaceLayout, run_id: str) -> tuple[Path, ...]:
    """Return the exact commit paths owned by one run."""

    return (
        layout.outputs / f".next-{run_id}",
        layout.outputs / f".previous-{run_id}",
        layout.state_current.parent / f".next-{run_id}",
        layout.state_current.parent / f".previous-{run_id}",
    )


def _restore_paths(layout: WorkspaceLayout, run_id: str) -> tuple[Path, Path]:
    """Return deterministic restore staging paths for outputs and state."""

    return (
        layout.outputs / f".restore-{run_id}-outputs",
        layout.state_current.parent / f".restore-{run_id}-state",
    )


def _run_owned_paths(layout: WorkspaceLayout, run_id: str) -> tuple[Path, ...]:
    return _transaction_paths(layout, run_id) + _restore_paths(layout, run_id)


def _existing_paths(paths: tuple[Path, ...] | list[Path]) -> list[Path]:
    return [path for path in paths if path.exists() or path.is_symlink()]


def _record_unresolved_paths(
    record: dict[str, object],
    paths: tuple[Path, ...] | list[Path],
) -> None:
    """Merge exact residual paths into the active run authority."""

    values = record.get("unresolved_owned_paths", [])
    if type(values) is not list or any(type(value) is not str for value in values):
        raise RunContractError(
            "INVALID_RUN_RECORD",
            "owned cleanup paths are invalid",
        )
    candidates = [Path(value) for value in values] + list(paths)
    unresolved = {str(path) for path in _existing_paths(candidates)}
    record["unresolved_owned_paths"] = sorted(unresolved)
    record["cleanup_required"] = bool(unresolved)


def _remove_owned_paths(layout: WorkspaceLayout, paths: list[Path]) -> list[Path]:
    """Best-effort remove exact owned directories and return every residual."""

    for path in paths:
        if not path.exists() and not path.is_symlink():
            continue
        try:
            _safe_remove_tree(path, layout.root)
        except Exception:
            # The caller persists the exact residual path and keeps the active
            # claim.  Do not hide the residual with ignore_errors semantics.
            pass
    return _existing_paths(paths)


def _assert_settlement_cleanup_resolved(
    layout: WorkspaceLayout,
    record: dict[str, object],
) -> None:
    """Prevent IDLE/claim release while this run still owns temp paths."""

    run_id = record.get("run_id")
    if type(run_id) is not str:
        raise RunContractError("INVALID_RUN_RECORD", "run record has no run_id")
    if (
        record.get("cleanup_required") is not False
        or record.get("unresolved_owned_paths") != []
        or _existing_paths(list(_run_owned_paths(layout, run_id)))
    ):
        raise RunContractError(
            "RUN_SETTLEMENT_PENDING",
            "owned transaction cleanup is unresolved; active authority is retained",
        )


def _load_state(layout: WorkspaceLayout) -> dict[str, object] | None:
    state_path = layout.state_current / "current_state.json"
    if not state_path.exists():
        return None
    return read_stable_json(state_path, root=layout.root)


def _formal_identity_payload(
    outputs: list[dict[str, object]],
    state_identity: dict[str, object] | None,
) -> dict[str, object]:
    ordered_outputs = sorted(outputs, key=lambda item: str(item["filename"]))
    identity: dict[str, object] = {
        "outputs": ordered_outputs,
        "state": state_identity,
    }
    _, identity["identity_sha256"] = stable_json_identity(identity)
    return identity


def _assert_formal_unchanged(layout, before):
    actual = _formal_identity(layout, expected_state=before["state"])
    if actual == before:
        return
    previous = {item["filename"]: item for item in before["outputs"]}
    current = {item["filename"]: item for item in actual["outputs"]}
    changed = sorted(name for name in previous.keys() | current.keys()
                     if previous.get(name) != current.get(name))
    if actual["state"] != before["state"]:
        changed.append("state/current/current_state.json")
    error = RunContractError("FORMAL_IDENTITY_CHANGED", "当前文件已变化，未覆盖。")
    error.changed_formal_paths = tuple(changed)
    error.operation_diagnostic = {"component": "transaction", "source_names": changed}
    raise error


def _formal_identity(
    layout: WorkspaceLayout,
    *,
    expected_state: dict[str, object] | None = None,
    require_valid_state: bool = True,
) -> dict[str, object]:
    outputs: list[dict[str, object]] = []
    current_outputs = layout.formal_output_current
    if current_outputs.exists():
        ensure_contained(layout.root, current_outputs, must_exist=True)
        if current_outputs.is_symlink() or not current_outputs.is_dir():
            raise RunContractError(
                "FORMAL_IDENTITY_UNCONFIRMED",
                "formal output current path is invalid",
            )
        try:
            files = regular_tree_files(layout.root, current_outputs)
        except WorkspaceContractError as exc:
            raise RunContractError("FORMAL_IDENTITY_UNCONFIRMED", "formal output set contains an indirect entry") from exc
        for path in files:
            outputs.append(
                {
                    "filename": validate_package_relative_path(path.relative_to(current_outputs.resolve()).as_posix()),
                    "size_bytes": path.stat().st_size,
                    "sha256": _sha256_file(path),
                }
            )
    state_path = layout.state_current / "current_state.json"
    state_identity: dict[str, object] | None = None
    if state_path.exists() or state_path.is_symlink():
        ensure_regular_file(layout.root, state_path, must_exist=True)
        raw = state_path.read_bytes()
        state_identity = {
            "filename": "current_state.json",
            "size_bytes": len(raw),
            "sha256": hashlib.sha256(raw).hexdigest(),
        }
        if require_valid_state and state_identity != expected_state:
            value = read_stable_json(state_path, root=layout.root)
            data, _ = stable_json_identity(value)
            if raw != data:
                raise RunContractError(
                    "FORMAL_IDENTITY_UNCONFIRMED",
                    "formal state bytes are not canonical",
                )
    return _formal_identity_payload(outputs, state_identity)


def _expected_candidate_formal_identity(
    active: ActivePackage,
    record: dict[str, object],
) -> dict[str, object]:
    artifacts = record.get("candidate_artifacts")
    before = record.get("formal_identity_before")
    if type(artifacts) is not list or type(before) is not dict:
        raise RunContractError(
            "INVALID_RUN_RECORD",
            "candidate/formal identity record is invalid",
        )
    outputs: list[dict[str, object]] = []
    for item in artifacts:
        if type(item) is not dict:
            raise RunContractError(
                "INVALID_RUN_RECORD",
                "candidate artifact identity is invalid",
            )
        if item.get("formal") is not True:
            continue
        filename = item.get("filename")
        size_bytes = item.get("size_bytes")
        sha256 = item.get("sha256")
        if (
            type(filename) is not str
            or not filename
            or type(size_bytes) is not int
            or size_bytes <= 0
            or type(sha256) is not str
        ):
            raise RunContractError(
                "INVALID_RUN_RECORD",
                "candidate formal identity is invalid",
            )
        outputs.append(
            {
                "filename": filename,
                "size_bytes": size_bytes,
                "sha256": sha256,
            }
        )
    if active.manifest.lifecycle_mode == "cumulative_update":
        state = record.get("candidate_state")
        if type(state) is not dict:
            raise RunContractError(
                "INVALID_RUN_RECORD",
                "candidate state identity is invalid",
            )
        state_identity: dict[str, object] | None = {
            "filename": "current_state.json",
            "size_bytes": state.get("size_bytes"),
            "sha256": state.get("sha256"),
        }
        if (
            type(state_identity["size_bytes"]) is not int
            or state_identity["size_bytes"] <= 0
            or type(state_identity["sha256"]) is not str
        ):
            raise RunContractError(
                "INVALID_RUN_RECORD",
                "candidate state identity is invalid",
            )
    else:
        previous_state = before.get("state")
        if previous_state is not None and type(previous_state) is not dict:
            raise RunContractError(
                "INVALID_RUN_RECORD",
                "prior state identity is invalid",
            )
        state_identity = previous_state
    outputs.extend(record.get("preserved_outputs", ()))
    return _formal_identity_payload(outputs, state_identity)


def _workspace_id(active: ActivePackage) -> str:
    value = read_stable_json(
        active.workspace.workspace_record,
        root=active.workspace.root,
    )
    workspace_id = value.get("workspace_id")
    if type(workspace_id) is not str or not workspace_id:
        raise RunContractError(
            "WORKSPACE_IDENTITY_INVALID",
            "workspace record has no valid workspace_id",
        )
    return workspace_id


def _record_path(layout: WorkspaceLayout, run_id: str) -> Path:
    return layout.run_root(run_id) / "run.json"


def _write_run(layout: WorkspaceLayout, record: dict[str, object]) -> None:
    """Replace the sole mutable active-run authority for an existing claim."""

    run_id = record.get("run_id")
    if type(run_id) is not str:
        raise RunContractError("INVALID_RUN_RECORD", "run record has no run_id")
    try:
        active = read_stable_json(layout.active_run_record, root=layout.root)
    except WorkspaceContractError as exc:
        raise RunContractError("ACTIVE_RUN_CLAIM_LOST", exc.detail) from exc
    if active.get("run_id") != run_id:
        raise RunContractError(
            "ACTIVE_RUN_CLAIM_LOST",
            "active run authority belongs to another run",
        )
    atomic_write_json(layout.active_run_record, record, root=layout.root)


def _claim_initial_run(
    layout: WorkspaceLayout,
    record: dict[str, object],
) -> None:
    """Claim the workspace first, then persist a bootstrap mirror or clean up."""

    run_id = record.get("run_id")
    if type(run_id) is not str:
        raise RunContractError("INVALID_RUN_RECORD", "run record has no run_id")
    run_root = layout.run_root(run_id)
    try:
        exclusive_write_json(
            layout.active_run_record,
            record,
            root=layout.root,
        )
    except WorkspaceContractError as exc:
        if exc.code == "STATE_PATH_ALREADY_EXISTS":
            raise RunContractError(
                "ACTIVE_RUN_EXISTS",
                "the workspace already has an active run",
            ) from exc
        raise RunContractError("RUN_INITIALIZATION_FAILED", exc.detail) from exc
    try:
        atomic_write_json(_record_path(layout, run_id), record, root=layout.root)
    except Exception as exc:
        try:
            active = read_stable_json(layout.active_run_record, root=layout.root)
            if active.get("run_id") == run_id:
                layout.active_run_record.unlink()
        finally:
            if run_root.exists() and not run_root.is_symlink():
                _safe_remove_tree(run_root, layout.root)
        raise RunContractError(
            "RUN_INITIALIZATION_FAILED",
            "initial run metadata could not be persisted atomically",
        ) from exc


def _unlink_active_claim(layout: WorkspaceLayout, run_id: str) -> None:
    active = read_stable_json(layout.active_run_record, root=layout.root)
    if active.get("run_id") != run_id:
        raise RunContractError(
            "ACTIVE_RUN_CLAIM_LOST",
            "cannot release another run's active authority",
        )
    ensure_regular_file(layout.root, layout.active_run_record, must_exist=True)
    try:
        layout.active_run_record.unlink(missing_ok=False)
    except OSError as exc:
        raise RunContractError(
            "ACTIVE_CLAIM_RELEASE_FAILED",
            "active run authority could not be released",
        ) from exc


def _transition(record: dict[str, object], target: RunState) -> None:
    try:
        current = RunState(record["state"])
    except (KeyError, ValueError) as exc:
        raise RunContractError("INVALID_RUN_RECORD", "run state is invalid") from exc
    validate_run_transition(current, target)
    history = record.get("state_history")
    if type(history) is not list:
        raise RunContractError("INVALID_RUN_RECORD", "state history is invalid")
    history.append(target.value)
    record["state"] = target.value
    emit_operation_stage(target.value, run_id=record.get("run_id"))


def _snapshots_payload(
    active: ActivePackage,
    snapshots: tuple[MaterialSnapshot, ...],
) -> list[dict[str, object]]:
    if type(snapshots) is not tuple:
        raise RunContractError(
            "INVALID_MATERIAL_SET",
            "material_snapshots must be a tuple",
        )
    by_id: dict[str, list[MaterialSnapshot]] = {}
    for index, snapshot in enumerate(snapshots):
        if not isinstance(snapshot, MaterialSnapshot):
            raise RunContractError(
                "INVALID_MATERIAL_SET",
                f"material_snapshots[{index}] is invalid",
            )
        try:
            declaration = active.manifest.material(snapshot.material_id)
        except KeyError as exc:
            raise RunContractError(
                "INVALID_MATERIAL_SET",
                f"undeclared material_id {snapshot.material_id!r}",
            ) from exc
        if snapshot.role != declaration.role or snapshot.media_type not in declaration.media_types:
            raise RunContractError(
                "INVALID_MATERIAL_SET",
                f"snapshot {snapshot.material_id!r} does not match its declaration",
            )
        try:
            ensure_contained(
                active.workspace.root,
                snapshot.snapshot_path,
                must_exist=True,
            )
        except WorkspaceContractError as exc:
            raise RunContractError(
                "INVALID_MATERIAL_SET",
                "snapshot is outside the active workspace",
            ) from exc
        if snapshot.snapshot_path.is_symlink() or not snapshot.snapshot_path.is_file():
            raise RunContractError(
                "INVALID_MATERIAL_SET",
                "snapshot is not a regular file",
            )
        if (
            snapshot.snapshot_path.stat().st_size != snapshot.size_bytes
            or _sha256_file(snapshot.snapshot_path) != snapshot.sha256
        ):
            raise RunContractError(
                "INVALID_MATERIAL_SET",
                "snapshot identity changed after ingress",
            )
        by_id.setdefault(snapshot.material_id, []).append(snapshot)
    for declaration in active.manifest.materials:
        count = len(by_id.get(declaration.material_id, []))
        if count < declaration.min_count or (
            declaration.max_count is not None and count > declaration.max_count
        ):
            raise RunContractError(
                "INVALID_MATERIAL_COUNT",
                f"material {declaration.material_id!r} count {count} is outside its contract",
            )
    return [
        {
            "material_id": item.material_id,
            "role": item.role,
            "source_name": item.source_name,
            "media_type": item.media_type,
            "size_bytes": item.size_bytes,
            "sha256": item.sha256,
            "snapshot_path": str(item.snapshot_path),
            **({"operation_diagnostic": item.content_view.operation_diagnostic}
               if item.content_view.operation_diagnostic else {}),
        }
        for item in snapshots
    ]


def _candidate_result(
    active: ActivePackage,
    candidate_directory: Path,
    result: PackageExecutionResult,
) -> tuple[list[dict[str, object]], dict[str, object] | None]:
    if not isinstance(result, PackageExecutionResult):
        raise RunContractError(
            "INVALID_PACKAGE_RESULT",
            "package runner must return PackageExecutionResult",
        )
    if type(result.artifacts) is not tuple:
        raise RunContractError(
            "INVALID_PACKAGE_RESULT",
            "artifacts must be a tuple",
        )
    declarations = {
        item.deliverable_id: item for item in active.manifest.deliverables
    }
    required_ids = {
        item.deliverable_id for item in active.manifest.deliverables if item.required
    }
    seen_ids: set[str] = set()
    seen_names: set[str] = set()
    payload: list[dict[str, object]] = []
    normalized_candidate = candidate_directory.resolve()
    for index, artifact in enumerate(result.artifacts):
        if not isinstance(artifact, CandidateArtifact):
            raise RunContractError(
                "INVALID_PACKAGE_RESULT",
                f"artifact {index} is not a CandidateArtifact",
            )
        declaration = declarations.get(artifact.deliverable_id)
        if declaration is None or (
            artifact.deliverable_id in seen_ids
            and MULTI_FILE_DELIVERABLES_CAPABILITY not in active.manifest.required_kernel_capabilities
        ):
            raise RunContractError(
                "INVALID_PACKAGE_RESULT",
                f"artifact ID {artifact.deliverable_id!r} is unknown or duplicated",
            )
        if not isinstance(artifact.path, Path):
            raise RunContractError(
                "INVALID_PACKAGE_RESULT",
                "artifact path must be pathlib.Path",
            )
        lexical_path = Path(os.path.abspath(artifact.path))
        try:
            path = ensure_regular_file(
                candidate_directory,
                lexical_path,
                must_exist=True,
            )
        except WorkspaceContractError as exc:
            raise RunContractError(
                "INVALID_PACKAGE_RESULT",
                f"artifact {artifact.deliverable_id!r} is indirect or outside candidate",
            ) from exc
        try:
            relative_name = validate_package_relative_path(path.relative_to(normalized_candidate).as_posix())
        except (ValueError, PhaseBError) as exc:
            raise RunContractError("INVALID_PACKAGE_RESULT", "artifact path is not a safe relative path") from exc
        alias = relative_name.casefold()
        nested = path.parent != normalized_candidate
        if (
            ".." in artifact.path.parts
            or (nested and RELATIVE_DIRECTORIES_CAPABILITY not in active.manifest.required_kernel_capabilities)
            or alias == "current_state.json"
            or any(alias == prior or alias.startswith(prior + "/") or prior.startswith(alias + "/") for prior in seen_names)
            or path.stat().st_size == 0
        ):
            raise RunContractError(
                "INVALID_PACKAGE_RESULT",
                f"artifact {artifact.deliverable_id!r} is not a unique permitted candidate file",
            )
        if declaration.kind == "excel_workbook":
            if path.suffix.casefold() != ".xlsx":
                raise RunContractError(
                    "NON_EXCEL_FORMAL_DELIVERABLE",
                    f"{artifact.deliverable_id!r} must be an XLSX workbook",
                )
            try:
                workbook = load_workbook(path, read_only=True, data_only=False)
                workbook.close()
            except Exception as exc:
                raise RunContractError(
                    "INVALID_EXCEL_DELIVERABLE",
                    f"{artifact.deliverable_id!r} cannot be opened",
                ) from exc
        elif declaration.kind == "source_document":
            from .materials import detect_material_media_type
            extensions = {
                ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                ".xls": "application/vnd.ms-excel",
                ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                ".doc": "application/msword",
                ".pdf": "application/pdf",
            }
            try:
                expected = extensions[path.suffix.casefold()]
                if detect_material_media_type(path.read_bytes()) != expected:
                    raise ValueError("document signature differs from extension")
            except Exception as exc:
                raise RunContractError("INVALID_SOURCE_DOCUMENT", "source-format document failed signature/parser validation") from exc
        elif declaration.kind == "text_report":
            if path.suffix.casefold() != ".txt":
                raise RunContractError(
                    "INVALID_REPORT_DELIVERABLE",
                    f"{artifact.deliverable_id!r} must be a UTF-8 .txt report",
                )
            try:
                path.read_text(encoding="utf-8", errors="strict")
            except (OSError, UnicodeError) as exc:
                raise RunContractError(
                    "INVALID_REPORT_DELIVERABLE",
                    f"{artifact.deliverable_id!r} is not readable UTF-8 text",
                ) from exc
        elif declaration.kind == "json_report":
            if path.suffix.casefold() != ".json":
                raise RunContractError(
                    "INVALID_REPORT_DELIVERABLE",
                    f"{artifact.deliverable_id!r} must be a strict .json report",
                )
            try:
                parse_strict_json(path.read_bytes())
            except PhaseBError as exc:
                raise RunContractError(
                    "INVALID_REPORT_DELIVERABLE",
                    f"{artifact.deliverable_id!r} is not strict JSON ({exc.code})",
                ) from exc
        seen_ids.add(artifact.deliverable_id)
        seen_names.add(alias)
        payload.append(
            {
                "deliverable_id": artifact.deliverable_id,
                "filename": relative_name,
                "kind": declaration.kind,
                "formal": declaration.formal,
                "atomic_group": declaration.atomic_group,
                "workspace_slot": declaration.workspace_slot,
                "size_bytes": path.stat().st_size,
                "sha256": _sha256_file(path),
            }
        )
    if not required_ids.issubset(seen_ids):
        raise RunContractError(
            "REQUIRED_DELIVERABLE_MISSING",
            f"missing required deliverables: {sorted(required_ids - seen_ids)}",
        )
    if not isinstance(result.user_summary, str) or not result.user_summary.strip():
        raise RunContractError("INVALID_PACKAGE_RESULT", "user_summary is empty")
    if not isinstance(result.user_detail, str) or not result.user_detail.strip():
        raise RunContractError("INVALID_PACKAGE_RESULT", "user_detail is empty")
    if type(result.machine_diagnostics) is not dict:
        raise RunContractError(
            "INVALID_PACKAGE_RESULT",
            "machine_diagnostics must be an object",
        )
    try:
        stable_json_bytes(result.machine_diagnostics)
    except PhaseBError as exc:
        raise RunContractError(
            "INVALID_PACKAGE_RESULT",
            f"machine_diagnostics is not stable JSON ({exc.code})",
        ) from exc

    state_payload: dict[str, object] | None = None
    if active.manifest.lifecycle_mode == "generate_once":
        if result.state_value is not None:
            raise RunContractError(
                "INVALID_PACKAGE_RESULT",
                "generate_once must not return state_value",
            )
    else:
        if type(result.state_value) is not dict:
            raise RunContractError(
                "INVALID_PACKAGE_RESULT",
                "cumulative_update must return a state object",
            )
        state_bytes, state_sha = stable_json_identity(result.state_value)
        state_path = candidate_directory / "current_state.json"
        if state_path.exists() or state_path.is_symlink():
            raise RunContractError(
                "INVALID_PACKAGE_RESULT",
                "current_state.json is kernel-owned",
            )
        with state_path.open("xb") as stream:
            stream.write(state_bytes)
            stream.flush()
            os.fsync(stream.fileno())
        if state_path.read_bytes() != state_bytes:
            raise RunContractError(
                "CANDIDATE_STATE_WRITE_FAILED",
                "candidate state verification failed",
            )
        state_payload = {
            "filename": state_path.name,
            "size_bytes": len(state_bytes),
            "sha256": state_sha,
            "atomic_group": active.manifest.state_artifact.atomic_group,
        }
    return payload, state_payload


def _notice_report(result, input_notices):
    from .user_notices import report, validate_report
    value = result.machine_diagnostics.get("user_notices")
    if value is None:
        feedback = result.machine_diagnostics.get("run_feedback", {})
        value = feedback.get("user_notices") if isinstance(feedback, dict) else None
    package = validate_report(value)
    if not input_notices:
        return package
    combined = package or report([], overview=result.user_detail)
    combined["items"] = [*input_notices, *combined["items"]]
    return validate_report(combined) or package


def _write_reports(
    run_root: Path,
    result: PackageExecutionResult,
    *,
    run_id: str,
    package_id: str,
    workspace_id: str,
    materials: list[dict[str, object]],
    candidates: list[dict[str, object]],
    candidate_state: dict[str, object] | None,
    candidate_result_identity: str,
    config_identity: str,
    package_identity: str,
    manifest_identity: str,
    runner_binding: dict[str, object],
    provider_call_budget: int,
    provider_calls_used: int,
    execution_diagnostics: dict[str, object] | None = None,
    input_notices=(),
) -> None:
    reports = run_root / "reports"
    diagnostics = run_root / "diagnostics"
    reports.mkdir(exist_ok=True)
    diagnostics.mkdir(exist_ok=True)
    for filename, content in (
        ("user_summary.txt", result.user_summary),
        ("user_detail.txt", result.user_detail),
        ("package_candidate_summary.txt", result.user_summary),
        ("package_candidate_detail.txt", result.user_detail),
    ):
        (reports / filename).write_text(
            content.strip() + "\n",
            encoding="utf-8",
            newline="\n",
        )
    notice_report = _notice_report(result, input_notices)
    if notice_report is not None:
        atomic_write_json(reports / "user_notices.json", notice_report, root=run_root)
    candidate_directory = run_root / "candidate"
    for candidate in candidates:
        if candidate["workspace_slot"] != "report" or candidate["formal"] is not False:
            continue
        source = candidate_directory / candidate["filename"]
        suffix = source.suffix.casefold()
        persisted_name = f"package-{candidate['deliverable_id']}{suffix}"
        target = reports / persisted_name
        if target.exists() or target.is_symlink():
            raise RunContractError(
                "REPORT_PERSISTENCE_CONFLICT",
                f"report target already exists for {candidate['deliverable_id']!r}",
            )
        shutil.copyfile(source, target)
        if _sha256_file(target) != candidate["sha256"]:
            raise RunContractError(
                "REPORT_PERSISTENCE_FAILED",
                f"persisted report differs for {candidate['deliverable_id']!r}",
            )
        candidate["persisted_report_filename"] = persisted_name
    diagnostic_value = {
        "schema_version": "phase-b-machine-diagnostics:v1",
        "run_id": run_id,
        "package_id": package_id,
        "package_identity": package_identity,
        "manifest_identity": manifest_identity,
        "workspace_id": workspace_id,
        "runner_binding": runner_binding,
        "config_identity": config_identity,
        "result": "CANDIDATE_READY",
        "materials": materials,
        "candidates": candidates,
        "candidate_state": candidate_state,
        "candidate_result_identity": candidate_result_identity,
        "provider_call_budget": provider_call_budget,
        "provider_calls_used": provider_calls_used,
        "package_diagnostics": result.machine_diagnostics,
        "execution_diagnostics": execution_diagnostics,
    }
    if input_notices:
        diagnostic_value["input_notices"] = input_notices
    atomic_write_json(
        diagnostics / "machine_diagnostics.json",
        diagnostic_value,
        root=run_root,
    )


def _error_cause_chain(stage: str, error: Exception) -> list[dict[str, object]]:
    """Return a bounded, non-sensitive error identity chain."""

    chain: list[dict[str, object]] = []
    current: BaseException | None = error
    seen: set[int] = set()
    while current is not None and len(chain) < 4 and id(current) not in seen:
        seen.add(id(current))
        chain.append(
            {
                "depth": len(chain),
                "stage": stage if not chain else "cause",
                "error_code": (
                    current.code
                    if isinstance(current, PhaseBError)
                    else "UNCLASSIFIED_EXCEPTION"
                ),
                "error_type": type(current).__name__,
            }
        )
        current = current.__cause__ or current.__context__
    return chain



def _persisted_safe_failure(layout: WorkspaceLayout, run_root: Path) -> SafeFailureDiagnostic | None:
    path = run_root / "diagnostics" / "safe_failure.json"
    try:
        ensure_regular_file(layout.root, path)
        if path.stat().st_size > 8192:
            return None
        with path.open("rb") as source:
            data = source.read(8193)
        if len(data) > 8192:
            return None
        return diagnostic_from_value(parse_strict_json(data))
    except (OSError, ValueError, TypeError, PhaseBError):
        return None


def _package_failure_feedback(runner: object, error: Exception) -> None:
    diagnostic = operational_diagnostic(error)
    safe = safe_failure_diagnostic(error)
    if diagnostic["component"] in {"provider", "conversion", "material_io", "transaction"} or safe.code.startswith("PROVIDER_") or safe.code == "VISUAL_SOURCE_INVALID":
        return
    callback = getattr(runner, "describe_failure", None)
    if callable(callback):
        try:
            message = callback(error)
            if type(message) is str and message.strip() and len(message) <= 2000:
                error.package_user_message = message
        except Exception:
            pass  # A feedback hook must not replace the actual failure.


def _failure_evidence(
    layout: WorkspaceLayout,
    record: dict[str, object],
    stage: str,
    error: Exception,
) -> None:
    run_id = record["run_id"]
    run_root = layout.run_root(run_id)
    reports = run_root / "reports"
    diagnostics = run_root / "diagnostics"
    reports.mkdir(exist_ok=True)
    diagnostics.mkdir(exist_ok=True)
    identity_confirmed = record.get("formal_identity_confirmed") is True
    recovery_required = record.get("recovery_required") is True
    safe_failure = safe_failure_diagnostic(error)
    from .errors import persisted_user_failure_message
    operation = operational_diagnostic(error, stage=stage)
    message = getattr(error, "package_user_message", None)
    if type(message) is not str or not message.strip() or len(message) > 2000:
        message = persisted_user_failure_message({**safe_failure.as_dict(), **operation})
    atomic_write_json(reports / "user_feedback.json", {"message": message}, root=layout.root)
    atomic_write_json(diagnostics / "safe_failure.json", safe_failure.as_dict(), root=layout.root)
    summary = (
        "本次没有完成，之前保存的结果未改变。"
        if identity_confirmed
        else "本次没有完成，正在确认之前保存的结果。请先按页面提示恢复。"
    )
    if recovery_required:
        next_action = "请按页面提示恢复。"
    elif identity_confirmed:
        next_action = "处理上述问题后，可返回工作页面重新开始。"
    else:
        next_action = "请先恢复已有结果；需要帮助时请联系维护人员。"
    (reports / "user_summary.txt").write_text(
        summary + "\n",
        encoding="utf-8",
        newline="\n",
    )
    (reports / "user_detail.txt").write_text(
        f"{message}\n{next_action}\n",
        encoding="utf-8",
        newline="\n",
    )
    code = error.code if isinstance(error, PhaseBError) else "PACKAGE_EXECUTION_ERROR"
    atomic_write_json(
        diagnostics / "machine_diagnostics.json",
        {
            "schema_version": "phase-b-machine-diagnostics:v1",
            "run_id": run_id,
            "package_id": record["package_id"],
            "package_identity": record["package_identity"],
            "manifest_identity": record["manifest_identity"],
            "workspace_id": record["workspace_id"],
            "runner_binding": record["runner_binding"],
            "config_identity": record["config_identity"],
            "materials": record["material_snapshots"],
            "candidate_artifacts": record.get("candidate_artifacts", []),
            "candidate_state": record.get("candidate_state"),
            "candidate_result_identity": record.get("candidate_result_identity"),
            "result": "FAILED",
            "stage": stage,
            "error_code": code,
            "error_type": type(error).__name__,
            "error_cause_chain": _error_cause_chain(stage, error),
            "operation_diagnostic": operational_diagnostic(error, stage=stage),
            "execution_diagnostics": record.get("execution_diagnostics"),
            "safe_failure": safe_failure.as_dict(),
            "provider_call_budget": record["provider_call_budget"],
            "provider_calls_used": record["provider_calls_used"],
            "formal_identity_before": record["formal_identity_before"],
            "formal_identity_after": record.get("formal_identity_after"),
            "formal_identity_confirmed": identity_confirmed,
            "recovery_required": recovery_required,
            "actionable_candidate": record.get("actionable_candidate") is True,
            "cleanup_required": record.get("cleanup_required") is True,
            "unresolved_owned_paths": record.get("unresolved_owned_paths", []),
        },
        root=layout.root,
    )
    record["reports_persisted"] = True
    record["diagnostics_persisted"] = True


def _history_path(layout: WorkspaceLayout, run_id: str) -> Path:
    return layout.history / f"{run_id}.json"


def _write_history(
    layout: WorkspaceLayout,
    record: dict[str, object],
    disposition: str,
) -> None:
    atomic_write_json(
        _history_path(layout, record["run_id"]),
        {
            "schema_version": HISTORY_SCHEMA,
            "run_id": record["run_id"],
            "package_id": record["package_id"],
            "package_identity": record["package_identity"],
            "manifest_identity": record["manifest_identity"],
            "workspace_id": record["workspace_id"],
            "runner_binding": record["runner_binding"],
            "config_identity": record["config_identity"],
            "material_snapshots": record["material_snapshots"],
            "disposition": disposition,
            "state_history": record["state_history"],
            "candidate_artifacts": record.get("candidate_artifacts", []),
            "candidate_state": record.get("candidate_state"),
            "candidate_result_identity": record.get("candidate_result_identity"),
            "included_row_ids": record.get("included_row_ids"),
            **({"purpose_saves": record["purpose_saves"]} if "purpose_saves" in record else {}),
            "report_protection_pending": record.get("report_protection_pending", False),
            "formal_identity_before": record["formal_identity_before"],
            "formal_identity_after": record.get("formal_identity_after"),
            "settlement_preserves_current": record.get("settlement_preserves_current", False),
            "provider_call_budget": record["provider_call_budget"],
            "provider_calls_used": record["provider_calls_used"],
        },
        root=layout.root,
    )
    record["history_persisted"] = True


def _settlement_observation(layout, record, disposition, pending_steps, *, error=None, released=False):
    """Snapshot a user action; keep generation evidence and the last I/O failure."""
    from datetime import datetime, timezone
    from .errors import safe_diagnostic_text
    value = {
        "schema_version": "phase-b-settlement-diagnostics:v1",
        "run_id": record["run_id"], "package_id": record["package_id"],
        "workspace_id": record["workspace_id"],
        "operation": {"COMMITTED": "confirm", "DISCARDED": "discard",
                      "FAILED_CLOSED": "close_failed", "RECOVERED": "recover"}[disposition],
        "observed_at": datetime.now(timezone.utc).isoformat(),
        "disposition": disposition,
        "last_successful_step": record.get("settlement_checkpoint"),
        "formal_identity": record["settlement_formal_identity"],
        "formal_identity_confirmed": record.get("formal_identity_confirmed") is True,
        "settlement_preserves_current": record.get("settlement_preserves_current") is True,
        "formal_result_changed": (None if record.get("settlement_preserves_current") else
                                  record["settlement_formal_identity"] != record["formal_identity_before"]),
        "pending_steps": list(pending_steps), "active_claim_retained": not released,
        "provider_call_budget": record["provider_call_budget"],
        "provider_calls_used": record["provider_calls_used"],
    }
    if error is not None:
        value["operation_diagnostic"] = operational_diagnostic(
            error, component="transaction", stage="SETTLING")
        filename = getattr(error, "filename", None)
        if filename:
            value["file_name"] = safe_diagnostic_text(Path(filename).name)
        value["file_role"] = ("candidate" if "candidate_cleanup" in pending_steps else
                              "transaction_temporary" if "transaction_cleanup" in pending_steps else "run_record")
    previous = record.get("settlement_operation")
    if isinstance(previous, dict) and previous.get("operation_diagnostic"):
        value["previous_failure"] = {
            key: previous[key] for key in ("observed_at", "operation_diagnostic", "file_name", "file_role")
            if key in previous
        }
    elif isinstance(previous, dict) and previous.get("previous_failure"):
        value["previous_failure"] = previous["previous_failure"]
    record["settlement_operation"] = value
    record["settlement_pending_steps"] = list(pending_steps)
    return value


def _persist_settlement_observation(layout, record, value):
    """Active authority first; an unavailable diagnostic copy cannot reverse it."""
    _write_run(layout, record)
    directory = layout.run_root(record["run_id"]) / "diagnostics"
    try:
        directory.mkdir(exist_ok=True)
        atomic_write_json(directory / "settlement_diagnostics.json", value, root=layout.root)
    except (OSError, WorkspaceContractError):
        # Exact observation remains in the active record for recovery/export.
        pass


_RUNNING_STATES = frozenset({RunState.PREPARING.value, RunState.EXECUTING.value, RunState.VALIDATING.value})


def _fail_interrupted_run(layout: WorkspaceLayout, record: dict[str, object]) -> RunSnapshot:
    """The caller holds the workspace lock a live run keeps from start to finish, so its process is gone."""
    stage = record["state"]
    _transition(record, RunState.FAILED)
    record["actionable_candidate"] = False
    record["formal_identity_confirmed"] = (
        _formal_identity(layout, expected_state=record["formal_identity_before"]["state"]) == record["formal_identity_before"]
    )
    interruption = RunContractError("RUN_INTERRUPTED", "the process ended before this run finished")
    interruption.package_user_message = (
        "上次处理到一半时应用被关闭或电脑中断，这次没有完成，没有生成结果。输入文件都还在，可以重新处理。")
    _failure_evidence(layout, record, stage, interruption)
    _write_history(layout, record, "FAILED")
    _write_run(layout, record)
    return RunSnapshot(run_id=record["run_id"], state=RunState.FAILED, package_id=record["package_id"],
                       workspace_id=record["workspace_id"], candidate_artifacts=())


def _settle(
    layout: WorkspaceLayout,
    record: dict[str, object],
    disposition: str,
) -> RunSnapshot:
    """Persist a terminal decision before fallible, idempotent housekeeping.

    A locked candidate/old directory retains the active claim and disables both
    candidate actions. It never turns a proven formal commit into a rollback.
    """
    messages = {
        "COMMITTED": ("结果已保存。", "确认保存已完成，正式结果可以使用。"),
        "DISCARDED": ("本次结果已放弃。", "之前保存的结果未改变，可以重新开始。"),
        "FAILED_CLOSED": ("失败记录已保存。", "之前保存的结果未改变，处理问题后可以重新开始。"),
        "RECOVERED": ("恢复已完成。", "已保存的结果可以继续使用。"),
    }
    if disposition not in messages:
        raise RunContractError("INVALID_SETTLEMENT_DISPOSITION", "unsupported settlement disposition")
    if record.get("settlement_disposition") not in (None, disposition):
        raise RunContractError("INVALID_SETTLEMENT_DISPOSITION", "the persisted decision cannot be reversed")
    formal_identity = record.get("formal_identity_after")
    if formal_identity is None and not record.get("settlement_preserves_current"):
        formal_identity = record["formal_identity_before"]
    existing_identity = record.get("settlement_formal_identity")
    if existing_identity is not None and existing_identity != formal_identity:
        raise RunContractError("INVALID_SETTLEMENT_CHECKPOINT", "settlement formal identity conflicts")
    run_root = layout.run_root(record["run_id"])
    record["actionable_candidate"] = False
    record["settlement_disposition"] = disposition
    record["settlement_formal_identity"] = formal_identity
    if not record.get("settlement_checkpoint"):
        record["settlement_checkpoint"] = "DECISION_RECORDED"
    # No report, history or cleanup precedes this authoritative decision write.
    _write_run(layout, record)

    def pending(step, error):
        record["candidate_cleanup_pending"] = step == "candidate_cleanup"
        value = _settlement_observation(layout, record, disposition, [step], error=error)
        try:
            _persist_settlement_observation(layout, record, value)
        except (OSError, WorkspaceContractError, RunContractError):
            # A second storage failure must not conceal the original operation.
            error.operation_diagnostic = value.get("operation_diagnostic", {})
            raise error
        return RunSnapshot(record["run_id"], RunState(record["state"]),
                           record["package_id"], record["workspace_id"], ())

    step = "settlement_record"
    try:
        atomic_write_json(run_root / "settlement.json", {
            "schema_version": SETTLEMENT_SCHEMA, "run_id": record["run_id"],
            "disposition": disposition, "formal_identity": formal_identity,
            "settlement_preserves_current": record.get("settlement_preserves_current", False),
        }, root=layout.root)
        record["settlement_checkpoint"] = "SETTLEMENT_RECORDED"
        _write_run(layout, record)
        if disposition == "COMMITTED" and record.get("candidate_state") is not None:
            step = "backup_protection"
            from .history_restore import capture_committed
            try:
                capture_committed(layout, record)
                if record.get("report_protection_pending"):
                    from .report_versions import protect_current
                    protect_current(layout.root)
                record["report_protection_pending"] = False
            except (OSError, ValueError, WorkspaceContractError) as error:
                record["report_protection_pending"] = True
                return pending(step, error)
        step = "history_record"
        _write_history(layout, record, "FAILED" if disposition == "FAILED_CLOSED" else disposition)
        record["settlement_checkpoint"] = "HISTORY_RECORDED"
        _write_run(layout, record)
        if disposition == "COMMITTED":
            step = "backup_protection"
            from .report_versions import protect_backup_outputs
            protect_backup_outputs(layout.root, layout.state_backups / record["run_id"])
            # Only the exact run-owned temporary paths, never its immutable backup.
            # The actual formal identity has been checked by commit or resume.
            step = "transaction_cleanup"
            for path in _run_owned_paths(layout, record["run_id"]):
                _safe_remove_tree(path, layout.root)
            record["unresolved_owned_paths"] = []
            record["cleanup_required"] = False
            record["recovery_required"] = False
            record["settlement_checkpoint"] = "TRANSACTION_CLEANUP_COMPLETE"
            _write_run(layout, record)
        _assert_settlement_cleanup_resolved(layout, record)
        step = "candidate_cleanup"
        candidates = [run_root / "candidate"]
        selected_name = record.get("candidate_subdirectory", "candidate")
        if selected_name != "candidate":
            # The recorded selection is the only additional owned directory.
            # Never recursively clean a user-controlled glob under the run root.
            if not _is_valid_candidate_dir_name(selected_name):
                raise WorkspaceContractError("INVALID_CANDIDATE_PATH", "invalid selected candidate directory")
            candidates.append(ensure_contained(run_root, run_root / selected_name))
        residual_candidate_dirs: list[str] = []
        last_candidate_error: OSError | None = None
        for candidate in candidates:
            if candidate.exists() or candidate.is_symlink():
                try:
                    _safe_remove_tree(candidate, layout.root)
                except OSError as error:
                    last_candidate_error = error
                    if candidate.exists() or candidate.is_symlink():
                        residual_candidate_dirs.append(candidate.name)
        record["residual_candidate_dirs"] = residual_candidate_dirs
        if last_candidate_error is not None:
            _settlement_observation(
                layout,
                record,
                disposition,
                ["candidate_cleanup"],
                error=last_candidate_error,
            )
        record["candidate_cleanup_pending"] = False
        record["settlement_checkpoint"] = "CANDIDATE_CLEANUP_COMPLETE"
        _write_run(layout, record)
    except (OSError, WorkspaceContractError) as error:
        if step == "transaction_cleanup":
            residual = _existing_paths(list(_run_owned_paths(layout, record["run_id"])))
            record["unresolved_owned_paths"] = [str(path) for path in residual]
            record["cleanup_required"] = bool(residual)
            record["recovery_required"] = False
        return pending(step, error)

    summary, detail = messages[disposition]
    if record.get("settlement_preserves_current"):
        detail = "本次结束操作未改写当前正式文件、输入或累计登记。请核对当前文件后再开始。"
    if disposition == "COMMITTED" and "preserved_outputs" in record:
        included = set(record["included_row_ids"])
        lines = [f"{item['description']}：{'已保存' if item['id'] in included else '本次未保存'}"
                 for item in record["row_selection"]]
        summary = "；".join(lines)
        detail = summary + "。本次结束操作已保留各项当前文件，包括保存后的人工修改。"
    safe_failure = _persisted_safe_failure(layout, run_root) if disposition in {"FAILED_CLOSED", "RECOVERED"} else None
    if safe_failure is not None:
        from .errors import persisted_user_failure_message
        message = persisted_user_failure_message(safe_failure.as_dict())
        try:
            feedback_path = ensure_regular_file(layout.root, run_root / "reports" / "user_feedback.json")
            if feedback_path.stat().st_size <= 16_384:
                feedback = read_stable_json(feedback_path, root=layout.root)
                if type(feedback) is dict and set(feedback) == {"message"} and type(feedback["message"]) is str:
                    message = feedback["message"]
        except (OSError, ValueError, PhaseBError):
            pass
        detail += "\n" + message
    step = "report_copy"
    try:
        reports = run_root / "reports"
        reports.mkdir(exist_ok=True)
        for filename, content in (("user_summary.txt", summary), ("user_detail.txt", detail)):
            (reports / filename).write_text(content + "\n", encoding="utf-8", newline="\n")
        record["settlement_checkpoint"] = "REPORTS_UPDATED"
        if RunState(record["state"]) != RunState.IDLE:
            _transition(record, RunState.IDLE)
        step = "final_record"
        value = _settlement_observation(layout, record, disposition, ["active_claim_release"])
        if safe_failure is not None:
            value["safe_failure"] = safe_failure.as_dict()
        _write_run(layout, record)
        atomic_write_json(run_root / "run.json", record, root=layout.root)
        record["settlement_checkpoint"] = "FINAL_RECORD_PERSISTED"
        _assert_settlement_cleanup_resolved(layout, record)
    except (OSError, WorkspaceContractError) as error:
        return pending(step, error)
    try:
        _unlink_active_claim(layout, record["run_id"])
    except (OSError, WorkspaceContractError, RunContractError) as error:
        if isinstance(error, RunContractError) and error.code != "ACTIVE_CLAIM_RELEASE_FAILED":
            raise  # Never suppress a different run's ownership.
        return pending("active_claim_release", error)
    value = _settlement_observation(layout, record, disposition, [], released=True)
    if safe_failure is not None:
        value["safe_failure"] = safe_failure.as_dict()
    try:
        atomic_write_json(run_root / "run.json", record, root=layout.root)
        diagnostics = run_root / "diagnostics"
        diagnostics.mkdir(exist_ok=True)
        atomic_write_json(diagnostics / "settlement_diagnostics.json", value, root=layout.root)
    except (OSError, WorkspaceContractError):
        # Decision and archive preceded unlink. The prior timestamped observation
        # remains truthful about its own checkpoint; no active claim is recreated.
        pass
    return RunSnapshot(record["run_id"], RunState.IDLE,
                       record["package_id"], record["workspace_id"], ())


def _copy_directory(source: Path, target: Path) -> None:
    if target.exists() or target.is_symlink():
        raise RunContractError("COMMIT_PATH_EXISTS", f"commit path {target.name!r} exists")
    if source.exists():
        if source.is_symlink() or not source.is_dir():
            raise RunContractError("FORMAL_IDENTITY_UNCONFIRMED", "formal directory is invalid")
        shutil.copytree(source, target)
    else:
        target.mkdir()


def _restore_directory(previous: Path, current: Path, staging: Path) -> None:
    """Restore from an immutable source through a disposable sibling staging dir."""

    if previous.is_symlink() or not previous.is_dir():
        raise RunContractError("ROLLBACK_FAILED", "recovery source is missing or indirect")
    if staging.parent != current.parent or not staging.name.startswith(".restore-"):
        raise RunContractError(
            "ROLLBACK_FAILED",
            "recovery staging path is not the assigned deterministic sibling",
        )
    if staging.exists() or staging.is_symlink():
        raise RunContractError(
            "RESTORE_STAGING_PATH_EXISTS",
            f"recovery staging path exists: {staging}",
        )
    try:
        shutil.copytree(previous, staging)
        from .report_versions import writable_copy_tree
        writable_copy_tree(staging)
        if current.exists():
            if current.is_symlink() or not current.is_dir():
                raise RunContractError("ROLLBACK_FAILED", "current path is indirect")
            shutil.rmtree(current)
        replace_directory(staging, current)
    except Exception as exc:
        if staging.exists() or staging.is_symlink():
            try:
                from .report_versions import writable_copy_tree
                writable_copy_tree(staging)
                _safe_remove_tree(staging, current.parent.parent)
            except Exception as cleanup_exc:
                raise RunContractError(
                    "RESTORE_STAGING_CLEANUP_FAILED",
                    f"recovery staging path could not be removed: {staging}",
                ) from cleanup_exc
        if isinstance(exc, RunContractError):
            raise
        raise


def _assert_retry_available(layout, record):
    if (RunState(record["state"]) != RunState.FAILED
            or record.get("settlement_disposition") is not None):
        raise RunContractError("RETRY_NOT_AVAILABLE", "retry requires an unsettled FAILED run")
    if (
        record.get("recovery_required")
        or not record.get("formal_identity_confirmed")
        or record.get("cleanup_required") is not False
        or record.get("unresolved_owned_paths") != []
        or _existing_paths(
            list(_run_owned_paths(layout, record["run_id"]))
        )
    ):
        raise RunContractError(
            "RETRY_NOT_AVAILABLE",
            "retry is blocked until recovery and formal identity are resolved",
        )


class PhaseBKernel:
    """The single shared entry used by UI, tests, and local execution."""

    def __init__(self, package_manager: PhaseBPackageManager, *, target: tuple[str, str, str] | None = None) -> None:
        if not isinstance(package_manager, PhaseBPackageManager):
            raise TypeError("package_manager must be a PhaseBPackageManager")
        self.package_manager = package_manager
        self.target = target

    def _active(self) -> ActivePackage:
        active = (self.package_manager.bound_workspace(*self.target) if self.target is not None
                  else self.package_manager.active())
        if active is None:
            raise RunContractError("NO_ACTIVE_PACKAGE", "no package is active")
        try:
            validate_workspace(active.workspace)
            return active
        except BaseException:
            # A retained traceback must not retain this call's package lease.
            active.release_runtime_claim()
            raise

    def _active_record(self, layout: WorkspaceLayout) -> dict[str, object]:
        try:
            ensure_regular_file(layout.root, layout.active_run_record, must_exist=True)
        except WorkspaceContractError as exc:
            raise RunContractError("NO_ACTIVE_RUN", "workspace has no active run")
        return read_stable_json(layout.active_run_record, root=layout.root)

    def _load_active_runner_binding(self, active: ActivePackage) -> _RunnerBinding:
        """Load the reviewed fixed factory from the active installed artifact."""

        from local_doc_output.spec_packages import (
            DiscoveredSpecificationPackage,
            SpecificationPackageDescriptor,
            load_specification_package,
        )

        manifest = active.manifest
        descriptor = SpecificationPackageDescriptor(
            contract_version=1,
            package_id=manifest.package_id,
            package_version=manifest.package_version,
            display_name=manifest.display_name,
            required_kernel_capabilities=manifest.required_kernel_capabilities,
            provided_business_capabilities=manifest.provided_business_capabilities,
            manifest_contract_version=2,
            required_kernel_contract="phase-b-kernel:v1",
        )
        candidate = DiscoveredSpecificationPackage(
            package_directory=active.installed.content_path,
            descriptor=descriptor,
            phase_b_manifest=manifest,
        )
        try:
            package = load_specification_package(candidate)
        except Exception as exc:
            raise RunContractError(
                "PACKAGE_RUNNER_LOAD_FAILED",
                f"active package factory could not be loaded ({type(exc).__name__})",
            ) from exc
        if not isinstance(package, PackageRunner):
            raise RunContractError(
                "PACKAGE_RUNNER_PROTOCOL_MISMATCH",
                "active package does not satisfy its declared Phase B package runner protocol",
            )
        entrypoint_path = active.installed.content_path / "__init__.py"
        try:
            entrypoint_path = ensure_regular_file(
                active.installed.content_path,
                entrypoint_path,
                must_exist=True,
            )
        except WorkspaceContractError as exc:
            raise RunContractError(
                "PACKAGE_RUNNER_LOAD_FAILED",
                "fixed package entrypoint is missing or indirect",
            ) from exc
        return _RunnerBinding(
            runner=package,
            package_identity=active.installed.package_identity,
            manifest_identity=active.installed.manifest_identity,
            workspace_id=_workspace_id(active),
            entrypoint="__init__.py:create_spec_package",
            entrypoint_sha256=_sha256_file(entrypoint_path),
            binding_kind="installed_fixed_artifact",
        )

    def _test_runner_binding(
        self,
        active: ActivePackage,
        runner: PackageRunner,
    ) -> _RunnerBinding:
        if not isinstance(runner, PackageRunner):
            raise RunContractError(
                "INVALID_PACKAGE_RUNNER",
                "test runner does not satisfy PackageRunner",
            )
        identity = (
            f"{type(runner).__module__}.{type(runner).__qualname__}"
        ).encode("utf-8")
        return _RunnerBinding(
            runner=runner,
            package_identity=active.installed.package_identity,
            manifest_identity=active.installed.manifest_identity,
            workspace_id=_workspace_id(active),
            entrypoint="private-test-seam:execute",
            entrypoint_sha256=hashlib.sha256(identity).hexdigest(),
            binding_kind="private_test_only",
        )

    def required_material_content(
        self, material_snapshots: tuple[MaterialSnapshot, ...], *, allow_failed_retry: bool = False,
    ) -> frozenset[tuple[str, str]]:
        """Ask the installed package before decoding; old packages require all.

        The hook receives immutable original identities and retained state, never
        a Provider service. Business reuse decisions stay in the package. Empty
        content views keep their original snapshots for normal run validation.
        """
        active = self._active()
        try:
            with workspace_mutation_lock(active.workspace):
                _cleanup_residual_candidates(active.workspace)
                if not is_workspace_stable_idle(active.workspace):
                    if allow_failed_retry is not True:
                        raise RunContractError("WORKSPACE_NOT_STABLE_IDLE", "finish current processing first")
                    _assert_retry_available(active.workspace, self._active_record(active.workspace))
                _snapshots_payload(active, material_snapshots)
                runner = self._load_active_runner_binding(active).runner
                callback = getattr(runner, "required_material_content", None)
                available = frozenset((s.material_id, s.source_name) for s in material_snapshots)
                if callback is None:
                    return available
                state_path = active.workspace.state_current / "current_state.json"
                state_bytes = None
                if state_path.exists() or state_path.is_symlink():
                    ensure_regular_file(active.workspace.root, state_path, must_exist=True)
                    state_bytes = state_path.read_bytes()
                required = callback(material_snapshots=material_snapshots,
                                    state_bytes=state_bytes, workspace=active.workspace)
                if type(required) is not frozenset or not required <= available:
                    raise RunContractError("INVALID_MATERIAL_PLAN", "package content plan has unknown materials")
                return required
        finally:
            active.release_runtime_claim()

    def start_run(
        self,
        material_snapshots: tuple[MaterialSnapshot, ...],
        services: KernelServiceBundle,
        authorization: RunAuthorization,
    ) -> RunSnapshot:
        active = self._active()
        try:
            with workspace_mutation_lock(active.workspace):
                return self._start_run_locked(
                    active,
                    material_snapshots,
                    self._load_active_runner_binding(active),
                    services,
                    authorization,
                )
        finally:
            active.release_runtime_claim()

    def _start_run_for_test(
        self,
        material_snapshots: tuple[MaterialSnapshot, ...],
        runner: PackageRunner,
        services: KernelServiceBundle,
        authorization: RunAuthorization,
    ) -> RunSnapshot:
        """Private explicit runner-injection seam; production never calls this."""

        active = self._active()
        try:
            with workspace_mutation_lock(active.workspace):
                return self._start_run_locked(
                    active,
                    material_snapshots,
                    self._test_runner_binding(active, runner),
                    services,
                    authorization,
                )
        finally:
            active.release_runtime_claim()

    def _start_run_locked(
        self,
        active: ActivePackage,
        material_snapshots: tuple[MaterialSnapshot, ...],
        binding: _RunnerBinding,
        services: KernelServiceBundle,
        authorization: RunAuthorization,
    ) -> RunSnapshot:
        operation_started = time.monotonic()
        execution_started = validation_started = None
        layout = active.workspace
        if layout.active_run_record.exists() or layout.active_run_record.is_symlink():
            raise RunContractError(
                "ACTIVE_RUN_EXISTS",
                "the workspace already has an active run",
            )
        _cleanup_residual_candidates(layout)
        if not is_workspace_stable_idle(layout):
            raise RunContractError(
                "WORKSPACE_NOT_STABLE_IDLE",
                "the workspace contains an unsettled run or candidate",
            )
        if not isinstance(binding, _RunnerBinding) or not isinstance(
            binding.runner,
            PackageRunner,
        ):
            raise RunContractError(
                "INVALID_PACKAGE_RUNNER",
                "runner is not a kernel-issued binding",
            )
        workspace_id = _workspace_id(active)
        if (
            binding.package_identity != active.installed.package_identity
            or binding.manifest_identity != active.installed.manifest_identity
            or binding.workspace_id != workspace_id
        ):
            raise RunContractError(
                "PACKAGE_RUNNER_BINDING_MISMATCH",
                "runner binding does not match the active fixed artifact/workspace",
            )
        if not isinstance(services, KernelServiceBundle):
            raise TypeError("services must be a KernelServiceBundle")
        if not isinstance(authorization, RunAuthorization):
            raise TypeError("authorization must be a RunAuthorization")
        missing_capabilities = set(active.manifest.required_kernel_capabilities) - set(
            services.capabilities
        )
        if missing_capabilities:
            raise RunContractError(
                "KERNEL_CAPABILITY_MISSING",
                f"missing kernel capabilities: {sorted(missing_capabilities)}",
            )
        if active.manifest.run_options:
            from .manifest import enabled_material_ids, resolve_run_options
            values = dict(services.services)
            values["run.declared-options"] = resolve_run_options(active.manifest, values.get("run.declared-options"))
            allowed_roles = enabled_material_ids(active.manifest, values["run.declared-options"])
            material_snapshots = tuple(item for item in material_snapshots if item.material_id in allowed_roles)
            services = KernelServiceBundle(services.capabilities, values)
        input_notices = services.services.get("run.input-notices", ())
        if input_notices:
            values = dict(services.services)
            del values["run.input-notices"]
            services = KernelServiceBundle(services.capabilities, values)
        execution_services, budgeted_ai = _budget_services(services, authorization)
        stopped = services.services.get(_STOP_REQUESTED) or (lambda: False)
        material_payload = _snapshots_payload(active, material_snapshots)
        run_id = f"run-{uuid.uuid4().hex}"
        starting_snapshot = None
        if active.manifest.lifecycle_mode == "cumulative_update":
            from .history_restore import capture
            starting_snapshot = capture(layout, {
                "run_id": run_id, "package_identity": active.installed.package_identity,
                "manifest_identity": active.installed.manifest_identity,
            }, kind="run_start", snapshot_id="start-" + run_id)
        if "outputs.manual-save-backup.v1" in active.manifest.provided_business_capabilities:
            from .report_versions import protect_current
            protect_current(layout.root, archive_previous=True)
        prepare_state = getattr(binding.runner, "prepare_current_state", None)
        if (active.manifest.lifecycle_mode == "cumulative_update"
                and active.manifest.supports_user_recovery and callable(prepare_state)):
            state_path = layout.state_current / "current_state.json"
            state_bytes = None
            if state_path.exists() or state_path.is_symlink():
                ensure_regular_file(layout.root, state_path, must_exist=True)
                state_bytes = state_path.read_bytes()
            current_state = prepare_state(
                state_bytes=state_bytes, material_snapshots=material_snapshots,
                workspace=layout,
            )
            if current_state is not None and type(current_state) is not dict:
                raise RunContractError("INVALID_PACKAGE_RESULT", "state baseline must be an object")
            raw_state_identity = None if state_bytes is None else {
                "filename": "current_state.json", "size_bytes": len(state_bytes),
                "sha256": hashlib.sha256(state_bytes).hexdigest(),
            }
            before = _formal_identity(layout, expected_state=raw_state_identity)
            if before["state"] != raw_state_identity:
                raise RunContractError("FORMAL_IDENTITY_CHANGED", "state changed during history validation")
        else:
            before = _formal_identity(layout)
            current_state = _load_state(layout)
        if starting_snapshot is not None and before != starting_snapshot["formal_identity"]:
            raise RunContractError("FORMAL_IDENTITY_CHANGED", "备份后当前文件变化，请保存并关闭文件后重试。")
        run_root = layout.run_root(run_id)
        if run_root.exists() or run_root.is_symlink():
            raise RunContractError("RUN_ID_COLLISION", "new run path already exists")
        run_root.mkdir()
        candidate_directory = run_root / "candidate"
        candidate_directory.mkdir()
        record: dict[str, object] = {
            "schema_version": RUN_SCHEMA,
            "run_id": run_id,
            "package_id": active.manifest.package_id,
            "package_version": active.manifest.package_version,
            "package_identity": active.installed.package_identity,
            "manifest_identity": active.installed.manifest_identity,
            "workspace_id": workspace_id,
            "runner_binding": binding.as_dict(),
            "state": RunState.PREPARING.value,
            "state_history": [RunState.PREPARING.value],
            "material_snapshots": material_payload,
            "config_identity": authorization.config_identity,
            "provider_call_budget": authorization.provider_call_budget,
            "provider_calls_used": 0,
            "candidate_artifacts": [],
            "candidate_state": None,
            "candidate_result_identity": None,
            "actionable_candidate": False,
            "formal_identity_before": before,
            "formal_identity_after": None,
            "formal_identity_confirmed": True,
            "recovery_required": False,
            "recovery_backup_path": None,
            "cleanup_required": False,
            "unresolved_owned_paths": [],
            "settlement_disposition": None,
            "settlement_formal_identity": None,
            "settlement_checkpoint": None,
            "reports_persisted": False,
            "diagnostics_persisted": False,
            "history_persisted": False,
        }
        _claim_initial_run(layout, record)
        try:
            _transition(record, RunState.EXECUTING)
            _write_run(layout, record)
            loader = execution_services.services.get("run.freeze-reference")
            if callable(loader) and active.manifest.run_options:
                from .manifest import on_demand_material_ids
                permitted = on_demand_material_ids(active.manifest, execution_services.services["run.declared-options"])
                acquired = {}
                def freeze_reference(role):
                    if role not in permitted:
                        raise RunContractError("INVALID_MATERIAL_SET", "undeclared conditional reference")
                    if role not in acquired:
                        fetched = tuple(loader(role))
                        if any(not isinstance(item, MaterialSnapshot) or item.material_id != role for item in fetched):
                            raise RunContractError("INVALID_MATERIAL_SET", "conditional reference role changed")
                        prior = tuple(item for group in acquired.values() for item in group)
                        material_payload[:] = _snapshots_payload(active, material_snapshots + prior + fetched)
                        _write_run(layout, record)
                        acquired[role] = fetched
                    return acquired[role]
                execution_services = KernelServiceBundle(execution_services.capabilities,
                    {**execution_services.services, "run.freeze-reference": freeze_reference})
            context = PackageRunContext(
                run_id=run_id,
                manifest=active.manifest,
                workspace=layout,
                candidate_directory=candidate_directory.resolve(),
                material_snapshots=material_snapshots,
                services=execution_services,
                authorization=authorization,
                current_state=current_state,
            )
            execution_started = time.monotonic()
            result = _with_package_feedback(binding.runner, binding.runner.execute(context))
            if stopped():
                # A package may isolate the refused requests and still return a partial result.
                raise RunInputCancelled("the user stopped this run")
            validation_started = time.monotonic()
            if budgeted_ai is not None:
                record["provider_calls_used"] = budgeted_ai.provider_calls_used
            _transition(record, RunState.VALIDATING)
            _write_run(layout, record)
            candidates, candidate_state = _candidate_result(
                active,
                candidate_directory,
                result,
            )
            result_identity_value = {
                "candidate_artifacts": candidates,
                "candidate_state": candidate_state,
            }
            _, candidate_result_identity = stable_json_identity(result_identity_value)
            if "outputs.row-selection.v1" in active.manifest.provided_business_capabilities:
                choices = result.machine_diagnostics.get("row_selection")
                if (not isinstance(choices, list) or any(not isinstance(x, dict) or not isinstance(x.get("id"), str) for x in choices)
                        or len({x["id"] for x in choices}) != len(choices)):
                    raise RunContractError("INVALID_ROW_SELECTION", "package must return unique row choices")
                stable_json_bytes({"choices": choices})
                record["row_selection"] = choices
            record["candidate_artifacts"] = candidates
            record["candidate_state"] = candidate_state
            record["candidate_result_identity"] = candidate_result_identity
            _write_reports(
                run_root,
                result,
                run_id=run_id,
                package_id=active.manifest.package_id,
                workspace_id=workspace_id,
                materials=material_payload,
                candidates=candidates,
                candidate_state=candidate_state,
                candidate_result_identity=candidate_result_identity,
                config_identity=authorization.config_identity,
                package_identity=active.installed.package_identity,
                manifest_identity=active.installed.manifest_identity,
                runner_binding=binding.as_dict(),
                provider_call_budget=authorization.provider_call_budget,
                provider_calls_used=record["provider_calls_used"],
                input_notices=input_notices,
                execution_diagnostics=_execution_diagnostics(
                    budgeted_ai, operation_started, execution_started, validation_started,
                ),
            )
            record["actionable_candidate"] = True
            record["reports_persisted"] = True
            record["diagnostics_persisted"] = True
            _transition(record, RunState.AWAITING_COMMIT)
            _write_run(layout, record)
            return RunSnapshot(
                run_id=run_id,
                state=RunState.AWAITING_COMMIT,
                package_id=active.manifest.package_id,
                workspace_id=workspace_id,
                candidate_artifacts=tuple(result.artifacts),
            )
        except Exception as exc:
            if isinstance(exc, RunInputCancelled) or (stopped() and record["state"] == RunState.EXECUTING.value):
                # 经办人取消运行中填写，或点了“停止本次处理”：先清理临时运行目录再释放活跃运行占位，安静回到空闲；
                # 不写失败历史，也不删累计型运行开头留下的运行前原文件备份（start-<run_id>）。
                if run_root.exists() or run_root.is_symlink():
                    _safe_remove_tree(run_root, layout.root)
                _unlink_active_claim(layout, run_id)
                return RunSnapshot(
                    run_id=run_id,
                    state=RunState.IDLE,
                    package_id=active.manifest.package_id,
                    workspace_id=workspace_id,
                    candidate_artifacts=(),
                )
            if budgeted_ai is not None:
                record["provider_calls_used"] = budgeted_ai.provider_calls_used
            current = RunState(record["state"])
            if RunState.FAILED in _ALLOWED_TRANSITIONS[current]:
                _transition(record, RunState.FAILED)
            record["actionable_candidate"] = False
            record["formal_identity_confirmed"] = (
                _formal_identity(layout, expected_state=record["formal_identity_before"]["state"]) == record["formal_identity_before"]
            )
            record["execution_diagnostics"] = _execution_diagnostics(
                budgeted_ai, operation_started, execution_started, validation_started,
            )
            # Package workers have joined: replace only measured counters from
            # the failure-time snapshot, retaining the original causal evidence.
            final_diagnostic = operational_diagnostic(exc, stage=current.value)
            provider_final = record["execution_diagnostics"].get("provider", {})
            if isinstance(provider_final, dict):
                for key in ("attempts", "provider_calls_used", "provider_call_budget", "invocations"):
                    if key in provider_final:
                        final_diagnostic[key] = provider_final[key]
            exc.operation_diagnostic = final_diagnostic
            _package_failure_feedback(binding.runner, exc)
            _failure_evidence(layout, record, current.value, exc)
            _write_history(layout, record, "FAILED")
            _write_run(layout, record)
            code = exc.code if isinstance(exc, PhaseBError) else "PACKAGE_EXECUTION_FAILED"
            raise RunContractError(
                "RUN_EXECUTION_FAILED",
                f"run {run_id} failed with {code}",
            ) from exc

    def discard_candidate(self, *, expected_run_id: str | None = None) -> RunSnapshot:
        active = self._active()
        try:
            with workspace_mutation_lock(active.workspace):
                return self._discard_candidate_locked(active, expected_run_id=expected_run_id)
        finally:
            active.release_runtime_claim()

    def _discard_candidate_locked(self, active: ActivePackage, *, expected_run_id: str | None = None) -> RunSnapshot:
        record = self._active_record(active.workspace)
        if expected_run_id is not None and record["run_id"] != expected_run_id:
            raise RunContractError("CANDIDATE_ACTION_NOT_AVAILABLE", "当前候选已变化，请重新核对。")
        if (RunState(record["state"]) != RunState.AWAITING_COMMIT
                or record.get("settlement_disposition") is not None
                or record.get("actionable_candidate") is not True):
            raise RunContractError(
                "CANDIDATE_ACTION_NOT_AVAILABLE",
                "discard requires AWAITING_COMMIT",
            )
        if record.get("purpose_saves"):
            from .purpose_outputs import settle_selected, recover_purposes
            finished = recover_purposes(self, active, record, discard=True)
            if finished is not None:
                return finished
            finished = settle_selected(self, active, record, discard=True)
            if finished is not None:
                return finished
        # Closing owns only candidate/run bookkeeping. A changed, missing or
        # unreadable formal file is not an unfinished transaction.
        if record.get("recovery_required") is True:
            raise RunContractError("RUN_SETTLEMENT_PENDING", "请先恢复未完成的提交。")
        _assert_settlement_cleanup_resolved(active.workspace, record)
        record.update(actionable_candidate=False, formal_identity_after=None,
                      formal_identity_confirmed=False, settlement_preserves_current=True)
        # _settle records the irreversible user decision before any cleanup.
        return _settle(active.workspace, record, "DISCARDED")

    def resume_pending_settlement(self) -> RunSnapshot | None:
        """Idempotently finish a durable settlement after a process/filesystem fault."""

        active = self._active()
        try:
            layout = active.workspace
            if not layout.active_run_record.exists() and not layout.active_run_record.is_symlink():
                if _has_any_candidate_dir(layout):
                    try:
                        with workspace_mutation_lock(layout):
                            if not layout.active_run_record.exists() and not layout.active_run_record.is_symlink():
                                _cleanup_residual_candidates(layout)
                                return None
                    except WorkspaceContractError as exc:
                        if exc.code == "WORKSPACE_MUTATION_BUSY":
                            return None
                        raise
                else:
                    return None
            with workspace_mutation_lock(layout):
                _cleanup_residual_candidates(layout)
                if not layout.active_run_record.exists() and not layout.active_run_record.is_symlink():
                    return None
                record = self._active_record(layout)
                if record["state"] in _RUNNING_STATES:
                    return _fail_interrupted_run(layout, record)
                if (record.get("purpose_saves") and record["state"] == RunState.AWAITING_COMMIT.value
                        and not record.get("settlement_disposition")):
                    from .purpose_outputs import recover_purposes
                    return recover_purposes(self, active, record)
                run_root = layout.run_root(record["run_id"])
                settlement_path = run_root / "settlement.json"
                if RunState(record["state"]) == RunState.COMMITTING:
                    actual_identity = _formal_identity(
                        layout, expected_state=record["formal_identity_before"]["state"]
                    )
                    expected_identity = _expected_candidate_formal_identity(active, record)
                    before_identity = record.get("formal_identity_before")
                    if type(before_identity) is not dict:
                        raise RunContractError(
                            "INVALID_RUN_RECORD",
                            "prior formal identity is invalid",
                        )
                    if actual_identity == expected_identity:
                        # Prove and persist COMMITTED first. Locked old/candidate
                        # files are then retried by settlement, never rolled back.
                        _record_unresolved_paths(record, list(_run_owned_paths(layout, record["run_id"])))
                        record["formal_identity_after"] = actual_identity
                        record["formal_identity_confirmed"] = True
                        record["actionable_candidate"] = False
                        record["recovery_required"] = False
                        _transition(record, RunState.SUCCEEDED)
                        record["settlement_disposition"] = "COMMITTED"
                        record["settlement_formal_identity"] = actual_identity
                        record["settlement_checkpoint"] = "FORMAL_IDENTITY_COMMITTED"
                        _write_run(layout, record)
                    elif actual_identity == before_identity:
                        residual = _remove_owned_paths(
                            layout,
                            list(_run_owned_paths(layout, record["run_id"])),
                        )
                        record["unresolved_owned_paths"] = [
                            str(path) for path in residual
                        ]
                        record["cleanup_required"] = bool(residual)
                        record["formal_identity_after"] = before_identity
                        record["formal_identity_confirmed"] = True
                        record["actionable_candidate"] = False
                        if residual:
                            record["recovery_required"] = True
                            record["settlement_checkpoint"] = "COMMIT_CLEANUP_RETRY_REQUIRED"
                            _write_run(layout, record)
                            raise RunContractError(
                                "RUN_SETTLEMENT_PENDING",
                                "interrupted commit kept the prior identity but owned paths remain",
                            )
                        record["recovery_required"] = False
                        _transition(record, RunState.FAILED)
                        interruption = RunContractError(
                            "COMMIT_INTERRUPTED_BEFORE_REPLACEMENT",
                            "interrupted commit kept the prior formal identity",
                        )
                        _failure_evidence(layout, record, "COMMITTING", interruption)
                        _write_history(layout, record, "FAILED")
                        _write_run(layout, record)
                        return _settle(layout, record, "FAILED_CLOSED")
                    else:
                        backup = layout.state_backups / record["run_id"]
                        record["recovery_backup_path"] = (
                            str(backup)
                            if backup.is_dir() and not backup.is_symlink()
                            else None
                        )
                        record["formal_identity_after"] = actual_identity
                        record["formal_identity_confirmed"] = False
                        record["actionable_candidate"] = False
                        record["recovery_required"] = True
                        record["unresolved_owned_paths"] = [
                            str(path)
                            for path in _existing_paths(
                                list(_run_owned_paths(layout, record["run_id"]))
                            )
                        ]
                        record["cleanup_required"] = bool(
                            record["unresolved_owned_paths"]
                        )
                        _transition(record, RunState.FAILED)
                        _transition(record, RunState.RECOVERING)
                        interruption = RunContractError(
                            "COMMIT_INTERRUPTED_WITH_MIXED_IDENTITY",
                            "interrupted commit requires backup recovery",
                        )
                        _failure_evidence(layout, record, "COMMITTING", interruption)
                        _write_history(layout, record, "RECOVERING")
                        _write_run(layout, record)
                        return RunSnapshot(
                            run_id=record["run_id"],
                            state=RunState.RECOVERING,
                            package_id=record["package_id"],
                            workspace_id=record["workspace_id"],
                            candidate_artifacts=(),
                        )
                disposition = record.get("settlement_disposition")
                formal_identity = record.get("settlement_formal_identity")
                if (disposition is None and record.get("actionable_candidate") is False
                        and RunState(record["state"]) == RunState.AWAITING_COMMIT):
                    # Compatibility for a 0.5.0 discard interrupted by Excel:
                    # accept only its own persisted history and unchanged identity.
                    path = _history_path(layout, record["run_id"])
                    if path.exists() or path.is_symlink():
                        legacy = read_stable_json(path, root=layout.root)
                        if (all(legacy.get(key) == record.get(key) for key in
                                ("run_id", "package_id", "package_identity", "workspace_id"))
                                and legacy.get("disposition") == "DISCARDED"
                                and legacy.get("formal_identity_after") == record["formal_identity_before"]):
                            disposition = "DISCARDED"
                            formal_identity = record["formal_identity_before"]
                if settlement_path.exists() or settlement_path.is_symlink():
                    settlement = read_stable_json(settlement_path, root=layout.root)
                    if settlement.get("run_id") != record["run_id"]:
                        raise RunContractError(
                            "INVALID_SETTLEMENT_CHECKPOINT",
                            "settlement checkpoint belongs to another run",
                        )
                    if (disposition is not None and disposition != settlement.get("disposition")):
                        raise RunContractError("INVALID_SETTLEMENT_CHECKPOINT", "settlement decision conflicts with active authority")
                    if (formal_identity is not None and formal_identity != settlement.get("formal_identity")):
                        raise RunContractError("INVALID_SETTLEMENT_CHECKPOINT", "settlement identity conflicts with active authority")
                    disposition = settlement.get("disposition")
                    formal_identity = settlement.get("formal_identity")
                if record.get("settlement_preserves_current") is True:
                    purposes = record.get("purpose_saves", {})
                    permitted = disposition in {"DISCARDED", "FAILED_CLOSED"} or (
                        disposition == "COMMITTED" and purposes
                        and any(item.get("state") == "saved" for item in purposes.values())
                        and all(item.get("state") != "installing" for item in purposes.values()))
                    if not permitted or record.get("recovery_required") is True:
                        raise RunContractError("RUN_SETTLEMENT_PENDING", "请先恢复未完成的提交。")
                    _assert_settlement_cleanup_resolved(layout, record)
                    return _settle(layout, record, disposition)
                if type(disposition) is not str or type(formal_identity) is not dict:
                    return None
                if (disposition == "COMMITTED" and record.get("report_protection_pending")
                        and record.get("settlement_pending_steps") == ["backup_protection"]
                        and record["state"] == RunState.SUCCEEDED.value):
                    # A durable commit needs only its captured candidate and cleanup;
                    # subsequent manual changes are never overwritten or called committed.
                    return _settle(layout, record, disposition)
                if _formal_identity(layout, expected_state=formal_identity.get("state")) != formal_identity:
                    raise RunContractError(
                        "FORMAL_IDENTITY_UNCONFIRMED",
                        "pending settlement formal identity cannot be confirmed",
                    )
                record["formal_identity_after"] = formal_identity
                record["formal_identity_confirmed"] = True
                # One idempotent settlement path owns both history and cleanup.
                return _settle(layout, record, disposition)
        finally:
            active.release_runtime_claim()

    def _stage_commit(
        self,
        active: ActivePackage,
        record: dict[str, object],
    ) -> tuple[Path, Path | None, Path]:
        layout = active.workspace
        run_root = layout.run_root(record["run_id"])
        candidate_directory = ensure_contained(run_root, run_root / validate_package_relative_path(record.get("candidate_subdirectory", "candidate")), must_exist=True)
        next_outputs = layout.outputs / f".next-{record['run_id']}"
        next_state: Path | None = None
        backup = layout.state_backups / record["run_id"]
        created_paths: list[Path] = []
        try:
            next_outputs.mkdir()
            created_paths.append(next_outputs)
            for item in record.get("preserved_outputs", ()):
                name = validate_package_relative_path(item["filename"])
                old_path = ensure_regular_file(layout.formal_output_current, layout.formal_output_current / name, must_exist=True)
                target = ensure_contained(next_outputs, next_outputs / name)
                target.parent.mkdir(parents=True, exist_ok=True)
                shutil.copyfile(old_path, target)
                if _sha256_file(target) != item["sha256"]:
                    raise RunContractError("FORMAL_IDENTITY_CHANGED", "previous output changed during staging")
            formal_artifacts = [
                item
                for item in record["candidate_artifacts"]
                if item["formal"] is True
            ]
            if not formal_artifacts:
                raise RunContractError(
                    "REQUIRED_DELIVERABLE_MISSING",
                    "candidate has no formal Excel deliverables",
                )
            for item in formal_artifacts:
                source = candidate_directory / item["filename"]
                relative_name = validate_package_relative_path(item["filename"])
                source = ensure_regular_file(candidate_directory, candidate_directory / relative_name, must_exist=True)
                target = ensure_contained(next_outputs, next_outputs / relative_name)
                target.parent.mkdir(parents=True, exist_ok=True)
                ensure_regular_file(next_outputs, target, must_exist=False)
                shutil.copyfile(source, target)
                if _sha256_file(target) != item["sha256"]:
                    raise RunContractError(
                        "COMMIT_STAGING_FAILED",
                        f"staged output differs for {item['deliverable_id']!r}",
                    )
            if active.manifest.lifecycle_mode == "cumulative_update":
                state = record["candidate_state"]
                if type(state) is not dict:
                    raise RunContractError(
                        "CANDIDATE_STATE_MISSING",
                        "candidate state is missing",
                    )
                next_state = layout.state_current.parent / f".next-{record['run_id']}"
                next_state.mkdir()
                created_paths.append(next_state)
                source = candidate_directory / state["filename"]
                target = next_state / "current_state.json"
                shutil.copyfile(source, target)
                if _sha256_file(target) != state["sha256"]:
                    raise RunContractError(
                        "COMMIT_STAGING_FAILED",
                        "staged state differs from the candidate",
                    )
            backup.mkdir()
            created_paths.append(backup)
            _copy_directory(layout.formal_output_current, backup / "outputs")
            _copy_directory(layout.state_current, backup / "state")
            from .history_restore import _files
            expected_files = {item["filename"]: {k: item[k] for k in ("sha256", "size_bytes")}
                              for item in record["formal_identity_before"]["outputs"]}
            if _files(layout.root, backup / "outputs") != expected_files:
                raise RunContractError("FORMAL_IDENTITY_CHANGED", "正式文件在备份期间变化，未覆盖。")
            prior_state = record["formal_identity_before"]["state"]
            copied_state = _files(layout.root, backup / "state").get("current_state.json")
            expected_state = None if prior_state is None else {k: prior_state[k] for k in ("sha256", "size_bytes")}
            if copied_state != expected_state:
                raise RunContractError("FORMAL_IDENTITY_CHANGED", "累计登记在备份期间变化，未覆盖。")
            _assert_formal_unchanged(layout, record["formal_identity_before"])
            atomic_write_json(
                backup / "formal_identity.json",
                record["formal_identity_before"],
                root=layout.root,
            )
            return next_outputs, next_state, backup
        except Exception as exc:
            cleanup_error: Exception | None = None
            for staged in reversed(created_paths):
                if not staged.exists():
                    continue
                try:
                    _safe_remove_tree(staged, layout.root)
                except Exception as cleanup_exc:
                    cleanup_error = cleanup_exc
            if cleanup_error is not None:
                unresolved = [
                    str(path)
                    for path in created_paths
                    if path.exists() or path.is_symlink()
                ]
                record["cleanup_required"] = True
                record["recovery_required"] = True
                record["unresolved_owned_paths"] = unresolved
                raise RunContractError(
                    "COMMIT_STAGING_CLEANUP_FAILED",
                    "commit staging failed and its temporary paths could not be removed",
                ) from cleanup_error
            if isinstance(exc, RunContractError):
                raise
            raise RunContractError(
                "COMMIT_STAGING_FAILED",
                "formal outputs/state could not be staged and backed up",
            ) from exc

    def _commit_transaction(
        self,
        active: ActivePackage,
        record: dict[str, object],
        step_hook: Callable[[str], None] | None,
    ) -> dict[str, object]:
        layout = active.workspace
        next_outputs, next_state, backup = self._stage_commit(active, record)
        previous_outputs = layout.outputs / f".previous-{record['run_id']}"
        previous_state = layout.state_current.parent / f".previous-{record['run_id']}"
        restore_outputs, restore_state = _restore_paths(layout, record["run_id"])
        outputs_swapped = False
        state_swapped = False
        try:
            if layout.formal_output_current.exists():
                replace_directory(layout.formal_output_current, previous_outputs)
                from .history_restore import _files
                expected_previous = {item["filename"]: {k: item[k] for k in ("sha256", "size_bytes")}
                                     for item in record["formal_identity_before"]["outputs"]}
                if _files(layout.root, previous_outputs) != expected_previous:
                    record["external_change_preserved"] = True
                    replace_directory(previous_outputs, layout.formal_output_current)
                    raise RunContractError("FORMAL_IDENTITY_CHANGED", "交换期间发现新的人工保存，已保留，未覆盖。")
            replace_directory(next_outputs, layout.formal_output_current)
            outputs_swapped = True
            if step_hook is not None:
                step_hook("outputs_replaced")
            if next_state is not None:
                if layout.state_current.exists():
                    replace_directory(layout.state_current, previous_state)
                    from .history_restore import _files
                    if _files(layout.root, previous_state) != _files(layout.root, backup / "state"):
                        record["external_change_preserved"] = True
                        replace_directory(previous_state, layout.state_current)
                        raise RunContractError("FORMAL_IDENTITY_CHANGED", "交换期间累计登记变化，已保留，停止自动恢复。")
                replace_directory(next_state, layout.state_current)
                state_swapped = True
                if step_hook is not None:
                    step_hook("state_replaced")
            after = _formal_identity(layout)
            expected_after = _expected_candidate_formal_identity(active, record)
            if after != expected_after:
                raise RunContractError(
                    "COMMIT_CONFIRMATION_FAILED",
                    "post-commit formal identity differs from the validated candidate",
                )
            if step_hook is not None:
                step_hook("confirmed")
            # Confirmed identities are the commit result. Housekeeping is outside
            # this rollback-bearing try and follows the durable COMMITTED record.
            _record_unresolved_paths(record, [previous_outputs, previous_state])
            return after
        except Exception as exc:
            # Do not let rollback delete a new external save in the installed set.
            from .history_restore import _files
            expected = _expected_candidate_formal_identity(active, record)
            expected_outputs = {item["filename"]: {k: item[k] for k in ("sha256", "size_bytes")}
                                for item in expected["outputs"]}
            output_changed = outputs_swapped and _files(layout.root, layout.formal_output_current) != expected_outputs
            expected_state = None if expected["state"] is None else {k: expected["state"][k] for k in ("sha256", "size_bytes")}
            state_changed = state_swapped and _files(layout.root, layout.state_current).get("current_state.json") != expected_state
            if record.get("external_change_preserved") or output_changed or state_changed:
                record["external_change_preserved"] = True
                raise RunContractError("ROLLBACK_FAILED", "事务期间发现新的人工修改；当前文件、原文件及备份均保留，未自动覆盖。") from exc
            rollback_error: Exception | None = None
            try:
                if state_swapped:
                    _restore_directory(
                        previous_state,
                        layout.state_current,
                        restore_state,
                    )
                elif previous_state.exists() and not layout.state_current.exists():
                    replace_directory(previous_state, layout.state_current)
                if outputs_swapped:
                    if previous_outputs.exists():
                        _restore_directory(
                            previous_outputs,
                            layout.formal_output_current,
                            restore_outputs,
                        )
                    else:
                        quarantined = backup / "uncommitted-outputs"
                        if quarantined.exists() or quarantined.is_symlink():
                            raise RunContractError(
                                "ROLLBACK_FAILED",
                                "rollback quarantine path already exists",
                            )
                        replace_directory(layout.formal_output_current, quarantined)
                elif previous_outputs.exists() and not layout.formal_output_current.exists():
                    replace_directory(previous_outputs, layout.formal_output_current)
                if _formal_identity(layout, expected_state=record["formal_identity_before"]["state"]) != record["formal_identity_before"]:
                    raise RunContractError(
                        "ROLLBACK_FAILED",
                        "formal identity differs after rollback",
                    )
                if previous_outputs.exists():
                    _safe_remove_tree(previous_outputs, layout.root)
                if previous_state.exists():
                    _safe_remove_tree(previous_state, layout.root)
            except Exception as rollback_exc:
                rollback_error = rollback_exc
            for staged in (next_outputs, next_state):
                if staged is not None and staged.exists():
                    try:
                        _safe_remove_tree(staged, layout.root)
                    except Exception:
                        pass
            if rollback_error is not None:
                raise RunContractError(
                    "ROLLBACK_FAILED",
                    f"commit failed and automatic rollback failed; backup={backup}",
                ) from rollback_error
            raise RunContractError(
                "COMMIT_FAILED_ROLLED_BACK",
                "commit failed and the prior formal identity was restored",
            ) from exc

    def _finalize_row_selection(self, active, record, included_row_ids):
        """Regenerate selection in an isolated directory before the normal atomic commit."""
        known = {x["id"] for x in record["row_selection"]}
        if (not isinstance(included_row_ids, tuple) or any(not isinstance(x, str) for x in included_row_ids)
                or len(set(included_row_ids)) != len(included_row_ids) or set(included_row_ids) - known):
            raise RunContractError("ROW_SELECTION_REQUIRED", "review and explicitly select candidate rows before saving")
        run_root = active.workspace.run_root(record["run_id"])
        original = run_root / "candidate"
        if active.manifest.lifecycle_mode == "generate_once":
            if not included_row_ids:
                raise RunContractError("ROW_SELECTION_REQUIRED", "至少选择一个已就绪的输出目的")
            declarations = {item.deliverable_id: item for item in active.manifest.deliverables if item.formal}
            artifacts = [item for item in record["candidate_artifacts"] if item["formal"]]
            if known != {item["deliverable_id"] for item in artifacts}:
                raise RunContractError("INVALID_ROW_SELECTION", "output choices must match the ready deliverables")
            for item in artifacts:
                name = validate_package_relative_path(item["filename"])
                if Path(name).parent.as_posix() != declarations[item["deliverable_id"]].display_name:
                    raise RunContractError("INVALID_ROW_SELECTION", "deliverable is not in its declared output folder")
            selected_folders = {declarations[key].display_name.casefold() for key in included_row_ids}
            record["preserved_outputs"] = [
                item for item in record["formal_identity_before"]["outputs"]
                if Path(item["filename"]).parts[0].casefold() not in selected_folders
            ]
            included = [item for item in record["candidate_artifacts"]
                        if not item["formal"] or item["deliverable_id"] in included_row_ids]
            record["candidate_artifacts"] = included
            record["included_row_ids"] = list(included_row_ids)
            _, record["candidate_result_identity"] = stable_json_identity(
                {"candidate_artifacts": included, "candidate_state": None})
            titles = [declarations[key].display_name for key in included_row_ids]
            atomic_write_json(run_root / "reports" / "row_selection.json",
                              {"included_row_ids": list(included_row_ids), "choices": record["row_selection"],
                               "selected_outputs": titles}, root=run_root)
            return
        # Protect against edits to the candidate in an external spreadsheet editor.
        for item in [*record["candidate_artifacts"], record["candidate_state"]]:
            path = ensure_regular_file(original, original / validate_package_relative_path(item["filename"]), must_exist=True)
            if _sha256_file(path) != item["sha256"]:
                raise RunContractError("CANDIDATE_IDENTITY_CHANGED", "candidate changed after validation")
        binding = self._load_active_runner_binding(active)
        if binding.package_identity != record["package_identity"]:
            raise RunContractError("PACKAGE_IDENTITY_CHANGED", "active package differs from the candidate")
        callback = getattr(binding.runner, "finalize_selection", None)
        if not callable(callback):
            raise RunContractError("INVALID_ROW_SELECTION", "package does not implement selection finalization")
        selected = run_root / ("candidate-selected-" + uuid.uuid4().hex)
        selected.mkdir()
        report_backups = []
        backup_root = run_root / ("reports-before-selection-" + uuid.uuid4().hex)
        try:
            result = callback(workspace=active.workspace, source_directory=original,
                candidate_directory=selected, state_value=read_stable_json(original / "current_state.json", root=original),
                included_row_ids=included_row_ids)
            if isinstance(result, PackageExecutionResult):
                result = replace(result, machine_diagnostics=_optional_notice_fallback(result.machine_diagnostics))
            candidates, state = _candidate_result(active, selected, result)
            diagnostic_path = run_root / "diagnostics" / "machine_diagnostics.json"
            diagnostic_value = read_stable_json(diagnostic_path, root=run_root)
            diagnostic_value["package_diagnostics"] = result.machine_diagnostics
            # 最终提示/诊断与旧候选必须一起保留：新增写入失败时回滚本次报告。
            backup_root.mkdir()
            report_paths = [run_root / "reports" / name for name in (
                "row_selection.json", "user_summary.txt", "user_detail.txt",
                "package_candidate_summary.txt", "package_candidate_detail.txt", "user_notices.json")]
            report_paths.append(diagnostic_path)
            for number, report_path in enumerate(report_paths):
                checked = ensure_regular_file(run_root, report_path, must_exist=False)
                backup = backup_root / str(number) if checked.exists() else None
                if backup is not None:
                    shutil.copyfile(checked, backup)
                report_backups.append((checked, backup))
            for item in candidates:
                if item["workspace_slot"] == "report" and item["formal"] is False:
                    name = selected.name + "-" + item["filename"]
                    target = run_root / "reports" / name
                    shutil.copyfile(selected / item["filename"], target)
                    item["persisted_report_filename"] = name
            atomic_write_json(run_root / "reports" / "row_selection.json",
                {"included_row_ids":list(included_row_ids), "choices":record["row_selection"],
                 "summary":result.user_summary},root=run_root)
            record["candidate_artifacts"] = candidates
            record["candidate_state"] = state
            _, record["candidate_result_identity"] = stable_json_identity({"candidate_artifacts":candidates,"candidate_state":state})
            record["candidate_subdirectory"] = selected.name
            record["included_row_ids"] = list(included_row_ids)
            # Settlement rewrites generic reports; history displays the package copy.
            # Keep that copy aligned with the actual selected candidate as well.
            for filename,content in (("user_summary.txt",result.user_summary),
                    ("user_detail.txt",result.user_detail),
                    ("package_candidate_summary.txt",result.user_summary),
                    ("package_candidate_detail.txt",result.user_detail)):
                (run_root / "reports" / filename).write_text(content + "\n",encoding="utf-8")
            notice_report = _notice_report(result, diagnostic_value.get("input_notices", ()))
            notice_path = run_root / "reports" / "user_notices.json"
            if notice_report is not None:
                atomic_write_json(notice_path, notice_report, root=run_root)
            elif notice_path.exists() or notice_path.is_symlink():
                ensure_regular_file(run_root, notice_path, must_exist=True).unlink()
            atomic_write_json(diagnostic_path, diagnostic_value, root=run_root)
        except Exception:
            try:
                for report_path, backup in report_backups:
                    if backup is not None:
                        replace_file(backup, report_path)
                    elif report_path.exists() or report_path.is_symlink():
                        ensure_regular_file(run_root, report_path, must_exist=True).unlink()
                _safe_remove_tree(backup_root, active.workspace.root)
            finally:
                _safe_remove_tree(selected, active.workspace.root)
            raise
        else:
            _safe_remove_tree(backup_root, active.workspace.root)

    def commit_candidate(
        self,
        *,
        step_hook: Callable[[str], None] | None = None,
        included_row_ids: tuple[str, ...] | None = None,
        expected_run_id: str | None = None,
    ) -> RunSnapshot:
        active = self._active()
        try:
            with workspace_mutation_lock(active.workspace):
                return self._commit_candidate_locked(active, step_hook=step_hook, included_row_ids=included_row_ids, expected_run_id=expected_run_id)
        finally:
            active.release_runtime_claim()

    def _commit_candidate_locked(
        self,
        active: ActivePackage,
        *,
        step_hook: Callable[[str], None] | None = None,
        included_row_ids: tuple[str, ...] | None = None,
        expected_run_id: str | None = None,
    ) -> RunSnapshot:
        layout = active.workspace
        record = self._active_record(layout)
        if expected_run_id is not None and record["run_id"] != expected_run_id:
            raise RunContractError("CANDIDATE_ACTION_NOT_AVAILABLE", "当前候选已变化，请重新核对。")
        if (RunState(record["state"]) != RunState.AWAITING_COMMIT
                or record.get("settlement_disposition") is not None
                or record.get("actionable_candidate") is not True):
            raise RunContractError(
                "CANDIDATE_ACTION_NOT_AVAILABLE",
                "commit requires AWAITING_COMMIT",
            )
        if active.manifest.lifecycle_mode == "generate_once" and "row_selection" in record:
            from .purpose_outputs import commit_purposes
            return commit_purposes(self, active, record, included_row_ids, step_hook)
        _assert_formal_unchanged(layout, record["formal_identity_before"])
        if "row_selection" in record:
            self._finalize_row_selection(active, record, included_row_ids)
            _assert_formal_unchanged(layout, record["formal_identity_before"])
        elif included_row_ids is not None:
            raise RunContractError("INVALID_ROW_SELECTION", "this package has no row selection")
        _transition(record, RunState.COMMITTING)
        _write_run(layout, record)
        try:
            record["formal_identity_after"] = self._commit_transaction(
                active,
                record,
                step_hook,
            )
            if "outputs.manual-save-backup.v1" in active.manifest.provided_business_capabilities:
                try:
                    from .report_versions import protect_current
                    protect_current(layout.root)
                    record["report_protection_pending"] = False
                except Exception:
                    # Formal commit succeeded; keep its transaction truth and expose the retry.
                    record["report_protection_pending"] = True
            record["formal_identity_confirmed"] = True
            record["actionable_candidate"] = False
            _transition(record, RunState.SUCCEEDED)
            record["settlement_disposition"] = "COMMITTED"
            record["settlement_formal_identity"] = record["formal_identity_after"]
            record["settlement_checkpoint"] = "FORMAL_IDENTITY_COMMITTED"
            _write_run(layout, record)
            return _settle(layout, record, "COMMITTED")
        except RunContractError as exc:
            if RunState(record["state"]) in {RunState.SUCCEEDED, RunState.IDLE}:
                record["settlement_checkpoint"] = "SETTLEMENT_RETRY_REQUIRED"
                try:
                    _write_run(layout, record)
                except RunContractError:
                    pass
                raise RunContractError(
                    "RUN_SETTLEMENT_PENDING",
                    "formal identity is committed; retry durable settlement",
                ) from exc
            _transition(record, RunState.FAILED)
            record["actionable_candidate"] = False
            backup = layout.state_backups / record["run_id"]
            record["recovery_backup_path"] = (
                str(backup)
                if backup.is_dir() and not backup.is_symlink()
                else None
            )
            residual = _existing_paths(
                list(_run_owned_paths(layout, record["run_id"]))
            )
            if residual:
                _record_unresolved_paths(record, residual)
            if exc.code == "ROLLBACK_FAILED":
                record["formal_identity_confirmed"] = False
                record["recovery_required"] = True
                _transition(record, RunState.RECOVERING)
            elif exc.code == "COMMIT_STAGING_CLEANUP_FAILED":
                record["formal_identity_confirmed"] = (
                    _formal_identity(layout, expected_state=record["formal_identity_before"]["state"]) == record["formal_identity_before"]
                )
                record["recovery_required"] = True
            else:
                record["formal_identity_confirmed"] = (
                    _formal_identity(layout, expected_state=record["formal_identity_before"]["state"]) == record["formal_identity_before"]
                )
                record["recovery_required"] = bool(residual)
            _failure_evidence(layout, record, "COMMITTING", exc)
            _write_history(layout, record, record["state"])
            _write_run(layout, record)
            raise

    def close_failed_run(self) -> RunSnapshot:
        active = self._active()
        try:
            with workspace_mutation_lock(active.workspace):
                return self._close_failed_run_locked(active)
        finally:
            active.release_runtime_claim()

    def _close_failed_run_locked(self, active: ActivePackage) -> RunSnapshot:
        layout = active.workspace
        record = self._active_record(layout)
        if RunState(record["state"]) != RunState.FAILED:
            raise RunContractError(
                "CLOSE_FAILED_RUN_NOT_AVAILABLE",
                "close_failed_run requires FAILED",
            )
        if (
            record.get("recovery_required") is not False
            or record.get("actionable_candidate") is not False
            or record.get("reports_persisted") is not True
            or record.get("diagnostics_persisted") is not True
            or record.get("history_persisted") is not True
            or record.get("cleanup_required") is not False
            or record.get("unresolved_owned_paths") != []
        ):
            raise RunContractError(
                "CLOSE_FAILED_RUN_PRECONDITION",
                "recovery, candidate, report, diagnostics, or history is unresolved",
            )
        _assert_settlement_cleanup_resolved(layout, record)
        record.update(formal_identity_after=None, formal_identity_confirmed=False,
                      settlement_preserves_current=True)
        return _settle(layout, record, "FAILED_CLOSED")

    def retry_failed_run(
        self,
        material_snapshots: tuple[MaterialSnapshot, ...],
        services: KernelServiceBundle,
        authorization: RunAuthorization,
    ) -> RunSnapshot:
        active = self._active()
        try:
            with workspace_mutation_lock(active.workspace):
                return self._retry_failed_run_locked(
                    active,
                    material_snapshots,
                    self._load_active_runner_binding(active),
                    services,
                    authorization,
                )
        finally:
            active.release_runtime_claim()

    def _retry_failed_run_for_test(
        self,
        material_snapshots: tuple[MaterialSnapshot, ...],
        runner: PackageRunner,
        services: KernelServiceBundle,
        authorization: RunAuthorization,
    ) -> RunSnapshot:
        active = self._active()
        try:
            with workspace_mutation_lock(active.workspace):
                return self._retry_failed_run_locked(
                    active,
                    material_snapshots,
                    self._test_runner_binding(active, runner),
                    services,
                    authorization,
                )
        finally:
            active.release_runtime_claim()

    def _retry_failed_run_locked(
        self,
        active: ActivePackage,
        material_snapshots: tuple[MaterialSnapshot, ...],
        binding: _RunnerBinding,
        services: KernelServiceBundle,
        authorization: RunAuthorization,
    ) -> RunSnapshot:
        layout = active.workspace
        record = self._active_record(layout)
        _assert_retry_available(layout, record)
        old_run_id = record["run_id"]
        candidate = layout.run_root(old_run_id) / "candidate"
        if candidate.exists():
            _safe_remove_tree(candidate, layout.root)
        atomic_write_json(
            layout.run_root(old_run_id) / "settlement.json",
            {
                "schema_version": SETTLEMENT_SCHEMA,
                "run_id": old_run_id,
                "disposition": "RETRIED_WITH_NEW_RUN_ID",
                "formal_identity": record["formal_identity_before"],
            },
            root=layout.root,
        )
        atomic_write_json(
            layout.run_root(old_run_id) / "run.json",
            record,
            root=layout.root,
        )
        _assert_settlement_cleanup_resolved(layout, record)
        _unlink_active_claim(layout, old_run_id)
        new_run = self._start_run_locked(
            active,
            material_snapshots,
            binding,
            services,
            authorization,
        )
        if new_run.run_id == old_run_id:
            raise AssertionError("retry reused a run identity")
        return new_run

    def recover(self) -> RunSnapshot:
        active = self._active()
        try:
            with workspace_mutation_lock(active.workspace):
                return self._recover_locked(active)
        finally:
            active.release_runtime_claim()

    def _recover_locked(self, active: ActivePackage) -> RunSnapshot:
        layout = active.workspace
        record = self._active_record(layout)
        current = RunState(record["state"])
        if record.get("external_change_preserved"):
            raise RunContractError("RECOVERY_EVIDENCE_MISSING", "事务期间发生人工修改，原件及备份已保留；请通过工作区管理保留现场，不能自动覆盖。")
        if current == RunState.FAILED and record.get("recovery_required") is True:
            _transition(record, RunState.RECOVERING)
            _write_run(layout, record)
        elif current != RunState.RECOVERING:
            raise RunContractError("RECOVERY_NOT_AVAILABLE", "recover requires RECOVERING")
        cleanup_only = False
        try:
            unresolved = record.get("unresolved_owned_paths", [])
            if type(unresolved) is not list or any(
                type(value) is not str for value in unresolved
            ):
                raise RunContractError(
                    "RECOVERY_EVIDENCE_MISSING",
                    "owned recovery paths are invalid",
                )
            registered_paths = [Path(value) for value in unresolved]
            for path in registered_paths:
                if path.exists() or path.is_symlink():
                    ensure_contained(layout.root, path, must_exist=True)
            cleanup_only = (
                record.get("cleanup_required") is True
                and record.get("formal_identity_confirmed") is True
                and _formal_identity(layout, expected_state=record["formal_identity_before"]["state"]) == record["formal_identity_before"]
            )
            if cleanup_only:
                cleanup_targets = list(
                    dict.fromkeys(
                        registered_paths
                        + list(_run_owned_paths(layout, record["run_id"]))
                    )
                )
                residual = _remove_owned_paths(layout, cleanup_targets)
                record["unresolved_owned_paths"] = [
                    str(path) for path in residual
                ]
                record["cleanup_required"] = bool(residual)
                if residual:
                    raise RunContractError(
                        "RECOVERY_CONFIRMATION_FAILED",
                        "owned staging paths remain after cleanup",
                    )
                actual = _formal_identity(
                    layout, expected_state=record["formal_identity_before"]["state"]
                )
                if actual != record["formal_identity_before"]:
                    raise RunContractError(
                        "RECOVERY_CONFIRMATION_FAILED",
                        "formal identity changed during staging cleanup recovery",
                    )
                record["formal_identity_after"] = actual
                record["formal_identity_confirmed"] = True
                record["recovery_required"] = False
                _write_history(layout, record, "RECOVERED")
                _write_run(layout, record)
                return _settle(layout, record, "RECOVERED")
            backup_value = record.get("recovery_backup_path")
            if type(backup_value) is not str:
                raise RunContractError(
                    "RECOVERY_EVIDENCE_MISSING",
                    "recovery backup is missing",
                )
            backup = Path(backup_value)
            ensure_contained(layout.root, backup, must_exist=True)
            expected = read_stable_json(
                backup / "formal_identity.json",
                root=layout.root,
            )
            for path in registered_paths:
                try:
                    path.relative_to(backup)
                except ValueError:
                    continue
                raise RunContractError(
                    "RECOVERY_EVIDENCE_MISSING",
                    "owned cleanup path overlaps the immutable recovery backup",
                )
            cleanup_targets = list(
                dict.fromkeys(
                    registered_paths
                    + list(_run_owned_paths(layout, record["run_id"]))
                )
            )
            residual = _remove_owned_paths(layout, cleanup_targets)
            record["unresolved_owned_paths"] = [str(path) for path in residual]
            record["cleanup_required"] = bool(residual)
            if residual:
                raise RunContractError(
                    "RECOVERY_CONFIRMATION_FAILED",
                    "owned transaction paths remain before backup restore",
                )
            restore_outputs, restore_state = _restore_paths(
                layout,
                record["run_id"],
            )
            _restore_directory(
                backup / "outputs",
                layout.formal_output_current,
                restore_outputs,
            )
            _restore_directory(
                backup / "state",
                layout.state_current,
                restore_state,
            )
            residual = _existing_paths(
                list(_run_owned_paths(layout, record["run_id"]))
            )
            record["unresolved_owned_paths"] = [str(path) for path in residual]
            record["cleanup_required"] = bool(residual)
            if residual:
                raise RunContractError(
                    "RECOVERY_CONFIRMATION_FAILED",
                    "owned restore paths remain after backup restore",
                )
            actual = _formal_identity(
                    layout, expected_state=record["formal_identity_before"]["state"]
                )
            if actual != expected or actual != record["formal_identity_before"]:
                raise RunContractError(
                    "RECOVERY_CONFIRMATION_FAILED",
                    "restored formal identity differs from the recorded prior identity",
                )
            record["formal_identity_after"] = actual
            record["formal_identity_confirmed"] = True
            record["recovery_required"] = False
            record["cleanup_required"] = False
            record["unresolved_owned_paths"] = []
            _write_history(layout, record, "RECOVERED")
            _write_run(layout, record)
            return _settle(layout, record, "RECOVERED")
        except Exception as exc:
            _transition(record, RunState.FAILED)
            identity_confirmed = False
            if cleanup_only:
                try:
                    identity_confirmed = (
                        _formal_identity(layout, expected_state=record["formal_identity_before"]["state"]) == record["formal_identity_before"]
                    )
                except Exception:
                    pass
            record["formal_identity_confirmed"] = identity_confirmed
            record["recovery_required"] = True
            _record_unresolved_paths(
                record,
                list(_run_owned_paths(layout, record["run_id"])),
            )
            _failure_evidence(layout, record, "RECOVERING", exc)
            _write_history(layout, record, "RECOVERY_FAILED")
            _write_run(layout, record)
            raise RunContractError(
                "RECOVERY_FAILED",
                "recovery did not confirm the formal identity",
            ) from exc
