"""Dispatch one click without running conversions or AI in a Streamlit cycle.

Only the existing application lock and Phase B persistent run/transaction
contracts authorize work. The thread registry is an observation/deduplication
handle, not a job queue, recovery mechanism or second business state machine.
"""

from __future__ import annotations

import copy
import os
import time
from dataclasses import dataclass, field
from pathlib import Path
from threading import Event, Lock, Thread
from uuid import uuid4
from typing import Callable

from local_doc_output.phase_b.errors import (
    RunInputCancelled, operation_stage_observer, operational_diagnostic, conversion_recovery_observer,
)
from .config import AppConfig
from .feedback import _utc_now, write_observation
from .lifecycle import ApplicationLifecycleBusy, application_lifecycle_lock

_REGISTRY_LOCK = Lock()
_OPERATIONS: dict[str, "ExecutionObservation"] = {}


@dataclass(slots=True)
class ExecutionObservation:
    """A live observer of one immutable click; no business result is held here."""

    operation_id: str
    started_monotonic: float
    payload: dict[str, object]
    done: Event = field(default_factory=Event)
    lock: Lock = field(default_factory=Lock)
    last_stage_monotonic: float = field(default_factory=time.monotonic)
    support_write_failed: bool = False
    stop_requested: Event = field(default_factory=Event)
    live_measurement: Callable[[], dict] | None = field(default=None, repr=False)

    def snapshot(self) -> dict[str, object]:
        with self.lock:
            value = copy.deepcopy(self.payload)
            now = time.monotonic()
            if not self.done.is_set():
                value["elapsed_ms"] = round((now - self.started_monotonic) * 1000)
                stages = value.setdefault("stage_elapsed_ms", {})
                stage = str(value["stage"])
                stages[stage] = int(stages.get(stage, 0)) + round((now - self.last_stage_monotonic) * 1000)
        # Read safe live counters after releasing the observation lock. A slow
        # request must remain visible before the worker reaches its final report.
        if self.live_measurement is not None and not self.done.is_set():
            try:
                measured = self.live_measurement()
                value["attempts"] = measured.get("attempts", [])
                value["counters"] = {key: item for key, item in measured.items()
                                     if type(item) is int and item >= 0}
            except Exception:
                pass  # Progress observation cannot interrupt the actual work.
        return value

    def finish_preflight(self, skipped, snapshots) -> None:
        # 隔离的文件仍交给规格包出提示；仅在维护记录里汇入未读到的文件。
        diagnostics = list(skipped)
        for item in snapshots:
            diagnostic = item.content_view.operation_diagnostic
            if diagnostic:
                diagnostics.append({**diagnostic, "source_names": [item.source_name]})
        with self.lock:
            self.payload["preflight_complete"] = True
            self.payload["skipped_inputs"] = diagnostics

    def stage(self, stage: str, *, run_id: str | None = None) -> None:
        with self.lock:
            now = time.monotonic()
            old = str(self.payload["stage"])
            timings = self.payload.setdefault("stage_elapsed_ms", {})
            timings[old] = int(timings.get(old, 0)) + round((now - self.last_stage_monotonic) * 1000)
            self.last_stage_monotonic = now
            if stage == "FAILED" and old != "FAILED":
                self.payload["failure_stage"] = old
            self.payload["stage"] = stage
            self.payload["observed_at"] = _utc_now()
            self.payload["elapsed_ms"] = round((now - self.started_monotonic) * 1000)
            if run_id is not None:
                self.payload["run_id"] = run_id


def _key(config: AppConfig) -> str:
    return os.path.normcase(os.path.abspath(config.control_path))


def current_execution(config: AppConfig) -> ExecutionObservation | None:
    with _REGISTRY_LOCK:
        return _OPERATIONS.get(_key(config))


def _persist(config: AppConfig, operation: ExecutionObservation) -> None:
    try:
        write_observation(config.control_path, operation.snapshot())
    except Exception:
        # Support I/O cannot replace a successful candidate or the root failure.
        operation.support_write_failed = True


def request_execution(config: AppConfig, batch, *, package_identity: str,
                      manifest_identity: str, workspace_id: str,
                      regenerate: bool = False, run_options=None, declared_options=None) -> tuple[ExecutionObservation, bool]:
    """Register before returning/rerendering, so rapid repeated clicks coalesce."""
    from .services import IncomingBatch
    if not isinstance(config, AppConfig) or not isinstance(batch, IncomingBatch):
        raise TypeError("config and batch must be application contracts")
    if type(regenerate) is not bool:
        raise TypeError("regenerate must be explicit")
    from .reference_inputs import INPUT_CAPABILITY, batch_is_reference
    if getattr(batch, "input_policy", None) in {INPUT_CAPABILITY, "inputs.declared-selection.v1"} and not batch.ready:
        from .services import IncomingContractError
        raise IncomingContractError("INCOMING_COMBINATION_INVALID",
                                    "；".join(batch.issues) or "请补齐出货 PI 和一种包装来源。")
    if run_options is not None and (type(run_options) is not dict or set(run_options) - {"workbook_mode", "include_customer_packaging_details"}
            or run_options.get("workbook_mode", "separate") not in {"combined", "separate"}
            or type(run_options.get("include_customer_packaging_details", False)) is not bool):
        raise ValueError("invalid package run options")
    if declared_options is not None and type(declared_options) is not dict:
        raise ValueError("declared package options must be an object")
    if batch.input_policy == "inputs.declared-selection.v1":
        frozen_options = dict(batch.declared_options)
        if declared_options is not None and declared_options != frozen_options:
            raise ValueError("execution options differ from the inspected input selection")
        declared_options = frozen_options
    elif batch.declared_options:
        frozen_options = dict(batch.declared_options)
        if declared_options is not None and declared_options != frozen_options:
            raise ValueError("本次材料选择与输出选项不一致，请重新检查。")
        declared_options = frozen_options
    if batch_is_reference(batch) and (run_options or {}).get("include_customer_packaging_details", False):
        raise ValueError("参考方案不能导出为实际产品包装明细。")
    with _REGISTRY_LOCK:
        current = _OPERATIONS.get(_key(config))
        if current is not None and not current.done.is_set():
            return current, False
        now = time.monotonic()
        operation = ExecutionObservation(uuid4().hex, now, {
            "operation_id": None, "started_at": _utc_now(), "observed_at": _utc_now(),
            "completed_at": None, "stage": "WAITING", "run_id": None,
            "package_id": batch.package_id, "workspace_id": workspace_id,
            "package_identity": package_identity, "manifest_identity": manifest_identity,
            "material_count": len(batch.files), "material_bytes": batch.total_bytes,
            "source_names": [item.source_name for item in batch.files],
            "model_concurrency": config.model_concurrency, "producer_pid": os.getpid(),
            "stage_elapsed_ms": {}, "regeneration_requested": regenerate,
            "preflight_complete": False,
            "run_options": copy.deepcopy(run_options or {}),
            "declared_options": copy.deepcopy(declared_options),
        })
        operation.last_stage_monotonic = now
        operation.payload["operation_id"] = operation.operation_id
        _OPERATIONS[_key(config)] = operation
        try:
            Thread(target=_execute, args=(config, batch, operation),
                   name=f"ldos-run-{operation.operation_id[:8]}", daemon=True).start()
        except BaseException:
            _OPERATIONS.pop(_key(config), None)
            raise
        return operation, True


def _execute(config: AppConfig, batch, operation: ExecutionObservation) -> None:
    services = None
    observer = operation.stage
    try:
        # A render currently holding the ordinary lock gets to finish. Other
        # processes are still excluded before any conversion or model request.
        with application_lifecycle_lock(config.control_path, timeout_seconds=5.0):
            from . import dependencies
            from .activity import data_volume_bucket, prepare_run_performance_context
            from .services import (
                IncomingContractError,
                runtime_configuration,
                snapshot_incoming,
                bind_view_run_performance,
            )
            from local_doc_output.phase_b.packages import PhaseBPackageManager
            from local_doc_output.phase_b.runtime import KernelServiceBundle, PhaseBKernel
            from local_doc_output.phase_b.ui_model import build_app_view
            from local_doc_output_app import __version__ as app_version
            from local_doc_output import __version__ as kernel_version

            dependency_operation = dependencies.current_operation(config)
            if dependency_operation is not None and not dependency_operation.done.is_set():
                raise ApplicationLifecycleBusy("dependency operation is active")
            manager = PhaseBPackageManager(config.data_path)
            active = manager.active()
            if active is None:
                raise IncomingContractError("INCOMING_PACKAGE_MISSING", "请先启用功能。")
            try:
                installed = active.installed
                expected = operation.payload
                if (installed.package_id != batch.package_id
                        or installed.package_identity != expected["package_identity"]
                        or installed.manifest_identity != expected["manifest_identity"]
                        or installed.workspace_id != expected["workspace_id"]
                        or active.workspace.root != batch.workspace_root):
                    raise IncomingContractError("INCOMING_CONTEXT_CHANGED", "功能或工作区已变化，请重新开始。")
                function_id = next(iter(active.manifest.provided_business_capabilities), active.manifest.package_id)
                from .packing_handoff import enabled as handoff_enabled
                handoff_selected = handoff_enabled(
                    active.manifest,
                    batch.declared_options,
                    manager=manager,
                    workspace=active.workspace.root,
                )
                services, authorization, readiness = runtime_configuration(config, active, material_count=len(batch.files),
                    run_options=copy.deepcopy(operation.payload.get("run_options", {})),
                    **({"declared_options": copy.deepcopy(operation.payload["declared_options"])}
                       if operation.payload.get("declared_options") is not None else {}))
            finally:
                active.release_runtime_claim()
            from local_doc_output.ai_structuring import AI_TEXT_GENERATION_CAPABILITY
            if services is not None:
                service = services.services.get(AI_TEXT_GENERATION_CAPABILITY)
                measurement = getattr(service, "operational_snapshot", None)
                if callable(measurement):
                    operation.live_measurement = measurement
            view = build_app_view(manager, readiness)
            if (str(view.run_state).upper() != "IDLE" or not view.workspace_stable_idle
                    or not view.actions["run"].enabled or not readiness.ready
                    or services is None or authorization is None):
                raise IncomingContractError("INCOMING_RUN_NOT_READY", "当前处理未结束或设置未就绪，请查看工作页。")
            with operation.lock:
                operation.payload.update({"app_version": app_version, "runtime_version": kernel_version,
                                          "config_identity": authorization.config_identity,
                                          "model_concurrency": services.services["run.model_concurrency"]})
            from .feedback import read_observations
            import statistics
            try:
                prior = read_observations(config.control_path)
            except (OSError, ValueError):
                prior = ()
                operation.support_write_failed = True
            similar = [row["elapsed_ms"] for row in prior
                       if row.get("stage") == "AWAITING_COMMIT" and row.get("completed_at")
                       and row.get("config_identity") == authorization.config_identity
                       and row.get("package_identity") == operation.payload["package_identity"]
                       and row.get("app_version") == app_version and row.get("runtime_version") == kernel_version
                       and row.get("material_count") == len(batch.files)
                       and data_volume_bucket(row.get("material_bytes") or 0, row.get("material_count") or 0)
                           == data_volume_bucket(batch.total_bytes, len(batch.files))
                       and type(row.get("elapsed_ms")) is int and row["elapsed_ms"] > 0][:8]
            if len(similar) >= 3:
                median = statistics.median(similar)
                deviation = statistics.median(abs(value - median) for value in similar)
                if deviation <= median * 0.5:
                    with operation.lock:
                        operation.payload["estimate_lower_ms"] = round(max(0, median - max(deviation * 2, median * 0.25)))
                        operation.payload["estimate_upper_ms"] = round(median + max(deviation * 2, median * 0.25))
                        operation.payload["estimate_samples"] = len(similar)
            with operation.lock:
                operation.payload["tool_paths"] = [path for path in dependencies.effective_snapshot(config)["executables"].values() if path]
            observer("PREFLIGHT")
            _persist(config, operation)
            conversion_batch = None
            tools_before = None
            def content_options(selected_batch):
                nonlocal conversion_batch, tools_before
                conversion_batch = selected_batch
                tools_before = dependencies.preflight_dependency_identity(config, selected_batch)
                return {**dependencies.renderer_options(config, selected_batch), 'conversion_identity': tools_before}
            with (operation_stage_observer(lambda stage, run_id=None: _observe(config, operation, stage, run_id)),
                  conversion_recovery_observer(lambda event: _observe_conversion_recovery(config, operation, event))):
                # Snapshot identities first; the package selects which sources
                # require decoding before any conversion tools are acquired.
                skipped = []
                snapshots = snapshot_incoming(manager, batch, skipped=skipped,
                    stop_requested=operation.stop_requested.is_set,
                    regenerate=bool(operation.payload["regeneration_requested"]),
                    content_options_factory=content_options)
                if (conversion_batch is not None and
                        dependencies.preflight_dependency_identity(config, conversion_batch) != tools_before):
                    raise IncomingContractError("INCOMING_TOOL_CHANGED", "本次检查期间转换工具发生变化，请重新开始。")
                from .material_skips import bind_prepared_inputs
                services, effective_batch = bind_prepared_inputs(services, batch, snapshots, skipped)
                operation.finish_preflight(skipped, snapshots)
                prepare_run_performance_context(config.control_path,
                    package_id=batch.package_id, function_id=function_id,
                    data_bucket=data_volume_bucket(batch.total_bytes, len(batch.files)), stage="run",
                    app_version=app_version, runtime_version=f"{kernel_version} (phase-b-kernel:v1)",
                    total_bytes=batch.total_bytes, material_count=len(batch.files),
                    operation_started_at=str(operation.payload["started_at"]))
                from .services import bind_deferred_visuals
                services = bind_deferred_visuals(services, snapshots,
                    lambda: dependencies.renderer_options(config, effective_batch, on_demand=True))
                request_options = services.services.get("run.request-options")
                if callable(request_options):
                    from dataclasses import replace
                    def observed_request(request):
                        observer("AWAITING_INPUT")
                        _persist(config, operation)
                        try:
                            return request_options(request)
                        finally:
                            observer("EXECUTING")
                    services = replace(services, services={**services.services, "run.request-options": observed_request})
                services = KernelServiceBundle(services.capabilities,
                    {**services.services, "run.stop-requested": operation.stop_requested.is_set})
                candidate = PhaseBKernel(manager).start_run(snapshots, services, authorization)
                if candidate.state.value == "AWAITING_COMMIT" and handoff_selected:
                    from .packing_handoff import prepare
                    prepare(config, manager, batch.workspace_root, candidate.run_id)
            # The kernel has released its runtime claim; use its durable view,
            # never synthesize candidate/SUCCEEDED status from the worker thread.
            view = build_app_view(manager, readiness)
            stopped = operation.stop_requested.is_set() and str(view.run_state).upper() == "IDLE"
            observer("STOPPED" if stopped else str(view.run_state), run_id=view.run_id)
            try:
                bind_view_run_performance(config, view, force_completed=True)
            except Exception:
                operation.support_write_failed = True
    except ApplicationLifecycleBusy:
        observer("BUSY")
    except Exception as exc:
        if isinstance(exc, RunInputCancelled) and operation.stop_requested.is_set():
            observer("STOPPED")
        else:
            observed = operation.snapshot()
            stage = str(observed.get("failure_stage") or observed["stage"])
            diagnostic = operational_diagnostic(exc, stage=stage)
            with operation.lock:
                operation.payload["diagnostic"] = diagnostic
            observer("FAILED")
    finally:
        if services is not None:
            try:
                from local_doc_output.ai_structuring import AI_TEXT_GENERATION_CAPABILITY
                service = services.services.get(AI_TEXT_GENERATION_CAPABILITY)
                snapshot = getattr(service, "operational_snapshot", None)
                if callable(snapshot):
                    measured = snapshot()
                    with operation.lock:
                        operation.payload["attempts"] = measured.get("attempts", [])
                        diagnostic = operation.payload.get("diagnostic")
                        if isinstance(diagnostic, dict):
                            for key in ("attempts", "provider_calls_used", "provider_call_budget", "invocations"):
                                if key in measured:
                                    diagnostic[key] = measured[key]
                        operation.payload["counters"] = {key: value for key, value in measured.items() if type(value) is int and value >= 0}
            except Exception:
                operation.support_write_failed = True
        with operation.lock:
            operation.payload["completed_at"] = _utc_now()
            operation.payload["elapsed_ms"] = round((time.monotonic() - operation.started_monotonic) * 1000)
        # Persist before signalling the UI; no-run failures survive refresh and
        # restart. A new process never replays these observation files as jobs.
        _persist(config, operation)
        operation.done.set()


def _observe_conversion_recovery(config: AppConfig, operation: ExecutionObservation, event: dict) -> None:
    with operation.lock:
        operation.payload.setdefault("conversion_recoveries", []).append(event)
    _persist(config, operation)


def _observe(config: AppConfig, operation: ExecutionObservation, stage: str, run_id: str | None) -> None:
    operation.stage(stage, run_id=run_id)
    _persist(config, operation)
