"""Pure declaration-driven view model for the stable Streamlit shell."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from .errors import RunContractError, WorkspaceContractError
from .manifest import PhaseBManifest, UITabDeclaration
from .packages import PhaseBPackageManager
from .runtime import RunState
from .workspaces import ensure_contained, ensure_regular_file, regular_tree_files, is_workspace_stable_idle, read_stable_json


@dataclass(frozen=True, slots=True)
class ServiceReadiness:
    ready: bool
    provider_label: str
    model_label: str
    detail: str


@dataclass(frozen=True, slots=True)
class ActionAvailability:
    enabled: bool
    reason: str


@dataclass(frozen=True, slots=True)
class InstalledPackageView:
    package_id: str
    package_version: str
    display_name: str


@dataclass(frozen=True, slots=True)
class ArtifactBindingView:
    deliverable_id: str
    path: Path


@dataclass(frozen=True, slots=True)
class PhaseBAppView:
    installed_packages: tuple[InstalledPackageView, ...]
    active_manifest: PhaseBManifest | None
    active_package_id: str | None
    workspace_path: Path | None
    workspace_stable_idle: bool
    run_id: str | None
    run_state: str
    service_readiness: ServiceReadiness
    tabs: tuple[UITabDeclaration, ...]
    candidate_artifacts: tuple[ArtifactBindingView, ...]
    formal_output_artifacts: tuple[ArtifactBindingView, ...]
    candidate_paths: tuple[Path, ...]
    formal_output_paths: tuple[Path, ...]
    report_paths: tuple[Path, ...]
    diagnostic_paths: tuple[Path, ...]
    history_paths: tuple[Path, ...]
    backup_paths: tuple[Path, ...]
    actions: dict[str, ActionAvailability]
    settlement_disposition: str | None = None
    settlement_pending_steps: tuple[str, ...] = ()
    settlement_operation: dict[str, object] | None = None
    settlement_error: dict[str, object] | None = None


def _availability(enabled: bool, reason: str) -> ActionAvailability:
    return ActionAvailability(enabled, "" if enabled else reason)


def _paths(root: Path, directory: Path, pattern: str = "*", *, recursive: bool = False) -> tuple[Path, ...]:
    if not directory.exists():
        return ()
    try:
        resolved_directory = ensure_contained(root, directory, must_exist=True)
        if not resolved_directory.is_dir():
            raise WorkspaceContractError(
                "INVALID_WORKSPACE_LAYOUT",
                "UI artifact directory is not a directory",
            )
        result: list[Path] = []
        files = regular_tree_files(root, resolved_directory) if recursive else resolved_directory.glob(pattern)
        for path in files:
            resolved = ensure_contained(root, path, must_exist=True)
            if path.is_symlink() or not resolved.is_file():
                raise WorkspaceContractError(
                    "WORKSPACE_LINK_FORBIDDEN",
                    "UI artifact path is indirect or not a file",
                )
            result.append(resolved)
        return tuple(sorted(result))
    except WorkspaceContractError as exc:
        raise RunContractError(
            "INVALID_UI_ARTIFACT_PATH",
            "visible artifacts are outside the active workspace or indirect",
        ) from exc


def _directories(root: Path, directory: Path) -> tuple[Path, ...]:
    if not directory.exists():
        return ()
    try:
        resolved_directory = ensure_contained(root, directory, must_exist=True)
        values: list[Path] = []
        for path in resolved_directory.iterdir():
            resolved = ensure_contained(root, path, must_exist=True)
            if path.is_symlink() or not resolved.is_dir():
                raise WorkspaceContractError(
                    "WORKSPACE_LINK_FORBIDDEN",
                    "UI backup path is indirect or not a directory",
                )
            values.append(resolved)
        return tuple(sorted(values))
    except WorkspaceContractError as exc:
        raise RunContractError(
            "INVALID_UI_ARTIFACT_PATH",
            "visible backups are outside the active workspace or indirect",
        ) from exc


def build_app_view(
    manager: PhaseBPackageManager,
    readiness: ServiceReadiness,
) -> PhaseBAppView:
    """Derive every visible project/state/action binding from disk contracts."""

    if not isinstance(manager, PhaseBPackageManager):
        raise TypeError("manager must be a PhaseBPackageManager")
    if not isinstance(readiness, ServiceReadiness):
        raise TypeError("readiness must be a ServiceReadiness")
    installed = tuple(
        InstalledPackageView(item.package_id, item.package_version, item.display_name)
        for item in manager.list_installed()
    )
    active = manager.active()
    if active is None:
        unavailable = _availability(False, "请先安装并启用功能")
        return PhaseBAppView(
            installed_packages=installed,
            active_manifest=None,
            active_package_id=None,
            workspace_path=None,
            workspace_stable_idle=True,
            run_id=None,
            run_state="IDLE",
            service_readiness=readiness,
            tabs=(),
            candidate_artifacts=(),
            formal_output_artifacts=(),
            candidate_paths=(),
            formal_output_paths=(),
            report_paths=(),
            diagnostic_paths=(),
            history_paths=(),
            backup_paths=(),
            actions={
                action: unavailable
                for action in (
                    "preflight",
                    "run",
                    "retry",
                    "close_failed_run",
                    "commit_candidate",
                    "discard_candidate",
                    "recover",
                    "resume_settlement",
                )
            },
        )

    layout = active.workspace
    record: dict[str, object] | None = None
    if layout.active_run_record.exists():
        record = read_stable_json(layout.active_run_record, root=layout.root)
    try:
        state = RunState.IDLE if record is None else RunState(record["state"])
    except (KeyError, ValueError) as exc:
        raise RunContractError(
            "INVALID_RUN_RECORD",
            "UI cannot bind an invalid active run state",
        ) from exc
    run_id = None if record is None else record.get("run_id")
    if run_id is not None and type(run_id) is not str:
        raise RunContractError("INVALID_RUN_RECORD", "UI run_id is invalid")
    requires_ai = "ai.text.generate" in active.manifest.required_kernel_capabilities
    service_ready = readiness.ready or not requires_ai
    stable_idle = (
        state == RunState.IDLE
        and record is None
        and is_workspace_stable_idle(layout)
    )
    disposition = None if record is None else record.get("settlement_disposition")
    settling = disposition in {"COMMITTED", "DISCARDED", "FAILED_CLOSED", "RECOVERED"}
    awaiting = state == RunState.AWAITING_COMMIT and record is not None and not settling
    failed = state == RunState.FAILED and record is not None and not settling
    recovering = state == RunState.RECOVERING and record is not None
    recovery_required = bool(record and record.get("recovery_required") is True)
    identity_confirmed = bool(
        record is None or record.get("formal_identity_confirmed") is True
    )
    close_ready = bool(
        failed
        and not recovery_required
        and record.get("actionable_candidate") is False
        and record.get("reports_persisted") is True
        and record.get("diagnostics_persisted") is True
        and record.get("history_persisted") is True
        and record.get("cleanup_required", False) is False
        and record.get("unresolved_owned_paths", []) == []
    )
    retry_ready = bool(
        failed
        and not recovery_required
        and identity_confirmed
        and record.get("cleanup_required", False) is False
        and record.get("unresolved_owned_paths", []) == []
    )
    recover_ready = bool(recovering or (failed and recovery_required))
    actions = {
        "preflight": _availability(
            stable_idle and service_ready,
            "当前有未结束的处理或智能服务未就绪，暂不能检查文件",
        ),
        "run": _availability(
            stable_idle and service_ready,
            "请等待当前处理结束并确认智能服务已就绪后再开始",
        ),
        "retry": _availability(
            retry_ready,
            "只有在上次处理失败且已有保存文件确认未受影响时，才可直接重新处理",
        ),
        "close_failed_run": _availability(
            close_ready,
            "上次失败的处理记录或未完成的保存尚未收尾，暂不能关闭",
        ),
        "commit_candidate": _availability(
            awaiting and record.get("actionable_candidate") is True,
            "只能保存已核对过的本次结果",
        ),
        "discard_candidate": _availability(
            awaiting and record.get("actionable_candidate") is True,
            "只能放弃已核对过的本次结果",
        ),
        "recover": _availability(
            recover_ready and not settling,
            "当前没有需要恢复的操作",
        ),
        "resume_settlement": _availability(
            settling and (identity_confirmed or record.get("settlement_preserves_current") is True),
            "当前没有待收尾的保存或关闭操作",
        ),
    }
    candidate_paths: tuple[Path, ...] = ()
    candidate_bindings: tuple[ArtifactBindingView, ...] = ()
    report_paths: tuple[Path, ...] = ()
    diagnostic_paths: tuple[Path, ...] = ()
    if run_id is not None:
        run_root = layout.run_root(run_id)
        artifacts = [] if settling else record.get("candidate_artifacts", [])
        if type(artifacts) is not list:
            raise RunContractError("INVALID_RUN_RECORD", "candidate artifacts are invalid")
        candidate_values: list[Path] = []
        candidate_binding_values: list[ArtifactBindingView] = []
        for artifact in artifacts:
            if (
                type(artifact) is not dict
                or type(artifact.get("filename")) is not str
                or type(artifact.get("deliverable_id")) is not str
            ):
                raise RunContractError(
                    "INVALID_RUN_RECORD",
                    "candidate artifact binding is invalid",
                )
            if record.get("purpose_saves", {}).get(artifact["deliverable_id"], {}).get("state") == "saved":
                continue
            from .packages import validate_package_relative_path
            candidate_root = run_root / validate_package_relative_path(record.get("candidate_subdirectory", "candidate"))
            path = candidate_root / artifact["filename"]
            if path.exists():
                try:
                    resolved = ensure_contained(candidate_root, path, must_exist=True)
                except WorkspaceContractError as exc:
                    raise RunContractError(
                        "INVALID_UI_ARTIFACT_PATH",
                        "candidate binding escapes its run candidate directory",
                    ) from exc
                if path.is_symlink() or not resolved.is_file():
                    raise RunContractError(
                        "INVALID_UI_ARTIFACT_PATH",
                        "candidate binding is not a direct regular file",
                    )
                candidate_values.append(resolved)
                candidate_binding_values.append(
                    ArtifactBindingView(artifact["deliverable_id"], resolved)
                )
        candidate_paths = tuple(candidate_values)
        candidate_bindings = tuple(candidate_binding_values)
        report_paths = _paths(layout.root, run_root / "reports")
        diagnostic_paths = _paths(layout.root, run_root / "diagnostics")
    else:
        report_paths = tuple(
            path
            for run_root in sorted(layout.runs.iterdir())
            for path in _paths(layout.root, run_root / "reports")
        )
        diagnostic_paths = tuple(
            path
            for run_root in sorted(layout.runs.iterdir())
            for path in _paths(layout.root, run_root / "diagnostics")
        )
    formal_output_paths = _paths(layout.root, layout.formal_output_current, recursive=True)
    formal_ids_by_filename: dict[str, str] = {}
    for history_path in _paths(layout.root, layout.history, "*.json"):
        history = read_stable_json(history_path, root=layout.root)
        if history.get("disposition") != "COMMITTED":
            continue
        history_artifacts = history.get("candidate_artifacts", [])
        if type(history_artifacts) is not list:
            raise RunContractError("INVALID_RUN_HISTORY", "candidate history is invalid")
        for artifact in history_artifacts:
            if type(artifact) is not dict or artifact.get("formal") is not True:
                continue
            filename = artifact.get("filename")
            deliverable_id = artifact.get("deliverable_id")
            if type(filename) is not str or type(deliverable_id) is not str:
                raise RunContractError("INVALID_RUN_HISTORY", "formal binding is invalid")
            prior = formal_ids_by_filename.setdefault(filename, deliverable_id)
            if prior != deliverable_id:
                raise RunContractError(
                    "INVALID_RUN_HISTORY",
                    "formal filename has conflicting deliverable bindings",
                )
    if record and record.get("purpose_saves"):
        for artifact in record["candidate_artifacts"]:
            if artifact["formal"] and record["purpose_saves"].get(artifact["deliverable_id"], {}).get("state") == "saved":
                formal_ids_by_filename[artifact["filename"]] = artifact["deliverable_id"]
    declared_ids = {item.deliverable_id for item in active.manifest.deliverables}
    formal_bindings: list[ArtifactBindingView] = []
    for path in formal_output_paths:
        deliverable_id = formal_ids_by_filename.get(path.relative_to(layout.formal_output_current.resolve()).as_posix())
        if deliverable_id is None and path.stem in declared_ids:
            deliverable_id = path.stem
        if deliverable_id is not None:
            formal_bindings.append(ArtifactBindingView(deliverable_id, path))

    return PhaseBAppView(
        installed_packages=installed,
        active_manifest=active.manifest,
        active_package_id=active.manifest.package_id,
        workspace_path=layout.root,
        workspace_stable_idle=stable_idle,
        run_id=run_id,
        run_state=state.value,
        service_readiness=readiness,
        tabs=active.manifest.ui_tabs,
        candidate_artifacts=candidate_bindings,
        formal_output_artifacts=tuple(formal_bindings),
        candidate_paths=candidate_paths,
        formal_output_paths=formal_output_paths,
        report_paths=report_paths,
        diagnostic_paths=diagnostic_paths,
        history_paths=_paths(layout.root, layout.history, "*.json"),
        backup_paths=_directories(layout.root, layout.state_backups),
        actions=actions,
        settlement_disposition=disposition,
        settlement_pending_steps=tuple(record.get("settlement_pending_steps", ())) if record else (),
        settlement_operation=record.get("settlement_operation") if record else None,
    )
