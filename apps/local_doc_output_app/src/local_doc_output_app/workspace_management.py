"""启动故障也可使用的数据根选择与新建；不迁移、不修补原数据根。"""
from __future__ import annotations

from dataclasses import replace
from contextlib import ExitStack
from pathlib import Path
import tempfile
import uuid

from local_doc_output.phase_b.packages import PhaseBPackageManager
from local_doc_output.phase_b.errors import PhaseBError
from local_doc_output_app.config import (
    AppConfig, AppConfigError, _default_config, _has_indirect_component, _paths_overlap,
    config_path, environment_overrides, load_config, save_config, validate_retained_roots,
)
from local_doc_output_app.lifecycle import application_lifecycle_lock, ApplicationLifecycleBusy


def load_startup_config():
    """配置损坏时只返回临时显示配置，原文件直到明确切换前保持不动。"""
    path = config_path()
    try:
        original = path.read_bytes() if path.exists() else None
        return environment_overrides(load_config(path)), original, None
    except (OSError, ValueError) as error:
        # A readable malformed config can be backed up on explicit selection.
        try:
            original = path.read_bytes() if path.is_file() and not _has_indirect_component(path) else None
        except OSError:
            original = None
        return _default_config(), original, type(error).__name__


def _unchanged_config(config, expected):
    target = config_path(config.control_path)
    current = target.read_bytes() if target.exists() else None
    if current != expected:
        raise AppConfigError("设置已被其他操作修改，请刷新页面后再选择工作区。")
    return target


def switch_workspace(config: AppConfig, location: str, *, create: bool,
                     expected_config_bytes: bytes | None) -> AppConfig:
    """验证目标后才切换配置；原根与设置副本保留，失败不切换。"""
    from local_doc_output_app.execution import current_execution
    from local_doc_output_app import dependencies
    target = Path(location.strip()).expanduser()
    if not location.strip() or not target.is_absolute():
        raise AppConfigError("请填写完整的保存位置文件夹路径。")
    selected = replace(config, data_home=str(target), data_location_confirmed=True)
    validate_retained_roots(selected)
    if target != config.data_path and _paths_overlap(target, config.data_path):
        raise AppConfigError("新位置不能包含原工作区，也不能位于原工作区内部。")
    if create and target == config.data_path:
        raise AppConfigError("全新开始需要选择另一个空文件夹，原位置会保留。")
    with application_lifecycle_lock(config.control_path):
        operations = (current_execution(config), dependencies.current_operation(config))
        if any(op is not None and not op.done.is_set() for op in operations):
            raise ApplicationLifecycleBusy("正在处理或安装，完成后才能切换工作区。")
        saved_path = _unchanged_config(config, expected_config_bytes)
        with ExitStack() as locks:
            locks.enter_context(PhaseBPackageManager.existing_root_exclusion(config.data_path))
            if not create and target != config.data_path:
                locks.enter_context(PhaseBPackageManager.existing_root_exclusion(target))
            if create:
                if target.exists() and (not target.is_dir() or next(target.iterdir(), None) is not None):
                    raise AppConfigError("新建工作区必须使用空文件夹。")
                target.mkdir(parents=True, exist_ok=True)
                manager = PhaseBPackageManager(target)
                # Reuse only verified package artifacts; never carry old run/state data.
                try:
                    records = PhaseBPackageManager.inspect_existing_root(config.data_path)
                except (OSError, ValueError, PhaseBError):
                    records = ()
                for record in records:
                    manager.install(record.artifact_path)
                manager.ensure_default_active()
            else:
                PhaseBPackageManager.inspect_existing_root(target)
            with tempfile.TemporaryFile(dir=target) as probe:
                probe.write(b"workspace selection")
            _unchanged_config(config, expected_config_bytes)
            if expected_config_bytes is not None:
                backup = saved_path.with_name("config-before-workspace-switch-" + uuid.uuid4().hex + ".json")
                with backup.open("xb") as stream:
                    stream.write(expected_config_bytes)
            save_config(selected)
    return selected


def migrate_workspace(config: AppConfig, location: str, *, expected_config_bytes: bytes | None):
    """复制、核验、发布后才切配置；不删除源，失败保留暂存和旧指针。"""
    import hashlib
    import shutil
    from local_doc_output.phase_b.workspaces import (
        WorkspaceLayout, _is_link_or_junction, is_workspace_stable_idle, regular_tree_files,
        read_stable_json, atomic_write_json, cleanup_residual_candidates, replace_directory,
        validate_workspace, workspace_mutation_lock,
    )
    from local_doc_output.phase_b.runtime import PhaseBKernel
    from local_doc_output_app.execution import current_execution
    from local_doc_output_app import dependencies

    source = config.data_path
    target = Path(location.strip()).expanduser()
    if not location.strip() or not target.is_absolute():
        raise AppConfigError("请填写完整的新保存位置文件夹路径。")
    selected = replace(config, data_home=str(target), data_location_confirmed=True)
    validate_retained_roots(selected)
    if _paths_overlap(source, target):
        raise AppConfigError("新位置不能与原工作区重叠。")
    if target.exists() and (not target.is_dir() or next(target.iterdir(), None) is not None):
        raise AppConfigError("新位置必须是空文件夹或尚未创建的文件夹，本次未改动目标位置。")

    def inventory(root):
        def is_lock(p):
            rel = p.relative_to(root).as_posix()
            return (rel in {".package_lifecycle.lock", ".package_runtime_claim.lock"}
                    or (rel.startswith("workspaces/") and rel.endswith("/.ldos/mutation.lock")))
        return {p.relative_to(root).as_posix(): hashlib.sha256(p.read_bytes()).hexdigest()
                for p in regular_tree_files(root, root) if not is_lock(p)}

    def rebind(root, old, new):
        # Only application-owned operational pointers; immutable artifacts, state,
        # user inputs and historical source quotations remain byte-for-byte copies.
        def redirect(value):
            if isinstance(value, dict):
                return {k: redirect(v) for k, v in value.items()}
            if isinstance(value, list):
                return [redirect(v) for v in value]
            if isinstance(value, str):
                p = Path(value)
                if p.is_absolute() and p.is_relative_to(old):
                    return str(new / p.relative_to(old))
            return value
        for name in ("registry.json", "active_package.json"):
            path = root / name
            if path.exists():
                atomic_write_json(path, redirect(read_stable_json(path, root=root)), root=root)

    with application_lifecycle_lock(config.control_path):
        if any(op is not None and not op.done.is_set() for op in (
                current_execution(config), dependencies.current_operation(config))):
            raise ApplicationLifecycleBusy("正在处理或安装，完成后才能迁移。")
        saved_path = _unchanged_config(config, expected_config_bytes)
        records = PhaseBPackageManager.inspect_existing_root(source)
        manager = PhaseBPackageManager(source)
        for package in records:
            kernel = PhaseBKernel(manager, target=(package.package_id, package.workspace_id, package.package_identity))
            layout = WorkspaceLayout.at(package.workspace_path)
            if layout.active_run_record.exists():
                run = read_stable_json(layout.active_run_record, root=layout.root)
                if run["state"] in {"PREPARING", "EXECUTING", "VALIDATING"}:
                    kernel.resume_pending_settlement()
                    run = read_stable_json(layout.active_run_record, root=layout.root)
                if run.get("settlement_disposition"):
                    kernel.resume_pending_settlement()
                elif run["state"] == "AWAITING_COMMIT":
                    kernel.discard_candidate(expected_run_id=run["run_id"])
                elif run["state"] == "FAILED" and not run.get("recovery_required"):
                    kernel.close_failed_run()
            if not is_workspace_stable_idle(layout):
                raise AppConfigError("原工作区还有未完成的操作，请先完成恢复；如果无法恢复，可以在新位置全新开始，原位置的文件会保留。")
        with PhaseBPackageManager.existing_root_exclusion(source):
            records = PhaseBPackageManager.inspect_existing_root(source)
            if any(not is_workspace_stable_idle(WorkspaceLayout.at(p.workspace_path)) for p in records):
                raise AppConfigError("原工作区状态已变化，请先结束当前任务再迁移。")
            layouts_by_root: dict[Path, WorkspaceLayout] = {}
            for package in records:
                layout = WorkspaceLayout.at(package.workspace_path)
                layouts_by_root[layout.root] = layout
            workspaces_dir = source / "workspaces"
            if workspaces_dir.is_dir() and not _is_link_or_junction(workspaces_dir):
                for child in sorted(workspaces_dir.iterdir(), key=lambda item: item.name):
                    if _is_link_or_junction(child) or not child.is_dir():
                        continue
                    layout = WorkspaceLayout.at(child)
                    if layout.root in layouts_by_root:
                        continue
                    if _is_link_or_junction(layout.workspace_record) or not layout.workspace_record.is_file():
                        continue
                    try:
                        validate_workspace(layout)
                    except PhaseBError:
                        continue
                    layouts_by_root[layout.root] = layout
            for layout in layouts_by_root.values():
                with workspace_mutation_lock(layout):
                    if cleanup_residual_candidates(layout):
                        raise AppConfigError("请关闭占用文件的 Excel，然后重试。")
            target.parent.mkdir(parents=True, exist_ok=True)
            staged = target.with_name(target.name + ".migration-" + uuid.uuid4().hex)
            validate_retained_roots(replace(selected, data_home=str(staged)))
            staged.mkdir()
            before = inventory(source)
            directories = tuple(p.relative_to(source) for p in source.rglob("*") if p.is_dir())
            try:
                for relative in directories:
                    (staged / relative).mkdir(parents=True, exist_ok=True)
                for relative, digest in before.items():
                    output = staged / relative
                    output.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(source / relative, output)
                    if hashlib.sha256(output.read_bytes()).hexdigest() != digest:
                        raise AppConfigError("文件在复制期间发生变化，未切换。请保存并关闭文件后重试。")
                rebind(staged, source, staged)
                PhaseBPackageManager.inspect_existing_root(staged)
                rebind(staged, staged, target)
                if inventory(source) != before:
                    raise AppConfigError("源文件在复制期间被再次保存，旧位置保持不变。请关闭文件后重试。")
                _unchanged_config(config, expected_config_bytes)
                if target.exists():
                    target.rmdir()  # succeeds only if still empty; never overwrites content
                replace_directory(staged, target)
                PhaseBPackageManager.inspect_existing_root(target)
                if inventory(source) != before:
                    raise AppConfigError("原文件在切换前发生变化，仍继续使用原位置；已复制出的副本已保留。")
                _unchanged_config(config, expected_config_bytes)
                if expected_config_bytes is not None:
                    saved_path.with_name("config-before-workspace-migration-" + uuid.uuid4().hex + ".json").write_bytes(expected_config_bytes)
                save_config(selected)
            except Exception as error:
                raise AppConfigError(f"迁移未切换，原位置保留。{error} 本次副本位置：{target if target.exists() else staged}") from error
    return selected
