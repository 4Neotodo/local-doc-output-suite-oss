"""C1b：完整版本快照与成套恢复；运行开始/恢复前快照只供查看复制。"""
from __future__ import annotations

import hashlib
import io
import shutil
import uuid
from datetime import datetime, timezone
from pathlib import Path
from zipfile import ZipFile

from .errors import WorkspaceContractError
from .workspaces import (atomic_write_json, ensure_contained, ensure_regular_file,
                         read_stable_json, regular_tree_files, replace_directory,
                         workspace_mutation_lock, is_workspace_stable_idle)


def _fail(message):
    raise WorkspaceContractError("WORKSPACE_NOT_STABLE_IDLE", message)


def _files(root, directory):
    if not directory.exists():
        return {}
    return {p.relative_to(directory).as_posix(): {
        "sha256": hashlib.sha256(p.read_bytes()).hexdigest(), "size_bytes": p.stat().st_size
    } for p in regular_tree_files(root, directory)}


def _sets(layout):
    return {"outputs": _files(layout.root, layout.formal_output_current),
            "state": _files(layout.root, layout.state_current)}


def _snapshot_sets(layout, folder):
    return {name: _files(layout.root, folder / name) for name in ("outputs", "state")}


def _validate_workbooks(root, directory):
    from .report_versions import read_complete
    for path in regular_tree_files(root, directory) if directory.exists() else ():
        if path.suffix.lower() in {".xlsx", ".xlsm"}:
            read_complete(path)


def _read_complete_zip(path: Path) -> bytes:
    """仅做文件未在保存中与 zip 完整性/CRC 检查，不整本解析工作簿内容。"""
    before = path.stat()
    data = path.read_bytes()
    after = path.stat()
    if (before.st_size, before.st_mtime_ns) != (after.st_size, after.st_mtime_ns) or len(data) != after.st_size:
        raise ValueError("报表仍在保存")
    with ZipFile(io.BytesIO(data)) as archive:
        if archive.testzip() is not None:
            raise ValueError("工作簿尚未完整保存")
    return data


def capture(layout, binding, *, kind, snapshot_id, expected_identity=None):
    """调用方持有workspace锁；原件不改，只有完整校验后发布version.json。"""
    folder = ensure_contained(layout.root, layout.state_backups / snapshot_id)
    metadata = folder / "version.json"
    if metadata.exists():
        saved = read_stable_json(metadata, root=layout.root)
        if (saved["kind"] != kind or saved["package_identity"] != binding["package_identity"]
                or saved["files"] != _snapshot_sets(layout, folder)):
            _fail("历史版本校验失败；当前文件未覆盖。")
        return saved
    # Read each source once into its captured bytes; validate and hash those same
    # bytes instead of rereading the entire tree for each bookkeeping layer.
    from .runtime import _formal_identity_payload
    staged = ensure_contained(layout.root, layout.state_backups / (".capture-" + uuid.uuid4().hex))
    staged.mkdir()
    before = {"outputs": {}, "state": {}}
    for name, source in (("outputs", layout.formal_output_current), ("state", layout.state_current)):
        (staged / name).mkdir()
        for path in regular_tree_files(layout.root, source) if source.exists() else ():
            relative = path.relative_to(source).as_posix()
            if name == "outputs" and path.suffix.lower() in {".xlsx", ".xlsm"}:
                data = _read_complete_zip(path)
            else:
                data = path.read_bytes()
            target = staged / name / relative
            target.parent.mkdir(parents=True, exist_ok=True); target.write_bytes(data)
            before[name][relative] = {"sha256": hashlib.sha256(data).hexdigest(), "size_bytes": len(data)}
    state = before["state"].get("current_state.json")
    # 运行开始与恢复前快照仅保留原字节；损坏登记仍由包的显式历史恢复合同判断。
    # 只有提交后检查点继续要求完整状态，不能把原始快照作为回滚目标。
    if state is not None and kind == "committed":
        read_stable_json(staged / "state" / "current_state.json", root=layout.root)
    identity = _formal_identity_payload(
        [{"filename": name, **value} for name, value in before["outputs"].items()],
        None if state is None else {"filename": "current_state.json", **state})
    if expected_identity is not None and identity != expected_identity:
        _fail("当前文件已变化，未将人工修改冒充提交后检查点。")
    if _snapshot_sets(layout, staged) != before or _sets(layout) != before:
        _fail("文件在备份期间变化，请保存并关闭文件后重试；未开始处理。")
    saved = {"schema_version": "phase-b-checkpoint:v1", "snapshot_id": snapshot_id,
             "kind": kind, "captured_at": datetime.now(timezone.utc).isoformat(),
             "run_id": binding.get("run_id"), "package_identity": binding["package_identity"],
             "manifest_identity": binding["manifest_identity"], "files": before,
             "formal_identity": identity,
             "restorable": kind == "committed" and bool(before["outputs"])
                           and "current_state.json" in before["state"]}
    atomic_write_json(staged / "version.json", saved, root=layout.root)
    replace_directory(staged, folder)
    return saved


def versions(active):
    """只将可证明与当前包绑定的提交后完整版本列为可恢复。"""
    layout = active.workspace
    result = []
    for path in layout.state_backups.glob("*/version.json"):
        try:
            record = read_stable_json(path, root=layout.root)
            if record.get("schema_version") != "phase-b-checkpoint:v1":
                continue
            valid = (record["package_identity"] == active.installed.package_identity
                     and record["manifest_identity"] == active.installed.manifest_identity
                     and record["files"] == _snapshot_sets(layout, path.parent))
            result.append({**record, "restorable": bool(valid and record.get("restorable")),
                           "valid": valid, "path": str(path.parent)})
        except (OSError, ValueError, WorkspaceContractError, KeyError):
            result.append({"snapshot_id": path.parent.name, "kind": "damaged",
                           "restorable": False, "valid": False, "path": str(path.parent)})
    # Old installations stored pre-commit outputs/state without version metadata.
    # Only a byte-identical successful history record proves it was committed.
    committed = []
    for path in layout.history.glob("*.json"):
        try:
            row = read_stable_json(path, root=layout.root)
            if (row.get("disposition") == "COMMITTED"
                    and row.get("package_identity") == active.installed.package_identity
                    and row.get("manifest_identity") == active.installed.manifest_identity):
                committed.append(row)
        except (OSError, ValueError, WorkspaceContractError):
            continue
    for path in layout.state_backups.glob("*/formal_identity.json"):
        if (path.parent / "version.json").exists():
            continue
        try:
            identity = read_stable_json(path, root=layout.root)
            origin = next((r for r in committed if r.get("formal_identity_after") == identity), None)
            if origin is None or not identity.get("state"):
                continue
            files = _snapshot_sets(layout, path.parent)
            expected_outputs = {x["filename"]: {k: x[k] for k in ("sha256", "size_bytes")}
                                for x in identity["outputs"]}
            expected_state = {k: identity["state"][k] for k in ("sha256", "size_bytes")}
            valid = files["outputs"] == expected_outputs and files["state"].get("current_state.json") == expected_state
            result.append({"snapshot_id": path.parent.name, "kind": "committed", "run_id": origin["run_id"],
                "package_identity": active.installed.package_identity,
                "manifest_identity": active.installed.manifest_identity, "files": files,
                "formal_identity": identity, "valid": valid, "restorable": valid,
                "captured_at": datetime.fromtimestamp(path.stat().st_mtime, timezone.utc).isoformat(),
                "path": str(path.parent), "legacy": True})
        except (OSError, ValueError, WorkspaceContractError, KeyError):
            continue
    return tuple(sorted(result, key=lambda r: r.get("captured_at", ""), reverse=True))


def pending_restore(layout):
    return layout.metadata_directory / "history_restore.json"


def _resume(active, step_hook=None):
    """以持久记录及实际目录推导进度；未知修改保留现场，不猜值或覆盖。"""
    layout = active.workspace
    journal = pending_restore(layout)
    record = read_stable_json(journal, root=layout.root)
    if record["package_identity"] != active.installed.package_identity:
        _fail("恢复记录与当前功能版本不符，未覆盖文件。")
    operation = ensure_contained(layout.root, layout.state_backups / record["operation_id"], must_exist=True)
    for name, current in (("outputs", layout.formal_output_current), ("state", layout.state_current)):
        previous, staged = operation / (name + "-previous"), operation / (name + "-next")
        before, target = record["before"][name], record["target"][name]
        if not previous.exists():
            if _files(layout.root, current) != before:
                _fail("当前文件在恢复期间被修改，已保留现场，请先核对；未继续覆盖。")
            if current.exists():
                replace_directory(current, previous)
            else:
                previous.mkdir()
        if _files(layout.root, previous) != before:
            _fail("恢复期间原文件被再次保存，已保留原版本与恢复前副本，未继续覆盖。")
        if staged.exists():
            if current.exists() or _files(layout.root, staged) != target:
                _fail("恢复用的临时文件或当前文件位置发生变化，已保留原有文件未继续覆盖。")
            replace_directory(staged, current)
            if step_hook:
                step_hook(name + "_replaced")
        if _files(layout.root, current) != target:
            _fail("恢复目标被修改，已保留现场，未覆盖未知修改。")
    atomic_write_json(operation / "restore_event.json", {
        **record, "completed_at": datetime.now(timezone.utc).isoformat(), "status": "RESTORED"
    }, root=layout.root)
    journal.unlink()
    return record


def restore(manager, snapshot_id=None, *, expected_current=None, resume=False, step_hook=None):
    """正常服务入口；锁顺序与kernel一致，开始前保留完整人工修改版本。"""
    active = manager.active()
    if active is None:
        _fail("请先选择功能。")
    try:
        layout = active.workspace
        with workspace_mutation_lock(layout):
            if resume:
                return _resume(active, step_hook)
            if not is_workspace_stable_idle(layout):
                _fail("请先结束当前任务或继续完成中断恢复。")
            found = next((r for r in versions(active) if r["snapshot_id"] == snapshot_id), None)
            if not found or not found["restorable"]:
                _fail("该历史版本不是可整体恢复的完整保存记录，只能查看或复制。")
            from .runtime import _formal_identity, _copy_directory
            if expected_current is None or _formal_identity(layout, require_valid_state=False) != expected_current:
                _fail("当前文件已变化，请刷新并重新核对恢复范围。")
            source = ensure_contained(layout.root, Path(found["path"]), must_exist=True)
            _validate_workbooks(layout.root, source / "outputs")
            read_stable_json(source / "state" / "current_state.json", root=layout.root)
            operation_id = "restore-" + uuid.uuid4().hex
            before = capture(layout, {"package_identity": active.installed.package_identity,
                "manifest_identity": active.installed.manifest_identity}, kind="before_restore",
                snapshot_id=operation_id, expected_identity=expected_current)
            operation = layout.state_backups / operation_id
            _copy_directory(source / "outputs", operation / "outputs-next")
            _copy_directory(source / "state", operation / "state-next")
            from .report_versions import writable_copy_tree
            writable_copy_tree(operation / "outputs-next")
            writable_copy_tree(operation / "state-next")
            target = {name: _files(layout.root, operation / (name + "-next")) for name in ("outputs", "state")}
            if target != found["files"] or _sets(layout) != before["files"]:
                _fail("文件在恢复准备期间变化，当前文件未覆盖。")
            atomic_write_json(pending_restore(layout), {"operation_id": operation_id,
                "snapshot_id": snapshot_id, "package_identity": active.installed.package_identity,
                "before": before["files"], "target": target,
                "started_at": datetime.now(timezone.utc).isoformat()}, root=layout.root)
            return _resume(active, step_hook)
    finally:
        active.release_runtime_claim()


def capture_committed(layout, record):
    """从已确认身份与仍保留的候选形成检查点，不读取后来人工修改作旧提交。"""
    identifier = "checkpoint-" + record["run_id"]
    folder = ensure_contained(layout.root, layout.state_backups / identifier)
    if (folder / "version.json").exists():
        return capture(layout, record, kind="committed", snapshot_id=identifier)
    expected = record["formal_identity_after"]
    from .packages import validate_package_relative_path
    candidates = layout.run_root(record["run_id"]) / validate_package_relative_path(record.get("candidate_subdirectory", "candidate"))
    formal_names = {x["filename"] for x in record["candidate_artifacts"] if x["formal"]}
    staged = layout.state_backups / (".capture-" + uuid.uuid4().hex)
    staged.mkdir()
    files = {"outputs": {}, "state": {}}
    for category, items in (("outputs", expected["outputs"]), ("state", [expected["state"]])):
        (staged / category).mkdir()
        for item in items:
            name = validate_package_relative_path(item["filename"])
            source = candidates / name
            if category == "outputs" and name not in formal_names:
                source = layout.state_backups / record["run_id"] / "outputs" / name
            ensure_regular_file(layout.root, source, must_exist=True)
            data = source.read_bytes()
            identity = {"sha256": hashlib.sha256(data).hexdigest(), "size_bytes": len(data)}
            if identity != {k: item[k] for k in ("sha256", "size_bytes")}:
                _fail("提交后备份来源已变化，已保存结果不回滚，请保留现场核对。")
            target = staged / category / name
            target.parent.mkdir(parents=True, exist_ok=True); target.write_bytes(data)
            files[category][name] = identity
    saved = {"schema_version": "phase-b-checkpoint:v1", "snapshot_id": identifier,
        "kind": "committed", "captured_at": datetime.now(timezone.utc).isoformat(),
        "run_id": record["run_id"], "package_identity": record["package_identity"],
        "manifest_identity": record["manifest_identity"], "files": files,
        "formal_identity": expected, "restorable": True}
    atomic_write_json(staged / "version.json", saved, root=layout.root)
    replace_directory(staged, folder)
    return saved


def allows_interrupted_state_gap(layout):
    """仅识别已记录的目录交换间隙；不创建空state，不据此允许新运行。"""
    if layout.state_current.exists() or layout.state_current.is_symlink() or layout.active_run_record.exists():
        return False
    try:
        journal = read_stable_json(pending_restore(layout), root=layout.root)
        binding = read_stable_json(layout.workspace_record, root=layout.root)
        identifier = journal['operation_id']
        suffix = identifier.removeprefix('restore-')
        if (not identifier.startswith('restore-') or len(suffix) != 32
                or any(c not in '0123456789abcdef' for c in suffix)
                or journal['package_identity'] != binding['package_identity']):
            return False
        operation = ensure_contained(layout.root, layout.state_backups / identifier, must_exist=True)
        previous, staged = operation / 'state-previous', operation / 'state-next'
        return (previous.is_dir() and staged.is_dir()
                and _files(layout.root, previous) == journal['before']['state']
                and _files(layout.root, staged) == journal['target']['state'])
    except (OSError, ValueError, KeyError, TypeError, WorkspaceContractError):
        return False
