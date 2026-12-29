"""Publish each explicitly selected generate-once deliverable in its declared folder."""
import shutil
from pathlib import Path

from .errors import PhaseBError, RunContractError
from .packages import validate_package_relative_path
from .workspaces import ensure_contained, ensure_regular_file, regular_tree_files, replace_directory
from .runtime import (_formal_identity, _sha256_file, _transition, _settle, _write_run,
                      _safe_remove_tree, RunState, RunSnapshot)

# Declared by a package: a save handles only the ticked purposes; unticked ones
# stay pending in the same candidate until saved later or the batch is ended.
KEEP_UNSAVED_CAPABILITY = "outputs.row-selection.keep-unsaved.v1"


def _all_saved(active, record):
    statuses = record["purpose_saves"]
    keys = set(statuses)
    if KEEP_UNSAVED_CAPABILITY in active.manifest.required_kernel_capabilities:
        keys |= {item["id"] for item in record["row_selection"]}
    return all(statuses.get(key, {}).get("state") == "saved" for key in keys)


def _files(root, folder):
    if not folder.exists() and not folder.is_symlink():
        return {}
    return {p.relative_to(folder).as_posix(): _sha256_file(p)
            for p in regular_tree_files(root, folder)}


def _parts(active, record, key):
    layout = active.workspace
    names = {item.deliverable_id: item.display_name for item in active.manifest.deliverables if item.formal}
    folder = names[key]
    if Path(validate_package_relative_path(folder)).parts != (folder,):
        raise RunContractError("INVALID_ROW_SELECTION", "该输出项无法对应到独立的保存位置。")
    root = layout.run_root(record["run_id"]) / "candidate"
    dest = ensure_contained(layout.root, layout.formal_output_current / folder)
    backup = ensure_contained(layout.root, layout.state_backups / record["run_id"] / "outputs" / folder)
    stage = ensure_contained(root, root / ".purpose-stage" / validate_package_relative_path(key))
    before = {Path(item["filename"]).name:item["sha256"] for item in record["formal_identity_before"]["outputs"]
              if Path(item["filename"]).parent.as_posix() == folder}
    expected = {}
    for item in record["candidate_artifacts"]:
        if item["formal"] and item["deliverable_id"] == key:
            path = Path(validate_package_relative_path(item["filename"]))
            if path.parent.as_posix() != folder:
                raise RunContractError("INVALID_ROW_SELECTION", "本次结果文件不属于预设的保存位置，无法保存。")
            expected[path.name] = item["sha256"]
    if not expected:
        raise RunContractError("INVALID_ROW_SELECTION", "该输出项没有可保存的本次结果。")
    return root, dest, stage, backup, before, expected


def _reconcile(active, record, key):
    """After interruption, prove the new folder or restore the old one before retry."""
    _, dest, _, backup, before, expected = _parts(active, record, key)
    status = record["purpose_saves"][key]
    actual = _files(active.workspace.root, dest)
    if actual == expected:
        status.update(state="saved", detail="")
    elif not dest.exists() and backup.exists():
        if _files(active.workspace.root, backup) != before:
            raise RunContractError("FORMAL_IDENTITY_UNCONFIRMED", "原保存位置的备份文件在恢复前已被改动，已停止覆盖以保护现有文件。")
        replace_directory(backup, dest)
        status.update(state="pending", detail="")
    elif actual == before and not backup.exists():
        status.update(state="pending", detail="")
    else:
        raise RunContractError("FORMAL_IDENTITY_UNCONFIRMED", "保存位置里的文件既不是保存前的原文件，也不是本次生成的结果，已保留现有文件，请先核对。")
    _write_run(active.workspace, record)


def _publish(active, record, key, step_hook):
    root, dest, stage, backup, before, expected = _parts(active, record, key)
    layout = active.workspace
    if _files(layout.root, dest) != before or backup.exists():
        raise RunContractError("FORMAL_IDENTITY_CHANGED", "该输出项保存位置里原有的文件在核对后已被修改，已保留现有文件未覆盖。")
    _safe_remove_tree(stage, root)
    stage.mkdir(parents=True)
    for name in expected:
        source = ensure_regular_file(root, root / dest.name / name, must_exist=True)
        shutil.copyfile(source, stage / name)
    if _files(root, stage) != expected:
        raise RunContractError("CANDIDATE_IDENTITY_CHANGED", "本次结果文件在核对后已被修改，请先恢复为核对时的文件再保存。")
    backup.parent.mkdir(parents=True, exist_ok=True)
    dest.parent.mkdir(parents=True, exist_ok=True)
    # Record the recoverable intent before moving either directory.
    record["purpose_saves"][key].update(state="installing", detail="")
    _write_run(layout, record)
    if dest.exists():
        replace_directory(dest, backup)
        if step_hook:
            step_hook("purpose_previous_moved")
        if _files(layout.root, backup) != before:
            raise RunContractError("FORMAL_IDENTITY_CHANGED", "保存位置里的文件在保存过程中被其他操作修改，已停止覆盖，请先核对。")
    replace_directory(stage, dest)
    if step_hook:
        step_hook("outputs_replaced")
    _reconcile(active, record, key)


def _waiting(record):
    return RunSnapshot(record["run_id"], RunState.AWAITING_COMMIT, record["package_id"],
                       record["workspace_id"], ())


def _pending_report(layout, record):
    states = record["purpose_saves"]
    lines = []
    for choice in record["row_selection"]:
        outcome = states.get(choice["id"], {})
        label = {"saved":"本次已保存", "failed":"本次未保存", "installing":"正在核对保存状态"}.get(
            outcome.get("state"), "本次结果待确认")
        lines.append(f"{choice['description']}：{label} {outcome.get('detail','')}".rstrip())
    reports = layout.run_root(record["run_id"]) / "reports"
    summary = "；".join(lines)
    original = reports / "package_candidate_detail.txt"
    detail = original.read_text(encoding="utf-8") if original.is_file() else ""
    (reports / "user_summary.txt").write_text(summary + "\n", encoding="utf-8")
    (reports / "user_detail.txt").write_text(summary + "\n" + detail, encoding="utf-8")


def settle_selected(kernel, active, record, *, discard=False):
    statuses = record["purpose_saves"]
    if any(item["state"] == "installing" for item in statuses.values()):
        raise RunContractError("RUN_SETTLEMENT_PENDING", "请先恢复进行中的目的保存。")
    if not discard and not _all_saved(active, record):
        return _waiting(record)
    saved = tuple(key for key, item in statuses.items() if item["state"] == "saved")
    if not saved:
        return None
    layout = active.workspace
    actual = None
    if discard:
        # Each saved receipt was proven when published; closing the remaining
        # choices must not reread or revert files subsequently edited by the user.
        record["settlement_preserves_current"] = True
    else:
        try:
            actual = _formal_identity(layout, expected_state=record["formal_identity_before"]["state"])
        except PermissionError:
            # An unrelated workbook may still deny reads. Retain the verified per-purpose receipts
            # without claiming a full-workspace identity until its owner releases the handle.
            record["purpose_settlement_wait"] = "已保存的目的继续有效。部分正式文件仍被占用，释放后自动完成整批核对。"
            _write_run(layout, record)
            return _waiting(record)
        record.pop("purpose_settlement_wait", None)
        if actual["state"] != record["formal_identity_before"]["state"]:
            raise RunContractError("FORMAL_IDENTITY_CHANGED", "工作区状态已变化。")
        for key in saved:
            _, dest, _, _, _, expected = _parts(active, record, key)
            if _files(layout.root, dest) != expected:
                raise RunContractError("FORMAL_IDENTITY_CHANGED", f"已保存目的 {dest.name} 被修改，请核对。")
    kernel._finalize_row_selection(active, record, saved)
    # Only the confirmed folders enter this run's output history. Other folders were never swapped.
    record.update(formal_identity_after=actual, formal_identity_confirmed=not discard, actionable_candidate=False,
                  settlement_disposition="COMMITTED", settlement_formal_identity=actual,
                  settlement_checkpoint="FORMAL_IDENTITY_COMMITTED")
    _transition(record, RunState.COMMITTING)
    _transition(record, RunState.SUCCEEDED)
    _write_run(layout, record)
    return _settle(layout, record, "COMMITTED")


def recover_purposes(kernel, active, record, *, discard=False):
    for key, status in record["purpose_saves"].items():
        if status["state"] == "installing":
            try:
                _reconcile(active, record, key)
            except (OSError, PhaseBError) as error:
                status["detail"] = f"恢复待处理：{error}"
                _write_run(active.workspace, record)
    if _all_saved(active, record):
        return settle_selected(kernel, active, record, discard=discard)
    return None


def commit_purposes(kernel, active, record, included, step_hook):
    known = {item["id"] for item in record["row_selection"]}
    ready = {item["deliverable_id"] for item in record["candidate_artifacts"] if item["formal"]}
    if (not isinstance(included, tuple) or not included or any(type(key) is not str for key in included)
            or len(included) != len(set(included)) or not set(included) <= known or known != ready):
        raise RunContractError("ROW_SELECTION_REQUIRED", "请选择已就绪的输出目的。")
    folders = [item.display_name.casefold() for item in active.manifest.deliverables if item.deliverable_id in ready]
    if len(set(folders)) != len(folders):
        raise RunContractError("INVALID_ROW_SELECTION", "各输出目的必须使用不同目录。")
    states = record.setdefault("purpose_saves", {})
    for key in included:
        states.setdefault(key, {"state":"pending","detail":""})
    _write_run(active.workspace, record)
    for key in included:
        status = states[key]
        if status["state"] == "saved":
            continue
        try:
            if status["state"] == "installing":
                _reconcile(active, record, key)
            if status["state"] != "saved":
                _publish(active, record, key, step_hook)
        except (OSError, PhaseBError) as error:
            if status["state"] == "installing":
                try:
                    _reconcile(active, record, key)
                except (OSError, PhaseBError) as recovery:
                    status["detail"] = f"原保存位置需要恢复：{recovery}"
            if status["state"] != "saved" and status["state"] != "installing":
                status.update(state="failed", detail=str(error))
            _write_run(active.workspace, record)
    if not _all_saved(active, record):
        _pending_report(active.workspace, record)
        return _waiting(record)
    return settle_selected(kernel, active, record)
