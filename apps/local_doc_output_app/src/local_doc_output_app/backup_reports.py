"""Read-only access to output backups through the existing preview/copy services."""
import hashlib
from pathlib import Path
from datetime import datetime, timedelta, timezone

from local_doc_output.phase_b.errors import display_persisted_text
from local_doc_output.phase_b.workspaces import ensure_contained, ensure_regular_file
from local_doc_output_app.viewer import preview_artifact, export_artifact, ViewerError


def _report(workspace: Path, path: Path) -> Path:
    ensure_regular_file(workspace, path, must_exist=True)
    protection = workspace / ".ldos" / "report_protection"
    if path.parent == protection and path.suffix.lower() == ".xlsx":
        return path
    roots = (workspace / "state" / "backups", workspace / "state" / "manual_backups")
    root = next((root for root in roots if path.is_relative_to(root)), None)
    if root is None:
        raise ViewerError("仅可查看历史备份中的输出报表")
    relative = path.relative_to(root)
    if len(relative.parts) < 3 or relative.parts[1] != "outputs":
        raise ViewerError("仅可查看历史备份中的输出报表")
    return path


def list_reports(workspace: Path) -> tuple[Path, ...]:
    result = []
    for root in (workspace / "state" / "backups", workspace / "state" / "manual_backups"):
        if not root.exists():
            continue
        ensure_contained(workspace, root, must_exist=True)
        for backup in root.iterdir():
            ensure_contained(workspace, backup, must_exist=True)
            if not backup.is_dir() or backup.name.startswith(".capture-"):
                continue
            outputs = backup / "outputs"
            if not outputs.exists():
                continue
            ensure_contained(workspace, outputs, must_exist=True)
            for path in outputs.rglob("*"):
                ensure_contained(workspace, path, must_exist=True)
                if path.is_file():
                    result.append(_report(workspace, path))
    return tuple(sorted(result, key=lambda p: (p.stat().st_mtime_ns, str(p)), reverse=True))


def _format_backup_time(value: object) -> str:
    text = str(value or "").strip()
    if not text:
        return "时间未知"
    try:
        moment = datetime.fromisoformat(text.replace("Z", "+00:00"))
        if moment.tzinfo is None:
            moment = moment.replace(tzinfo=timezone.utc)
        return moment.astimezone(timezone(timedelta(hours=8))).strftime("%Y-%m-%d %H:%M:%S")
    except (TypeError, ValueError):
        return text


def _checkpoint_label(item: dict, kinds: dict[str, str]) -> str:
    time_text = _format_backup_time(item.get("captured_at", ""))
    kind_text = kinds.get(item.get("kind"), "仅查看和复制")
    outputs = "、".join((item.get("files") or {}).get("outputs", {}))
    return f"{time_text} · {kind_text}" + (f" · {outputs}" if outputs else "")


def _unique_labels(keys, base_label_fn) -> dict:
    """Assign unique display labels sequentially; never collide with any assigned label."""
    used: set[str] = set()
    labels: dict = {}
    for key in keys:
        base = base_label_fn(key)
        candidate = base
        if candidate in used:
            index = 1
            while f"{base}（第 {index} 份）" in used:
                index += 1
            candidate = f"{base}（第 {index} 份）"
        used.add(candidate)
        labels[key] = candidate
    return labels


def report_label(workspace: Path, path: Path) -> str:
    if path.parent == workspace / ".ldos" / "report_protection":
        from local_doc_output.phase_b.workspaces import read_stable_json
        record = read_stable_json(path.parent / (path.name.split("-")[0] + ".json"), root=workspace)
        return "最近受保护的完整版本 · " + record["filename"]
    # These are previous outputs captured by the save operation at this time.
    manual = path.is_relative_to(workspace / "state" / "manual_backups")
    relative = path.relative_to(workspace / "state" / ("manual_backups" if manual else "backups"))
    version_path = workspace / "state" / ("manual_backups" if manual else "backups") / relative.parts[0] / "version.json"
    if version_path.is_file():
        from local_doc_output.phase_b.workspaces import read_stable_json
        version = read_stable_json(version_path, root=workspace)
        kinds = {
            "committed": "保存后的完整备份",
            "run_start": "运行前的原文件备份（仅查看和复制）",
            "before_restore": "恢复前的原文件备份（仅查看和复制）",
        }
        return f"{_format_backup_time(version.get('captured_at', ''))} {kinds.get(version.get('kind'), '仅报表备份')} · {' / '.join(relative.parts[2:])}"
    captured = datetime.fromtimestamp(path.stat().st_mtime).strftime("%Y-%m-%d %H:%M:%S")
    return f"{captured} {'手动保存前' if manual else '保存前'} · {' / '.join(relative.parts[2:])}"


def preview_report(workspace: Path, path: Path):
    return preview_artifact(_report(workspace, path), allowed_roots=(workspace,))


def copy_report(workspace: Path, path: Path, *, export_root: Path, workspace_id: str, protected_roots: tuple[Path, ...] = ()):
    from local_doc_output_app.config import _paths_overlap, _has_indirect_component
    target = export_root / workspace_id
    if (_has_indirect_component(export_root) or _has_indirect_component(target)
            or any(_paths_overlap(target, root) for root in (workspace, *protected_roots))):
        raise ViewerError("副本保存位置与受保护目录重叠，未复制。可在本页只读预览；需要导出时请联系维护人员调整副本保存位置。")
    return export_artifact(_report(workspace, path), allowed_roots=(workspace,),
                           export_root=export_root, workspace_id=workspace_id)


def render_backups(st, config, view, *, open_copy, show_error, manager=None):
    with st.container(border=True):
        st.markdown("#### 历史版本与恢复")
        st.caption("应用会在每次开始处理前、覆盖旧文件前和确认保存后自动留存备份；无法保证记录应用关闭期间或连续手动保存之间的每一次修改。旧备份和运行前的原文件备份只供查看或复制。")
        if manager is not None:
            render_checkpoints(st, manager, show_error=show_error)
        workspace = view.workspace_path
        if workspace is None:
            st.caption("暂无历史备份。")
            return
        try:
            protected = workspace / ".ldos" / "report_protection"
            snapshots = []
            if protected.exists():
                from local_doc_output.phase_b.workspaces import read_stable_json
                for manifest in protected.glob("*.json"):
                    record = read_stable_json(manifest, root=workspace)
                    path = _report(workspace, protected / record["snapshot"])
                    if hashlib.sha256(path.read_bytes()).hexdigest() != record["sha256"]:
                        raise ViewerError("受保护版本未通过完整性检查")
                    snapshots.append(path)
            snapshots = tuple(snapshots)
            reports = snapshots + list_reports(workspace)
            if not reports:
                st.caption("暂无历史备份。确认保存新结果或受保护报表被编辑保存后，可在这里查看旧版本。")
                return
            report_labels = _unique_labels(reports, lambda p: report_label(workspace, p))
            selected = st.selectbox("选择备份报表", reports,
                format_func=report_labels.__getitem__, key="backup-report-selection")
            st.caption("备份原件位置（只读，请通过下方按钮复制后使用）：")
            st.code(str(selected), language=None)
            preview, copy = st.columns(2)
            if preview.button("只读查看", key="preview-backup-report"):
                item = preview_report(workspace, selected)
                st.caption(item.detail)
                if item.table is not None:
                    st.dataframe(list(item.table), hide_index=True)
                elif item.text is not None:
                    st.text(item.text)
                else:
                    st.info("此文件暂不支持页内预览，请复制后使用本机工具查看。")
                if item.truncated:
                    st.caption("当前仅显示部分内容；复制后可查看完整报表。")
            if copy.button("复制后打开", key="copy-backup-report"):
                receipt = copy_report(workspace, selected, export_root=config.export_path,
                                      workspace_id=workspace.name,
                                      protected_roots=tuple(getattr(config, name) for name in ("data_path", "control_path", "bundle_path") if hasattr(config, name)))
                st.success("已复制，打开的是可编辑副本。原始备份未修改。")
                st.code(receipt.target_path, language=None)
                open_copy(Path(receipt.target_path))
        except Exception as exc:
            show_error(exc)


def render_checkpoints(st, manager, *, show_error):
    from local_doc_output.phase_b.history_restore import versions, restore, pending_restore
    from local_doc_output.phase_b.runtime import _formal_identity
    from local_doc_output.phase_b.workspaces import is_workspace_stable_idle
    completed = st.session_state.pop("checkpoint-completed", None)
    if completed:
        st.success(completed)
    active = None
    try:
        active = manager.active()
        if active is None or active.manifest.lifecycle_mode != "cumulative_update":
            return
        active_label = getattr(active.manifest, "display_name", None) or "当前功能"
        entries = versions(active)
        from local_doc_output.phase_b.workspaces import read_stable_json
        submissions = []
        for path in active.workspace.history.glob("*.json"):
            row = read_stable_json(path, root=active.workspace.root)
            if row.get("disposition") == "COMMITTED":
                submissions.append((path.stat().st_mtime, row["run_id"]))
        submissions.sort()
        pending = pending_restore(active.workspace).exists()
        idle = is_workspace_stable_idle(active.workspace)
        expected = None if pending else _formal_identity(active.workspace, require_valid_state=False)
    except Exception as error:
        show_error(error)
        return
    finally:
        if active is not None:
            active.release_runtime_claim()
    if pending:
        st.warning("上次历史版本恢复尚未完成，请先继续完成恢复，再生成新结果或迁移保存位置。原版本和恢复前副本均已保留。")
        if st.button("继续完成历史恢复", key="checkpoint-resume"):
            try:
                restore(manager, resume=True)
                st.session_state["checkpoint-completed"] = "历史版本恢复已完成，恢复前副本及历史原件均已保留。"
                st.rerun()
            except Exception as error:
                st.error(display_persisted_text(str(error)))
        return
    if not entries:
        st.caption("暂无可整套恢复的完整备份；旧报表仍可在下方查看和复制。")
        return
    kinds = {
        "committed": "保存后的完整备份",
        "run_start": "运行前的原文件备份（仅查看和复制）",
        "before_restore": "恢复前的原文件备份（仅查看和复制）",
        "damaged": "已损坏的备份（不可恢复）",
    }
    by_id = {item["snapshot_id"]: item for item in entries}
    snapshot_ids = tuple(by_id)
    checkpoint_labels = _unique_labels(
        snapshot_ids,
        lambda sid: _checkpoint_label(by_id[sid], kinds),
    )
    selected_id = st.selectbox(
        "选择完整历史备份",
        snapshot_ids,
        key="checkpoint-selection",
        format_func=checkpoint_labels.__getitem__,
    )
    selected = by_id[selected_id]
    if selected.get("restorable"):
        version_note = "与当前功能版本一致，可整套恢复"
    elif selected.get("valid") is False or selected.get("kind") == "damaged":
        version_note = "与当前功能版本不一致或备份文件已变化，不可直接恢复"
    elif selected.get("package_identity"):
        version_note = "与当前功能版本一致（此备份仅支持查看或复制）"
    else:
        version_note = "无法确认是否与当前功能版本一致"
    st.caption(f"对应功能：{active_label}（{version_note}）")
    files = selected.get("files", {})
    st.caption("包含文件：" + ("、".join(files.get("outputs", {})) or "无") + "；恢复时会一并退回到这个时间点的累计记录，之后保存的内容不再计入当前累计。")
    st.code(selected["path"], language=None)
    origin_time = next((stamp for stamp, run in submissions if run == selected.get("run_id")), None)
    if origin_time is not None:
        later = [(stamp, run) for stamp, run in submissions if stamp > origin_time]
        st.caption("所选版本之后还有以下保存记录（恢复后这些保存不会继续计入当前累计，但原有历史记录文件仍会保留，请先核对）：")
        st.code("\n".join("保存于 " + datetime.fromtimestamp(stamp).strftime("%Y-%m-%d %H:%M:%S")
                          for stamp, _ in later) or "没有之后的保存记录。", language=None)
    if not selected["restorable"]:
        st.info("这个备份只能查看或复制，不能直接恢复覆盖当前已保存的文件和累计记录。")
    confirmed = st.checkbox("我已核对备份时间和范围；同意先保留当前完整文件（含手动修改），再整套恢复所选历史备份与累计记录。", key="checkpoint-confirm")
    if st.button("恢复所选完整备份", key="checkpoint-restore", disabled=not (confirmed and idle and selected["restorable"])):
        try:
            restore(manager, selected["snapshot_id"], expected_current=expected)
            st.session_state["checkpoint-completed"] = "所选完整备份已恢复，恢复前副本及历史原件均已保留。"
            st.rerun()
        except Exception as error:
            st.error(display_persisted_text(str(error)))
