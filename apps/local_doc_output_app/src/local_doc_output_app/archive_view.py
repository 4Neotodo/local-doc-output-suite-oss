"""结果页“归档”入口、确认页与结果清单的 Streamlit 视图层。

与核心服务模块 `archiving.py` 分离：
- 本模块只负责界面呈现与交互状态，不直接读写工作区或归档文件；
- 所有功能名、类别名、输出名均取自规格包声明，不含任何包专属判断；
- 面向经办人的文字全部采用日常业务用语。
"""

from __future__ import annotations

import html
import re
from dataclasses import replace
from pathlib import Path
from typing import Any, Callable

from local_doc_output_app.archiving import (
    ARCHIVE_STATUS_PARTIAL,
    CONFLICT_ACTION_REPLACE,
    CONFLICT_ACTION_SAVE_AS,
    ArchiveConflictDecision,
    ArchiveError,
    ArchiveExecutionResult,
    ArchivePlan,
    ArchivePlanItem,
    ArchiveResultItem,
    archive_status_summary,
    execute_archive,
    plan_archive,
    should_show_archive,
)
from local_doc_output_app.config import AppConfig, save_config

_ACTIVE_STATE_KEY = "ldos_archive_active_panel"
_LAST_RESULT_KEY = "ldos_archive_last_result"

_CONFLICT_ACTION_LABELS = {
    CONFLICT_ACTION_REPLACE: "替换（这是新版本）",
    CONFLICT_ACTION_SAVE_AS: "另存为另一份（文件名后加序号）",
}


def _workspace_key(workspace_path: Path) -> str:
    return str(Path(workspace_path))


def _clear_conflict_widget_state(session_state: dict[str, Any], run_id: str) -> None:
    prefixes = (
        f"archive-conflict-action:{run_id}:",
        f"archive-conflict-target:{run_id}:",
    )
    for key in [k for k in session_state if isinstance(k, str) and k.startswith(prefixes)]:
        session_state.pop(key, None)


def _open_confirm_panel(st: Any, workspace_path: Path, run_id: str) -> None:
    _clear_conflict_widget_state(st.session_state, run_id)
    st.session_state[_ACTIVE_STATE_KEY] = {
        "workspace": _workspace_key(workspace_path),
        "run_id": run_id,
        "mode": "confirm",
    }
    st.rerun()


def _close_panel(st: Any, run_id: str | None = None) -> None:
    if run_id:
        _clear_conflict_widget_state(st.session_state, run_id)
    st.session_state.pop(_ACTIVE_STATE_KEY, None)
    st.rerun()


def _is_archive_enabled(view: Any) -> bool:
    manifest = getattr(view, "active_manifest", None)
    workspace_path = getattr(view, "workspace_path", None)
    if manifest is None or workspace_path is None:
        return False
    return should_show_archive(manifest)


def render_active_run_archive_entry(st: Any, config: AppConfig, view: Any) -> None:
    """在结果页顶部未结束运行的提示旁渲染“归档”按钮与状态标签（归档 §4）。"""
    if not _is_archive_enabled(view):
        return
    run_id = getattr(view, "run_id", None)
    if not isinstance(run_id, str) or not run_id:
        return
    workspace_path = Path(view.workspace_path)
    if not (workspace_path / ".ldos" / "active_run.json").is_file():
        return

    status = archive_status_summary(workspace_path, run_id)
    with st.container(border=True):
        info_col, action_col = st.columns((7, 3))
        info_col.markdown("**当前运行归档**")
        if status.label:
            info_col.caption(status.label)
        else:
            info_col.caption("当前运行尚未结束，也可以立即归档；确认前会列出尚未保存的输出。")
        if action_col.button(
            "归档",
            key=f"archive-active:{run_id}",
            use_container_width=True,
        ):
            _open_confirm_panel(st, workspace_path, run_id)


def render_history_run_archive_cell(
    st: Any,
    container: Any,
    config: AppConfig,
    view: Any,
    run_id: str,
) -> None:
    """在“处理历史”单条记录旁渲染“归档”按钮与状态标签（归档 §4）。"""
    if not _is_archive_enabled(view):
        return
    workspace_path = Path(view.workspace_path)
    status = archive_status_summary(workspace_path, run_id)
    if container.button(
        "归档",
        key=f"archive-history:{run_id}",
        use_container_width=True,
    ):
        _open_confirm_panel(st, workspace_path, run_id)
    if status.label:
        container.caption(status.label)


def _inline_code(value: object) -> str:
    """用安全 Markdown 反引号包裹行内代码（不对 `&` 做多余 HTML 转义，同时防止反引号截断）。"""
    text = str(value).replace("\r", " ").replace("\n", " ")
    longest = max((len(m.group(0)) for m in re.finditer(r"`+", text)), default=0)
    fence = "`" * (longest + 1)
    if text.startswith("`") or text.endswith("`"):
        return f"{fence} {text} {fence}"
    return f"{fence}{text}{fence}"


def _format_plan_item_line(item: ArchivePlanItem) -> str:
    target_part = f" → {_inline_code(item.target_display_path)}" if item.target_display_path else ""
    reason_part = f"（{item.reason}）" if item.reason else ""
    return f"- **{html.escape(item.category_name)}** · {html.escape(item.source_name)}：**{html.escape(item.action_label)}**{target_part}{html.escape(reason_part)}"


def _render_inline_archive_root_setup(
    st: Any,
    config: AppConfig,
    plan: ArchivePlan,
) -> None:
    """当归档根目录未设置或不可访问时，在确认页就地提供设置入口与保存按钮。"""
    if plan.archive_root_missing:
        st.warning(plan.archive_root_error or "还没有设置归档根目录，请先设置后再归档。")
    else:
        st.error(plan.archive_root_error or "当前归档根目录无法读写，请检查路径或重新选择。")
    if plan.unsaved_warning:
        st.warning(plan.unsaved_warning)
    entered = st.text_input(
        "归档根目录",
        value=config.archive_root,
        key=f"archive-inline-root:{plan.run_id}",
        placeholder="例如 D:\\财务共享\\归档",
        help="填写归档根目录的完整路径（设置一次，归档与读取归档目录的功能共用）。",
    )
    btn_save, btn_cancel, _ = st.columns((2, 1, 5))
    if btn_save.button("保存并继续", type="primary", key=f"archive-save-root:{plan.run_id}", use_container_width=True):
        trimmed = entered.strip()
        if not trimmed:
            st.error("请先填写归档根目录的完整路径。")
            return
        try:
            save_config(replace(config, archive_root=trimmed))
        except Exception:
            st.error("归档根目录未能保存，请检查路径是否可写后重试。")
        else:
            st.success("归档根目录已保存，正在重新检查归档清单。")
            st.rerun()
    if btn_cancel.button("取消", key=f"archive-cancel-root:{plan.run_id}", use_container_width=True):
        _close_panel(st, plan.run_id)


def _render_conflict_choices(
    st: Any,
    plan: ArchivePlan,
) -> tuple[dict[str, ArchiveConflictDecision], list[str]]:
    """逐项渲染同名异内容正式输出的选择控件（严禁设置默认值）。"""
    decisions: dict[str, ArchiveConflictDecision] = {}
    pending_names: list[str] = []
    if not plan.conflicts:
        return decisions, pending_names

    st.markdown("##### 同名文件处理（请逐项选择）")
    st.caption("以下正式输出在目标文件夹中已有同名但内容不同的文件，请明确选择“替换（这是新版本）”或“另存为另一份”。")
    for conflict in plan.conflicts:
        with st.container(border=True):
            st.markdown(f"**{html.escape(conflict.category_name)} · {html.escape(conflict.source_name)}**")
            if conflict.reason:
                st.caption(conflict.reason)
            action = st.radio(
                f"处理方式（{conflict.source_name}）",
                options=[CONFLICT_ACTION_REPLACE, CONFLICT_ACTION_SAVE_AS],
                format_func=lambda opt: _CONFLICT_ACTION_LABELS[opt],
                index=None,
                key=f"archive-conflict-action:{plan.run_id}:{conflict.item_key}",
            )
            if action == CONFLICT_ACTION_REPLACE:
                if conflict.is_repeat_same_run or len(conflict.replace_candidates) == 1:
                    chosen = conflict.replace_candidates[0]
                    st.caption(f"将替换已归档的“{chosen.filename}”，旧版本会移至“_旧版”文件夹。")
                    decisions[conflict.item_key] = ArchiveConflictDecision(
                        action=CONFLICT_ACTION_REPLACE,
                        replace_target_relative_path=chosen.relative_path,
                    )
                else:
                    option_rels = [opt.relative_path for opt in conflict.replace_candidates]
                    option_labels = {
                        opt.relative_path: (
                            f"{opt.filename}（修改时间：{opt.modified_at[:16].replace('T', ' ')}）"
                            if opt.modified_at
                            else opt.filename
                        )
                        for opt in conflict.replace_candidates
                    }
                    chosen_rel = st.radio(
                        f"请选择要替换哪一份（{conflict.source_name}）",
                        options=option_rels,
                        format_func=lambda rel: option_labels[rel],
                        index=None,
                        key=f"archive-conflict-target:{plan.run_id}:{conflict.item_key}",
                    )
                    if chosen_rel is None:
                        pending_names.append(conflict.source_name)
                    else:
                        decisions[conflict.item_key] = ArchiveConflictDecision(
                            action=CONFLICT_ACTION_REPLACE,
                            replace_target_relative_path=chosen_rel,
                        )
            elif action == CONFLICT_ACTION_SAVE_AS:
                preview_name = (
                    Path(conflict.save_as_preview_relative_path).name
                    if conflict.save_as_preview_relative_path
                    else f"{Path(conflict.source_name).stem}_1{Path(conflict.source_name).suffix}"
                )
                st.caption(f"将另存为“{preview_name}”，保留原有文件不变。")
                decisions[conflict.item_key] = ArchiveConflictDecision(action=CONFLICT_ACTION_SAVE_AS)
            else:
                pending_names.append(conflict.source_name)
    return decisions, pending_names


def _render_confirm_panel(
    st: Any,
    config: AppConfig,
    view: Any,
    run_id: str,
) -> None:
    workspace_path = Path(view.workspace_path)
    manifest = view.active_manifest
    with st.container(border=True):
        st.markdown(f"#### 归档确认 · {html.escape(manifest.display_name)}")
        try:
            plan = plan_archive(workspace_path, manifest, run_id, config.archive_root)
        except ArchiveError as exc:
            st.error(exc.detail)
            if st.button("关闭", key=f"archive-close-error:{run_id}"):
                _close_panel(st, run_id)
            return

        if not plan.can_execute:
            _render_inline_archive_root_setup(st, config, plan)
            return

        # 归档目录与年月说明
        assert plan.archive_root is not None and plan.archive_month is not None
        st.markdown(
            f"**归档月份**：{_inline_code(plan.archive_month)}　｜　**归档根目录**：{_inline_code(plan.archive_root)}"
        )
        if plan.month_fallback:
            st.info(plan.month_source_note)
        elif plan.month_source_note:
            st.caption(plan.month_source_note)

        # 未保存输出提醒（归档 §4）
        if plan.unsaved_warning:
            st.warning(plan.unsaved_warning)

        # 计划动作清单
        outputs = [item for item in plan.items if item.kind == "output"]
        materials = [item for item in plan.items if item.kind == "material"]
        if not plan.items:
            st.info("本次运行没有需要归档的文件。")
        if outputs:
            st.markdown("##### 正式输出")
            st.markdown("\n".join(_format_plan_item_line(item) for item in outputs))
        if materials:
            st.markdown("##### 输入与参考资料")
            st.markdown("\n".join(_format_plan_item_line(item) for item in materials))

        # 同名异内容冲突逐项决策（无默认值）
        decisions, pending_names = _render_conflict_choices(st, plan)

        # 确认或取消
        col_confirm, col_cancel, _ = st.columns((2, 1, 5))
        confirm_disabled = bool(pending_names)
        if col_confirm.button(
            "确认归档",
            type="primary",
            key=f"archive-confirm:{run_id}",
            disabled=confirm_disabled,
            use_container_width=True,
        ):
            try:
                result = execute_archive(plan, decisions=decisions)
            except ArchiveError as exc:
                st.error(exc.detail)
            else:
                _clear_conflict_widget_state(st.session_state, run_id)
                st.session_state[_LAST_RESULT_KEY] = {
                    "workspace": _workspace_key(workspace_path),
                    "run_id": run_id,
                    "result": result,
                }
                st.session_state[_ACTIVE_STATE_KEY] = {
                    "workspace": _workspace_key(workspace_path),
                    "run_id": run_id,
                    "mode": "result",
                }
                st.rerun()
        if col_cancel.button("取消", key=f"archive-cancel:{run_id}", use_container_width=True):
            _close_panel(st, run_id)
        if pending_names:
            st.caption("请先完成上方所有同名文件的选择，再点“确认归档”。")


def _format_result_item_line(item: ArchiveResultItem) -> str:
    target_part = f" → {_inline_code(item.target_display_path)}" if item.target_display_path else ""
    reason_part = f"（{item.reason}）" if item.reason else ""
    return f"- **{html.escape(item.status_label)}**｜{html.escape(item.category_name)} · {html.escape(item.source_name)}{target_part}{html.escape(reason_part)}"


def _render_result_panel(
    st: Any,
    view: Any,
    run_id: str,
    *,
    open_path: Callable[[Path], None] | None = None,
) -> None:
    workspace_path = Path(view.workspace_path)
    stored = st.session_state.get(_LAST_RESULT_KEY)
    if (
        not isinstance(stored, dict)
        or stored.get("workspace") != _workspace_key(workspace_path)
        or stored.get("run_id") != run_id
        or not isinstance(stored.get("result"), ArchiveExecutionResult)
    ):
        _close_panel(st, run_id)
        return

    result: ArchiveExecutionResult = stored["result"]
    with st.container(border=True):
        st.markdown(f"#### 归档结果清单 · {html.escape(result.package_display_name)}")
        if result.status == ARCHIVE_STATUS_PARTIAL:
            st.warning(
                f"部分归档（可重试） · 本次有 {len(result.incomplete)} 项未完成，请关闭占用的程序后点“重试未完成项”。"
            )
        else:
            st.success(
                f"{result.status_label} · 已完成 {len(result.completed)} 项，已跳过 {len(result.skipped)} 项"
                + (f"，留在原处/未归档 {len(result.left_in_place)} 项" if result.left_in_place else "")
                + "。"
            )

        st.markdown(
            f"**归档月份**：{_inline_code(result.archive_month)}　｜　**归档根目录**：{_inline_code(result.archive_root)}"
        )
        if result.month_fallback:
            st.info(result.month_source_note)
        elif result.month_source_note:
            st.caption(result.month_source_note)
        if result.unsaved_outputs:
            st.caption(f"以下未保存的输出未归档：{'、'.join(result.unsaved_outputs)}。")

        if result.incomplete:
            st.markdown("##### 未完成（可重试）")
            st.markdown("\n".join(_format_result_item_line(item) for item in result.incomplete))
        if result.left_in_place:
            st.markdown("##### 留在原处 / 未归档")
            st.markdown("\n".join(_format_result_item_line(item) for item in result.left_in_place))
        if result.completed:
            st.markdown("##### 已完成")
            st.markdown("\n".join(_format_result_item_line(item) for item in result.completed))
        if result.skipped:
            st.markdown("##### 已跳过（已有相同内容）")
            st.markdown("\n".join(_format_result_item_line(item) for item in result.skipped))

        actions = st.columns((2, 2, 2, 2))
        col_idx = 0
        if result.status == ARCHIVE_STATUS_PARTIAL or result.incomplete:
            if actions[col_idx].button(
                "重试未完成项",
                type="primary",
                key=f"archive-retry:{run_id}",
                use_container_width=True,
            ):
                _open_confirm_panel(st, workspace_path, run_id)
            col_idx += 1
        if open_path is not None:
            month_folder = result.archive_root / result.archive_month
            target_open = month_folder if month_folder.is_dir() else result.archive_root
            if actions[col_idx].button(
                "打开归档文件夹",
                key=f"archive-open-dir:{run_id}",
                use_container_width=True,
            ):
                try:
                    open_path(target_open)
                except Exception:
                    st.error("无法打开归档文件夹，请检查文件夹是否存在或稍后再试。")
            col_idx += 1
        if actions[col_idx].button(
            "关闭结果清单",
            key=f"archive-close-result:{run_id}",
            use_container_width=True,
        ):
            _close_panel(st, run_id)


def render_archive_panel(
    st: Any,
    config: AppConfig,
    view: Any,
    *,
    open_path: Callable[[Path], None] | None = None,
) -> None:
    """若当前会话已点开某次运行的归档确认页或结果清单，则在结果页中渲染。"""
    if not _is_archive_enabled(view):
        return
    workspace_path = Path(view.workspace_path)
    state = st.session_state.get(_ACTIVE_STATE_KEY)
    if not isinstance(state, dict) or state.get("workspace") != _workspace_key(workspace_path):
        return
    run_id = state.get("run_id")
    mode = state.get("mode")
    if not isinstance(run_id, str) or not run_id:
        return
    if mode == "confirm":
        _render_confirm_panel(st, config, view, run_id)
    elif mode == "result":
        _render_result_panel(st, view, run_id, open_path=open_path)
