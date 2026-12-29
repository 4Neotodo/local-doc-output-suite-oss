"""Streamlit pieces for source folders, "导入" and in-page file adding.

Kept apart from desktop.py so the shell only needs small hook calls.
"""

from __future__ import annotations

import html
from datetime import date
from pathlib import Path
from typing import Any

from local_doc_output_app import source_import

_REPORT_KEY = "ldos-source-import-report"
_JUST_INSTALLED_KEY = "ldos-source-import-just-installed"
_EDIT_KEY = "ldos-source-import-edit"


def remember_installed(st, package_id: str) -> None:
    """Called after a successful install so settings open the folder prompt."""
    st.session_state[_JUST_INSTALLED_KEY] = package_id


def _store_report(st, workspace_root: Path, title: str, report: source_import.ImportReport) -> None:
    st.session_state[_REPORT_KEY] = {
        "workspace": str(workspace_root), "title": title, "summary": report.summary(),
        "added": report.added, "duplicates": report.duplicates, "archived": report.archived,
        "failed": report.failed, "issues": report.issues, "undecided": report.undecided,
    }


def _render_report(st, workspace_root: Path) -> None:
    value = st.session_state.get(_REPORT_KEY)
    if not isinstance(value, dict) or value.get("workspace") != str(workspace_root):
        return
    tone = st.warning if value["issues"] or value["failed"] or value.get('undecided') else st.success
    tone(f"{value['title']}：{value['summary']}")
    for issue in value["issues"]:
        st.warning(issue)
    details = [("新增或更新", value["added"]), ("旧版本已移入历史（仍可查看，不再参加处理）", value["archived"]),
               ("相同内容已跳过", value["duplicates"]), ("未能导入", value["failed"])]
    if any(items for _, items in details):
        with st.expander("查看导入明细", expanded=bool(value["failed"])):
            for label, items in details:
                if items:
                    st.markdown(f"**{html.escape(label)}**")
                    st.text('\n'.join(items))


def _date_label(item) -> str:
    return "起始日期（必填）" if item.role in source_import.DATE_REQUIRED_ROLES else "起始日期（可不填）"


def render_folder_form(st, workspace_root: Path, manifest: Any, *, key: str, prompt: bool = False,
                       disabled: bool = False) -> None:
    materials = source_import.eligible_materials(manifest)
    if not materials:
        return
    current = source_import.load_source_folders(workspace_root, manifest)
    if prompt:
        st.info("请按材料类型选择要从电脑哪个文件夹导入（不能选应用自身的保存位置）。可以只设置一部分或暂不设置，"
                "之后可随时在“设置”中修改。设置文件夹不会立即导入，也不会调用智能服务。")
    with st.form(key=f"source-folders:{key}", border=False):
        values = {}
        for item in materials:
            spec = current.get(item.material_id, {})
            help_text = "在资源管理器复制完整路径，每行一个文件夹，删除该行即可移除。按本项接受的格式扫描文件夹及其子文件夹，不改动原件。"
            if item.max_count == 1:
                help_text += "只使用一份当前版本；多个文件夹里合计有多份内容不同的新文件时不会导入。"
            paths = st.text_area(
                item.display_name, value='\n'.join(spec.get('folders', [])), key=f"{key}:{item.material_id}",
                placeholder="例如 D:\\业务资料\\" + item.display_name.split("（")[0],
                help=help_text,
                disabled=disabled,
            )
            missing_date = "未填时暂不导入这一项。" if item.role in source_import.DATE_REQUIRED_ROLES else "不填则不限日期。"
            start = st.date_input(
                "扫描导入" + _date_label(item), key=f'{key}:{item.material_id}:date',
                value=date.fromisoformat(spec['start_date']) if spec.get('start_date') else None,
                min_value=date(1900, 1, 1), disabled=disabled,
                help=f"只导入从这一天（含）起修改过的文件。{missing_date}修改日期不会删除已导入的文件。",
            )
            values[item.material_id] = {'folders': paths.splitlines(), 'start_date': start}
        target = getattr(manifest, 'output_distribution', None)
        destination = None
        if target:
            destination = st.text_input(target['label'], value=source_import.distribution_folder(workspace_root),
                                        key=f'{key}:destination', disabled=disabled,
                                        help='确认并保存后自动放入。请填写完整路径，不要与来源文件夹互相包含。')
        columns = st.columns((1, 1, 3))
        saved = columns[0].form_submit_button("保存文件夹设置" if target else "保存来源文件夹", type="primary", disabled=disabled)
        skipped = prompt and columns[1].form_submit_button("暂不设置", disabled=disabled)
    if saved:
        try:
            source_import.save_source_folders(workspace_root, manifest, values, destination=destination)
        except source_import.SourceImportError as exc:
            st.error(str(exc))
        else:
            st.session_state.pop(_JUST_INSTALLED_KEY, None)
            st.success("文件夹设置已保存。" if target else "来源文件夹已保存。以后点击“导入”会从这些文件夹取得新的或变化的文件。")
    elif skipped:
        source_import.skip_setup_prompt(workspace_root, manifest)
        st.session_state.pop(_JUST_INSTALLED_KEY, None)
        st.rerun()


def render_settings_section(st, manager, view) -> None:
    """Settings page: per installed package, modify source folders at any time."""
    installed = manager.list_installed()
    just = st.session_state.get(_JUST_INSTALLED_KEY)
    locked = str(view.run_state).upper() not in {"IDLE", "SUCCEEDED", "FAILED"} or not view.workspace_stable_idle
    for item in sorted(installed, key=lambda item: item.package_id != view.active_package_id):
        try:
            manifest = manager.verify_installed(item)
        except Exception:  # noqa: BLE902 - an unhealthy package is reported elsewhere
            continue
        if not source_import.eligible_materials(manifest):
            continue
        pending = just == item.package_id or source_import.setup_prompt_pending(item.workspace_path, manifest)
        with st.expander(f"导入来源文件夹 · {item.display_name}", expanded=(item.package_id in (just, st.session_state.get(_EDIT_KEY)) or (item.package_id == view.active_package_id and pending))):
            render_folder_form(st, item.workspace_path, manifest, key=f"settings:{item.package_id}",
                               prompt=pending, disabled=locked and item.package_id == view.active_package_id)


def _source_rows(materials, folders) -> str:
    rows = []
    for item in materials:
        spec = folders.get(item.material_id)
        if spec is None:
            value = "未设置来源文件夹 · " + _date_label(item)
        else:
            value = "<br>".join(f'<span class="ldos-path">{html.escape(path)}</span>' for path in spec["folders"])
            value += "<br>" + _date_label(item) + "："
            if spec.get("start_date"):
                value += f"{html.escape(spec['start_date'])}（只导入从这一天起修改过的文件，含当天）"
            elif item.role in source_import.DATE_REQUIRED_ROLES:
                value += "未填，暂不会导入这一项"
            else:
                value += "未填，不限日期"
        rows.append(f'<div class="ldos-kv-row"><span class="ldos-kv-key">{html.escape(item.display_name)}</span>'
                    f'<span class="ldos-kv-val">{value}</span></div>')
    return '<div class="ldos-kv-list">' + "".join(rows) + "</div>"


def render_work_section(st, view, config=None) -> None:
    """Work page: a collapsed status card with 导入, and drag/select adding. Sources are edited in settings only."""
    manifest = view.active_manifest
    workspace_root = view.workspace_path
    if manifest is None or workspace_root is None:
        return
    if not source_import.materials_with_import_roles(manifest):
        return
    state = str(view.run_state).upper()
    idle = state in {"IDLE", "SUCCEEDED", "FAILED"} and view.workspace_stable_idle
    materials = source_import.eligible_materials(manifest)
    if not materials:
        _render_manual_files(st, workspace_root, manifest, idle=idle)
        return
    st.session_state.pop(_EDIT_KEY, None)
    folders = source_import.load_source_folders(workspace_root, manifest)
    status_label = f"已设置 {len(folders)}／{len(materials)} 项来源文件夹" if folders else "尚未设置来源文件夹"
    with st.container(border=True, key="ldos_source_import_card"):
        with st.expander(f"导入材料 · {status_label}", expanded=False):
            st.markdown(_source_rows(materials, folders), unsafe_allow_html=True)
            columns = st.columns((1, 1, 3))
            clicked = columns[0].button("导入", key="ldos-source-import", type="primary", disabled=not (idle and folders),
                help="扫描所有子文件夹，用智能服务根据内容摘录或预览图判断新文件是否属于本功能。同一内容在可选材料不变时只需判断一次；不做业务识别，不会开始处理。")
            if columns[1].button("修改来源文件夹", key="ldos-source-edit"):
                st.session_state[_EDIT_KEY] = manifest.package_id
                st.query_params["page"] = "settings"
                st.rerun()
            if clicked:
                status = st.empty()
                try:
                    report = source_import.import_from_sources(workspace_root, manifest, config=config,
                        progress=lambda done, total: status.caption(f'正在判断 {done}／{total}'))
                except Exception as exc:  # noqa: BLE902 - shown to the user
                    st.error(f"导入未完成：{exc}")
                else:
                    _store_report(st, workspace_root, "导入完成", report)
                    st.rerun()
                finally:
                    status.empty()
        skipped = source_import.skipped_files(workspace_root)
        if skipped:
            with st.expander('已跳过的文件', expanded=False):
                st.text('\n'.join(skipped))
        _render_manual_files(st, workspace_root, manifest, idle=idle)


def _render_manual_files(st, workspace_root: Path, manifest: Any, *, idle: bool) -> None:
    _render_report(st, workspace_root)
    with st.expander("手动添加文件（拖入或选择）", expanded=False):
        st.caption("与“导入”共用查重：相同内容不会重复添加；同名但内容变化会按“原名_导入日期_流水号”另存；"
                   "只需保留最新一份的资料会自动替换，旧版本移入历史。")
        declarations = [item for item in manifest.materials]
        labels = {item.material_id: item.display_name for item in declarations}
        choice = st.selectbox("添加到", [item.material_id for item in declarations],
                              format_func=lambda value: labels[value], key="ldos-source-add-target",
                              disabled=not idle)
        extensions = source_import.accepted_extensions(manifest, choice)
        uploader_label = (
            f"要添加的文件（可传 {'、'.join(ext.upper() for ext in extensions)}）"
            if extensions
            else "要添加的文件"
        )
        uploads = st.file_uploader(
            uploader_label,
            type=extensions or None,
            accept_multiple_files=True,
            key=f"ldos-source-add-files:{choice}",
            disabled=not idle,
        )
        if st.button("添加", key="ldos-source-add", disabled=not (idle and uploads)):
            try:
                report = source_import.add_files(
                    workspace_root, manifest, choice, ((item.name, item.getvalue()) for item in uploads))
            except Exception as exc:  # noqa: BLE902 - shown to the user
                st.error(f"添加未完成：{exc}")
            else:
                _store_report(st, workspace_root, "添加完成", report)
                st.rerun()
    archived = source_import.history_files(workspace_root, manifest)
    if archived:
        with st.expander("查看已替换的旧版本（只读，不参加处理）", expanded=False):
            for label, names in archived.items():
                st.markdown(f"**{html.escape(label)}**：" + html.escape("、".join(names)))
