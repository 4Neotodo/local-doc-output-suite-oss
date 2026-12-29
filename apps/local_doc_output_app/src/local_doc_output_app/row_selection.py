"""Shared explicit row decisions for packages opting into the v3 contract."""
from local_doc_output.phase_b.errors import display_persisted_text
from local_doc_output.phase_b.workspaces import read_stable_json

def render_row_selection(st,view):
    if str(view.run_state).upper() != "AWAITING_COMMIT" or view.workspace_path is None:return None
    record=read_stable_json(view.workspace_path/".ldos"/"active_run.json",root=view.workspace_path)
    if "row_selection" not in record:return None
    choices=record["row_selection"]
    if view.active_manifest.lifecycle_mode == "generate_once":
        st.markdown("#### 选择要保存的结果")
        if not choices:
            st.info("没有可以保存的结果，原因见上面。")
        if record.get("purpose_settlement_wait"):
            st.warning(display_persisted_text(record["purpose_settlement_wait"]))
        ready = []
        from local_doc_output_app.packing_handoff import declared
        handoff = declared(view.active_manifest)
        for item in choices:
            saved = record.get("purpose_saves", {}).get(item["id"], {})
            if saved.get("state") == "saved":
                st.caption(f"{item['description']}：本次已保存")
                continue
            if saved.get("state") in {"failed", "installing"}:
                st.warning(f"{item['description']}：本次尚未保存。{display_persisted_text(saved.get('detail', ''))}")
            if handoff is not None and item["id"] == handoff["deliverable_id"]:
                from local_doc_output_app.packing_handoff import handoff_status
                link = handoff_status(view.workspace_path, record["run_id"])
                if not link or link["status"] not in {"候选", "已保存"}:
                    continue
            if st.checkbox(item["description"], value=True, help=item.get("source_name", ""),
                           key=f"save-purpose-{record['run_id']}-{item['id']}"):
                ready.append(item["id"])
        return tuple(ready)
    st.markdown("#### 选择本次要保存的条目")
    st.caption("勾选本次要保存的条目；一条可能包含一行或一组关联行，具体范围和行数见明细，整条一起保留或排除。红色表示重复事项，黄色表示可能重复；可在依据中查看已有报表中的对应行。原有报表行不参与本次取舍。")
    if not choices:
        st.info("本次没有新增待保存条目。确认后按本功能规则记录已处理的输入。")
        return ()
    rows=[{"输出":True,"序号":index,"警告":{"red":"🔴 重复事项","yellow":"🟡 可能重复"}.get(x.get("level"),""),
           "明细":x["description"],"来源":x["source_name"],"依据":"\n".join(x.get("reasons",[])),"行号":x["id"]} for index,x in enumerate(choices,1)]
    edited=st.data_editor(rows,hide_index=True,disabled=["序号","警告","明细","来源","依据","行号"],
        column_config={"行号":None},key="row-choice-"+record["run_id"],use_container_width=True)
    if hasattr(edited,"to_dict"):edited=edited.to_dict("records")
    selected=tuple(x["行号"] for x in edited if x["输出"])
    st.caption(f"已选择 {len(selected)} 条待保存条目；排除 {len(rows)-len(selected)} 条。")
    if all(type(item.get("physical_row_count")) is int and item["physical_row_count"] >= 0 for item in choices):
        kept = set(selected)
        selected_count = sum(item["physical_row_count"] for item in choices if item["id"] in kept)
        excluded_count = sum(item["physical_row_count"] for item in choices if item["id"] not in kept)
        st.caption(f"按本功能规则，所选条目共包含 {selected_count} 行明细；排除条目共包含 {excluded_count} 行明细。这不是整份报表的总行数。")
    return selected
