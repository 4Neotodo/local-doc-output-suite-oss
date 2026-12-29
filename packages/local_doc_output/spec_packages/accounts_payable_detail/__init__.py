from .implementation import AccountsPayablePackage


def create_spec_package(descriptor):
    from local_doc_output.phase_b import email_materials
    if not callable(getattr(email_materials, "embedded_workbook_images", None)):
        raise ValueError("本版应付明细表需要配套应用支持工作簿内嵌图片读取，请先更新共用应用")
    return AccountsPayablePackage(descriptor)


def validate_state_compatibility_v1(request):
    """Read retained payable state and workbook without changing bytes or invoking AI."""
    from pathlib import Path
    from local_doc_output.phase_b.workspaces import WorkspaceLayout, ensure_regular_file
    from .business import OUTPUT_NAME
    from .workbook import read_rows
    if (request.get("schema_version") != "phase-b-state-compatibility-request:v1"
            or request.get("provider_call_budget") != 0
            or request.get("package_id") != "accounts_payable_detail"
            or request.get("lifecycle_mode") != "cumulative_update"):
        raise ValueError("不适用的应付规格包状态兼容检查")
    workspace = WorkspaceLayout.at(Path(request["staged_workspace"]))
    state = workspace.state_current / "current_state.json"
    output = workspace.formal_output_current / OUTPUT_NAME
    state_bytes = ensure_regular_file(workspace.root, state, must_exist=True).read_bytes() if state.exists() else None
    AccountsPayablePackage(None).prepare_current_state(state_bytes=state_bytes, material_snapshots=(), workspace=workspace)
    if output.exists():
        ensure_regular_file(workspace.root, output, must_exist=True)
        read_rows(output, strict=True)
    return {"schema_version": "phase-b-state-compatibility-result:v1", "compatible": True,
            "continuation": "PAYABLE_STATE_AND_CONTINUOUS_WORKBOOK_READABLE"}
