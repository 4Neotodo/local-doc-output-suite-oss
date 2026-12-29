"""物流费用汇总规格包唯一共享加载入口。"""

from __future__ import annotations

from local_doc_output.spec_packages import SpecificationPackageDescriptor

from .phase_b_adapter import (
    describe_failure,
    execute_phase_b,
    prepare_current_state,
    required_material_content,
)


class LogisticsFeeSummarySpecificationPackage:
    """Cumulative Phase B specification package for 《物流费用汇总》."""

    def __init__(self, descriptor: SpecificationPackageDescriptor) -> None:
        if not isinstance(descriptor, SpecificationPackageDescriptor):
            raise TypeError("descriptor must be a SpecificationPackageDescriptor")
        self.descriptor = descriptor

    def prepare_current_state(self, *, state_bytes, material_snapshots, workspace):
        return prepare_current_state(
            self,
            state_bytes=state_bytes,
            material_snapshots=material_snapshots,
            workspace=workspace,
        )

    def required_material_content(self, *, material_snapshots, state_bytes, workspace):
        return required_material_content(
            self,
            material_snapshots=material_snapshots,
            state_bytes=state_bytes,
            workspace=workspace,
        )

    def describe_failure(self, error):
        return describe_failure(self, error)

    def execute(self, context):
        return execute_phase_b(self, context)


def create_spec_package(
    descriptor: SpecificationPackageDescriptor,
) -> LogisticsFeeSummarySpecificationPackage:
    """Create the specification package via the repository entrypoint contract."""
    return LogisticsFeeSummarySpecificationPackage(descriptor)


def validate_state_compatibility_v1(request):
    """验证新版能按实际处理路径读取旧汇总状态，不改文件，不调用智能服务。"""
    from pathlib import Path
    from local_doc_output.phase_b.workspaces import WorkspaceLayout, ensure_regular_file
    from .state_store import load_state_from_context, prepare_state_for_kernel

    if (request.get("schema_version") != "phase-b-state-compatibility-request:v1"
            or request.get("provider_call_budget") != 0
            or request.get("package_id") != "logistics_fee_summary"
            or request.get("lifecycle_mode") != "cumulative_update"):
        raise ValueError("不适用的物流费用汇总状态兼容检查")
    workspace = WorkspaceLayout.at(Path(request["staged_workspace"]))
    state = workspace.state_current / "current_state.json"
    state_bytes = (ensure_regular_file(workspace.root, state, must_exist=True).read_bytes()
                   if state.exists() else None)
    load_state_from_context(prepare_state_for_kernel(state_bytes=state_bytes, workspace=workspace), workspace)
    return {"schema_version": "phase-b-state-compatibility-result:v1", "compatible": True,
            "continuation": "LOGISTICS_FEE_SUMMARY_STATE_READABLE"}
