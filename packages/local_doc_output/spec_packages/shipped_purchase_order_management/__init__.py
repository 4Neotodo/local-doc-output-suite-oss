"""已出货采购订单管理表规格包唯一共享加载入口。"""

from . import notice_adapter as _notice_adapter
from . import canonical_runtime as _runtime
from .canonical_runtime import ShippedPurchaseOrderManagementSpecificationPackage
from .audit_closure import install_audit_closure
from .code_closure_v1_2_3 import install_v1_2_3_code_closure
from .phase_b_adapter import execute_phase_b, prepare_current_state, required_material_content


install_audit_closure(_runtime)
install_v1_2_3_code_closure(_runtime)


class ShippedPurchaseOrderManagementSpecificationPackage(
    _runtime.ShippedPurchaseOrderManagementSpecificationPackage
):
    """Existing product package plus the shared Phase B runner protocol."""

    __module__ = _runtime.ShippedPurchaseOrderManagementSpecificationPackage.__module__

    def prepare_current_state(self, *, state_bytes, material_snapshots, workspace):
        return prepare_current_state(
            self, state_bytes=state_bytes,
            material_snapshots=material_snapshots, workspace=workspace,
        )

    def required_material_content(self, *, material_snapshots, state_bytes, workspace):
        return required_material_content(self, material_snapshots=material_snapshots,
                                         state_bytes=state_bytes, workspace=workspace)

    def describe_failure(self, error):
        from local_doc_output.phase_b.errors import exception_chain
        current = error
        seen = set()
        while current is not None and id(current) not in seen:
            seen.add(id(current))
            user_message = getattr(current, "user_message", None)
            if type(user_message) is str and user_message.strip():
                return user_message.strip()
            current = current.__cause__ or current.__context__
        if any(item.get("code") == "MODEL_SCHEMA_FIELDS_INVALID" for item in exception_chain(error)):
            return "智能服务返回的识别结果不完整，本次未生成报表。可重新尝试；若仍失败，请到技术维护页下载处理记录并交给维护人员。无需先修改原文件。"
        return "采购订单报表的识别结果未通过核对。请检查采购订单、发票和箱单是否能对应，同一编号的材料是否内容一致；若原文件无误，请到技术维护页下载本次处理记录并交给维护人员。"

    def execute(self, context):
        return execute_phase_b(self, context)


def create_spec_package(descriptor):
    """Create the package through the repository specification-package contract."""

    return ShippedPurchaseOrderManagementSpecificationPackage(descriptor)


def validate_state_compatibility_v1(request):
    """Read retained state with this package's installed audit/code closures; no AI."""
    from .phase_b_adapter import validate_retained_workspace_for_update

    return validate_retained_workspace_for_update(request, package_factory=create_spec_package)
