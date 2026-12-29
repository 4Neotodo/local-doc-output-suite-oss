from __future__ import annotations

from datetime import date
import hashlib

from local_doc_output.ai_structuring import (
    AI_TEXT_GENERATION_CAPABILITY,
    AITextService,
    structure_business_input,
)
from local_doc_output.candidate_outputs import create_candidate_outputs
from local_doc_output.phase_b.materials import MaterialSnapshot
from local_doc_output.phase_b.runtime import (
    CandidateArtifact,
    PackageExecutionResult,
    PackageRunContext,
)
from local_doc_output.source_materials import AITextMaterial, AIImageMaterial, workbook_cell_facts

from .verified_implementation import (
    InvoicePLSpecificationPackage as _VerifiedInvoicePLSpecificationPackage,
)
# Load package-owned modules while the kernel's read-only import guard is
# active. Deferred imports during a run would create bytecode in the signed
# installation and make the following commit fail its integrity check.
from . import feedback, local_review, nullable_readback, parallel_structuring, summary_feedback, notices, notice_adapter
from . import multi_pi, layout_data, customer_workbooks, workbook_bundle, packaging_details, source_roles, source_consistency


def _text_material(snapshot: MaterialSnapshot) -> AITextMaterial:
    sections: list[str] = []
    images: list[AIImageMaterial] = []
    for part in snapshot.content_view.parts:
        if part.text is not None:
            sections.append(part.text)
        elif part.binary is not None:
            if part.binary_sha256 != hashlib.sha256(part.binary).hexdigest():
                raise ValueError("visual part identity changed")
            images.append(AIImageMaterial(snapshot.source_name, snapshot.sha256,
                                          part.media_type, part.binary, part.worksheet_name,
                                          part.page_number if part.page_number is not None else part.index + 1))
    if not sections:
        raise ValueError("Invoice materials require original workbook cell evidence")
    material = AITextMaterial(snapshot.source_name, "\n\n".join(sections), tuple(images))
    workbook_cell_facts(material, allow_empty=True)  # Image-only sheets remain eligible for scoped visual review.
    if snapshot.source_name.lower().endswith(".xls") and (
        "ORIGINAL_BIFF8_NUMERIC_SHA256 " + snapshot.sha256
    ) not in material.content.splitlines():
        raise ValueError("original XLS numerical evidence does not match snapshot identity")
    # Neutral topology hint lets the model ask for images without generating
    # every page up front. A logo alone does not force the visual route.
    from io import BytesIO
    from zipfile import ZipFile, BadZipFile
    from dataclasses import replace
    workbook_bytes = getattr(snapshot.content_view, "editable_workbook", None)
    if workbook_bytes is None and snapshot.source_name.lower().endswith(".xlsx") and getattr(snapshot,"snapshot_path",None) is not None:
        workbook_bytes = snapshot.snapshot_path.read_bytes()
    if workbook_bytes is not None:
        try:
            with ZipFile(BytesIO(workbook_bytes)) as archive:
                noncell = any(name.startswith(("xl/media/", "xl/drawings/", "xl/charts/", "xl/embeddings/")) for name in archive.namelist())
            if noncell:
                material = replace(material, content=material.content.removesuffix("WORKBOOK_SOURCE_END") + "NON_CELL_VISUAL_CONTENT_PRESENT\n原工作簿含图片、绘图或图表。仅在这些内容影响识别时请求对应工作表视觉复核。\nWORKBOOK_SOURCE_END")
        except BadZipFile:
            pass  # The already-validated text remains available.
    return material


class InvoicePLSpecificationPackage(_VerifiedInvoicePLSpecificationPackage):
    """Existing business package plus the fixed Phase B runner protocol."""

    # Preserve the established Phase A module identity used to resolve the
    # package-owned workbook renderers and validation error type.
    __module__ = _VerifiedInvoicePLSpecificationPackage.__module__

    def describe_failure(self, error):
        from .post_render import RenderedBusinessConformanceError
        from .invoice_workbook import InvoiceWorkbookError
        from .packing_list_workbook import PackingListWorkbookError
        current = error
        for _ in range(8):
            if current is None:
                break
            code = getattr(current, "code", "")
            if code == "INPUT_ROLE_INVALID":
                return "请放入至少一份出货 PI，以及至少一份工厂箱单或历史 PL，并核对文件角色。"
            if isinstance(current, (InvoiceWorkbookError, PackingListWorkbookError, RenderedBusinessConformanceError)):
                return "生成文件的写入或核对未完成，属于程序处理问题。请在“技术维护”下载诊断，无需为此修改业务原件。"
            if code == "NO_USABLE_RESULT":
                return "本次尚未取得可用的明细识别结果。请在“技术维护”查看识别与服务原因；这不代表原件的地址、PO 或发票号有误。"
            if isinstance(current, (TimeoutError, ConnectionError)) or "PROVIDER" in str(code).upper():
                source = getattr(current, "parallel_source_name", None)
                return (f"{source}：" if source else "") + "智能服务请求未完成，请稍后重试。已确定的输入内容无需修改；诊断中可查看失败阶段与耗时。"
            current = current.__cause__ or current.__context__
        return "本次处理未完成。请在“技术维护”下载诊断查看具体阶段；不能据此判断发票与箱单不属于同一票货物。"

    def execute(self, context: PackageRunContext) -> PackageExecutionResult:
        if not isinstance(context, PackageRunContext):
            raise TypeError("context must be a PackageRunContext")
        if context.manifest.package_id != self.descriptor.package_id:
            raise ValueError("run manifest does not match the package descriptor")
        service = context.services.services.get(AI_TEXT_GENERATION_CAPABILITY)
        if not isinstance(service, AITextService):
            raise ValueError("kernel did not inject a valid ai.text.generate service")
        document_date = context.services.services.get("run.document_date")
        if type(document_date) is not date:
            raise ValueError("kernel service run.document_date must be a date")

        source_materials = tuple(
            _text_material(snapshot) for snapshot in context.material_snapshots
        )
        from .parallel_structuring import structure_invoice_materials
        pi_sources = [item.source_name for item in context.material_snapshots
                      if item.material_id == "shipping_pi"]
        if not pi_sources:
            raise ValueError("kernel must bind at least one shipping_pi material")
        self._output_options = dict(context.services.services.get("run.package_options") or {})
        if self._output_options.get("workbook_mode", "separate") not in {"combined", "separate"} or type(self._output_options.get("include_customer_packaging_details", False)) is not bool:
            raise ValueError("invalid Invoice/PL output options")
        self._source_roles = {s.source_name: s.material_id for s in context.material_snapshots}
        self._source_hashes = {s.source_name: s.sha256 for s in context.material_snapshots}
        self._source_workbooks = {}
        for snapshot in context.material_snapshots:
            if snapshot.material_id != "shipping_pi": continue
            raw = getattr(snapshot.content_view, "editable_workbook", None)
            if raw is None and snapshot.source_name.lower().endswith(".xlsx"):
                raw = snapshot.snapshot_path.read_bytes()
            if raw is not None: self._source_workbooks[snapshot.source_name] = raw
        structured_result, workflow = structure_invoice_materials(
            self, service, source_materials, shipping_source_names=tuple(pi_sources),
            max_concurrency=context.services.services.get("run.model_concurrency", 1),
            visual_service=context.services.services.get("workbook.visuals.on-demand"),
            run_timeout_seconds=context.services.services.get("run.invoice_timeout_seconds", 600.0),
        )
        documents = create_candidate_outputs(
            self,
            structured_result,
            context.candidate_directory,
            document_date,
        )
        self.verify_candidate_documents(
            structured_result,
            documents,
            document_date,
        )
        deliverable_by_role = {
            "invoice": "invoice_pl_documents",
            "packing-list": "invoice_pl_documents",
            "invoice-packing-list": "invoice_pl_documents",
            "customer-packaging-details": "customer_packaging_details",
        }
        artifacts = tuple(
            CandidateArtifact(deliverable_by_role[document.role], document.path)
            for document in documents
        )
        if "invoice_pl_documents" not in {item.deliverable_id for item in artifacts}:
            raise ValueError("Invoice/PL candidate roles are incomplete")
        return PackageExecutionResult(
            artifacts=artifacts,
            state_value=None,
            user_summary="发票和装箱单已生成。",
            user_detail=(
                "已核对文件写入与识别结果一致；留空项和待复核事项请按下方说明检查。"
            ),
            machine_diagnostics={
                "document_date": document_date.isoformat(),
                "output_options": self._output_options,
                "material_identities": [
                    {
                        "material_id": item.material_id,
                        "sha256": item.sha256,
                    }
                    for item in context.material_snapshots
                ],
                "structured_top_level_keys": sorted(set(structured_result) & {"invoice", "packing_list", "review_requests"}),
                "ai_workflow_plan": workflow,
            },
        )


def create_spec_package(descriptor):
    return InvoicePLSpecificationPackage(descriptor)
