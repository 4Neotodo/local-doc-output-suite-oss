"""Invoice / Packing List package with mandatory rendered-value verification."""

from __future__ import annotations

from datetime import date
from pathlib import Path

from local_doc_output.candidate_outputs import CandidateDocument
from local_doc_output.source_materials import AITextMaterial
from local_doc_output.spec_packages import SpecificationPackageDescriptor

from .implementation import (
    InvoicePLSpecificationPackage as _BaseInvoicePLPackage,
    InvoicePLValidationError,
)
from .post_render import (
    RenderedBusinessConformanceError,
    verify_invoice_candidate_workbook,
    verify_packing_list_candidate_workbook,
)


class InvoicePLSpecificationPackage(_BaseInvoicePLPackage):
    """M1 package plus package-owned post-render business-value readback."""

    def __init__(self, descriptor: SpecificationPackageDescriptor) -> None:
        super().__init__(descriptor)
        self._capture_prepared_data = False
        self._captured_prepared_data: dict[str, object] | None = None
        self._pending_render_verification: tuple[
            date,
            tuple[tuple[str, str, Path], ...],
            dict[str, object],
        ] | None = None

    def prepare_document_data(
        self,
        structured_result: dict[str, object],
        document_date: date,
        *,
        source_materials: tuple[AITextMaterial, ...] | None = None,
    ) -> dict[str, object]:
        document_data = super().prepare_document_data(
            structured_result,
            document_date,
            source_materials=source_materials,
        )
        if self._capture_prepared_data:
            if self._captured_prepared_data is not None:
                raise RenderedBusinessConformanceError(
                    "candidate generation called prepare_document_data more than once"
                )
            self._captured_prepared_data = document_data
        return document_data

    def create_candidate_documents(
        self,
        structured_result: dict[str, object],
        candidate_directory: Path,
        document_date: date,
    ) -> tuple[CandidateDocument, ...]:
        self._pending_render_verification = None
        self._captured_prepared_data = None
        self._capture_prepared_data = True
        try:
            candidate_documents = super().create_candidate_documents(
                structured_result,
                candidate_directory,
                document_date,
            )
        finally:
            self._capture_prepared_data = False

        document_data = self._captured_prepared_data
        self._captured_prepared_data = None
        if document_data is None:
            raise RenderedBusinessConformanceError(
                "candidate generation did not expose its prepared document data"
            )
        candidate_identity = tuple(
            (
                document.role,
                document.filename,
                document.path.resolve(),
            )
            for document in candidate_documents
        )
        self._pending_render_verification = (
            document_date,
            candidate_identity,
            document_data,
        )
        return candidate_documents

    def verify_candidate_documents(
        self,
        structured_result: dict[str, object],
        candidate_documents: tuple[CandidateDocument, ...],
        document_date: date,
    ) -> None:
        del structured_result
        pending = self._pending_render_verification
        self._pending_render_verification = None
        if pending is None:
            raise RenderedBusinessConformanceError(
                "rendered verification requires the immediately preceding candidate generation"
            )
        expected_date, expected_candidate_identity, document_data = pending
        if document_date != expected_date:
            raise RenderedBusinessConformanceError(
                "rendered verification document_date does not match candidate generation"
            )
        if type(candidate_documents) is not tuple:
            raise RenderedBusinessConformanceError(
                "candidate_documents must be a tuple"
            )

        documents_by_role: dict[str, CandidateDocument] = {}
        candidate_identity: list[tuple[str, str, Path]] = []
        for index, document in enumerate(candidate_documents):
            if not isinstance(document, CandidateDocument):
                raise RenderedBusinessConformanceError(
                    f"candidate_documents[{index}] must be a CandidateDocument"
                )
            if document.role in documents_by_role:
                raise RenderedBusinessConformanceError(
                    f"candidate role is duplicated: {document.role!r}"
                )
            documents_by_role[document.role] = document
            candidate_identity.append(
                (
                    document.role,
                    document.filename,
                    document.path.resolve(),
                )
            )
        if tuple(candidate_identity) != expected_candidate_identity:
            raise RenderedBusinessConformanceError(
                "rendered verification candidates do not match candidate generation"
            )
        options = getattr(self, "_output_options", {})
        combined = document_data.get("layout") == "E901" or options.get("workbook_mode", "separate") == "combined"
        expected_roles = {"invoice-packing-list"} if combined else {"invoice", "packing-list"}
        if options.get("include_customer_packaging_details", False):
            expected_roles.add("customer-packaging-details")
        if set(documents_by_role) != expected_roles:
            raise RenderedBusinessConformanceError(
                "candidate roles do not match this run's output selection"
            )

        invoice = document_data.get("invoice")
        packing_list = document_data.get("packing_list")
        if type(invoice) is not dict or type(packing_list) is not dict:
            raise RenderedBusinessConformanceError(
                "prepared document data must contain invoice and packing_list objects"
            )

        from . import customer_workbooks, workbook_bundle, packaging_details
        from tempfile import TemporaryDirectory
        def verify_pair(invoice_path, packing_path):
            if document_data.get("layout") == "B901":
                customer_workbooks.verify(customer_workbooks.b901_invoice(invoice, document_date), invoice_path)
                customer_workbooks.verify(customer_workbooks.b901_packing(packing_list, document_date), packing_path)
            else:
                verify_invoice_candidate_workbook(invoice, invoice_path, document_date)
                verify_packing_list_candidate_workbook(packing_list, packing_path, document_date)
        if document_data.get("layout") == "E901":
            customer_workbooks.verify(customer_workbooks.e901(document_data, document_date, getattr(self, "_render_images", {})),
                                      documents_by_role["invoice-packing-list"].path)
        elif combined:
            path = documents_by_role["invoice-packing-list"].path
            with TemporaryDirectory(prefix="readback-", dir=path.parent) as folder:
                first, second = Path(folder) / "invoice.xlsx", Path(folder) / "packing.xlsx"
                workbook_bundle.single_sheet_copy(path, "INVOICE", first)
                workbook_bundle.single_sheet_copy(path, "PACKING LIST", second)
                verify_pair(first, second)
        else:
            verify_pair(documents_by_role["invoice"].path, documents_by_role["packing-list"].path)
        if "customer-packaging-details" in documents_by_role:
            customer_workbooks.verify(packaging_details.build(document_data, getattr(self, "_source_hashes", {})),
                                      documents_by_role["customer-packaging-details"].path)
