"""Invoice/PL orchestration and output safety. Business projection is nullable."""
from __future__ import annotations
import json
import re
from datetime import date
from pathlib import Path, PurePosixPath, PureWindowsPath
from local_doc_output.ai_structuring import AITextRequest, AITextResponse, SafeFailureDiagnostic, _safe_field
from local_doc_output.candidate_outputs import CandidateDocument
from local_doc_output.source_materials import AITextMaterial, WorkbookCellFact, validate_ai_text_materials, workbook_cell_facts, workbook_worksheet_names
from local_doc_output.spec_packages import SpecificationPackageDescriptor
from .invoice_workbook import write_invoice_workbook
from .packing_list_workbook import write_packing_list_workbook


class InvoicePLValidationError(ValueError):
    """A small set of input, no-result or output-safety failures."""

    diagnostic_component = "package"

    def __init__(self, message: str, *, code: str = "STRUCTURE_INVALID", field: str | None = None) -> None:
        super().__init__(message)
        self.code = code
        # Extract only a bounded, allowlisted schema path, never error prose,
        # unknown keys, customer values, source filenames or raw responses.
        prefix = re.match(r"\$(?:\.[a-z_]+|\[[0-9]+\])*", message)
        self.safe_diagnostic = SafeFailureDiagnostic(code, _safe_field(field or (prefix.group() if prefix else "$")))


def _plain_dict(value: object, path: str) -> dict[str, object]:
    if type(value) is not dict:
        raise InvoicePLValidationError(f"{path} must be a plain object")
    return value


def _candidate_output_paths(candidate_directory: Path, invoice_no: str) -> tuple[Path, Path]:
    """Validate the entire pair before either renderer can create a file.

    Check both path grammars on every host: a Windows drive/UNC/ADS must not
    become an apparently harmless POSIX filename. Never sanitize the Invoice
    identity, and never rely on an out-of-bounds target already existing.
    """
    try:
        if (not isinstance(candidate_directory, Path)
                or candidate_directory.is_symlink()
                or not candidate_directory.is_dir()):
            raise ValueError("candidate root is not an ordinary directory")
        root = candidate_directory.resolve(strict=True)
        paths = []
        for suffix in (" INVOICE.xlsx", " PACKING LIST.xlsx"):
            name = invoice_no + suffix
            windows = PureWindowsPath(name)
            posix = PurePosixPath(name)
            device = name.split(".", 1)[0].rstrip(" .").upper()
            if (not invoice_no or invoice_no != invoice_no.strip()
                    or any(ord(char) < 32 or ord(char) == 127 for char in name)
                    or any(char in '<>:"/\\|?*' for char in name)
                    or windows.drive or windows.root or posix.is_absolute()
                    or windows.name != name or posix.name != name
                    or device in {"CON", "PRN", "AUX", "NUL"}
                    or re.fullmatch(r"(?:COM|LPT)[1-9¹²³]", device)):
                raise ValueError("output name is not a portable direct filename")
            path = candidate_directory / name
            if path.resolve(strict=False).parent != root:
                raise ValueError("output path escapes candidate root")
            if path.is_symlink() or path.exists():
                raise ValueError("output target already exists")
            paths.append(path)
        return paths[0], paths[1]
    except (OSError, RuntimeError, ValueError) as exc:
        raise InvoicePLValidationError(
            "output pair requires unused direct candidate filenames",
            field="$.invoice.invoice_no",
        ) from exc


class InvoicePLSpecificationPackage:

    def __init__(self, descriptor: SpecificationPackageDescriptor) -> None:
        self.descriptor = descriptor
        self._source_material_names: tuple[str, ...] | None = None
        self._source_materials: dict[str, AITextMaterial] = {}
        self._source_cells: dict[str, dict[tuple[str, str], WorkbookCellFact]] = {}
        self._source_sheet_order: dict[tuple[str, str], int] = {}
        self._run_warnings: list[dict[str, object]] = []
        self._shipping_mark_evidence: list[dict[str, object]] = []
        self._shipping_mark_warnings: list[dict[str, object]] = []
        self._summary_comparisons: list[dict[str, object]] = []
        self._description_evidence: list[dict[str, object]] = []


    def _bind_source_materials(
        self,
        source_materials: tuple[AITextMaterial, ...],
        *, enforce_request_image_limits: bool = True,
    ) -> tuple[AITextMaterial, ...]:
        self._source_material_names = None
        self._source_materials = {}
        self._source_cells = {}
        self._source_sheet_order = {}
        self._run_warnings = []
        self._review_warnings = []
        self._review_evidence = []
        self._shipping_mark_evidence = []
        self._shipping_mark_warnings = []
        self._summary_comparisons = []
        self._description_evidence = []
        validated = validate_ai_text_materials(
            source_materials, enforce_request_image_limits=enforce_request_image_limits,
        )
        cells = {}
        sheet_order = {}
        for material in validated:
            try:
                facts = workbook_cell_facts(material, allow_empty=True)
                names = workbook_worksheet_names(material)
                if any(image.worksheet_name not in names for image in material.images):
                    raise ValueError("image does not identify an original workbook sheet")
            except (TypeError, ValueError) as exc:
                raise InvoicePLValidationError("original workbook cell evidence is required",
                                               code="MATERIAL_CONTENT_UNREADABLE", field="$.source_materials") from exc
            cells[material.source_name] = facts
            sheet_order.update({(material.source_name, name): index for index, name in enumerate(names)})
        self._source_cells = cells
        self._source_sheet_order = sheet_order
        self._source_materials = {material.source_name: material for material in validated}
        self._source_material_names = tuple(material.source_name for material in validated)
        return validated


    def build_ai_request(
        self, source_materials: tuple[AITextMaterial, ...]
    ) -> AITextRequest:
        validated_materials = self._bind_source_materials(source_materials)
        prompt_path = Path(__file__).with_name("prompt.txt")
        prompt = prompt_path.read_text(encoding="utf-8").rstrip()
        material_sections = ["SOURCE MATERIALS BEGIN"]
        for index, material in enumerate(validated_materials, start=1):
            source_name = json.dumps(material.source_name, ensure_ascii=False)
            material_sections.extend(
                (
                    f"FILE BEGIN {index} {source_name}",
                    material.content,
                    f"FILE END {index} {source_name}",
                )
            )
        material_sections.append("SOURCE MATERIALS END")
        return AITextRequest(f"{prompt}\n\n" + "\n".join(material_sections),
                             images=tuple(image for material in validated_materials for image in material.images))


    def parse_ai_response(self, response):
        from .local_review import decode
        try:
            value = decode(response)
        except (ValueError, TypeError, RecursionError) as exc:
            raise InvoicePLValidationError("No usable JSON response", code="NO_USABLE_RESULT") from exc
        if not isinstance(value.get("invoice"), dict) or not isinstance(value.get("packing_list"), dict):
            raise InvoicePLValidationError("No usable paired response", code="NO_USABLE_RESULT")
        return value


    def prepare_document_data(self, structured_result, document_date, *, source_materials=None):
        from .semantic_data import prepare
        if type(document_date) is not date:
            raise TypeError("document_date must be a date")
        if source_materials is not None:
            self._bind_source_materials(source_materials, enforce_request_image_limits=False)
        if self._source_material_names is None:
            raise InvoicePLValidationError("source material context is required")
        return prepare(self, structured_result, document_date)


    def run_feedback(self):
        from .feedback import feedback
        return feedback(self)


    def create_candidate_documents(
        self,
        structured_result: dict[str, object],
        candidate_directory: Path,
        document_date: date,
    ) -> tuple[CandidateDocument, ...]:
        document_data = self.prepare_document_data(structured_result, document_date)
        invoice = _plain_dict(document_data["invoice"], "$.invoice")
        packing_list = _plain_dict(document_data["packing_list"], "$.packing_list")
        # Keep the original displayed identity; use a neutral portable filename if needed.
        invoice_no = invoice.get("invoice_no")
        invoice_no = invoice_no.strip() if isinstance(invoice_no, str) else invoice_no
        def usable(name):
            return (isinstance(name, str) and bool(name) and name.strip() == name
                    and not any(c in '<>:"/\\|?*' or ord(c) < 32 or ord(c) == 127 for c in name) and len(name) <= 100)
        if not usable(invoice_no):
            # 文件名：有发票号用发票号；否则用第一份 PI 号（多份加“等N份”）；都没有才用 OUTPUT。
            # 这只是文件名，不把 PI 号填进发票号栏。
            numbers = [n.strip() for n in invoice.get("pi_numbers") or [] if isinstance(n, str) and n.strip()]
            count = len(getattr(self, "_shipping_source_names", None) or ()) or len(numbers)
            label = numbers[0] + (f"等{count}份" if count > 1 else "") if numbers else None
            invoice_no = label if usable(label) else "OUTPUT"
        invoice_filename = f"{invoice_no} INVOICE.xlsx"
        packing_list_filename = f"{invoice_no} PACKING LIST.xlsx"
        invoice_path, packing_list_path = _candidate_output_paths(candidate_directory, invoice_no)
        from . import customer_workbooks, workbook_bundle
        layout = document_data.get("layout", "standard")
        self._render_images = bind_product_images(document_data, getattr(self, "_source_workbooks", {})) if layout == "E901" else {}
        if layout == "E901":
            for index, line in enumerate(invoice["lines"]):
                if line["line_id"] not in self._render_images:
                    self._run_warnings.append({"path": f"/invoice/lines/{index}/image_ref", "source_name": line.get("_source_name"),
                        "source_row_ref": line.get("source_ref"), "status": "missing", "value_missing": True,
                        "level": "general", "reason": "未取得能确认对应此产品的原件图片。",
                        "effect": "本行图片留空，其余已知内容继续输出。", "suggestion": "请按原 PI 核对该行是否需要图片。"})
        if layout == "E901":
            combined_path = invoice_path.with_name(invoice_no + " INVOICE & PACKING LIST.xlsx")
            customer_workbooks.e901(document_data, document_date, self._render_images).save(combined_path)
            documents = (CandidateDocument(role="invoice-packing-list", filename=combined_path.name, path=combined_path),)
        else:
            if layout == "B901":
                customer_workbooks.b901_invoice(invoice, document_date).save(invoice_path)
                customer_workbooks.b901_packing(packing_list, document_date).save(packing_list_path)
            else:
                write_invoice_workbook(invoice, invoice_path, document_date)
                write_packing_list_workbook(packing_list, packing_list_path, document_date)
            documents = (
            CandidateDocument(
                role="invoice", filename=invoice_filename, path=invoice_path
            ),
            CandidateDocument(
                role="packing-list",
                filename=packing_list_filename,
                path=packing_list_path,
            ),
            )
            if getattr(self, "_output_options", {}).get("workbook_mode", "separate") == "combined":
                combined_path = invoice_path.with_name(invoice_no + " INVOICE + PACKING LIST.xlsx")
                workbook_bundle.combine((invoice_path, packing_list_path), combined_path)
                invoice_path.unlink(); packing_list_path.unlink()
                documents = (CandidateDocument(role="invoice-packing-list", filename=combined_path.name, path=combined_path),)
        return documents


def bind_product_images(data, workbooks):
    """Only reuse an image anchored unambiguously to its original PI detail row."""
    from io import BytesIO
    from openpyxl import load_workbook
    from .semantic_data import identity
    pictures = {}
    for source, raw in workbooks.items():
        book = load_workbook(BytesIO(raw), data_only=False, keep_links=False)
        try:
            for sheet in book:
                for index, image in enumerate(sheet._images, 1):
                    anchor = getattr(image, "anchor", None)
                    begin = getattr(anchor, "_from", None)
                    if begin is None: continue
                    # Drawing extents may overlap the next product by pixels;
                    # ownership follows its anchor cell or explicit merged area.
                    first = last = begin.row + 1
                    # A merged picture cell explicitly belongs to every covered
                    # product row, even when the drawing has a OneCellAnchor.
                    for area in sheet.merged_cells.ranges:
                        if area.min_row <= first <= area.max_row and area.min_col <= begin.col + 1 <= area.max_col:
                            first, last = area.min_row, max(last, area.max_row)
                    pictures[(source, sheet.title, index)] = (first, last, image._data(), (begin.row, begin.col, begin.colOff, begin.rowOff))
        finally: book.close()
    result = {}
    for line in data["invoice"]["lines"]:
        ref = identity(line.get("source_ref"))
        if ref is None: continue
        explicit = line.get("image_ref") or {}
        matches = [value for key, value in pictures.items()
                   if key[:2] == (ref.source_name, ref.worksheet_name)
                   and (value[0] <= ref.physical_row <= value[1] or explicit.get("index") == key[2])
                   and (not explicit.get("index") or key[2] == explicit["index"])]
        matches = list(dict.fromkeys(value[2] for value in sorted(matches, key=lambda v: v[3])))
        # Several different images in one product cell are a product gallery.
        if matches: result[line["line_id"]] = matches[0] if len(matches) == 1 else tuple(matches)
    return result
