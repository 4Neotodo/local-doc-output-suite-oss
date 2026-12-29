"""Seven-format content-signature ingress and minimal read-only views."""

from __future__ import annotations

import hashlib
import io
import os
import shutil
import stat
import subprocess
from dataclasses import dataclass
from pathlib import Path
from local_doc_output.workbook_materialization import NonCriticalTemporaryDirectory as TemporaryDirectory
from typing import Callable, Protocol
from zipfile import BadZipFile, ZipFile

from local_doc_output.source_materials import (
    serialize_workbook_to_text_material,
    recover_workbook_formula_results,
    WorkbookFormulaResults,
    WorkbookSerializationError,
    serialize_legacy_workbook_to_text_material,
    read_legacy_numeric_source,
    workbook_worksheet_names,
    AIImageMaterial,
    validate_ai_images,
    MAX_AI_IMAGES,
    validate_source_name,
)
from local_doc_output.workbook_materialization import (
    LegacyWorkbookConverter,
    XlsxFormulaRecalculator,
    LibreOfficeWorkbookConverter,
    WorkbookMaterializationError,
    discover_libreoffice_executable,
)

from .errors import MaterialFileError, MaterialIngressError, WorkspaceContractError, operational_diagnostic, request_diagnostic_context
from .manifest import MAX_MATERIAL_BYTES, MaterialDeclaration
from .workspaces import WorkspaceLayout, ensure_contained, validate_workspace


XLSX_MEDIA_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
XLS_MEDIA_TYPE = "application/vnd.ms-excel"
PNG_MEDIA_TYPE = "image/png"
JPEG_MEDIA_TYPE = "image/jpeg"
PDF_MEDIA_TYPE = "application/pdf"
DOCX_MEDIA_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
DOC_MEDIA_TYPE = "application/msword"
OLE_SIGNATURE = bytes.fromhex("D0CF11E0A1B11AE1")
PNG_SIGNATURE = b"\x89PNG\r\n\x1a\n"

_SUFFIX_MEDIA_TYPES = {
    ".eml": "message/rfc822",
    ".xlsx": XLSX_MEDIA_TYPE,
    ".xls": XLS_MEDIA_TYPE,
    ".png": PNG_MEDIA_TYPE,
    ".jpg": JPEG_MEDIA_TYPE,
    ".jpeg": JPEG_MEDIA_TYPE,
    ".pdf": PDF_MEDIA_TYPE,
    ".docx": DOCX_MEDIA_TYPE,
    ".doc": DOC_MEDIA_TYPE,
}


class LegacyDocumentConverter(Protocol):
    def convert(self, source_path: Path, destination_directory: Path) -> Path:
        """Convert one validated legacy DOC to an isolated DOCX file."""


class PdfPageRenderer(Protocol):
    def render_page(self, pdf_path: Path, page_index: int) -> tuple[bytes, str]:
        """Return deterministic image bytes and image/png or image/jpeg."""


@dataclass(frozen=True, slots=True)
class WorksheetVisual:
    worksheet_name: str
    page_number: int
    data: bytes
    media_type: str


class WorkbookPageRenderer(Protocol):
    def render_workbook(self, workbook_path: Path, worksheet_names: tuple[str, ...]) -> tuple[WorksheetVisual, ...]:
        """Render original worksheet order with an explicit page-to-sheet map."""


@dataclass(frozen=True, slots=True)
class ContentPart:
    index: int
    kind: str
    media_type: str
    text: str | None = None
    binary: bytes | None = None
    binary_sha256: str | None = None
    worksheet_name: str | None = None
    page_number: int | None = None

    def __post_init__(self) -> None:
        if self.binary is None:
            if self.binary_sha256 is not None:
                raise ValueError("binary_sha256 requires binary content")
            return
        if type(self.binary) is not bytes or not self.binary:
            raise ValueError("binary content must be non-empty bytes")
        if self.text is not None:
            raise ValueError("a content part cannot contain both text and binary")
        if self.binary_sha256 != _sha256_bytes(self.binary):
            raise ValueError("binary_sha256 must identify the exact binary content")


@dataclass(frozen=True, slots=True)
class MaterialContentView:
    media_type: str
    parts: tuple[ContentPart, ...]
    # Opt-in review consumers can edit the same controlled XLS conversion;
    # the original snapshot and its BIFF numerical evidence remain authoritative.
    editable_workbook: bytes | None = None
    error_code: str | None = None
    formula_results: WorkbookFormulaResults | None = None
    operation_diagnostic: dict[str, object] | None = None


# Additive package capabilities. Existing packages keep their exact ingress path.
CONTENT_POLICY_CAPABILITIES = {
    "materials.xlsx-formula-results": "recover_formula_results",
    "materials.pdf-text-with-images": "pdf_text_with_images",
    "materials.editable-workbook": "retain_editable_workbook",
    "workbook.visuals.on-demand": "defer_workbook_visuals",
    "materials.isolated-content-errors": "isolate_content_errors",
}


@dataclass(frozen=True, slots=True)
class MaterialSnapshot:
    material_id: str
    role: str
    source_name: str
    media_type: str
    size_bytes: int
    sha256: str
    snapshot_path: Path
    content_view: MaterialContentView


def _fail(code: str, message: str, cause: Exception | None = None, *, reason: str | None = None) -> None:
    error = MaterialIngressError(code, message)
    if cause is None:
        if reason is not None:
            error.validation_diagnostic = {"kind": "material", "reason": reason}
        raise error
    raise error from cause


def _sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def _ole_stream_names(data: bytes) -> frozenset[str]:
    try:
        import olefile
    except ImportError as exc:
        _fail(
            "MATERIAL_ADAPTER_UNAVAILABLE",
            "OLE stream inspection requires the application-supplied olefile dependency",
            exc,
        )
    try:
        with olefile.OleFileIO(io.BytesIO(data)) as container:
            return frozenset("/".join(parts) for parts in container.listdir())
    except Exception as exc:
        _fail("UNREADABLE_MATERIAL", "OLE container cannot be parsed", exc)


def _verify_image(data: bytes, expected_format: str) -> None:
    try:
        from PIL import Image
    except ImportError as exc:
        _fail(
            "MATERIAL_ADAPTER_UNAVAILABLE",
            "image validation requires the application-supplied Pillow dependency",
            exc,
        )
    try:
        with Image.open(io.BytesIO(data)) as image:
            if image.format != expected_format:
                _fail(
                    "MATERIAL_MIME_MISMATCH",
                    f"image decoder reported {image.format!r}, expected {expected_format}",
                )
            image.verify()
    except MaterialIngressError:
        raise
    except Exception as exc:
        _fail("UNREADABLE_MATERIAL", "image structure is invalid", exc)


def pdf_needs_password(reader) -> bool:
    """只带权限限制、空密码能打开的 PDF 照常读取；真要密码的才算打不开。"""
    return bool(reader.is_encrypted and not reader.decrypt(""))


def _verify_pdf(data: bytes) -> None:
    try:
        from pypdf import PdfReader
    except ImportError as exc:
        _fail(
            "MATERIAL_ADAPTER_UNAVAILABLE",
            "PDF validation requires the application-supplied pypdf dependency",
            exc,
        )
    try:
        reader = PdfReader(io.BytesIO(data), strict=True)
        if pdf_needs_password(reader):
            _fail("UNREADABLE_MATERIAL", "encrypted PDF is not accepted", reason="encrypted_pdf")
        if len(reader.pages) == 0:
            _fail("UNREADABLE_MATERIAL", "PDF contains no pages", reason="pdf_no_pages")
    except MaterialIngressError:
        raise
    except Exception as exc:
        _fail("UNREADABLE_MATERIAL", "PDF structure is invalid", exc)


def detect_material_media_type(data: bytes) -> str:
    """Return a trusted allowlisted media type from bytes only."""

    if not isinstance(data, bytes):
        raise TypeError("data must be bytes")
    if data.startswith(PNG_SIGNATURE):
        _verify_image(data, "PNG")
        return PNG_MEDIA_TYPE
    if data.startswith(b"\xff\xd8"):
        if not data.endswith(b"\xff\xd9"):
            _fail("UNREADABLE_MATERIAL", "JPEG does not end with EOI", reason="jpeg_missing_eoi")
        _verify_image(data, "JPEG")
        return JPEG_MEDIA_TYPE
    if data.startswith(b"%PDF-"):
        _verify_pdf(data)
        return PDF_MEDIA_TYPE
    if data.startswith(b"PK\x03\x04"):
        try:
            with ZipFile(io.BytesIO(data)) as archive:
                names = set(archive.namelist())
                if "[Content_Types].xml" not in names:
                    _fail("UNREADABLE_MATERIAL", "OOXML content types are missing", reason="content_types_missing")
                if "xl/workbook.xml" in names and "word/document.xml" not in names:
                    return XLSX_MEDIA_TYPE
                if "word/document.xml" in names and "xl/workbook.xml" not in names:
                    return DOCX_MEDIA_TYPE
        except MaterialIngressError:
            raise
        except (BadZipFile, OSError, RuntimeError) as exc:
            _fail("UNREADABLE_MATERIAL", "OOXML container is invalid", exc)
        _fail("MATERIAL_TYPE_UNSUPPORTED", "ZIP is not an accepted XLSX or DOCX container")
    if data.startswith(OLE_SIGNATURE):
        streams = {name.casefold() for name in _ole_stream_names(data)}
        if "encryptedpackage" in streams:
            _fail("UNREADABLE_MATERIAL", "encrypted OLE material is not accepted", reason="encrypted_ole")
        is_workbook = any(name in {"workbook", "book"} for name in streams)
        is_word = "worddocument" in streams and bool(
            {"0table", "1table"}.intersection(streams)
        )
        if is_workbook and not is_word:
            return XLS_MEDIA_TYPE
        if is_word and not is_workbook:
            return DOC_MEDIA_TYPE
        _fail("UNREADABLE_MATERIAL", "OLE streams do not identify XLS or DOC uniquely", reason="ole_type_ambiguous")
    from .email_materials import is_email, EMAIL_MEDIA_TYPE
    if is_email(data):
        return EMAIL_MEDIA_TYPE
    _fail("MATERIAL_TYPE_UNSUPPORTED", "content signature is not allowlisted")


def _expected_media_type(source_path: Path) -> str:
    expected = _SUFFIX_MEDIA_TYPES.get(source_path.suffix.casefold())
    if expected is None:
        _fail(
            "MATERIAL_MIME_MISMATCH",
            f"display extension {source_path.suffix or '<none>'!r} is not allowlisted",
        )
    return expected


@dataclass(frozen=True, slots=True)
class LibreOfficeDocumentConverter:
    executable: Path
    timeout_seconds: int = 120

    def __post_init__(self) -> None:
        if not isinstance(self.executable, Path) or not self.executable.is_file():
            raise ValueError("executable must be an existing pathlib.Path")
        if type(self.timeout_seconds) is not int or self.timeout_seconds <= 0:
            raise ValueError("timeout_seconds must be a positive integer")

    @classmethod
    def discover(cls) -> "LibreOfficeDocumentConverter":
        return cls(discover_libreoffice_executable())

    def convert(self, source_path: Path, destination_directory: Path) -> Path:
        if (
            source_path.suffix.casefold() != ".doc"
            or source_path.is_symlink()
            or not source_path.is_file()
        ):
            raise ValueError("source_path must be an existing non-link .doc")
        if (
            destination_directory.is_symlink()
            or not destination_directory.is_dir()
            or any(destination_directory.iterdir())
        ):
            raise ValueError("destination_directory must be empty and real")
        expected = destination_directory / f"{source_path.stem}.docx"
        with TemporaryDirectory(prefix="ldos-lo-writer-profile-") as profile_root:
            command = (
                str(self.executable.resolve()),
                f"-env:UserInstallation={Path(profile_root).resolve().as_uri()}",
                "--headless",
                "--nologo",
                "--nodefault",
                "--nofirststartwizard",
                "--norestore",
                "--convert-to",
                "docx:Office Open XML Text",
                "--outdir",
                str(destination_directory.resolve()),
                str(source_path.resolve()),
            )
            try:
                completed = subprocess.run(
                    command,
                    check=False,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.PIPE,
                    timeout=self.timeout_seconds,
                )
            except (OSError, subprocess.TimeoutExpired) as exc:
                raise ValueError("LibreOffice DOC conversion could not complete") from exc
            if completed.returncode != 0:
                error = ValueError(f"LibreOffice DOC conversion failed with exit code {completed.returncode}")
                error.returncode = completed.returncode
                raise error
        if expected.is_symlink() or not expected.is_file() or expected.stat().st_size == 0:
            raise ValueError("LibreOffice did not produce the expected DOCX")
        return expected.resolve()


def _text_part(index: int, kind: str, media_type: str, text: str) -> ContentPart:
    normalized = text.strip()
    if not normalized:
        _fail("UNREADABLE_MATERIAL", f"{kind} content is empty", reason="empty_text_content")
    return ContentPart(index=index, kind=kind, media_type=media_type, text=normalized)


def _docx_parts(path: Path, *, derived: bool = False) -> tuple[ContentPart, ...]:
    try:
        from docx import Document
    except ImportError as exc:
        _fail(
            "MATERIAL_ADAPTER_UNAVAILABLE",
            "Word validation requires the application-supplied python-docx dependency",
            exc,
        )
    try:
        document = Document(path)
        parts: list[ContentPart] = []

        def inline_events(element) -> list[tuple[str, object]]:
            events: list[tuple[str, object]] = []

            def visit(node) -> None:
                tag = node.tag.rsplit("}", 1)[-1]
                if tag == "t":
                    if node.text:
                        events.append(("text", node.text))
                    return
                if tag == "tab":
                    events.append(("text", "\t"))
                    return
                if tag in {"br", "cr"}:
                    events.append(("text", "\n"))
                    return
                relationship_id = next(
                    (
                        value
                        for attribute, value in node.attrib.items()
                        if attribute.rsplit("}", 1)[-1] == "embed"
                    ),
                    None,
                )
                if relationship_id is not None:
                    relationship = document.part.rels.get(relationship_id)
                    if relationship is not None and relationship.reltype.endswith("/image"):
                        events.append(("image", relationship))
                        return
                for child_node in node.iterchildren():
                    visit(child_node)

            visit(element)
            return events

        def table_events(element) -> list[tuple[str, object]]:
            events: list[tuple[str, object]] = []
            rows = [
                child
                for child in element.iterchildren()
                if child.tag.rsplit("}", 1)[-1] == "tr"
            ]
            for row_index, row in enumerate(rows):
                if row_index:
                    events.append(("text", "\n"))
                cells = [
                    child
                    for child in row.iterchildren()
                    if child.tag.rsplit("}", 1)[-1] == "tc"
                ]
                for cell_index, cell in enumerate(cells):
                    if cell_index:
                        events.append(("text", "\t"))
                    events.extend(inline_events(cell))
            return events

        def append_events(
            events: list[tuple[str, object]],
            text_kind: str,
            text_media_type: str,
        ) -> None:
            text_values: list[str] = []

            def flush_text() -> None:
                text = "".join(text_values).strip()
                text_values.clear()
                if text:
                    parts.append(
                        ContentPart(
                            len(parts),
                            text_kind,
                            text_media_type,
                            text=text,
                        )
                    )

            for event_kind, value in events:
                if event_kind == "text":
                    text_values.append(str(value))
                    continue
                flush_text()
                relationship = value
                blob = relationship.target_part.blob
                parts.append(
                    ContentPart(
                        len(parts),
                        "image",
                        relationship.target_part.content_type,
                        binary=blob,
                        binary_sha256=_sha256_bytes(blob),
                    )
                )
            flush_text()

        for child in document.element.body.iterchildren():
            tag = child.tag.rsplit("}", 1)[-1]
            if tag == "p":
                append_events(inline_events(child), "text", "text/plain")
            elif tag == "tbl":
                append_events(
                    table_events(child),
                    "table",
                    "text/tab-separated-values",
                )
    except MaterialIngressError:
        raise
    except (BadZipFile, KeyError, SyntaxError) as exc:
        if not derived:
            raise MaterialFileError('invalid_document') from exc
        _fail("UNREADABLE_MATERIAL", "Word document cannot be parsed", exc)
    except Exception as exc:
        _fail("UNREADABLE_MATERIAL", "Word document cannot be parsed", exc)
    if not parts:
        _fail("UNREADABLE_MATERIAL", "Word document has no readable content", reason="word_no_content")
    return tuple(parts)


def _prepare_pdf_text_resources(resources, seen: set[int]) -> None:
    """仅修正当前 reader 内的水平 Unicode 字体解码，不改原件或共享 CMap。"""
    from pypdf.generic import DictionaryObject, NameObject

    if resources is None:
        return
    resources = resources.get_object()
    if not isinstance(resources, DictionaryObject) or id(resources) in seen:
        return
    seen.add(id(resources))
    fonts = resources.get("/Font", DictionaryObject()).get_object()
    if isinstance(fonts, DictionaryObject):
        for reference in fonts.values():
            font = reference.get_object()
            if (font.get("/Subtype") == "/Type0"
                    and font.get("/Encoding") == "/UniGB-UTF16-H"
                    and "/ToUnicode" not in font):
                # UniGB-UTF16-H 的字符码就是 UTF-16BE；pypdf 6.16.2 误用
                # gb18030。仅为文字抽取复用其 Identity-H 解码路径；不保存
                # 该内存对象，原 PDF 的字体、页图和显式 ToUnicode 均不改。
                font[NameObject("/Encoding")] = NameObject("/Identity-H")
    forms = resources.get("/XObject", DictionaryObject()).get_object()
    if isinstance(forms, DictionaryObject):
        for reference in forms.values():
            form = reference.get_object()
            if form.get("/Subtype") == "/Form":
                _prepare_pdf_text_resources(form.get("/Resources"), seen)


def _pdf_parts(
    path: Path,
    renderer: PdfPageRenderer | None,
    *, text_with_images: bool = False,
) -> tuple[ContentPart, ...]:
    try:
        from pypdf import PdfReader
    except ImportError as exc:
        _fail(
            "MATERIAL_ADAPTER_UNAVAILABLE",
            "PDF content view requires the application-supplied pypdf dependency",
            exc,
        )
    try:
        reader = PdfReader(path, strict=True)
        if pdf_needs_password(reader):
            _fail("UNREADABLE_MATERIAL", "encrypted PDF is not accepted", reason="encrypted_pdf")
        parts: list[ContentPart] = []
        text_resources_seen: set[int] = set()
        for page_index, page in enumerate(reader.pages):
            _prepare_pdf_text_resources(page.get("/Resources"), text_resources_seen)
            text = (page.extract_text() or "").strip()
            if text:
                parts.append(
                    ContentPart(
                        len(parts),
                        "page_text",
                        "text/plain",
                        text=text,
                        page_number=page_index + 1,
                    )
                )
                if not text_with_images:
                    continue
            if renderer is None:
                _fail(
                    "UNREADABLE_MATERIAL",
                    f"PDF page {page_index + 1} has no text and no controlled renderer",
                    reason="pdf_no_text_or_renderer",
                )
            image_bytes, media_type = renderer.render_page(path, page_index)
            if media_type not in {PNG_MEDIA_TYPE, JPEG_MEDIA_TYPE} or not image_bytes:
                _fail("UNREADABLE_MATERIAL", "PDF renderer returned an invalid image part", reason="pdf_invalid_image")
            detected = detect_material_media_type(image_bytes)
            if detected != media_type:
                _fail("UNREADABLE_MATERIAL", "PDF rendered image MIME is inconsistent", reason="pdf_image_mime_mismatch")
            parts.append(
                ContentPart(
                    len(parts),
                    "page_image",
                    media_type,
                    binary=image_bytes,
                    binary_sha256=_sha256_bytes(image_bytes),
                    page_number=page_index + 1,
                )
            )
    except MaterialIngressError:
        raise
    except Exception as exc:
        _fail("UNREADABLE_MATERIAL", "PDF content view cannot be formed", exc)
    if not parts:
        _fail("UNREADABLE_MATERIAL", "PDF has no readable pages", reason="pdf_no_readable_pages")
    return tuple(parts)


def _build_content_view(
    snapshot_path: Path,
    media_type: str,
    *,
    source_name: str | None = None,
    legacy_workbook_converter: LegacyWorkbookConverter | None = None,
    xlsx_formula_recalculator: XlsxFormulaRecalculator | None = None,
    recover_formula_results: bool = False,
    legacy_document_converter: LegacyDocumentConverter | None = None,
    pdf_page_renderer: PdfPageRenderer | None = None,
    workbook_visuals: bool = False,
    workbook_page_renderer: WorkbookPageRenderer | None = None,
    pdf_text_with_images: bool = False,
    retain_editable_workbook: bool = False,
    defer_workbook_visuals: bool = False,
) -> MaterialContentView:
    """Form the minimum business-neutral view for one trusted snapshot."""
    if type(recover_formula_results) is not bool:
        raise TypeError("recover_formula_results must be an explicit boolean")
    if media_type == "message/rfc822":
        from .email_materials import email_content_view
        return email_content_view(snapshot_path, options=dict(
            legacy_workbook_converter=legacy_workbook_converter,
            xlsx_formula_recalculator=xlsx_formula_recalculator,
            recover_formula_results=recover_formula_results,
            legacy_document_converter=legacy_document_converter,
            pdf_page_renderer=pdf_page_renderer, workbook_visuals=workbook_visuals,
            workbook_page_renderer=workbook_page_renderer,
            pdf_text_with_images=pdf_text_with_images, retain_editable_workbook=retain_editable_workbook,
            defer_workbook_visuals=defer_workbook_visuals))

    if defer_workbook_visuals:
        workbook_visuals = False
        retain_editable_workbook = True

    if media_type in {PNG_MEDIA_TYPE, JPEG_MEDIA_TYPE}:
        data = snapshot_path.read_bytes()
        return MaterialContentView(
            media_type,
            (
                ContentPart(
                    0,
                    "image",
                    media_type,
                    binary=data,
                    binary_sha256=_sha256_bytes(data),
                ),
            ),
        )
    if media_type == PDF_MEDIA_TYPE:
        return MaterialContentView(
            media_type,
            _pdf_parts(snapshot_path, pdf_page_renderer, text_with_images=pdf_text_with_images),
        )
    if media_type == DOCX_MEDIA_TYPE:
        return MaterialContentView(media_type, _docx_parts(snapshot_path))
    if media_type == DOC_MEDIA_TYPE:
        converter = legacy_document_converter
        if converter is None:
            try:
                converter = LibreOfficeDocumentConverter.discover()
            except Exception as exc:
                _fail(
                    "MATERIAL_ADAPTER_UNAVAILABLE",
                    "DOC requires a controlled LibreOffice converter",
                    exc,
                )
        with TemporaryDirectory(prefix="ldos-doc-view-") as temporary:
            directory = Path(temporary)
            try:
                converted = converter.convert(snapshot_path, directory)
            except Exception as exc:
                _fail("UNREADABLE_MATERIAL", "DOC conversion failed", exc)
            if (
                not isinstance(converted, Path)
                or converted.is_symlink()
                or not converted.is_file()
                or converted.resolve().parent != directory.resolve()
                or converted.suffix.casefold() != ".docx"
            ):
                _fail("UNREADABLE_MATERIAL", "DOC converter returned an invalid DOCX", reason="doc_invalid_conversion")
            return MaterialContentView(media_type, _docx_parts(converted, derived=True))
    if media_type in {XLSX_MEDIA_TYPE, XLS_MEDIA_TYPE}:
        if type(workbook_visuals) is not bool:
            _fail("UNREADABLE_MATERIAL", "workbook_visuals must be an explicit boolean", reason="invalid_visuals_option")
        effective_source_name = validate_source_name(snapshot_path.name if source_name is None else source_name)

        def content_parts(material, *, converted=None, conversion_executable=None):
            parts = [_text_part(0, "workbook", "text/plain", material.content)]
            if not workbook_visuals:
                return tuple(parts)
            # The desktop's automatic renderer can skip plain tables. Existing
            # explicit renderers retain full-sheet coverage and validation.
            needs_visuals = getattr(workbook_page_renderer, "needs_visuals", None)
            if needs_visuals is not None and not needs_visuals(snapshot_path):
                return tuple(parts)
            names = workbook_worksheet_names(material)
            if len(names) > MAX_AI_IMAGES:
                raise MaterialFileError("worksheet_page_limit")
            if workbook_page_renderer is None:
                _fail("MATERIAL_ADAPTER_UNAVAILABLE", "selected worksheet visuals require a bounded controlled renderer")
            digest = _sha256_bytes(snapshot_path.read_bytes())
            try:
                with request_diagnostic_context(source_names=[effective_source_name]):
                    reuse = getattr(workbook_page_renderer, "render_converted_workbook", None)
                    if converted is not None and callable(reuse):
                        visuals = reuse(snapshot_path, converted, names,
                                        conversion_executable=conversion_executable)
                    else:
                        visuals = workbook_page_renderer.render_workbook(snapshot_path, names)
                if type(visuals) is not tuple or not visuals or len(visuals) > MAX_AI_IMAGES:
                    raise ValueError("invalid worksheet visual collection")
                images = []
                coverage: dict[str, list[int]] = {name: [] for name in names}
                for visual in visuals:
                    if type(visual) is not WorksheetVisual or visual.worksheet_name not in coverage:
                        raise ValueError("unbound worksheet visual")
                    image = AIImageMaterial(effective_source_name, digest, visual.media_type,
                                            visual.data, visual.worksheet_name, visual.page_number)
                    if detect_material_media_type(image.data) != image.media_type:
                        raise ValueError("worksheet image media mismatch")
                    coverage[image.worksheet_name].append(image.page_number)
                    images.append(image)
                validate_ai_images(tuple(images))
                if any(pages != list(range(1, len(pages) + 1)) or not pages for pages in coverage.values()):
                    raise ValueError("worksheet visual coverage is incomplete or out of order")
                if [image.worksheet_name for image in images] != [name for name in names for _ in coverage[name]]:
                    raise ValueError("worksheet visual source order changed")
                for image in images:
                    parts.append(ContentPart(len(parts), "worksheet_image", image.media_type,
                                             binary=image.data, binary_sha256=image.sha256,
                                             worksheet_name=image.worksheet_name, page_number=image.page_number))
            except MaterialFileError:
                raise
            except Exception as exc:
                from local_doc_output.ai_structuring import SafeFailureDiagnostic
                failure = MaterialIngressError("UNREADABLE_MATERIAL", "controlled worksheet visual evidence is invalid")
                failure.safe_diagnostic = SafeFailureDiagnostic("VISUAL_SOURCE_INVALID", "$.images")
                failure.operation_diagnostic = {"source_names": [effective_source_name]}
                raise failure from exc
            return tuple(parts)

        if media_type == XLS_MEDIA_TYPE:
            try:
                read_legacy_numeric_source(snapshot_path)
            except WorkbookSerializationError as exc:
                if exc.__cause__ is None or isinstance(exc.__cause__, (ValueError, IndexError)):
                    raise MaterialFileError("invalid_document") from exc
                _fail("UNREADABLE_MATERIAL", "original XLS evidence is not an admissible conversion source", exc)
            except Exception as exc:
                _fail("UNREADABLE_MATERIAL", "original XLS evidence is not an admissible conversion source", exc)
            converter = legacy_workbook_converter
            if converter is None:
                try:
                    converter = LibreOfficeWorkbookConverter.discover()
                except WorkbookMaterializationError as exc:
                    _fail("MATERIAL_ADAPTER_UNAVAILABLE", "XLS requires a controlled LibreOffice converter", exc)
            original_digest = _sha256_bytes(snapshot_path.read_bytes())
            with TemporaryDirectory(prefix="ldos-xls-view-") as temporary:
                directory = Path(temporary)
                try:
                    converted = (converter.copy_cached(snapshot_path, directory)
                                 if type(converter) is LibreOfficeWorkbookConverter else None)
                    if converted is None:
                        converted = converter.convert(snapshot_path, directory)
                    if (not isinstance(converted, Path) or converted.is_symlink() or not converted.is_file()
                            or converted.resolve().parent != directory.resolve() or converted.suffix.casefold() != ".xlsx"):
                        raise ValueError("XLS converter returned an invalid XLSX")
                    converted_digest = _sha256_bytes(converted.read_bytes())

                    def unchanged():
                        if (snapshot_path.is_symlink() or converted.is_symlink()
                                or converted.resolve().parent != directory.resolve()
                                or _sha256_bytes(snapshot_path.read_bytes()) != original_digest
                                or _sha256_bytes(converted.read_bytes()) != converted_digest):
                            raise ValueError("XLS source or controlled derivative changed while reading")

                    material = serialize_legacy_workbook_to_text_material(snapshot_path, converted,
                                                                          source_name=effective_source_name)
                    unchanged()
                    # Only this concrete converter has the controlled Office layout
                    # contract. Custom converters keep the original renderer path.
                    reuse = type(converter) is LibreOfficeWorkbookConverter
                    parts = content_parts(material, converted=converted if reuse else None,
                                          conversion_executable=converter.executable if reuse else None)
                    unchanged()
                    return MaterialContentView(
                        media_type, parts,
                        editable_workbook=converted.read_bytes() if retain_editable_workbook else None,
                    )
                except MaterialIngressError:
                    raise
                except Exception as exc:
                    _fail("UNREADABLE_MATERIAL", "original XLS workbook view cannot be formed", exc)
        try:
            material = serialize_workbook_to_text_material(snapshot_path, source_name=effective_source_name,
                                                           preserve_empty_formula_strings=recover_formula_results)
            parts = content_parts(material)
            results = None
            if recover_formula_results:
                results = recover_workbook_formula_results(snapshot_path, material, xlsx_formula_recalculator)
                # Both model text and package readback use this same immutable
                # evidence. Original WORKBOOK_SOURCE records are never changed.
                if results.cells or results.unresolved:
                    parts += (_text_part(len(parts), "formula_results", "text/plain", results.text()),)
            return MaterialContentView(media_type, parts, formula_results=results)
        except MaterialIngressError:
            raise
        except WorkbookSerializationError as exc:
            from xml.etree.ElementTree import ParseError
            if isinstance(exc.__cause__, (BadZipFile, KeyError, ParseError, SyntaxError, ValueError)):
                raise MaterialFileError("invalid_document") from exc
            _fail("UNREADABLE_MATERIAL", "workbook view cannot be formed", exc)
        except Exception as exc:
            _fail("UNREADABLE_MATERIAL", "workbook view cannot be formed", exc)
    _fail("MATERIAL_TYPE_UNSUPPORTED", f"no content view for {media_type!r}")


def _isolated_failure(media_type: str, error: MaterialIngressError, substep: str) -> MaterialContentView:
    # 隔离后不会再经过整批失败处理；只留下现有白名单诊断，不保存异常原文。
    diagnostic = operational_diagnostic(error, stage="PREFLIGHT")
    diagnostic.setdefault("substep", substep)
    return MaterialContentView(media_type, (), error_code=error.code, operation_diagnostic=diagnostic)


def build_content_view(
    snapshot_path: Path, media_type: str, *, isolate_content_errors: bool = False,
    **options,
) -> MaterialContentView:
    """Isolate decoding failures only when the package explicitly requests it.

    No partially decoded values escape on failure. Identity/path/MIME checks in
    ingress and the run are unchanged, and old callers still receive exceptions.
    """
    if type(isolate_content_errors) is not bool:
        raise TypeError("isolate_content_errors must be an explicit boolean")
    try:
        return _build_content_view(snapshot_path, media_type, **options)
    except MaterialIngressError as error:
        if not isolate_content_errors:
            raise
        return _isolated_failure(media_type, error, "material_content")


def _ingress_media_type(data: bytes, expected: str, isolate: bool) -> tuple[str, MaterialContentView | None]:
    try:
        return detect_material_media_type(data), None
    except MaterialIngressError as error:
        # Keep a damaged but signature-bound original solely for the report.
        # Never allow a MIME mismatch, unsupported type, or arbitrary bytes to
        # become executable content under this opt-in exception.
        signatures = {PDF_MEDIA_TYPE: b"%PDF-", XLSX_MEDIA_TYPE: b"PK\x03\x04",
                      DOCX_MEDIA_TYPE: b"PK\x03\x04", XLS_MEDIA_TYPE: OLE_SIGNATURE,
                      DOC_MEDIA_TYPE: OLE_SIGNATURE, PNG_MEDIA_TYPE: PNG_SIGNATURE,
                      JPEG_MEDIA_TYPE: b"\xff\xd8"}
        if not (isolate and error.code == "UNREADABLE_MATERIAL"
                and data.startswith(signatures.get(expected, b"\x00unsupported"))):
            raise
        return expected, _isolated_failure(expected, error, "material_type")


def ingest_material(
    source_path: Path,
    declaration: MaterialDeclaration,
    workspace: WorkspaceLayout,
    *,
    source_name: str | None = None,
    after_source_read: Callable[[Path], None] | None = None,
    legacy_workbook_converter: LegacyWorkbookConverter | None = None,
    xlsx_formula_recalculator: XlsxFormulaRecalculator | None = None,
    recover_formula_results: bool = False,
    legacy_document_converter: LegacyDocumentConverter | None = None,
    pdf_page_renderer: PdfPageRenderer | None = None,
    workbook_visuals: bool = False,
    workbook_page_renderer: WorkbookPageRenderer | None = None,
    materialize_content: bool = True,
    isolate_content_errors: bool = False,
    pdf_text_with_images: bool = False,
    retain_editable_workbook: bool = False,
) -> MaterialSnapshot:
    """Create a verified snapshot; content can be deferred for package planning."""

    if type(materialize_content) is not bool:
        raise TypeError("materialize_content must be an explicit boolean")
    if not isinstance(source_path, Path):
        raise TypeError("source_path must be a pathlib.Path")
    if not isinstance(declaration, MaterialDeclaration):
        raise TypeError("declaration must be a MaterialDeclaration")
    if not isinstance(workspace, WorkspaceLayout):
        raise TypeError("workspace must be a WorkspaceLayout")
    try:
        effective_source_name = validate_source_name(
            source_path.name if source_name is None else source_name
        )
    except (TypeError, ValueError) as exc:
        _fail("INVALID_MATERIAL_SOURCE_NAME", "source_name is invalid", exc)
    validate_workspace(workspace)
    if source_path.is_symlink() or not source_path.is_file():
        _fail("INVALID_MATERIAL_SOURCE", "source must be an existing non-link file")
    try:
        declared_size = source_path.stat().st_size
        if declared_size > MAX_MATERIAL_BYTES:
            _fail(
                "MATERIAL_TOO_LARGE",
                f"material exceeds {MAX_MATERIAL_BYTES} bytes",
            )
        first_bytes = source_path.read_bytes()
    except OSError as exc:
        _fail("INVALID_MATERIAL_SOURCE", "source cannot be read", exc)
    if len(first_bytes) != declared_size:
        _fail(
            "MATERIAL_CHANGED_DURING_SNAPSHOT",
            "source size changed during the initial read",
        )
    expected_media_type = _expected_media_type(source_path)
    try:
        detected_media_type, parse_error = _ingress_media_type(first_bytes, expected_media_type, isolate_content_errors)
    except MaterialIngressError as exc:
        # Only the first, in-memory signature/container check diagnoses the input.
        # A bad second read below is a snapshot failure, not a skippable file.
        if exc.code not in {"UNREADABLE_MATERIAL", "MATERIAL_TYPE_UNSUPPORTED"}:
            raise
        error = MaterialFileError("invalid_document", code=exc.code)
        error.source_identity = (len(first_bytes), _sha256_bytes(first_bytes))
        raise error from exc
    if detected_media_type != expected_media_type:
        _fail(
            "MATERIAL_MIME_MISMATCH",
            f"extension expects {expected_media_type}, content is {detected_media_type}",
        )
    if detected_media_type not in declaration.media_types:
        _fail(
            "MATERIAL_ROLE_MEDIA_REJECTED",
            f"material {declaration.material_id!r} does not accept {detected_media_type}",
        )
    source_sha256 = _sha256_bytes(first_bytes)
    if after_source_read is not None:
        after_source_read(source_path)

    parent = (
        workspace.references
        if declaration.role == "reference"
        else workspace.inputs
    ) / declaration.material_id
    try:
        parent.mkdir(exist_ok=True)
        ensure_contained(workspace.root, parent, must_exist=True)
    except WorkspaceContractError as exc:
        _fail("SNAPSHOT_PATH_INVALID", exc.detail, exc)
    suffix = source_path.suffix.casefold()
    snapshot_path = parent / f"{source_sha256}{suffix}"
    temporary = parent / f".{source_sha256}.{os.getpid()}.tmp"
    if temporary.exists() or temporary.is_symlink():
        _fail("SNAPSHOT_TEMP_PATH_EXISTS", "snapshot temporary path already exists")
    newly_created = False
    try:
        if snapshot_path.exists():
            if snapshot_path.is_symlink() or snapshot_path.read_bytes() != first_bytes:
                _fail("SNAPSHOT_IDENTITY_CONFLICT", "existing snapshot bytes differ")
        else:
            digest = hashlib.sha256()
            size = 0
            with source_path.open("rb") as source, temporary.open("xb") as target:
                while chunk := source.read(1024 * 1024):
                    size += len(chunk)
                    if size > MAX_MATERIAL_BYTES:
                        _fail("MATERIAL_TOO_LARGE", "material grew beyond the size limit")
                    digest.update(chunk)
                    target.write(chunk)
                target.flush()
                os.fsync(target.fileno())
            second_bytes = temporary.read_bytes()
            second_media_type, _ = _ingress_media_type(second_bytes, expected_media_type, isolate_content_errors)
            if (
                size != len(first_bytes)
                or digest.hexdigest() != source_sha256
                or second_bytes != first_bytes
                or second_media_type != detected_media_type
            ):
                _fail(
                    "MATERIAL_CHANGED_DURING_SNAPSHOT",
                    "source and snapshot size, MIME, or SHA-256 differ",
                )
            os.replace(temporary, snapshot_path)
            newly_created = True
            if snapshot_path.read_bytes() != first_bytes:
                _fail("SNAPSHOT_VERIFICATION_FAILED", "snapshot reread differs")
            snapshot_path.chmod(stat.S_IREAD)
        view = build_content_view(
            snapshot_path,
            detected_media_type,
            source_name=effective_source_name,
            legacy_workbook_converter=legacy_workbook_converter,
            xlsx_formula_recalculator=xlsx_formula_recalculator,
            recover_formula_results=recover_formula_results,
            legacy_document_converter=legacy_document_converter,
            pdf_page_renderer=pdf_page_renderer,
            workbook_visuals=workbook_visuals,
            workbook_page_renderer=workbook_page_renderer,
            pdf_text_with_images=pdf_text_with_images,
            retain_editable_workbook=retain_editable_workbook,
            isolate_content_errors=isolate_content_errors,
        ) if materialize_content and parse_error is None else (parse_error or MaterialContentView(detected_media_type, ()))
        if (source_path.is_symlink() or not source_path.is_file()
                or _sha256_bytes(source_path.read_bytes()) != source_sha256):
            _fail("MATERIAL_CHANGED_DURING_SNAPSHOT", "source changed during content-view creation")
        if _sha256_bytes(snapshot_path.read_bytes()) != source_sha256:
            _fail("SNAPSHOT_VERIFICATION_FAILED", "snapshot changed during view creation")
        return MaterialSnapshot(
            material_id=declaration.material_id,
            role=declaration.role,
            source_name=effective_source_name,
            media_type=detected_media_type,
            size_bytes=len(first_bytes),
            sha256=source_sha256,
            snapshot_path=snapshot_path.resolve(),
            content_view=view,
        )
    except Exception:
        try:
            temporary.unlink(missing_ok=True)
            if newly_created:
                snapshot_path.chmod(stat.S_IWRITE | stat.S_IREAD)
                snapshot_path.unlink(missing_ok=True)
        except OSError:
            pass
        raise
