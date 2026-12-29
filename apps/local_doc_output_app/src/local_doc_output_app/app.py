from __future__ import annotations

import hashlib
import json
import math
import os
import shutil
import subprocess
from datetime import date
from pathlib import Path
from threading import Lock
from local_doc_output.workbook_materialization import NonCriticalTemporaryDirectory as TemporaryDirectory
from typing import Any

import streamlit as st

from local_doc_output.ai_structuring import (
    AI_TEXT_GENERATION_CAPABILITY,
    AITextRequest,
    AITextResponse,
    safe_failure_diagnostic,
)
from local_doc_output.phase_b.errors import PhaseBError
from local_doc_output.phase_b.manifest import MAX_MATERIAL_BYTES
from local_doc_output.phase_b.materials import PNG_MEDIA_TYPE, WorksheetVisual
from local_doc_output.phase_b.packages import PhaseBPackageManager
from local_doc_output.phase_b.runtime import (
    KernelServiceBundle,
    PhaseBKernel,
    RunAuthorization,
)
from local_doc_output.phase_b.ui_model import (
    PhaseBAppView,
    ServiceReadiness,
    build_app_view,
)
from local_doc_output.phase_b.workspaces import ensure_contained, ensure_regular_file
from local_doc_output.phase_b.errors import MaterialFileError
from local_doc_output_app.services import (
    IncomingBatch,
    guard_package_install,
    scan_incoming,
    snapshot_incoming,
    visible_formal_output_paths,
)


APP_HOME_ENV = "LDOS_PHASE_B_HOME"
FIXED_RESPONSE_ENV = "LDOS_PHASE_B_FIXED_RESPONSE_PATH"
DOCUMENT_DATE_ENV = "LDOS_PHASE_B_DOCUMENT_DATE"
SECTION_TITLES = {
    "materials": "材料",
    "run_controls": "执行",
    "candidate_deliverables": "本次结果",
    "formal_deliverables": "正式输出",
    "user_report": "用户报告",
    "machine_diagnostics": "处理记录",
    "state_history": "状态与历史",
    "backup_restore": "备份与恢复",
    "guide": "使用指南",
}
_ACTION_LABELS = {
    "run": "生成本次结果",
    "retry": "重新开始处理",
    "close_failed_run": "关闭本次失败记录",
}


def _friendly_run_state(value: Any) -> str:
    state = str(value).upper()
    if state == "PREPARING":
        return "正在检查"
    if state in {"EXECUTING", "VALIDATING", "COMMITTING", "RECOVERING"}:
        return "处理中"
    if state == "AWAITING_COMMIT":
        return "等待你确认"
    if state in {"FAILED", "RECOVERY_REQUIRED", "IDENTITY_UNCONFIRMED"}:
        return "需要处理"
    if state == "SUCCEEDED":
        return "已完成"
    return "准备文件"


class FixedResponseAITextService:
    """Explicit local fixture service; it incurs zero external Provider calls."""

    capabilities = frozenset({AI_TEXT_GENERATION_CAPABILITY})
    provider_call_cost = 0

    def __init__(self, content: str) -> None:
        if not content.strip():
            raise ValueError("fixed response content must not be empty")
        self.content = content
        self.calls = 0

    def generate_text(self, request: AITextRequest) -> AITextResponse:
        self.calls += 1
        return AITextResponse(self.content)


class PdftoppmPdfPageRenderer:
    """Minimal deterministic PDF-page adapter; no OCR or layout platform."""

    def __init__(self, executable: Path | None = None) -> None:
        self._configured_executable = executable

    def _executable(self) -> Path:
        candidate = self._configured_executable
        if candidate is None:
            discovered = shutil.which("pdftoppm")
            if discovered is None:
                raise ValueError("controlled pdftoppm renderer is unavailable")
            candidate = Path(discovered)
        if candidate.is_symlink() or not candidate.is_file():
            raise ValueError("controlled pdftoppm renderer is invalid")
        return candidate.resolve()

    def render_page(self, pdf_path: Path, page_index: int) -> tuple[bytes, str]:
        if type(page_index) is not int or page_index < 0:
            raise ValueError("PDF page index is invalid")
        from pypdf import PdfReader
        from local_doc_output.phase_b.materials import pdf_needs_password
        from local_doc_output.source_materials import MAX_AI_IMAGE_DIMENSION, MAX_AI_IMAGE_PIXELS
        if pdf_path.is_symlink() or not pdf_path.is_file():
            raise ValueError("PDF renderer requires a regular controlled source")
        reader = PdfReader(pdf_path, strict=True)
        if pdf_needs_password(reader) or page_index >= len(reader.pages):
            raise ValueError("PDF page is unavailable")
        box = reader.pages[page_index].mediabox
        width, height = float(box.width) * 2, float(box.height) * 2  # 144 dpi / 72 points
        if (not math.isfinite(width) or not math.isfinite(height) or min(width, height) <= 0
                or max(width, height) > MAX_AI_IMAGE_DIMENSION or width * height > MAX_AI_IMAGE_PIXELS):
            raise ValueError("PDF page exceeds controlled raster dimensions")
        with TemporaryDirectory(prefix="ldos-pdf-page-") as temporary:
            directory = Path(temporary)
            prefix = directory / "page"
            page_number = page_index + 1
            completed = subprocess.run(
                (
                    str(self._executable()),
                    "-f",
                    str(page_number),
                    "-l",
                    str(page_number),
                    "-singlefile",
                    "-r",
                    "144",
                    "-png",
                    str(pdf_path),
                    str(prefix),
                ),
                check=False,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                timeout=60,
            )
            output = prefix.with_suffix(".png")
            if completed.returncode != 0 or output.is_symlink() or not output.is_file():
                error = ValueError("controlled PDF page rendering failed")
                error.returncode = completed.returncode
                raise error
            data = output.read_bytes()
            from local_doc_output.source_materials import MAX_AI_IMAGE_BYTES
            if not data or len(data) > MAX_AI_IMAGE_BYTES:
                raise ValueError("controlled PDF page rendering produced empty or oversized bytes")
            return data, PNG_MEDIA_TYPE



_SHEET_RANGE_LOCK = Lock()
_SHEET_RANGE_CAPABILITIES: set[tuple] = set()


class WorksheetSelectionUnsupported(ValueError):
    code = "WORKSHEET_SELECTION_UNSUPPORTED"


def _worksheet_pdf_filter(sheet_index: int) -> str:
    # SheetRange is one-based original worksheet order, never PDF page order.
    # PageRange would override the selection; SinglePageSheets destroys pagination.
    return "pdf:calc_pdf_Export:" + json.dumps({
        "SheetRange": {"type": "string", "value": str(sheet_index + 1)},
        "SinglePageSheets": {"type": "boolean", "value": "false"},
    }, separators=(",", ":"))


def _sheet_range_tool_identity(executable: Path) -> tuple:
    # The Windows .com launcher can remain identical across Office upgrades.
    # Include its actual engine and version file when present, without modifying
    # discovery/bindings or keeping a second persistent dependency registry.
    paths = [executable]
    for name in ("soffice.bin", "version.ini"):
        sibling = executable.parent / name
        if sibling != executable and sibling.exists():
            paths.append(sibling)
    identity = ["sheet-range-v1"]
    for path in paths:
        if path.is_symlink() or not path.is_file():
            raise ValueError("worksheet renderer identity is not a regular file")
        before = path.stat()
        with path.open("rb") as stream:
            digest = hashlib.file_digest(stream, "sha256").hexdigest()
        after = path.stat()
        if (before.st_size, before.st_mtime_ns, before.st_ino) != (after.st_size, after.st_mtime_ns, after.st_ino):
            raise ValueError("worksheet renderer changed during identity check")
        identity.append((str(path.resolve()), after.st_size, after.st_mtime_ns, digest))
    return tuple(identity)


def _office_process(command, *, timeout, env, finished=None, linger=5, **_):
    """Wait for the owned launcher, not for inherited stdout pipe handles.

    finished: tells that the result is already written; the launcher then gets linger seconds to exit."""
    from tempfile import TemporaryFile
    from time import monotonic, sleep
    import signal
    with TemporaryFile() as stdout, TemporaryFile() as stderr:
        options = ({"creationflags": subprocess.CREATE_NO_WINDOW} if os.name == "nt"
                   else {"start_new_session": True})
        process = subprocess.Popen(command, stdout=stdout, stderr=stderr, env=env, **options)
        try:
            if finished is None:
                process.wait(timeout=timeout)
            else:
                end = monotonic() + timeout
                lingering = False
                while process.poll() is None:
                    if not lingering and finished():
                        lingering, end = True, min(end, monotonic() + linger)
                    if monotonic() >= end:
                        raise subprocess.TimeoutExpired(command, timeout)
                    sleep(.2)
        except subprocess.TimeoutExpired as error:
            cleanup = "failed"
            try:
                if os.name == "nt":
                    killer = Path(os.environ["SystemRoot"]) / "System32" / "taskkill.exe"
                    stopped = subprocess.run((str(killer), "/PID", str(process.pid), "/T", "/F"),
                                             stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                                             timeout=10, creationflags=subprocess.CREATE_NO_WINDOW)
                    cleanup = "tree_stopped" if stopped.returncode == 0 else "failed"
                else:
                    os.killpg(process.pid, signal.SIGKILL)
                    cleanup = "tree_stopped"
            except (OSError, subprocess.TimeoutExpired):
                pass
            finally:
                try:
                    if process.poll() is None:
                        process.kill()
                    process.wait(timeout=10)
                except (OSError, subprocess.TimeoutExpired):
                    cleanup = "failed"
            error.cleanup_status = cleanup
            error.stdout_bytes = stdout.seek(0, 2)
            error.stderr_bytes = stderr.seek(0, 2)
            raise
        return subprocess.CompletedProcess(command, process.returncode,
                                           stdout.seek(0, 2), stderr.seek(0, 2))


def _office_export(command, *, timeout, env, source_name, worksheet, substep):
    """One isolated retry after timeout; never discard requested visual facts."""
    from time import monotonic
    from uuid import uuid4
    from local_doc_output.phase_b.errors import current_request_context, emit_conversion_recovery
    attempts = []
    evidence = {"component": "conversion", "category": "libreoffice",
                "stage": "CONVERTING", "source_names": current_request_context().get("source_names") or [source_name],
                "worksheet": worksheet, "substep": substep, "tool_path": str(command[0]),
                "timeout_ms": int(timeout * 1000)}
    profile_arg = next(value for value in command if value.startswith("-env:UserInstallation="))
    output = Path(command[command.index("--outdir") + 1])
    pdf = output / (Path(command[-1]).stem + ".pdf")
    for attempt in (1, 2):
        profile = output.parent / ("office-attempt-" + uuid4().hex)
        (profile / "user").mkdir(parents=True)
        (profile / "user" / "registrymodifications.xcu").write_text(
            '<?xml version="1.0" encoding="UTF-8"?><oor:items xmlns:oor="http://openoffice.org/2001/registry">'
            '<item oor:path="/org.openoffice.Office.Common/Security/Scripting">'
            '<prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop>'
            '</item></oor:items>', encoding="utf-8")
        argv = tuple("-env:UserInstallation=" + profile.resolve().as_uri() if value == profile_arg else value for value in command)
        started = monotonic()
        event = {"attempt": attempt, "timeout_ms": int(timeout * 1000), "substep": substep}
        try:
            completed = _office_process(argv, timeout=timeout, env=env)
            event.update(returncode=completed.returncode,
                         stdout_bytes=completed.stdout if type(completed.stdout) is int else len(completed.stdout or b""),
                         stderr_bytes=completed.stderr if type(completed.stderr) is int else len(completed.stderr or b""))
            if completed.returncode != 0 or pdf.is_symlink() or not pdf.is_file():
                error = ValueError("Office export did not produce a PDF")
                error.returncode = completed.returncode
                raise error
            if attempt > 1:
                event.update(elapsed_ms=int((monotonic() - started) * 1000),
                             outcome="succeeded", cleanup_status="not_needed")
                emit_conversion_recovery(dict(evidence, conversion_attempts=[*attempts, event]))
            return completed
        except Exception as error:
            event.update(elapsed_ms=int((monotonic() - started) * 1000),
                         outcome="timeout" if isinstance(error, subprocess.TimeoutExpired) else "failed",
                         cleanup_status=getattr(error, "cleanup_status", "not_needed"))
            for key in ("stdout_bytes", "stderr_bytes"):
                if type(getattr(error, key, None)) is int:
                    event[key] = getattr(error, key)
            attempts.append(event)
            error.operation_diagnostic = dict(evidence, conversion_attempts=attempts.copy())
            if (not isinstance(error, subprocess.TimeoutExpired) or attempt == 2
                    or event["cleanup_status"] != "tree_stopped"):
                raise
            # Only our own PDF path; an incomplete first attempt is never reused.
            if pdf.is_file() and not pdf.is_symlink():
                pdf.unlink()


def _require_sheet_range(executable: Path, root: Path, profile: Path, environment: dict[str, str]) -> None:
    """Old Office may ignore an unknown filter option and still exit zero."""
    from openpyxl import Workbook
    from pypdf import PdfReader
    identity = _sheet_range_tool_identity(executable)
    with _SHEET_RANGE_LOCK:
        if identity in _SHEET_RANGE_CAPABILITIES:
            return
        source = root / "selection-probe.xlsx"
        output = root / "selection-probe"
        output.mkdir()
        workbook = Workbook()
        first = workbook.active
        first.title = "First"
        second = workbook.create_sheet("Second")
        first["A1"] = "LDOS_FIRST_MARKER"
        second["A1"] = "LDOS_SECOND_MARKER"
        for sheet in (first, second):
            sheet.column_dimensions["A"].width = 40
            sheet.print_area = "A1:A3"
        # Both sheets remain visible and printable: hiding cannot mask ignored selection.
        workbook.save(source)
        workbook.close()
        completed = _office_export((str(executable.resolve()),
                                    "-env:UserInstallation=" + profile.resolve().as_uri(),
                                    "--headless", "--nologo", "--nodefault", "--nofirststartwizard", "--norestore",
                                    "--convert-to", _worksheet_pdf_filter(1), "--outdir", str(output), str(source)),
                                   timeout=120, env=environment, source_name=source.name,
                                   worksheet="Second", substep="worksheet_selection_probe")
        pdf = output / "selection-probe.pdf"
        if completed.returncode != 0 or pdf.is_symlink() or not pdf.is_file() or pdf.stat().st_size > 1024 * 1024:
            error = ValueError("worksheet selection capability probe did not complete")
            error.returncode = completed.returncode
            raise error
        reader = PdfReader(pdf, strict=True)
        if reader.is_encrypted or len(reader.pages) != 1:
            raise WorksheetSelectionUnsupported("Office cannot reliably select an individual worksheet")
        text = "".join((reader.pages[0].extract_text() or "").split())
        if "LDOS_SECOND_MARKER" not in text or "LDOS_FIRST_MARKER" in text:
            raise WorksheetSelectionUnsupported("Office ignored the requested worksheet selection")
        if _sheet_range_tool_identity(executable) != identity:
            raise ValueError("worksheet renderer changed during capability check")
        if len(_SHEET_RANGE_CAPABILITIES) >= 8:
            _SHEET_RANGE_CAPABILITIES.pop()
        _SHEET_RANGE_CAPABILITIES.add(identity)


def _remove_linked_images(data: bytes, removed: set[str], relationship_ns: str) -> bytes:
    from xml.dom import minidom
    drawing_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    sheet_ns = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
    with minidom.parseString(data) as drawing:
        for blip in drawing.getElementsByTagNameNS(drawing_ns, "blip"):
            if blip.getAttributeNS(relationship_ns, "link") not in removed:
                continue
            blip.removeAttributeNS(relationship_ns, "link")
            if blip.getAttributeNS(relationship_ns, "embed"):
                continue
            picture = blip.parentNode.parentNode
            if picture.namespaceURI != sheet_ns or picture.localName != "pic":
                continue
            owner = picture.parentNode
            if owner.namespaceURI == sheet_ns and owner.localName in {"oneCellAnchor", "twoCellAnchor", "absoluteAnchor"}:
                owner.parentNode.removeChild(owner)
            else:  # A picture inside a group must not remove the other objects.
                owner.removeChild(picture)
        return drawing.toxml(encoding="utf-8")


class LibreOfficeWorkbookPageRenderer:
    """Render a controlled copy of each worksheet with an unambiguous page map.

    Explicit, capability-checked SheetRange selects the original worksheet.
    Temporary XLSX copies select worksheet visibility and remove external
    hyperlink actions. Cell values, caches, drawings and layouts stay intact.
    Legacy XLS uses the existing controlled converter for its visual derivative,
    never for the numerical authority. No source or global Office config changes.
    """

    def __init__(self, executable: Path | None = None, page_renderer=None) -> None:
        self._configured_executable = executable
        self._page_renderer = page_renderer if page_renderer is not None else PdftoppmPdfPageRenderer()

    @staticmethod
    def _sheet_copy(layout_path: Path, destination: Path, worksheet_names: tuple[str, ...], selected: str, *, full_sheet=False) -> None:
        from xml.etree import ElementTree as ET
        from zipfile import ZipFile
        ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        with ZipFile(layout_path) as archive:
            if any(name.startswith("xl/externalLinks/") or name == "xl/connections.xml" for name in archive.namelist()):
                raise MaterialFileError("external_data")
            sanitized = {}
            hyperlink_type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
            relationship_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            for name in archive.namelist():
                if not name.endswith(".rels"):
                    continue
                relations = ET.fromstring(archive.read(name))
                removed = set()
                for item in list(relations):
                    if item.get("TargetMode") != "External":
                        continue
                    drawing = name.startswith("xl/drawings/_rels/")
                    folder = "xl/drawings/" if drawing else "xl/worksheets/"
                    relative = name.removeprefix(folder + "_rels/")
                    allowed = relationship_ns + "/image" if drawing else hyperlink_type
                    if (relative == name or "/" in relative or not relative.endswith(".xml.rels")
                            or item.get("Type") != allowed):
                        raise MaterialFileError("external_data")
                    removed.add(item.get("Id"))
                    relations.remove(item)
                if removed:
                    sheet_name = folder + relative.removesuffix(".rels")
                    sanitized[name] = ET.tostring(relations, encoding="utf-8", xml_declaration=True)
                    if drawing:
                        sanitized[sheet_name] = _remove_linked_images(archive.read(sheet_name), removed, relationship_ns)
                        continue
                    # DOM preserves namespace declarations used in QName-valued
                    # extension attributes such as mc:Choice Requires="x14".
                    from xml.dom import minidom
                    worksheet = minidom.parseString(archive.read(sheet_name))
                    for hyperlinks in list(worksheet.getElementsByTagNameNS(ns["m"], "hyperlinks")):
                        for link in list(hyperlinks.childNodes):
                            if (link.nodeType == link.ELEMENT_NODE and link.namespaceURI == ns["m"]
                                    and link.localName == "hyperlink"
                                    and link.getAttributeNS(relationship_ns, "id") in removed):
                                hyperlinks.removeChild(link)
                        if not any(child.nodeType == child.ELEMENT_NODE for child in hyperlinks.childNodes):
                            hyperlinks.parentNode.removeChild(hyperlinks)
                    sanitized[sheet_name] = worksheet.toxml(encoding="utf-8")
                    worksheet.unlink()
            workbook = ET.fromstring(archive.read("xl/workbook.xml"))
            sheets = workbook.findall("m:sheets/m:sheet", ns)
            if tuple(sheet.get("name") for sheet in sheets) != worksheet_names:
                raise ValueError("visual derivative changed original worksheet identities")
            for sheet in sheets:
                sheet.set("state", "visible" if sheet.get("name") == selected else "hidden")
            if full_sheet:
                # Recognition evidence covers the source sheet, including content
                # outside a user's print selection. Normal output printing retains it.
                for definitions in workbook.findall("m:definedNames", ns):
                    for item in list(definitions):
                        if item.get("name") == "_xlnm.Print_Area" and item.get("localSheetId") == str(worksheet_names.index(selected)):
                            definitions.remove(item)
            for view in workbook.findall("m:bookViews/m:workbookView", ns):
                view.set("activeTab", str(worksheet_names.index(selected)))
                view.set("firstSheet", str(worksheet_names.index(selected)))
            with ZipFile(destination, "w") as output:
                for member in archive.infolist():
                    data = (ET.tostring(workbook, encoding="utf-8", xml_declaration=True)
                            if member.filename == "xl/workbook.xml" else
                            sanitized[member.filename] if member.filename in sanitized else archive.read(member))
                    output.writestr(member, data)

    def render_workbook(self, workbook_path: Path, worksheet_names: tuple[str, ...]) -> tuple[WorksheetVisual, ...]:
        return self._render_workbook(workbook_path, worksheet_names)

    def render_converted_workbook(self, workbook_path: Path, derived: Path,
                                  worksheet_names: tuple[str, ...], *,
                                  conversion_executable: Path) -> tuple[WorksheetVisual, ...]:
        """Use the caller's live, controlled XLS derivative; never cache its path."""
        return self._render_workbook(workbook_path, worksheet_names, derived=derived,
                                     conversion_executable=conversion_executable)

    def render_selected_workbook(self, workbook_path, worksheet_names, selected, *, derived=None, conversion_executable=None):
        return self._render_workbook(workbook_path, worksheet_names, derived=derived,
                                     conversion_executable=conversion_executable, selected=selected)

    def render_evidence_workbook(self, workbook_path, worksheet_names, selected, *, derived=None, conversion_executable=None):
        """On-demand source evidence must not be cropped to a saved print area."""
        return self._render_workbook(workbook_path, worksheet_names, derived=derived,
                                     conversion_executable=conversion_executable, selected=selected, full_sheet=True)

    def _render_workbook(self, workbook_path, worksheet_names, *, derived=None,
                         conversion_executable=None, selected=None, full_sheet=False) -> tuple[WorksheetVisual, ...]:
        from pypdf import PdfReader
        from local_doc_output.source_materials import MAX_AI_IMAGES, MAX_AI_TOTAL_IMAGE_BYTES, read_legacy_numeric_source
        from local_doc_output.workbook_materialization import (discover_libreoffice_executable, LibreOfficeWorkbookConverter,
                                                                 office_temporary_environment)
        if (type(worksheet_names) is not tuple or not worksheet_names or len(worksheet_names) > MAX_AI_IMAGES
                or any(type(name) is not str or not name for name in worksheet_names)
                or len(set(worksheet_names)) != len(worksheet_names)):
            raise ValueError("worksheet visual identity is invalid or exceeds the page limit")
        if workbook_path.is_symlink() or not workbook_path.is_file() or workbook_path.suffix.lower() not in {".xls", ".xlsx"}:
            raise ValueError("worksheet visual source must be a regular XLS/XLSX snapshot")
        executable = self._configured_executable or discover_libreoffice_executable()
        if not isinstance(executable, Path) or executable.is_symlink() or not executable.is_file():
            raise ValueError("controlled Office renderer is unavailable")
        original = workbook_path.read_bytes()
        converted_bytes = None
        if derived is not None:
            if (workbook_path.suffix.lower() != ".xls" or not isinstance(derived, Path)
                    or derived.is_symlink() or not derived.is_file() or derived.suffix.lower() != ".xlsx"
                    or not isinstance(conversion_executable, Path)
                    or conversion_executable.resolve() != executable.resolve()):
                raise ValueError("controlled derivative or conversion tool identity is invalid")
            read_legacy_numeric_source(workbook_path)
            converted_bytes = derived.read_bytes()
        temporary_root, child_environment = office_temporary_environment()
        with TemporaryDirectory(prefix="ldos-worksheet-view-", dir=temporary_root) as temporary:
            root = Path(temporary)
            layout_path = root / ("original.xlsx" if converted_bytes is not None else
                                  "original" + workbook_path.suffix.lower())
            layout_path.write_bytes(converted_bytes if converted_bytes is not None else original)
            if workbook_path.suffix.lower() == ".xls" and converted_bytes is None:
                read_legacy_numeric_source(workbook_path)  # Reject unsafe/ambiguous original input before Office.
                converted_directory = root / "converted"
                converted_directory.mkdir()
                layout_path = LibreOfficeWorkbookConverter(executable).convert(layout_path, converted_directory)
            profile = root / "office-profile"
            (profile / "user").mkdir(parents=True)
            (profile / "user" / "registrymodifications.xcu").write_text(
                '<?xml version="1.0" encoding="UTF-8"?><oor:items xmlns:oor="http://openoffice.org/2001/registry">'
                '<item oor:path="/org.openoffice.Office.Common/Security/Scripting">'
                '<prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop>'
                '</item></oor:items>', encoding="utf-8")
            if len(worksheet_names) > 1:
                try:
                    _require_sheet_range(executable, root, profile, child_environment)
                except Exception as error:
                    if isinstance(getattr(error, "operation_diagnostic", None), dict):
                        error.operation_diagnostic["source_names"] = [workbook_path.name]
                    raise
            images = []
            total_bytes = 0
            if selected is not None and (not selected or any(name not in worksheet_names for name in selected)):
                raise ValueError("selected worksheets are not bound")
            for sheet_index, name in enumerate(worksheet_names):
                if selected is not None and name not in selected:
                    continue
                source = root / f"worksheet-{sheet_index}.xlsx"
                from xml.etree.ElementTree import ParseError
                from xml.parsers.expat import ExpatError
                from zipfile import BadZipFile
                try:
                    self._sheet_copy(layout_path, source, worksheet_names, name, full_sheet=full_sheet)
                except (BadZipFile, ParseError, ExpatError, KeyError) as error:
                    if workbook_path.suffix.lower() != '.xlsx':
                        raise  # A broken conversion derivative is not proof against the original XLS.
                    raise MaterialFileError('invalid_document') from error
                source_identity = hashlib.sha256(source.read_bytes()).digest()
                output = root / f"rendered-{sheet_index}"
                output.mkdir()
                completed = _office_export((str(executable.resolve()),
                                            "-env:UserInstallation=" + profile.resolve().as_uri(),
                                            "--headless", "--nologo", "--nodefault", "--nofirststartwizard", "--norestore",
                                            "--convert-to", _worksheet_pdf_filter(sheet_index), "--outdir", str(output), str(source)),
                                           timeout=120, env=child_environment, source_name=workbook_path.name,
                                           worksheet=name, substep="worksheet_pdf_export")
                pdf = output / (source.stem + ".pdf")
                if completed.returncode != 0 or pdf.is_symlink() or not pdf.is_file() or pdf.stat().st_size > 64 * 1024 * 1024:
                    raise ValueError("controlled worksheet rendering failed")
                reader = PdfReader(pdf, strict=True)
                if reader.is_encrypted or not reader.pages:
                    raise ValueError("worksheet visual pages are unavailable")
                count = len(reader.pages)
                if len(images) + count > MAX_AI_IMAGES:
                    raise MaterialFileError("worksheet_page_limit")
                for page in range(count):
                    data, media_type = self._page_renderer.render_page(pdf, page)
                    total_bytes += len(data)
                    if total_bytes > MAX_AI_TOTAL_IMAGE_BYTES:
                        raise ValueError("worksheet images exceed the total byte limit")
                    images.append(WorksheetVisual(name, page + 1, data, media_type))
                if hashlib.sha256(source.read_bytes()).digest() != source_identity:
                    raise ValueError("controlled worksheet copy changed during rendering")
            if workbook_path.is_symlink() or workbook_path.read_bytes() != original:
                raise ValueError("original worksheet source identity changed during rendering")
            if derived is not None and (derived.is_symlink() or derived.read_bytes() != converted_bytes):
                raise ValueError("controlled derivative changed during rendering")
            return tuple(images)


def workbook_visual_options(enabled: bool = False) -> dict[str, object]:
    """Construct a lazy adapter only for an explicitly selected visual run."""
    if type(enabled) is not bool:
        raise ValueError("workbook visuals must be explicitly selected")
    return {"workbook_visuals": enabled,
            "workbook_page_renderer": LibreOfficeWorkbookPageRenderer() if enabled else None}


def application_home() -> Path:
    configured = os.environ.get(APP_HOME_ENV)
    if configured:
        return Path(os.path.abspath(Path(configured).expanduser()))
    return Path(
        os.path.abspath(Path.home() / ".local_doc_output_suite" / "phase_b")
    )


def _runtime_configuration(active) -> tuple[
    KernelServiceBundle | None,
    RunAuthorization | None,
    ServiceReadiness,
]:
    if active is None:
        return (
            None,
            None,
            ServiceReadiness(False, "未选择", "未选择", "请先启用功能"),
        )
    requires_ai = AI_TEXT_GENERATION_CAPABILITY in active.manifest.required_kernel_capabilities
    response_value = os.environ.get(FIXED_RESPONSE_ENV)
    document_date_value = os.environ.get(DOCUMENT_DATE_ENV)
    if not requires_ai:
        return (
            KernelServiceBundle(
                frozenset(active.manifest.required_kernel_capabilities),
                {},
            ),
            RunAuthorization(0, "local-no-provider"),
            ServiceReadiness(True, "不适用", "不适用", "当前功能不需要智能服务"),
        )
    if not response_value or not document_date_value:
        return (
            None,
            None,
            ServiceReadiness(
                False,
                "本机固定响应（测试）",
                "不适用",
                f"请先设置环境变量 {FIXED_RESPONSE_ENV} 与 {DOCUMENT_DATE_ENV}",
            ),
        )
    response_path = Path(response_value).expanduser()
    try:
        response = response_path.read_text(encoding="utf-8")
        document_date = date.fromisoformat(document_date_value)
        service = FixedResponseAITextService(response)
    except (OSError, UnicodeError, ValueError) as exc:
        return (
            None,
            None,
            ServiceReadiness(
                False,
                "本机固定响应（测试）",
                "不适用",
                f"本地固定响应配置不可用：{type(exc).__name__}",
            ),
        )
    config_bytes = (
        response.encode("utf-8")
        + b"\x00document-date="
        + document_date.isoformat().encode("ascii")
    )
    return (
        KernelServiceBundle(
            frozenset(active.manifest.required_kernel_capabilities),
            {
                AI_TEXT_GENERATION_CAPABILITY: service,
                "run.document_date": document_date,
            },
        ),
        RunAuthorization(0, f"fixed-response:{hashlib.sha256(config_bytes).hexdigest()}"),
        ServiceReadiness(
            True,
            "本机固定响应（测试）",
            "不适用",
            f"本地响应与日期 {document_date.isoformat()} 已就绪",
        ),
    )


def _persist_bytes(root: Path, path: Path, data: bytes) -> Path:
    root.mkdir(parents=True, exist_ok=True)
    ensure_contained(root, root, must_exist=True)
    path.parent.mkdir(parents=True, exist_ok=True)
    ensure_contained(root, path.parent, must_exist=True)
    ensure_regular_file(root, path, must_exist=False)
    if path.exists():
        if path.read_bytes() != data:
            raise ValueError("staging identity conflict")
        return ensure_regular_file(root, path, must_exist=True)
    temporary = path.with_name(f".{path.name}.{os.getpid()}.tmp")
    ensure_regular_file(root, temporary, must_exist=False)
    try:
        with temporary.open("xb") as stream:
            stream.write(data)
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temporary, path)
    except Exception:
        temporary.unlink(missing_ok=True)
        raise
    return ensure_regular_file(root, path, must_exist=True)


def _stage_package(home: Path, uploaded: Any) -> Path:
    if Path(uploaded.name).suffix.casefold() != ".ldospkg":
        raise ValueError("只支持 .ldospkg 格式的功能安装文件")
    data = uploaded.getvalue()
    identity = hashlib.sha256(data).hexdigest()
    return _persist_bytes(home, home / "imports" / f"{identity}.ldospkg", data)


def _show_error(error: Exception) -> None:
    diagnostic = safe_failure_diagnostic(error)
    from local_doc_output.phase_b.errors import operational_diagnostic, user_failure_message
    st.error(user_failure_message({**diagnostic.as_dict(), **operational_diagnostic(error)}))


def _render_path_list(paths: tuple[Path, ...], empty_text: str) -> None:
    if not paths:
        st.caption(empty_text)
        return
    for path in paths:
        st.code(str(path), language=None)


def _user_report_entries(
    paths: tuple[Path, ...],
) -> tuple[tuple[str, str | None, str | None], ...]:
    reports: dict[str, dict[str, str]] = {}
    for path in paths:
        if path.name not in {"user_summary.txt", "user_detail.txt"}:
            continue
        run_id = path.parent.parent.name
        reports.setdefault(run_id, {})[path.stem] = path.read_text(
            encoding="utf-8"
        ).strip()
    return tuple(
        (
            run_id,
            values.get("user_summary"),
            values.get("user_detail"),
        )
        for run_id, values in sorted(reports.items())
    )


def _report_time_labels(paths: tuple[Path, ...]) -> dict[str, str]:
    from datetime import datetime, timedelta, timezone

    stamps: dict[str, float] = {}
    for path in paths:
        if path.name not in {"user_summary.txt", "user_detail.txt"}:
            continue
        run_id = path.parent.parent.name
        try:
            mtime = path.stat().st_mtime
        except OSError:
            continue
        stamps[run_id] = max(stamps.get(run_id, mtime), mtime)
    tz = timezone(timedelta(hours=8))
    return {
        run_id: datetime.fromtimestamp(stamp, tz).strftime("%Y-%m-%d %H:%M")
        for run_id, stamp in stamps.items()
    }


def _render_user_reports(paths: tuple[Path, ...]) -> None:
    try:
        entries = _user_report_entries(paths)
    except (OSError, UnicodeError):
        st.error("用户报告无法读取，请打开报告位置检查。")
        return
    if not entries:
        st.caption("暂无处理报告。")
        return
    times = _report_time_labels(paths)
    for run_id, summary, detail in entries:
        time_text = times.get(run_id)
        st.caption(f"生成于 {time_text}" if time_text else "处理报告")
        if summary:
            st.success(summary)
        if detail:
            st.markdown(detail)


def _bound_artifact_paths(artifacts, binding_ids: tuple[str, ...]) -> tuple[Path, ...]:
    return tuple(
        artifact.path
        for artifact in artifacts
        if artifact.deliverable_id in binding_ids
    )


def _render_status(view: PhaseBAppView) -> None:
    left, middle, right = st.columns((1.5, 1, 1))
    with left:
        st.caption("当前功能")
        st.markdown(
            f"**{view.active_manifest.display_name if view.active_manifest else '尚未启用'}**"
        )
    with middle:
        st.caption("当前状态")
        st.markdown(f"**{_friendly_run_state(view.run_state)}**")
    with right:
        st.caption("智能服务 / 模型")
        st.markdown(
            f"**{view.service_readiness.provider_label}**  ·  {view.service_readiness.model_label}"
        )
    from local_doc_output_app.services import display_service_text
    st.caption(display_service_text(view.service_readiness.detail))


def _incoming_batch(view: PhaseBAppView) -> IncomingBatch:
    assert view.active_manifest is not None and view.workspace_path is not None
    return scan_incoming(
        view.workspace_path,
        view.active_manifest,
        workspace_stable_idle=view.workspace_stable_idle,
    )


def _render_incoming_materials(
    view: PhaseBAppView,
    batch: IncomingBatch,
    binding_ids: tuple[str, ...],
) -> None:
    assert view.active_manifest is not None
    by_material: dict[str, list[str]] = {}
    for item in batch.files:
        by_material.setdefault(item.material_id, []).append(item.source_name)
    material_statuses = {item.material_id: item for item in batch.materials}
    for material_id in binding_ids:
        declaration = view.active_manifest.material(material_id)
        names = by_material.get(material_id, [])
        st.markdown(f"**{declaration.display_name}**")
        st.caption(
            "、".join(names)
            if names
            else f"尚未放入文件 · {material_statuses[material_id].directory}"
        )


def _run_from_incoming(
    manager: PhaseBPackageManager,
    batch: IncomingBatch,
    services: KernelServiceBundle,
    authorization: RunAuthorization,
    *,
    workbook_visuals: bool = False,
) -> None:
    from local_doc_output_app.material_skips import bind_prepared_inputs
    skipped = []
    snapshots = snapshot_incoming(
        manager,
        batch, skipped=skipped,
        pdf_page_renderer=PdftoppmPdfPageRenderer(),
        **workbook_visual_options(workbook_visuals),
    )
    from local_doc_output_app.services import bind_deferred_visuals
    services, _ = bind_prepared_inputs(services, batch, snapshots, skipped)
    services = bind_deferred_visuals(services, snapshots, lambda: workbook_visual_options(True))
    PhaseBKernel(manager).start_run(snapshots, services, authorization)
    st.session_state["phase_b_last_skipped"] = skipped
    st.session_state["phase_b_last_snapshots"] = snapshots
    st.session_state["phase_b_last_visual_choice"] = workbook_visuals


def _render_run_controls(
    manager: PhaseBPackageManager,
    view: PhaseBAppView,
    batch: IncomingBatch,
    services: KernelServiceBundle | None,
    authorization: RunAuthorization | None,
    actions: tuple[str, ...],
) -> None:
    kernel = PhaseBKernel(manager)
    workbook_visuals = st.checkbox("同时按表格画面识别（按需开启）", value=False, key="phase_b_workbook_visuals",
                                   help="表格文字已清晰时保持关闭即可。开启后需要本机已装好 LibreOffice 和 PDF 图片转换工具；如果缺少工具会提示无法继续。")
    incoming_ready = batch.ready
    can_start = incoming_ready and batch.state in {"pending", "retryable"}
    if "preflight" in actions or "run" in actions:
        first, second = st.columns(2)
        if "preflight" in actions and first.button(
            "检查本次文件",
            disabled=not view.actions["preflight"].enabled,
            use_container_width=True,
        ):
            try:
                if not incoming_ready:
                    st.info("已重新检查输入文件夹；请按页面提示补齐或调整文件。")
                elif batch.state == "processed":
                    st.info("这批文件已经形成正式结果；请移走或替换文件后再开始。")
                else:
                    skipped = []
                    snapshots = snapshot_incoming(
                        manager,
                        batch, skipped=skipped,
                        pdf_page_renderer=PdftoppmPdfPageRenderer(),
                        **workbook_visual_options(workbook_visuals),
                    )
                    from local_doc_output.phase_b.errors import input_file_message
                    for row in skipped:
                        st.warning(input_file_message(row))
                    st.success(f"文件检查通过：共 {len(snapshots)} 份材料，可以开始处理。")
            except Exception as exc:
                _show_error(exc)
        if "run" in actions and second.button(
            "生成本次结果",
            type="primary",
            disabled=not view.actions["run"].enabled or not can_start,
            use_container_width=True,
        ):
            try:
                assert services is not None and authorization is not None
                _run_from_incoming(manager, batch, services, authorization, workbook_visuals=workbook_visuals)
                st.rerun()
            except Exception as exc:
                _show_error(exc)
    retry_snapshots = st.session_state.get("phase_b_last_snapshots")
    if st.session_state.get("phase_b_last_visual_choice", False) != workbook_visuals:
        retry_snapshots = None
    retry_disabled = not view.actions["retry"].enabled or (
        not isinstance(retry_snapshots, tuple) and not incoming_ready
    )
    if "retry" in actions or "close_failed_run" in actions:
        retry_col, close_col = st.columns(2)
        if "retry" in actions and retry_col.button(
            "重新开始处理",
            disabled=retry_disabled,
            use_container_width=True,
        ):
            try:
                assert services is not None and authorization is not None
                skipped = st.session_state.get("phase_b_last_skipped", [])
                if not isinstance(retry_snapshots, tuple):
                    skipped = []
                    retry_snapshots = snapshot_incoming(
                        manager,
                        batch, skipped=skipped,
                        pdf_page_renderer=PdftoppmPdfPageRenderer(),
                        **workbook_visual_options(workbook_visuals),
                    )
                from local_doc_output_app.services import bind_deferred_visuals
                from local_doc_output_app.material_skips import bind_prepared_inputs
                services, _ = bind_prepared_inputs(services, batch, retry_snapshots, skipped)
                services = bind_deferred_visuals(services, retry_snapshots, lambda: workbook_visual_options(True))
                kernel.retry_failed_run(
                    retry_snapshots,
                    services,
                    authorization,
                )
                st.rerun()
            except Exception as exc:
                _show_error(exc)
        if "close_failed_run" in actions and close_col.button(
            "关闭本次失败记录",
            disabled=not view.actions["close_failed_run"].enabled,
            use_container_width=True,
        ):
            try:
                kernel.close_failed_run()
                st.rerun()
            except Exception as exc:
                _show_error(exc)
    for action in ("run", "retry", "close_failed_run"):
        if action not in actions:
            continue
        availability = view.actions[action]
        if not availability.enabled and availability.reason:
            st.caption(f"{_ACTION_LABELS.get(action, action)}：{availability.reason}")
    if not incoming_ready and any(
        action in actions for action in ("preflight", "run", "retry")
    ):
        st.caption("请先把满足当前功能要求的材料放进输入文件夹。")


def _render_candidate(
    manager: PhaseBPackageManager,
    view: PhaseBAppView,
    binding_ids: tuple[str, ...],
    actions: tuple[str, ...],
) -> None:
    visible = _bound_artifact_paths(view.candidate_artifacts, binding_ids)
    _render_path_list(visible, "当前没有待确认的本次结果。")
    kernel = PhaseBKernel(manager)
    from local_doc_output_app.row_selection import render_row_selection
    selected_rows = render_row_selection(st, view)
    commit_col, discard_col = st.columns(2)
    if "commit_candidate" in actions and commit_col.button(
        "确认并保存",
        type="primary",
        disabled=not view.actions["commit_candidate"].enabled,
        use_container_width=True,
    ):
        try:
            from local_doc_output_app.packing_handoff import declared as handoff_declared
            if handoff_declared(view.active_manifest) and selected_rows is not None:
                from local_doc_output_app.packing_handoff import confirm
                confirm(None, manager, view.workspace_path, view.run_id, selected_rows)
            else:
                kernel.commit_candidate(**({} if selected_rows is None else {"included_row_ids": selected_rows}))
            st.rerun()
        except Exception as exc:
            _show_error(exc)
    if "discard_candidate" in actions and discard_col.button(
        "放弃本次结果",
        disabled=not view.actions["discard_candidate"].enabled,
        use_container_width=True,
    ):
        try:
            from local_doc_output_app.packing_handoff import declared as handoff_declared
            if handoff_declared(view.active_manifest):
                from local_doc_output_app.packing_handoff import cancel_target
                cancel_target(manager, view.workspace_path, view.run_id)
            kernel.discard_candidate()
            st.rerun()
        except Exception as exc:
            _show_error(exc)


def _open_local_path(path: Path) -> None:
    if os.name != "nt" or not path.exists() or path.is_symlink():
        raise ValueError("暂时无法打开这个文件夹，请检查路径是否存在")
    opener = getattr(os, "startfile", None)
    if opener is None:
        raise ValueError("当前电脑环境不支持直接打开本地文件夹")
    opener(str(path.resolve()))


def _open_location_button(
    label: str,
    action: str,
    actions: tuple[str, ...],
    path: Path | None,
    *,
    key: str,
) -> None:
    if action not in actions:
        return
    available = path is not None and path.exists() and not path.is_symlink()
    if st.button(label, disabled=not available, key=key, use_container_width=True):
        try:
            assert path is not None
            _open_local_path(path)
        except Exception as exc:
            _show_error(exc)


def _render_section(
    manager: PhaseBPackageManager,
    view: PhaseBAppView,
    section,
    batch: IncomingBatch,
    services: KernelServiceBundle | None,
    authorization: RunAuthorization | None,
) -> None:
    st.subheader(SECTION_TITLES[section.kind], divider="gray")
    if section.kind == "materials":
        st.caption(f"本次输入位置：`{batch.incoming_root}`")
        _render_incoming_materials(view, batch, section.binding_ids)
        _open_location_button(
            "打开材料位置",
            "open_input_directory",
            section.actions,
            batch.incoming_root,
            key=f"open:{section.section_id}:materials",
        )
    elif section.kind == "run_controls":
        _render_run_controls(
            manager,
            view,
            batch,
            services,
            authorization,
            section.actions,
        )
    elif section.kind == "candidate_deliverables":
        _render_candidate(
            manager,
            view,
            section.binding_ids,
            section.actions,
        )
    elif section.kind == "formal_deliverables":
        _render_path_list(
            visible_formal_output_paths(
                _bound_artifact_paths(
                    view.formal_output_artifacts,
                    section.binding_ids,
                )
            ),
            "暂无已保存的正式文件。",
        )
        _open_location_button(
            "打开保存位置",
            "open_output_directory",
            section.actions,
            None if view.workspace_path is None else view.workspace_path / "outputs",
            key=f"open:{section.section_id}:outputs",
        )
    elif section.kind == "user_report":
        _render_user_reports(view.report_paths)
        _open_location_button(
            "打开报告位置",
            "open_report",
            section.actions,
            None if view.workspace_path is None else view.workspace_path / "runs",
            key=f"open:{section.section_id}:reports",
        )
    elif section.kind == "machine_diagnostics":
        _render_path_list(view.diagnostic_paths, "暂无处理记录。")
        _open_location_button(
            "打开处理记录位置",
            "open_diagnostics",
            section.actions,
            None if view.workspace_path is None else view.workspace_path / "runs",
            key=f"open:{section.section_id}:diagnostics",
        )
    elif section.kind == "state_history":
        _render_path_list(view.history_paths, "暂无历史记录。")
    elif section.kind == "backup_restore":
        _render_path_list(view.backup_paths, "暂无历史备份。")
        if "recover" in section.actions and st.button(
            "尝试恢复未完成操作",
            disabled=not view.actions["recover"].enabled,
            use_container_width=True,
        ):
            try:
                PhaseBKernel(manager).recover()
                st.rerun()
            except Exception as exc:
                _show_error(exc)
    elif section.kind == "guide":
        st.markdown(
            "请先确认已启用所需功能且智能服务已设置好，再放入本功能要求的材料。"
            "点击生成后只会先产出未保存的本次结果，请打开核对后再点击“确认并保存”或“放弃本次结果”。"
            "如果处理失败，请按页面提供的重试、关闭或恢复按钮操作。"
        )


def _sidebar(home: Path, manager: PhaseBPackageManager, view: PhaseBAppView) -> None:
    with st.sidebar:
        st.header("本地项目")
        artifact = st.file_uploader("安装功能文件（.ldospkg）", type=("ldospkg",), key="package-upload")
        if st.button("核对并安装", disabled=artifact is None, use_container_width=True):
            try:
                staged = _stage_package(home, artifact)
                guard_package_install(manager, staged)
                manager.install(staged)
                manager.ensure_default_active()
                st.rerun()
            except Exception as exc:
                _show_error(exc)
        if view.installed_packages:
            ids = [item.package_id for item in view.installed_packages]
            selected = st.selectbox(
                "已安装功能",
                ids,
                index=(ids.index(view.active_package_id) if view.active_package_id in ids else 0),
                format_func=lambda value: next(
                    item.display_name for item in view.installed_packages if item.package_id == value
                ),
            )
            if st.button(
                "启用所选功能",
                disabled=(
                    selected == view.active_package_id
                    or not view.workspace_stable_idle
                ),
                use_container_width=True,
            ):
                try:
                    manager.activate(selected)
                    st.session_state.pop("phase_b_last_snapshots", None)
                    st.session_state.pop("phase_b_preflight_snapshots", None)
                    st.session_state.pop("phase_b_preflight_identity", None)
                    st.rerun()
                except Exception as exc:
                    _show_error(exc)
            if not view.workspace_stable_idle:
                st.caption("当前还有未完成的处理、未保存的结果或待恢复操作，暂时不能切换功能。")
        st.caption(f"保存位置：`{home}`")


def _css(st) -> None:
    st.markdown(
        """
        <style>
        .stApp { background: #f4f3ef; color: #17211b; }
        [data-testid="stSidebar"] { background: #14251d; }
        [data-testid="stSidebar"] * { color: #f4f1e8; }
        h1, h2, h3 { letter-spacing: -0.025em; }
        [data-testid="stMetricValue"] { color: #176b4d; }
        .stButton > button[kind="primary"] { background: #176b4d; border-color: #176b4d; }
        [data-testid="stFileUploaderDropzone"] > div:not([data-testid]) > span { font-size: 0; line-height: 0; }
        [data-testid="stFileUploaderDropzone"] > div:not([data-testid]) > span::after { content: "松开即可添加"; font-size: 14px; line-height: 1.4; }
        [data-testid="stFileUploaderDropzone"] button[data-testid="stBaseButton-secondary"] [data-testid="stMarkdownContainer"] p { font-size: 0; line-height: 0; }
        [data-testid="stFileUploaderDropzone"] button[data-testid="stBaseButton-secondary"] [data-testid="stMarkdownContainer"] p::after { content: "选择文件"; font-size: 14px; line-height: 1.4; }
        [data-testid="stFileUploaderDropzoneInstructions"] span { font-size: 0; line-height: 0; white-space: normal; overflow: visible; text-overflow: clip; }
        [data-testid="stFileUploaderDropzoneInstructions"] span::after { content: "点击或将文件拖到这里（单个不超过 {material_limit_mb} MB）"; font-size: 12px; line-height: 1.4; white-space: normal; overflow-wrap: anywhere; }
        [data-testid="stFileUploaderDropzoneInstructions"] small { display: none; }
        [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"],
        [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] * { color: #17211b; }
        [data-testid="stSidebar"] [data-testid="stFileUploaderDropzoneInstructions"] span::after { color: #4f5e56; }
        code { white-space: pre-wrap !important; }
        </style>
        """.replace("{material_limit_mb}", str(MAX_MATERIAL_BYTES // (1024 * 1024))),
        unsafe_allow_html=True,
    )


def main() -> None:
    st.set_page_config(
        page_title="文档本地输出",
        page_icon="▦",
        layout="wide",
        initial_sidebar_state="expanded",
    )
    _css(st)
    home = application_home()
    from local_doc_output_app.manual_report_backups import monitor_home
    monitor_home(home)
    manager = PhaseBPackageManager(home)
    active = manager.ensure_default_active()
    services, authorization, readiness = _runtime_configuration(active)
    if active is not None:
        try:
            PhaseBKernel(manager).resume_pending_settlement()
        except Exception as exc:
            _show_error(exc)
    view = build_app_view(manager, readiness)
    from local_doc_output_app.manual_report_backups import monitor_view
    backup_warning = monitor_view(view)
    if backup_warning:
        st.warning(backup_warning)
    _sidebar(home, manager, view)
    st.title("文档本地输出")
    st.caption("本地文档处理工具 · 按功能处理材料 · 核对后再保存为正式结果")
    _render_status(view)
    if view.active_manifest is None:
        st.info("请先从左侧安装一个功能安装文件（.ldospkg）。")
        return
    batch = _incoming_batch(view)
    tab_containers = st.tabs([tab.title for tab in view.tabs])
    for container, tab in zip(tab_containers, view.tabs, strict=True):
        with container:
            for section in tab.sections:
                _render_section(
                    manager,
                    view,
                    section,
                    batch,
                    services,
                    authorization,
                )


if __name__ == "__main__":
    main()
