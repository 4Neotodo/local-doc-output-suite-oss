"""Two required native conversion tools with bounded, verified installation.

Only a finite, user-confirmed operation acquires or installs an input. The
operation never writes bindings: the desktop commits its result under its normal
lifecycle lock. Probe children use a kill-on-close Windows job. The fixed MSI
administrative installation uses its own native cancellation callback; neither
kind of cancellation authorizes removal of a partial installation.
"""
from __future__ import annotations

import hashlib
import json
import ntpath
import os
import re
import shutil
import stat
import struct
import subprocess
import tempfile
import threading
import time
import urllib.error
import urllib.request
from dataclasses import dataclass, field
from pathlib import Path, PurePosixPath
from typing import Callable, Mapping
from zipfile import BadZipFile, ZipFile

from .config import AppConfig, AppConfigError, _has_indirect_component, _paths_overlap, _strict_json

TOOLS = ("libreoffice", "pdftoppm")
BINDINGS_SCHEMA = "ldos-native-dependency-bindings:v1"
SNAPSHOT_SCHEMA = "ldos-process-native-bindings:v1"
SNAPSHOT_ENV = "LDOS_APP_NATIVE_BINDINGS"
BINDINGS_FILENAME = "dependency-bindings.json"
INPUTS_PATH = Path(__file__).with_name("DEPENDENCY_INSTALL_INPUTS.json")
MAX_BINDINGS_BYTES = 32768
BLOCK_SIZE = 1024 * 1024


class DependencyError(ValueError):
    """A bounded, user-actionable native-tool failure (no Provider payload)."""

    diagnostic_component = "conversion"


class DependencyCancelled(DependencyError):
    pass


def _json_bytes(value: object) -> bytes:
    return (json.dumps(value, ensure_ascii=True, sort_keys=True, indent=2) + "\n").encode("ascii")


def _path(value: str | Path) -> Path:
    text = str(value)
    if not text.strip() or any(ord(c) < 32 or ord(c) == 127 or c == '"' for c in text):
        raise DependencyError("请输入完整的本地路径（不要包含外层引号或特殊控制字符）。")
    result = Path(text).expanduser()
    if not result.is_absolute():
        raise DependencyError("目录或程序必须填写完整路径（带盘符），不能使用相对路径。")
    result = Path(os.path.abspath(result))
    if os.name == "nt" and (str(result).startswith("\\\\") or any(":" in p for p in result.parts[1:])):
        raise DependencyError("请选择本机普通文件夹，不支持网络共享路径或特殊系统路径。")
    if os.name == "nt" and any(part.endswith((" ", ".")) or
            re.fullmatch(r"(?i)(con|prn|aux|nul|com[1-9]|lpt[1-9])(?:\..*)?", part)
            for part in result.parts[1:]):
        raise DependencyError("路径包含 Windows 系统保留名称（如 CON、NUL 等），无法使用，请换选普通文件夹。")
    if _has_indirect_component(result):
        raise DependencyError("路径包含快捷方式或目录链接，无法使用，请选择本机普通文件夹。")
    return result


def _regular(path: Path) -> bool:
    try:
        return not _has_indirect_component(path) and path.is_file()
    except OSError:
        return False


def _sha_file(path: Path, cancel: threading.Event | None = None) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        while chunk := stream.read(BLOCK_SIZE):
            _cancelled(cancel)
            digest.update(chunk)
    return digest.hexdigest()


def _cancelled(cancel: threading.Event | None) -> None:
    if cancel is not None and cancel.is_set():
        raise DependencyCancelled("已取消操作，原有的工具设置未改变。已下载的安装文件和部分目录已保留，未做覆盖或删除；重试时请选择新的空目录。")


def _relative(value: object) -> str:
    if (type(value) is not str or not value or "\\" in value or ":" in value
            or value.startswith("/") or any(ord(c) < 32 or c in '<>"|?*' for c in value)):
        raise DependencyError("工具安装清单中包含无效的文件路径，无法安装。")
    parts = value.split("/")
    if any(p in {"", ".", ".."} or p.endswith((" ", "."))
           or re.fullmatch(r"(?i)(con|prn|aux|nul|com[1-9]|lpt[1-9])(?:\..*)?", p)
           for p in parts):
        raise DependencyError("工具安装清单中包含不允许的特殊文件路径，无法安装。")
    return PurePosixPath(value).as_posix()


def load_inputs() -> dict:
    """Read the two shipped, SOURCE/RECORD-bound input records. No latest lookup."""
    try:
        value = _strict_json(INPUTS_PATH)
        if (type(value) is not dict or set(value) != {"schema_version", "platform", "tools"}
                or value["schema_version"] != "ldos-native-dependency-inputs:v1"
                or value["platform"] != "win_amd64" or set(value["tools"]) != set(TOOLS)):
            raise DependencyError("转换工具安装清单格式不完整，无法安装；请重新解压完整应用安装包。")
        for tool, row in value["tools"].items():
            if (type(row) is not dict or type(row["bytes"]) is not int or row["bytes"] <= 0
                    or re.fullmatch(r"[0-9a-f]{64}", row["sha256"]) is None
                    or "/" in _relative(row["filename"]) or not row["url"].startswith("https://")
                    or not row["url"].endswith("/" + row["filename"])):
                raise DependencyError("转换工具的安装文件信息不完整，无法确认文件来源，已停止下载和安装。")
            _relative(row["executable_relative_path"])
            for name in row["license_files"]:
                _relative(name)
            for key in ("minimum_preparation_free_bytes", "installation_timeout_seconds", "download_timeout_seconds"):
                if type(row[key]) is not int or row[key] <= 0:
                    raise DependencyError("转换工具安装清单缺少磁盘空间或超时限制设置，无法继续安装。")
            if tool == "libreoffice":
                if (row["method"] != "msi_admin_extract_then_app_local_crt"
                        or row["distribution_version"] != "26.8.0" or row["version"] != "26.8.0.3"
                        or len(row["crt_projection"]) != 10):
                    raise DependencyError("当前版本仅支持使用随包指定的 LibreOffice 安装包（MSI）及配套运行库进行本地解压安装。")
                seen = set()
                for item in row["crt_projection"]:
                    if (not _relative(item["path"]).startswith("System64/")
                            or item["destination"] != "program/" + PurePosixPath(item["path"]).name
                            or item["machine"] != "0x8664" or item["bytes"] <= 0
                            or re.fullmatch(r"[0-9a-f]{64}", item["sha256"]) is None
                            or item["destination"] in seen):
                        raise DependencyError("LibreOffice 配套运行库文件清单不完整，无法继续安装。")
                    seen.add(item["destination"])
            elif (row["method"] != "complete_zip_extract" or row["version"] != "26.07.0-0"
                  or row["archive_member_count"] != 558 or row["file_count"] != 552
                  or row["uncompressed_bytes"] != 123376799):
                raise DependencyError("当前版本仅支持使用随包指定的完整 PDF 转图工具压缩包（Poppler ZIP）。")
        return value["tools"]
    except (OSError, AppConfigError, KeyError, TypeError, AttributeError) as exc:
        raise DependencyError("无法读取转换工具安装清单；请重新解压完整应用安装包后再试。") from exc


@dataclass(frozen=True)
class Bindings:
    records: dict[str, dict]
    identity: str
    error: str | None = None


def bindings_path(config: AppConfig) -> Path:
    return config.control_path / BINDINGS_FILENAME


def _validate_records(value: object) -> dict[str, dict]:
    if (type(value) is not dict or set(value) != {"schema_version", "tools"}
            or value["schema_version"] != BINDINGS_SCHEMA or type(value["tools"]) is not dict
            or not set(value["tools"]) <= set(TOOLS)):
        raise DependencyError("转换工具路径设置格式错误；请重新运行“安装与修复”，或清除工具设置后重新检查。")
    for tool, record in value["tools"].items():
        if (type(record) is not dict
                or set(record) != {"executable", "source", "version", "install_root", "input_sha256"}
                or record["source"] not in {"existing", "fixed-input"}
                or type(record["version"]) is not str
                or re.fullmatch(r"[0-9]+(?:\.[0-9]+){1,3}", record["version"]) is None):
            raise DependencyError("转换工具路径设置内容不完整；请重新检查工具程序。")
        _path(record["executable"])
        if record["source"] == "fixed-input":
            root = _path(record["install_root"])
            if (not Path(record["executable"]).is_relative_to(root)
                    or re.fullmatch(r"[0-9a-f]{64}", record["input_sha256"]) is None):
                raise DependencyError("随包安装的转换工具路径记录与安装目录不匹配，无法使用；请重新运行“安装与修复”。")
        elif record["install_root"] is not None or record["input_sha256"] is not None:
            raise DependencyError("手动指定的已有程序不能包含随包安装的目录记录，设置无效。")
    return value["tools"]


def read_bindings(config: AppConfig) -> Bindings:
    path = bindings_path(config)
    if not path.exists() and not path.is_symlink():
        return Bindings({}, "absent")
    try:
        if not _regular(path) or path.stat().st_size > MAX_BINDINGS_BYTES:
            raise DependencyError("转换工具设置文件损坏或不是普通文件，无法读取。")
        raw = path.read_bytes()
        records = _validate_records(_strict_json(path))
        return Bindings(records, hashlib.sha256(raw).hexdigest())
    except (OSError, AppConfigError, DependencyError, ValueError, TypeError) as exc:
        # Corrupt content is not the same as no content and never enables fallback.
        try:
            token = _sha_file(path) if _regular(path) and path.stat().st_size <= MAX_BINDINGS_BYTES else "indirect-or-large"
        except OSError:
            token = "unreadable"
        return Bindings({}, "invalid:" + token, "转换工具设置文件损坏或路径无效；设置页、历史记录和普通 Excel 文本功能仍可使用。请重新运行“安装与修复”，或清除损坏的工具设置。")


def save_bindings(config: AppConfig, records: dict[str, dict], *, expected_identity: str) -> Bindings:
    """Caller owns the application lock; same-directory replacement, no config v2 change."""
    value = {"schema_version": BINDINGS_SCHEMA, "tools": records}
    _validate_records(value)
    path = bindings_path(config)
    if _has_indirect_component(path):
        raise DependencyError("工具设置文件路径异常（不是普通文件），未修改原有设置。")
    if read_bindings(config).identity != expected_identity:
        raise DependencyError("工具设置已被另一项操作改变，未覆盖现有设置；请刷新后重试。")
    data = _json_bytes(value)
    if len(data) > MAX_BINDINGS_BYTES:
        raise DependencyError("工具设置内容超出限制，未修改原有设置。")
    temporary: Path | None = None
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.NamedTemporaryFile(prefix=".dependency-bindings-", suffix=".tmp", dir=path.parent, delete=False) as stream:
            temporary = Path(stream.name)
            stream.write(data)
            stream.flush()
            os.fsync(stream.fileno())
        if temporary.read_bytes() != data:
            raise DependencyError("新保存的工具设置临时文件核对不一致，已保留原有设置。")
        # Recheck at the commit point. No lower lifecycle lock is acquired here.
        if read_bindings(config).identity != expected_identity:
            raise DependencyError("保存期间工具设置已发生变化，已保留原有设置，请刷新后重试。")
        os.replace(temporary, path)
        temporary = None
    except OSError as exc:
        raise DependencyError("工具设置保存失败，原有设置未变动。工具无需重装，请检查应用设置目录的写入权限后重新保存。") from exc
    finally:
        if temporary is not None:
            try:
                temporary.unlink(missing_ok=True)
            except OSError:
                pass  # Only our uncommitted temporary remains; never remove the old binding.
    # Replacement is the commit. A subsequent read error must not overwrite it
    # with an old snapshot, nor misreport that an already committed value is old.
    actual = read_bindings(config)
    if actual.error or actual.identity != hashlib.sha256(data).hexdigest():
        raise DependencyError("工具设置文件已更新，但重新读取核对未确认成功。请刷新页面检查状态，无需重装工具或重复操作。")
    return actual


def _discover(tool: str, environment: Mapping[str, str]) -> str | None:
    if tool == "libreoffice":
        from local_doc_output.workbook_materialization import discover_libreoffice_executable, WorkbookMaterializationError
        try:
            return str(discover_libreoffice_executable(environment))
        except (WorkbookMaterializationError, OSError):
            return None
    for candidate in _pdftoppm_candidates(environment):
        if _regular(candidate):
            return str(candidate.absolute())
    return None


def _pdftoppm_candidates(environment: Mapping[str, str]) -> tuple[Path, ...]:
    """Explicit locations, PATH, then a bounded set of normal install locations."""
    explicit = environment.get("PDFTOPPM_PATH", "").strip()
    if explicit:
        root = Path(explicit)
        return (root,) if root.suffix.casefold() == ".exe" else tuple(
            root / suffix for suffix in ("pdftoppm.exe", "bin/pdftoppm.exe", "Library/bin/pdftoppm.exe"))
    candidates = []
    located = shutil.which("pdftoppm", path=environment.get("PATH", ""))
    if located:
        candidates.append(Path(located))
    for key in ("ProgramW6432", "ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA"):
        value = environment.get(key)
        if not value:
            continue
        parent = Path(value) / "Programs" if key == "LOCALAPPDATA" else Path(value)
        for name in ("Poppler", "poppler"):
            root = parent / name
            candidates.extend(root / suffix for suffix in ("bin/pdftoppm.exe", "Library/bin/pdftoppm.exe"))
            if root.is_dir() and not _has_indirect_component(root):
                for child in sorted(root.glob("poppler-*"))[:20]:
                    candidates.extend(child / suffix for suffix in ("bin/pdftoppm.exe", "Library/bin/pdftoppm.exe"))
    return tuple(dict.fromkeys(candidates))


def make_process_snapshot(config: AppConfig, environment: Mapping[str, str]) -> dict:
    saved = read_bindings(config)
    paths = {}
    for tool in TOOLS:
        if saved.error:
            paths[tool] = None
        elif tool in saved.records:
            paths[tool] = saved.records[tool]["executable"]
        else:
            paths[tool] = _discover(tool, environment)
    return {"schema_version": SNAPSHOT_SCHEMA, "control_home": str(config.control_path),
            "records": saved.records, "binding_error": saved.error, "executables": paths}


def child_environment(config: AppConfig, environment: Mapping[str, str]) -> dict[str, str]:
    """Only the new child's environment changes; running instances are never rebound."""
    result = dict(environment)
    snapshot = make_process_snapshot(config, environment)
    result[SNAPSHOT_ENV] = _json_bytes(snapshot).decode("ascii")
    office = snapshot["executables"]["libreoffice"]
    if office:
        result["SOFFICE_PATH"] = office
    elif snapshot["binding_error"]:
        result["SOFFICE_PATH"] = str(config.control_path / "invalid-dependency-binding" / "soffice.com")
    return result


_DIRECT_SNAPSHOTS: dict[tuple[int, str], dict] = {}
_SNAPSHOT_LOCK = threading.Lock()


def effective_snapshot(config: AppConfig) -> dict:
    raw = os.environ.get(SNAPSHOT_ENV)
    if raw is None:
        # Also freeze direct/development entries independently of later LLM config changes.
        key = (os.getpid(), str(config.control_path))
        with _SNAPSHOT_LOCK:
            if key not in _DIRECT_SNAPSHOTS:
                _DIRECT_SNAPSHOTS[key] = make_process_snapshot(config, os.environ)
            return _DIRECT_SNAPSHOTS[key]
    try:
        value = json.loads(raw)
        if (value["schema_version"] != SNAPSHOT_SCHEMA or value["control_home"] != str(config.control_path)
                or set(value["executables"]) != set(TOOLS) or type(value["records"]) is not dict):
            raise ValueError("snapshot identity")
        return value
    except (ValueError, KeyError, TypeError):
        return {"records": {}, "binding_error": "本次启动读取的转换工具设置无效，无法转换文件；请完全退出并重新启动应用。",
                "executables": dict.fromkeys(TOOLS)}


def pending_tools(config: AppConfig, snapshot: dict | None = None) -> set[str]:
    current = effective_snapshot(config) if snapshot is None else snapshot
    saved = read_bindings(config)
    if saved.error != current["binding_error"]:
        return set(TOOLS)
    def normalized(value):
        return None if not value else os.path.normcase(os.path.abspath(value))
    pending = set()
    for tool in TOOLS:
        if tool in saved.records:
            desired = saved.records[tool]["executable"]
        elif tool in current["records"]:
            # Child environment can still contain the old saved Office path.
            # Clearing that binding requires a fresh process discovery.
            pending.add(tool)
            continue
        else:
            desired = current["executables"].get(tool)
        # A new probe/version/source label for the same effective binary path
        # does not require a restart. Do not compare presentation metadata.
        if normalized(desired) != normalized(current["executables"].get(tool)):
            pending.add(tool)
    return pending


def capability_tools(batch, workbook_visuals: bool) -> set[str]:
    suffixes = {item.path.suffix.casefold() for item in batch.files}
    result = {"libreoffice"} if ".xls" in suffixes else set()
    if workbook_visuals and suffixes & {".xlsx", ".xls"}:
        result.update(TOOLS)
    # PDF rendering is lazy: text-only PDF never acquires a new hard gate.
    return result


def preflight_dependency_identity(config: AppConfig, batch) -> tuple:
    current = effective_snapshot(config)
    relevant = capability_tools(batch, config.workbook_visuals)
    if any(item.path.suffix.casefold() in {".pdf", ".eml"} for item in batch.files):
        relevant.add("pdftoppm")
    if any(item.path.suffix.casefold() == ".eml" for item in batch.files):
        relevant.add("libreoffice")
    pending = pending_tools(config, current)
    identities = []
    for tool in sorted(relevant):
        executable = current["executables"].get(tool)
        fingerprint = None
        if executable and _regular(Path(executable)):
            path = Path(executable)
            if tool == 'libreoffice':
                from .app import _sheet_range_tool_identity
                fingerprint = _sheet_range_tool_identity(path)
            else:
                before = path.stat()
                digest = _sha_file(path)
                after = path.stat()
                if (before.st_size, before.st_mtime_ns, before.st_ino) != (after.st_size, after.st_mtime_ns, after.st_ino):
                    raise DependencyError("转换工具程序在核对期间发生了变动，为确保结果可靠已暂停处理；请重新开始本次处理。")
                fingerprint = (after.st_size, after.st_mtime_ns, digest)
        identities.append((tool, executable, bool(current["binding_error"]), tool in pending, fingerprint))
    return tuple(identities)


def _usable_path(config: AppConfig, tool: str, current: dict) -> Path:
    if tool in pending_tools(config, current):
        raise DependencyError("新的转换工具路径已保存，将在下次启动应用时生效。请先退出应用，再双击“启动文档本地输出”重新打开（应用运行中直接双击只会回到当前窗口，不会重新加载设置）。")
    if current["binding_error"]:
        raise DependencyError(current["binding_error"])
    text = current["executables"].get(tool)
    if not text or not _regular(Path(text)):
        tool_label = "LibreOffice（Excel 转换）" if tool == "libreoffice" else "PDF 图片转换工具"
        raise DependencyError(f"未找到{tool_label}，或程序目录已被移动；请退出应用后重新运行“安装与修复文档本地输出.cmd”，或在设置中重新检查。")
    return Path(text)


def renderer_options(config: AppConfig, batch, *, on_demand: bool = False) -> dict:
    """One click uses this adapter with process-frozen paths; no eager render."""
    from .app import PdftoppmPdfPageRenderer, LibreOfficeWorkbookPageRenderer
    current = effective_snapshot(config)
    # XLS conversion is always needed; worksheet/PDF rendering is decided per
    # file after reading its content, so plain XLSX does not require Office.
    conversion_options = {}
    for tool in capability_tools(batch, False):
        executable = _usable_path(config, tool, current)
        if tool == "libreoffice":
            from local_doc_output.workbook_materialization import LibreOfficeWorkbookConverter
            conversion_options["legacy_workbook_converter"] = LibreOfficeWorkbookConverter(executable)

    class BoundPdfRenderer:
        def render_page(self, pdf_path: Path, page_index: int):
            executable = _usable_path(config, "pdftoppm", current)
            from local_doc_output.phase_b.errors import diagnostic_stage
            try:
                with diagnostic_stage("CONVERTING"):
                    return PdftoppmPdfPageRenderer(executable=executable).render_page(pdf_path, page_index)
            except Exception as error:
                _attach_tool_failure(error, "pdftoppm", executable)
                raise

    pdf = BoundPdfRenderer()

    class AutomaticWorkbookRenderer:
        @staticmethod
        def needs_visuals(path: Path) -> bool:
            # Legacy binary workbooks retain their existing visual assistance.
            # Merged cells alone have exact anchors in neutral OOXML facts.
            # Real drawings, charts and embedded/legacy objects still need visuals.
            if path.suffix.casefold() == ".xls":
                return True
            from zipfile import ZipFile
            from xml.etree import ElementTree
            with ZipFile(path) as archive:
                for name in archive.namelist():
                    if name.startswith(("xl/drawings/", "xl/media/", "xl/charts/", "xl/embeddings/")):
                        return True
                    if name.startswith("xl/worksheets/") and name.endswith(".xml"):
                        with archive.open(name) as source:
                            for _, element in ElementTree.iterparse(source, events=("start",)):
                                if element.tag.rsplit("}", 1)[-1] in {"drawing", "legacyDrawing", "picture", "oleObject", "control"}:
                                    return True
            return False

        def render_workbook(self, path: Path, names: tuple[str, ...]):
            return self._render(path, names)

        def render_converted_workbook(self, path: Path, derived: Path, names: tuple[str, ...],
                                      *, conversion_executable: Path):
            return self._render(path, names, derived=derived,
                                conversion_executable=conversion_executable)

        def render_selected_workbook(self, path, names, selected, *, derived=None, conversion_executable=None):
            _usable_path(config, "pdftoppm", current)
            executable = _usable_path(config, "libreoffice", current)
            renderer = LibreOfficeWorkbookPageRenderer(executable=executable, page_renderer=pdf)
            from local_doc_output.phase_b.errors import diagnostic_stage
            with diagnostic_stage("CONVERTING"):
                return renderer.render_selected_workbook(path, names, selected, derived=derived,
                                                          conversion_executable=conversion_executable)

        def _render(self, path, names, *, derived=None, conversion_executable=None):
            _usable_path(config, "pdftoppm", current)
            executable = _usable_path(config, "libreoffice", current)
            renderer = LibreOfficeWorkbookPageRenderer(
                executable=executable, page_renderer=pdf)
            from local_doc_output.phase_b.errors import diagnostic_stage
            try:
                with diagnostic_stage("CONVERTING"):
                    if derived is not None:
                        return renderer.render_converted_workbook(
                            path, derived, names, conversion_executable=conversion_executable)
                    return renderer.render_workbook(path, names)
            except Exception as error:
                from local_doc_output.phase_b.errors import MaterialFileError
                if not isinstance(error, MaterialFileError):
                    _attach_tool_failure(error, "libreoffice", executable)
                raise

    class BoundFormulaRecalculator:
        def recalculate(self, source_path, destination_directory):
            from local_doc_output.workbook_materialization import LibreOfficeWorkbookConverter
            from local_doc_output.phase_b.errors import diagnostic_stage
            executable = _usable_path(config, "libreoffice", current)
            try:
                with diagnostic_stage("CONVERTING"):
                    return LibreOfficeWorkbookConverter(executable).recalculate(source_path, destination_directory)
            except Exception as error:
                _attach_tool_failure(error, "libreoffice", executable)
                raise

    # Resolving Office stays lazy: only an opted-in package with missing results
    # invokes this service. Ordinary XLSX files do not acquire a new dependency.
    conversion_options["xlsx_formula_recalculator"] = BoundFormulaRecalculator()

    has_email = any(item.path.suffix.casefold() == ".eml" for item in batch.files)
    if has_email:
        # Resolve configured tools only if an attachment actually needs conversion.
        class MailWorkbookConverter:
            def for_mail_attachment(self):
                from local_doc_output.workbook_materialization import LibreOfficeWorkbookConverter
                return LibreOfficeWorkbookConverter(_usable_path(config, "libreoffice", current))
            def convert(self, source_path, destination_directory):
                return self.for_mail_attachment().convert(source_path, destination_directory)
        class MailDocumentConverter:
            def convert(self, source_path, destination_directory):
                from local_doc_output.phase_b.materials import LibreOfficeDocumentConverter
                return LibreOfficeDocumentConverter(_usable_path(config, "libreoffice", current)).convert(source_path, destination_directory)
        conversion_options.setdefault("legacy_workbook_converter", MailWorkbookConverter())
        conversion_options["legacy_document_converter"] = MailDocumentConverter()
    enabled = config.workbook_visuals or on_demand or has_email
    return {**conversion_options, "pdf_page_renderer": pdf, "workbook_visuals": enabled,
            "workbook_page_renderer": AutomaticWorkbookRenderer() if enabled else None}


def _attach_tool_failure(error: Exception, tool: str, executable: Path) -> None:
    old = getattr(error, "operation_diagnostic", None)
    diagnostic = dict(old) if type(old) is dict else {}
    diagnostic.setdefault("component", "conversion")
    diagnostic.setdefault("category", tool)
    diagnostic.setdefault("tool_path", str(executable))
    try:
        error.operation_diagnostic = diagnostic
    except Exception:
        pass  # Diagnostic enrichment must never replace the original failure.


def system_download_home() -> Path:
    # Launcher TEMP is deliberately redirected to control/runtime-cache for
    # Python internals. Dependency downloads instead use the OS user's Temp.
    local = os.environ.get("LOCALAPPDATA", "").strip()
    root = Path(local) / "Temp" if os.name == "nt" and local else Path(tempfile.gettempdir())
    return _path(root / "ldos-native-downloads")


def propose_install_locations(config: AppConfig, tool: str, parent: str | Path) -> tuple[Path, Path]:
    """Select a parent, never replace or require emptiness of that parent."""
    if tool not in TOOLS:
        raise DependencyError("不支持的工具类型。")
    root = _path(parent)
    if root.exists() and not root.is_dir():
        raise DependencyError("所选的安装上级路径不是普通文件夹，请重新选择。")
    row = load_inputs()[tool]
    stem = f"ldos-{tool}-{row['version']}"
    # A stable preview until another operation changes the directory. The
    # install path itself is revalidated, not silently reselected on collision.
    for index in range(1000):
        name = stem if index == 0 else f"{stem}-{index + 1}"
        destination = root / name
        if not destination.exists() and not destination.is_symlink():
            return validate_install_locations(config, destination, system_download_home())
    raise DependencyError("该文件夹下已有过多同工具的安装目录，请换选其他文件夹，或直接选择已有程序。")


def _nearest_existing(path: Path) -> Path:
    while not path.exists():
        if path.parent == path:
            raise DependencyError("目录所在磁盘不可访问。")
        path = path.parent
    return path


def _require_local_ntfs(path: Path) -> None:
    if os.name != "nt":
        raise DependencyError("此工具安装方式仅支持 64 位 Windows 系统的本地硬盘（NTFS 格式），无法在当前环境安装。")
    import ctypes
    from ctypes import wintypes
    kernel = ctypes.WinDLL("kernel32", use_last_error=True)
    get_root = kernel.GetVolumePathNameW
    get_root.argtypes = [wintypes.LPCWSTR, wintypes.LPWSTR, wintypes.DWORD]
    get_root.restype = wintypes.BOOL
    get_info = kernel.GetVolumeInformationW
    get_info.argtypes = [wintypes.LPCWSTR, wintypes.LPWSTR, wintypes.DWORD,
                         ctypes.POINTER(wintypes.DWORD), ctypes.POINTER(wintypes.DWORD),
                         ctypes.POINTER(wintypes.DWORD), wintypes.LPWSTR, wintypes.DWORD]
    get_info.restype = wintypes.BOOL
    get_type = kernel.GetDriveTypeW
    get_type.argtypes = [wintypes.LPCWSTR]; get_type.restype = wintypes.UINT
    root = ctypes.create_unicode_buffer(32768)
    fs = ctypes.create_unicode_buffer(32)
    if (not get_root(str(_nearest_existing(path)), root, len(root))
            or get_type(root.value) not in (2, 3)
            or not get_info(root.value, None, 0, None, None, None, fs, len(fs))
            or fs.value.upper() != "NTFS"):
        raise DependencyError("请选择本机普通硬盘（NTFS 格式）上的文件夹，暂不支持网络共享盘或 U 盘常用格式（exFAT）。")


def validate_install_locations(config: AppConfig, target: str | Path, download_home: str | Path) -> tuple[Path, Path]:
    destination, cache = _path(target), _path(download_home)
    roots = (config.bundle_path, config.control_path, config.data_path, config.export_path)
    for path in (destination, cache):
        if path == Path(path.anchor) or any(_paths_overlap(path, root) for root in roots):
            raise DependencyError("工具安装目录和下载目录不能是磁盘根目录，也不能与应用目录、设置目录、工作数据目录或导出目录重叠。")
        _require_local_ntfs(path)
    if _paths_overlap(destination, cache):
        raise DependencyError("最终工具目录与下载目录必须分开，不能互相包含。")
    if destination.exists() and (not destination.is_dir() or any(destination.iterdir())):
        raise DependencyError("所选安装目录不是空目录，不会覆盖其中内容。请选择一个新的空目录；如果该目录已有可用工具，请直接选择已有程序。")
    if cache.exists() and not cache.is_dir():
        raise DependencyError("下载位置不是有效文件夹，请重新选择。")
    return destination, cache


def verify_input(path: Path, row: dict, cancel: threading.Event | None = None) -> None:
    if (not _regular(path) or path.stat().st_size != row["bytes"]
            or _sha_file(path, cancel) != row["sha256"]):
        raise DependencyError("安装文件的大小或完整性核对值不符（文件可能不完整或已损坏），不会启动安装。请重新获取完整安装包中的工具安装文件，或选择本机已有程序。")


class _HttpsRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, request, fp, code, message, headers, newurl):
        if not newurl.startswith("https://"):
            raise DependencyError("下载地址跳转到了不安全的非加密连接（非 HTTPS），已停止下载；请改用随包离线安装文件。")
        return super().redirect_request(request, fp, code, message, headers, newurl)


def _open_download(request):
    return urllib.request.build_opener(_HttpsRedirect()).open(request, timeout=10)


def _acquire_input_once(row: dict, work: Path, offline: str | None, cancel: threading.Event,
                  progress: Callable[[str], None]) -> Path:
    """Copy offline originals too: installation only reads the verified owned copy."""
    _cancelled(cancel)
    partial = work / (row["filename"] + ".part")
    final = work / row["filename"]
    deadline = time.monotonic() + row["download_timeout_seconds"]
    incoming = None
    try:
        if offline:
            source = _path(offline)
            verify_input(source, row, cancel)
            incoming = source.open("rb")
        else:
            progress("正在下载工具安装文件，过程中可随时取消。")
            request = urllib.request.Request(row["url"], headers={"User-Agent": "LDOS-native-dependencies/1", "Accept-Encoding": "identity"})
            incoming = _open_download(request)
            if not incoming.geturl().startswith("https://"):
                raise DependencyError("下载地址跳转到了不安全的非加密连接（非 HTTPS），已停止下载；请改用随包离线安装文件。")
        total = 0
        with incoming as source, partial.open("xb") as output:
            read_chunk = getattr(source, "read1", source.read)
            while True:
                _cancelled(cancel)
                if time.monotonic() > deadline:
                    raise DependencyError("下载或读取工具安装文件超时；可检查网络后重试，或改用随包离线安装文件。")
                chunk = read_chunk(BLOCK_SIZE)
                if not chunk:
                    break
                total += len(chunk)
                if total > row["bytes"]:
                    raise DependencyError("安装文件大小超出预期，文件可能异常，已停止获取且不会安装。")
                output.write(chunk)
                progress(f"正在获取工具安装文件：{total:,} / {row['bytes']:,} 字节")
            output.flush()
            os.fsync(output.fileno())
        incoming = None
        verify_input(partial, row, cancel)
        _cancelled(cancel)
        # work is an exclusive operation directory; no existing cache is replaced.
        if final.exists():
            raise DependencyError("本次临时下载文件已存在，为防冲突未覆盖，请重试。")
        partial.rename(final)
        return final
    except (OSError, urllib.error.URLError) as exc:
        raise DependencyError("获取工具安装文件失败（可能是网络中断或磁盘读写异常），原有工具设置未改变；可重试或改用随包离线安装文件。") from exc
    finally:
        if incoming is not None:
            incoming.close()


def acquire_input(row: dict, work: Path, offline: str | None, cancel: threading.Event,
                  progress: Callable[[str], None]) -> Path:
    if offline:
        return _acquire_input_once(row, work, offline, cancel, progress)
    urls = tuple(dict.fromkeys((*row.get("download_urls", ()), row["url"])))
    errors = []
    for index, url in enumerate(urls):
        if not isinstance(url, str) or not url.startswith("https://"):
            raise DependencyError("工具下载地址必须为加密连接（HTTPS），已停止下载。")
        attempt = work if len(urls) == 1 else work / f"source-{index}"
        if attempt != work:
            attempt.mkdir()
        progress(f"正在连接下载来源 {index + 1}/{len(urls)}……")
        try:
            return _acquire_input_once({**row, "url": url}, attempt, None, cancel, progress)
        except DependencyCancelled:
            raise
        except DependencyError as exc:
            errors.append(str(exc))
            progress(f"下载来源 {index + 1} 未完成，正在尝试后备来源。")
    raise DependencyError("所有下载来源均未成功：" + "；".join(errors) + "。请检查网络后重试，或将随包工具安装文件放入安装包的“工具安装包”目录后重新运行安装与修复。")


def msi_command(executable: str, archive: str, target: str, log: str) -> str:
    """Preserve the native-verified MSI property quoting, not list2cmdline's form."""
    values = []
    for value in (executable, archive, target, log):
        if (not ntpath.isabs(value) or not ntpath.splitdrive(value)[0] or value.startswith("\\\\")
                or any(c == '"' or ord(c) < 32 or ord(c) == 127 for c in value)):
            raise DependencyError("安装程序（MSI）使用的路径必须是完整本地路径，且不能包含引号或特殊控制字符。")
        normalized = ntpath.normpath(value)
        if normalized == ntpath.splitdrive(normalized)[0] + "\\":
            raise DependencyError("安装程序（MSI）的安装目录不能是磁盘根目录。")
        values.append(normalized)
    exe, msi, destination, logfile = values
    return f'"{exe}" /a "{msi}" /qn /norestart TARGETDIR="{destination}" /L*V "{logfile}"'


def _system_msiexec() -> Path:
    if os.name != "nt":
        raise DependencyError("LibreOffice 安装包（MSI）解压安装仅支持在 64 位 Windows 系统上运行。")
    import ctypes
    from ctypes import wintypes
    api = ctypes.WinDLL("kernel32", use_last_error=True).GetSystemDirectoryW
    api.argtypes = [wintypes.LPWSTR, wintypes.UINT]; api.restype = wintypes.UINT
    buffer = ctypes.create_unicode_buffer(32768)
    size = api(buffer, len(buffer))
    if not 0 < size < len(buffer):
        raise DependencyError("找不到系统自带的 Windows 安装服务（msiexec），无法自动安装；可改选本机已有程序。")
    return _path(Path(buffer.value) / "msiexec.exe")


def _run_native(executable: Path, command: str, *, work: Path, cancel: threading.Event,
                timeout: float, output_name: str) -> tuple[int, bytes]:
    """No shell. Suspend → assign kill-on-close Job → resume → bounded wait.

    Only this operation's child tree is signalled, never a global Office/MSI PID.
    An Installer service outside that tree is not claimed to be controllable;
    failed targets remain reserved and are never reused or recursively removed.
    """
    if os.name != "nt":
        raise DependencyError("本地转换工具的检查和安装仅支持在 Windows 系统上运行。")
    import ctypes
    import msvcrt
    from ctypes import wintypes as w
    if ctypes.sizeof(ctypes.c_void_p) != 8:
        raise DependencyError("需要使用随包提供的 64 位 Windows 运行环境。")
    _cancelled(cancel)
    if not _regular(executable):
        raise DependencyError("无法读取该工具程序文件，请重新选择完整的程序目录。")
    SIZE = ctypes.c_size_t

    class STARTUPINFO(ctypes.Structure):
        _fields_ = [("cb", w.DWORD), ("lpReserved", w.LPWSTR), ("lpDesktop", w.LPWSTR),
                    ("lpTitle", w.LPWSTR), ("dwX", w.DWORD), ("dwY", w.DWORD),
                    ("dwXSize", w.DWORD), ("dwYSize", w.DWORD), ("dwXCountChars", w.DWORD),
                    ("dwYCountChars", w.DWORD), ("dwFillAttribute", w.DWORD), ("dwFlags", w.DWORD),
                    ("wShowWindow", w.WORD), ("cbReserved2", w.WORD), ("lpReserved2", ctypes.c_void_p),
                    ("hStdInput", w.HANDLE), ("hStdOutput", w.HANDLE), ("hStdError", w.HANDLE)]

    class PROCESS_INFORMATION(ctypes.Structure):
        _fields_ = [("hProcess", w.HANDLE), ("hThread", w.HANDLE), ("dwProcessId", w.DWORD), ("dwThreadId", w.DWORD)]

    class BASIC_LIMIT(ctypes.Structure):
        _fields_ = [("PerProcessUserTimeLimit", ctypes.c_longlong), ("PerJobUserTimeLimit", ctypes.c_longlong),
                    ("LimitFlags", w.DWORD), ("MinimumWorkingSetSize", SIZE), ("MaximumWorkingSetSize", SIZE),
                    ("ActiveProcessLimit", w.DWORD), ("Affinity", SIZE), ("PriorityClass", w.DWORD), ("SchedulingClass", w.DWORD)]

    class IO_COUNTERS(ctypes.Structure):
        _fields_ = [(name, ctypes.c_ulonglong) for name in ("ReadOperationCount", "WriteOperationCount", "OtherOperationCount",
                                                          "ReadTransferCount", "WriteTransferCount", "OtherTransferCount")]

    class EXTENDED_LIMIT(ctypes.Structure):
        _fields_ = [("BasicLimitInformation", BASIC_LIMIT), ("IoInfo", IO_COUNTERS), ("ProcessMemoryLimit", SIZE),
                    ("JobMemoryLimit", SIZE), ("PeakProcessMemoryUsed", SIZE), ("PeakJobMemoryUsed", SIZE)]

    k = ctypes.WinDLL("kernel32", use_last_error=True)
    signatures = {
        "CreateJobObjectW": ([ctypes.c_void_p, w.LPCWSTR], w.HANDLE),
        "SetInformationJobObject": ([w.HANDLE, ctypes.c_int, ctypes.c_void_p, w.DWORD], w.BOOL),
        "AssignProcessToJobObject": ([w.HANDLE, w.HANDLE], w.BOOL),
        "TerminateJobObject": ([w.HANDLE, w.UINT], w.BOOL),
        "TerminateProcess": ([w.HANDLE, w.UINT], w.BOOL),
        "ResumeThread": ([w.HANDLE], w.DWORD),
        "WaitForSingleObject": ([w.HANDLE, w.DWORD], w.DWORD),
        "GetExitCodeProcess": ([w.HANDLE, ctypes.POINTER(w.DWORD)], w.BOOL),
        "CloseHandle": ([w.HANDLE], w.BOOL),
        "CreateProcessW": ([w.LPCWSTR, w.LPWSTR, ctypes.c_void_p, ctypes.c_void_p, w.BOOL,
                            w.DWORD, ctypes.c_void_p, w.LPCWSTR, ctypes.POINTER(STARTUPINFO),
                            ctypes.POINTER(PROCESS_INFORMATION)], w.BOOL),
    }
    for name, (args, result) in signatures.items():
        fn = getattr(k, name); fn.argtypes = args; fn.restype = result
    job = k.CreateJobObjectW(None, None)
    if not job:
        raise DependencyError("系统无法为本次工具安装建立安全运行限制，未启动安装；请检查电脑安全策略，或改选已有程序。")
    proc = PROCESS_INFORMATION()
    output = work / output_name
    try:
        limits = EXTENDED_LIMIT()
        limits.BasicLimitInformation.LimitFlags = 0x2000  # JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
        if not k.SetInformationJobObject(job, 9, ctypes.byref(limits), ctypes.sizeof(limits)):
            raise DependencyError("当前电脑的安全策略不允许按受控方式启动安装程序，未启动安装；请联系维护人员或改选已有程序。")
        temporary = work / "temp"
        temporary.mkdir(exist_ok=True)
        environment = dict(os.environ, TEMP=str(temporary), TMP=str(temporary))
        env_block = ctypes.create_unicode_buffer("\0".join(f"{key}={value}" for key, value in
                                                         sorted(environment.items(), key=lambda item: item[0].upper())) + "\0\0")
        with output.open("xb") as stdout, open(os.devnull, "rb") as stdin:
            os.set_inheritable(stdout.fileno(), True); os.set_inheritable(stdin.fileno(), True)
            startup = STARTUPINFO(); startup.cb = ctypes.sizeof(startup); startup.dwFlags = 0x100
            startup.hStdInput = msvcrt.get_osfhandle(stdin.fileno())
            startup.hStdOutput = startup.hStdError = msvcrt.get_osfhandle(stdout.fileno())
            try:
                created = k.CreateProcessW(str(executable), ctypes.create_unicode_buffer(command), None, None, True,
                                           0x4 | 0x400 | 0x08000000, env_block, str(work),
                                           ctypes.byref(startup), ctypes.byref(proc))
            finally:
                os.set_inheritable(stdout.fileno(), False); os.set_inheritable(stdin.fileno(), False)
            if not created:
                raise DependencyError(f"无法启动该工具程序（系统错误码 {ctypes.get_last_error()}）；请检查工具是否完整安装，或查看电脑安全软件是否拦截。")
            if not k.AssignProcessToJobObject(job, proc.hProcess):
                k.TerminateProcess(proc.hProcess, 1)
                raise DependencyError("系统无法将安装程序纳入安全管理，已立即中止启动；请检查电脑安全策略，或改选已有程序。")
            if k.ResumeThread(proc.hThread) == 0xFFFFFFFF:
                raise DependencyError("转换工具程序未能正常启动，请重试或重新运行安装与修复。")
            deadline = time.monotonic() + timeout
            while True:
                _cancelled(cancel)
                if time.monotonic() > deadline:
                    raise DependencyError("工具运行或安装超时，已自动中止本次操作；已生成的部分目录已保留。请改选新的空目录重试，或选择已有程序。")
                wait = k.WaitForSingleObject(proc.hProcess, 100)
                if wait == 0:
                    break
                if wait != 258:
                    raise DependencyError("无法确认本次工具程序的运行状态，已保留当前目录且未保存工具设置。")
                if output.stat().st_size > BLOCK_SIZE:
                    raise DependencyError("检查工具版本时返回的输出内容异常过大，已停止检查。")
            code = w.DWORD()
            if not k.GetExitCodeProcess(proc.hProcess, ctypes.byref(code)):
                raise DependencyError("无法确认工具程序的结束状态，未保存工具设置。")
        with output.open("rb") as stream:
            return int(code.value), stream.read(65536)
    finally:
        # On error, cancel, timeout or Python exception, closing our only Job
        # handle kills the owned tree. OS process teardown also closes it.
        k.CloseHandle(job)
        if proc.hProcess:
            k.WaitForSingleObject(proc.hProcess, 10000)
            k.CloseHandle(proc.hProcess)
        if proc.hThread:
            k.CloseHandle(proc.hThread)


# Only our MSI administrative call shares these process-global MSI UI settings.
# Busy means reject, not queue. Fixed-MSI rollback gets a separate 600-second
# confirmation window, on the same scale as its existing installation timeout.
# This is not the short probe/Job stop allowance; IDCANCEL is not deferred.
_MSI_SCOPE = threading.Lock()
_MSI_ACTIVE = None
_MSI_CANCEL_GRACE_SECONDS = 600.0
_MSI_CALLBACK_FILTER = (1 << 9) | (1 << 10)  # ACTIONDATA | PROGRESS


@dataclass
class _MsiAdminRun:
    finished: threading.Event = field(default_factory=threading.Event)
    state_lock: threading.Lock = field(default_factory=threading.Lock)
    started: bool = False
    native_returned: bool = False
    code: int | None = None
    reason: str | None = None
    requested_at: float | None = None
    cancel_delivered: bool = False
    callback_error: bool = False
    overdue: bool = False
    error: str | None = None
    restored: bool = False
    keepalive: object = None
    operation: object = None
    thread: threading.Thread | None = None

    def request_stop(self, reason: str, now: float) -> None:
        with self.state_lock:
            if self.reason is None:
                self.requested_at = now
                self.reason = reason  # Publish the timestamp before the reason.


class _MsiStopUnconfirmed(DependencyError):
    """Bounded supervisor ended, NOT the native operation or its reservation."""
    def __init__(self, run: _MsiAdminRun):
        prefix = "LibreOffice 安装程序（MSI）等待停止已超时" if run.overdue else "LibreOffice 安装程序（MSI）尚未确认结束"
        super().__init__(prefix + "；当前操作仍锁定，未保存工具设置。请先保留应用、安装目录和日志，不要重装或删除该目录。")
        self.run = run


def _load_msi_api():
    """The only new OS boundary; no DLL/code is loaded at module import time."""
    if os.name != "nt":
        raise DependencyError("LibreOffice 安装包（MSI）解压安装仅支持在 64 位 Windows 系统上运行。")
    import ctypes
    from ctypes import wintypes as w
    if ctypes.sizeof(ctypes.c_void_p) != 8:
        raise DependencyError("需要使用随包提供的 64 位 Windows 运行环境。")
    api = ctypes.WinDLL("msi.dll", winmode=0x800)  # LOAD_LIBRARY_SEARCH_SYSTEM32
    callback_type = ctypes.WINFUNCTYPE(ctypes.c_int, ctypes.c_void_p, w.UINT, w.LPCWSTR)
    signatures = {
        "MsiSetInternalUI": ([w.UINT, ctypes.POINTER(w.HWND)], w.UINT),
        # Keep previous handler as a pointer, including NULL; never truncate x64.
        "MsiSetExternalUIW": ([ctypes.c_void_p, w.DWORD, ctypes.c_void_p], ctypes.c_void_p),
        "MsiEnableLogW": ([w.DWORD, w.LPCWSTR, w.DWORD], w.UINT),
        "MsiInstallProductW": ([w.LPCWSTR, w.LPCWSTR], w.UINT),
    }
    for name, (arguments, result) in signatures.items():
        function = getattr(api, name)
        function.argtypes, function.restype = arguments, result
    return api, callback_type


# Persisted MSI_ADMIN_RESULT.json error display mapping: keep baseline strings on disk,
# translate to plain user wording only when raising to the UI.
_MSI_ERROR_DISPLAY = {
    "无法设定静默 MSI 界面；未启动安装。": "无法将 LibreOffice 安装程序（MSI）设为静默模式，未启动安装。",
    "无法开启本次 MSI 日志；未启动安装。": "无法创建本次 LibreOffice 安装日志，未启动安装。",
    "MSI 原生调用异常；不把线程退出当成安装器已结束。请保留目录与日志。": "调用 LibreOffice 安装程序（MSI）时发生异常，无法确认安装是否已彻底结束；请保留当前目录和日志，联系维护人员排查。",
    "MSI 已结束，但进程 MSI 设置恢复未确认；不绑定、不允许新的 MSI 操作。": "LibreOffice 安装程序（MSI）已结束，但无法确认系统安装环境设置是否已恢复；本次不会保存工具设置，且重启应用前不再允许发起新的 MSI 安装。",
}


def _display_msi_error(message: str) -> str:
    return _MSI_ERROR_DISPLAY.get(message, message)


def _run_msi_admin(archive: Path, target: Path, *, work: Path, cancel: threading.Event,
                   timeout: float, progress: Callable[[str], None]) -> int:
    """Cancel the installation, not msiexec's client tree; no /i or service kill.

    The finite supervisor requests IDCANCEL through the native callback and waits
    at most 600 seconds from the first stop request for rollback confirmation.
    Repeated callbacks do not extend that window. If Windows does not return,
    retain the operation AND MSI scope rather than call it cancelled or block a
    Python join forever. The still-owned native call may finish later; it cannot
    resume CRT/probe/binding. A native API hang is not a successful cancellation.
    """
    import ctypes
    global _MSI_ACTIVE
    _cancelled(cancel)
    archive, target, work = _path(archive), _path(target), _path(work)
    if not _regular(archive) or not work.is_dir():
        raise DependencyError("LibreOffice 安装文件（MSI）或临时工作目录无法读取，未启动安装。")
    if not 0 < timeout < float("inf"):
        raise DependencyError("安装超时限制设置无效，未启动安装。")
    api, callback_type = _load_msi_api()
    run = _MsiAdminRun()
    deadline = time.monotonic() + timeout
    properties = f'ACTION=ADMIN TARGETDIR="{target}" REBOOT=ReallySuppress'

    def handler(context, message_type, message):
        # Do not parse/copy native message text into UI or a Provider record.
        # Only these documented no-button messages accept IDCANCEL unambiguously.
        kind = message_type & 0xFF000000
        if kind not in (0x09000000, 0x0A000000):
            return 0
        try:
            now = time.monotonic()
            if cancel.is_set():
                run.request_stop("cancel", now)
            elif now >= deadline:
                run.request_stop("timeout", now)
            if run.reason is not None:
                run.cancel_delivered = True
                return 2  # IDCANCEL, sent to this installation's engine.
            return 1  # IDOK
        except BaseException:
            # A Python exception must never escape a ctypes callback as an
            # undefined integer or an ignored cancellation request.
            run.callback_error = True
            run.cancel_delivered = True
            return 2

    def install() -> None:
        previous_ui = None
        previous_handler = None
        external_set = log_set = False
        owner = ctypes.c_void_p()
        try:
            callback = callback_type(handler)
            run.keepalive = (api, callback)  # Also retained if a native return is unknown.
            previous_ui = api.MsiSetInternalUI(2, ctypes.byref(owner))  # NONE, not UACONLY
            if previous_ui == 0:
                raise DependencyError("无法设定静默 MSI 界面；未启动安装。")
            previous_handler = api.MsiSetExternalUIW(callback, _MSI_CALLBACK_FILTER, None)
            external_set = True
            log = work / "MSI_ADMIN.log"
            # work is exclusive. Do not let MsiEnableLog overwrite an old log.
            with log.open("xb"):
                pass
            if api.MsiEnableLogW(0x1FDF, str(log), 2) != 0:  # standard + verbose (no external-only FILESINUSE), flush
                raise DependencyError("无法开启本次 MSI 日志；未启动安装。")
            log_set = True
            if cancel.is_set():
                run.request_stop("cancel", time.monotonic())
            elif time.monotonic() >= deadline:
                run.request_stop("timeout", time.monotonic())
            if run.reason is None:
                run.started = True
                run.code = int(api.MsiInstallProductW(str(archive), properties))
                run.native_returned = True
                # The return itself must meet the stop allowance, even when it
                # wins the race with the supervisor's next 50 ms observation.
                if (run.requested_at is not None
                        and time.monotonic() - run.requested_at >= _MSI_CANCEL_GRACE_SECONDS):
                    run.overdue = True
        except DependencyError as exc:
            run.error = str(exc)
        except BaseException:
            run.error = "MSI 原生调用异常；不把线程退出当成安装器已结束。请保留目录与日志。"
            run.request_stop("native-error", time.monotonic())
        finally:
            ended = not run.started or run.native_returned
            if ended:
                # Restore only after the synchronous install call has returned.
                # Each restoration is attempted even if another one fails.
                failures = []
                if external_set:
                    try:
                        api.MsiSetExternalUIW(previous_handler, 0, None)
                    except BaseException:
                        failures.append("external-ui")
                if log_set:
                    try:
                        if api.MsiEnableLogW(0, None, 0) != 0:
                            failures.append("log")
                    except BaseException:
                        failures.append("log")
                if previous_ui:
                    try:
                        if api.MsiSetInternalUI(previous_ui, ctypes.byref(owner)) == 0:
                            failures.append("internal-ui")
                    except BaseException:
                        failures.append("internal-ui")
                run.restored = not failures
                if failures:
                    run.error = "MSI 已结束，但进程 MSI 设置恢复未确认；不绑定、不允许新的 MSI 操作。"
            try:
                with (work / "MSI_ADMIN_RESULT.json").open("xb") as output:
                    output.write(_json_bytes({"action": "ADMIN", "native_started": run.started,
                        "native_returned": run.native_returned, "native_code": run.code,
                        "stop_reason": run.reason, "idcancel_sent": run.cancel_delivered,
                        "callback_error": run.callback_error, "stop_budget_exceeded": run.overdue,
                        "settings_restored": run.restored, "error": run.error}))
                    output.flush()
                    os.fsync(output.fileno())
            except (OSError, ValueError):
                run.error = "未能保存本次安装结果记录，工具设置未更新；请保留安装日志以便排查。"
            finally:
                if ended and run.restored:
                    # Normal completion/rejection releases only our process scope.
                    # An uncertain live native call retains its callback and scope.
                    _MSI_SCOPE.release()
                run.finished.set()
                if run.operation is not None:
                    _refresh_msi_stop(run.operation)

    if not _MSI_SCOPE.acquire(blocking=False):
        raise DependencyError("当前应用已有正在进行的 LibreOffice（MSI）安装，或上次取消尚未确认结束；为避免冲突不会同时安装，请等待原操作结束或检查日志后重试。")
    _MSI_ACTIVE = run
    try:
        run.thread = threading.Thread(target=install, name="ldos-msi-admin", daemon=False)
        run.thread.start()
    except BaseException:
        if run.thread is not None and run.thread.ident is not None:
            run.request_stop("supervisor-error", time.monotonic())
            raise _MsiStopUnconfirmed(run) from None
        _MSI_ACTIVE = None
        _MSI_SCOPE.release()
        raise
    # No additional install queue, and no unbounded Event.wait()/Thread.join().
    try:
        announced = False
        while not run.finished.wait(0.05):
            now = time.monotonic()
            if cancel.is_set():
                run.request_stop("cancel", now)
            elif now >= deadline or run.callback_error:
                run.request_stop("callback-error" if run.callback_error else "timeout", now)
            if run.reason is not None:
                if not announced:
                    announced = True
                    try:
                        progress("正在请求停止本次 LibreOffice 安装（MSI）并等待其彻底结束；取消完成前不会保存工具设置。")
                    except BaseException:
                        run.callback_error = True
                if now - run.requested_at >= _MSI_CANCEL_GRACE_SECONDS:
                    run.overdue = True
                    raise _MsiStopUnconfirmed(run)
    except _MsiStopUnconfirmed:
        raise
    except BaseException:
        run.request_stop("supervisor-error", time.monotonic())
        run.callback_error = True
        raise _MsiStopUnconfirmed(run) from None
    if run.started and not run.native_returned:
        # An FFI exception is not proof that the server stopped. Keep ownership.
        raise _MsiStopUnconfirmed(run)
    if run.error:
        raise DependencyError(_display_msi_error(run.error))
    if run.overdue:
        raise DependencyError(f"LibreOffice 安装程序（MSI）未在规定时间内响应停止，现已结束（返回码 {run.code}）；本次未按取消成功处理，未保存工具设置。")
    if run.callback_error:
        raise DependencyError(f"LibreOffice 安装进度回调异常，本次安装已结束（返回码 {run.code}），未保存工具设置。")
    if run.reason == "timeout":
        if not run.started:
            raise DependencyError("LibreOffice 安装（MSI）在启动前已超时，未启动安装，原有工具设置未改变。")
        raise DependencyError(f"LibreOffice 安装包（MSI）解压安装超时，程序已退出（返回码 {run.code}）；未保存工具设置，目录和日志已保留。")
    if run.code == 1602:
        raise DependencyCancelled("本次 LibreOffice 安装（MSI）已确认取消并结束（返回码 1602）。原有工具设置未改变；目录和日志已保留，重试请选择新的空目录。")
    if run.reason == "cancel" or cancel.is_set():
        if not run.started:
            raise DependencyCancelled("已在 LibreOffice 安装（MSI）开始前取消；原有工具设置未改变，目录和安装文件已保留。")
        raise DependencyError(f"已发送取消请求，但 LibreOffice 安装程序（MSI）未返回取消确认（返回码 {run.code}）；为确保安全未按成功处理，未保存工具设置。")
    # A silent/blocked native call may return after the deadline without sending
    # any callback. Even a late zero is not promoted to a timely installation.
    if time.monotonic() >= deadline:
        raise DependencyError(f"LibreOffice 安装程序（MSI）超时后才结束（返回码 {run.code}）；未保存工具设置。")
    return run.code


def _refresh_msi_stop(op) -> None:
    """Nonblocking UI/entry reconciliation; an overdue install never resumes."""
    run = op.msi_pending
    if run is not None and run.finished.is_set() and (not run.started or run.native_returned):
        prefix = "LibreOffice 安装（MSI）未在规定时间内确认停止" if run.overdue else "LibreOffice 安装（MSI）监控异常"
        op.error = (f"{prefix}，现已结束（返回码 {run.code}）。"
                    "本次仍按未完成处理，未保存工具设置；请保留目录与日志，可交给维护人员排查。")
        op.msi_pending = None
        op.done.set()


def probe_program(tool: str, executable: str | Path, work: Path, cancel: threading.Event) -> str:
    path = _path(executable)
    if tool not in TOOLS or not _regular(path):
        raise DependencyError("请选择完整安装目录中的有效转换程序（LibreOffice 的 soffice.com / soffice.exe，或 PDF 转图工具的 pdftoppm.exe）。")
    args = [str(path)]
    if tool == "libreoffice":
        args.extend(["-env:UserInstallation=" + (work / "version-profile").as_uri(), "--version"])
        pattern = rb"LibreOffice\s+(\d+(?:\.\d+){1,3})"
    else:
        args.append("-v")
        pattern = rb"pdftoppm version\s+(\d+(?:\.\d+){1,3})"
    code, output = _run_native(path, subprocess.list2cmdline(args), work=work, cancel=cancel,
                               timeout=20, output_name=f"{tool}-version.log")
    match = re.search(pattern, output)
    if code != 0 or match is None:
        raise DependencyError(f"所选工具（{tool}）未能正常启动检查（退出码 {code}），文件存在但无法正常运行；请确认程序目录完整后重新选择。")
    return match.group(1).decode("ascii")


def _verify_crt(path: Path, item: dict, cancel: threading.Event) -> None:
    verify_input(path, item, cancel)
    with path.open("rb") as stream:
        if stream.read(2) != b"MZ":
            raise DependencyError("LibreOffice 配套运行库文件损坏（不是有效的 64 位程序文件），无法继续安装。")
        stream.seek(0x3C)
        header = stream.read(4)
        if len(header) != 4:
            raise DependencyError("LibreOffice 配套运行库文件头不完整，文件可能已损坏，无法继续安装。")
        offset = struct.unpack("<I", header)[0]
        if offset > path.stat().st_size - 6:
            raise DependencyError("LibreOffice 配套运行库文件结构异常，无法继续安装。")
        stream.seek(offset)
        if stream.read(6) != b"PE\0\0\x64\x86":
            raise DependencyError("LibreOffice 配套运行库不是 64 位版本，无法在当前环境使用。")


def project_crt(target: Path, row: dict, cancel: threading.Event) -> None:
    for item in row["crt_projection"]:
        _cancelled(cancel)
        source, destination = target / item["path"], target / item["destination"]
        _verify_crt(source, item, cancel)
        if _has_indirect_component(destination):
            raise DependencyError("LibreOffice 配套运行库的目标位置包含快捷方式或链接，已保留原目录，未覆盖文件。")
        if destination.exists():
            # A matching member from this same fixed extraction is harmless;
            # an unexpected one is never replaced, even inside an owned target.
            _verify_crt(destination, item, cancel)
        else:
            with source.open("rb") as incoming, destination.open("xb") as output:
                shutil.copyfileobj(incoming, output, BLOCK_SIZE)
            _verify_crt(destination, item, cancel)


def extract_poppler(archive: Path, target: Path, row: dict, cancel: threading.Event,
                    progress: Callable[[str], None]) -> None:
    """Full fixed ZIP only. No filtering out DLLs, data, or licenses."""
    verify_input(archive, row, cancel)
    deadline = time.monotonic() + row["installation_timeout_seconds"]
    try:
        with ZipFile(archive) as source:
            members = source.infolist()
            if (len(members) != row["archive_member_count"]
                    or sum(not item.is_dir() for item in members) != row["file_count"]
                    or sum(item.file_size for item in members) != row["uncompressed_bytes"]):
                raise DependencyError("PDF 转图工具（Poppler）压缩包的文件数量或大小与预期不符，文件可能不完整，未继续解压。")
            names: dict[str, tuple[str, bool]] = {}
            for item in members:
                # ZipInfo.filename may already have normalized Windows separators.
                original = item.orig_filename
                _relative(original[:-1] if original.endswith("/") else original)
                name = _relative(item.filename[:-1] if item.is_dir() else item.filename)
                mode = item.external_attr >> 16
                if stat.S_IFMT(mode) not in (0, stat.S_IFREG, stat.S_IFDIR) or item.flag_bits & 1:
                    raise DependencyError("PDF 转图工具（Poppler）压缩包中包含链接、加密或特殊文件，已停止解压。")
                if name.casefold() in names:
                    raise DependencyError("PDF 转图工具（Poppler）压缩包中包含重复或重名文件，已停止解压。")
                names[name.casefold()] = (name, item.is_dir())
            directory_spelling: dict[str, str] = {}
            for folded, (name, _) in names.items():
                for parent in PurePosixPath(name).parents:
                    if str(parent) == ".":
                        continue
                    key = str(parent).casefold()
                    previous = directory_spelling.setdefault(key, str(parent))
                    if previous != str(parent):
                        raise DependencyError("PDF 转图工具（Poppler）压缩包中的目录名称存在冲突，已停止解压。")
                    found = names.get(key)
                    if found and (not found[1] or found[0] != str(parent)):
                        raise DependencyError("PDF 转图工具（Poppler）压缩包中的文件与目录名称冲突，已停止解压。")
            total = 0
            for index, item in enumerate(members):
                _cancelled(cancel)
                if time.monotonic() > deadline:
                    raise DependencyError("PDF 转图工具（Poppler）解压超时；已保留部分解压目录，请改选新的空目录重试。")
                path = target / item.filename.rstrip("/")
                if _has_indirect_component(path):
                    raise DependencyError("PDF 转图工具（Poppler）解压目标目录中出现链接路径，已停止解压。")
                if item.is_dir():
                    path.mkdir(parents=True, exist_ok=True)
                    continue
                path.parent.mkdir(parents=True, exist_ok=True)
                actual = 0
                with source.open(item) as incoming, path.open("xb") as output:
                    while chunk := incoming.read(BLOCK_SIZE):
                        _cancelled(cancel)
                        if time.monotonic() > deadline:
                            raise DependencyError("PDF 转图工具（Poppler）解压超时，已保留部分解压目录。")
                        actual += len(chunk); total += len(chunk)
                        if actual > item.file_size or total > row["uncompressed_bytes"]:
                            raise DependencyError("PDF 转图工具（Poppler）解压后的文件大小超出预期，已停止解压。")
                        output.write(chunk)
                if actual != item.file_size:
                    raise DependencyError("PDF 转图工具（Poppler）压缩包中有文件不完整，已停止解压。")
                progress(f"正在解压 PDF 转图工具（Poppler）：{index + 1}/{len(members)}")
            if total != row["uncompressed_bytes"]:
                raise DependencyError("PDF 转图工具（Poppler）解压后的总大小与预期不符，已停止安装。")
    except (BadZipFile, OSError, RuntimeError) as exc:
        raise DependencyError("PDF 转图工具（Poppler）解压失败，未保存工具设置，部分目录已保留。请改选新的空目录重试，或选择已有程序。") from exc
    executable = target / row["executable_relative_path"]
    if not _regular(executable) or _sha_file(executable, cancel) != row["executable_sha256"]:
        raise DependencyError("解压后的 PDF 转图工具（Poppler）主程序完整性核对不符，未保存工具设置。")


def _new_work(parent: Path) -> Path:
    if _has_indirect_component(parent):
        raise DependencyError("安装使用的临时目录包含快捷方式或链接，无法继续。")
    parent.mkdir(parents=True, exist_ok=True)
    return Path(tempfile.mkdtemp(prefix="ldos-dependency-", dir=parent))


@dataclass
class DependencyOperation:
    """One finite in-process operation. No queue, daemon, auto-retry or auto-bind."""
    tool: str
    kind: str
    expected_identity: str
    cancel: threading.Event = field(default_factory=threading.Event)
    done: threading.Event = field(default_factory=threading.Event)
    message: str = "已确认，准备执行。"
    result: dict | None = None
    error: str | None = None
    target: str | None = None
    work: str | None = None
    thread: threading.Thread | None = None
    bind_requested: bool = True
    save_attempted: bool = False
    saved: bool = False
    save_error: str | None = None
    msi_pending: _MsiAdminRun | None = None

    def progress(self, message: str) -> None:
        self.message = message


_OPERATIONS: dict[str, DependencyOperation] = {}
_OPERATIONS_LOCK = threading.Lock()


def current_operation(config: AppConfig) -> DependencyOperation | None:
    with _OPERATIONS_LOCK:
        op = _OPERATIONS.get(str(config.control_path))
        if op is not None:
            _refresh_msi_stop(op)
        return op


def _perform_install(config: AppConfig, op: DependencyOperation, *, target: str,
                     download_home: str, offline: str | None) -> dict:
    row = load_inputs()[op.tool]
    destination, cache = validate_install_locations(config, target, download_home)
    if (shutil.disk_usage(_nearest_existing(destination)).free < row["minimum_preparation_free_bytes"]
            or shutil.disk_usage(_nearest_existing(cache)).free < row["bytes"] * 2):
        raise DependencyError("所选目录所在磁盘可用空间不足，请清理空间或换选其他目录（应用不会自动改存到 C 盘）。")
    work = _new_work(cache); op.work = str(work); op.target = str(destination)
    archive = acquire_input(row, work, offline, op.cancel, op.progress)
    _cancelled(op.cancel)
    # Revalidate after the slow transfer, before claiming or writing any target.
    validate_install_locations(config, target, download_home)
    destination.mkdir(parents=True, exist_ok=True)
    marker = destination / ".ldos-dependency-install.json"
    with marker.open("xb") as output:
        output.write(_json_bytes({"tool": op.tool, "input_sha256": row["sha256"], "work": str(work),
                                  "status": "reserved-not-a-success-receipt"}))
    if set(destination.iterdir()) != {marker}:
        raise DependencyError("目标目录在准备期间发生变化；不覆盖其中内容。")
    op.progress("正在将工具安装到所选目录，过程中可取消；如安装未完成，该目录会保留且不会自动删除或复用。")
    if op.tool == "libreoffice":
        code = _run_msi_admin(archive, destination, work=work, cancel=op.cancel,
                               timeout=row["installation_timeout_seconds"], progress=op.progress)
        if code != 0:
            raise DependencyError(f"LibreOffice 解压安装未完成（退出码 {code}）。原有的 Office 和工具设置未改动；请查看安装日志，或改选已有程序。")
        project_crt(destination, row, op.cancel)
    else:
        extract_poppler(archive, destination, row, op.cancel, op.progress)
    for name in row["license_files"]:
        path = destination / name
        if not _regular(path) or path.stat().st_size == 0:
            raise DependencyError("安装目录缺少必需的软件许可说明文件，目录已保留，未认定为安装完成。")
    _cancelled(op.cancel)
    installed = destination / row["executable_relative_path"]
    op.progress("文件已准备就绪，正在检查工具能否正常启动；稍后将进行实际文件转换检查。")
    version = probe_program(op.tool, installed, work, op.cancel)
    expected_version = row["version"].split("-")[0]
    if version != expected_version:
        raise DependencyError("安装后的工具版本号与随包要求不一致，未保存工具设置。")
    return {"executable": str(installed), "version": version, "source": "fixed-input",
            "install_root": str(destination), "input_sha256": row["sha256"]}


def _probe_candidates(tool: str, explicit: str | None, environment: Mapping[str, str]) -> tuple[Path, ...]:
    if explicit:
        return (_path(explicit),)
    first = _discover(tool, environment)
    # Explicit environment choices are authoritative even when broken.
    if tool == "libreoffice" and any(environment.get(key, "").strip() for key in ("SOFFICE_PATH", "LIBREOFFICE_PATH")):
        if first is None:
            raise DependencyError("环境变量指定的 Office 路径无效；请在设置中明确选择程序，应用不会自动改用其他位置的版本。")
        return (Path(first),)
    candidates = [Path(first)] if first else []
    if tool == "libreoffice":
        for name in ("soffice.com", "soffice.exe", "soffice", "libreoffice"):
            found = shutil.which(name, path=environment.get("PATH", ""))
            if found:
                candidates.append(Path(found))
        for key in ("ProgramW6432", "ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA"):
            root = environment.get(key)
            if root:
                base = Path(root) / ("Programs/LibreOffice" if key == "LOCALAPPDATA" else "LibreOffice") / "program"
                candidates.extend(base / name for name in ("soffice.com", "soffice.exe"))
    elif tool == "pdftoppm":
        candidates.extend(_pdftoppm_candidates(environment))
    return tuple(dict.fromkeys(path for path in candidates if _regular(path)))


def start_operation(config: AppConfig, *, tool: str, kind: str, expected_identity: str,
                    executable: str | None = None, target: str | None = None,
                    download_home: str | None = None, offline: str | None = None,
                    bind_requested: bool = True) -> DependencyOperation:
    """Called once from an idle desktop cycle. Never holds/re-enters its lifecycle lock."""
    if tool not in TOOLS or kind not in {"install", "probe"}:
        raise DependencyError("不支持的工具操作类型。")
    if read_bindings(config).identity != expected_identity:
        raise DependencyError("工具设置已发生变化，请刷新页面后重新确认。")
    if kind == "install":
        if not target or not download_home:
            raise DependencyError("请明确填写最终工具目录和下载目录，确认后才开始。")
        validate_install_locations(config, target, download_home)
    else:
        saved = read_bindings(config)
        if not executable and saved.error:
            raise DependencyError(saved.error)
    op = DependencyOperation(tool, kind, expected_identity, target=target, bind_requested=bind_requested)

    def perform() -> None:
        try:
            _cancelled(op.cancel)
            if kind == "install":
                result = _perform_install(config, op, target=target, download_home=download_home, offline=offline)
            else:
                candidates = _probe_candidates(tool, executable, os.environ)
                if not candidates:
                    raise DependencyError("未找到可用的转换工具程序。请指定已有程序路径，或重新运行“安装与修复”自动准备工具。")
                work = _new_work(config.control_path / "runtime-cache" / "dependency-probes")
                op.work = str(work)
                result = None
                for index, candidate in enumerate(candidates):
                    probe_work = work / str(index); probe_work.mkdir()
                    try:
                        version = probe_program(tool, candidate, probe_work, op.cancel)
                        result = {"executable": str(candidate), "version": version, "source": "existing",
                                  "install_root": None, "input_sha256": None}
                        break
                    except DependencyCancelled:
                        raise
                    except DependencyError:
                        if executable:
                            raise
                if result is None:
                    raise DependencyError("找到的转换工具程序均未能正常启动检查；请选择完整安装目录，或重新安装转换工具。")
            _cancelled(op.cancel)
            op.result = result
            op.progress("程序检查通过，正在保存设置。")
            if kind == "install":
                _cleanup_successful_download(op, Path(download_home))
        except _MsiStopUnconfirmed as exc:
            op.msi_pending = exc.run
            op.progress(str(exc))
            exc.run.operation = op
            # Cover completion both before and after attaching the operation.
            # Native completion also sets done for the existing UI fragment.
            _refresh_msi_stop(op)
        except DependencyError as exc:
            op.error = str(exc)
        except Exception:
            op.error = "转换工具配置未完成（可能是文件损坏、权限不足或磁盘异常）。原有工具设置未改变，目录和日志已保留，可改选已有程序或重试。"
        finally:
            if op.msi_pending is None:
                op.done.set()

    with _OPERATIONS_LOCK:
        previous = _OPERATIONS.get(str(config.control_path))
        if previous is not None:
            _refresh_msi_stop(previous)
        if previous is not None and not previous.done.is_set():
            raise DependencyError("当前已有一项转换工具配置正在进行中，请等待完成或先取消，不能同时操作。")
        _OPERATIONS[str(config.control_path)] = op
        op.thread = threading.Thread(target=perform, name="ldos-native-dependency", daemon=False)
        try:
            op.thread.start()
        except BaseException:
            _OPERATIONS.pop(str(config.control_path), None)
            raise
    return op


def _cleanup_successful_download(op: DependencyOperation, download_home: Path) -> None:
    """Remove this successful operation's disposable download only.

    Never clean the chosen install parent or an unconfirmed MSI operation.
    Failed/cancelled operations retain the evidence needed to diagnose them.
    """
    if not op.work or op.msi_pending is not None:
        return
    try:
        work = _path(op.work)
        parent = _path(download_home)
        if work.parent != parent or not work.name.startswith("ldos-dependency-"):
            return
        if not work.is_dir() or work.resolve().parent != parent.resolve():
            return
        shutil.rmtree(work)
        op.work = None
    except (OSError, DependencyError):
        pass  # A completed, validated install remains usable if Temp is locked.


def commit_operation(config: AppConfig, op: DependencyOperation) -> Bindings:
    """Caller rechecks idle state and owns the normal lifecycle lock."""
    if not op.done.is_set() or op.error or op.result is None or op.cancel.is_set():
        raise DependencyError("本次工具配置尚未成功或已取消，不能保存工具设置。")
    if not _regular(Path(op.result["executable"])):
        raise DependencyError("已检查通过的工具程序位置已变动，请重新选择程序路径，无需重装。")
    previous = read_bindings(config)
    if previous.error:
        raise DependencyError("原有的工具设置文件已损坏，应用不会自动清除其他记录；请先手动清除损坏的设置，再重新选择已安装的程序。")
    records = {**previous.records, op.tool: dict(op.result)}
    return save_bindings(config, records, expected_identity=op.expected_identity)
