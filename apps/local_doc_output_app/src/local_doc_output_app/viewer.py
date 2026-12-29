"""Resource-bounded preview and content-bound, contained /APP-EXPORT copy-out."""

from __future__ import annotations

import csv
import hashlib
import io
import json
import ntpath
import os
import re
import stat
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Iterable
from zipfile import BadZipFile, ZipFile

MAX_PREVIEW_BYTES = 2 * 1024 * 1024
MAX_STRUCTURED_PREVIEW_BYTES = 16 * 1024 * 1024
MAX_TEXT_CHARACTERS = 120_000
MAX_TABLE_ROWS = 80
MAX_TABLE_COLUMNS = 30
EXPORT_RECEIPT_SCHEMA = "ldos-app-export-receipt:v1"
_WORKSPACE_ID = re.compile(r"[A-Za-z0-9][A-Za-z0-9._-]{0,127}\Z")
_WINDOWS_RESERVED = frozenset(
    {"con", "prn", "aux", "nul"}
    | {f"com{number}" for number in range(1, 10)}
    | {f"lpt{number}" for number in range(1, 10)}
)


class ViewerError(RuntimeError):
    """An artifact is unsafe or unsupported for preview/export."""


@dataclass(frozen=True, slots=True)
class ArtifactPreview:
    path: str
    kind: str
    title: str
    detail: str
    text: str | None
    table: tuple[tuple[str, ...], ...] | None
    media_type: str | None
    byte_length: int
    sha256: str
    truncated: bool


@dataclass(frozen=True, slots=True)
class ExportReceipt:
    logical_path: str
    target_path: str
    source_path: str
    byte_length: int
    sha256: str


def _is_link_or_junction(path: Path) -> bool:
    if path.is_symlink():
        return True
    isjunction = getattr(os.path, "isjunction", None)
    return bool(isjunction is not None and isjunction(path))


def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        while chunk := stream.read(1024 * 1024):
            digest.update(chunk)
    return digest.hexdigest()


def _assert_real_components(root: Path, relative: Path) -> None:
    cursor = root
    if _is_link_or_junction(cursor):
        raise ViewerError("path root is indirect")
    for part in relative.parts:
        cursor = cursor / part
        if (cursor.exists() or cursor.is_symlink()) and _is_link_or_junction(cursor):
            raise ViewerError("path contains a symbolic link or junction")


def _assert_existing_ancestors_real(path: Path) -> None:
    absolute = Path(os.path.abspath(path.expanduser()))
    cursor = Path(absolute.anchor)
    for part in absolute.parts[1:]:
        cursor = cursor / part
        if (cursor.exists() or cursor.is_symlink()) and _is_link_or_junction(cursor):
            raise ViewerError("path contains an indirect ancestor")


_EXPORT_RACE_HOOK: Callable[[str, Path], None] | None = None


def _export_race_hook(stage: str, directory: Path) -> None:
    hook = _EXPORT_RACE_HOOK
    if hook is not None:
        hook(stage, directory)


_WINDOWS_DIRECTORY_API = None


def _windows_final_path_key(value: str) -> str:
    if value.startswith("\\\\?\\UNC\\"):
        value = "\\\\" + value[8:]
    elif value.startswith("\\\\?\\"):
        value = value[4:]
    return ntpath.normcase(ntpath.normpath(value))


def _windows_directory_api():
    global _WINDOWS_DIRECTORY_API
    if _WINDOWS_DIRECTORY_API is not None:
        return _WINDOWS_DIRECTORY_API
    import ctypes
    from ctypes import wintypes

    class ByHandleFileInformation(ctypes.Structure):
        _fields_ = [
            ("dwFileAttributes", wintypes.DWORD),
            ("ftCreationTime", wintypes.FILETIME),
            ("ftLastAccessTime", wintypes.FILETIME),
            ("ftLastWriteTime", wintypes.FILETIME),
            ("dwVolumeSerialNumber", wintypes.DWORD),
            ("nFileSizeHigh", wintypes.DWORD),
            ("nFileSizeLow", wintypes.DWORD),
            ("nNumberOfLinks", wintypes.DWORD),
            ("nFileIndexHigh", wintypes.DWORD),
            ("nFileIndexLow", wintypes.DWORD),
        ]

    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel32.CreateFileW.argtypes = [
        wintypes.LPCWSTR,
        wintypes.DWORD,
        wintypes.DWORD,
        wintypes.LPVOID,
        wintypes.DWORD,
        wintypes.DWORD,
        wintypes.HANDLE,
    ]
    kernel32.CreateFileW.restype = wintypes.HANDLE
    kernel32.GetFileInformationByHandle.argtypes = [wintypes.HANDLE, ctypes.POINTER(ByHandleFileInformation)]
    kernel32.GetFileInformationByHandle.restype = wintypes.BOOL
    kernel32.GetFinalPathNameByHandleW.argtypes = [wintypes.HANDLE, wintypes.LPWSTR, wintypes.DWORD, wintypes.DWORD]
    kernel32.GetFinalPathNameByHandleW.restype = wintypes.DWORD
    kernel32.GetFileAttributesW.argtypes = [wintypes.LPCWSTR]
    kernel32.GetFileAttributesW.restype = wintypes.DWORD
    kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
    kernel32.CloseHandle.restype = wintypes.BOOL
    _WINDOWS_DIRECTORY_API = (ctypes, wintypes, kernel32, ByHandleFileInformation)
    return _WINDOWS_DIRECTORY_API


def _windows_directory_chain_paths(directory: Path) -> tuple[Path, ...]:
    absolute = Path(os.path.abspath(directory))
    if not absolute.anchor:
        raise ViewerError("/APP-EXPORT target has no Windows volume anchor")
    cursor = Path(absolute.anchor)
    values = [cursor]
    for part in absolute.parts[1:]:
        cursor = cursor / part
        values.append(cursor)
    return tuple(values)


def _windows_handle_final_path(api, handle) -> str:
    ctypes, _wintypes, kernel32, _information = api
    required = kernel32.GetFinalPathNameByHandleW(handle, None, 0, 0)
    if not required:
        raise ViewerError("cannot read /APP-EXPORT directory object path")
    buffer = ctypes.create_unicode_buffer(required + 1)
    written = kernel32.GetFinalPathNameByHandleW(handle, buffer, len(buffer), 0)
    if not written or written >= len(buffer):
        raise ViewerError("cannot read /APP-EXPORT directory object path")
    return _windows_final_path_key(buffer.value)


def _windows_handle_information(api, handle) -> tuple[tuple[int, int], int]:
    ctypes, _wintypes, kernel32, information_type = api
    information = information_type()
    if not kernel32.GetFileInformationByHandle(handle, ctypes.byref(information)):
        raise ViewerError("cannot read /APP-EXPORT directory object identity")
    identity = (
        int(information.dwVolumeSerialNumber),
        (int(information.nFileIndexHigh) << 32) | int(information.nFileIndexLow),
    )
    return identity, int(information.dwFileAttributes)


_WINDOWS_FILE_LIST_DIRECTORY = 0x00000001
_WINDOWS_FILE_READ_ATTRIBUTES = 0x00000080
_WINDOWS_DELETE_ACCESS = 0x00010000
_WINDOWS_SYNCHRONIZE = 0x00100000
_WINDOWS_FILE_SHARE_READ = 0x00000001
_WINDOWS_FILE_SHARE_WRITE = 0x00000002
_WINDOWS_FILE_SHARE_DELETE = 0x00000004


def _windows_directory_open_parameters(*, protect_rename: bool) -> tuple[int, int]:
    """Return the narrow directory access/share contract for one chain member.

    The final workspace directory additionally requests DELETE access while its
    share mask deliberately excludes FILE_SHARE_DELETE.  Windows share checks
    are symmetric, so a second handle cannot rename/delete-and-replace that
    exact directory object for the lifetime of the lease.
    """

    desired_access = _WINDOWS_FILE_LIST_DIRECTORY | _WINDOWS_FILE_READ_ATTRIBUTES | _WINDOWS_SYNCHRONIZE
    if protect_rename:
        desired_access |= _WINDOWS_DELETE_ACCESS
    share_mode = _WINDOWS_FILE_SHARE_READ | _WINDOWS_FILE_SHARE_WRITE
    return desired_access, share_mode


def _open_windows_directory_binding(path: Path, api, *, protect_rename: bool = False) -> dict[str, object]:
    ctypes, _wintypes, kernel32, _information = api
    OPEN_EXISTING = 3
    FILE_ATTRIBUTE_REPARSE_POINT = 0x00000400
    FILE_FLAG_BACKUP_SEMANTICS = 0x02000000
    FILE_FLAG_OPEN_REPARSE_POINT = 0x00200000
    INVALID_HANDLE_VALUE = ctypes.c_void_p(-1).value
    desired_access, share_mode = _windows_directory_open_parameters(protect_rename=protect_rename)
    handle = kernel32.CreateFileW(
        str(path),
        desired_access,
        share_mode,  # deliberately exclude FILE_SHARE_DELETE
        None,
        OPEN_EXISTING,
        FILE_FLAG_BACKUP_SEMANTICS | FILE_FLAG_OPEN_REPARSE_POINT,
        None,
    )
    if handle in (None, 0, INVALID_HANDLE_VALUE):
        raise ViewerError("cannot bind /APP-EXPORT directory object chain")
    try:
        identity, attributes = _windows_handle_information(api, handle)
        if attributes & FILE_ATTRIBUTE_REPARSE_POINT:
            raise ViewerError("/APP-EXPORT directory object chain contains a reparse point")
        final_path = _windows_handle_final_path(api, handle)
        expected = _windows_final_path_key(str(path.resolve(strict=True)))
        if final_path != expected:
            raise ViewerError("/APP-EXPORT directory object does not match its verified path")
        return {
            "path": path,
            "handle": handle,
            "identity": identity,
            "attributes": attributes,
            "final_path": final_path,
            "protect_rename": protect_rename,
        }
    except Exception:
        kernel32.CloseHandle(handle)
        raise


class _DirectoryLease:
    """Bind target, receipt, and cleanup to one verified directory object chain."""

    def __init__(self, directory: Path, root_resolved: Path) -> None:
        self.directory = Path(os.path.abspath(directory))
        self.root_resolved = root_resolved
        self._fd: int | None = None
        self._identity: tuple[int, int] | None = None
        self._windows_api = None
        self._windows_chain: list[dict[str, object]] = []

    def _bind_windows_chain(self) -> None:
        api = _windows_directory_api()
        bindings: list[dict[str, object]] = []
        try:
            paths = _windows_directory_chain_paths(self.directory)
            for index, path in enumerate(paths):
                bindings.append(
                    _open_windows_directory_binding(
                        path,
                        api,
                        protect_rename=index == len(paths) - 1,
                    )
                )
            if not bindings or not bindings[-1]["protect_rename"]:
                raise ViewerError("/APP-EXPORT target directory is not rename-protected")
            for parent, child in zip(bindings, bindings[1:]):
                expected_parent = _windows_final_path_key(str(parent["final_path"]))
                actual_parent = _windows_final_path_key(ntpath.dirname(str(child["final_path"]).rstrip("\\/")))
                if actual_parent != expected_parent:
                    raise ViewerError("/APP-EXPORT directory object chain is not parent-bound")
        except Exception:
            _ctypes, _wintypes, kernel32, _information = api
            for binding in reversed(bindings):
                kernel32.CloseHandle(binding["handle"])
            raise
        self._windows_api = api
        self._windows_chain = bindings

    def __enter__(self) -> "_DirectoryLease":
        _assert_existing_ancestors_real(self.directory)
        if _is_link_or_junction(self.directory) or not self.directory.is_dir():
            raise ViewerError("/APP-EXPORT target is indirect")
        try:
            resolved = self.directory.resolve(strict=True)
            resolved.relative_to(self.root_resolved)
        except (OSError, ValueError) as exc:
            raise ViewerError("/APP-EXPORT target escapes the export root") from exc
        info = self.directory.stat(follow_symlinks=False)
        self._identity = (info.st_dev, info.st_ino)
        if os.name == "nt":
            self._bind_windows_chain()
        else:
            flags = os.O_RDONLY | getattr(os, "O_DIRECTORY", 0) | getattr(os, "O_NOFOLLOW", 0)
            self._fd = os.open(self.directory, flags)
        self.assert_current()
        return self

    def __exit__(self, *_args) -> None:
        if self._fd is not None:
            os.close(self._fd)
            self._fd = None
        if self._windows_chain:
            _ctypes, _wintypes, kernel32, _information = self._windows_api
            for binding in reversed(self._windows_chain):
                kernel32.CloseHandle(binding["handle"])
            self._windows_chain = []
            self._windows_api = None

    def _assert_windows_chain_current(self) -> None:
        if not self._windows_chain:
            return
        FILE_ATTRIBUTE_REPARSE_POINT = 0x00000400
        _ctypes, _wintypes, kernel32, _information = self._windows_api
        previous_final: str | None = None
        for binding in self._windows_chain:
            identity, attributes = _windows_handle_information(self._windows_api, binding["handle"])
            final_path = _windows_handle_final_path(self._windows_api, binding["handle"])
            if identity != binding["identity"] or final_path != binding["final_path"]:
                raise ViewerError("/APP-EXPORT directory object identity changed during export")
            if attributes & FILE_ATTRIBUTE_REPARSE_POINT:
                raise ViewerError("/APP-EXPORT directory object became a reparse point")
            path_attributes = kernel32.GetFileAttributesW(str(binding["path"]))
            if path_attributes == 0xFFFFFFFF or path_attributes & FILE_ATTRIBUTE_REPARSE_POINT:
                raise ViewerError("/APP-EXPORT directory path became indirect during export")
            expected = _windows_final_path_key(str(Path(binding["path"]).resolve(strict=True)))
            if expected != final_path:
                raise ViewerError("/APP-EXPORT directory path no longer names the bound object")
            if previous_final is not None:
                actual_parent = _windows_final_path_key(ntpath.dirname(final_path.rstrip("\\/")))
                if actual_parent != _windows_final_path_key(previous_final):
                    raise ViewerError("/APP-EXPORT directory parent chain changed during export")
            previous_final = final_path

    def assert_current(self) -> None:
        self._assert_windows_chain_current()
        _assert_existing_ancestors_real(self.directory)
        if _is_link_or_junction(self.directory) or not self.directory.is_dir():
            raise ViewerError("/APP-EXPORT target directory changed during export")
        try:
            resolved = self.directory.resolve(strict=True)
            resolved.relative_to(self.root_resolved)
        except (OSError, ValueError) as exc:
            raise ViewerError("/APP-EXPORT target directory changed during export") from exc
        info = self.directory.stat(follow_symlinks=False)
        if self._identity != (info.st_dev, info.st_ino):
            raise ViewerError("/APP-EXPORT target directory identity changed during export")

    def _path(self, name: str) -> Path:
        if Path(name).name != name or name in {"", ".", ".."}:
            raise ViewerError("/APP-EXPORT filename is invalid")
        return self.directory / name

    def _open(self, name: str, flags: int, mode: int = 0o600) -> int:
        flags |= getattr(os, "O_NOFOLLOW", 0)
        if self._fd is not None:
            return os.open(name, flags, mode, dir_fd=self._fd)
        self.assert_current()
        descriptor = os.open(self._path(name), flags, mode)
        try:
            self.assert_current()
        except Exception:
            os.close(descriptor)
            raise
        return descriptor

    def exists(self, name: str) -> bool:
        try:
            descriptor = self._open(name, os.O_RDONLY)
        except FileNotFoundError:
            return False
        except OSError as exc:
            raise ViewerError("/APP-EXPORT entry is indirect or unreadable") from exc
        else:
            os.close(descriptor)
            return True

    def sha256(self, name: str) -> tuple[int, str]:
        digest = hashlib.sha256()
        total = 0
        try:
            descriptor = self._open(name, os.O_RDONLY)
            with os.fdopen(descriptor, "rb") as stream:
                info = os.fstat(stream.fileno())
                if not stat.S_ISREG(info.st_mode):
                    raise ViewerError("/APP-EXPORT entry is not a regular file")
                while chunk := stream.read(1024 * 1024):
                    digest.update(chunk)
                    total += len(chunk)
        except OSError as exc:
            raise ViewerError("/APP-EXPORT entry is unreadable") from exc
        return total, digest.hexdigest()

    def create_from_source(self, name: str, source: Path) -> None:
        descriptor = self._open(name, os.O_WRONLY | os.O_CREAT | os.O_EXCL)
        try:
            with source.open("rb") as reader, os.fdopen(descriptor, "wb", closefd=True) as writer:
                while chunk := reader.read(1024 * 1024):
                    writer.write(chunk)
                writer.flush()
                os.fsync(writer.fileno())
        except Exception:
            try:
                self.unlink(name)
            except Exception:
                pass
            raise

    def create_bytes(self, name: str, data: bytes) -> None:
        descriptor = self._open(name, os.O_WRONLY | os.O_CREAT | os.O_EXCL)
        try:
            with os.fdopen(descriptor, "wb", closefd=True) as stream:
                stream.write(data)
                stream.flush()
                os.fsync(stream.fileno())
        except Exception:
            try:
                self.unlink(name)
            except Exception:
                pass
            raise

    def replace(self, source_name: str, target_name: str) -> None:
        if self._fd is not None:
            os.replace(source_name, target_name, src_dir_fd=self._fd, dst_dir_fd=self._fd)
            return
        self.assert_current()
        os.replace(self._path(source_name), self._path(target_name))
        self.assert_current()

    def unlink(self, name: str) -> None:
        try:
            if self._fd is not None:
                os.unlink(name, dir_fd=self._fd)
            else:
                self.assert_current()
                self._path(name).unlink()
                self.assert_current()
        except FileNotFoundError:
            return

    def read_bytes(self, name: str, *, limit: int = 1024 * 1024) -> bytes:
        descriptor = self._open(name, os.O_RDONLY)
        with os.fdopen(descriptor, "rb") as stream:
            data = stream.read(limit + 1)
        if len(data) > limit:
            raise ViewerError("/APP-EXPORT receipt exceeds the controlled limit")
        return data


def _inside(path: Path, roots: Iterable[Path]) -> Path:
    lexical = Path(os.path.abspath(path.expanduser()))
    if _is_link_or_junction(lexical):
        raise ViewerError("artifact path must not be a symbolic link or junction")
    try:
        candidate = lexical.resolve(strict=True)
    except OSError as exc:
        raise ViewerError("artifact path is unavailable") from exc
    if not candidate.is_file():
        raise ViewerError("artifact must be a regular file")
    for root in roots:
        raw_root = Path(os.path.abspath(root.expanduser()))
        if _is_link_or_junction(raw_root):
            continue
        try:
            resolved_root = raw_root.resolve(strict=True)
            relative = lexical.relative_to(raw_root)
            candidate.relative_to(resolved_root)
            _assert_real_components(raw_root, relative)
        except (OSError, ValueError, ViewerError):
            continue
        return candidate
    raise ViewerError("artifact is outside the application-owned view roots")


def _normalize_preview_newlines(text: str) -> str:
    return text.replace("\r\n", "\n").replace("\r", "\n")


def _read_prefix(path: Path, limit: int) -> tuple[bytes, bool]:
    chunks: list[bytes] = []
    total = 0
    with path.open("rb") as stream:
        while total <= limit:
            chunk = stream.read(min(64 * 1024, limit + 1 - total))
            if not chunk:
                break
            total += len(chunk)
            chunks.append(chunk)
    data = b"".join(chunks)
    return data[:limit], len(data) > limit


def _text_preview(path: Path) -> tuple[str, bool]:
    data, truncated = _read_prefix(path, MAX_PREVIEW_BYTES)
    text = _normalize_preview_newlines(data.decode("utf-8", errors="replace"))
    if len(text) > MAX_TEXT_CHARACTERS:
        text = text[:MAX_TEXT_CHARACTERS]
        truncated = True
    return text, truncated


def _csv_preview(path: Path) -> tuple[tuple[tuple[str, ...], ...], bool]:
    text, truncated = _text_preview(path)
    rows: list[tuple[str, ...]] = []
    for index, row in enumerate(csv.reader(io.StringIO(text))):
        if index >= MAX_TABLE_ROWS:
            truncated = True
            break
        if len(row) > MAX_TABLE_COLUMNS:
            truncated = True
        rows.append(tuple(str(value) for value in row[:MAX_TABLE_COLUMNS]))
    return tuple(rows), truncated


def _xlsx_preview(path: Path) -> tuple[str, tuple[tuple[str, ...], ...], bool]:
    try:
        from openpyxl import load_workbook
        from local_doc_output.phase_b.packages import (
            OOXML_ZIP_POLICY,
            PackageArtifactError,
            preflight_bounded_zip,
            validate_all_bounded_zip_members,
        )
    except ImportError as exc:
        raise ViewerError("spreadsheet preview dependencies are unavailable") from exc
    try:
        with path.open("rb") as source:
            with ZipFile(source) as archive:
                files = preflight_bounded_zip(archive, OOXML_ZIP_POLICY, allow_directories=True)
                required = {"[Content_Types].xml", "_rels/.rels", "xl/workbook.xml"}
                if not required.issubset(files):
                    raise ViewerError("OOXML workbook is missing required members")
                validate_all_bounded_zip_members(archive, files, OOXML_ZIP_POLICY)
            source.seek(0)
            workbook = load_workbook(source, read_only=True, data_only=True)
            try:
                sheet = workbook[workbook.sheetnames[0]]
                rows: list[tuple[str, ...]] = []
                truncated = False
                for index, values in enumerate(sheet.iter_rows(values_only=True)):
                    if index >= MAX_TABLE_ROWS:
                        truncated = True
                        break
                    row_values = list(values)
                    if len(row_values) > MAX_TABLE_COLUMNS:
                        truncated = True
                    rows.append(tuple("" if value is None else str(value) for value in row_values[:MAX_TABLE_COLUMNS]))
                return f"工作表：{', '.join(workbook.sheetnames)}；预览：{sheet.title}", tuple(rows), truncated
            finally:
                workbook.close()
    except ViewerError:
        raise
    except (PackageArtifactError, BadZipFile, OSError, ValueError) as exc:
        raise ViewerError("OOXML workbook failed bounded ZIP validation") from exc


def preview_artifact(path: Path, *, allowed_roots: Iterable[Path]) -> ArtifactPreview:
    candidate = _inside(path, allowed_roots)
    size = candidate.stat().st_size
    digest = _sha256(candidate)
    suffix = candidate.suffix.lower()
    title = candidate.name
    if suffix == ".json":
        text, truncated = _text_preview(candidate)
        try:
            text = json.dumps(json.loads(text), ensure_ascii=False, sort_keys=True, indent=2)
        except json.JSONDecodeError:
            pass
        return ArtifactPreview(str(candidate), "json", title, "JSON 文本", text, None, "application/json", size, digest, truncated)
    if suffix in {".txt", ".md", ".log", ".yaml", ".yml", ".toml"}:
        text, truncated = _text_preview(candidate)
        return ArtifactPreview(str(candidate), "text", title, "文本预览", text, None, "text/plain", size, digest, truncated)
    if suffix == ".csv":
        table, truncated = _csv_preview(candidate)
        return ArtifactPreview(str(candidate), "table", title, "CSV 表格", None, table, "text/csv", size, digest, truncated)
    if suffix == ".xlsx":
        if size > MAX_STRUCTURED_PREVIEW_BYTES:
            return ArtifactPreview(str(candidate), "binary", title, "Excel 文件较大，请用电脑上的 Excel 或 WPS 打开查看", None, None, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", size, digest, True)
        detail, table, truncated = _xlsx_preview(candidate)
        return ArtifactPreview(str(candidate), "table", title, detail, None, table, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", size, digest, truncated)
    if suffix == ".pdf":
        if size > MAX_STRUCTURED_PREVIEW_BYTES:
            return ArtifactPreview(str(candidate), "binary", title, "PDF 文件较大，请用电脑上的 PDF 软件打开查看", None, None, "application/pdf", size, digest, True)
        try:
            from pypdf import PdfReader

            reader = PdfReader(candidate)
            text = "\n".join((page.extract_text() or "") for page in reader.pages[:2])[:MAX_TEXT_CHARACTERS]
            truncated = len(reader.pages) > 2 or len(text) >= MAX_TEXT_CHARACTERS
            detail = f"PDF 文件，共 {len(reader.pages)} 页（这里仅预览前 2 页文字）"
        except Exception:
            text, truncated, detail = None, False, "PDF 文件，请用电脑上的 PDF 软件查看完整内容"
        return ArtifactPreview(str(candidate), "pdf", title, detail, text, None, "application/pdf", size, digest, truncated)
    if suffix in {".png", ".jpg", ".jpeg", ".webp", ".gif"}:
        media = {".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".webp": "image/webp", ".gif": "image/gif"}[suffix]
        try:
            from PIL import Image

            with Image.open(candidate) as image:
                detail = f"图片（{image.width} × {image.height}）"
        except Exception:
            detail = "图片文件"
        return ArtifactPreview(str(candidate), "image", title, detail, None, None, media, size, digest, False)
    return ArtifactPreview(str(candidate), "binary", title, "此类文件暂不支持在页面里预览，请复制后用电脑上的对应软件打开", None, None, None, size, digest, False)


def _stable_bytes(value: object) -> bytes:
    return (json.dumps(value, ensure_ascii=False, sort_keys=True, indent=2) + "\n").encode("utf-8")


def validate_workspace_id(value: object) -> str:
    if type(value) is not str or not value or value in {".", ".."}:
        raise ViewerError("workspace_id is invalid")
    if unicodedata.normalize("NFC", value) != value or _WORKSPACE_ID.fullmatch(value) is None:
        raise ViewerError("workspace_id is outside the closed grammar")
    if value.endswith((".", " ")) or value.split(".", 1)[0].casefold() in _WINDOWS_RESERVED:
        raise ViewerError("workspace_id is not Windows-safe")
    return value


def _safe_export_directory(export_root: Path, workspace_id: str) -> tuple[Path, Path]:
    root = Path(os.path.abspath(export_root.expanduser()))
    if root == Path(root.anchor):
        raise ViewerError("/APP-EXPORT root is invalid or indirect")
    _assert_existing_ancestors_real(root.parent)
    root.mkdir(parents=True, exist_ok=True)
    _assert_existing_ancestors_real(root)
    if _is_link_or_junction(root) or not root.is_dir():
        raise ViewerError("/APP-EXPORT root is unavailable")
    root_resolved = root.resolve(strict=True)
    alias = unicodedata.normalize("NFC", workspace_id).casefold()
    for child in root.iterdir():
        if unicodedata.normalize("NFC", child.name).casefold() == alias and child.name != workspace_id:
            raise ViewerError("workspace_id collides with an existing Windows path")
    target = root / workspace_id
    if not target.exists():
        try:
            target.mkdir()
        except FileExistsError:
            pass
    _assert_existing_ancestors_real(target)
    if _is_link_or_junction(target) or not target.is_dir():
        raise ViewerError("/APP-EXPORT target is indirect")
    try:
        target.resolve(strict=True).relative_to(root_resolved)
    except (OSError, ValueError) as exc:
        raise ViewerError("/APP-EXPORT target escapes the export root") from exc
    return root_resolved, target


def secrets_token() -> str:
    return os.urandom(8).hex()


def export_artifact(source: Path, *, allowed_roots: Iterable[Path], export_root: Path, workspace_id: str) -> ExportReceipt:
    candidate = _inside(source, allowed_roots)
    workspace_id = validate_workspace_id(workspace_id)
    digest = _sha256(candidate)
    root_resolved, target_directory = _safe_export_directory(export_root, workspace_id)
    target_name = f"{candidate.stem}-{digest[:12]}{candidate.suffix.lower()}"
    receipt_name = f"{target_name}.receipt.json"
    created: list[str] = []
    with _DirectoryLease(target_directory, root_resolved) as lease:
        try:
            if lease.exists(target_name):
                size, existing_digest = lease.sha256(target_name)
                if existing_digest != digest:
                    raise ViewerError("existing /APP-EXPORT target has different content")
            else:
                temporary_name = f".{target_name}.{os.getpid()}.{secrets_token()}.tmp"
                lease.create_from_source(temporary_name, candidate)
                created.append(temporary_name)
                if lease.sha256(temporary_name)[1] != digest:
                    raise ViewerError("/APP-EXPORT copy verification failed")
                _export_race_hook("before_target_replace", target_directory)
                lease.assert_current()
                lease.replace(temporary_name, target_name)
                created.remove(temporary_name)
                created.append(target_name)
                lease.assert_current()
                size, final_digest = lease.sha256(target_name)
                if final_digest != digest:
                    raise ViewerError("/APP-EXPORT final verification failed")
            receipt = {
                "schema_version": EXPORT_RECEIPT_SCHEMA,
                "logical_path": f"/APP-EXPORT/{workspace_id}/{target_name}",
                "target_path": str(target_directory / target_name),
                "source_path": str(candidate),
                "byte_length": size,
                "sha256": digest,
            }
            receipt_bytes = _stable_bytes(receipt)
            _export_race_hook("before_receipt", target_directory)
            lease.assert_current()
            if lease.exists(receipt_name):
                if lease.read_bytes(receipt_name, limit=64 * 1024) != receipt_bytes:
                    raise ViewerError("existing /APP-EXPORT receipt differs from the content-bound export")
            else:
                lease.create_bytes(receipt_name, receipt_bytes)
                created.append(receipt_name)
                lease.assert_current()
                if lease.read_bytes(receipt_name, limit=64 * 1024) != receipt_bytes:
                    raise ViewerError("/APP-EXPORT receipt verification failed")
            lease.assert_current()
        except Exception:
            try:
                _export_race_hook("before_cleanup", target_directory)
            finally:
                for name in reversed(created):
                    try:
                        lease.unlink(name)
                    except Exception:
                        pass
            raise
    return ExportReceipt(receipt["logical_path"], receipt["target_path"], receipt["source_path"], receipt["byte_length"], receipt["sha256"])


def collect_viewable_artifacts(roots: Iterable[Path], *, limit: int = 300) -> tuple[Path, ...]:
    values: list[Path] = []
    for root in roots:
        raw = Path(os.path.abspath(root.expanduser()))
        if _is_link_or_junction(raw) or not raw.is_dir():
            continue
        for candidate in sorted(raw.rglob("*"), key=lambda item: item.as_posix(), reverse=True):
            if len(values) >= limit:
                return tuple(values)
            if candidate.is_file() and not _is_link_or_junction(candidate):
                try:
                    _inside(candidate, (raw,))
                except ViewerError:
                    continue
                values.append(candidate)
    return tuple(values)
