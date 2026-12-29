"""归档根目录只读清单（I-2）与保存后正式输出副本（I-3）。

本模块属于共用应用层，不写任何包 ID、包名或包专属文件名：
- I-2 按《归档功能说明》定稿规则跳过顶层 `_旧版`、`汇总` 目录及常见临时文件，
  复用 `services._file_sha256`（1 MB 分块与读前读后文件大小核对），单文件不可读时
  仅标记该项而不中断整批。
- I-3 副本目标文件夹名严格取自包声明 `manifest.archive_output_copy["folder_name"]`，
  全程采用“目标同目录临时文件 -> 校验 SHA-256 -> os.replace”，任何失败仅清理残留
  临时文件并返回一般提示，绝不抛阻断异常、绝不撤销已完成的正式保存。
"""

from __future__ import annotations

import os
import tempfile
from dataclasses import dataclass
from pathlib import Path, PureWindowsPath
from typing import Any


ARCHIVE_ROOT_CAPABILITY = "inputs.archive-root.v1"
ARCHIVE_LIST_FILES_SERVICE = "archive.list-files"
SKIPPED_TOP_LEVEL_DIRS = frozenset({"_旧版", "汇总"})
SKIPPED_FILE_PREFIXES = ("~$",)
SKIPPED_FILE_SUFFIXES = (".tmp", ".part", ".crdownload")
HASH_CHUNK_BYTES = 1024 * 1024

_WINDOWS_INVALID_DIRECTORY_CHARACTERS = frozenset('<>:"/\\|?*')
_WINDOWS_RESERVED_DIRECTORY_NAMES = frozenset(
    {"con", "prn", "aux", "nul"}
    | {f"com{index}" for index in range(1, 10)}
    | {f"lpt{index}" for index in range(1, 10)}
    | {f"com{index}" for index in ("¹", "²", "³")}
    | {f"lpt{index}" for index in ("¹", "²", "³")}
)


class ArchiveRootError(OSError):
    """归档根目录未设置、不可访问或路径无效时抛出的阻断异常。"""

    def __init__(self, detail: str, *, code: str = "ARCHIVE_ROOT_UNAVAILABLE") -> None:
        self.code = code
        self.detail = detail
        super().__init__(detail)


@dataclass(frozen=True, slots=True)
class ArchiveRootStatus:
    """归档根目录可读性检查结果。"""

    readable: bool
    path: Path | None
    error: str | None = None


@dataclass(frozen=True, slots=True)
class ArchiveCopyFailure:
    """单个正式输出文件副本复制失败记录。"""

    relative_path: str
    target_path: Path
    reason: str


@dataclass(frozen=True, slots=True)
class ArchiveCopyResult:
    """保存后另存副本的结构化结果。"""

    enabled: bool
    succeeded: bool
    folder_name: str | None = None
    target_dir: Path | None = None
    copied: tuple[Path, ...] = ()
    failed: tuple[ArchiveCopyFailure, ...] = ()
    notice: str | None = None
    notice_level: str | None = None


def _is_junction(path: Path) -> bool:
    try:
        isjunction = getattr(os.path, "isjunction", None)
        return bool(isjunction is not None and isjunction(path))
    except OSError:
        return False


def _is_link_or_junction(path: Path) -> bool:
    """判断是否为符号链接或目录联接（不误伤云同步盘的普通重解析点）。"""
    try:
        if path.is_symlink():
            return True
    except OSError:
        return False
    return _is_junction(path)


def _has_link_or_junction_component(path: Path) -> bool:
    absolute = Path(os.path.abspath(path))
    cursor = Path(absolute.anchor)
    for part in absolute.parts[1:]:
        cursor = cursor / part
        if _is_link_or_junction(cursor):
            return True
    return False


def _is_skipped_filename(name: str) -> bool:
    lowered = name.casefold()
    return any(name.startswith(prefix) for prefix in SKIPPED_FILE_PREFIXES) or lowered.endswith(
        SKIPPED_FILE_SUFFIXES
    )


def validate_archive_copy_folder_name(value: object) -> str:
    """校验保存后副本声明的单层目录名是否安全合法。"""
    if type(value) is not str:
        raise ValueError("副本文件夹名称必须是文字。")
    if (
        not value
        or len(value) > 120
        or value != value.strip()
        or value in {".", ".."}
        or value.endswith(".")
        or any(ch in _WINDOWS_INVALID_DIRECTORY_CHARACTERS for ch in value)
        or any(ord(ch) < 0x20 or ord(ch) == 0x7F for ch in value)
    ):
        raise ValueError("副本文件夹名称包含不允许的字符或路径分隔符。")
    windows_path = PureWindowsPath(value)
    reserved_stem = value.split(".", 1)[0].rstrip(" .").casefold()
    if windows_path.drive or windows_path.root or reserved_stem in _WINDOWS_RESERVED_DIRECTORY_NAMES:
        raise ValueError("副本文件夹名称不能使用盘符或系统保留名称。")
    return value


def check_archive_root(archive_root: str | Path | None) -> ArchiveRootStatus:
    """检查归档根目录是否已设置、为普通真实目录且当前可读。"""
    if archive_root is None:
        return ArchiveRootStatus(
            readable=False,
            path=None,
            error="尚未设置归档根目录，请先在“设置”中选择归档根目录。",
        )
    if isinstance(archive_root, Path):
        raw_text = str(archive_root)
    elif isinstance(archive_root, str):
        raw_text = archive_root
    else:
        return ArchiveRootStatus(
            readable=False,
            path=None,
            error="归档根目录路径格式不正确，请在“设置”中重新选择文件夹。",
        )
    stripped = raw_text.strip()
    if not stripped:
        return ArchiveRootStatus(
            readable=False,
            path=None,
            error="尚未设置归档根目录，请先在“设置”中选择归档根目录。",
        )
    if "\x00" in stripped:
        return ArchiveRootStatus(
            readable=False,
            path=None,
            error="归档根目录路径包含无效字符，请在“设置”中重新选择文件夹。",
        )
    candidate = Path(stripped).expanduser()
    if not candidate.is_absolute():
        return ArchiveRootStatus(
            readable=False,
            path=None,
            error=f"归档根目录请填写完整路径（当前为“{stripped}”），请在“设置”中修改。",
        )
    if _is_link_or_junction(candidate) or _has_link_or_junction_component(candidate):
        return ArchiveRootStatus(
            readable=False,
            path=None,
            error=f"归档根目录不能使用快捷方式或符号链接：{candidate}，请在“设置”中选择实际文件夹。",
        )
    try:
        exists = candidate.exists()
    except PermissionError:
        return ArchiveRootStatus(
            readable=False,
            path=None,
            error=f"没有权限访问归档根目录：{candidate}。请检查文件夹权限或在“设置”中更换路径。",
        )
    except OSError:
        return ArchiveRootStatus(
            readable=False,
            path=None,
            error=f"无法访问归档根目录：{candidate}。请检查磁盘或同步盘是否已连接。",
        )
    if not exists:
        return ArchiveRootStatus(
            readable=False,
            path=None,
            error=f"找不到归档根目录：{candidate}。请确认文件夹存在、磁盘或同步盘已连接，或在“设置”中修改路径。",
        )
    try:
        is_dir = candidate.is_dir()
    except PermissionError:
        return ArchiveRootStatus(
            readable=False,
            path=None,
            error=f"没有权限访问归档根目录：{candidate}。请检查文件夹权限或在“设置”中更换路径。",
        )
    except OSError:
        return ArchiveRootStatus(
            readable=False,
            path=None,
            error=f"无法访问归档根目录：{candidate}。请检查磁盘或同步盘是否已连接。",
        )
    if not is_dir:
        return ArchiveRootStatus(
            readable=False,
            path=None,
            error=f"设置的归档根目录不是文件夹：{candidate}，请在“设置”中选择文件夹。",
        )
    try:
        resolved = candidate.resolve(strict=True)
        with os.scandir(resolved) as entries:
            next(entries, None)
    except PermissionError:
        return ArchiveRootStatus(
            readable=False,
            path=None,
            error=f"没有权限读取归档根目录：{candidate}。请检查文件夹权限或在“设置”中更换路径。",
        )
    except OSError:
        return ArchiveRootStatus(
            readable=False,
            path=None,
            error=f"无法读取归档根目录：{candidate}。请检查文件夹是否存在、磁盘或同步盘是否已连接。",
        )
    return ArchiveRootStatus(readable=True, path=resolved, error=None)


def _inspect_archive_file(path: Path, relative_path: str) -> dict[str, Any]:
    """只读读取单份文件大小与内容摘要；失败时返回单条降级记录而不抛异常。"""
    from .services import IncomingContractError, _file_sha256

    try:
        size_bytes, sha256 = _file_sha256(path)
    except IncomingContractError as exc:
        if exc.code == "INCOMING_FILE_CHANGED":
            reason = f"文件“{path.name}”正在写入或发生变化，请等待保存或同步完成后重试。"
        else:
            reason = exc.detail or f"文件“{path.name}”暂时无法读取，请稍后重试。"
        return {
            "relative_path": relative_path,
            "path": path,
            "size_bytes": None,
            "sha256": None,
            "readable": False,
            "error": reason,
        }
    except PermissionError as exc:
        if getattr(exc, "winerror", None) in {32, 33}:
            reason = f"文件“{path.name}”正被其他程序占用，暂时无法读取，请关闭占用它的程序后重试。"
        else:
            reason = f"没有权限读取文件“{path.name}”，或文件正被其他程序占用，请检查后重试。"
        return {
            "relative_path": relative_path,
            "path": path,
            "size_bytes": None,
            "sha256": None,
            "readable": False,
            "error": reason,
        }
    except FileNotFoundError:
        return {
            "relative_path": relative_path,
            "path": path,
            "size_bytes": None,
            "sha256": None,
            "readable": False,
            "error": f"读取文件“{path.name}”时文件已不存在或被移走，请稍后重试。",
        }
    except OSError:
        return {
            "relative_path": relative_path,
            "path": path,
            "size_bytes": None,
            "sha256": None,
            "readable": False,
            "error": f"无法读取文件“{path.name}”，请检查文件是否完整或磁盘连接是否正常。",
        }
    return {
        "relative_path": relative_path,
        "path": path,
        "size_bytes": size_bytes,
        "sha256": sha256,
        "readable": True,
        "error": None,
    }


def list_archive_files(archive_root: str | Path | None) -> list[dict[str, Any]]:
    """递归列出归档根目录下的所有文件清单（接口约定 I-2）。

    跳过规则：
    - 顶层目录 `_旧版`、`汇总`；
    - 文件名 `~$*`、`*.tmp`、`*.part`、`*.crdownload`。
    每项严格包含 6 个键：`relative_path`、`path`、`size_bytes`、`sha256`、`readable`、`error`，
    结果按正斜杠 `relative_path` 升序排列。
    """
    status = check_archive_root(archive_root)
    if not status.readable or status.path is None:
        raise ArchiveRootError(status.error or "归档根目录不可读取。")

    root = status.path
    items: list[dict[str, Any]] = []
    pending: list[tuple[Path, bool]] = [(root, True)]

    while pending:
        current, is_top_level = pending.pop()
        try:
            with os.scandir(current) as it:
                children = list(it)
        except OSError as exc:
            if is_top_level:
                raise ArchiveRootError(
                    f"无法读取归档根目录：{root}。请检查文件夹权限、磁盘或同步盘连接。"
                ) from exc
            continue

        for child in children:
            name = child.name
            child_path = Path(child.path)
            is_junction = _is_junction(child_path)
            is_link = is_junction or _is_link_or_junction(child_path)
            try:
                is_dir = child.is_dir(follow_symlinks=False)
            except OSError:
                is_dir = False

            if is_top_level and name in SKIPPED_TOP_LEVEL_DIRS and (is_dir or is_link):
                continue
            if is_dir and not is_link:
                pending.append((child_path, False))
                continue
            if is_junction:
                # 目录联接一律不跟随，也不作为普通文件列出
                continue
            if is_link:
                try:
                    if child_path.is_dir():
                        continue
                except OSError:
                    pass
                if _is_skipped_filename(name):
                    continue
                relative_path = child_path.relative_to(root).as_posix()
                items.append(
                    {
                        "relative_path": relative_path,
                        "path": child_path,
                        "size_bytes": None,
                        "sha256": None,
                        "readable": False,
                        "error": f"文件“{name}”是快捷方式或符号链接，暂不读取。",
                    }
                )
                continue
            if _is_skipped_filename(name):
                continue
            relative_path = child_path.relative_to(root).as_posix()
            items.append(_inspect_archive_file(child_path, relative_path))

    items.sort(key=lambda entry: entry["relative_path"])
    return items


def _ensure_safe_subdir(root: Path, relative_parent: Path) -> Path:
    cursor = root
    for part in relative_parent.parts:
        cursor = cursor / part
        if _is_link_or_junction(cursor):
            raise OSError(f"目标子文件夹不能是快捷方式或符号链接：{part}")
        if cursor.exists() and not cursor.is_dir():
            raise OSError(f"目标路径不是文件夹：{part}")
        cursor.mkdir(exist_ok=True)
    return cursor


def _atomic_copy_file(src_path: Path, dst_path: Path) -> tuple[int, str]:
    """经目标同目录临时文件写入、SHA-256 校验后原子替换到目标路径。"""
    from .services import _file_sha256

    src_size, src_sha256 = _file_sha256(src_path)
    dst_parent = dst_path.parent
    if _is_link_or_junction(dst_parent) or not dst_parent.is_dir():
        raise OSError(f"目标文件夹不可用：{dst_parent}")
    if _is_link_or_junction(dst_path) or dst_path.is_dir():
        raise OSError(f"目标路径不是可替换的普通文件：{dst_path.name}")

    safe_prefix = f".copy-{dst_path.stem[:32]}-"
    fd, temp_name = tempfile.mkstemp(prefix=safe_prefix, suffix=".tmp", dir=dst_parent)
    temp_path = Path(temp_name)
    replaced = False
    try:
        with os.fdopen(fd, "wb") as out_stream:
            fd = -1
            with src_path.open("rb") as in_stream:
                while chunk := in_stream.read(HASH_CHUNK_BYTES):
                    out_stream.write(chunk)
            out_stream.flush()
            os.fsync(out_stream.fileno())

        tmp_size, tmp_sha256 = _file_sha256(temp_path)
        if tmp_size != src_size or tmp_sha256 != src_sha256:
            raise OSError(f"文件“{dst_path.name}”写入后内容核对不一致。")

        os.replace(temp_path, dst_path)
        replaced = True
        return src_size, src_sha256
    finally:
        if fd >= 0:
            try:
                os.close(fd)
            except OSError:
                pass
        if not replaced:
            try:
                temp_path.unlink(missing_ok=True)
            except OSError:
                pass


def _copy_failure_reason(filename: str, exc: Exception) -> str:
    from .services import IncomingContractError

    if isinstance(exc, IncomingContractError) and exc.code == "INCOMING_FILE_CHANGED":
        return f"文件“{filename}”在复制过程中发生变化"
    if isinstance(exc, PermissionError):
        if getattr(exc, "winerror", None) in {5, 32, 33}:
            return f"文件“{filename}”可能正被 Excel 或其他程序打开，或没有写入权限"
        return f"没有权限写入文件“{filename}”"
    return f"文件“{filename}”复制失败，请检查文件夹权限和磁盘连接"


def _collect_formal_output_files(formal_root: Path) -> list[tuple[Path, Path]]:
    """收集正式输出目录下的所有普通文件，跳过临时锁文件且不跟随链接。"""
    collected: list[tuple[Path, Path]] = []
    pending = [formal_root]
    while pending:
        current = pending.pop()
        with os.scandir(current) as it:
            children = list(it)
        for child in children:
            child_path = Path(child.path)
            if _is_link_or_junction(child_path):
                continue
            try:
                is_dir = child.is_dir(follow_symlinks=False)
            except OSError:
                continue
            if is_dir:
                pending.append(child_path)
                continue
            if _is_skipped_filename(child.name):
                continue
            collected.append((child_path.relative_to(formal_root), child_path))
    collected.sort(key=lambda pair: pair[0].as_posix())
    return collected


def copy_archive_outputs(
    archive_root: str | Path | None,
    manifest: Any,
    formal_output_dir: str | Path,
) -> ArchiveCopyResult:
    """正式保存成功后，按包声明 `archive_output_copy` 另存副本（接口约定 I-3）。

    无论归档根目录未设置、不可写、路径断开或目标文件被占用，本函数均不抛出阻断异常，
    只清理临时文件并返回结构化结果与一般提示，不撤销已完成的正式保存。
    """
    declaration = getattr(manifest, "archive_output_copy", None)
    if declaration is None:
        return ArchiveCopyResult(enabled=False, succeeded=True)

    if not isinstance(declaration, dict) or "folder_name" not in declaration:
        return ArchiveCopyResult(
            enabled=True,
            succeeded=False,
            notice="正式结果已保存，但当前功能的副本文件夹配置无效，未能另存副本。已保存的正式结果不受影响。",
            notice_level="general",
        )
    try:
        folder_name = validate_archive_copy_folder_name(declaration["folder_name"])
    except ValueError:
        return ArchiveCopyResult(
            enabled=True,
            succeeded=False,
            notice="正式结果已保存，但当前功能的副本文件夹名称无效，未能另存副本。已保存的正式结果不受影响。",
            notice_level="general",
        )

    raw_root = "" if archive_root is None else str(archive_root).strip()
    if not raw_root:
        return ArchiveCopyResult(
            enabled=True,
            succeeded=False,
            folder_name=folder_name,
            notice=(
                f"正式结果已保存。尚未设置归档根目录，未能另存副本到“{folder_name}”文件夹；"
                "在“设置”中设置归档根目录后，下次保存会自动更新副本。"
            ),
            notice_level="general",
        )

    root_status = check_archive_root(archive_root)
    if not root_status.readable or root_status.path is None:
        reason = root_status.error or "归档根目录当前不可访问"
        return ArchiveCopyResult(
            enabled=True,
            succeeded=False,
            folder_name=folder_name,
            notice=(
                f"正式结果已保存，但未能另存副本到归档根目录的“{folder_name}”文件夹（{reason}）。"
                "已保存的正式结果不受影响，恢复后下次保存会自动更新副本。"
            ),
            notice_level="general",
        )

    target_dir = root_status.path / folder_name
    if _is_link_or_junction(target_dir) or (target_dir.exists() and not target_dir.is_dir()):
        return ArchiveCopyResult(
            enabled=True,
            succeeded=False,
            folder_name=folder_name,
            target_dir=target_dir,
            notice=(
                f"正式结果已保存，但归档根目录中的“{folder_name}”不是可用的普通文件夹，未能另存副本。"
                "已保存的正式结果不受影响，请检查该位置后在下次保存时更新副本。"
            ),
            notice_level="general",
        )
    try:
        target_dir.mkdir(exist_ok=True)
    except OSError:
        return ArchiveCopyResult(
            enabled=True,
            succeeded=False,
            folder_name=folder_name,
            target_dir=target_dir,
            notice=(
                f"正式结果已保存，但无法在归档根目录中创建或写入“{folder_name}”文件夹，未能另存副本。"
                "已保存的正式结果不受影响，请检查文件夹权限或磁盘连接后，在下次保存时自动更新副本。"
            ),
            notice_level="general",
        )

    formal_root = Path(formal_output_dir)
    if _is_link_or_junction(formal_root) or not formal_root.is_dir():
        return ArchiveCopyResult(
            enabled=True,
            succeeded=False,
            folder_name=folder_name,
            target_dir=target_dir,
            notice=(
                f"正式结果已保存，但未能读取当前输出文件夹以另存副本到“{folder_name}”。"
                "已保存的正式结果不受影响，下次保存会再次尝试更新副本。"
            ),
            notice_level="general",
        )

    try:
        source_files = _collect_formal_output_files(formal_root.resolve(strict=True))
    except OSError:
        return ArchiveCopyResult(
            enabled=True,
            succeeded=False,
            folder_name=folder_name,
            target_dir=target_dir,
            notice=(
                f"正式结果已保存，但读取当前输出文件时出错，未能另存副本到“{folder_name}”。"
                "已保存的正式结果不受影响，下次保存会再次尝试更新副本。"
            ),
            notice_level="general",
        )

    copied: list[Path] = []
    failed: list[ArchiveCopyFailure] = []
    for relative_path, src_path in source_files:
        rel_posix = relative_path.as_posix()
        dst_path = target_dir / relative_path
        try:
            if relative_path.parent != Path("."):
                _ensure_safe_subdir(target_dir, relative_path.parent)
            _atomic_copy_file(src_path, dst_path)
            copied.append(dst_path)
        except Exception as exc:
            failed.append(
                ArchiveCopyFailure(
                    relative_path=rel_posix,
                    target_path=dst_path,
                    reason=_copy_failure_reason(dst_path.name, exc),
                )
            )

    if failed:
        failed_details = "；".join(item.reason for item in failed)
        notice = (
            f"正式结果已保存，但未能将全部副本更新到归档根目录的“{folder_name}”文件夹：{failed_details}。"
            "已保存的正式结果不受影响，请关闭占用文件的程序并检查文件夹权限后，在下次保存时自动更新副本。"
        )
        return ArchiveCopyResult(
            enabled=True,
            succeeded=False,
            folder_name=folder_name,
            target_dir=target_dir,
            copied=tuple(copied),
            failed=tuple(failed),
            notice=notice,
            notice_level="general",
        )

    return ArchiveCopyResult(
        enabled=True,
        succeeded=True,
        folder_name=folder_name,
        target_dir=target_dir,
        copied=tuple(copied),
        failed=(),
        notice=None,
        notice_level=None,
    )
