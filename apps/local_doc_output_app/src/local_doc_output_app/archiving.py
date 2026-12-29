"""共用应用通用“归档”核心服务层（不依赖界面框架）。

职责边界（依据《归档功能说明 v1.4 定稿》《开发方案与计划 v1.2 定稿》）：
- 只按规格包声明组织归档目录：<归档根目录>/<YYYYMM>/<包显示名>/<材料或输出显示名>/<文件名>；
- 不含任何包 ID、包名或包专属文件名判断；
- 不修改现有运行记录、结算记录和累计状态，归档记录独立保存在
  `workspaces/<ws>/.ldos/archive_records/<run_id>.json`；
- 先写目标同目录临时文件、核对内容一致再替换，移走严格分“已复制待移走”与“已移走”两步落盘；
- 归档只替经办人整理搬运文件，不逐份判断原单是否进入输出，也不对经办人负责的异常操作加判断。
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import time
import unicodedata
import uuid
from dataclasses import dataclass, replace
from datetime import date, datetime, timezone
from pathlib import Path, PureWindowsPath
from typing import Any, Callable, Iterable, Mapping

from openpyxl import load_workbook

from local_doc_output.phase_b.errors import PhaseBError, WorkspaceContractError
from local_doc_output.phase_b.manifest import PhaseBManifest
from local_doc_output.phase_b.packages import validate_package_relative_path
from local_doc_output.phase_b.workspaces import (
    WorkspaceLayout,
    ensure_contained,
    ensure_regular_file,
    read_stable_json,
    replace_file,
)
from local_doc_output_app.services import (
    IncomingContractError,
    _file_sha256,
    _is_link_or_junction,
    _user_intake_root,
)
from local_doc_output_app.source_import import (
    IMPORT_REGISTRY_FILENAME,
    IMPORT_REGISTRY_SCHEMA,
)

# 能力声明与目录常量
ARCHIVE_ROOT_CAPABILITY = "inputs.archive-root.v1"
ARCHIVE_RECORD_SCHEMA = "ldos-archive-record:v1"
ARCHIVE_RECORDS_DIRNAME = "archive_records"
ARCHIVE_OLD_VERSIONS_DIRNAME = "_旧版"
PAGE_UPLOAD_ORIGIN = "page-upload"
_SOURCE_RETAINED = "来源文件夹中的原件保留。"

# 同名异内容正式输出决策常量（无默认值）
CONFLICT_ACTION_REPLACE = "replace"
CONFLICT_ACTION_SAVE_AS = "save_as"

# 归档记录条目状态常量
RECORD_STATUS_COPIED = "copied"
RECORD_STATUS_COPIED_PENDING_REMOVAL = "copied_pending_removal"
RECORD_STATUS_MOVED = "moved"

# 运行级归档状态常量
ARCHIVE_STATUS_NOT_ARCHIVED = "not_archived"
ARCHIVE_STATUS_ARCHIVED = "archived"
ARCHIVE_STATUS_PARTIAL = "partial"

# 计划动作常量
PLAN_ACTION_COPY = "copy"
PLAN_ACTION_MOVE = "move"
PLAN_ACTION_REMOVE_ORIGINAL_ONLY = "remove_original_only"
PLAN_ACTION_SKIP = "skip"
PLAN_ACTION_CONFLICT = "conflict"
PLAN_ACTION_COPY_LEAVE_ORIGINAL = "copy_leave_original"
PLAN_ACTION_UNAVAILABLE = "unavailable"
PLAN_ACTION_SOURCE_UNREADABLE = "source_unreadable"

# 结果分类常量
OUTCOME_COMPLETED = "completed"
OUTCOME_SKIPPED = "skipped"
OUTCOME_LEFT_IN_PLACE = "left_in_place"
OUTCOME_INCOMPLETE = "incomplete"

_VALID_RUN_ID_RE = re.compile(r"[A-Za-z0-9][A-Za-z0-9_-]{0,127}\Z")
_ARCHIVE_SEGMENT_CHAR_MAP = str.maketrans(
    {
        "/": "／",
        "\\": "＼",
        ":": "：",
        "*": "＊",
        "?": "？",
        '"': "＂",
        "<": "＜",
        ">": "＞",
        "|": "｜",
    }
)
_WINDOWS_RESERVED_NAMES = frozenset(
    {"con", "prn", "aux", "nul"}
    | {f"com{i}" for i in range(1, 10)}
    | {f"lpt{i}" for i in range(1, 10)}
    | {f"com{s}" for s in ("¹", "²", "³")}
    | {f"lpt{s}" for s in ("¹", "²", "³")}
)
_ARCHIVE_TEMP_PREFIX = ".ldos-archive-tmp-"
_IGNORED_ARCHIVE_FILE_PREFIXES = ("~$", _ARCHIVE_TEMP_PREFIX)
_IGNORED_ARCHIVE_FILE_SUFFIXES = (".tmp", ".part", ".crdownload")

# 装柜日期表头列名（规范化：去全部空白、统一全半角括号与竖线前缀）
_PRIMARY_DATE_HEADERS = frozenset({"装柜日期", "日期(按装柜日期)"})
_SECONDARY_DATE_HEADERS = frozenset({"装柜时间"})
_SHIPMENT_PREFIXES = ("出货记录｜", "出货记录|")
_CANDIDATE_MARKER = "可能对应"
_CONFIRMED_SECTION_MARKERS = ("已对应", "已确认")

# 带四位年份的日期解析模式（避免把行号等普通数字误认为日期）
_YMD_SEP_RE = re.compile(
    r"(?<!\d)((?:19|20)\d{2})\s*[-/\.年]\s*(0?[1-9]|1[0-2])\s*[-/\.月]\s*(0?[1-9]|[12]\d|3[01])(?:\s*日)?(?!\d)"
)
_YMD_COMPACT_RE = re.compile(
    r"(?<!\d)((?:19|20)\d{2})(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])(?!\d)"
)
_YM_SEP_RE = re.compile(
    r"(?<!\d)((?:19|20)\d{2})\s*(?:[-/年]\s*(0?[1-9]|1[0-2])\s*月?|\.(0[1-9]|1[0-2]))(?!\d)"
)
_COMPACT_GUARD_PREFIX_RE = re.compile(r"(?:第|序号|行号|编号|单号|NO\.?|#)\s*\Z", re.IGNORECASE)

_DISPOSITION_LABELS = {
    "COMMITTED": "已完成",
    "FAILED": "未完成",
    "FAILED_CLOSED": "未完成",
    "DISCARDED": "已放弃",
    "RECOVERED": "已恢复",
    "RECOVERING": "等待恢复",
    "RECOVERY_FAILED": "恢复未完成",
}
_ACTIVE_STATE_LABELS = {
    "PREPARING": "正在准备",
    "EXECUTING": "正在处理",
    "VALIDATING": "正在校验",
    "AWAITING_COMMIT": "等待确认",
    "COMMITTING": "正在保存",
    "SUCCEEDED": "已保存待收尾",
    "FAILED": "未完成",
    "RECOVERING": "等待恢复",
    "IDLE": "已结束",
}
_VALID_HISTORY_DISPOSITIONS = frozenset(_DISPOSITION_LABELS)


class ArchiveError(ValueError):
    """可向经办人直接展示的归档异常。"""

    def __init__(self, code: str, detail: str) -> None:
        super().__init__(detail)
        self.code = code
        self.detail = detail


class _ArchiveWriteMessageError(OSError):
    """内部使用的安全中文写盘错误（不含操作系统原始报错或完整物理路径）。"""


@dataclass(frozen=True, slots=True)
class ArchiveRunStatus:
    """单次运行的归档状态摘要（用于按钮旁状态显示）。"""

    run_id: str
    status: str
    label: str
    archived_at: str | None = None
    display_time: str | None = None
    archive_month: str | None = None
    archive_root: str | None = None
    completed_count: int = 0
    pending_removal_count: int = 0
    incomplete_count: int = 0


@dataclass(frozen=True, slots=True)
class ArchivableRunSummary:
    """工作区某次可归档运行的摘要（包含未结束运行与全部历史运行）。"""

    run_id: str
    is_active: bool
    state: str | None
    disposition: str | None
    status_text: str
    observed_at: str | None
    display_time: str
    archive_status: ArchiveRunStatus


@dataclass(frozen=True, slots=True)
class ExistingTargetOption:
    """目标文件夹中已存在的同基名文件选项（供经办人选择替换哪一份）。"""

    relative_path: str
    filename: str
    size_bytes: int | None
    sha256: str | None
    modified_at: str | None
    is_recorded_target: bool = False


@dataclass(frozen=True, slots=True)
class ArchiveConflictDecision:
    """经办人对正式输出同名异内容冲突的显式决定（无默认值）。"""

    action: str
    replace_target_relative_path: str | None = None


@dataclass(frozen=True, slots=True)
class ArchivePlanItem:
    """归档确认页中的单文件计划项。"""

    item_key: str
    kind: str  # "output" | "material"
    category_name: str
    source_name: str
    deliverable_id: str | None
    material_id: str | None
    role: str | None
    source_path: Path | None
    source_sha256: str | None
    source_size_bytes: int | None
    intake_path: Path | None
    should_remove_original: bool
    plan_action: str
    action_label: str
    target_relative_path: str | None
    target_display_path: str
    reason: str
    source_note: str | None = None
    needs_decision: bool = False
    is_repeat_same_run: bool = False
    replace_candidates: tuple[ExistingTargetOption, ...] = ()
    save_as_preview_relative_path: str | None = None
    record_missing_note: str | None = None


@dataclass(frozen=True, slots=True)
class ArchivePlan:
    """一次归档操作的预检与确认清单。"""

    workspace_root: Path
    run_id: str
    package_id: str
    package_display_name: str
    is_active_run: bool
    archive_root: Path | None
    archive_root_missing: bool
    archive_root_error: str | None
    archive_month: str | None
    month_fallback: bool
    month_source_note: str
    unsaved_outputs: tuple[str, ...]
    unsaved_warning: str | None
    items: tuple[ArchivePlanItem, ...]
    conflicts: tuple[ArchivePlanItem, ...]
    can_execute: bool
    planned_at: str
    intake_root: Path | None = None
    external_source_keys: frozenset[str] = frozenset()  # 仅供显示，不写入归档记录


@dataclass(frozen=True, slots=True)
class ArchiveResultItem:
    """归档执行后的单文件结果条目。"""

    item_key: str
    kind: str
    category_name: str
    source_name: str
    outcome: str  # completed | skipped | left_in_place | incomplete
    status_label: str
    target_relative_path: str | None
    target_display_path: str
    replaced_old_relative_path: str | None
    reason: str
    source_note: str | None = None
    retryable: bool = False
    diagnostic_detail: str | None = None


@dataclass(frozen=True, slots=True)
class ArchiveExecutionResult:
    """一次归档执行的完整结果清单。"""

    run_id: str
    package_display_name: str
    archive_root: Path
    archive_month: str
    month_fallback: bool
    month_source_note: str
    status: str  # archived | partial
    status_label: str
    archived_at: str
    unsaved_outputs: tuple[str, ...]
    items: tuple[ArchiveResultItem, ...]
    completed: tuple[ArchiveResultItem, ...]
    skipped: tuple[ArchiveResultItem, ...]
    left_in_place: tuple[ArchiveResultItem, ...]
    incomplete: tuple[ArchiveResultItem, ...]
    elapsed_seconds: float


# ---------------------------------------------------------------------------
# 通用辅助函数
# ---------------------------------------------------------------------------

def _now_local(now: datetime | None = None) -> datetime:
    current = now if now is not None else datetime.now().astimezone()
    if current.tzinfo is None:
        return current.astimezone()
    return current.astimezone()


def _format_display_time(value: datetime | None) -> str:
    if value is None:
        return "时间未知"
    local = value.astimezone() if value.tzinfo is not None else value
    return local.strftime("%Y-%m-%d %H:%M")


def _format_cn_time(value: datetime | None) -> str:
    if value is None:
        return "未知时间"
    local = value.astimezone() if value.tzinfo is not None else value
    return f"{local.year}年{local.month}月{local.day}日 {local.strftime('%H:%M')}"


def _parse_iso_datetime(value: object) -> datetime | None:
    if type(value) is not str or not value.strip():
        return None
    text = value.strip()
    if text.endswith("Z"):
        text = text[:-1] + "+00:00"
    try:
        parsed = datetime.fromisoformat(text)
    except ValueError:
        return None
    if parsed.tzinfo is None:
        return parsed.astimezone()
    return parsed


def _display_rel_path(rel_posix: str | None) -> str:
    if not rel_posix:
        return ""
    if os.name == "nt":
        return rel_posix.replace("/", "\\")
    return rel_posix


def _validate_run_id(run_id: str) -> str:
    if type(run_id) is not str or _VALID_RUN_ID_RE.fullmatch(run_id) is None:
        raise ArchiveError("INVALID_RUN_ID", "运行标识无效，无法归档。")
    return run_id


def _sanitize_archive_segment(name: str, *, label: str) -> str:
    """将包显示名或类别名确定性清洗为合法的单层归档目录名（如将 `/` 转为 `／`）。"""
    if type(name) is not str:
        raise ArchiveError("INVALID_ARCHIVE_SEGMENT", f"{label}名称无效，无法用于归档目录。")
    cleaned = unicodedata.normalize("NFC", name)
    cleaned = "".join(" " if (ord(ch) < 0x20 or ord(ch) == 0x7F) else ch for ch in cleaned)
    cleaned = cleaned.translate(_ARCHIVE_SEGMENT_CHAR_MAP)
    cleaned = re.sub(r"\s+", " ", cleaned).strip().rstrip(". ")
    if not cleaned:
        raise ArchiveError("INVALID_ARCHIVE_SEGMENT", f"{label}名称无效，无法用于归档目录。")
    reserved = cleaned.split(".", 1)[0].rstrip(" .").casefold()
    if cleaned in {".", ".."} or reserved in _WINDOWS_RESERVED_NAMES:
        cleaned = f"_{cleaned}"
    windows_path = PureWindowsPath(cleaned)
    if bool(windows_path.drive) or bool(windows_path.root):
        cleaned = f"_{cleaned}"
    return cleaned


def _normalize_root_key(path_value: str | Path | None) -> str:
    if path_value is None:
        return ""
    text = str(path_value).strip()
    if not text:
        return ""
    try:
        return os.path.normcase(os.path.abspath(text))
    except OSError:
        return os.path.normcase(text)


def _read_json_loose(path: Path, *, root: Path | None = None) -> dict[str, Any] | None:
    if not path.exists() or path.is_symlink() or not path.is_file():
        return None
    if root is not None:
        try:
            ensure_regular_file(root, path, must_exist=True)
        except WorkspaceContractError:
            return None
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, UnicodeError, ValueError):
        return None
    return data if isinstance(data, dict) else None


def _read_workspace_json(layout: WorkspaceLayout, path: Path) -> dict[str, Any] | None:
    if not path.exists() or path.is_symlink() or not path.is_file():
        return None
    try:
        value = read_stable_json(path, root=layout.root)
        return value if isinstance(value, dict) else None
    except (OSError, UnicodeError, ValueError, TypeError, PhaseBError):
        return _read_json_loose(path, root=layout.root)


def _atomic_write_json_file(path: Path, payload: Mapping[str, Any], *, root: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    ensure_contained(root, path.parent, must_exist=True)
    ensure_regular_file(root, path, must_exist=False)
    encoded = (json.dumps(payload, ensure_ascii=False, indent=2, sort_keys=True) + "\n").encode("utf-8")
    tmp_path = path.parent / f"{_ARCHIVE_TEMP_PREFIX}{path.name}.{uuid.uuid4().hex}.tmp"
    try:
        with tmp_path.open("xb") as stream:
            stream.write(encoded)
            stream.flush()
            os.fsync(stream.fileno())
        if tmp_path.read_bytes() != encoded:
            raise OSError("归档记录写入核对不一致")
        replace_file(tmp_path, path)
    except BaseException:
        try:
            tmp_path.unlink(missing_ok=True)
        except OSError:
            pass
        raise


def _safe_sha256(path: Path) -> tuple[int, str]:
    try:
        return _file_sha256(path)
    except IncomingContractError as exc:
        raise OSError(exc.detail) from exc


def _copy_to_temp_verified(source: Path, dest_dir: Path, expected_sha256: str) -> Path:
    """将源文件复制到目标同目录临时文件，并重新读取核对 SHA-256。"""
    dest_dir.mkdir(parents=True, exist_ok=True)
    tmp_path = dest_dir / f"{_ARCHIVE_TEMP_PREFIX}{uuid.uuid4().hex}.tmp"
    try:
        digest = hashlib.sha256()
        with source.open("rb") as reader, tmp_path.open("xb") as writer:
            while chunk := reader.read(1024 * 1024):
                writer.write(chunk)
                digest.update(chunk)
            writer.flush()
            os.fsync(writer.fileno())
        if digest.hexdigest() != expected_sha256:
            raise _ArchiveWriteMessageError("源文件在复制过程中发生变化。")
        _, verify_sha = _safe_sha256(tmp_path)
        if verify_sha != expected_sha256:
            raise _ArchiveWriteMessageError("复制到归档目录后的文件核对不一致。")
        return tmp_path
    except BaseException:
        try:
            tmp_path.unlink(missing_ok=True)
        except OSError:
            pass
        raise


def _is_ignored_dir_entry(path: Path) -> bool:
    name = path.name
    lowered = name.casefold()
    if any(name.startswith(prefix) for prefix in _IGNORED_ARCHIVE_FILE_PREFIXES):
        return True
    if any(lowered.endswith(suffix) for suffix in _IGNORED_ARCHIVE_FILE_SUFFIXES):
        return True
    return False


def _iter_regular_files(directory: Path) -> list[Path]:
    if not directory.exists() or not directory.is_dir() or _is_link_or_junction(directory):
        return []
    items: list[Path] = []
    try:
        entries = list(directory.iterdir())
    except OSError:
        return []
    for entry in entries:
        if _is_ignored_dir_entry(entry):
            continue
        if _is_link_or_junction(entry) or not entry.is_file():
            continue
        items.append(entry)
    return sorted(items, key=lambda p: p.name.casefold())


def _same_base_output_files(dest_dir: Path, desired_name: str) -> list[Path]:
    """列出目标目录里与期望输出同基名的所有文件（如 X.xlsx、X_1.xlsx、X_2.xlsx）。"""
    desired = Path(desired_name)
    stem = desired.stem
    suffix = desired.suffix
    pattern = re.compile(rf"{re.escape(stem)}_(\d+)\Z", re.IGNORECASE)
    matches: list[tuple[int, int, str, Path]] = []
    for entry in _iter_regular_files(dest_dir):
        if entry.suffix.casefold() != suffix.casefold():
            continue
        if entry.stem.casefold() == stem.casefold():
            matches.append((0, 0, entry.name.casefold(), entry))
            continue
        m = pattern.fullmatch(entry.stem)
        if m is not None:
            matches.append((1, int(m.group(1)), entry.name.casefold(), entry))
    matches.sort(key=lambda item: (item[0], item[1], item[2]))
    return [item[3] for item in matches]


def _find_same_content_output(dest_dir: Path, source_name: str, expected_sha256: str) -> Path | None:
    """在目标目录的全部同基名正式输出（含 `X.xlsx`、`X_1.xlsx`…）中查找内容完全一致的文件。"""
    for candidate in _same_base_output_files(dest_dir, source_name):
        try:
            _, candidate_sha = _safe_sha256(candidate)
        except OSError:
            continue
        if candidate_sha == expected_sha256:
            return candidate
    return None


def _inspect_current_intake_file(
    resolved_intake_root: Path | None,
    category_name: str,
    source_name: str,
) -> tuple[Path | None, str]:
    """只在当前工作区输入文件夹内定位并校验指定文件。

    返回 `(checked_path, state)`：
    - `"missing"`：当前输入文件夹不存在，或该文件在当前输入文件夹中已不存在；
    - `"invalid"`：路径越界、含符号链接/目录连接点，或不是普通文件（绝不删除）；
    - `"ok"`：已通过 `ensure_regular_file(resolved_intake_root, ..., must_exist=True)` 校验的当前输入文件。
    """
    if resolved_intake_root is None:
        return None, "missing"
    if not resolved_intake_root.exists() or not resolved_intake_root.is_dir():
        return None, "missing"
    candidate = resolved_intake_root / category_name / source_name
    try:
        checked = ensure_regular_file(resolved_intake_root, candidate, must_exist=True)
    except WorkspaceContractError:
        try:
            contained = ensure_contained(resolved_intake_root, candidate, must_exist=False)
        except WorkspaceContractError:
            return None, "invalid"
        if not contained.exists() and not contained.is_symlink():
            return None, "missing"
        return None, "invalid"
    return checked, "ok"


def _validate_intake_for_removal(
    current_intake_root: Path | None,
    intake_path: Path | None,
) -> tuple[Path | None, str]:
    """执行移走/补删前的二次强校验：只允许操作严格位于当前工作区输入文件夹内的普通文件。"""
    if current_intake_root is None or intake_path is None:
        return None, "missing"
    if not current_intake_root.exists() or not current_intake_root.is_dir():
        return None, "missing"
    try:
        checked = ensure_regular_file(current_intake_root, intake_path, must_exist=True)
    except WorkspaceContractError:
        try:
            contained = ensure_contained(current_intake_root, intake_path, must_exist=False)
        except WorkspaceContractError:
            return None, "invalid"
        if not contained.exists() and not contained.is_symlink():
            return None, "missing"
        return None, "invalid"
    return checked, "ok"


def _format_diagnostic_detail(exc: BaseException) -> str:
    """生成仅供内部排查留存的异常详情（绝不展示给经办人）。"""
    return f"{type(exc).__name__}: {exc}"


def _friendly_archive_write_error(exc: OSError, display_target: str) -> str:
    """将归档写入失败转换为面向经办人的通俗中文说明，绝不拼接系统报错原文或完整物理路径。"""
    if isinstance(exc, _ArchiveWriteMessageError):
        return f"无法写入归档目录中的“{display_target}”（{exc}），请检查后点“重试未完成项”。"
    return (
        f"无法写入归档目录中的“{display_target}”（目标文件可能正被其他程序打开或没有写入权限），"
        "请关闭占用的程序后点“重试未完成项”。"
    )


def _next_numbered_name(dest_dir: Path, desired_name: str, reserved: set[str]) -> str:
    """为正式输出另存或 `_旧版` 重名生成不冲突的 `<stem>_<序号><suffix>`。"""
    desired = Path(desired_name)
    taken = {p.name.casefold() for p in _iter_regular_files(dest_dir)} | {n.casefold() for n in reserved}
    serial = 1
    while True:
        candidate = f"{desired.stem}_{serial}{desired.suffix}"
        if candidate.casefold() not in taken:
            return candidate
        serial += 1


def _next_dated_name(dest_dir: Path, desired_name: str, today: str, reserved: set[str]) -> str:
    """为同名异内容的输入/参考资料生成不冲突的 `<stem>_<YYYYMMDD>-<序号><suffix>`。"""
    desired = Path(desired_name)
    taken = {p.name.casefold() for p in _iter_regular_files(dest_dir)} | {n.casefold() for n in reserved}
    serial = 1
    while True:
        candidate = f"{desired.stem}_{today}-{serial}{desired.suffix}"
        if candidate.casefold() not in taken:
            return candidate
        serial += 1


def _next_old_version_path(archive_root: Path, today: str, target_rel_posix: str) -> Path:
    """计算被替换旧版在 `_旧版/<YYYYMMDD>/<原相对位置>` 的无冲突落点。"""
    rel_path = Path(validate_package_relative_path(target_rel_posix))
    base_dest = ensure_contained(
        archive_root,
        archive_root / ARCHIVE_OLD_VERSIONS_DIRNAME / today / rel_path,
    )
    if not base_dest.exists() and not base_dest.is_symlink():
        return base_dest
    new_name = _next_numbered_name(base_dest.parent, base_dest.name, set())
    return ensure_contained(archive_root, base_dest.parent / new_name)


def _normalize_archive_relative(archive_root: Path, path: Path) -> str:
    resolved_root = archive_root.resolve(strict=True)
    resolved_path = ensure_contained(archive_root, path, must_exist=False)
    return resolved_path.relative_to(resolved_root).as_posix()


# ---------------------------------------------------------------------------
# 1. 入口判定、归档根目录校验、归档记录读写与运行列表
# ---------------------------------------------------------------------------

def should_show_archive(manifest: PhaseBManifest) -> bool:
    """判断是否在结果页显示“归档”入口（声明读取归档根目录的功能隐藏）。"""
    if not isinstance(manifest, PhaseBManifest):
        raise TypeError("manifest must be a PhaseBManifest")
    return ARCHIVE_ROOT_CAPABILITY not in manifest.required_kernel_capabilities


def validate_archive_root(
    archive_root: str | Path | None,
    *,
    check_writable: bool = True,
) -> tuple[Path | None, str | None, bool]:
    """校验归档根目录是否已设置且可读写。

    返回 `(resolved_path, error_message, is_missing)`：
    - `is_missing=True` 表示尚未设置归档根目录，前端应引导用户先去设置选择；
    - `error_message` 非空表示不可执行归档并需给出提示。
    """
    if archive_root is None:
        return None, "还没有设置归档根目录，请先在设置中选择归档根目录。", True
    raw = str(archive_root).strip()
    if not raw:
        return None, "还没有设置归档根目录，请先在设置中选择归档根目录。", True
    if "\x00" in raw:
        return None, "归档根目录路径无效，请在设置中重新选择。", False
    candidate = Path(raw).expanduser()
    if not candidate.is_absolute():
        return None, "归档根目录需要填写完整的文件夹路径，请在设置中重新选择。", False
    try:
        lexical = Path(os.path.abspath(candidate))
        for part in (lexical, *lexical.parents):
            if (part.exists() or part.is_symlink()) and _is_link_or_junction(part):
                return None, "归档根目录不能使用快捷方式或符号链接，请在设置中重新选择普通文件夹。", False
        if not lexical.exists() or not lexical.is_dir():
            return None, "找不到归档根目录，或它目前无法访问（如同步盘已断开），本次未执行归档。", False
        resolved = lexical.resolve(strict=True)
        # 检查可读性
        with os.scandir(resolved) as it:
            next(it, None)
        # 检查可写性（同目录探针临时文件，立建即删）
        if check_writable:
            probe = resolved / f"{_ARCHIVE_TEMP_PREFIX}probe-{uuid.uuid4().hex}.tmp"
            try:
                with probe.open("xb") as stream:
                    stream.write(b"ok")
                    stream.flush()
            finally:
                try:
                    probe.unlink(missing_ok=True)
                except OSError:
                    pass
    except OSError:
        return None, "无法读写归档根目录（可能已断开连接或没有写入权限），本次未执行归档，请检查后再试。", False
    return resolved, None, False


def archive_record_path(workspace_root: Path, run_id: str) -> Path:
    """返回本次运行独立归档记录的路径：`workspaces/<ws>/.ldos/archive_records/<run_id>.json`。"""
    valid_id = _validate_run_id(run_id)
    layout = WorkspaceLayout.at(Path(workspace_root))
    return ensure_contained(
        layout.root,
        layout.metadata_directory / ARCHIVE_RECORDS_DIRNAME / f"{valid_id}.json",
    )


def load_archive_record(workspace_root: Path, run_id: str) -> dict[str, Any] | None:
    """读取本次运行的既有归档记录；不存在或损坏时返回 None。"""
    try:
        path = archive_record_path(workspace_root, run_id)
    except (ArchiveError, WorkspaceContractError):
        return None
    layout = WorkspaceLayout.at(Path(workspace_root))
    data = _read_json_loose(path, root=layout.root)
    if data is None or data.get("schema_version") != ARCHIVE_RECORD_SCHEMA:
        return None
    if data.get("run_id") != run_id:
        return None
    return data


def archive_status_summary(workspace_root: Path, run_id: str) -> ArchiveRunStatus:
    """返回单次运行的归档状态摘要及按钮旁展示文字。"""
    record = load_archive_record(workspace_root, run_id)
    if record is None:
        return ArchiveRunStatus(
            run_id=run_id,
            status=ARCHIVE_STATUS_NOT_ARCHIVED,
            label="",
        )
    entries = record.get("entries")
    entries_dict = entries if isinstance(entries, dict) else {}
    pending_removal = sum(
        1
        for item in entries_dict.values()
        if isinstance(item, dict) and item.get("status") == RECORD_STATUS_COPIED_PENDING_REMOVAL
    )
    completed = sum(
        1
        for item in entries_dict.values()
        if isinstance(item, dict) and item.get("status") in {RECORD_STATUS_COPIED, RECORD_STATUS_MOVED}
    )
    incomplete_keys = record.get("incomplete_keys")
    incomplete_count = len(incomplete_keys) if isinstance(incomplete_keys, list) else 0
    is_partial = (
        record.get("status") == ARCHIVE_STATUS_PARTIAL
        or pending_removal > 0
        or incomplete_count > 0
    )
    archived_at = record.get("archived_at") if type(record.get("archived_at")) is str else None
    parsed_time = _parse_iso_datetime(archived_at)
    display_time = _format_display_time(parsed_time) if parsed_time is not None else None
    archive_month = record.get("archive_month") if type(record.get("archive_month")) is str else None
    archive_root = record.get("archive_root") if type(record.get("archive_root")) is str else None
    if is_partial:
        return ArchiveRunStatus(
            run_id=run_id,
            status=ARCHIVE_STATUS_PARTIAL,
            label="部分归档（可重试）",
            archived_at=archived_at,
            display_time=display_time,
            archive_month=archive_month,
            archive_root=archive_root,
            completed_count=completed,
            pending_removal_count=pending_removal,
            incomplete_count=max(incomplete_count, pending_removal),
        )
    label = f"已归档（{display_time}）" if display_time else "已归档"
    return ArchiveRunStatus(
        run_id=run_id,
        status=ARCHIVE_STATUS_ARCHIVED,
        label=label,
        archived_at=archived_at,
        display_time=display_time,
        archive_month=archive_month,
        archive_root=archive_root,
        completed_count=completed,
        pending_removal_count=0,
        incomplete_count=0,
    )


def _run_observed_time(
    layout: WorkspaceLayout,
    run_id: str,
    *,
    fallback_path: Path | None = None,
) -> tuple[datetime | None, int]:
    """按方案 §2.2 第 5 条获取保存/结束时间：优先 settlement_diagnostics.json 的 observed_at，回退记录文件 mtime。"""
    try:
        settlement_diag = _read_workspace_json(
            layout,
            layout.run_root(run_id) / "diagnostics" / "settlement_diagnostics.json",
        )
    except WorkspaceContractError:
        settlement_diag = None
    if settlement_diag is not None:
        observed = _parse_iso_datetime(settlement_diag.get("observed_at"))
        if observed is not None:
            return observed, int(observed.timestamp() * 1_000_000_000)
    if fallback_path is not None and fallback_path.exists() and not fallback_path.is_symlink():
        try:
            st = fallback_path.stat()
            dt = datetime.fromtimestamp(st.st_mtime, tz=timezone.utc).astimezone()
            return dt, st.st_mtime_ns
        except OSError:
            pass
    return None, 0


def list_archivable_runs(
    workspace_root: Path,
    manifest: PhaseBManifest,
) -> tuple[ArchivableRunSummary, ...]:
    """列出工作区可归档的全部运行（未结束的 active_run 在最前，其后是全部历史运行，不限制 12 条）。"""
    if not isinstance(manifest, PhaseBManifest):
        raise TypeError("manifest must be a PhaseBManifest")
    layout = WorkspaceLayout.at(Path(workspace_root))
    results: list[ArchivableRunSummary] = []
    active_run_id: str | None = None

    active_record = _read_workspace_json(layout, layout.active_run_record)
    if (
        active_record is not None
        and _VALID_RUN_ID_RE.fullmatch(str(active_record.get("run_id") or "")) is not None
        and active_record.get("package_id") == manifest.package_id
    ):
        active_run_id = str(active_record["run_id"])
        state = str(active_record.get("state") or "")
        disposition = active_record.get("settlement_disposition")
        disposition_str = str(disposition) if type(disposition) is str and disposition else None
        observed_dt, _ = _run_observed_time(layout, active_run_id, fallback_path=layout.active_run_record)
        status_text = (
            _DISPOSITION_LABELS.get(disposition_str, _ACTIVE_STATE_LABELS.get(state, "处理中"))
            if disposition_str
            else _ACTIVE_STATE_LABELS.get(state, "处理中")
        )
        results.append(
            ArchivableRunSummary(
                run_id=active_run_id,
                is_active=True,
                state=state or None,
                disposition=disposition_str,
                status_text=status_text,
                observed_at=observed_dt.isoformat(timespec="seconds") if observed_dt else None,
                display_time=_format_display_time(observed_dt),
                archive_status=archive_status_summary(layout.root, active_run_id),
            )
        )

    history_rows: list[tuple[int, str, ArchivableRunSummary]] = []
    if layout.history.exists() and layout.history.is_dir() and not _is_link_or_junction(layout.history):
        for path in layout.history.iterdir():
            if path.suffix.casefold() != ".json" or path.is_symlink() or not path.is_file():
                continue
            record = _read_workspace_json(layout, path)
            if record is None:
                continue
            run_id = record.get("run_id")
            disposition = record.get("disposition")
            if (
                type(run_id) is not str
                or _VALID_RUN_ID_RE.fullmatch(run_id) is None
                or path.stem != run_id
                or record.get("package_id") != manifest.package_id
                or disposition not in _VALID_HISTORY_DISPOSITIONS
            ):
                continue
            if run_id == active_run_id:
                continue
            effective_disposition = str(disposition)
            if effective_disposition == "FAILED":
                try:
                    run_json = _read_workspace_json(layout, layout.run_root(run_id) / "run.json")
                    settlement = _read_workspace_json(layout, layout.run_root(run_id) / "settlement.json")
                except WorkspaceContractError:
                    run_json = settlement = None
                if (
                    run_json is not None
                    and settlement is not None
                    and run_json.get("state") == "IDLE"
                    and run_json.get("settlement_disposition") == "FAILED_CLOSED"
                    and settlement.get("run_id") == run_id
                    and settlement.get("disposition") == "FAILED_CLOSED"
                ):
                    effective_disposition = "FAILED_CLOSED"
            observed_dt, sort_ns = _run_observed_time(layout, run_id, fallback_path=path)
            history_rows.append(
                (
                    sort_ns,
                    run_id,
                    ArchivableRunSummary(
                        run_id=run_id,
                        is_active=False,
                        state="IDLE",
                        disposition=effective_disposition,
                        status_text=_DISPOSITION_LABELS.get(effective_disposition, effective_disposition),
                        observed_at=observed_dt.isoformat(timespec="seconds") if observed_dt else None,
                        display_time=_format_display_time(observed_dt),
                        archive_status=archive_status_summary(layout.root, run_id),
                    ),
                )
            )
    history_rows.sort(key=lambda item: (item[0], item[1]), reverse=True)
    results.extend(item[2] for item in history_rows)
    return tuple(results)


# ---------------------------------------------------------------------------
# 2. 装柜日期识别定年月（归档 §3）
# ---------------------------------------------------------------------------

def _normalize_header_text(value: object) -> str:
    if value is None:
        return ""
    text = str(value)
    # 去掉所有空白字符（含空格、换行、制表符、全角空格）
    compact = "".join(text.split())
    compact = compact.replace("\u3000", "").replace("（", "(").replace("）", ")")
    for prefix in _SHIPMENT_PREFIXES:
        if compact.startswith(prefix):
            compact = compact[len(prefix):]
            break
    return compact


def _header_priority(value: object) -> int | None:
    """判断表头格的装柜日期列优先级：1=一级（装柜日期/日期(按装柜日期)），2=二级（装柜时间）。"""
    normalized = _normalize_header_text(value)
    if not normalized:
        return None
    if normalized in _PRIMARY_DATE_HEADERS:
        return 1
    if normalized in _SECONDARY_DATE_HEADERS:
        return 2
    return None


def _is_shipment_prefixed_header(value: object) -> bool:
    if value is None:
        return False
    compact = "".join(str(value).split()).replace("\u3000", "")
    return any(compact.startswith(prefix) for prefix in _SHIPMENT_PREFIXES)


def _extract_dates_from_text_line(line: str) -> list[tuple[int, int, int]]:
    """从单行文本中解析全部带四位年份的日期，跳过纯行号数字。"""
    if not line or _CANDIDATE_MARKER in line:
        return []
    found: list[tuple[int, int, int]] = []
    used_spans: list[tuple[int, int]] = []

    def _overlaps(start: int, end: int) -> bool:
        return any(not (end <= s or start >= e) for s, e in used_spans)

    # 1. 带分隔符的完整年月日
    for match in _YMD_SEP_RE.finditer(line):
        y, m, d = int(match.group(1)), int(match.group(2)), int(match.group(3))
        try:
            date(y, m, d)
        except ValueError:
            continue
        found.append((y, m, d))
        used_spans.append((match.start(), match.end()))

    # 2. 紧凑 8 位年月日（排除紧跟“第/序号/行号/编号/NO/#”的数字）
    for match in _YMD_COMPACT_RE.finditer(line):
        if _overlaps(match.start(), match.end()):
            continue
        prefix = line[: match.start()]
        if _COMPACT_GUARD_PREFIX_RE.search(prefix) is not None:
            continue
        y, m, d = int(match.group(1)), int(match.group(2)), int(match.group(3))
        try:
            date(y, m, d)
        except ValueError:
            continue
        found.append((y, m, d))
        used_spans.append((match.start(), match.end()))

    # 3. 带分隔符的年月（仅在未被完整日期覆盖的片段里匹配）
    for match in _YM_SEP_RE.finditer(line):
        if _overlaps(match.start(), match.end()):
            continue
        y = int(match.group(1))
        m_str = match.group(2) or match.group(3)
        if not m_str:
            continue
        m = int(m_str)
        if 1 <= m <= 12:
            found.append((y, m, 1))
            used_spans.append((match.start(), match.end()))

    return found


def _extract_dates_from_cell(value: object) -> list[tuple[int, int, int]]:
    """从一个单元格中解析全部已确认的带四位年份日期；跳过“可能对应”子行及行号数字。"""
    if value is None or isinstance(value, bool):
        return []
    if isinstance(value, datetime):
        if 1900 <= value.year <= 2100:
            return [(value.year, value.month, value.day)]
        return []
    if isinstance(value, date):
        if 1900 <= value.year <= 2100:
            return [(value.year, value.month, value.day)]
        return []
    if isinstance(value, int):
        # 仅接受合法 8 位 YYYYMMDD（排除行号、小数字等）
        if 19000101 <= value <= 21001231:
            text = str(value)
            y, m, d = int(text[:4]), int(text[4:6]), int(text[6:8])
            try:
                date(y, m, d)
                return [(y, m, d)]
            except ValueError:
                return []
        return []
    if isinstance(value, float):
        # 浮点数不当作日期（避免金额/数量误判）
        return []
    text = str(value)
    if not text.strip():
        return []
    dates: list[tuple[int, int, int]] = []
    # 维护行内段落态：遇到含“可能对应”的行即跳过其自身及后续续行，直到遇到“已对应/已确认”才恢复
    in_candidate_block = False
    for subline in text.splitlines():
        stripped = subline.strip()
        if not stripped:
            continue
        if _CANDIDATE_MARKER in stripped:
            in_candidate_block = True
            continue
        if any(marker in stripped for marker in _CONFIRMED_SECTION_MARKERS):
            in_candidate_block = False
            dates.extend(_extract_dates_from_text_line(stripped))
            continue
        if in_candidate_block:
            continue
        dates.extend(_extract_dates_from_text_line(stripped))
    return dates


def _scan_workbook_dates(path: Path) -> tuple[list[tuple[int, int, int]], list[tuple[int, int, int]]]:
    """扫描单个 .xlsx/.xlsm 工作簿，返回 `(一级列日期列表, 二级列日期列表)`。"""
    primary_dates: list[tuple[int, int, int]] = []
    secondary_dates: list[tuple[int, int, int]] = []
    wb = None
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
        for ws in wb.worksheets:
            if _CANDIDATE_MARKER in str(ws.title or ""):
                continue
            # 列索引 -> (priority, is_shipment_prefixed)
            active_cols: dict[int, tuple[int, bool]] = {}
            in_candidate_section = False
            for row in ws.iter_rows(values_only=True):
                if not row:
                    continue
                non_empty_indices = [
                    idx
                    for idx, cell in enumerate(row)
                    if cell is not None and (not isinstance(cell, str) or cell.strip() != "")
                ]
                if not non_empty_indices:
                    continue

                # 检查是否为表头行（发现任意目标列名）
                row_matches: dict[int, tuple[int, bool]] = {}
                for idx in non_empty_indices:
                    prio = _header_priority(row[idx])
                    if prio is not None:
                        row_matches[idx] = (prio, _is_shipment_prefixed_header(row[idx]))
                if row_matches:
                    active_cols = row_matches
                    in_candidate_section = False
                    continue

                if not active_cols:
                    continue

                # 检查数据区里的分组横幅（非空格 <= 2 个，且非纯日期数据行）
                if len(non_empty_indices) <= 2 and all(idx not in active_cols for idx in non_empty_indices):
                    banner_text = " ".join(str(row[idx]) for idx in non_empty_indices)
                    if _CANDIDATE_MARKER in banner_text:
                        in_candidate_section = True
                        continue
                    if any(marker in banner_text for marker in _CONFIRMED_SECTION_MARKERS):
                        in_candidate_section = False
                        continue

                if in_candidate_section:
                    continue

                # 检查同行其他格是否标有“可能对应”（仅约束二级列或“出货记录｜”前缀列）
                row_marked_candidate_any_other = any(
                    idx not in active_cols
                    and isinstance(row[idx], str)
                    and _CANDIDATE_MARKER in row[idx]
                    for idx in non_empty_indices
                )

                for col_idx, (prio, is_ship_col) in active_cols.items():
                    if col_idx >= len(row):
                        continue
                    cell_val = row[col_idx]
                    if cell_val is None:
                        continue
                    cell_text = cell_val if isinstance(cell_val, str) else ""
                    # 一级非“出货记录｜”前缀列（第一部分原单确认装柜日期）不受同行第三部分留痕列“可能对应”误杀；
                    # 二级列及“出货记录｜”前缀列在同行出现“可能对应”且本单元格未另标已确认时跳过。
                    if (
                        (prio == 2 or is_ship_col)
                        and row_marked_candidate_any_other
                        and _CANDIDATE_MARKER not in cell_text
                        and not any(marker in cell_text for marker in _CONFIRMED_SECTION_MARKERS)
                    ):
                        continue
                    extracted = _extract_dates_from_cell(cell_val)
                    if not extracted:
                        continue
                    if prio == 1:
                        primary_dates.extend(extracted)
                    else:
                        secondary_dates.extend(extracted)
    except Exception:
        return [], []
    finally:
        if wb is not None:
            try:
                wb.close()
            except Exception:
                pass
    return primary_dates, secondary_dates


def detect_archive_month(
    workbook_paths: Iterable[Path],
    *,
    now: datetime | None = None,
) -> tuple[str, bool, str]:
    """根据本次要归档的正式输出表格确定归档年月 `YYYYMM`（归档 §3）。

    返回 `(archive_month, is_fallback, source_note)`。
    """
    primary_dates: list[tuple[int, int, int]] = []
    secondary_dates: list[tuple[int, int, int]] = []
    for raw_path in workbook_paths:
        path = Path(raw_path)
        if path.suffix.casefold() not in {".xlsx", ".xlsm"}:
            continue
        if not path.exists() or path.is_symlink() or not path.is_file():
            continue
        p_dates, s_dates = _scan_workbook_dates(path)
        primary_dates.extend(p_dates)
        secondary_dates.extend(s_dates)

    chosen = primary_dates if primary_dates else secondary_dates
    if chosen:
        earliest = min(chosen)
        month_text = f"{earliest[0]:04d}{earliest[1]:02d}"
        return month_text, False, f"按正式输出中的最早装柜日期确定归档月份为 {month_text}"

    current = _now_local(now)
    fallback_month = current.strftime("%Y%m")
    return (
        fallback_month,
        True,
        f"正式输出中未找到装柜日期，已按当天年月（{fallback_month}）归档",
    )


# ---------------------------------------------------------------------------
# 3. 运行记录解析、未保存输出判定、输出版本定位与导入来源查询
# ---------------------------------------------------------------------------

def _load_run_context(
    layout: WorkspaceLayout,
    manifest: PhaseBManifest,
    run_id: str,
) -> tuple[dict[str, Any], bool, dict[str, Any] | None]:
    """读取目标运行的合并记录、是否活跃运行、以及 machine_diagnostics。"""
    valid_id = _validate_run_id(run_id)
    active_record = _read_workspace_json(layout, layout.active_run_record)
    is_active = (
        active_record is not None
        and active_record.get("run_id") == valid_id
    )
    history_path = layout.history / f"{valid_id}.json"
    history_record = _read_workspace_json(layout, history_path)
    try:
        run_root = layout.run_root(valid_id)
    except WorkspaceContractError as exc:
        raise ArchiveError("INVALID_RUN_ID", "运行记录目录无效，无法归档。") from exc
    run_json = _read_workspace_json(layout, run_root / "run.json")
    settlement_json = _read_workspace_json(layout, run_root / "settlement.json")
    machine_diag = _read_workspace_json(layout, run_root / "diagnostics" / "machine_diagnostics.json")

    if is_active:
        assert active_record is not None
        merged: dict[str, Any] = dict(active_record)
    else:
        if history_record is None and run_json is None:
            raise ArchiveError("RUN_NOT_FOUND", "找不到这次运行记录，无法归档。")
        merged = {}
        if run_json is not None:
            merged.update(run_json)
        if history_record is not None:
            merged.update(history_record)
            # 历史记录若缺 purpose_saves，从 run.json 补齐（不改写原文件）
            if "purpose_saves" not in merged and run_json is not None and "purpose_saves" in run_json:
                merged["purpose_saves"] = run_json["purpose_saves"]
        if settlement_json is not None and "disposition" not in merged:
            if type(settlement_json.get("disposition")) is str:
                merged["disposition"] = settlement_json["disposition"]

    if merged.get("package_id") != manifest.package_id:
        raise ArchiveError("RUN_PACKAGE_MISMATCH", "该运行记录不属于当前功能，无法归档。")
    return merged, is_active, machine_diag


def _formal_candidate_artifacts(
    manifest: PhaseBManifest,
    run_record: Mapping[str, Any],
    *,
    is_active: bool,
    machine_diag: Mapping[str, Any] | None,
) -> tuple[list[dict[str, Any]], list[str]]:
    """按方案 §2.2 第 5 条（M3-A2）确定本次运行实际生成的正式输出候选与分母 deliverable_id 列表。"""
    raw_list: list[Any] = []
    if is_active:
        if isinstance(run_record.get("candidate_artifacts"), list) and run_record["candidate_artifacts"]:
            raw_list = list(run_record["candidate_artifacts"])
        elif machine_diag is not None:
            if isinstance(machine_diag.get("candidates"), list) and machine_diag["candidates"]:
                raw_list = list(machine_diag["candidates"])
            elif isinstance(machine_diag.get("candidate_artifacts"), list) and machine_diag["candidate_artifacts"]:
                raw_list = list(machine_diag["candidate_artifacts"])
    else:
        # 已结束运行优先读 machine_diagnostics.json（避免分用途部分保存后 history.candidate_artifacts 被裁剪）
        if machine_diag is not None:
            if isinstance(machine_diag.get("candidates"), list) and machine_diag["candidates"]:
                raw_list = list(machine_diag["candidates"])
            elif isinstance(machine_diag.get("candidate_artifacts"), list) and machine_diag["candidate_artifacts"]:
                raw_list = list(machine_diag["candidate_artifacts"])
        if not raw_list and isinstance(run_record.get("candidate_artifacts"), list):
            raw_list = list(run_record["candidate_artifacts"])

    # 合并 run_record 中可能额外记录的正式候选（按 filename 去重）
    seen_filenames: set[str] = set()
    formal_artifacts: list[dict[str, Any]] = []
    for source_list in (
        raw_list,
        run_record.get("candidate_artifacts") if isinstance(run_record.get("candidate_artifacts"), list) else [],
    ):
        for item in source_list:
            if not isinstance(item, dict) or item.get("formal") is not True:
                continue
            deliverable_id = item.get("deliverable_id")
            filename = item.get("filename")
            if type(deliverable_id) is not str or not deliverable_id or type(filename) is not str or not filename:
                continue
            key = filename.casefold()
            if key in seen_filenames:
                continue
            seen_filenames.add(key)
            formal_artifacts.append(dict(item))

    if formal_artifacts:
        denominator_ids: list[str] = []
        for item in formal_artifacts:
            did = str(item["deliverable_id"])
            if did not in denominator_ids:
                denominator_ids.append(did)
        return formal_artifacts, denominator_ids

    # 没有候选的失败或放弃运行，才回退用包声明中 formal=True 的输出作未保存提示分母
    fallback_ids = [item.deliverable_id for item in manifest.deliverables if item.formal]
    return [], fallback_ids


def _saved_deliverable_ids(
    run_record: Mapping[str, Any],
    denominator_ids: list[str],
    *,
    is_active: bool,
) -> set[str]:
    """按方案 §2.2 第 5 条判定本次运行已保存的正式输出 deliverable_id 集合。"""
    purpose_saves = run_record.get("purpose_saves")
    if isinstance(purpose_saves, dict) and len(purpose_saves) > 0:
        return {
            str(did)
            for did, status in purpose_saves.items()
            if isinstance(status, dict) and status.get("state") == "saved"
        }
    disposition = (
        run_record.get("settlement_disposition")
        if is_active
        else (run_record.get("disposition") or run_record.get("settlement_disposition"))
    )
    if disposition == "COMMITTED":
        return set(denominator_ids)
    return set()


def _deliverable_display_name(manifest: PhaseBManifest, deliverable_id: str) -> str:
    try:
        return manifest.deliverable(deliverable_id).display_name
    except KeyError:
        return deliverable_id


def _material_declaration(manifest: PhaseBManifest, material_id: str):
    try:
        return manifest.material(material_id)
    except KeyError:
        return None


def _run_saved_deliverables_and_files(
    layout: WorkspaceLayout,
    manifest: PhaseBManifest,
    run_id: str,
    history_record: Mapping[str, Any],
) -> tuple[set[str], set[str], bool]:
    """返回某次已结束 COMMITTED 运行实际保存过的 `(deliverable_ids, lower_rel_paths, is_purpose_mode)`。"""
    purpose_saves = history_record.get("purpose_saves")
    if not isinstance(purpose_saves, dict):
        try:
            run_json = _read_workspace_json(layout, layout.run_root(run_id) / "run.json")
        except WorkspaceContractError:
            run_json = None
        if run_json is not None and isinstance(run_json.get("purpose_saves"), dict):
            purpose_saves = run_json["purpose_saves"]

    try:
        machine_diag = _read_workspace_json(
            layout,
            layout.run_root(run_id) / "diagnostics" / "machine_diagnostics.json",
        )
    except WorkspaceContractError:
        machine_diag = None
    formal_artifacts, denom = _formal_candidate_artifacts(
        manifest,
        history_record,
        is_active=False,
        machine_diag=machine_diag,
    )
    is_purpose_mode = isinstance(purpose_saves, dict) and len(purpose_saves) > 0
    if is_purpose_mode:
        assert isinstance(purpose_saves, dict)
        saved_ids = {
            str(did)
            for did, st in purpose_saves.items()
            if isinstance(st, dict) and st.get("state") == "saved"
        }
    else:
        saved_ids = set(denom)
    saved_paths = {
        str(art["filename"]).casefold()
        for art in formal_artifacts
        if str(art["deliverable_id"]) in saved_ids
    }
    return saved_ids, saved_paths, is_purpose_mode


def _find_subsequent_replacing_run(
    layout: WorkspaceLayout,
    manifest: PhaseBManifest,
    target_run_id: str,
    target_time_ns: int,
    deliverable_id: str,
    rel_path_posix: str,
) -> tuple[str, datetime | None] | None:
    """按保存时间顺序找 target_run_id 之后第一个已结束且保存过同一用途/同一文件的运行（归档 §7、M1-A2）。"""
    if not layout.history.exists() or not layout.history.is_dir() or _is_link_or_junction(layout.history):
        return None
    later_runs: list[tuple[int, str, datetime | None, dict[str, Any]]] = []
    for path in layout.history.iterdir():
        if path.suffix.casefold() != ".json" or path.is_symlink() or not path.is_file():
            continue
        record = _read_workspace_json(layout, path)
        if record is None:
            continue
        rid = record.get("run_id")
        if (
            type(rid) is not str
            or rid == target_run_id
            or path.stem != rid
            or record.get("package_id") != manifest.package_id
            or record.get("disposition") != "COMMITTED"
        ):
            continue
        dt, sort_ns = _run_observed_time(layout, rid, fallback_path=path)
        if sort_ns <= target_time_ns:
            continue
        later_runs.append((sort_ns, rid, dt, record))

    later_runs.sort(key=lambda item: (item[0], item[1]))
    rel_lower = rel_path_posix.casefold()
    for _, rid, dt, record in later_runs:
        saved_ids, saved_paths, is_purpose_mode = _run_saved_deliverables_and_files(
            layout, manifest, rid, record
        )
        if deliverable_id in saved_ids or rel_lower in saved_paths:
            return rid, dt
        # 非分用途整批提交会整体替换 outputs/current；若该次备份中恰好保留着目标相对路径，也说明被这次替换
        if not is_purpose_mode:
            candidate_backup = layout.state_backups / rid / "outputs" / Path(rel_path_posix)
            if candidate_backup.exists() and not candidate_backup.is_symlink() and candidate_backup.is_file():
                return rid, dt
    return None


def _locate_formal_output_source(
    layout: WorkspaceLayout,
    manifest: PhaseBManifest,
    run_id: str,
    run_time_ns: int,
    deliverable_id: str,
    rel_path_posix: str,
) -> tuple[Path | None, str | None, str | None]:
    """定位一份已保存正式输出的实际源文件。

    返回 `(source_path, source_note, unavailable_reason)`。
    """
    safe_rel = validate_package_relative_path(rel_path_posix)
    replacer = _find_subsequent_replacing_run(
        layout, manifest, run_id, run_time_ns, deliverable_id, safe_rel
    )
    if replacer is not None:
        next_run_id, next_dt = replacer
        backup_path = ensure_contained(
            layout.root,
            layout.state_backups / next_run_id / "outputs" / Path(safe_rel),
        )
        if backup_path.exists() and not _is_link_or_junction(backup_path) and backup_path.is_file():
            note = f"取自历史备份（被 {_format_cn_time(next_dt)} 的运行替换前）"
            return backup_path, note, None
        return (
            None,
            None,
            f"该输出已被 {_format_cn_time(next_dt)} 的运行替换，但历史备份中找不到替换前的文件，本次不归档。",
        )

    current_path = ensure_contained(
        layout.root,
        layout.formal_output_current / Path(safe_rel),
    )
    if current_path.exists() and not _is_link_or_junction(current_path) and current_path.is_file():
        return current_path, None, None
    return None, None, "当前正式输出文件夹中已找不到该文件，本次不归档。"


def _resolve_material_snapshot(
    layout: WorkspaceLayout,
    snapshot_raw: object,
    *,
    role: str,
    material_id: str,
    expected_sha: str,
) -> tuple[Path | None, int | None, str | None, bool, str | None]:
    """解析并校验运行快照文件；支持工作区迁移后在当前工作区内按角色回退定位并强制核对 SHA-256。

    返回 `(snap_path, snap_size, verified_sha, is_unreadable, error_message)`。
    """
    if type(snapshot_raw) is not str or not snapshot_raw.strip():
        return None, None, None, False, "本次运行记录缺少原文件副本路径，无法归档该文件。"

    raw_p = Path(snapshot_raw)
    primary = raw_p if raw_p.is_absolute() else (layout.root / raw_p)
    try:
        checked_primary = ensure_regular_file(layout.root, primary, must_exist=True)
    except WorkspaceContractError:
        checked_primary = None

    if checked_primary is not None:
        try:
            actual_size, actual_sha = _safe_sha256(checked_primary)
        except OSError:
            return (
                None,
                None,
                None,
                True,
                "无法读取本次运行留存的原文件副本（可能正被其他程序打开），本次记为未完成，关闭后可重试。",
            )
        if expected_sha and actual_sha != expected_sha:
            return None, None, None, False, "运行留存的原文件副本内容核对不一致，本次无法归档该文件。"
        return checked_primary, actual_size, actual_sha, False, None

    # 工作区经官方“迁移保存位置”或复制到新目录后，旧历史里的 snapshot_path 仍保留原绝对路径；
    # 在当前工作区内按 role 顺序回退查找同名快照，并强制要求 SHA-256 与记录完全一致。
    snap_name = raw_p.name
    if (
        not snap_name
        or snap_name in {".", ".."}
        or "/" in snap_name
        or "\\" in snap_name
        or "\x00" in snap_name
    ):
        return None, None, None, False, "找不到本次运行留存的原文件副本，无法归档该文件。"

    slot_order = (layout.references, layout.inputs) if role == "reference" else (layout.inputs, layout.references)
    fallback_candidates: list[Path] = []
    if material_id and "/" not in material_id and "\\" not in material_id and material_id not in {".", ".."}:
        for slot in slot_order:
            fallback_candidates.append(slot / material_id / snap_name)
    for slot in slot_order:
        fallback_candidates.append(slot / snap_name)

    saw_unreadable = False
    saw_mismatch = False
    for fb in fallback_candidates:
        try:
            checked_fb = ensure_regular_file(layout.root, fb, must_exist=True)
        except WorkspaceContractError:
            continue
        try:
            actual_size, actual_sha = _safe_sha256(checked_fb)
        except OSError:
            saw_unreadable = True
            continue
        if expected_sha and actual_sha == expected_sha:
            return checked_fb, actual_size, actual_sha, False, None
        saw_mismatch = True

    if saw_unreadable:
        return (
            None,
            None,
            None,
            True,
            "无法读取本次运行留存的原文件副本（可能正被其他程序打开），本次记为未完成，关闭后可重试。",
        )
    if saw_mismatch:
        return None, None, None, False, "运行留存的原文件副本内容核对不一致，本次无法归档该文件。"
    return None, None, None, False, "找不到本次运行留存的原文件副本，无法归档该文件。"


def _resolve_intake_root(workspace_root: Path, intake_root: Path | None) -> Path | None:
    if intake_root is not None:
        return Path(os.path.abspath(intake_root))
    try:
        return _user_intake_root(workspace_root)
    except IncomingContractError:
        return None


def _load_import_registry_entries(intake_root: Path | None) -> list[dict[str, Any]]:
    if intake_root is None:
        return []
    registry_path = intake_root.parent / IMPORT_REGISTRY_FILENAME
    data = _read_json_loose(registry_path)
    if data is None or data.get("schema_version") != IMPORT_REGISTRY_SCHEMA:
        return []
    entries = data.get("entries")
    if not isinstance(entries, list):
        return []
    return [item for item in entries if isinstance(item, dict)]


def _is_imported_from_external_source(
    registry_entries: list[dict[str, Any]],
    *,
    material_id: str,
    source_name: str,
    sha256: str,
) -> bool:
    """判断是否从外部来源文件夹导入（`origin == "page-upload"` 属工作页上传，照常移走）。"""
    exact_matches = [
        entry
        for entry in registry_entries
        if entry.get("material_id") == material_id
        and entry.get("sha256") == sha256
        and str(entry.get("stored_name") or "").casefold() == source_name.casefold()
    ]
    candidates = exact_matches or [
        entry
        for entry in registry_entries
        if entry.get("material_id") == material_id and entry.get("sha256") == sha256
    ]
    if not candidates:
        return False
    latest = candidates[-1]
    origin = latest.get("origin")
    return type(origin) is str and bool(origin.strip()) and origin != PAGE_UPLOAD_ORIGIN


# ---------------------------------------------------------------------------
# 4. 归档预检与规划（plan_archive）
# ---------------------------------------------------------------------------

def _inspect_existing_option(archive_root: Path, path: Path, *, is_recorded: bool = False) -> ExistingTargetOption:
    rel = _normalize_archive_relative(archive_root, path)
    size_bytes: int | None = None
    sha256: str | None = None
    modified_at: str | None = None
    try:
        st = path.stat()
        modified_at = datetime.fromtimestamp(st.st_mtime, tz=timezone.utc).astimezone().isoformat(timespec="seconds")
        size_bytes, sha256 = _safe_sha256(path)
    except OSError:
        pass
    return ExistingTargetOption(
        relative_path=rel,
        filename=path.name,
        size_bytes=size_bytes,
        sha256=sha256,
        modified_at=modified_at,
        is_recorded_target=is_recorded,
    )


def plan_archive(
    workspace_root: Path,
    manifest: PhaseBManifest,
    run_id: str,
    archive_root: str | Path | None,
    *,
    now: datetime | None = None,
    intake_root: Path | None = None,
) -> ArchivePlan:
    """对指定运行做归档预检，返回供确认页展示和执行使用的 `ArchivePlan`。"""
    if not isinstance(manifest, PhaseBManifest):
        raise TypeError("manifest must be a PhaseBManifest")
    current_time = _now_local(now)
    today = current_time.strftime("%Y%m%d")
    layout = WorkspaceLayout.at(Path(workspace_root))
    package_display = manifest.display_name
    archive_package_dir = _sanitize_archive_segment(manifest.display_name, label="功能")

    run_record, is_active, machine_diag = _load_run_context(layout, manifest, run_id)
    fallback_time_path = layout.active_run_record if is_active else (layout.history / f"{run_id}.json")
    _, run_time_ns = _run_observed_time(layout, run_id, fallback_path=fallback_time_path)

    # 1. 校验归档根目录
    resolved_archive_root, root_error, root_missing = validate_archive_root(archive_root, check_writable=True)

    # 2. 判定本次运行实际生成的正式输出、已保存与未保存清单
    formal_artifacts, denominator_ids = _formal_candidate_artifacts(
        manifest, run_record, is_active=is_active, machine_diag=machine_diag
    )
    saved_ids = _saved_deliverable_ids(run_record, denominator_ids, is_active=is_active)
    unsaved_names = tuple(
        _deliverable_display_name(manifest, did)
        for did in denominator_ids
        if did not in saved_ids
    )
    unsaved_warning = (
        f"这次运行还有{'、'.join(unsaved_names)}没有保存，这些输出不归档，仍会从输入文件夹移走原单。"
        if unsaved_names
        else None
    )

    # 若根目录不可用，提前返回可读计划（带未保存提醒与根目录错误）
    if resolved_archive_root is None:
        return ArchivePlan(
            workspace_root=layout.root,
            run_id=run_id,
            package_id=manifest.package_id,
            package_display_name=package_display,
            is_active_run=is_active,
            archive_root=None,
            archive_root_missing=root_missing,
            archive_root_error=root_error,
            archive_month=None,
            month_fallback=False,
            month_source_note="",
            unsaved_outputs=unsaved_names,
            unsaved_warning=unsaved_warning,
            items=(),
            conflicts=(),
            can_execute=False,
            planned_at=current_time.isoformat(timespec="seconds"),
        )

    # 3. 定位本次要归档的正式输出源文件，并扫描确定归档年月
    saved_output_specs: list[dict[str, Any]] = []
    date_scan_paths: list[Path] = []
    for art in formal_artifacts:
        did = str(art["deliverable_id"])
        if did not in saved_ids:
            continue
        rel_posix = validate_package_relative_path(str(art["filename"]))
        cat_display = _deliverable_display_name(manifest, did)
        cat_archive_dir = _sanitize_archive_segment(cat_display, label="输出类别")
        src_path, source_note, unavailable_reason = _locate_formal_output_source(
            layout, manifest, run_id, run_time_ns, did, rel_posix
        )
        src_sha: str | None = None
        src_size: int | None = None
        source_unreadable = False
        if src_path is not None:
            try:
                src_size, src_sha = _safe_sha256(src_path)
                date_scan_paths.append(src_path)
            except OSError:
                unavailable_reason = "无法读取正式输出文件（可能正被其他程序打开），本次记为未完成，关闭后可重试。"
                source_unreadable = True
        saved_output_specs.append(
            {
                "item_key": f"output:{did}:{rel_posix}",
                "deliverable_id": did,
                "category_name": cat_display,
                "archive_category_dir": cat_archive_dir,
                "source_name": Path(rel_posix).name,
                "source_path": src_path,
                "source_sha256": src_sha,
                "source_size_bytes": src_size,
                "source_note": source_note,
                "unavailable_reason": unavailable_reason,
                "source_unreadable": source_unreadable,
            }
        )

    archive_month, month_fallback, month_source_note = detect_archive_month(
        date_scan_paths, now=current_time
    )

    # 4. 读取既有归档记录（仅当 archive_root 一致时用于重试/再次归档定位）
    existing_record = load_archive_record(layout.root, run_id)
    same_root_record = (
        existing_record
        if existing_record is not None
        and _normalize_root_key(existing_record.get("archive_root")) == _normalize_root_key(resolved_archive_root)
        else None
    )
    recorded_entries: dict[str, dict[str, Any]] = (
        {
            str(k): v
            for k, v in same_root_record.get("entries", {}).items()
            if isinstance(v, dict)
        }
        if same_root_record is not None and isinstance(same_root_record.get("entries"), dict)
        else {}
    )

    # 5. 规划每一份正式输出
    plan_items: list[ArchivePlanItem] = []
    reserved_per_dir: dict[Path, set[str]] = {}

    for spec in saved_output_specs:
        item_key = spec["item_key"]
        category_name = spec["category_name"]
        archive_category_dir = spec["archive_category_dir"]
        source_name = spec["source_name"]
        src_path = spec["source_path"]
        src_sha = spec["source_sha256"]
        src_size = spec["source_size_bytes"]
        source_note = spec["source_note"]

        if spec.get("source_unreadable"):
            plan_items.append(
                ArchivePlanItem(
                    item_key=item_key,
                    kind="output",
                    category_name=category_name,
                    source_name=source_name,
                    deliverable_id=spec["deliverable_id"],
                    material_id=None,
                    role=None,
                    source_path=src_path,
                    source_sha256=None,
                    source_size_bytes=None,
                    intake_path=None,
                    should_remove_original=False,
                    plan_action=PLAN_ACTION_SOURCE_UNREADABLE,
                    action_label="暂时无法读取（待重试）",
                    target_relative_path=None,
                    target_display_path="",
                    reason=spec["unavailable_reason"] or "文件暂时无法读取（可能正被其他程序打开），关闭后可重试。",
                    source_note=source_note,
                )
            )
            continue

        if src_path is None or src_sha is None:
            plan_items.append(
                ArchivePlanItem(
                    item_key=item_key,
                    kind="output",
                    category_name=category_name,
                    source_name=source_name,
                    deliverable_id=spec["deliverable_id"],
                    material_id=None,
                    role=None,
                    source_path=None,
                    source_sha256=None,
                    source_size_bytes=None,
                    intake_path=None,
                    should_remove_original=False,
                    plan_action=PLAN_ACTION_UNAVAILABLE,
                    action_label="不归档",
                    target_relative_path=None,
                    target_display_path="",
                    reason=spec["unavailable_reason"] or "找不到正式输出文件，本次不归档。",
                    source_note=source_note,
                )
            )
            continue

        record_missing_note: str | None = None
        rec = recorded_entries.get(item_key)
        if rec is not None and type(rec.get("target_relative_path")) is str:
            rec_rel = str(rec["target_relative_path"])
            try:
                rec_path = ensure_contained(resolved_archive_root, resolved_archive_root / Path(rec_rel))
            except WorkspaceContractError:
                rec_path = None
            if rec_path is not None and rec_path.exists() and not _is_link_or_junction(rec_path) and rec_path.is_file():
                try:
                    _, rec_actual_sha = _safe_sha256(rec_path)
                except OSError:
                    rec_actual_sha = None
                if rec_actual_sha == src_sha:
                    reason = "已在归档目录中，已有相同内容，已跳过。"
                    if source_note:
                        reason = f"{source_note}；{reason}"
                    plan_items.append(
                        ArchivePlanItem(
                            item_key=item_key,
                            kind="output",
                            category_name=category_name,
                            source_name=source_name,
                            deliverable_id=spec["deliverable_id"],
                            material_id=None,
                            role=None,
                            source_path=src_path,
                            source_sha256=src_sha,
                            source_size_bytes=src_size,
                            intake_path=None,
                            should_remove_original=False,
                            plan_action=PLAN_ACTION_SKIP,
                            action_label="跳过（已有相同内容）",
                            target_relative_path=rec_rel,
                            target_display_path=_display_rel_path(rec_rel),
                            reason=reason,
                            source_note=source_note,
                            is_repeat_same_run=True,
                        )
                    )
                    continue
                # 先检查同目录同基名文件（如另存为 X_1.xlsx 后在更新记录前中断）：内容完全一致则按已有跳过并补同步记录
                matched_repeat = _find_same_content_output(rec_path.parent, source_name, src_sha)
                if matched_repeat is not None:
                    matched_rel = _normalize_archive_relative(resolved_archive_root, matched_repeat)
                    reason = f"已在归档目录中（{matched_repeat.name}），已有相同内容，已跳过。"
                    if source_note:
                        reason = f"{source_note}；{reason}"
                    plan_items.append(
                        ArchivePlanItem(
                            item_key=item_key,
                            kind="output",
                            category_name=category_name,
                            source_name=source_name,
                            deliverable_id=spec["deliverable_id"],
                            material_id=None,
                            role=None,
                            source_path=src_path,
                            source_sha256=src_sha,
                            source_size_bytes=src_size,
                            intake_path=None,
                            should_remove_original=False,
                            plan_action=PLAN_ACTION_SKIP,
                            action_label="跳过（已有相同内容）",
                            target_relative_path=matched_rel,
                            target_display_path=_display_rel_path(matched_rel),
                            reason=reason,
                            source_note=source_note,
                            is_repeat_same_run=True,
                        )
                    )
                    continue
                # 记录位置的文件仍在但内容已不同（例如归档后上游输出被改过）：
                # 归档 §4 & §5：问替换还是另存，替换的就是记录里那一份，不用再选。
                reserved = reserved_per_dir.setdefault(rec_path.parent, set())
                save_as_name = _next_numbered_name(rec_path.parent, source_name, reserved)
                reserved.add(save_as_name)
                save_as_rel = _normalize_archive_relative(resolved_archive_root, rec_path.parent / save_as_name)
                opt = _inspect_existing_option(resolved_archive_root, rec_path, is_recorded=True)
                reason = f"本次输出内容与已归档的“{rec_path.name}”不同，请选择替换该版本或另存为另一份。"
                if source_note:
                    reason = f"{source_note}；{reason}"
                plan_items.append(
                    ArchivePlanItem(
                        item_key=item_key,
                        kind="output",
                        category_name=category_name,
                        source_name=source_name,
                        deliverable_id=spec["deliverable_id"],
                        material_id=None,
                        role=None,
                        source_path=src_path,
                        source_sha256=src_sha,
                        source_size_bytes=src_size,
                        intake_path=None,
                        should_remove_original=False,
                        plan_action=PLAN_ACTION_CONFLICT,
                        action_label="需要选择（替换或另存）",
                        target_relative_path=rec_rel,
                        target_display_path=_display_rel_path(rec_rel),
                        reason=reason,
                        source_note=source_note,
                        needs_decision=True,
                        is_repeat_same_run=True,
                        replace_candidates=(opt,),
                        save_as_preview_relative_path=save_as_rel,
                    )
                )
                continue
            else:
                record_missing_note = f"上次归档位置（{_display_rel_path(rec_rel)}）的文件已被移走或删除，将按未归档重新处理。"

        # 常规目标文件夹同名检测（只看本次目标文件夹，遍历同基名各份含 X.xlsx、X_1.xlsx…）
        dest_dir = ensure_contained(
            resolved_archive_root,
            resolved_archive_root / archive_month / archive_package_dir / archive_category_dir,
        )
        reserved = reserved_per_dir.setdefault(dest_dir, set())
        desired_rel = _normalize_archive_relative(resolved_archive_root, dest_dir / source_name)
        matched_same_content = _find_same_content_output(dest_dir, source_name, src_sha)
        if matched_same_content is not None:
            matched_rel = _normalize_archive_relative(resolved_archive_root, matched_same_content)
            same_note = (
                "已在归档目录中，已有相同内容，已跳过。"
                if matched_same_content.name.casefold() == source_name.casefold()
                else f"已在归档目录中（{matched_same_content.name}），已有相同内容，已跳过。"
            )
            parts = [p for p in (source_note, record_missing_note, same_note) if p]
            plan_items.append(
                ArchivePlanItem(
                    item_key=item_key,
                    kind="output",
                    category_name=category_name,
                    source_name=source_name,
                    deliverable_id=spec["deliverable_id"],
                    material_id=None,
                    role=None,
                    source_path=src_path,
                    source_sha256=src_sha,
                    source_size_bytes=src_size,
                    intake_path=None,
                    should_remove_original=False,
                    plan_action=PLAN_ACTION_SKIP,
                    action_label="跳过（已有相同内容）",
                    target_relative_path=matched_rel,
                    target_display_path=_display_rel_path(matched_rel),
                    reason="；".join(parts),
                    source_note=source_note,
                    record_missing_note=record_missing_note,
                )
            )
            continue

        existing_exact = next(
            (p for p in _iter_regular_files(dest_dir) if p.name.casefold() == source_name.casefold()),
            None,
        )
        if existing_exact is None and source_name.casefold() not in {n.casefold() for n in reserved}:
            reserved.add(source_name)
            parts = [p for p in (source_note, record_missing_note) if p]
            reason = "；".join(parts) if parts else "直接放入目标文件夹。"
            plan_items.append(
                ArchivePlanItem(
                    item_key=item_key,
                    kind="output",
                    category_name=category_name,
                    source_name=source_name,
                    deliverable_id=spec["deliverable_id"],
                    material_id=None,
                    role=None,
                    source_path=src_path,
                    source_sha256=src_sha,
                    source_size_bytes=src_size,
                    intake_path=None,
                    should_remove_original=False,
                    plan_action=PLAN_ACTION_COPY,
                    action_label="复制",
                    target_relative_path=desired_rel,
                    target_display_path=_display_rel_path(desired_rel),
                    reason=reason,
                    source_note=source_note,
                    record_missing_note=record_missing_note,
                )
            )
            continue

        # 正式输出同名异内容：列出目录里同基名各份（含 X_1.xlsx），无默认值
        same_base = _same_base_output_files(dest_dir, source_name)
        options = tuple(_inspect_existing_option(resolved_archive_root, p) for p in same_base)
        save_as_name = _next_numbered_name(dest_dir, source_name, reserved)
        reserved.add(save_as_name)
        save_as_rel = _normalize_archive_relative(resolved_archive_root, dest_dir / save_as_name)
        parts = [
            p
            for p in (
                source_note,
                record_missing_note,
                f"目标文件夹中已有同名但内容不同的文件，请选择“替换（这是新版本）”或“另存为另一份”。",
            )
            if p
        ]
        plan_items.append(
            ArchivePlanItem(
                item_key=item_key,
                kind="output",
                category_name=category_name,
                source_name=source_name,
                deliverable_id=spec["deliverable_id"],
                material_id=None,
                role=None,
                source_path=src_path,
                source_sha256=src_sha,
                source_size_bytes=src_size,
                intake_path=None,
                should_remove_original=False,
                plan_action=PLAN_ACTION_CONFLICT,
                action_label="需要选择（替换或另存）",
                target_relative_path=desired_rel,
                target_display_path=_display_rel_path(desired_rel),
                reason="；".join(parts),
                source_note=source_note,
                needs_decision=True,
                is_repeat_same_run=False,
                replace_candidates=options,
                save_as_preview_relative_path=save_as_rel,
                record_missing_note=record_missing_note,
            )
        )

    # 6. 规划输入文件与参考资料（复制源一律取运行快照）
    resolved_intake_root = _resolve_intake_root(layout.root, intake_root)
    registry_entries = _load_import_registry_entries(resolved_intake_root)
    raw_materials = run_record.get("material_snapshots")
    if not isinstance(raw_materials, list) and machine_diag is not None:
        raw_materials = machine_diag.get("materials")
    material_list = [item for item in raw_materials if isinstance(item, dict)] if isinstance(raw_materials, list) else []

    external_source_keys: set[str] = set()
    seen_material_keys: dict[str, int] = {}
    for mat in material_list:
        material_id = str(mat.get("material_id") or "")
        role = str(mat.get("role") or "")
        source_name = str(mat.get("source_name") or "")
        expected_sha = str(mat.get("sha256") or "")
        snapshot_raw = mat.get("snapshot_path")
        if not material_id or not source_name:
            continue

        decl = _material_declaration(manifest, material_id)
        category_name = decl.display_name if decl is not None else material_id
        archive_category_dir = _sanitize_archive_segment(category_name, label="材料类别")
        base_key = f"material:{material_id}:{source_name}"
        dup_idx = seen_material_keys.get(base_key, 0)
        seen_material_keys[base_key] = dup_idx + 1
        item_key = base_key if dup_idx == 0 else f"{base_key}#{dup_idx}"

        # 核对运行快照存在且 sha256 一致（区分永久缺失与暂时被占用读不了，并兼容迁移工作区）
        snap_path, snap_size, verified_sha, snap_unreadable, snap_error = _resolve_material_snapshot(
            layout,
            snapshot_raw,
            role=role,
            material_id=material_id,
            expected_sha=expected_sha,
        )
        if verified_sha is not None:
            expected_sha = verified_sha

        # 确认页和结果页都要说明来源文件夹中的原件保留。
        from_external_source = _is_imported_from_external_source(
            registry_entries,
            material_id=material_id,
            source_name=source_name,
            sha256=expected_sha,
        )
        if from_external_source:
            external_source_keys.add(item_key)

        if snap_unreadable:
            plan_items.append(
                ArchivePlanItem(
                    item_key=item_key,
                    kind="material",
                    category_name=category_name,
                    source_name=source_name,
                    deliverable_id=None,
                    material_id=material_id,
                    role=role,
                    source_path=None,
                    source_sha256=expected_sha or None,
                    source_size_bytes=None,
                    intake_path=None,
                    should_remove_original=False,
                    plan_action=PLAN_ACTION_SOURCE_UNREADABLE,
                    action_label="暂时无法读取（待重试）",
                    target_relative_path=None,
                    target_display_path="",
                    reason=snap_error or "原文件副本暂时无法读取，关闭占用程序后可重试。",
                )
            )
            continue

        if snap_path is None:
            plan_items.append(
                ArchivePlanItem(
                    item_key=item_key,
                    kind="material",
                    category_name=category_name,
                    source_name=source_name,
                    deliverable_id=None,
                    material_id=material_id,
                    role=role,
                    source_path=None,
                    source_sha256=expected_sha or None,
                    source_size_bytes=None,
                    intake_path=None,
                    should_remove_original=False,
                    plan_action=PLAN_ACTION_UNAVAILABLE,
                    action_label="不归档",
                    target_relative_path=None,
                    target_display_path="",
                    reason=snap_error or "找不到运行原文件副本，本次不归档。",
                )
            )
            continue

        eligible_for_move = role == "primary_input" or (role == "update_input" and not from_external_source)
        intake_file: Path | None = None
        intake_state = "missing"
        if eligible_for_move:
            intake_file, intake_state = _inspect_current_intake_file(
                resolved_intake_root, category_name, source_name
            )

        # 检查既有归档记录（重试与再次归档）
        record_missing_note = None
        rec = recorded_entries.get(item_key)
        if rec is not None and type(rec.get("target_relative_path")) is str:
            rec_rel = str(rec["target_relative_path"])
            try:
                rec_path = ensure_contained(resolved_archive_root, resolved_archive_root / Path(rec_rel))
            except WorkspaceContractError:
                rec_path = None
            rec_exists = (
                rec_path is not None
                and rec_path.exists()
                and not _is_link_or_junction(rec_path)
                and rec_path.is_file()
            )
            rec_actual_sha: str | None = None
            if rec_exists:
                assert rec_path is not None
                try:
                    _, rec_actual_sha = _safe_sha256(rec_path)
                except OSError:
                    rec_actual_sha = None

            # 场景 A：上次记为“已复制、待移走”（M1-P5 重试时只认当前工作区输入文件夹，严禁使用记录中的旧绝对路径读/删文件）
            if rec.get("status") == RECORD_STATUS_COPIED_PENDING_REMOVAL and rec_exists and rec_actual_sha == expected_sha:
                checked_intake, pending_intake_state = _inspect_current_intake_file(
                    resolved_intake_root, category_name, source_name
                )
                if pending_intake_state == "missing":
                    plan_items.append(
                        ArchivePlanItem(
                            item_key=item_key,
                            kind="material",
                            category_name=category_name,
                            source_name=source_name,
                            deliverable_id=None,
                            material_id=material_id,
                            role=role,
                            source_path=snap_path,
                            source_sha256=expected_sha,
                            source_size_bytes=snap_size,
                            intake_path=None,
                            should_remove_original=False,
                            plan_action=PLAN_ACTION_REMOVE_ORIGINAL_ONLY,
                            action_label="更新状态（输入文件夹中已没有该文件）",
                            target_relative_path=rec_rel,
                            target_display_path=_display_rel_path(rec_rel),
                            reason="归档目录中的文件已就位，输入文件夹中未找到该文件，不执行移走，确认后更新归档状态。",
                            is_repeat_same_run=True,
                        )
                    )
                    continue
                if pending_intake_state == "invalid" or checked_intake is None:
                    plan_items.append(
                        ArchivePlanItem(
                            item_key=item_key,
                            kind="material",
                            category_name=category_name,
                            source_name=source_name,
                            deliverable_id=None,
                            material_id=material_id,
                            role=role,
                            source_path=snap_path,
                            source_sha256=expected_sha,
                            source_size_bytes=snap_size,
                            intake_path=None,
                            should_remove_original=False,
                            plan_action=PLAN_ACTION_REMOVE_ORIGINAL_ONLY,
                            action_label="留在原处（输入文件夹中的文件已变化）",
                            target_relative_path=rec_rel,
                            target_display_path=_display_rel_path(rec_rel),
                            reason="归档目录中的文件已就位，但输入文件夹中的文件内容已变化，留在原处。",
                            is_repeat_same_run=True,
                        )
                    )
                    continue
                try:
                    _, intake_sha = _safe_sha256(checked_intake)
                except OSError:
                    intake_sha = None
                if intake_sha is not None and intake_sha != expected_sha:
                    plan_items.append(
                        ArchivePlanItem(
                            item_key=item_key,
                            kind="material",
                            category_name=category_name,
                            source_name=source_name,
                            deliverable_id=None,
                            material_id=material_id,
                            role=role,
                            source_path=snap_path,
                            source_sha256=expected_sha,
                            source_size_bytes=snap_size,
                            intake_path=checked_intake,
                            should_remove_original=False,
                            plan_action=PLAN_ACTION_REMOVE_ORIGINAL_ONLY,
                            action_label="留在原处（输入文件夹中的文件已变化）",
                            target_relative_path=rec_rel,
                            target_display_path=_display_rel_path(rec_rel),
                            reason="归档目录中的文件已就位，但输入文件夹中的文件内容已变化，留在原处。",
                            is_repeat_same_run=True,
                        )
                    )
                    continue
                plan_items.append(
                    ArchivePlanItem(
                        item_key=item_key,
                        kind="material",
                        category_name=category_name,
                        source_name=source_name,
                        deliverable_id=None,
                        material_id=material_id,
                        role=role,
                        source_path=snap_path,
                        source_sha256=expected_sha,
                        source_size_bytes=snap_size,
                        intake_path=checked_intake,
                        should_remove_original=True,
                        plan_action=PLAN_ACTION_REMOVE_ORIGINAL_ONLY,
                        action_label="从输入文件夹移走（已复制到归档目录）",
                        target_relative_path=rec_rel,
                        target_display_path=_display_rel_path(rec_rel),
                        reason="文件已复制到归档目录，本次只核对并从输入文件夹移走。" + (_SOURCE_RETAINED if from_external_source else ""),
                        is_repeat_same_run=True,
                    )
                )
                continue

            # 场景 B：上次已完成（copied / moved）且归档位置内容相同 -> 跳过
            if rec.get("status") in {RECORD_STATUS_COPIED, RECORD_STATUS_MOVED} and rec_exists and rec_actual_sha == expected_sha:
                plan_items.append(
                    ArchivePlanItem(
                        item_key=item_key,
                        kind="material",
                        category_name=category_name,
                        source_name=source_name,
                        deliverable_id=None,
                        material_id=material_id,
                        role=role,
                        source_path=snap_path,
                        source_sha256=expected_sha,
                        source_size_bytes=snap_size,
                        intake_path=intake_file,
                        should_remove_original=False,
                        plan_action=PLAN_ACTION_SKIP,
                        action_label="跳过（已有相同内容）",
                        target_relative_path=rec_rel,
                        target_display_path=_display_rel_path(rec_rel),
                        reason="已有相同内容，已跳过。",
                        is_repeat_same_run=True,
                    )
                )
                continue

            if not rec_exists:
                record_missing_note = f"上次归档位置（{_display_rel_path(rec_rel)}）的文件已被移走或删除，将按未归档重新处理。"

        # 评估当前工作区输入文件夹中的文件状态
        should_remove = False
        intake_changed = False
        intake_missing = False
        intake_unreadable = False
        if eligible_for_move:
            if intake_state == "missing":
                intake_missing = True
            elif intake_state == "invalid" or intake_file is None:
                intake_changed = True
            else:
                try:
                    _, intake_sha = _safe_sha256(intake_file)
                    if intake_sha == expected_sha:
                        should_remove = True
                    else:
                        intake_changed = True
                except OSError:
                    # 此时输入文件被打开/暂时不可读，仍计划为移走，执行时再核对并给出“已复制，输入文件夹中的文件待移走”
                    intake_unreadable = True
                    should_remove = True

        # 检查目标目录同名情况（输入/参考资料同名异内容自动另存 _<YYYYMMDD>-<序号>）
        dest_dir = ensure_contained(
            resolved_archive_root,
            resolved_archive_root / archive_month / archive_package_dir / archive_category_dir,
        )
        reserved = reserved_per_dir.setdefault(dest_dir, set())
        existing_exact = next(
            (p for p in _iter_regular_files(dest_dir) if p.name.casefold() == source_name.casefold()),
            None,
        )
        if existing_exact is not None:
            try:
                _, existing_sha = _safe_sha256(existing_exact)
            except OSError:
                existing_sha = None
            if existing_sha == expected_sha:
                exact_rel = _normalize_archive_relative(resolved_archive_root, existing_exact)
                if should_remove:
                    # 目标目录已有同内容文件但本次运行尚无完成记录（如断点后重做），不重复复制，核对后移走输入文件
                    parts = [
                        p
                        for p in (
                            record_missing_note,
                            "归档目录中已有相同内容，核对后将从输入文件夹移走。" + (_SOURCE_RETAINED if from_external_source else ""),
                        )
                        if p
                    ]
                    plan_items.append(
                        ArchivePlanItem(
                            item_key=item_key,
                            kind="material",
                            category_name=category_name,
                            source_name=source_name,
                            deliverable_id=None,
                            material_id=material_id,
                            role=role,
                            source_path=snap_path,
                            source_sha256=expected_sha,
                            source_size_bytes=snap_size,
                            intake_path=intake_file,
                            should_remove_original=True,
                            plan_action=PLAN_ACTION_MOVE,
                            action_label="从输入文件夹移走",
                            target_relative_path=exact_rel,
                            target_display_path=_display_rel_path(exact_rel),
                            reason="；".join(parts),
                            record_missing_note=record_missing_note,
                        )
                    )
                    continue
                if intake_changed:
                    parts = [
                        p
                        for p in (
                            record_missing_note,
                            "输入文件夹中的文件内容已变化，留在原处；归档目录中已有相同内容。",
                        )
                        if p
                    ]
                    plan_items.append(
                        ArchivePlanItem(
                            item_key=item_key,
                            kind="material",
                            category_name=category_name,
                            source_name=source_name,
                            deliverable_id=None,
                            material_id=material_id,
                            role=role,
                            source_path=snap_path,
                            source_sha256=expected_sha,
                            source_size_bytes=snap_size,
                            intake_path=intake_file,
                            should_remove_original=False,
                            plan_action=PLAN_ACTION_COPY_LEAVE_ORIGINAL,
                            action_label="留在原处（已有归档副本）",
                            target_relative_path=exact_rel,
                            target_display_path=_display_rel_path(exact_rel),
                            reason="；".join(parts),
                            record_missing_note=record_missing_note,
                        )
                    )
                    continue
                parts = [p for p in (record_missing_note, "已有相同内容，已跳过。") if p]
                plan_items.append(
                    ArchivePlanItem(
                        item_key=item_key,
                        kind="material",
                        category_name=category_name,
                        source_name=source_name,
                        deliverable_id=None,
                        material_id=material_id,
                        role=role,
                        source_path=snap_path,
                        source_sha256=expected_sha,
                        source_size_bytes=snap_size,
                        intake_path=intake_file,
                        should_remove_original=False,
                        plan_action=PLAN_ACTION_SKIP,
                        action_label="跳过（已有相同内容）",
                        target_relative_path=exact_rel,
                        target_display_path=_display_rel_path(exact_rel),
                        reason="；".join(parts),
                        record_missing_note=record_missing_note,
                    )
                )
                continue

        # 确定目标文件名（无同名直接放入，同名异内容自动另存 _<YYYYMMDD>-<序号>）
        auto_renamed = False
        if existing_exact is not None or source_name.casefold() in {n.casefold() for n in reserved}:
            target_name = _next_dated_name(dest_dir, source_name, today, reserved)
            auto_renamed = True
        else:
            target_name = source_name
        reserved.add(target_name)
        target_rel = _normalize_archive_relative(resolved_archive_root, dest_dir / target_name)

        reason_parts: list[str] = []
        if record_missing_note:
            reason_parts.append(record_missing_note)
        if auto_renamed:
            reason_parts.append(f"目标文件夹已有同名不同内容的文件，将自动另存为“{target_name}”。")

        if should_remove:
            reason_parts.append("先复制到归档目录，核对一致后再从输入文件夹移走。")
            if intake_unreadable:
                reason_parts.append("输入文件夹中的文件目前可能被占用。")
            if from_external_source:
                reason_parts.append(_SOURCE_RETAINED)
            plan_action = PLAN_ACTION_MOVE
            action_label = "从输入文件夹移走"
        elif intake_changed:
            reason_parts.append("输入文件夹中的文件内容已变化，留在原处，本次归档运行当时使用的版本。")
            plan_action = PLAN_ACTION_COPY_LEAVE_ORIGINAL
            action_label = "留在原处（归档当时版本）"
        elif intake_missing:
            reason_parts.append("输入文件夹中已没有该文件，仅归档本次运行使用的版本。")
            plan_action = PLAN_ACTION_COPY
            action_label = "复制（输入文件夹中已没有该文件）"
        elif from_external_source:
            reason_parts.append("只复制到归档目录，输入文件夹中的文件留在原处。" + _SOURCE_RETAINED)
            plan_action = PLAN_ACTION_COPY
            action_label = "复制"
        else:
            if not reason_parts:
                reason_parts.append("参考资料，只复制。")
            plan_action = PLAN_ACTION_COPY
            action_label = "复制"

        plan_items.append(
            ArchivePlanItem(
                item_key=item_key,
                kind="material",
                category_name=category_name,
                source_name=source_name,
                deliverable_id=None,
                material_id=material_id,
                role=role,
                source_path=snap_path,
                source_sha256=expected_sha,
                source_size_bytes=snap_size,
                intake_path=intake_file,
                should_remove_original=should_remove,
                plan_action=plan_action,
                action_label=action_label,
                target_relative_path=target_rel,
                target_display_path=_display_rel_path(target_rel),
                reason="".join(reason_parts),
                record_missing_note=record_missing_note,
            )
        )

    conflicts = tuple(item for item in plan_items if item.needs_decision)
    return ArchivePlan(
        workspace_root=layout.root,
        run_id=run_id,
        package_id=manifest.package_id,
        package_display_name=package_display,
        is_active_run=is_active,
        archive_root=resolved_archive_root,
        archive_root_missing=False,
        archive_root_error=None,
        archive_month=archive_month,
        month_fallback=month_fallback,
        month_source_note=month_source_note,
        unsaved_outputs=unsaved_names,
        unsaved_warning=unsaved_warning,
        items=tuple(plan_items),
        conflicts=conflicts,
        can_execute=True,
        planned_at=current_time.isoformat(timespec="seconds"),
        intake_root=resolved_intake_root,
        external_source_keys=frozenset(external_source_keys),
    )


# ---------------------------------------------------------------------------
# 5. 归档执行（execute_archive）
# ---------------------------------------------------------------------------

def _validate_conflict_decisions(
    plan: ArchivePlan,
    decisions: Mapping[str, ArchiveConflictDecision] | None,
) -> dict[str, ArchiveConflictDecision]:
    """严格校验所有冲突项均已由经办人明确选择，不存在隐式默认值。"""
    provided = dict(decisions) if decisions is not None else {}
    resolved: dict[str, ArchiveConflictDecision] = {}
    for item in plan.conflicts:
        decision = provided.get(item.item_key)
        if not isinstance(decision, ArchiveConflictDecision):
            raise ArchiveError(
                "CONFLICT_DECISION_REQUIRED",
                f"文件“{item.source_name}”存在同名冲突，请先选择“替换（这是新版本）”或“另存为另一份”。",
            )
        if decision.action not in {CONFLICT_ACTION_REPLACE, CONFLICT_ACTION_SAVE_AS}:
            raise ArchiveError(
                "INVALID_CONFLICT_DECISION",
                f"文件“{item.source_name}”的选择无效，请重新选择替换或另存。",
            )
        if decision.action == CONFLICT_ACTION_REPLACE:
            allowed_rels = [opt.relative_path for opt in item.replace_candidates]
            chosen_rel = decision.replace_target_relative_path
            if chosen_rel is None:
                if len(allowed_rels) == 1:
                    chosen_rel = allowed_rels[0]
                else:
                    raise ArchiveError(
                        "REPLACE_TARGET_REQUIRED",
                        f"文件“{item.source_name}”在目标文件夹中存在多份同名文件，请指定要替换哪一份。",
                    )
            elif chosen_rel not in allowed_rels:
                raise ArchiveError(
                    "INVALID_REPLACE_TARGET",
                    f"文件“{item.source_name}”指定的替换目标不在目标文件夹候选列表中。",
                )
            resolved[item.item_key] = ArchiveConflictDecision(
                action=CONFLICT_ACTION_REPLACE,
                replace_target_relative_path=chosen_rel,
            )
        else:
            resolved[item.item_key] = ArchiveConflictDecision(action=CONFLICT_ACTION_SAVE_AS)
    return resolved


def _persist_record_state(
    layout: WorkspaceLayout,
    record_path: Path,
    record: dict[str, Any],
    *,
    incomplete_keys: list[str],
    now_iso: str,
    refresh_archived_at: bool = False,
) -> None:
    entries = record.get("entries", {})
    has_pending_removal = any(
        isinstance(item, dict) and item.get("status") == RECORD_STATUS_COPIED_PENDING_REMOVAL
        for item in entries.values()
    )
    previous_status = record.get("status")
    record["incomplete_keys"] = sorted(set(incomplete_keys))
    new_status = (
        ARCHIVE_STATUS_PARTIAL
        if (has_pending_removal or bool(record["incomplete_keys"]))
        else ARCHIVE_STATUS_ARCHIVED
    )
    record["status"] = new_status
    record["updated_at"] = now_iso
    if not record.get("archived_at") or refresh_archived_at or (
        previous_status == ARCHIVE_STATUS_PARTIAL and new_status == ARCHIVE_STATUS_ARCHIVED
    ):
        record["archived_at"] = now_iso
    _atomic_write_json_file(record_path, record, root=layout.root)


def _execute_replace_file(
    archive_root: Path,
    source_path: Path,
    target_path: Path,
    expected_sha256: str,
    today: str,
) -> str:
    """安全替换归档目录里的既有正式输出：先写新临时文件校验，再把旧版移进 `_旧版`，最后原子替换。"""
    target_rel = _normalize_archive_relative(archive_root, target_path)
    tmp_path = _copy_to_temp_verified(source_path, target_path.parent, expected_sha256)
    old_dest = _next_old_version_path(archive_root, today, target_rel)
    moved_old = False
    try:
        old_dest.parent.mkdir(parents=True, exist_ok=True)
        if target_path.exists() and not _is_link_or_junction(target_path):
            replace_file(target_path, old_dest)
            moved_old = True
        replace_file(tmp_path, target_path)
    except BaseException:
        try:
            tmp_path.unlink(missing_ok=True)
        except OSError:
            pass
        if moved_old and old_dest.exists() and not target_path.exists():
            try:
                replace_file(old_dest, target_path)
            except OSError:
                pass
        raise
    return _normalize_archive_relative(archive_root, old_dest) if moved_old else ""


def _execute_place_new_file(
    source_path: Path,
    target_path: Path,
    expected_sha256: str,
    *,
    allow_existing_same_sha: bool = False,
) -> None:
    """将源文件经同目录临时文件核对后原子放到目标位置，不覆盖已有不同内容文件。"""
    if target_path.exists() and not _is_link_or_junction(target_path) and target_path.is_file():
        _, existing_sha = _safe_sha256(target_path)
        if existing_sha == expected_sha256 and allow_existing_same_sha:
            return
        raise _ArchiveWriteMessageError(f"目标位置已存在文件“{target_path.name}”，已停止覆盖。")
    tmp_path = _copy_to_temp_verified(source_path, target_path.parent, expected_sha256)
    try:
        if target_path.exists() or target_path.is_symlink():
            raise _ArchiveWriteMessageError(f"目标位置已出现同名文件“{target_path.name}”，已停止覆盖。")
        replace_file(tmp_path, target_path)
    except BaseException:
        try:
            tmp_path.unlink(missing_ok=True)
        except OSError:
            pass
        raise


def execute_archive(
    plan: ArchivePlan,
    decisions: Mapping[str, ArchiveConflictDecision] | None = None,
    *,
    now: datetime | None = None,
    step_hook: Callable[[str, ArchivePlanItem], None] | None = None,
) -> ArchiveExecutionResult:
    """按确认后的 `ArchivePlan` 执行归档，每完成 1 个文件立刻原子更新归档记录。"""
    started = time.monotonic()
    if not isinstance(plan, ArchivePlan):
        raise TypeError("plan must be an ArchivePlan")
    if not plan.can_execute or plan.archive_root is None or plan.archive_month is None:
        raise ArchiveError(
            "ARCHIVE_PLAN_NOT_EXECUTABLE",
            plan.archive_root_error or "归档条件未满足，无法执行。",
        )

    # 执行前再次确认归档根目录仍可读写
    archive_root, root_error, _ = validate_archive_root(plan.archive_root, check_writable=True)
    if archive_root is None:
        raise ArchiveError("ARCHIVE_ROOT_UNAVAILABLE", root_error or "归档根目录不可读写，未执行归档。")

    resolved_decisions = _validate_conflict_decisions(plan, decisions)
    current_time = _now_local(now)
    now_iso = current_time.isoformat(timespec="seconds")
    today = current_time.strftime("%Y%m%d")

    layout = WorkspaceLayout.at(plan.workspace_root)
    current_intake_root = (
        plan.intake_root if plan.intake_root is not None else _resolve_intake_root(layout.root, None)
    )
    record_path = archive_record_path(layout.root, plan.run_id)
    existing_record = load_archive_record(layout.root, plan.run_id)
    if (
        existing_record is not None
        and _normalize_root_key(existing_record.get("archive_root")) == _normalize_root_key(archive_root)
    ):
        record: dict[str, Any] = dict(existing_record)
        entries: dict[str, Any] = dict(record.get("entries") or {})
        record["entries"] = entries
        diagnostics_map: dict[str, Any] = dict(record.get("last_diagnostics") or {})
        record["last_diagnostics"] = diagnostics_map
        record["archive_month"] = plan.archive_month
        record["month_fallback"] = plan.month_fallback
    else:
        entries = {}
        diagnostics_map = {}
        record = {
            "schema_version": ARCHIVE_RECORD_SCHEMA,
            "run_id": plan.run_id,
            "package_id": plan.package_id,
            "package_display_name": plan.package_display_name,
            "archive_root": str(archive_root),
            "archive_month": plan.archive_month,
            "month_fallback": plan.month_fallback,
            "status": ARCHIVE_STATUS_PARTIAL,
            "archived_at": now_iso,
            "updated_at": now_iso,
            "entries": entries,
            "incomplete_keys": [],
            "last_diagnostics": diagnostics_map,
        }

    incomplete_keys: set[str] = {
        str(k)
        for k in (record.get("incomplete_keys") or [])
        if type(k) is str
    }
    had_mutation = False
    result_items: list[ArchiveResultItem] = []

    def _record_diagnostic(item_key: str, detail: str | None) -> None:
        if detail:
            diagnostics_map[item_key] = {"detail": detail, "updated_at": now_iso}
        else:
            diagnostics_map.pop(item_key, None)

    def _save_entry(
        item: ArchivePlanItem,
        target_rel: str,
        status: str,
        *,
        replaced_old: str | None = None,
        mark_mutation: bool = True,
        diagnostic_detail: str | None = None,
    ) -> None:
        nonlocal had_mutation
        if mark_mutation:
            had_mutation = True
        entries[item.item_key] = {
            "item_key": item.item_key,
            "kind": item.kind,
            "category_name": item.category_name,
            "source_name": item.source_name,
            "deliverable_id": item.deliverable_id,
            "material_id": item.material_id,
            "role": item.role,
            "target_relative_path": target_rel,
            "sha256": item.source_sha256,
            "size_bytes": item.source_size_bytes,
            "status": status,
            "original_intake_path": str(item.intake_path) if item.intake_path is not None else None,
            "source_note": item.source_note,
            "replaced_old_relative_path": replaced_old,
            "updated_at": now_iso,
        }
        if status == RECORD_STATUS_COPIED_PENDING_REMOVAL:
            incomplete_keys.add(item.item_key)
            if diagnostic_detail:
                _record_diagnostic(item.item_key, diagnostic_detail)
        else:
            incomplete_keys.discard(item.item_key)
            _record_diagnostic(item.item_key, None)
        _persist_record_state(
            layout,
            record_path,
            record,
            incomplete_keys=list(incomplete_keys),
            now_iso=now_iso,
            refresh_archived_at=mark_mutation,
        )

    for item in plan.items:
        # 1. 跳过项（若归档目录中已有同内容文件但归档记录尚未登记或指向旧项，则补写/同步记录）
        if item.plan_action == PLAN_ACTION_SKIP:
            incomplete_keys.discard(item.item_key)
            _record_diagnostic(item.item_key, None)
            existing_entry = entries.get(item.item_key)
            needs_record_sync = (
                item.target_relative_path is not None
                and (
                    not isinstance(existing_entry, dict)
                    or existing_entry.get("target_relative_path") != item.target_relative_path
                    or existing_entry.get("sha256") != item.source_sha256
                    or existing_entry.get("status") not in {RECORD_STATUS_COPIED, RECORD_STATUS_MOVED}
                )
            )
            if needs_record_sync:
                assert item.target_relative_path is not None
                _save_entry(item, item.target_relative_path, RECORD_STATUS_COPIED, mark_mutation=False)
            result_items.append(
                ArchiveResultItem(
                    item_key=item.item_key,
                    kind=item.kind,
                    category_name=item.category_name,
                    source_name=item.source_name,
                    outcome=OUTCOME_SKIPPED,
                    status_label="已跳过",
                    target_relative_path=item.target_relative_path,
                    target_display_path=item.target_display_path,
                    replaced_old_relative_path=None,
                    reason=item.reason or "已在归档目录中，已有相同内容，已跳过。",
                    source_note=item.source_note,
                    retryable=False,
                )
            )
            continue

        # 2. 不可归档项（永久缺失：历史备份缺失、当前输出已删除等）
        if item.plan_action == PLAN_ACTION_UNAVAILABLE:
            incomplete_keys.discard(item.item_key)
            _record_diagnostic(item.item_key, None)
            result_items.append(
                ArchiveResultItem(
                    item_key=item.item_key,
                    kind=item.kind,
                    category_name=item.category_name,
                    source_name=item.source_name,
                    outcome=OUTCOME_LEFT_IN_PLACE,
                    status_label="不归档",
                    target_relative_path=None,
                    target_display_path="",
                    replaced_old_relative_path=None,
                    reason=item.reason,
                    source_note=item.source_note,
                    retryable=False,
                )
            )
            continue

        # 2b. 源文件暂时无法读取/被占用（可重试，整次记为部分归档）
        if item.plan_action == PLAN_ACTION_SOURCE_UNREADABLE:
            incomplete_keys.add(item.item_key)
            _persist_record_state(
                layout,
                record_path,
                record,
                incomplete_keys=list(incomplete_keys),
                now_iso=now_iso,
            )
            result_items.append(
                ArchiveResultItem(
                    item_key=item.item_key,
                    kind=item.kind,
                    category_name=item.category_name,
                    source_name=item.source_name,
                    outcome=OUTCOME_INCOMPLETE,
                    status_label="未完成",
                    target_relative_path=None,
                    target_display_path="",
                    replaced_old_relative_path=None,
                    reason=item.reason,
                    source_note=item.source_note,
                    retryable=True,
                )
            )
            continue

        # 3. 重试移走输入文件（重试已复制待移走的原单：只认当前工作区输入文件夹，不重复复制）
        if item.plan_action == PLAN_ACTION_REMOVE_ORIGINAL_ONLY:
            assert item.target_relative_path is not None and item.source_sha256 is not None
            archived_path = ensure_contained(archive_root, archive_root / Path(item.target_relative_path))
            display_target = item.target_display_path or item.source_name
            try:
                if not archived_path.exists() or not archived_path.is_file():
                    raise _ArchiveWriteMessageError("归档目录中已找不到对应副本，无法从输入文件夹移走该文件。")
                _, archived_sha = _safe_sha256(archived_path)
                if archived_sha != item.source_sha256:
                    raise _ArchiveWriteMessageError("归档目录中的副本内容已变化，无法自动从输入文件夹移走该文件。")
            except OSError as exc:
                diag_detail = _format_diagnostic_detail(exc)
                incomplete_keys.add(item.item_key)
                _record_diagnostic(item.item_key, diag_detail)
                _persist_record_state(layout, record_path, record, incomplete_keys=list(incomplete_keys), now_iso=now_iso)
                user_reason = (
                    str(exc)
                    if isinstance(exc, _ArchiveWriteMessageError)
                    else (
                        f"暂时无法读取归档目录中的“{display_target}”（可能正被其他程序打开），"
                        "请关闭占用的程序后点“重试未完成项”。"
                    )
                )
                result_items.append(
                    ArchiveResultItem(
                        item_key=item.item_key,
                        kind=item.kind,
                        category_name=item.category_name,
                        source_name=item.source_name,
                        outcome=OUTCOME_INCOMPLETE,
                        status_label="未完成",
                        target_relative_path=item.target_relative_path,
                        target_display_path=item.target_display_path,
                        replaced_old_relative_path=None,
                        reason=user_reason,
                        source_note=item.source_note,
                        retryable=True,
                        diagnostic_detail=diag_detail,
                    )
                )
                continue

            checked_intake, intake_state = _validate_intake_for_removal(current_intake_root, item.intake_path)
            if intake_state == "missing":
                # 当前工作区输入文件夹已没有该文件：绝不触碰旧工作区，不记成 moved
                _save_entry(item, item.target_relative_path, RECORD_STATUS_COPIED)
                result_items.append(
                    ArchiveResultItem(
                        item_key=item.item_key,
                        kind=item.kind,
                        category_name=item.category_name,
                        source_name=item.source_name,
                        outcome=OUTCOME_COMPLETED,
                        status_label="已复制（输入文件夹中已没有该文件）",
                        target_relative_path=item.target_relative_path,
                        target_display_path=item.target_display_path,
                        replaced_old_relative_path=None,
                        reason="归档目录中的文件已完好，输入文件夹中未找到该文件，未执行移走。",
                        source_note=item.source_note,
                        retryable=False,
                    )
                )
                continue

            if intake_state == "invalid" or checked_intake is None:
                _save_entry(item, item.target_relative_path, RECORD_STATUS_COPIED)
                result_items.append(
                    ArchiveResultItem(
                        item_key=item.item_key,
                        kind=item.kind,
                        category_name=item.category_name,
                        source_name=item.source_name,
                        outcome=OUTCOME_LEFT_IN_PLACE,
                        status_label="留在原处",
                        target_relative_path=item.target_relative_path,
                        target_display_path=item.target_display_path,
                        replaced_old_relative_path=None,
                        reason="输入文件夹中的文件内容已变化，留在原处，归档目录中的文件保持不变。",
                        source_note=item.source_note,
                        retryable=False,
                    )
                )
                continue

            try:
                _, intake_sha = _safe_sha256(checked_intake)
            except OSError as exc:
                diag_detail = _format_diagnostic_detail(exc)
                _save_entry(
                    item,
                    item.target_relative_path,
                    RECORD_STATUS_COPIED_PENDING_REMOVAL,
                    diagnostic_detail=diag_detail,
                )
                result_items.append(
                    ArchiveResultItem(
                        item_key=item.item_key,
                        kind=item.kind,
                        category_name=item.category_name,
                        source_name=item.source_name,
                        outcome=OUTCOME_INCOMPLETE,
                        status_label="已复制，输入文件夹中的文件待移走",
                        target_relative_path=item.target_relative_path,
                        target_display_path=item.target_display_path,
                        replaced_old_relative_path=None,
                        reason=(
                            f"已复制到归档目录，但输入文件夹中的“{item.source_name}”目前无法读取或移走"
                            "（可能正被其他程序打开），请关闭占用的程序后点“重试未完成项”。"
                        ),
                        source_note=item.source_note,
                        retryable=True,
                        diagnostic_detail=diag_detail,
                    )
                )
                continue

            if intake_sha != item.source_sha256 or not item.should_remove_original:
                _save_entry(item, item.target_relative_path, RECORD_STATUS_COPIED)
                result_items.append(
                    ArchiveResultItem(
                        item_key=item.item_key,
                        kind=item.kind,
                        category_name=item.category_name,
                        source_name=item.source_name,
                        outcome=OUTCOME_LEFT_IN_PLACE,
                        status_label="留在原处",
                        target_relative_path=item.target_relative_path,
                        target_display_path=item.target_display_path,
                        replaced_old_relative_path=None,
                        reason="输入文件夹中的文件内容已变化，留在原处，归档目录中的文件保持不变。",
                        source_note=item.source_note,
                        retryable=False,
                    )
                )
                continue

            if step_hook is not None:
                step_hook("before_remove_original", item)
            try:
                checked_intake.unlink()
            except OSError as exc:
                diag_detail = _format_diagnostic_detail(exc)
                _save_entry(
                    item,
                    item.target_relative_path,
                    RECORD_STATUS_COPIED_PENDING_REMOVAL,
                    diagnostic_detail=diag_detail,
                )
                result_items.append(
                    ArchiveResultItem(
                        item_key=item.item_key,
                        kind=item.kind,
                        category_name=item.category_name,
                        source_name=item.source_name,
                        outcome=OUTCOME_INCOMPLETE,
                        status_label="已复制，输入文件夹中的文件待移走",
                        target_relative_path=item.target_relative_path,
                        target_display_path=item.target_display_path,
                        replaced_old_relative_path=None,
                        reason=(
                            f"已复制到归档目录，但输入文件夹中的“{item.source_name}”无法移走"
                            "（可能正被其他程序打开），请关闭占用的程序后点“重试未完成项”。"
                        ),
                        source_note=item.source_note,
                        retryable=True,
                        diagnostic_detail=diag_detail,
                    )
                )
                continue

            _save_entry(item, item.target_relative_path, RECORD_STATUS_MOVED)
            result_items.append(
                ArchiveResultItem(
                    item_key=item.item_key,
                    kind=item.kind,
                    category_name=item.category_name,
                    source_name=item.source_name,
                    outcome=OUTCOME_COMPLETED,
                    status_label="已从输入文件夹移走",
                    target_relative_path=item.target_relative_path,
                    target_display_path=item.target_display_path,
                    replaced_old_relative_path=None,
                    reason="已从输入文件夹移走，未重复复制到归档目录。",
                    source_note=item.source_note,
                    retryable=False,
                )
            )
            continue

        # 4. 复制 / 移走 / 冲突替换或另存 / 输入文件留在原处仅归档快照版
        assert item.source_path is not None and item.source_sha256 is not None and item.target_relative_path is not None
        replaced_old_rel: str | None = None
        final_rel = item.target_relative_path

        try:
            if item.plan_action == PLAN_ACTION_CONFLICT:
                decision = resolved_decisions[item.item_key]
                if decision.action == CONFLICT_ACTION_REPLACE:
                    assert decision.replace_target_relative_path is not None
                    final_rel = decision.replace_target_relative_path
                    target_path = ensure_contained(archive_root, archive_root / Path(final_rel))
                    if step_hook is not None:
                        step_hook("before_copy", item)
                    old_rel = _execute_replace_file(
                        archive_root, item.source_path, target_path, item.source_sha256, today
                    )
                    replaced_old_rel = old_rel or None
                else:
                    # 另存为另一份：在目标目录实时计算不冲突序号名
                    base_target = ensure_contained(archive_root, archive_root / Path(item.target_relative_path))
                    dest_dir = base_target.parent
                    new_name = _next_numbered_name(dest_dir, item.source_name, set())
                    target_path = ensure_contained(archive_root, dest_dir / new_name)
                    final_rel = _normalize_archive_relative(archive_root, target_path)
                    if step_hook is not None:
                        step_hook("before_copy", item)
                    _execute_place_new_file(item.source_path, target_path, item.source_sha256)
            else:
                target_path = ensure_contained(archive_root, archive_root / Path(final_rel))
                # 如果输入/参考资料在规划后到执行前目标位置又被占且内容不同，实时另存新序号
                if (
                    item.kind == "material"
                    and target_path.exists()
                    and not _is_link_or_junction(target_path)
                    and target_path.is_file()
                ):
                    _, existing_sha = _safe_sha256(target_path)
                    if existing_sha != item.source_sha256:
                        new_name = _next_dated_name(target_path.parent, item.source_name, today, set())
                        target_path = ensure_contained(archive_root, target_path.parent / new_name)
                        final_rel = _normalize_archive_relative(archive_root, target_path)
                if step_hook is not None:
                    step_hook("before_copy", item)
                _execute_place_new_file(
                    item.source_path,
                    target_path,
                    item.source_sha256,
                    allow_existing_same_sha=(item.plan_action in {PLAN_ACTION_MOVE, PLAN_ACTION_COPY_LEAVE_ORIGINAL}),
                )
        except OSError as exc:
            diag_detail = _format_diagnostic_detail(exc)
            display_target = _display_rel_path(final_rel) or item.source_name
            incomplete_keys.add(item.item_key)
            _record_diagnostic(item.item_key, diag_detail)
            _persist_record_state(layout, record_path, record, incomplete_keys=list(incomplete_keys), now_iso=now_iso)
            result_items.append(
                ArchiveResultItem(
                    item_key=item.item_key,
                    kind=item.kind,
                    category_name=item.category_name,
                    source_name=item.source_name,
                    outcome=OUTCOME_INCOMPLETE,
                    status_label="未完成",
                    target_relative_path=final_rel,
                    target_display_path=_display_rel_path(final_rel),
                    replaced_old_relative_path=None,
                    reason=_friendly_archive_write_error(exc, display_target),
                    source_note=item.source_note,
                    retryable=True,
                    diagnostic_detail=diag_detail,
                )
            )
            continue

        if step_hook is not None:
            step_hook("after_copy", item)

        # 5. 非移走项：立即记 copied 并落盘
        if not item.should_remove_original:
            _save_entry(item, final_rel, RECORD_STATUS_COPIED, replaced_old=replaced_old_rel)
            if item.plan_action == PLAN_ACTION_COPY_LEAVE_ORIGINAL:
                result_items.append(
                    ArchiveResultItem(
                        item_key=item.item_key,
                        kind=item.kind,
                        category_name=item.category_name,
                        source_name=item.source_name,
                        outcome=OUTCOME_LEFT_IN_PLACE,
                        status_label="留在原处",
                        target_relative_path=final_rel,
                        target_display_path=_display_rel_path(final_rel),
                        replaced_old_relative_path=replaced_old_rel,
                        reason=item.reason,
                        source_note=item.source_note,
                        retryable=False,
                    )
                )
                continue

            parts: list[str] = []
            if item.source_note:
                parts.append(item.source_note)
            if item.record_missing_note:
                parts.append(item.record_missing_note)
            if replaced_old_rel:
                parts.append(f"已替换旧版本，旧版已移至 {_display_rel_path(replaced_old_rel)}。")
            elif item.plan_action == PLAN_ACTION_CONFLICT:
                parts.append(f"已另存为“{Path(final_rel).name}”。")
            elif item.reason and "输入文件夹中已没有该文件" in item.reason:
                parts.append("输入文件夹中已没有该文件，已归档本次运行使用的版本。")
            elif item.reason and "自动另存为" in item.reason:
                parts.append(f"目标文件夹已有同名不同内容的文件，已自动另存为“{Path(final_rel).name}”。")
            elif not parts:
                parts.append("已复制到归档目录。")
            result_items.append(
                ArchiveResultItem(
                    item_key=item.item_key,
                    kind=item.kind,
                    category_name=item.category_name,
                    source_name=item.source_name,
                    outcome=OUTCOME_COMPLETED,
                    status_label="已复制",
                    target_relative_path=final_rel,
                    target_display_path=_display_rel_path(final_rel),
                    replaced_old_relative_path=replaced_old_rel,
                    reason="；".join(parts),
                    source_note=item.source_note,
                    retryable=False,
                )
            )
            continue

        # 6. 移走项：严格分两步记（M1-P5）
        # 第一步：复制校验完成，立即落盘为 copied_pending_removal
        _save_entry(item, final_rel, RECORD_STATUS_COPIED_PENDING_REMOVAL)
        if step_hook is not None:
            step_hook("after_record_pending_removal", item)

        # 第二步：只在当前工作区输入文件夹内核对并删除文件
        checked_intake, intake_state = _validate_intake_for_removal(current_intake_root, item.intake_path)
        if intake_state == "missing":
            _save_entry(item, final_rel, RECORD_STATUS_COPIED)
            result_items.append(
                ArchiveResultItem(
                    item_key=item.item_key,
                    kind=item.kind,
                    category_name=item.category_name,
                    source_name=item.source_name,
                    outcome=OUTCOME_COMPLETED,
                    status_label="已复制",
                    target_relative_path=final_rel,
                    target_display_path=_display_rel_path(final_rel),
                    replaced_old_relative_path=None,
                    reason="输入文件夹中已没有该文件，已归档本次运行使用的版本。",
                    source_note=item.source_note,
                    retryable=False,
                )
            )
            continue

        if intake_state == "invalid" or checked_intake is None:
            _save_entry(item, final_rel, RECORD_STATUS_COPIED)
            result_items.append(
                ArchiveResultItem(
                    item_key=item.item_key,
                    kind=item.kind,
                    category_name=item.category_name,
                    source_name=item.source_name,
                    outcome=OUTCOME_LEFT_IN_PLACE,
                    status_label="留在原处",
                    target_relative_path=final_rel,
                    target_display_path=_display_rel_path(final_rel),
                    replaced_old_relative_path=None,
                    reason="输入文件夹中的文件内容已变化，留在原处，已归档本次运行使用的版本。",
                    source_note=item.source_note,
                    retryable=False,
                )
            )
            continue

        try:
            _, current_intake_sha = _safe_sha256(checked_intake)
        except OSError as exc:
            diag_detail = _format_diagnostic_detail(exc)
            _record_diagnostic(item.item_key, diag_detail)
            _persist_record_state(layout, record_path, record, incomplete_keys=list(incomplete_keys), now_iso=now_iso)
            result_items.append(
                ArchiveResultItem(
                    item_key=item.item_key,
                    kind=item.kind,
                    category_name=item.category_name,
                    source_name=item.source_name,
                    outcome=OUTCOME_INCOMPLETE,
                    status_label="已复制，输入文件夹中的文件待移走",
                    target_relative_path=final_rel,
                    target_display_path=_display_rel_path(final_rel),
                    replaced_old_relative_path=None,
                    reason=(
                        f"已复制到归档目录，但输入文件夹中的“{item.source_name}”目前无法读取或移走"
                        "（可能正被其他程序打开），请关闭占用的程序后点“重试未完成项”。"
                    ),
                    source_note=item.source_note,
                    retryable=True,
                    diagnostic_detail=diag_detail,
                )
            )
            continue

        if current_intake_sha != item.source_sha256:
            _save_entry(item, final_rel, RECORD_STATUS_COPIED)
            result_items.append(
                ArchiveResultItem(
                    item_key=item.item_key,
                    kind=item.kind,
                    category_name=item.category_name,
                    source_name=item.source_name,
                    outcome=OUTCOME_LEFT_IN_PLACE,
                    status_label="留在原处",
                    target_relative_path=final_rel,
                    target_display_path=_display_rel_path(final_rel),
                    replaced_old_relative_path=None,
                    reason="输入文件夹中的文件内容已变化，留在原处，已归档本次运行使用的版本。",
                    source_note=item.source_note,
                    retryable=False,
                )
            )
            continue

        if step_hook is not None:
            step_hook("before_remove_original", item)
        try:
            checked_intake.unlink()
        except OSError as exc:
            diag_detail = _format_diagnostic_detail(exc)
            _record_diagnostic(item.item_key, diag_detail)
            _persist_record_state(layout, record_path, record, incomplete_keys=list(incomplete_keys), now_iso=now_iso)
            result_items.append(
                ArchiveResultItem(
                    item_key=item.item_key,
                    kind=item.kind,
                    category_name=item.category_name,
                    source_name=item.source_name,
                    outcome=OUTCOME_INCOMPLETE,
                    status_label="已复制，输入文件夹中的文件待移走",
                    target_relative_path=final_rel,
                    target_display_path=_display_rel_path(final_rel),
                    replaced_old_relative_path=None,
                    reason=(
                        f"已复制到归档目录，但输入文件夹中的“{item.source_name}”无法移走"
                        "（可能正被其他程序打开），请关闭占用的程序后点“重试未完成项”。"
                    ),
                    source_note=item.source_note,
                    retryable=True,
                    diagnostic_detail=diag_detail,
                )
            )
            continue

        _save_entry(item, final_rel, RECORD_STATUS_MOVED)
        move_parts = [p for p in (item.record_missing_note,) if p]
        if Path(final_rel).name != item.source_name:
            move_parts.append(f"目标文件夹已有同名不同内容的文件，已另存为“{Path(final_rel).name}”，并从输入文件夹移走。")
        else:
            move_parts.append("已复制到归档目录，并从输入文件夹移走。")
        result_items.append(
            ArchiveResultItem(
                item_key=item.item_key,
                kind=item.kind,
                category_name=item.category_name,
                source_name=item.source_name,
                outcome=OUTCOME_COMPLETED,
                status_label="已从输入文件夹移走",
                target_relative_path=final_rel,
                target_display_path=_display_rel_path(final_rel),
                replaced_old_relative_path=None,
                reason="".join(move_parts),
                source_note=item.source_note,
                retryable=False,
            )
        )

    # 最终落盘（即使全部跳过，也保证归档记录反映最新状态）
    if record_path.exists() or entries or incomplete_keys or plan.items:
        _persist_record_state(
            layout,
            record_path,
            record,
            incomplete_keys=list(incomplete_keys),
            now_iso=now_iso,
            refresh_archived_at=had_mutation,
        )

    final_status = archive_status_summary(layout.root, plan.run_id)
    status_value = final_status.status if final_status.status != ARCHIVE_STATUS_NOT_ARCHIVED else ARCHIVE_STATUS_ARCHIVED
    status_label = final_status.label or f"已归档（{_format_display_time(current_time)}）"
    all_items = tuple(
        replace(item, reason=item.reason + _SOURCE_RETAINED)
        if item.item_key in plan.external_source_keys else item
        for item in result_items
    )
    elapsed = time.monotonic() - started
    return ArchiveExecutionResult(
        run_id=plan.run_id,
        package_display_name=plan.package_display_name,
        archive_root=archive_root,
        archive_month=plan.archive_month,
        month_fallback=plan.month_fallback,
        month_source_note=plan.month_source_note,
        status=status_value,
        status_label=status_label,
        archived_at=record.get("archived_at", now_iso),
        unsaved_outputs=plan.unsaved_outputs,
        items=all_items,
        completed=tuple(i for i in all_items if i.outcome == OUTCOME_COMPLETED),
        skipped=tuple(i for i in all_items if i.outcome == OUTCOME_SKIPPED),
        left_in_place=tuple(i for i in all_items if i.outcome == OUTCOME_LEFT_IN_PLACE),
        incomplete=tuple(i for i in all_items if i.outcome == OUTCOME_INCOMPLETE),
        elapsed_seconds=elapsed,
    )
