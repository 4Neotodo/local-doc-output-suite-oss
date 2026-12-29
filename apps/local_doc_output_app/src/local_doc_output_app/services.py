"""Thin application adapters over the existing Phase B truth sources."""

from __future__ import annotations

import hashlib
import os
import re
import unicodedata
from dataclasses import dataclass, replace
from datetime import date, datetime, timezone
from pathlib import Path, PureWindowsPath
from typing import Any, Callable, Mapping, TypeVar

from .config import AppConfig
from .lifecycle import application_lifecycle_lock
from .provider import (
    ProviderConfigurationError, build_provider_service, document_date_from_environment, provider_plan,
)


_Result = TypeVar("_Result")


MIME_EXTENSIONS: Mapping[str, tuple[str, ...]] = {
    "message/rfc822": ("eml",),
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": ("xlsx",),
    "application/vnd.ms-excel": ("xls",),
    "image/png": ("png",),
    "image/jpeg": ("jpg", "jpeg"),
    "application/pdf": ("pdf",),
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document": ("docx",),
    "application/msword": ("doc",),
}

_WINDOWS_INVALID_DIRECTORY_CHARACTERS = frozenset('<>:"/\\|?*')
_WINDOWS_RESERVED_DIRECTORY_NAMES = frozenset(
    {"con", "prn", "aux", "nul"}
    | {f"com{index}" for index in range(1, 10)}
    | {f"lpt{index}" for index in range(1, 10)}
    | {f"com{index}" for index in ("¹", "²", "³")}
    | {f"lpt{index}" for index in ("¹", "²", "³")}
)


_SERVICE_TEXT_DISPLAY_EXACT: dict[str, str] = {
    "当前功能声明了不可用的材料文件夹名称，请前往技术维护。": "当前功能的材料文件夹名称设置不可用，请前往技术维护查看。",
    "INCOMING_DISPLAY_NAME_INVALID: 当前功能声明了不可用的材料文件夹名称，请前往技术维护。": "当前功能的材料文件夹名称设置不可用，请前往技术维护查看。",
    "当前功能声明了相互冲突的材料文件夹名称，请前往技术维护。": "当前功能的材料文件夹名称有冲突，请前往技术维护查看。",
    "INCOMING_DISPLAY_NAME_COLLISION: 当前功能声明了相互冲突的材料文件夹名称，请前往技术维护。": "当前功能的材料文件夹名称有冲突，请前往技术维护查看。",
    "受控文档日期无效，请修正 LDOS_PHASE_B_DOCUMENT_DATE 后重试；历史结果仍可查看。": "指定的文档日期格式不对，请检查环境变量 LDOS_PHASE_B_DOCUMENT_DATE 后重试；历史结果仍可正常查看。",
    "需配置固定响应文件引用与文档日期": "请先配置本机固定响应文件位置和文档日期",
    "请在设置中填写服务接口地址、模型及密钥在系统中的名称": "请在“设置 → 智能服务”中填写服务接口地址、模型及密钥在系统中的名称",
}
_UNDECLARED_ENTRY_DISPLAY_RE = re.compile(
    r"输入文件夹中有未声明项目“(.+)”，请将其移出后重新检查。"
)
_UNSUPPORTED_FORMAT_DISPLAY_RE = re.compile(
    r"“(.+)”格式不符合要求；这里接受 声明允许的格式。"
)


def display_service_text(text: str | None) -> str:
    """Pure display-layer whole-value mapping for baseline service and readiness wording."""
    if not text:
        return ""
    mapped = _SERVICE_TEXT_DISPLAY_EXACT.get(text)
    if mapped is not None:
        return mapped
    match = _UNDECLARED_ENTRY_DISPLAY_RE.fullmatch(text)
    if match is not None:
        return f"输入文件夹中有本功能不需要的文件或文件夹“{match.group(1)}”，请先移出再重新检查。"
    match = _UNSUPPORTED_FORMAT_DISPLAY_RE.fullmatch(text)
    if match is not None:
        return f"“{match.group(1)}”格式不符合要求；这里接受 本功能支持的格式。"
    return text


class IncomingContractError(ValueError):
    """Actionable app-layer failure for the user-managed incoming folder."""

    def __init__(self, code: str, detail: str) -> None:
        super().__init__(f"{code}: {detail}")
        self.code = code
        self.detail = detail


@dataclass(frozen=True, slots=True)
class IncomingFile:
    material_id: str
    display_name: str
    role: str
    source_name: str
    path: Path
    size_bytes: int
    sha256: str
    source_paths: tuple[Path, ...] = ()


@dataclass(frozen=True, slots=True)
class IncomingMaterialStatus:
    material_id: str
    display_name: str
    role: str
    minimum: int
    maximum: int | None
    observed: int
    directory: Path
    source_kind: str = "directory"

    @property
    def missing(self) -> int:
        return max(0, self.minimum - self.observed)

    @property
    def excess(self) -> int:
        return 0 if self.maximum is None else max(0, self.observed - self.maximum)


@dataclass(frozen=True, slots=True)
class IncomingBatch:
    package_id: str
    workspace_root: Path
    incoming_root: Path
    files: tuple[IncomingFile, ...]
    materials: tuple[IncomingMaterialStatus, ...]
    issues: tuple[str, ...]
    history_state: str
    reference_paths: tuple[Path, ...] = ()
    input_policy: str | None = None
    declared_options: tuple[tuple[str, str], ...] = ()
    reference_directories: tuple[tuple[str, str], ...] = ()
    previously_saved: tuple[IncomingFile, ...] = ()
    archive_root: str = ""

    @property
    def identity(self) -> tuple[tuple[str, str, int, str], ...]:
        return tuple(
            sorted(
                (
                    item.material_id,
                    item.source_name,
                    item.size_bytes,
                    item.sha256,
                )
                for item in self.files
            )
        )

    @property
    def ready(self) -> bool:
        return not self.issues and all(
            item.missing == 0 and item.excess == 0 for item in self.materials
        )

    @property
    def state(self) -> str:
        if self.issues:
            return "invalid"
        if not self.ready:
            return "missing"
        return self.history_state

    @property
    def total_bytes(self) -> int:
        return sum(item.size_bytes for item in self.files)


def _is_link_or_junction(path: Path) -> bool:
    if path.is_symlink():
        return True
    isjunction = getattr(os.path, "isjunction", None)
    return bool(isjunction is not None and isjunction(path))


def _validated_user_directory_names(manifest: Any) -> dict[str, str]:
    """Validate one exact, collision-free Windows directory name per material."""

    names: dict[str, str] = {}
    equivalence_keys: dict[str, str] = {}
    for declaration in manifest.materials:
        value = declaration.display_name
        windows_path = PureWindowsPath(value) if type(value) is str else None
        reserved_stem = (
            value.split(".", 1)[0].rstrip(" .").casefold()
            if type(value) is str
            else ""
        )
        if (
            type(value) is not str
            or not value
            or value != value.strip()
            or value in {".", ".."}
            or value.endswith(".")
            or any(character in _WINDOWS_INVALID_DIRECTORY_CHARACTERS for character in value)
            or any(ord(character) < 0x20 or ord(character) == 0x7F for character in value)
            or windows_path is None
            or bool(windows_path.drive)
            or bool(windows_path.root)
            or reserved_stem in _WINDOWS_RESERVED_DIRECTORY_NAMES
        ):
            raise IncomingContractError(
                "INCOMING_DISPLAY_NAME_INVALID",
                "当前功能声明了不可用的材料文件夹名称，请前往技术维护。",
            )
        equivalence_key = unicodedata.normalize("NFC", value).casefold()
        if equivalence_key in equivalence_keys:
            raise IncomingContractError(
                "INCOMING_DISPLAY_NAME_COLLISION",
                "当前功能声明了相互冲突的材料文件夹名称，请前往技术维护。",
            )
        equivalence_keys[equivalence_key] = declaration.material_id
        names[declaration.material_id] = value
    return names


def _user_intake_root(workspace_root: Path) -> Path:
    """Map one Phase B workspace to its separate app-managed user input root."""

    root = Path(os.path.abspath(workspace_root))
    if root.parent.name.casefold() != "workspaces" or not root.name:
        raise IncomingContractError(
            "INCOMING_WORKSPACE_LAYOUT_INVALID",
            "当前功能的工作区位置无法识别，请前往技术维护。",
        )
    application_data_root = root.parent.parent
    return application_data_root / "user-workspaces" / root.name / "inputs"


def _file_sha256(path: Path) -> tuple[int, str]:
    before = path.stat().st_size
    digest = hashlib.sha256()
    observed = 0
    with path.open("rb") as stream:
        while chunk := stream.read(1024 * 1024):
            observed += len(chunk)
            digest.update(chunk)
    after = path.stat().st_size
    if observed != before or after != before:
        raise IncomingContractError(
            "INCOMING_FILE_CHANGED",
            f"文件“{path.name}”正在变化，请等待复制完成后重新检查。",
        )
    return observed, digest.hexdigest()


def _run_material_identity(value: object) -> tuple[tuple[str, str, int, str], ...]:
    if type(value) is not list:
        raise IncomingContractError(
            "INCOMING_HISTORY_INVALID",
            "历史处理的材料记录无法读取，请前往技术维护。",
        )
    identity: list[tuple[str, str, int, str]] = []
    for item in value:
        if type(item) is not dict:
            raise IncomingContractError(
                "INCOMING_HISTORY_INVALID",
                "历史处理的材料记录无法读取，请前往技术维护。",
            )
        material_id = item.get("material_id")
        source_name = item.get("source_name")
        size_bytes = item.get("size_bytes")
        sha256 = item.get("sha256")
        if (
            type(material_id) is not str
            or type(source_name) is not str
            or type(size_bytes) is not int
            or size_bytes < 0
            or type(sha256) is not str
            or len(sha256) != 64
        ):
            raise IncomingContractError(
                "INCOMING_HISTORY_INVALID",
                "历史处理的材料记录无法读取，请前往技术维护。",
            )
        identity.append((material_id, source_name, size_bytes, sha256))
    return tuple(sorted(identity))


def _incoming_history_state(
    workspace_root: Path,
    identity: tuple[tuple[str, str, int, str], ...],
    *,
    workspace_stable_idle: bool,
    lifecycle_mode: str = "generate_once",
    primary_saved_by_hash: dict[str, bool] | None = None,
    uses_archive_root: bool = False,
) -> str:
    """Derive the batch state and mark requested primary hashes found in committed history."""

    if uses_archive_root or not workspace_stable_idle or (not identity and lifecycle_mode != "cumulative_update"):
        return "pending"
    from local_doc_output.phase_b.workspaces import WorkspaceLayout, read_stable_json

    layout = WorkspaceLayout.at(workspace_root)
    committed = False
    noncommitted = False
    current_formal = None
    if lifecycle_mode == "cumulative_update":
        from local_doc_output.phase_b.workspaces import ensure_regular_file, regular_tree_files
        outputs = []
        if layout.formal_output_current.exists():
            if _is_link_or_junction(layout.formal_output_current) or not layout.formal_output_current.is_dir():
                raise IncomingContractError("INCOMING_HISTORY_INVALID", "正式结果目录不可读取。")
            for path in regular_tree_files(layout.root, layout.formal_output_current):
                ensure_regular_file(layout.root, path, must_exist=True)
                size, sha = _file_sha256(path)
                outputs.append({"filename": path.relative_to(layout.formal_output_current.resolve()).as_posix(), "size_bytes": size, "sha256": sha})
        state_path = layout.state_current / "current_state.json"
        state = None
        if state_path.exists() or state_path.is_symlink():
            ensure_regular_file(layout.root, state_path, must_exist=True)
            size, sha = _file_sha256(state_path)
            state = {"filename": state_path.name, "size_bytes": size, "sha256": sha}
        current_formal = {"outputs": outputs, "state": state}
    for run_root in sorted(layout.runs.iterdir(), key=lambda item: item.name):
        if _is_link_or_junction(run_root) or not run_root.is_dir():
            raise IncomingContractError(
                "INCOMING_HISTORY_INVALID",
                "历史记录目录无法读取，请前往技术维护。",
            )
        record_path = run_root / "run.json"
        settlement_path = run_root / "settlement.json"
        if (
            _is_link_or_junction(record_path)
            or not record_path.is_file()
            or _is_link_or_junction(settlement_path)
            or not settlement_path.is_file()
        ):
            raise IncomingContractError(
                "INCOMING_HISTORY_INVALID",
                "历史处理记录没有完整收尾，请前往技术维护。",
            )
        record = read_stable_json(record_path, root=layout.root)
        run_identity = _run_material_identity(record.get("material_snapshots"))
        exact_match = run_identity == identity
        matching_primary_hashes = (
            primary_saved_by_hash.keys() & (item[3] for item in run_identity)
            if primary_saved_by_hash else set()
        )
        if not exact_match and not matching_primary_hashes:
            continue
        settlement = read_stable_json(settlement_path, root=layout.root)
        disposition = settlement.get("disposition")
        if disposition == "COMMITTED":
            if primary_saved_by_hash is not None:
                primary_saved_by_hash.update(dict.fromkeys(matching_primary_hashes, True))
            formal = settlement.get("formal_identity")
            if exact_match and (
                current_formal is None or (
                    isinstance(formal, dict)
                    and formal.get("outputs") == current_formal["outputs"]
                    and formal.get("state") == current_formal["state"]
                )
            ):
                committed = True
        elif type(disposition) is str and disposition:
            noncommitted = noncommitted or exact_match
        else:
            raise IncomingContractError(
                "INCOMING_HISTORY_INVALID",
                "历史处理记录的状态无法读取，请前往技术维护。",
            )
    if committed:
        return "processed"
    if noncommitted:
        return "retryable"
    return "pending"


def missing_input_effects(batch: IncomingBatch, manifest: Any) -> tuple[str, ...]:
    """所选输出缺了哪些资料、会少什么；文字由各功能提供。按需读取的资料不在 batch 里，直接看文件夹。"""
    options = dict(batch.declared_options)
    observed = {item.material_id: item.observed for item in batch.materials}
    names = _validated_user_directory_names(manifest)

    def empty(role: str) -> bool:
        if role in observed:
            return not observed[role]
        try:
            return not any(not entry.name.startswith("~$") for entry in (batch.incoming_root / names[role]).iterdir())
        except OSError:
            return True

    merged: dict[str, list[str]] = {}
    for option in manifest.run_options:
        for choice in option.get("choices", ()):
            if options.get(option["option_id"]) != choice["value"]:
                continue
            for effect in choice.get("missing_effects", ()):
                if all(empty(role) for role in effect["material_ids"]):
                    head, colon, said = effect["text"].partition("：")  # “没有放“X”：……”，同一份资料只说一次
                    parts = merged.setdefault(head + colon, [])
                    if said.rstrip("。") not in parts:
                        parts.append(said.rstrip("。"))
    return tuple(head + "；".join(parts) + ("。" if any(parts) else "") for head, parts in merged.items())


def scan_incoming(
    workspace_root: Path,
    manifest: Any,
    *,
    workspace_stable_idle: bool,
    reference_paths: tuple[Path, ...] = (),
    declared_options: object = None,
    reference_directories: Mapping[str, str] | None = None,
    freeze_reference_paths: bool = False,
    on_demand_role: str | None = None,
    references_only: bool = False,
    archive_root: str | Path | None = None,
) -> IncomingBatch:
    """Read the current user batch from ``inputs/<display_name>``.

    The scan creates only the app-owned empty folder skeleton.  File identity
    comes from the current bytes; Phase B ``inputs`` and ``references`` remain
    immutable internal snapshots and are never treated as user intake.
    """

    from local_doc_output.phase_b.manifest import (
        MAX_MATERIAL_BYTES,
        PhaseBManifest,
        enabled_material_ids,
        on_demand_material_ids,
        resolve_input_selection,
        resolve_run_options,
    )
    from local_doc_output.phase_b.workspaces import (
        WorkspaceLayout,
        ensure_contained,
        ensure_regular_file,
        validate_workspace,
    )
    from local_doc_output.source_materials import validate_source_name

    if not isinstance(workspace_root, Path) or not isinstance(manifest, PhaseBManifest):
        raise TypeError("workspace_root and manifest are invalid")
    from .archive_io import ARCHIVE_ROOT_CAPABILITY, check_archive_root
    from .reference_inputs import INPUT_CAPABILITY, MASTER_MATERIAL_ID, enabled, input_issues
    uses_archive_root = ARCHIVE_ROOT_CAPABILITY in manifest.required_kernel_capabilities
    selection = resolve_input_selection(manifest, declared_options)
    trial = enabled(manifest) and selection is None
    external_declaration = selection["external_directory"] if selection is not None else None
    external_id = external_declaration["material_id"] if external_declaration is not None else None
    frozen_directories: tuple[tuple[str, str], ...] = ()
    if type(freeze_reference_paths) is not bool:
        raise TypeError("freeze_reference_paths must be boolean")
    if reference_directories is not None and not isinstance(reference_directories, Mapping):
        raise TypeError("reference_directories must be a mapping")
    if type(reference_paths) is not tuple or any(not isinstance(path, Path) for path in reference_paths):
        raise TypeError("reference_paths must be a frozen tuple of Path values")
    if reference_paths and not (trial or external_declaration is not None):
        raise IncomingContractError("INCOMING_REFERENCE_UNSUPPORTED", "当前功能不支持直接引用客户基础表。")
    directory_names = _validated_user_directory_names(manifest)
    layout = WorkspaceLayout.at(workspace_root)
    validate_workspace(layout)
    incoming_root = _user_intake_root(layout.root)
    application_data_root = layout.root.parent.parent
    user_directories = (
        incoming_root.parent.parent,
        incoming_root.parent,
        incoming_root,
    )
    for directory in user_directories:
        if directory.exists() or directory.is_symlink():
            if _is_link_or_junction(directory) or not directory.is_dir():
                raise IncomingContractError(
                    "INCOMING_ROOT_INVALID",
                    f"输入文件夹不可用：{incoming_root}",
                )
        else:
            directory.mkdir()
        ensure_contained(application_data_root, directory, must_exist=True)

    declarations = {
        directory_names[item.material_id]: item
        for item in manifest.materials
        if not (trial and item.material_id == MASTER_MATERIAL_ID)
    }
    directory_only: frozenset[str] = frozenset()
    if selection is not None:
        options = selection["options"]
        enabled_roles = set(selection["material_ids"])
        if on_demand_role is not None:
            raise IncomingContractError("INCOMING_REFERENCE_UNSUPPORTED", "本次输出未选择此按需资料。")
    else:
        options = resolve_run_options(manifest, declared_options)
        enabled_roles = set(enabled_material_ids(manifest, options))
        deferred = on_demand_material_ids(manifest, options)
        if on_demand_role is None:
            # 按需资料也要有放文件的地方，等运行时请求该项再扫描里面的文件。
            directory_only = deferred
        elif on_demand_role in deferred:
            enabled_roles = {on_demand_role}
        else:
            raise IncomingContractError("INCOMING_REFERENCE_UNSUPPORTED", "本次输出未选择此按需资料。")
    enabled_materials = tuple(item for item in manifest.materials if item.material_id in enabled_roles
                              and (not references_only or item.role == "reference"))
    directories: dict[str, Path] = {}
    issues: list[str] = []
    frozen_archive_root = ""
    if manifest.output_distribution:
        from .output_distribution import issues as distribution_issues
        issues.extend(distribution_issues(layout.root, manifest))
    if uses_archive_root:
        archive_status = check_archive_root(archive_root)
        if not archive_status.readable or archive_status.path is None:
            issues.append(archive_status.error or "归档根目录不可读取，请在“设置”中检查。")
        else:
            frozen_archive_root = str(archive_status.path)
    for declaration in enabled_materials:
        if declaration.material_id == external_id:
            key = external_declaration["key"]
            raw_directory = (reference_directories or {}).get(key, "")
            if type(raw_directory) is not str:
                raise TypeError("reference directory binding must be a string")
            frozen_directories = ((key, raw_directory),)
            directory = Path(raw_directory).expanduser() if raw_directory else incoming_root
            directories[declaration.material_id] = directory
            if not raw_directory:
                issues.append(f"请先在设置中配置{external_declaration['label']}，或主动取消本次引用。")
                reference_paths = ()
                continue
            try:
                if (not directory.is_absolute() or any(_is_link_or_junction(part) for part in (directory, *directory.parents))
                        or not directory.is_dir()):
                    raise OSError("not a readable ordinary directory")
                if freeze_reference_paths and any(
                    Path(os.path.abspath(path.parent)) != Path(os.path.abspath(directory))
                    for path in reference_paths
                ):
                    raise IncomingContractError("INCOMING_REFERENCE_CONTEXT_CHANGED", "已选中的参考文件不在当前设置的文件夹里，请重新检查文件。")
                if not freeze_reference_paths:
                    extensions = {f".{extension.casefold()}" for media_type in declaration.media_types
                                  for extension in MIME_EXTENSIONS.get(media_type, ())}
                    reference_paths = tuple(sorted((entry for entry in directory.iterdir()
                        if not entry.name.startswith("~$") and entry.suffix.casefold() in extensions
                        and (_is_link_or_junction(entry) or not entry.is_dir())), key=lambda entry: entry.name.casefold()))
                if not reference_paths:
                    issues.append(f"{external_declaration['label']}中没有可读取的文件，请在参考文件夹中放入正确文件或在设置中修改参考文件夹路径。")
            except OSError:
                issues.append(f"无法读取{external_declaration['label']}：{directory}。请在设置中修改参考文件夹路径，或主动取消本次引用。")
                reference_paths = ()
            continue
        if trial and declaration.material_id == MASTER_MATERIAL_ID:
            # This role is selected by reference, not a user-managed input folder.
            directories[declaration.material_id] = incoming_root
            continue
        directory = incoming_root / directory_names[declaration.material_id]
        if directory.exists() or directory.is_symlink():
            if _is_link_or_junction(directory) or not directory.is_dir():
                raise IncomingContractError(
                    "INCOMING_MATERIAL_DIRECTORY_INVALID",
                    f"材料文件夹不可用：{directory}",
                )
        else:
            directory.mkdir()
        ensure_contained(incoming_root, directory, must_exist=True)
        directories[declaration.material_id] = directory

    active_materials = tuple(item for item in enabled_materials if item.material_id not in directory_only)
    if not references_only and manifest.materials and not active_materials:
        issues.append("请至少选择一个输出目的。")
    for entry in incoming_root.iterdir():
        if entry.name not in declarations:
            issues.append(f"输入文件夹中有未声明项目“{entry.name}”，请将其移出后重新检查。")

    files: list[IncomingFile] = []
    statuses: list[IncomingMaterialStatus] = []
    for declaration in active_materials:
        directory = directories[declaration.material_id]
        accepted_extensions = {
            f".{extension.casefold()}"
            for media_type in declaration.media_types
            for extension in MIME_EXTENSIONS.get(media_type, ())
        }
        fixed_external = declaration.material_id == external_id
        trial_external = trial and declaration.material_id == MASTER_MATERIAL_ID
        external = trial_external or fixed_external
        observed = 0
        selected_paths = reference_paths if external else tuple(sorted(directory.iterdir(), key=lambda item: item.name.casefold()))
        seen_paths: set[str] = set()
        for path in selected_paths:
            if selection is not None and path.name.startswith("~$"):
                continue
            if external and (not path.is_absolute() or any(_is_link_or_junction(part) for part in (path, *path.parents))):
                observed += 1
                if fixed_external:
                    issues.append(
                        f"{external_declaration['label']}中的“{path.name}”不能是快捷方式或链接，"
                        "请放入普通文件或在设置中修改参考文件夹路径。"
                    )
                else:
                    issues.append(f"客户基础表必须选择已存在的普通文件，不能使用快捷方式或链接：{path}")
                continue
            identity_path = os.path.normcase(os.path.abspath(path))
            if identity_path in seen_paths:
                observed += 1
                if fixed_external:
                    issues.append(
                        f"{external_declaration['label']}中存在重复文件“{path.name}”，"
                        "请只保留一份或在设置中修改参考文件夹路径。"
                    )
                else:
                    issues.append(f"客户基础表重复选用：{path.name}。请只保留一次选择。")
                continue
            seen_paths.add(identity_path)
            if _is_link_or_junction(path) or not path.is_file():
                if fixed_external:
                    action = "请放入正确的文件或在设置中修改参考文件夹路径"
                elif trial_external:
                    action = "请重新选择文件"
                else:
                    action = "请将其移出后重新检查"
                issues.append(f"“{path.name}”不是可读取的普通文件，{action}。")
                continue
            observed += 1
            if path.name.startswith("~$"):
                issues.append(f"“{path.name}”是 Office 临时文件，请关闭对应文档后重新检查。")
                continue
            try:
                source_name = validate_source_name(path.name)
            except (TypeError, ValueError):
                issues.append(f"文件名“{path.name}”不符合要求，请改名后重新检查。")
                continue
            if path.suffix.casefold() not in accepted_extensions:
                suffixes = "、".join(sorted(accepted_extensions)) or "声明允许的格式"
                issues.append(f"“{source_name}”格式不符合要求；这里接受 {suffixes}。")
                continue
            try:
                safe_path = path.resolve(strict=True) if external else ensure_regular_file(incoming_root, path, must_exist=True)
                size_bytes, sha256 = _file_sha256(safe_path)
            except IncomingContractError as exc:
                issues.append(exc.detail)
                continue
            except OSError:
                issues.append(f"无法读取“{source_name}”，请关闭占用它的程序后重新检查。")
                continue
            if size_bytes > MAX_MATERIAL_BYTES:
                issues.append(f"“{source_name}”超过单文件大小限制，请调整后重新检查。")
                continue
            files.append(
                IncomingFile(
                    declaration.material_id,
                    declaration.display_name,
                    declaration.role,
                    source_name,
                    safe_path,
                    size_bytes,
                    sha256,
                    (safe_path,) if selection is not None else (),
                )
            )
        statuses.append(
            IncomingMaterialStatus(
                declaration.material_id,
                declaration.display_name,
                declaration.role,
                max(1, declaration.min_count) if selection is not None else declaration.min_count,
                declaration.max_count,
                observed,
                directory,
                "fixed_reference_directory" if fixed_external else ("selected_reference" if external else "directory"),
            )
        )

    if trial:
        issues.extend(input_issues(manifest, {item.material_id: item.observed for item in statuses}))
    if selection is not None:
        # Byte-identical copies are one material, with every original path retained.
        unique_files: dict[tuple[str, int, str], IncomingFile] = {}
        for item in files:
            identity = (item.material_id, item.size_bytes, item.sha256)
            previous = unique_files.get(identity)
            if previous is None:
                unique_files[identity] = item
            else:
                unique_files[identity] = replace(
                    previous,
                    source_paths=tuple(dict.fromkeys((*previous.source_paths, *item.source_paths))),
                )
        files = list(unique_files.values())
    if trial or selection is not None:
        names = [item.source_name.casefold() for item in files]
        if len(names) != len(set(names)):
            issues.append("本次材料里有重名文件，无法区分来源，请改名后再试。")
    provisional = IncomingBatch(
        manifest.package_id,
        layout.root,
        incoming_root,
        tuple(files),
        tuple(statuses),
        tuple(issues),
        "pending",
        reference_paths,
        "inputs.declared-selection.v1" if selection is not None else (
            INPUT_CAPABILITY if trial else (ARCHIVE_ROOT_CAPABILITY if uses_archive_root else None)
        ),
        tuple(sorted(selection["options"].items())) if selection is not None else tuple(options.items()),
        frozen_directories,
        (),
        frozen_archive_root,
    )
    if not provisional.ready:
        return provisional
    primary_files = (
        tuple(item for item in provisional.files if item.role == "primary_input")
        if manifest.lifecycle_mode == "generate_once" else ()
    )
    primary_saved_by_hash = dict.fromkeys((item.sha256 for item in primary_files), False)
    history_state = _incoming_history_state(
        layout.root,
        provisional.identity,
        workspace_stable_idle=workspace_stable_idle,
        lifecycle_mode=manifest.lifecycle_mode,
        primary_saved_by_hash=primary_saved_by_hash,
        uses_archive_root=uses_archive_root,
    )
    previously_saved = tuple(sorted(
        (item for item in primary_files if primary_saved_by_hash[item.sha256]),
        key=lambda item: item.source_name,
    ))
    return replace(provisional, history_state=history_state, previously_saved=previously_saved)


def _frozen_input_arguments(batch: IncomingBatch) -> dict[str, object]:
    arguments: dict[str, object] = {"declared_options": dict(batch.declared_options)}
    if batch.archive_root:
        arguments["archive_root"] = batch.archive_root
    if batch.input_policy == "inputs.declared-selection.v1":
        arguments["reference_directories"] = dict(batch.reference_directories)
        arguments["freeze_reference_paths"] = True
    return arguments


def input_selection_trace(batch: IncomingBatch) -> dict[str, object]:
    """A run owns this immutable choice and source identity, not a live directory."""
    return {
        "options": dict(batch.declared_options),
        "reference_directories": dict(batch.reference_directories),
        "files": [
            {
                "material_id": item.material_id,
                "source_name": item.source_name,
                "size_bytes": item.size_bytes,
                "sha256": item.sha256,
                "source_paths": [str(path) for path in (item.source_paths or (item.path,))],
            }
            for item in batch.files
        ],
    }


def bind_input_selection(services, batch: IncomingBatch):
    if batch.input_policy != "inputs.declared-selection.v1":
        return services
    from local_doc_output.phase_b.runtime import KernelServiceBundle
    values = dict(services.services)
    values["run.input-selection"] = input_selection_trace(batch)
    return KernelServiceBundle(services.capabilities, values)



def _bind_xls_batch_cache(workspace, snapshots, options):
    from local_doc_output.workbook_materialization import LibreOfficeWorkbookConverter
    from local_doc_output.phase_b.workspaces import ensure_contained
    sources = tuple(item.snapshot_path for item in snapshots
                    if item.media_type == "application/vnd.ms-excel" and item.content_view.error_code is None)
    if not sources:
        return
    converter = options.get("legacy_workbook_converter")
    if converter is None:
        from local_doc_output.workbook_materialization import WorkbookMaterializationError
        try:
            converter = LibreOfficeWorkbookConverter.discover()
        except WorkbookMaterializationError:
            return  # Preserve per-material unavailable-adapter diagnostics.
    if type(converter) is not LibreOfficeWorkbookConverter:
        return  # Keep caller-owned adapters' contracts unchanged.
    cache = ensure_contained(workspace.root, workspace.metadata_directory / "xls-conversions")
    cache.mkdir(exist_ok=True)
    options["legacy_workbook_converter"] = replace(converter, cache_directory=cache, batch_sources=sources,
                                                   _batch_failures={}, _batch_completed=set())


def snapshot_incoming(
    manager: Any,
    batch: IncomingBatch,
    *,
    pdf_page_renderer: Any | None = None,
    legacy_workbook_converter: Any | None = None,
    xlsx_formula_recalculator: Any | None = None,
    workbook_visuals: bool = False,
    workbook_page_renderer: Any | None = None,
    regenerate: bool = False,
    content_options_factory: Callable[[IncomingBatch], dict] | None = None,
    skipped: list[dict] | None = None,
    stop_requested: Callable[[], bool] | None = None,
) -> tuple[Any, ...]:
    """Validate and snapshot the exact current batch through Phase B ingress."""

    from local_doc_output.phase_b.materials import ingest_material, build_content_view, CONTENT_POLICY_CAPABILITIES
    from local_doc_output.phase_b.runtime import PhaseBKernel
    from local_doc_output.phase_b.workspaces import is_workspace_stable_idle

    if not isinstance(batch, IncomingBatch):
        raise TypeError("batch must be an IncomingBatch")
    if type(regenerate) is not bool:
        raise TypeError("regenerate must be an explicit boolean")
    active = manager.active()
    if active is None:
        raise IncomingContractError("INCOMING_PACKAGE_MISSING", "请先启用一个功能。")
    try:
        manifest = active.manifest
        workspace = active.workspace
        stable_idle = is_workspace_stable_idle(workspace)
    finally:
        active.release_runtime_claim()
    if manifest.package_id != batch.package_id or workspace.root != batch.workspace_root:
        raise IncomingContractError(
            "INCOMING_CONTEXT_CHANGED",
            "当前功能或工作区已变化，请重新检查文件。",
        )
    current = scan_incoming(
        workspace.root,
        manifest,
        workspace_stable_idle=stable_idle,
        reference_paths=batch.reference_paths,
        **_frozen_input_arguments(batch),
    )
    if current.identity != batch.identity or not current.ready:
        raise IncomingContractError(
            "INCOMING_BATCH_CHANGED",
            "输入文件在检查后发生变化，请重新检查文件。",
        )
    if regenerate and not stable_idle:
        raise IncomingContractError(
            "INCOMING_REGENERATION_NOT_ALLOWED",
            "请先完成当前处理，再重新生成。",
        )
    if current.state == "processed" and not regenerate:
        raise IncomingContractError(
            "INCOMING_BATCH_ALREADY_PROCESSED",
            "这批文件已经形成正式结果，可以使用“重新生成”。",
        )
    declarations = {item.material_id: item for item in manifest.materials}
    content_policy = {option: True for capability, option in CONTENT_POLICY_CAPABILITIES.items()
                      if capability in manifest.required_kernel_capabilities}
    from .material_skips import FileFailures
    from local_doc_output.phase_b.errors import MaterialFileError, RunInputCancelled
    failures = FileFailures(workspace, current, manifest)
    snapshots = []
    inspected = []
    for item in current.files:
        cached = failures.lookup(item, 'ingress') if not content_policy.get('isolate_content_errors') else None
        if cached:
            # The scan has just hashed these bytes; no snapshot or conversion
            # of a previously rejected container participates in planning.
            failures.reject(item, cached, 'material_type')
            inspected.append(item)
            continue
        try:
            snapshot = ingest_material(
                item.path,
                declarations[item.material_id],
                workspace,
                source_name=item.source_name,
                materialize_content=False,
                isolate_content_errors=content_policy.get("isolate_content_errors", False),
            )
        except MaterialFileError as error:
            if error.source_identity != (item.size_bytes, item.sha256):
                raise IncomingContractError("INCOMING_BATCH_CHANGED", "读取时文件发生变化，请重新检查文件。") from error
            failures.reject(item, error.category, 'material_type', 'ingress')
            inspected.append(item)
        else:
            snapshots.append(snapshot)
            inspected.append(snapshot)
    actual = tuple(sorted((item.material_id, item.source_name, item.size_bytes, item.sha256) for item in inspected))
    if actual != current.identity:
        raise IncomingContractError("INCOMING_BATCH_CHANGED", "读取时文件发生变化，请重新检查文件。")
    failures.check(snapshots, None)
    required = PhaseBKernel(manager).required_material_content(
        tuple(snapshots), **({"allow_failed_retry": True} if not stable_idle else {}))
    selected_batch = replace(current, files=tuple(
        item for item in current.files if (item.material_id, item.source_name) in required))
    options = dict(pdf_page_renderer=pdf_page_renderer,
                   legacy_workbook_converter=legacy_workbook_converter,
                   xlsx_formula_recalculator=xlsx_formula_recalculator,
                   workbook_visuals=workbook_visuals,
                   workbook_page_renderer=workbook_page_renderer)
    if selected_batch.files and content_options_factory is not None:
        options = content_options_factory(selected_batch)
    options.update(content_policy)
    tool_identity = options.pop('conversion_identity', None)
    conditions = failures.conversion_key(options, tool_identity) if selected_batch.files else None
    pending = []
    for item in snapshots:
        cached = failures.lookup(item, conditions) if (item.material_id, item.source_name) in required else None
        if cached:
            failures.reject(item, cached, 'material_content')
        else:
            pending.append(item)
    snapshots = pending
    _bind_xls_batch_cache(workspace, tuple(item for item in snapshots
        if (item.material_id, item.source_name) in required), options)
    def materialize(item):
        if stop_requested is not None and stop_requested():
            raise RunInputCancelled("the user stopped this run")
        if (item.material_id, item.source_name) not in required or item.content_view.error_code is not None:
            return item
        try:
            return replace(item, content_view=build_content_view(
                item.snapshot_path, item.media_type, source_name=item.source_name, **options))
        except MaterialFileError as error:
            if _file_sha256(item.snapshot_path) != (item.size_bytes, item.sha256):
                raise IncomingContractError("INCOMING_BATCH_CHANGED", "读取时文件发生变化，请重新检查文件。") from error
            failures.reject(item, error.category, 'material_content', conditions)
            return None
    if sum(item.media_type == "message/rfc822" and (item.material_id,item.source_name) in required for item in snapshots)>1:
        from concurrent.futures import ThreadPoolExecutor
        from contextvars import copy_context
        # Bound preparation separately from model concurrency; preserve source order
        # and diagnostic/resource context while preparing independent emails.
        # One converter owns the XLS batch. Only mail parsing is parallel;
        # other formats finish before entering the mail worker pool.
        prepared = {id(item): materialize(item) for item in snapshots if item.media_type != "message/rfc822"}
        with ThreadPoolExecutor(max_workers=4) as pool:
            futures = {id(item): pool.submit(copy_context().run, materialize, item)
                       for item in snapshots if item.media_type == "message/rfc822"}
            snapshots = [futures[id(item)].result() if id(item) in futures else prepared[id(item)] for item in snapshots]
    else:
        snapshots=[materialize(item) for item in snapshots]
    # Declared selections use frozen bytes. Other modes also recheck the full
    # click, including every file excluded during preparation.
    if batch.input_policy != "inputs.declared-selection.v1":
        final_batch = scan_incoming(
            workspace.root,
            manifest,
            workspace_stable_idle=stable_idle,
            reference_paths=batch.reference_paths,
            declared_options=dict(batch.declared_options),
            archive_root=batch.archive_root or None,
        )
        if final_batch.identity != current.identity or not final_batch.ready:
            raise IncomingContractError("INCOMING_BATCH_CHANGED", "本次检查期间文件发生变化，请确认复制完成后再试。")
    # The package may decode just one of several byte-identical copies. Its
    # undecoded aliases cannot stand in for a rejected representative.
    rejected_content = {(item.role, item.sha256): failures.rejected[item.material_id, item.source_name]
                        for item in inspected if (item.material_id, item.source_name) in failures.rejected}
    retained = []
    for item in snapshots:
        if item is None:
            continue
        if (item.role, item.sha256) in rejected_content:
            failures.reject(item, *rejected_content[item.role, item.sha256])
        else:
            retained.append(item)
    effective = tuple(retained)
    failures.check(effective, skipped)
    return effective


def visible_formal_output_paths(paths: tuple[Path, ...]) -> tuple[Path, ...]:
    """Hide only Office owner/lock files from the formal-results presentation."""

    return tuple(path for path in paths if not path.name.startswith("~$"))


def _workspace_incoming_blocker(root: Path) -> Path | None:
    for incoming in (_user_intake_root(root), root / "incoming"):
        blocker = _incoming_root_blocker(incoming)
        if blocker is not None:
            return blocker
    return None


def _incoming_root_blocker(incoming: Path) -> Path | None:
    """Preserve new user inputs and any untouched legacy intake bytes."""

    if not incoming.exists() and not incoming.is_symlink():
        return None
    if _is_link_or_junction(incoming) or not incoming.is_dir():
        return incoming
    for material_directory in sorted(incoming.iterdir(), key=lambda item: item.name.casefold()):
        if _is_link_or_junction(material_directory) or not material_directory.is_dir():
            return material_directory
        pending = [material_directory]
        while pending:
            directory = pending.pop()
            for entry in sorted(directory.iterdir(), key=lambda item: item.name.casefold()):
                if _is_link_or_junction(entry) or not entry.is_dir():
                    return entry
                pending.append(entry)
    return None


def _raise_lifecycle_blocked(blocker: Path) -> None:
    raise IncomingContractError(
        "INCOMING_LIFECYCLE_BLOCKED",
        f"待处理文件仍在“{blocker.parent}”。请先完成本批，或将待处理文件移出输入文件夹后重试。",
    )


def guard_package_install(manager: Any, artifact: Path) -> None:
    """Verify the artifact; retained workspaces are never deleted by installation."""
    from local_doc_output.phase_b.packages import verify_ldospkg
    verify_ldospkg(artifact)


def guard_package_update(manager: Any, artifact: Path) -> None:
    from local_doc_output.phase_b.packages import structural_update_reason, verify_ldospkg

    verified = verify_ldospkg(artifact)
    # The current app intake is copied by the existing kernel update transaction.
    # Untouched legacy intake is outside that layout and remains protected.
    current = next((item for item in manager.list_installed()
                    if item.package_id == verified.manifest.package_id), None)
    if current is not None:
        blocker = _incoming_root_blocker(current.workspace_path / "incoming")
        if blocker is not None:
            intake = manager.root / "user-workspaces" / current.workspace_id
            if structural_update_reason(manager.verify_installed(current), verified.manifest,
                                        has_app_intake=intake.exists() or intake.is_symlink()) is None:
                _raise_lifecycle_blocked(blocker)


def guard_package_uninstall(manager: Any, package_id: str) -> None:
    """Uninstall preserves intake and history; the kernel guards stable IDLE."""
    # Retained inputs, including archived workspaces, are not deletion targets.
    # The normal uninstall transaction still verifies the selected workspace
    # and any replacement, and excludes active runtime claims.
    return None


@dataclass(frozen=True, slots=True)
class PackageActionResult:
    package_id: str
    package_version: str
    package_identity: str
    workspace_id: str


class AppServices:
    """Application-locked adapters; no Phase B truth or lock is duplicated here."""

    def __init__(self, config: AppConfig) -> None:
        if not isinstance(config, AppConfig):
            raise TypeError("config must be an AppConfig")
        self.config = config

    def _with_manager(
        self,
        operation: Callable[[Any], _Result],
        *,
        timeout_seconds: float = 0.0,
    ) -> _Result:
        """Construct and use the manager only under the outer application lock.

        ``PhaseBPackageManager`` construction may resume a durable lifecycle
        transaction.  Keeping construction inside this helper preserves the
        fixed order: application lifecycle -> package lifecycle -> runtime
        claim -> workspace mutation.  No raw manager is exposed to callers.
        """

        if not callable(operation):
            raise TypeError("operation must be callable")
        with application_lifecycle_lock(
            self.config.control_path,
            timeout_seconds=timeout_seconds,
        ):
            from local_doc_output.phase_b.packages import PhaseBPackageManager

            manager = PhaseBPackageManager(self.config.data_path)
            return operation(manager)

    def active(self, *, timeout_seconds: float = 0.0):
        return self._with_manager(
            lambda manager: manager.ensure_default_active(),
            timeout_seconds=timeout_seconds,
        )

    def installed(self, *, timeout_seconds: float = 0.0) -> tuple[Any, ...]:
        return self._with_manager(
            lambda manager: manager.list_installed(),
            timeout_seconds=timeout_seconds,
        )

    def install(self, artifact: Path, *, timeout_seconds: float = 0.0) -> PackageActionResult:
        def perform(manager) -> PackageActionResult:
            guard_package_install(manager, artifact)
            value = manager.install(artifact)
            return PackageActionResult(value.package_id, value.package_version, value.package_identity, value.workspace_id)

        return self._with_manager(perform, timeout_seconds=timeout_seconds)

    def update(self, artifact: Path, *, timeout_seconds: float = 0.0) -> PackageActionResult:
        def perform(manager) -> PackageActionResult:
            guard_package_update(manager, artifact)
            value = manager.update(artifact, preserve_app_intake=True)
            return PackageActionResult(value.package_id, value.package_version, value.package_identity, value.workspace_id)

        return self._with_manager(perform, timeout_seconds=timeout_seconds)

    def activate(self, package_id: str, *, timeout_seconds: float = 0.0) -> PackageActionResult:
        def perform(manager) -> PackageActionResult:
            value = manager.activate(package_id).installed
            return PackageActionResult(value.package_id, value.package_version, value.package_identity, value.workspace_id)

        return self._with_manager(perform, timeout_seconds=timeout_seconds)

    def uninstall(
        self,
        package_id: str,
        *,
        confirm_preserve_data: bool,
        replacement_package_id: str | None = None,
        timeout_seconds: float = 0.0,
    ) -> None:
        def perform(manager) -> None:
            guard_package_uninstall(manager, package_id)
            manager.uninstall(
                package_id,
                confirm_preserve_data=confirm_preserve_data,
                replacement_package_id=replacement_package_id,
            )

        self._with_manager(
            perform,
            timeout_seconds=timeout_seconds,
        )

    def view(self, readiness, *, timeout_seconds: float = 0.0):
        def perform(manager):
            from local_doc_output.phase_b.ui_model import build_app_view

            return build_app_view(manager, readiness)

        return self._with_manager(perform, timeout_seconds=timeout_seconds)

    def artifact_roots(self, *, timeout_seconds: float = 0.0) -> tuple[Path, ...]:
        def perform(manager) -> tuple[Path, ...]:
            active = manager.active()
            if active is None:
                return ()
            try:
                layout = active.workspace
                return (layout.outputs, layout.runs, layout.history, layout.state_current, layout.state_backups)
            finally:
                active.release_runtime_claim()

        return self._with_manager(perform, timeout_seconds=timeout_seconds)

    def resume_pending(self, *, timeout_seconds: float = 0.0) -> None:
        def perform(manager) -> None:
            manager.resume_pending_lifecycle()
            active = manager.active()
            if active is None:
                return
            try:
                from local_doc_output.phase_b.runtime import PhaseBKernel

                PhaseBKernel(manager).resume_pending_settlement()
            finally:
                active.release_runtime_claim()

        self._with_manager(perform, timeout_seconds=timeout_seconds)


def bind_view_run_performance(
    config: AppConfig,
    view,
    *,
    observed_at: str | None = None,
    force_completed: bool = False,
) -> Mapping[str, Any] | None:
    """Bind app-only timing evidence to the exact Phase B run shown by the UI.

    The primary path uses ``view.workspace_path`` and ``view.run_id`` from the
    Phase B view model, so it neither invents a second active-run locator nor
    changes runtime state.  The legacy activity scan is retained only when the
    supplied view has no exact run identity.
    """

    from local_doc_output.phase_b.workspaces import read_stable_json
    from local_doc_output_app.activity import (
        RUN_PERFORMANCE_FILENAME,
        RUN_PERFORMANCE_SCHEMA,
        _atomic_json,
        _safe_json,
        bind_active_run_performance,
        read_pending_performance,
    )

    workspace = view.workspace_path
    run_id = view.run_id
    pending = read_pending_performance(config.control_path)
    if not isinstance(workspace, Path) or type(run_id) is not str or not run_id or pending is None:
        return bind_active_run_performance(
            config.control_path,
            config.data_path / "workspaces",
            observed_at=observed_at,
        )
    if pending.get("package_id") != view.active_package_id:
        return None
    run_root = workspace / "runs" / run_id
    record_path = run_root / "run.json"
    if not record_path.is_file() or record_path.is_symlink():
        return None
    run_record = read_stable_json(record_path, root=workspace)
    if run_record.get("run_id") != run_id or run_record.get("package_id") != pending.get("package_id"):
        return None
    performance_path = run_root / "diagnostics" / RUN_PERFORMANCE_FILENAME
    if not performance_path.parent.is_dir() or performance_path.parent.is_symlink():
        return None
    existing = (
        _safe_json(performance_path)
        if performance_path.is_file() and not performance_path.is_symlink()
        else None
    )
    now = observed_at or datetime.now(timezone.utc).replace(microsecond=0).isoformat()
    datetime.fromisoformat(now.replace("Z", "+00:00"))
    started = str(pending["operation_started_at"])
    if existing is not None and existing.get("schema_version") == RUN_PERFORMANCE_SCHEMA:
        started = str(existing.get("started_at", started))
    state = str(run_record.get("state", "UNKNOWN"))
    completed = force_completed or state in {"AWAITING_COMMIT", "SUCCEEDED", "FAILED", "IDLE"}
    candidate_ready_at: str | None = None
    elapsed_seconds: float | None = None
    if existing is not None and type(existing.get("candidate_ready_at")) is str:
        candidate_ready_at = str(existing["candidate_ready_at"])
        stored_elapsed = existing.get("elapsed_seconds")
        elapsed_seconds = (
            float(stored_elapsed)
            if type(stored_elapsed) in {int, float} and stored_elapsed >= 0
            else max(
                0.0,
                (
                    datetime.fromisoformat(candidate_ready_at.replace("Z", "+00:00"))
                    - datetime.fromisoformat(started.replace("Z", "+00:00"))
                ).total_seconds(),
            )
        )
    elif completed:
        if state == "AWAITING_COMMIT" and not force_completed and observed_at is None:
            from .activity import completed_candidate_observation
            observed = completed_candidate_observation(config.control_path, run_record)
            if observed is None:
                return existing
            now = observed["completed_at"]
            started = observed["started_at"]
        candidate_ready_at = now
        elapsed_seconds = max(
            0.0,
            (
                datetime.fromisoformat(now.replace("Z", "+00:00"))
                - datetime.fromisoformat(started.replace("Z", "+00:00"))
            ).total_seconds(),
        )
    payload: dict[str, object] = {
        "schema_version": RUN_PERFORMANCE_SCHEMA,
        "run_id": run_id,
        "package_id": pending["package_id"],
        "function_id": pending["function_id"],
        "data_bucket": pending["data_bucket"],
        "stage": pending["stage"],
        "app_version": pending["app_version"],
        "runtime_version": pending["runtime_version"],
        "total_bytes": pending["total_bytes"],
        "material_count": pending["material_count"],
        "preflight_complete": True,
        "started_at": started,
        "observed_at": now,
        "candidate_ready_at": candidate_ready_at,
        "elapsed_seconds": elapsed_seconds,
        "contains_business_content": False,
    }
    _atomic_json(performance_path, payload)
    return payload


def recommended_model_concurrency(config: AppConfig, manifest) -> int:
    """Use the package limit on its declared service; disclose untested models in UI."""
    from .config import DEFAULT_ENDPOINT_MODEL_CONCURRENCY, DEFAULT_MODEL_CONCURRENCY, DEFAULT_PROVIDER_ENDPOINT
    preference = getattr(manifest, "execution_preferences", None)
    if (preference is not None and config.provider == "openai-compatible"
            and preference["endpoint"] == config.provider_endpoint):
        return int(preference["model_concurrency"])
    if config.provider == "openai-compatible" and config.provider_endpoint == DEFAULT_PROVIDER_ENDPOINT:
        return DEFAULT_ENDPOINT_MODEL_CONCURRENCY
    return DEFAULT_MODEL_CONCURRENCY


def freeze_requested_role(config, workspace, manifest, selected_options, role):
    from . import dependencies
    from local_doc_output.phase_b.materials import CONTENT_POLICY_CAPABILITIES, ingest_material, build_content_view

    def scan():
        return scan_incoming(workspace.root, manifest, workspace_stable_idle=False,
                             declared_options=selected_options, on_demand_role=role)

    batch = scan()
    if not batch.ready:
        raise IncomingContractError("INCOMING_BATCH_CHANGED", "；".join(batch.issues) or "还需要补充相关材料。")
    if not batch.files:
        return ()
    options = dependencies.renderer_options(config, batch)
    options.update({key: True for capability, key in CONTENT_POLICY_CAPABILITIES.items()
                    if capability in manifest.required_kernel_capabilities})
    snapshots = tuple(ingest_material(item.path, manifest.material(role), workspace,
                                      source_name=item.source_name, materialize_content=False,
                                      isolate_content_errors=options.get("isolate_content_errors", False))
                      for item in batch.files)
    _bind_xls_batch_cache(workspace, snapshots, options)
    snapshots = tuple(replace(item, content_view=build_content_view(
        item.snapshot_path, item.media_type, source_name=item.source_name, **options))
        if item.content_view.error_code is None else item for item in snapshots)
    actual = tuple(sorted((item.material_id, item.source_name, item.size_bytes, item.sha256) for item in snapshots))
    final = scan()
    if actual != batch.identity or not final.ready or final.identity != actual:
        raise IncomingContractError("INCOMING_BATCH_CHANGED", "补充材料在读取期间发生变化，请重新核对。")
    return snapshots


def runtime_configuration(config: AppConfig, active, *, material_count: int | None = None, run_options=None, declared_options=None):
    """Project saved settings into the existing kernel service bundle, with zero preflight calls."""

    from local_doc_output.ai_structuring import AI_TEXT_GENERATION_CAPABILITY
    from local_doc_output.phase_b.runtime import KernelServiceBundle, RunAuthorization
    from local_doc_output.phase_b.ui_model import ServiceReadiness

    from .public_search import CAPABILITY as public_holiday_search_capability, PublicHolidaySearch

    if active is None:
        return None, None, ServiceReadiness(False, "未选择", "未选择", "请先启用功能")
    defaults = getattr(active.manifest, "model_defaults", None) or {}
    if defaults:
        # A package may declare its own model parameters; absent keys keep the application settings.
        from dataclasses import replace
        config = replace(config, **{target: defaults[key] for key, target in (
            ("model", "model"), ("fallback_model", "fallback_model"),
            ("max_tokens", "provider_max_tokens"), ("model_concurrency", "model_concurrency")) if key in defaults})
    if config.model_concurrency is None:
        from dataclasses import replace
        config = replace(config, model_concurrency=recommended_model_concurrency(config, active.manifest))
    requires_ai = AI_TEXT_GENERATION_CAPABILITY in active.manifest.required_kernel_capabilities
    option_declarations = getattr(active.manifest, "run_options", ())
    selected_options = {}
    if option_declarations or declared_options is not None:
        from local_doc_output.phase_b.manifest import resolve_run_options
        selected_options = resolve_run_options(active.manifest, declared_options)
    planned = None if material_count is None else planned_provider_call_budget(config, material_count)
    requires_holiday_search = public_holiday_search_capability in active.manifest.required_kernel_capabilities
    if requires_holiday_search and planned is not None:
        # Reserve two public searches and one extraction with the configured fallback.
        extraction_attempts = 2 if config.fallback_model and config.fallback_model != config.model else 1
        planned += 2 + extraction_attempts
    plan = provider_plan(config, requires_ai=requires_ai, planned_call_budget=planned,
                         model_temperatures=defaults.get("model_temperatures"))
    if not plan.ready:
        return None, None, ServiceReadiness(False, config.provider or "未配置", config.model or "未配置", plan.detail)
    services: dict[str, object] = {"run.model_concurrency": config.model_concurrency}
    from .archive_io import ARCHIVE_LIST_FILES_SERVICE, ARCHIVE_ROOT_CAPABILITY, list_archive_files
    if ARCHIVE_ROOT_CAPABILITY in active.manifest.required_kernel_capabilities:
        configured_archive_root = config.archive_root
        services[ARCHIVE_LIST_FILES_SERVICE] = lambda root=configured_archive_root: list_archive_files(root)
    if "run.options.on-demand" in active.manifest.required_kernel_capabilities:
        from .server import request_run_options
        services["run.request-options"] = request_run_options
    if "documents.native-office" in active.manifest.required_kernel_capabilities:
        from .native_office import NativeOfficeService
        services["documents.native-office"] = NativeOfficeService()
    if option_declarations:
        services["run.declared-options"] = selected_options
        from local_doc_output.phase_b.manifest import on_demand_material_ids
        if on_demand_material_ids(active.manifest, selected_options):
            workspace, manifest = active.workspace, active.manifest
            services["run.freeze-reference"] = lambda role: freeze_requested_role(
                config, workspace, manifest, selected_options, role)
    from .reference_inputs import enabled as reference_inputs_enabled
    if run_options and ("invoice-pl.output-options.v1" in active.manifest.provided_business_capabilities
                        or reference_inputs_enabled(active.manifest)):
        from copy import deepcopy
        services["run.package_options"] = deepcopy(run_options)
    if requires_ai:
        # Missing override means the machine's local run date. An explicitly
        # present (including empty) override still uses the strict parser.
        # Resolve once before constructing the service; the resulting bundle
        # freezes the date for the entire run and both renderers.
        try:
            document_date = (document_date_from_environment()
                             if "LDOS_PHASE_B_DOCUMENT_DATE" in os.environ else date.today())
        except ProviderConfigurationError:
            return None, None, ServiceReadiness(
                False, plan.provider, plan.model or "不适用",
                "受控文档日期无效，请修正 LDOS_PHASE_B_DOCUMENT_DATE 后重试；历史结果仍可查看。",
            )
        services["run.document_date"] = document_date
        services[AI_TEXT_GENERATION_CAPABILITY] = build_provider_service(plan)
        if requires_holiday_search:
            services[public_holiday_search_capability] = PublicHolidaySearch(plan)
    config_identity = plan.config_identity
    if option_declarations:
        from local_doc_output.phase_b.canonical_json import stable_json_identity
        _, config_identity = stable_json_identity({"provider": config_identity, "run_options": selected_options})
    return (
        KernelServiceBundle(frozenset(active.manifest.required_kernel_capabilities), services),
        RunAuthorization(plan.call_budget, config_identity),
        ServiceReadiness(True, plan.provider, plan.model or "不适用", plan.detail),
    )


def planned_provider_call_budget(config: AppConfig, material_count: int) -> int:
    """Finite physical-call bound for the shipped whole-file/stage workflow.

    At most one L1 group per material plus one cross-group relationship stage;
    the Invoice/PL one-batch stage is within this bound. Each logical request
    includes one bounded package schema recovery, one repeat after the output
    limit and its configured distinct fallback, not an unbounded retry loop.
    Unchanged/history-only groups consume nothing. This is a ceiling, not an
    assertion that all materials are charged; an explicit smaller user cap is
    preserved by provider_plan. It is unrelated to development/test budgets.
    """
    if type(material_count) is not int or material_count < 0:
        raise ValueError("material_count must be a non-negative integer")
    attempts = 3 if config.fallback_model and config.fallback_model != config.model else 1
    # ShippedPO permits one schema recovery per L1 group and one per
    # relationship stage. Include those logical requests before main/fallback.
    return (max(1, material_count) + 1) * 2 * attempts


def bind_deferred_visuals(services, snapshots, options_factory):
    """Expose only this run's immutable snapshots to the package's lazy request."""
    capability = "workbook.visuals.on-demand"
    if capability not in services.capabilities:
        return services
    from local_doc_output.phase_b.runtime import KernelServiceBundle
    from local_doc_output.phase_b.deferred_visuals import DeferredWorkbookVisuals
    values = dict(services.services)
    values[capability] = DeferredWorkbookVisuals(snapshots, options_factory)
    return KernelServiceBundle(services.capabilities, values)
