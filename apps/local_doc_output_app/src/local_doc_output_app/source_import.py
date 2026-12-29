"""Optional per-role source folders, one-click import and in-page file adding.

Generic application feature (no package-specific branches):

* each installed package's declared primary inputs, updates and references
  may get several external source folders; the choice is stored next to the package's
  user input folders and can be changed at any time;
* "导入" copies new or changed files from those folders into the existing user
  input folders; dragging/selecting files in the page uses the same routine;
* identity is the file content (SHA-256) shared by every entry point: the same
  bytes are never copied twice, whatever the name, folder or entry point;
* a different file with an existing name is kept as ``原名_YYYYMMDD_NN``;
* a material declared with ``max_count == 1`` keeps exactly one current file;
  the previous version is moved to ``input-history`` (still inspectable,
  never consumed again), and several different new candidates at once are
  reported instead of picking one;
* external originals are only read; nothing is moved, changed or deleted there.

Configuring or changing a folder never imports, runs or calls a model.
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import tempfile
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Any, Iterable, Mapping

from local_doc_output_app.archive_io import ARCHIVE_ROOT_CAPABILITY

SOURCE_FOLDERS_FILENAME = "source-folders.json"
IMPORT_REGISTRY_FILENAME = "import-registry.json"
SOURCE_MEMORY_FILENAME = 'source-memory.json'
HISTORY_DIRECTORY = "input-history"
TEMP_DIRECTORY = ".import-staging"
SOURCE_FOLDERS_SCHEMA = "ldos-source-folders:v2"
IMPORT_REGISTRY_SCHEMA = "ldos-import-registry:v1"
DATE_REQUIRED_ROLES = frozenset({"primary_input", "update_input"})
ELIGIBLE_ROLES = DATE_REQUIRED_ROLES | {"reference"}
_MAX_REGISTRY_ENTRIES = 5000


class SourceImportError(ValueError):
    """User-facing configuration problem (message is shown as-is)."""


@dataclass(slots=True)
class ImportReport:
    added: list[str] = field(default_factory=list)          # 新增或更新的文件（显示名）
    duplicates: list[str] = field(default_factory=list)     # 相同内容，已跳过
    archived: list[str] = field(default_factory=list)       # 被新版本替换、移入历史的旧文件
    failed: list[str] = field(default_factory=list)         # 读取或复制失败
    issues: list[str] = field(default_factory=list)         # 需要用户处理的来源选择问题
    unconfigured: list[str] = field(default_factory=list)   # 未设置来源文件夹的材料
    offline: int = 0
    waiting: int = 0
    skipped: list[str] = field(default_factory=list)
    undecided: int = 0
    judged: int = 0
    provider_calls: int = 0

    @property
    def changed(self) -> bool:
        return bool(self.added or self.archived)

    def summary(self) -> str:
        parts = []
        if self.added:
            parts.append(f"新增或更新 {len(self.added)} 份")
        if self.duplicates:
            parts.append(f"相同内容跳过 {len(self.duplicates)} 份")
        if self.archived:
            parts.append(f"旧版本移入历史 {len(self.archived)} 份")
        if self.failed:
            parts.append(f"未能导入 {len(self.failed)} 份")
        lines = ['；'.join(parts)] if parts else []
        if self.offline:
            lines.append(f'{self.offline} 份文件尚未同步到本机，本次未导入')
        if self.waiting:
            lines.append(f'{self.waiting} 份文件暂未就绪（正在写入或不完整），下次导入再试')
        if self.skipped:
            lines.append(f'{len(self.skipped)} 份文件判断为与本功能无关，已跳过（见已跳过的文件）')
        if self.undecided:
            lines.append(f'{self.undecided} 份文件未能完成判断，下次导入再试')
        if self.judged:
            lines.append(f'本次用智能服务判断了 {self.judged} 份文件')
        return '  \n'.join(lines) or '没有发现新的或变化的文件'


def _services():
    from local_doc_output_app import services

    return services


def materials_with_import_roles(manifest: Any) -> tuple[Any, ...]:
    return tuple(item for item in manifest.materials if item.role in ELIGIBLE_ROLES)


def eligible_materials(manifest: Any) -> tuple[Any, ...]:
    if ARCHIVE_ROOT_CAPABILITY in getattr(manifest, "required_kernel_capabilities", ()):
        return ()
    return materials_with_import_roles(manifest)


def user_root(workspace_root: Path) -> Path:
    return _services()._user_intake_root(Path(workspace_root)).parent


def _material_directory(workspace_root: Path, manifest: Any, material_id: str) -> Path:
    services = _services()
    names = services._validated_user_directory_names(manifest)
    if material_id not in names:
        raise SourceImportError("该功能没有这个输入项。")
    incoming = services._user_intake_root(Path(workspace_root))
    directory = incoming / names[material_id]
    for path in (incoming.parent.parent, incoming.parent, incoming, directory):
        if path.is_symlink() or services._is_link_or_junction(path):
            raise SourceImportError(f"输入文件夹不可用：{path}")
        path.mkdir(exist_ok=True)
    return directory


def _history_directory(workspace_root: Path, manifest: Any, material_id: str) -> Path:
    names = _services()._validated_user_directory_names(manifest)
    return user_root(workspace_root) / HISTORY_DIRECTORY / names[material_id]


def _read_json(path: Path) -> dict[str, Any]:
    try:
        value = json.loads(path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        return {}
    except (OSError, ValueError):
        return {}
    return value if isinstance(value, dict) else {}


def _write_json(path: Path, value: Mapping[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    handle, temporary = tempfile.mkstemp(prefix=".tmp-", dir=path.parent)
    try:
        with os.fdopen(handle, "w", encoding="utf-8") as stream:
            json.dump(value, stream, ensure_ascii=False, indent=2, sort_keys=True)
        os.replace(temporary, path)
    except BaseException:
        Path(temporary).unlink(missing_ok=True)
        raise


# ---------------------------------------------------------------------------
# Source-folder configuration
# ---------------------------------------------------------------------------

def load_source_folders(workspace_root: Path, manifest: Any) -> dict[str, dict]:
    data = _read_json(user_root(workspace_root) / SOURCE_FOLDERS_FILENAME)
    folders = data.get('folders')
    version = data.get('schema_version')
    if not isinstance(folders, dict) or version not in ('ldos-source-folders:v1', SOURCE_FOLDERS_SCHEMA):
        return {}
    result = {}
    for item in eligible_materials(manifest):
        spec = folders.get(item.material_id)
        if version == 'ldos-source-folders:v1' and isinstance(spec, str):
            spec = {'folders': [spec]}
        if not isinstance(spec, dict) or not isinstance(spec.get('folders'), list):
            continue
        paths = [p for p in spec['folders'] if isinstance(p, str) and p.strip()]
        if paths:
            result[item.material_id] = {'folders': paths, 'start_date': spec.get('start_date')}
    return result


def is_configured(workspace_root: Path, manifest: Any) -> bool:
    return bool(load_source_folders(workspace_root, manifest))


def setup_prompt_pending(workspace_root: Path, manifest: Any) -> bool:
    """True until the user has saved or skipped the install-time prompt once."""
    data = _read_json(user_root(workspace_root) / SOURCE_FOLDERS_FILENAME)
    return bool(eligible_materials(manifest)) and not data.get("prompted")


def _normalized_folder(value: str, workspace_root: Path, label: str = '来源文件夹') -> Path:
    text = value.strip().strip('"').strip("'")
    path = Path(text).expanduser()
    if not path.is_absolute():
        raise SourceImportError(f"请填写完整的文件夹路径：{text}")
    path = Path(os.path.abspath(path))
    if any(_services()._is_link_or_junction(part) for part in (path, *path.parents)):
        raise SourceImportError(f"{label}请使用普通文件夹，不要选择链接：{text}")
    if not path.is_dir():
        raise SourceImportError(f"找不到这个文件夹，或它不是文件夹：{text}")
    application_root = Path(os.path.abspath(Path(workspace_root))).parent.parent
    try:
        path.resolve().relative_to(application_root.resolve())
    except ValueError:
        return path.resolve()
    raise SourceImportError(f"{label}不能放在应用的保存位置里：{text}")


def distribution_folder(workspace_root: Path) -> str:
    return _read_json(user_root(workspace_root) / SOURCE_FOLDERS_FILENAME).get('distribution_folder', '')


def checked_destination(workspace_root: Path, value: str, sources: Mapping[str, Any]) -> Path:
    folder = _normalized_folder(value, workspace_root, '指定文件夹')
    for spec in sources.values():
        for source in map(Path, spec['folders']):
            if folder.is_relative_to(source) or source.is_relative_to(folder):
                raise SourceImportError('指定文件夹和来源文件夹不能相同或互相包含。')
    return folder


def save_source_folders(workspace_root: Path, manifest: Any, folders: Mapping[str, Any], *,
                        destination: str | None = None) -> dict[str, dict]:
    """Validate and persist; an empty value means not set. Never imports anything."""
    result = {}
    problems = []
    for item in eligible_materials(manifest):
        spec = folders.get(item.material_id)
        if not spec:
            continue
        if isinstance(spec, str):
            spec = {'folders': [spec]}
        try:
            paths = [str(_normalized_folder(path, workspace_root)) for path in spec['folders'] if path.strip()]
            if not paths:
                continue
            start = spec.get('start_date')
            result[item.material_id] = {'folders': list(dict.fromkeys(paths)),
                                        'start_date': date.fromisoformat(str(start)).isoformat() if start else None}
        except SourceImportError as exc:
            problems.append(f"{item.display_name}：{exc}")
        except ValueError:
            problems.append(f"{item.display_name}：请填写有效的扫描导入起始日期。")
    if problems:
        raise SourceImportError("；".join(problems))
    extra = {}
    if getattr(manifest, 'output_distribution', None):
        value = distribution_folder(workspace_root) if destination is None else destination.strip()
        extra['distribution_folder'] = str(checked_destination(workspace_root, value, result)) if value else ''
    _write_json(user_root(workspace_root) / SOURCE_FOLDERS_FILENAME, {
        "schema_version": SOURCE_FOLDERS_SCHEMA, "folders": result, "prompted": True, **extra,
        "updated_at": datetime.now().isoformat(timespec="seconds"),
    })
    return result


def skip_setup_prompt(workspace_root: Path, manifest: Any) -> None:
    current = load_source_folders(workspace_root, manifest)
    _write_json(user_root(workspace_root) / SOURCE_FOLDERS_FILENAME, {
        "schema_version": SOURCE_FOLDERS_SCHEMA, "folders": current, "prompted": True,
        "updated_at": datetime.now().isoformat(timespec="seconds"),
    })


# ---------------------------------------------------------------------------
# Import
# ---------------------------------------------------------------------------

def _sha256_file(path: Path) -> tuple[int, str]:
    digest = hashlib.sha256()
    size = 0
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            size += len(chunk)
            digest.update(chunk)
    return size, digest.hexdigest()


def _accepted_extensions(declaration: Any) -> set[str]:
    mime = _services().MIME_EXTENSIONS
    return {f".{extension.casefold()}" for media_type in declaration.media_types
            for extension in mime.get(media_type, ())}


def accepted_extensions(manifest: Any, material_id: str) -> tuple[str, ...]:
    """File suffixes (without dot) that a role accepts, for the page's file picker."""
    declaration = next((item for item in manifest.materials if item.material_id == material_id), None)
    if declaration is None:
        return ()
    return tuple(sorted(extension.lstrip(".") for extension in _accepted_extensions(declaration)))


def _listed_files(directory: Path) -> list[Path]:
    if not directory.is_dir():
        return []
    return sorted((path for path in directory.iterdir() if path.is_file() and not path.is_symlink()),
                  key=lambda path: path.name.casefold())


def _known_hashes(paths: Iterable[Path]) -> dict[str, Path]:
    known: dict[str, Path] = {}
    for path in paths:
        try:
            known.setdefault(_sha256_file(path)[1], path)
        except OSError:
            continue
    return known


_VERSION_SUFFIX = re.compile(r"_(\d{8})_(\d{2,})\Z")


def _version_name(name: str, taken: set[str], today: str) -> str:
    path = Path(name)
    stem = _VERSION_SUFFIX.sub("", path.stem)
    serial = 1
    for existing in taken:
        candidate = Path(existing)
        match = _VERSION_SUFFIX.search(candidate.stem)
        if match and candidate.stem[: match.start()] == stem and match.group(1) == today:
            serial = max(serial, int(match.group(2)) + 1)
    while True:
        value = f"{stem}_{today}_{serial:02d}{path.suffix}"
        if value.casefold() not in {item.casefold() for item in taken}:
            return value
        serial += 1


@dataclass(slots=True)
class _Candidate:
    name: str
    data: bytes | Path
    sha256: str
    origin: str
    relative: str = ''


def _registry_append(root: Path, entries: list[dict[str, Any]]) -> None:
    if not entries:
        return
    path = root / IMPORT_REGISTRY_FILENAME
    data = _read_json(path)
    items = data.get("entries") if data.get("schema_version") == IMPORT_REGISTRY_SCHEMA else None
    items = list(items) if isinstance(items, list) else []
    items.extend(entries)
    _write_json(path, {"schema_version": IMPORT_REGISTRY_SCHEMA, "entries": items[-_MAX_REGISTRY_ENTRIES:]})


def _place(workspace_root: Path, manifest: Any, declaration: Any, candidates: list[_Candidate],
           report: ImportReport, *, now: datetime) -> None:
    """Shared by folder import and in-page adding."""
    directory = _material_directory(workspace_root, manifest, declaration.material_id)
    history = _history_directory(workspace_root, manifest, declaration.material_id)
    current = _listed_files(directory)
    archived = _listed_files(history)
    known = _known_hashes([*current, *archived])
    label = declaration.display_name
    fresh: list[_Candidate] = []
    seen: set[str] = set()
    for item in candidates:
        if item.sha256 in known or item.sha256 in seen:
            report.duplicates.append(f"{label}：{item.name}")
            continue
        seen.add(item.sha256)
        fresh.append(item)
    if not fresh:
        return
    single_current = declaration.max_count == 1
    if single_current and len(fresh) > 1:
        report.issues.append(
            f"{label}只使用一个当前版本，但本次发现 {len(fresh)} 份内容不同的新文件（"
            + "、".join(item.relative or item.name for item in fresh)
            + "）。无法确定哪份是当前版本，均未导入；请在下方手动添加当前有效的一份。")
        return
    staging = user_root(workspace_root) / TEMP_DIRECTORY
    staging.mkdir(parents=True, exist_ok=True)
    today = now.strftime("%Y%m%d")
    taken = {path.name for path in [*current, *archived]}
    registry: list[dict[str, Any]] = []
    for item in fresh:
        try:
            from local_doc_output.source_materials import validate_source_name
            validate_source_name(item.name)
        except (TypeError, ValueError):
            report.failed.append(f"{label}：{item.name}（文件名不符合要求，请改名后重新导入）")
            continue
        target_name = item.name if item.name.casefold() not in {name.casefold() for name in taken} \
            else _version_name(item.name, taken, today)
        handle, temporary = tempfile.mkstemp(prefix=".import-", suffix=Path(item.name).suffix, dir=staging)
        try:
            with os.fdopen(handle, "wb") as stream:
                if isinstance(item.data, Path):
                    with item.data.open('rb') as source:
                        shutil.copyfileobj(source, stream)
                else:
                    stream.write(item.data)
            size, digest = _sha256_file(Path(temporary))
            if digest != item.sha256:
                raise OSError("copy verification failed")
            os.replace(temporary, directory / target_name)
        except OSError:
            Path(temporary).unlink(missing_ok=True)
            report.failed.append(f"{label}：{item.name}（复制失败，请关闭占用它的程序后重试）")
            continue
        taken.add(target_name)
        shown = item.relative or target_name
        if target_name != item.name:
            if item.relative:
                shown += f'，存为 {target_name}'
            shown += f'（原名 {item.name}）'
        report.added.append(f'{label}：{shown}')
        registry.append({"material_id": declaration.material_id, "stored_name": target_name,
                         "original_name": item.name, "origin": item.origin, "sha256": item.sha256,
                         "size_bytes": size, "imported_at": now.isoformat(timespec="seconds")})
        if single_current:
            history.mkdir(parents=True, exist_ok=True)
            for old in current:
                if old.name == target_name or not old.exists():
                    continue
                destination = history / old.name
                if destination.exists():
                    destination = history / _version_name(old.name, {path.name for path in _listed_files(history)}, today)
                shutil.move(str(old), str(destination))
                report.archived.append(f"{label}：{old.name}")
            current = [directory / target_name]
    _registry_append(user_root(workspace_root), registry)


def skipped_files(workspace_root: Path) -> list[str]:
    memory = _read_json(user_root(workspace_root) / SOURCE_MEMORY_FILENAME)
    return list(memory.get('skipped', {}).values())


def _already_imported(workspace_root, manifest):
    root = user_root(workspace_root)
    registry = _read_json(root / IMPORT_REGISTRY_FILENAME)
    known = {row['sha256'] for row in registry.get('entries', []) if isinstance(row, dict) and 'sha256' in row}
    for name in _services()._validated_user_directory_names(manifest).values():
        for directory in (root / 'inputs' / name, root / HISTORY_DIRECTORY / name):
            if not _services()._is_link_or_junction(directory):
                known.update(_known_hashes(_listed_files(directory)))
    return known


def import_from_sources(workspace_root: Path, manifest: Any, *, now: datetime | None = None,
                        config=None, progress=None) -> ImportReport:
    """Merge all eligible locations before judging any content or replacing a single file."""
    from .source_scan import SourceTypeMismatch, UnreadablePreview, scan
    from .source_triage import classify, decision_key

    now = now or datetime.now()
    report = ImportReport()
    materials = eligible_materials(manifest)
    labels = {item.material_id: item.display_name for item in materials}
    folders = load_source_folders(workspace_root, manifest)
    sources = scan(workspace_root, materials, folders, _accepted_extensions, now, report)
    if not sources:
        return report
    root = user_root(workspace_root)
    memory_path = root / SOURCE_MEMORY_FILENAME
    memory = _read_json(memory_path)
    paths = memory.setdefault('paths', {})
    decisions = memory.setdefault('decisions', {})
    skipped = memory.setdefault('skipped', {})
    known = _already_imported(workspace_root, manifest)
    groups = {}
    with tempfile.TemporaryDirectory(dir=root, prefix='.source-') as directory:
        staging = Path(directory)
        for source in sources:
            role = next(iter(source.relative))
            try:
                source.identify(paths, staging)
            except SourceTypeMismatch:
                report.failed.append(f'{labels[role]}：{source.relative[role]}（文件内容与扩展名不符，请核对格式后再导入）')
                continue
            except UnreadablePreview:
                report.undecided += 1
                continue
            except OSError:
                report.waiting += 1
                continue
            if source.digest in known:
                report.duplicates.append(f'{labels[role]}：{source.relative[role]}')
                skipped.pop(source.digest, None)
                continue
            if source.digest in groups:
                report.duplicates.append(f'{labels[role]}：{source.relative[role]}')
            choices = groups.setdefault(source.digest, {})
            for material_id in source.relative:
                choices.setdefault(material_id, source)
        pending = {key: choices for digest, choices in groups.items()
                   if (key := decision_key(digest, choices)) not in decisions}
        answers = classify(config, manifest, pending, staging, report, progress)
        decisions.update(answers)
        by_role = {}
        for digest, choices in groups.items():
            key = decision_key(digest, choices)
            decision = decisions.get(key)
            if decision is None:
                continue
            role = decision['material_id']
            if role is None:
                first = next(iter(choices))
                reason = decision['reason'] or '智能服务未提供具体理由'
                skipped[digest] = f'{choices[first].relative[first]}：{reason}'
                if key in answers:
                    report.skipped.append(skipped[digest])
                continue
            skipped.pop(digest, None)
            source = choices[role]
            try:
                copy = source.read(staging)
            except OSError:
                report.waiting += 1
                continue
            by_role.setdefault(role, []).append(_Candidate(source.path.name, copy, digest, str(source.path), source.relative[role]))
        # A successful decision survives a subsequent copy failure or conflict.
        _write_json(memory_path, memory)
        for item in materials:
            if item.material_id in by_role:
                _place(workspace_root, manifest, item, by_role[item.material_id], report, now=now)
    return report


def add_files(workspace_root: Path, manifest: Any, material_id: str, files: Iterable[tuple[str, bytes]],
              *, now: datetime | None = None) -> ImportReport:
    """In-page drag/select: same identity and version rules as folder import."""
    from local_doc_output.phase_b.manifest import MAX_MATERIAL_BYTES

    now = now or datetime.now()
    report = ImportReport()
    declaration = next((item for item in manifest.materials if item.material_id == material_id), None)
    if declaration is None:
        raise SourceImportError("该功能没有这个输入项。")
    extensions = _accepted_extensions(declaration)
    candidates = []
    for name, data in files:
        base = Path(str(name)).name
        if Path(base).suffix.casefold() not in extensions:
            report.failed.append(f"{declaration.display_name}：{base}（格式不符合要求，这里接受 {'、'.join(sorted(extensions))}）")
            continue
        if len(data) > MAX_MATERIAL_BYTES:
            report.failed.append(f"{declaration.display_name}：{base}（超过单文件大小限制）")
            continue
        candidates.append(_Candidate(base, bytes(data), hashlib.sha256(data).hexdigest(), "page-upload"))
    _place(workspace_root, manifest, declaration, candidates, report, now=now)
    return report


def history_files(workspace_root: Path, manifest: Any) -> dict[str, list[str]]:
    """Read-only listing of archived versions for the user to inspect."""
    result: dict[str, list[str]] = {}
    for declaration in materials_with_import_roles(manifest):
        names = [path.name for path in _listed_files(_history_directory(workspace_root, manifest, declaration.material_id))]
        if names:
            result[declaration.display_name] = names
    return result
