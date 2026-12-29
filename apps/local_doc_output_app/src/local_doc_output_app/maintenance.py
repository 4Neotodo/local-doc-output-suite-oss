"""Offline application-bundle verification, restart recovery, update, and data-preserving uninstall."""

from __future__ import annotations

import ast
import base64
import csv
import io
import hashlib
import json
import os
import posixpath
import re
import shutil
import stat
import sys
import tempfile
import time
import unicodedata
import uuid
from dataclasses import asdict, dataclass, replace
from datetime import datetime, timezone
from email import policy
from email.parser import BytesParser
from pathlib import Path, PurePosixPath
from typing import Any
from zipfile import ZipFile, ZipInfo

from .config import (
    APP_IDENTITY,
    LEGACY_APP_IDENTITY,
    SUITE_IDENTITY_SCHEMA, SUITE_MANIFEST_FILENAME, SUITE_MANIFEST_SCHEMA, SUITE_SITE,
    bundle_identity, validate_suite_identity, suite_required_paths, suite_package_artifacts, validate_retained_roots, validate_config,
    APP_IDENTITY_FILENAME, APP_BUNDLE_ROOT_ENV,
    AppConfig,
    AppConfigError,
    validate_application_bundle_root,
)
from .launcher import status
from .lifecycle import ApplicationLifecycleBusy, application_lifecycle_lock

APP_BUNDLE_MANIFEST = "APP_BUNDLE_MANIFEST.json"
APP_BUNDLE_SCHEMA = "ldos-offline-app-bundle:v1"
MAINTENANCE_TRANSACTION_SCHEMA = "ldos-app-maintenance-transaction:v1"
UNINSTALL_CONFIRMATION = "UNINSTALL_APPLICATION_KEEP_DATA"
UPDATE_PHASES = frozenset({"PREPARED", "OLD_MOVED", "NEW_ACTIVE", "CLEANUP_PENDING"})
UNINSTALL_PHASES = frozenset({"PREPARED", "REMOVED", "CLEANUP_PENDING"})
MAX_BUNDLE_FILE_BYTES = 512 * 1024 * 1024
MAX_BUNDLE_TOTAL_BYTES = 4 * 1024 * 1024 * 1024
MAX_BUNDLE_MANIFEST_BYTES = 8 * 1024 * 1024
MAX_BUNDLE_FILES = 20000
MAX_COMPRESSION_RATIO = 200
_SHA256 = re.compile(r"[0-9a-f]{64}\Z")
_WINDOWS_RESERVED = frozenset(
    {"con", "prn", "aux", "nul"}
    | {f"com{number}" for number in range(1, 10)}
    | {f"lpt{number}" for number in range(1, 10)}
)
_WINDOWS_FORBIDDEN = frozenset('<>:"|?*')


class MaintenanceError(RuntimeError):
    """An offline application maintenance request is unsafe or invalid."""


class MaintenanceRenameBlocked(MaintenanceError):
    """4: 预检受阻；5: 已发布卸载待办，不能再撤销。"""

    def __init__(self, message: str, *, exit_code: int = 4):
        super().__init__(message)
        self.exit_code = exit_code


@dataclass(frozen=True, slots=True)
class BundleFile:
    path: str
    byte_length: int
    sha256: str


@dataclass(frozen=True, slots=True)
class VerifiedApplicationBundle:
    path: str
    version: str
    bundle_sha256: str
    files: tuple[BundleFile, ...]
    schema_version: str = APP_BUNDLE_SCHEMA
    identity: dict | None = None


@dataclass(frozen=True, slots=True)
class MaintenanceReceipt:
    operation: str
    operation_id: str
    result: str
    completed_at: str
    app_bundle_root: str
    user_data_retained: bool
    source_bundle_sha256: str | None
    retained_files_root: str | None = None


def _utc_now() -> str:
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat()


def _sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _is_link_or_junction(path: Path) -> bool:
    if path.is_symlink():
        return True
    isjunction = getattr(os.path, "isjunction", None)
    return bool(isjunction is not None and isjunction(path))


def _safe_relative(value: object) -> str:
    if type(value) is not str or not value or unicodedata.normalize("NFC", value) != value:
        raise MaintenanceError("application bundle path is invalid")
    if "\\" in value or value.startswith("/") or "\x00" in value:
        raise MaintenanceError("application bundle path is invalid")
    path = PurePosixPath(value)
    if path.is_absolute() or path.as_posix() != value or any(part in {"", ".", ".."} for part in path.parts):
        raise MaintenanceError("application bundle path is not canonical")
    for segment in path.parts:
        if segment.endswith((".", " ")):
            raise MaintenanceError("application bundle path has a Windows alias")
        if any(ord(character) < 0x20 for character in segment) or any(
            character in _WINDOWS_FORBIDDEN for character in segment
        ):
            raise MaintenanceError("application bundle path is not Windows-safe")
        if segment.split(".", 1)[0].casefold() in _WINDOWS_RESERVED:
            raise MaintenanceError("application bundle path uses a reserved device name")
    return value


def _validate_relative_set(paths: tuple[str, ...]) -> None:
    leaves: set[str] = set()
    components: dict[str, str] = {}
    directories: set[str] = set()
    for value in paths:
        path = _safe_relative(value)
        parts = path.split("/")
        for index in range(1, len(parts) + 1):
            component = "/".join(parts[:index]); alias = component.casefold()
            if alias in components and components[alias] != component:
                raise MaintenanceError("offline update contains Windows-colliding paths")
            components[alias] = component
            if index < len(parts):
                if alias in leaves:
                    raise MaintenanceError("offline update has a file/directory collision")
                directories.add(alias)
            elif alias in leaves or alias in directories:
                raise MaintenanceError("offline update has duplicate or file/directory paths")
            else:
                leaves.add(alias)


def _regular(info: ZipInfo) -> bool:
    if info.is_dir() or info.filename.endswith("/"):
        return False
    if info.create_system == 3:
        mode = (info.external_attr >> 16) & 0xFFFF
        return stat.S_IFMT(mode) in {0, stat.S_IFREG} and not bool(info.external_attr & 0x400)
    return not bool(info.external_attr & 0x400)


def _duplicate_rejecting_object(pairs: list[tuple[str, Any]]) -> dict[str, Any]:
    value: dict[str, Any] = {}
    for key, item in pairs:
        if key in value:
            raise MaintenanceError(f"offline update JSON repeats key {key!r}")
        value[key] = item
    return value


def _strict_json(data: bytes) -> object:
    if data.startswith(b"\xef\xbb\xbf"):
        raise MaintenanceError("offline update JSON must not contain a UTF-8 BOM")
    try:
        return json.loads(data.decode("utf-8", errors="strict"), object_pairs_hook=_duplicate_rejecting_object,
                          parse_constant=lambda _: (_ for _ in ()).throw(MaintenanceError("non-finite JSON")))
    except MaintenanceError:
        raise
    except (UnicodeError, json.JSONDecodeError) as exc:
        raise MaintenanceError("offline update manifest is not strict UTF-8 JSON") from exc


def _preflight_zip_info(info: ZipInfo, *, maximum: int) -> None:
    if info.flag_bits & 1 or info.compress_type not in {0, 8}:
        raise MaintenanceError("offline update encryption/compression is unsupported")
    if info.file_size < 0 or info.file_size > maximum:
        raise MaintenanceError("offline update member exceeds the declared resource limit")
    if info.compress_size < 0:
        raise MaintenanceError("offline update member compression metadata is invalid")
    if info.file_size and info.compress_size == 0:
        raise MaintenanceError("offline update member has an invalid compression ratio")
    if info.compress_size and info.file_size / info.compress_size > MAX_COMPRESSION_RATIO:
        raise MaintenanceError("offline update member exceeds the compression-ratio limit")


def _read_zip_member_bounded(
    archive: ZipFile,
    info: ZipInfo,
    *,
    expected_length: int,
    maximum: int,
    capture: bool,
) -> tuple[bytes | None, str]:
    """Stream a member under declared bounds; capture only small control bytes."""

    _preflight_zip_info(info, maximum=maximum)
    if info.file_size != expected_length:
        raise MaintenanceError("offline update payload declared length differs from ZIP metadata")
    digest = hashlib.sha256()
    chunks: list[bytes] | None = [] if capture else None
    total = 0
    with archive.open(info, "r") as stream:
        while True:
            remaining = min(maximum, expected_length) + 1 - total
            if remaining <= 0:
                raise MaintenanceError("offline update payload exceeds the controlled limit")
            chunk = stream.read(min(1024 * 1024, remaining))
            if not chunk:
                break
            total += len(chunk)
            if total > maximum or total > expected_length:
                raise MaintenanceError("offline update payload exceeds the controlled limit")
            digest.update(chunk)
            if chunks is not None:
                chunks.append(chunk)
    if total != expected_length:
        raise MaintenanceError("offline update payload is truncated")
    return (None if chunks is None else b"".join(chunks)), digest.hexdigest()


def verify_offline_bundle(path: Path) -> VerifiedApplicationBundle:
    if not isinstance(path, Path) or path.suffix.lower() != ".zip" or _indirect(path) or not path.is_file():
        raise MaintenanceError("offline update must be an existing regular .zip file")
    try:
        with ZipFile(path) as archive:
            infos = archive.infolist()
            if not infos or len(infos) > MAX_BUNDLE_FILES + 1:
                raise MaintenanceError("offline update member count is outside the controlled limit")
            names = tuple(item.filename for item in infos)
            _validate_relative_set(names)
            if any(not _regular(item) for item in infos):
                raise MaintenanceError("offline update contains non-regular entries")
            if names.count(APP_BUNDLE_MANIFEST) != 1:
                raise MaintenanceError("offline update requires one APP_BUNDLE_MANIFEST.json")
            info_by_name = {item.filename: item for item in infos}
            manifest_info = info_by_name[APP_BUNDLE_MANIFEST]
            manifest_bytes, _ = _read_zip_member_bounded(
                archive,
                manifest_info,
                expected_length=manifest_info.file_size,
                maximum=MAX_BUNDLE_MANIFEST_BYTES,
                capture=True,
            )
            assert manifest_bytes is not None
            manifest = _strict_json(manifest_bytes)
            if type(manifest) is not dict or set(manifest) != {"schema_version", "version", "files"}:
                raise MaintenanceError("offline update manifest fields are invalid")
            if manifest["schema_version"] not in {APP_BUNDLE_SCHEMA, SUITE_UPDATE_SCHEMA} or type(manifest["version"]) is not str or not manifest["version"]:
                raise MaintenanceError("offline update manifest schema/version is invalid")
            if type(manifest["files"]) is not list or len(manifest["files"]) > MAX_BUNDLE_FILES:
                raise MaintenanceError("offline update manifest files are invalid")
            files: list[BundleFile] = []
            total = 0
            sentinel_bytes: bytes | None = None
            installed_manifest_bytes: bytes | None = None
            for value in manifest["files"]:
                if type(value) is not dict or set(value) != {"path", "byte_length", "sha256"}:
                    raise MaintenanceError("offline update file record is invalid")
                member = _safe_relative(value["path"])
                if not member.startswith("PAYLOAD/") or len(PurePosixPath(member).parts) < 2:
                    raise MaintenanceError("offline update payload must remain under PAYLOAD/")
                logical = _safe_relative(member[8:])
                length, digest = value["byte_length"], value["sha256"]
                if type(length) is not int or not 0 <= length <= MAX_BUNDLE_FILE_BYTES or type(digest) is not str or _SHA256.fullmatch(digest) is None:
                    raise MaintenanceError("offline update file identity is invalid")
                info = info_by_name.get(member)
                if info is None:
                    raise MaintenanceError("offline update payload is missing")
                total += length
                if total > MAX_BUNDLE_TOTAL_BYTES:
                    raise MaintenanceError("offline update payload is too large")
                capture = logical in {APP_IDENTITY_FILENAME, SUITE_MANIFEST_FILENAME}
                data, actual_digest = _read_zip_member_bounded(
                    archive,
                    info,
                    expected_length=length,
                    maximum=(MAX_BUNDLE_MANIFEST_BYTES if capture else MAX_BUNDLE_FILE_BYTES),
                    capture=capture,
                )
                if actual_digest != digest:
                    raise MaintenanceError("offline update payload identity mismatch")
                if capture:
                    assert data is not None
                    if logical == APP_IDENTITY_FILENAME:
                        sentinel_bytes = data
                    else:
                        installed_manifest_bytes = data
                files.append(BundleFile(logical, length, digest))
            logical_paths = tuple(item.path for item in files)
            _validate_relative_set(logical_paths)
            if list(logical_paths) != sorted(logical_paths):
                raise MaintenanceError("offline update manifest file records are not sorted")
            expected = {APP_BUNDLE_MANIFEST, *(f"PAYLOAD/{item.path}" for item in files)}
            if set(names) != expected:
                raise MaintenanceError("offline update contains undeclared files")
            if sentinel_bytes is None:
                raise MaintenanceError("offline update has no application identity sentinel")
            identity = _strict_json(sentinel_bytes)
            if manifest["schema_version"] == SUITE_UPDATE_SCHEMA:
                if installed_manifest_bytes is None:
                    raise MaintenanceError("whole-suite update has no installed inventory")
                _suite_manifest(installed_manifest_bytes, identity, tuple(files))
                def controls(name: str) -> bytes:
                    info = info_by_name.get("PAYLOAD/" + name)
                    if info is None:
                        raise MaintenanceError("suite control file is missing")
                    data, _ = _read_zip_member_bounded(archive, info, expected_length=info.file_size,
                                                       maximum=MAX_BUNDLE_MANIFEST_BYTES, capture=True)
                    assert data is not None
                    return data
                source = _verify_suite_controls(identity, _strict_json(installed_manifest_bytes), controls)
                # Spool each bounded artifact outside the suite; verify with the
                # installed kernel without extracting/importing candidate code.
                with tempfile.TemporaryDirectory(prefix="ldos-package-check-") as temp:
                    for package in suite_package_artifacts(identity, source):
                        member = "PAYLOAD/" + package["path"]
                        artifact = Path(temp) / (package["package_id"] + ".ldospkg")
                        info = info_by_name[member]
                        _preflight_zip_info(info, maximum=MAX_BUNDLE_FILE_BYTES)
                        total = 0
                        with archive.open(info) as reader, artifact.open("xb") as writer:
                            while chunk := reader.read(min(1024 * 1024, info.file_size + 1 - total)):
                                total += len(chunk)
                                if total > info.file_size:
                                    raise MaintenanceError("suite specification artifact exceeds its declared length")
                                writer.write(chunk)
                        expected_package = next(item for item in files if item.path == package["path"])
                        if total != expected_package.byte_length or _sha256_file(artifact) != expected_package.sha256:
                            raise MaintenanceError("suite specification artifact changed during verification")
                        _verify_suite_package(identity, source, package, artifact)
                if manifest["version"] != identity["versions"]["app"]:
                    raise MaintenanceError("whole-suite update version differs from identity")
            elif identity not in (APP_IDENTITY, LEGACY_APP_IDENTITY):
                raise MaintenanceError("offline update does not contain the exact application identity sentinel")
    except MaintenanceError:
        raise
    except Exception as exc:
        raise MaintenanceError(f"offline update is unreadable ({type(exc).__name__})") from exc
    return VerifiedApplicationBundle(str(path.resolve()), manifest["version"], _sha256_file(path), tuple(files), manifest["schema_version"], identity)


def _stable_bytes(value: object) -> bytes:
    return (json.dumps(value, ensure_ascii=False, sort_keys=True, indent=2) + "\n").encode("utf-8")


def _atomic_json(path: Path, value: object) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    if _indirect(path):
        raise MaintenanceError("maintenance control path is indirect")
    descriptor, name = tempfile.mkstemp(prefix=f".{path.name}.", suffix=".tmp", dir=path.parent)
    temporary = Path(name)
    data = _stable_bytes(value)
    try:
        with os.fdopen(descriptor, "wb") as stream:
            stream.write(data)
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temporary, path)
        if path.read_bytes() != data:
            raise MaintenanceError("maintenance state verification failed")
    finally:
        temporary.unlink(missing_ok=True)


def _paths_overlap(left: Path, right: Path) -> bool:
    left = Path(os.path.abspath(left))
    right = Path(os.path.abspath(right))
    try:
        left.relative_to(right)
        return True
    except ValueError:
        pass
    try:
        right.relative_to(left)
        return True
    except ValueError:
        return False


def _preflight_boundaries(config: AppConfig, *, require_target: bool = True, for_uninstall: bool = False) -> None:
    try:
        validate_retained_roots(config)
    except AppConfigError as exc:
        raise MaintenanceError(str(exc)) from exc
    target = config.bundle_path
    retained = (config.control_path, config.data_path, config.export_path)
    if any(_paths_overlap(target, path) for path in retained):
        raise MaintenanceError("application bundle root overlaps retained user data")
    if any(_paths_overlap(left, right) for index, left in enumerate(retained) for right in retained[index + 1 :]):
        raise MaintenanceError("retained application data roots overlap each other")
    if require_target:
        try:
            validate_application_bundle_root(target, retained_roots=retained, require_complete=not for_uninstall)
        except AppConfigError as exc:
            raise MaintenanceError(str(exc)) from exc


def _verify_owned_bundle_root(path: Path) -> None:
    try:
        validate_application_bundle_root(path)
    except AppConfigError as exc:
        raise MaintenanceError("application bundle root is not owned by this application") from exc


def _write_receipt(config: AppConfig, receipt: MaintenanceReceipt) -> Path:
    path = config.control_path / "maintenance" / f"{receipt.operation}-{receipt.operation_id}.json"
    payload = asdict(receipt)
    if path.exists() or path.is_symlink():
        if path.is_symlink():
            raise MaintenanceError("maintenance receipt conflicts with an existing operation")
        existing = _strict_json(path.read_bytes())
        if type(existing) is not dict:
            raise MaintenanceError("maintenance receipt conflicts with an existing operation")
        expected_identity = dict(payload)
        existing_identity = dict(existing)
        expected_identity.pop("completed_at", None)
        existing_identity.pop("completed_at", None)
        if existing_identity != expected_identity:
            raise MaintenanceError("maintenance receipt conflicts with an existing operation")
        return path
    _atomic_json(path, payload)
    return path


def _require_stopped(config: AppConfig) -> None:
    current = status(config)
    if current.running:
        raise MaintenanceError("MAINTENANCE_REQUIRES_STOPPED_APP")
    if current.pid is not None and "不匹配" in current.detail:
        raise MaintenanceError("MAINTENANCE_INSTANCE_IDENTITY_UNCONFIRMED")


def transaction_path(config: AppConfig) -> Path:
    return config.control_path / "maintenance" / "pending.json"


def _transaction_paths(target: Path, operation: str, operation_id: str) -> tuple[Path | None, Path]:
    if operation == "update":
        return (
            target.parent / f".{target.name}.update-{operation_id}",
            target.parent / f".{target.name}.backup-{operation_id}",
        )
    return None, target.parent / f".{target.name}.uninstall-{operation_id}"


def _transaction(
    config: AppConfig,
    *,
    operation: str,
    operation_id: str,
    phase: str,
    verified: VerifiedApplicationBundle | None,
) -> dict[str, object]:
    staging, backup = _transaction_paths(config.bundle_path, operation, operation_id)
    return {
        "schema_version": MAINTENANCE_TRANSACTION_SCHEMA,
        "operation": operation,
        "operation_id": operation_id,
        "phase": phase,
        "target_path": str(config.bundle_path),
        "staging_path": None if staging is None else str(staging),
        "backup_path": str(backup),
        "source_bundle_sha256": None if verified is None else verified.bundle_sha256,
        "version": None if verified is None else verified.version,
        "files": [] if verified is None else [asdict(item) for item in verified.files],
        "user_data_retained": True,
    }


def _validate_transaction(config: AppConfig, value: object) -> dict[str, object]:
    if type(value) is dict and value.get("schema_version") == SUITE_TRANSACTION_SCHEMA:
        return _validate_suite_transaction(config, value)
    fields = {
        "schema_version", "operation", "operation_id", "phase", "target_path",
        "staging_path", "backup_path", "source_bundle_sha256", "version", "files",
        "user_data_retained",
    }
    if type(value) is not dict or set(value) != fields or value["schema_version"] != MAINTENANCE_TRANSACTION_SCHEMA:
        raise MaintenanceError("maintenance transaction fields are invalid")
    operation = value["operation"]
    if operation not in {"update", "uninstall"}:
        raise MaintenanceError("maintenance transaction operation is invalid")
    phases = UPDATE_PHASES if operation == "update" else UNINSTALL_PHASES
    if value["phase"] not in phases or value["user_data_retained"] is not True:
        raise MaintenanceError("maintenance transaction phase is invalid")
    operation_id = value["operation_id"]
    if type(operation_id) is not str or not re.fullmatch(r"[0-9a-f]{32}", operation_id):
        raise MaintenanceError("maintenance transaction id is invalid")
    expected_staging, expected_backup = _transaction_paths(config.bundle_path, operation, operation_id)
    if value["target_path"] != str(config.bundle_path):
        raise MaintenanceError("maintenance transaction target differs from configuration")
    if value["staging_path"] != (None if expected_staging is None else str(expected_staging)) or value["backup_path"] != str(expected_backup):
        raise MaintenanceError("maintenance transaction owned paths differ")
    if operation == "update":
        if type(value["source_bundle_sha256"]) is not str or _SHA256.fullmatch(value["source_bundle_sha256"]) is None:
            raise MaintenanceError("maintenance update identity is invalid")
        if type(value["version"]) is not str or not value["version"] or type(value["files"]) is not list:
            raise MaintenanceError("maintenance update payload is invalid")
        files = tuple(BundleFile(**item) for item in value["files"])
        _validate_relative_set(tuple(item.path for item in files))
        if [item.path for item in files] != sorted(item.path for item in files):
            raise MaintenanceError("maintenance update payload is not sorted")
        for item in files:
            if type(item.byte_length) is not int or item.byte_length < 0 or _SHA256.fullmatch(item.sha256) is None:
                raise MaintenanceError("maintenance update file identity is invalid")
    else:
        if value["source_bundle_sha256"] is not None or value["version"] is not None or value["files"] != []:
            raise MaintenanceError("maintenance uninstall payload is invalid")
    return value


def _read_transaction(config: AppConfig) -> dict[str, object] | None:
    path = transaction_path(config)
    if not path.exists() and not path.is_symlink():
        return None
    if _indirect(path) or not path.is_file() or path.stat().st_size > 2 * MAX_BUNDLE_MANIFEST_BYTES:
        raise MaintenanceError("maintenance transaction path is indirect or oversized")
    return _validate_transaction(config, _strict_json(path.read_bytes()))


def _write_transaction(config: AppConfig, value: dict[str, object]) -> None:
    _atomic_json(transaction_path(config), _validate_transaction(config, value))


def _set_phase(config: AppConfig, value: dict[str, object], phase: str) -> None:
    value["phase"] = phase
    _write_transaction(config, value)


def _remove_tree(path: Path) -> None:
    if path.is_symlink():
        raise MaintenanceError("maintenance-owned path is indirect")
    if path.is_dir():
        shutil.rmtree(path)
    elif path.exists():
        raise MaintenanceError("maintenance-owned path is not a directory")


def _extract_verified_bundle(verified: VerifiedApplicationBundle, staging: Path) -> None:
    if _indirect(staging) or staging.exists():
        raise MaintenanceError("application maintenance staging path already exists or is indirect")
    if _sha256_file(Path(verified.path)) != verified.bundle_sha256:
        raise MaintenanceError("offline input changed after verification")
    staging.mkdir(parents=True)
    with ZipFile(verified.path) as archive:
        for item in verified.files:
            destination = staging.joinpath(*PurePosixPath(item.path).parts)
            destination.parent.mkdir(parents=True, exist_ok=True)
            if _is_link_or_junction(destination.parent):
                raise MaintenanceError("staged application path is indirect")
            info = archive.getinfo(f"PAYLOAD/{item.path}")
            _preflight_zip_info(info, maximum=MAX_BUNDLE_FILE_BYTES)
            if info.file_size != item.byte_length:
                raise MaintenanceError("staged application payload length differs")
            digest = hashlib.sha256(); total = 0
            with archive.open(info, "r") as reader, destination.open("xb") as stream:
                while True:
                    chunk = reader.read(min(1024 * 1024, item.byte_length + 1 - total))
                    if not chunk:
                        break
                    total += len(chunk)
                    if total > item.byte_length:
                        raise MaintenanceError("staged application payload exceeds its identity")
                    digest.update(chunk); stream.write(chunk)
                stream.flush(); os.fsync(stream.fileno())
            if total != item.byte_length or digest.hexdigest() != item.sha256:
                raise MaintenanceError("staged application payload identity mismatch")
    _verify_tree(staging, verified.files)
    if _sha256_file(Path(verified.path)) != verified.bundle_sha256:
        raise MaintenanceError("offline input changed during extraction")


def _verify_tree(root: Path, files: tuple[BundleFile, ...]) -> None:
    if _is_link_or_junction(root) or not root.is_dir():
        raise MaintenanceError("application bundle tree is missing or indirect")
    expected = {item.path: item for item in files}
    actual: set[str] = set()
    for candidate in root.rglob("*"):
        if _is_link_or_junction(candidate):
            raise MaintenanceError("application bundle tree contains an indirect path")
        if candidate.is_dir():
            continue
        if not candidate.is_file():
            raise MaintenanceError("application bundle tree contains a non-regular entry")
        relative = candidate.relative_to(root).as_posix()
        actual.add(relative)
        item = expected.get(relative)
        if item is None or candidate.stat().st_size != item.byte_length or _sha256_file(candidate) != item.sha256:
            raise MaintenanceError("application bundle tree identity differs")
    if actual != set(expected):
        raise MaintenanceError("application bundle tree file set differs")


def _files_from_transaction(value: dict[str, object]) -> tuple[BundleFile, ...]:
    return tuple(BundleFile(**item) for item in value["files"])


def _finish_update(config: AppConfig, value: dict[str, object]) -> MaintenanceReceipt:
    target = Path(value["target_path"])
    staging = Path(value["staging_path"])
    backup = Path(value["backup_path"])
    files = _files_from_transaction(value)
    phase = value["phase"]
    if phase == "PREPARED":
        if target.exists() and not backup.exists():
            _verify_owned_bundle_root(target)
            os.replace(target, backup)
            _set_phase(config, value, "OLD_MOVED")
            phase = "OLD_MOVED"
        elif not target.exists() and backup.exists():
            _set_phase(config, value, "OLD_MOVED")
            phase = "OLD_MOVED"
        else:
            raise MaintenanceError("prepared update does not match one complete old bundle")
    if phase == "OLD_MOVED":
        if target.exists():
            _verify_tree(target, files)
            _set_phase(config, value, "NEW_ACTIVE")
        elif staging.exists() and backup.exists():
            os.replace(staging, target)
            _set_phase(config, value, "NEW_ACTIVE")
        elif backup.exists():
            os.replace(backup, target)
            transaction_path(config).unlink(missing_ok=True)
            raise MaintenanceError("offline update staging was missing; the old application bundle was restored")
        else:
            raise MaintenanceError("offline update cannot resolve the recorded old/new pair")
        phase = value["phase"]
    if phase in {"NEW_ACTIVE", "CLEANUP_PENDING"}:
        try:
            _verify_tree(target, files)
        except MaintenanceError as error:
            if backup.exists() and not _is_link_or_junction(backup):
                if target.exists() and not _is_link_or_junction(target):
                    shutil.rmtree(target)
                os.replace(backup, target)
                if staging.exists() and not _is_link_or_junction(staging):
                    shutil.rmtree(staging)
                transaction_path(config).unlink(missing_ok=True)
                raise MaintenanceError("offline update failed post-swap verification and restored the old bundle") from error
            raise
        receipt = MaintenanceReceipt(
            "update", value["operation_id"], "UPDATED", _utc_now(), str(target), True, value["source_bundle_sha256"]
        )
        _write_receipt(config, receipt)
        _set_phase(config, value, "CLEANUP_PENDING")
        try:
            if backup.exists():
                _remove_tree(backup)
            if staging.exists():
                _remove_tree(staging)
        except (OSError, MaintenanceError):
            return MaintenanceReceipt(
                "update", value["operation_id"], "UPDATED_CLEANUP_PENDING", receipt.completed_at,
                str(target), True, value["source_bundle_sha256"],
            )
        transaction_path(config).unlink(missing_ok=True)
        return receipt
    raise MaintenanceError("offline update phase is invalid")


def _finish_uninstall(config: AppConfig, value: dict[str, object]) -> MaintenanceReceipt:
    target = Path(value["target_path"])
    removed = Path(value["backup_path"])
    phase = value["phase"]
    if phase == "PREPARED":
        if target.exists() and not removed.exists():
            _verify_owned_bundle_root(target)
            os.replace(target, removed)
            _set_phase(config, value, "REMOVED")
            phase = "REMOVED"
        elif not target.exists() and removed.exists():
            _set_phase(config, value, "REMOVED")
            phase = "REMOVED"
        elif not target.exists() and not removed.exists():
            _set_phase(config, value, "CLEANUP_PENDING")
            phase = "CLEANUP_PENDING"
        else:
            raise MaintenanceError("prepared uninstall does not match one complete bundle")
    if phase in {"REMOVED", "CLEANUP_PENDING"}:
        try:
            if removed.exists():
                _remove_tree(removed)
        except (OSError, MaintenanceError):
            _set_phase(config, value, "CLEANUP_PENDING")
            return MaintenanceReceipt(
                "uninstall", value["operation_id"], "UNINSTALL_CLEANUP_PENDING", _utc_now(),
                str(target), True, None,
            )
        receipt = MaintenanceReceipt(
            "uninstall", value["operation_id"], "UNINSTALLED_APPLICATION_FILES", _utc_now(),
            str(target), True, None,
        )
        _write_receipt(config, receipt)
        transaction_path(config).unlink(missing_ok=True)
        return receipt
    raise MaintenanceError("application uninstall phase is invalid")


def _resume_pending_maintenance_locked(config: AppConfig) -> MaintenanceReceipt | None:
    value = _read_transaction(config)
    if value is None:
        return None
    _require_stopped(config)
    _preflight_boundaries(config, require_target=False)
    if value["schema_version"] == SUITE_TRANSACTION_SCHEMA:
        _require_external_runtime(config)
        return _finish_suite_transaction(config, value)
    return _finish_update(config, value) if value["operation"] == "update" else _finish_uninstall(config, value)


def resume_pending_maintenance(config: AppConfig) -> MaintenanceReceipt | None:
    _preflight_boundaries(config, require_target=False)
    try:
        with application_lifecycle_lock(config.control_path):
            return _resume_pending_maintenance_locked(config)
    except ApplicationLifecycleBusy as exc:
        raise MaintenanceError(str(exc)) from exc


def apply_offline_update(config: AppConfig, bundle_path: Path) -> MaintenanceReceipt:
    _preflight_boundaries(config, require_target=False)
    try:
        with application_lifecycle_lock(config.control_path):
            _require_stopped(config)
            _preflight_boundaries(config)
            if handoff_path(config).exists():
                raise MaintenanceError("maintenance is reserved for the pinned external worker")
            pending = _resume_pending_maintenance_locked(config)
            if pending is not None and pending.result.endswith("CLEANUP_PENDING"):
                raise MaintenanceError("a prior maintenance cleanup remains pending")
            if bundle_identity(config.bundle_path).get("schema_version") == SUITE_IDENTITY_SCHEMA:
                return _apply_suite_locked(config, bundle_path)
            verified = verify_offline_bundle(bundle_path)
            if verified.schema_version != APP_BUNDLE_SCHEMA:
                raise MaintenanceError("a source leaf cannot receive a portable suite update")
            target = config.bundle_path
            _verify_owned_bundle_root(target)
            operation_id = uuid.uuid4().hex
            value = _transaction(config, operation="update", operation_id=operation_id, phase="PREPARED", verified=verified)
            staging = Path(value["staging_path"]); backup = Path(value["backup_path"])
            if backup.exists() or backup.is_symlink():
                raise MaintenanceError("application maintenance backup path already exists")
            try:
                _extract_verified_bundle(verified, staging)
                _write_transaction(config, value)
                return _finish_update(config, value)
            except Exception:
                if transaction_path(config).exists():
                    try:
                        _resume_pending_maintenance_locked(config)
                    except Exception:
                        pass
                elif staging.exists() and not _is_link_or_junction(staging):
                    shutil.rmtree(staging, ignore_errors=True)
                raise
    except ApplicationLifecycleBusy as exc:
        raise MaintenanceError(str(exc)) from exc


def uninstall_application(config: AppConfig, *, confirmation: str) -> MaintenanceReceipt:
    if confirmation != UNINSTALL_CONFIRMATION:
        raise MaintenanceError("application uninstall confirmation is required")
    _preflight_boundaries(config, require_target=False)
    try:
        with application_lifecycle_lock(config.control_path):
            _require_stopped(config)
            _preflight_boundaries(config, for_uninstall=True)
            if handoff_path(config).exists():
                raise MaintenanceError("maintenance is reserved for the pinned external worker")
            pending = _resume_pending_maintenance_locked(config)
            if pending is not None and pending.result.endswith("CLEANUP_PENDING"):
                raise MaintenanceError("a prior maintenance cleanup remains pending")
            if bundle_identity(config.bundle_path).get("schema_version") == SUITE_IDENTITY_SCHEMA:
                return _uninstall_suite_locked(config)
            target = config.bundle_path
            if target.exists():
                _verify_owned_bundle_root(target)
            operation_id = uuid.uuid4().hex
            value = _transaction(config, operation="uninstall", operation_id=operation_id, phase="PREPARED", verified=None)
            _write_transaction(config, value)
            return _finish_uninstall(config, value)
    except ApplicationLifecycleBusy as exc:
        raise MaintenanceError(str(exc)) from exc


# A versioned extension of the existing maintenance ledger, not a second runner.
# Legacy leaf transactions remain supported for source-development regression.
SUITE_UPDATE_SCHEMA = "ldos-offline-app-suite:v1"
SUITE_TRANSACTION_SCHEMA = "ldos-suite-maintenance-transaction:v1"
BOOTSTRAP_SCHEMA = "ldos-external-maintenance-bootstrap:v1"
TICKET_SCHEMA = "ldos-external-maintenance-request:v1"
BOOTSTRAP_FILES = frozenset({
    "__init__.py", "__main__.py", "config.py", "launcher.py", "maintenance.py",
    "lifecycle.py", "instance.py",
})
# Only the unchanged, standard-library dependency closure of verify_ldospkg.
# Parent __init__ modules are copied too; no candidate specification code is run.
BOOTSTRAP_KERNEL_FILES = frozenset({
    "__init__.py", "phase_b/__init__.py", "phase_b/packages.py",
    "phase_b/canonical_json.py", "phase_b/errors.py", "phase_b/manifest.py",
    "phase_b/workspaces.py",
})


def _indirect(path: Path) -> bool:
    for item in (path, *path.parents):
        if _is_link_or_junction(item):
            return True
        try:
            if getattr(item.lstat(), "st_file_attributes", 0) & 0x400:
                return True
        except FileNotFoundError:
            continue
    return False


def _file_records(value: object, *, maximum: int = MAX_BUNDLE_FILES) -> tuple[BundleFile, ...]:
    if type(value) is not list or not 0 < len(value) <= maximum:
        raise MaintenanceError("suite file inventory count is invalid")
    files: list[BundleFile] = []; total = 0
    for record in value:
        if type(record) is not dict or set(record) != {"path", "byte_length", "sha256"}:
            raise MaintenanceError("suite file inventory record fields are invalid")
        path = _safe_relative(record["path"])
        length, digest = record["byte_length"], record["sha256"]
        if (type(length) is not int or not 0 <= length <= MAX_BUNDLE_FILE_BYTES
                or type(digest) is not str or not _SHA256.fullmatch(digest)):
            raise MaintenanceError("suite file inventory identity is invalid")
        total += length
        if total > MAX_BUNDLE_TOTAL_BYTES:
            raise MaintenanceError("suite file inventory exceeds the total limit")
        files.append(BundleFile(path, length, digest))
    paths = tuple(item.path for item in files)
    _validate_relative_set(paths)
    if list(paths) != sorted(paths):
        raise MaintenanceError("suite file inventory is not sorted")
    return tuple(files)


def _suite_manifest(data: bytes, identity: object,
                    outer_files: tuple[BundleFile, ...] | None = None) -> tuple[BundleFile, ...]:
    if len(data) > MAX_BUNDLE_MANIFEST_BYTES:
        raise MaintenanceError("suite manifest exceeds the control limit")
    try:
        validate_suite_identity(identity)
    except AppConfigError as exc:
        raise MaintenanceError(str(exc)) from exc
    manifest = _strict_json(data)
    fields = {"schema_version", "identity", "source_commit", "source_tree", "runtime_lock_sha256", "files"}
    if type(manifest) is not dict or set(manifest) != fields:
        raise MaintenanceError("suite manifest fields are invalid")
    if manifest["schema_version"] != SUITE_MANIFEST_SCHEMA or manifest["identity"] != identity:
        raise MaintenanceError("suite manifest and sentinel identities differ")
    if any(type(manifest[k]) is not str or not re.fullmatch(r"[0-9a-f]{40}", manifest[k])
           for k in ("source_commit", "source_tree")):
        raise MaintenanceError("suite source identity is invalid")
    if type(manifest["runtime_lock_sha256"]) is not str or not _SHA256.fullmatch(manifest["runtime_lock_sha256"]):
        raise MaintenanceError("suite lock identity is invalid")
    files = _file_records(manifest["files"], maximum=MAX_BUNDLE_FILES - 1)
    by_path = {item.path: item for item in files}
    required = {APP_IDENTITY_FILENAME, *suite_required_paths(identity)}
    if not required <= set(by_path) or SUITE_MANIFEST_FILENAME in by_path:
        raise MaintenanceError("suite inventory is incomplete or self-referential")
    if by_path["release-runtime-lock.json"].sha256 != manifest["runtime_lock_sha256"]:
        raise MaintenanceError("suite inventory lock hash differs")
    if outer_files is not None:
        expected = tuple(item for item in outer_files if item.path != SUITE_MANIFEST_FILENAME)
        manifest_record = next((item for item in outer_files if item.path == SUITE_MANIFEST_FILENAME), None)
        if (expected != files or manifest_record is None or manifest_record.byte_length != len(data)
                or manifest_record.sha256 != hashlib.sha256(data).hexdigest()):
            raise MaintenanceError("offline and installed inventories differ")
    return files



def _distribution_name(value: str) -> str:
    return re.sub(r"[-_.]+", "-", value).lower()


def _installed_distribution(name: str, version: str, metadata_path: str, files: dict, read) -> tuple[set[str], object]:
    """Check existing installed RECORD against the already hashed suite inventory."""
    metadata_path = _safe_relative(metadata_path)
    dist = PurePosixPath(metadata_path).parent
    if (str(dist.parent) != SUITE_SITE or not dist.name.endswith(".dist-info")
            or PurePosixPath(metadata_path).name != "METADATA"):
        raise MaintenanceError("suite distribution metadata path is invalid")
    dist_name, separator, dist_version = dist.name[:-10].rpartition("-")
    if not separator or _distribution_name(dist_name) != name or dist_version != version:
        raise MaintenanceError("suite distribution directory identity differs")
    metadata = BytesParser(policy=policy.default).parsebytes(read(metadata_path))
    if (any(len(metadata.get_all(key, [])) != 1 for key in ("Name", "Version", "Requires-Python"))
            or _distribution_name(str(metadata["Name"])) != name or str(metadata["Version"]) != version):
        raise MaintenanceError("suite distribution METADATA identity differs")
    record_path = str(dist / "RECORD")
    members: set[str] = set()
    rows = csv.reader(io.StringIO(read(record_path).decode("utf-8"), newline=""), strict=True)
    for row in rows:
        if len(row) != 3 or not row[0] or "\\" in row[0] or row[0].startswith("/"):
            raise MaintenanceError("suite installed RECORD row is invalid")
        # Builder RECORD supports .data spreading to runtime/{Scripts,Include,...}.
        # Normalize for lookup only; no path from RECORD is opened or extracted.
        path = _safe_relative(posixpath.normpath(SUITE_SITE + "/" + row[0]))
        if (not path.startswith("runtime/") or posixpath.relpath(path, SUITE_SITE) != row[0]
                or path in members or path not in files):
            raise MaintenanceError("suite installed RECORD member is missing or invalid")
        members.add(path)
        if path == record_path:
            if row[1:] != ["", ""]:
                raise MaintenanceError("suite installed RECORD must not hash itself")
        else:
            item = files[path]
            expected = "sha256=" + base64.urlsafe_b64encode(bytes.fromhex(item.sha256)).rstrip(b"=").decode("ascii")
            if row[1] != expected or row[2] != str(item.byte_length):
                raise MaintenanceError("suite installed RECORD member identity differs")
    if (not {metadata_path, record_path} <= members
            or not {path for path in files if path.startswith(str(dist) + "/")} <= members
            or not any(not path.startswith(str(dist) + "/") for path in members)):
        raise MaintenanceError("suite installed distribution is incomplete")
    return members, metadata


def _verify_suite_inventory(identity: dict, source: dict, lock: dict, manifest: dict, read) -> None:
    """Cross-check SOURCE, existing distribution receipts and RECORD; no resolver."""
    files = {item.path: item for item in _file_records(manifest["files"])}
    rows = source.get("files")
    if type(rows) is not list or not rows:
        raise MaintenanceError("suite SOURCE member inventory is missing")
    source_files = _file_records([{"path": row["path"], "byte_length": row["bytes"], "sha256": row["sha256"]} for row in rows])
    application_requirements: set[str] = set()
    for prefix, package, project, version_key in (
        ("apps/local_doc_output_app/src/local_doc_output_app/", "local_doc_output_app", "local-doc-output-app", "app"),
        ("packages/local_doc_output/src/local_doc_output/", "local_doc_output", "local-doc-output", "kernel"),
    ):
        projected = {}
        for item in source_files:
            if item.path.startswith(prefix):
                name = _safe_relative(f"{SUITE_SITE}/{package}/" + item.path[len(prefix):])
                projected[name] = BundleFile(name, item.byte_length, item.sha256)
        actual = {path: item for path, item in files.items() if path.startswith(f"{SUITE_SITE}/{package}/")}
        if not projected or actual != projected:
            raise MaintenanceError("suite SOURCE projection is incomplete or changed")
        version = identity["versions"][version_key]
        dist = f"{SUITE_SITE}/{package}-{version}.dist-info"
        members, metadata = _installed_distribution(project, version, dist + "/METADATA", files, read)
        if members != set(projected) | {dist + "/METADATA", dist + "/INSTALLER", dist + "/RECORD"}:
            raise MaintenanceError("suite local distribution RECORD differs from SOURCE projection")
        application_requirements.update(str(raw) for raw in metadata.get_all("Requires-Dist", []))

    wheels = lock.get("wheels")
    direct = {"streamlit", "openpyxl", "pillow", "pypdf", "python-docx", "olefile"}
    # Preserve validation of older suites while binding the PDF engine to the
    # candidate's actual application METADATA, not the running verifier version.
    has_pdf_editor = any(re.match(r"(?i)^pymupdf(?:\s|[<>=!~;\[]|$)", raw) for raw in application_requirements)
    if has_pdf_editor:
        direct.add("pymupdf")
    expected_count = 51 if has_pdf_editor else 50
    if type(wheels) is not list or len(wheels) != expected_count or set(lock.get("direct_dependencies", [])) != direct:
        raise MaintenanceError("suite locked dependency inventory is incomplete")
    locked = {_distribution_name(row["name"]): row for row in wheels}
    if len(locked) != len(wheels) or not direct <= set(locked):
        raise MaintenanceError("suite locked distribution names are missing or repeated")
    licenses = _strict_json(read("LICENSES.json"))
    if type(licenses) is not dict or licenses.get("schema_version") != "ldos-license-inventory:v1" or type(licenses.get("distributions")) is not list:
        raise MaintenanceError("suite distribution source receipts are missing")
    receipts = {_distribution_name(row["name"]): row for row in licenses["distributions"]}
    if set(receipts) != set(locked) or len(receipts) != len(licenses["distributions"]):
        raise MaintenanceError("suite distribution receipts differ from the locked set")
    requirements = {}
    for name, wheel in locked.items():
        receipt = receipts[name]
        if (receipt["version"] != wheel["version"] or receipt["wheel_sha256"] != wheel["sha256"]
                or receipt["wheel_bytes"] != wheel["bytes"] or receipt["source_url"] != wheel["url"]):
            raise MaintenanceError("suite distribution receipt differs from lock")
        metadata_path = _safe_relative(receipt["metadata_path"])
        if metadata_path not in files or files[metadata_path].sha256 != receipt["metadata_sha256"]:
            raise MaintenanceError("suite locked distribution METADATA is missing or changed")
        members, metadata = _installed_distribution(name, wheel["version"], metadata_path, files, read)
        if type(receipt["license_files"]) is not list or not set(receipt["license_files"]) <= members:
            raise MaintenanceError("suite distribution license member is missing")
        if "license_supplement" in wheel:
            supplement = wheel["license_supplement"]
            if type(supplement) is not dict or set(supplement) != {"filename", "url", "bytes", "sha256"}:
                raise MaintenanceError("suite license supplement lock is invalid")
            filename = _safe_relative(supplement["filename"])
            if "/" in filename:
                raise MaintenanceError("suite license supplement filename is invalid")
            path = str(PurePosixPath(metadata_path).parent / "licenses" / filename)
            if (receipt.get("license_supplement") != {**supplement, "installed_path": path}
                    or path not in receipt["license_files"] or path not in members
                    or files[path].byte_length != supplement["bytes"] or files[path].sha256 != supplement["sha256"]):
                raise MaintenanceError("suite license supplement identity differs from lock/RECORD")
        elif "license_supplement" in receipt:
            raise MaintenanceError("suite license supplement receipt has no locked source")
        requirements[name] = {str(raw) for raw in metadata.get_all("Requires-Dist", [])}
    closure = _strict_json(read("DEPENDENCY_CLOSURE.json"))
    if (type(closure) is not dict or closure.get("status") != "TARGET_METADATA_CLOSURE_VERIFIED_NOT_RUNTIME_ACCEPTANCE"
            or closure.get("target_environment") != lock.get("target_environment")
            or closure.get("distribution_count") != len(locked)
            or type(closure.get("selected_extras")) is not dict or set(closure["selected_extras"]) != set(locked)
            or type(closure.get("edges")) is not list):
        raise MaintenanceError("suite dependency closure differs from its locked distributions")
    roots = set()
    for edge in closure["edges"]:
        if type(edge) is not list or len(edge) != 3 or any(type(part) is not str for part in edge):
            raise MaintenanceError("suite dependency closure edge is invalid")
        owner, target, raw = edge
        declared = application_requirements if owner == "application" else requirements.get(owner, set())
        if target not in locked or raw not in declared:
            raise MaintenanceError("suite dependency closure edge differs from installed METADATA")
        if owner == "application":
            roots.add(target)
    if roots != direct:
        raise MaintenanceError("suite dependency closure lacks the application roots")


def _verify_suite_controls(identity: dict, manifest: dict, read) -> dict:
    if read("runtime/python313._pth") != b"python313.zip\n.\nLib/site-packages\nimport site\n":
        raise MaintenanceError("suite embedded import path is not the isolated relative layout")
    versions = identity["versions"]
    for package, version_key in (("local_doc_output_app", "app"), ("local_doc_output", "kernel")):
        try:
            tree = ast.parse(read(f"{SUITE_SITE}/{package}/__init__.py"))
            found = [ast.literal_eval(node.value) for node in tree.body if isinstance(node, ast.Assign)
                     and any(isinstance(target, ast.Name) and target.id == "__version__" for target in node.targets)]
        except (SyntaxError, ValueError, TypeError) as exc:
            raise MaintenanceError("suite module version cannot be read statically") from exc
        if found != [versions[version_key]]:
            raise MaintenanceError("suite module and sentinel versions differ")
    source = _strict_json(read("SOURCE.json")); lock = _strict_json(read("release-runtime-lock.json"))
    if (type(source) is not dict or source.get("schema_version") != "ldos-suite-source:v1"
            or source.get("versions") != versions or source.get("commit") != manifest["source_commit"]
            or source.get("tree") != manifest["source_tree"]
            or source.get("runtime_lock_sha256") != manifest["runtime_lock_sha256"]):
        raise MaintenanceError("suite source/version identity differs")
    runtime = lock.get("runtime") if type(lock) is dict else None
    if (type(lock) is not dict or lock.get("schema_version") != "ldos-release-runtime-lock:v1"
            or type(runtime) is not dict or runtime.get("version") != versions["python"]
            or runtime.get("implementation") != "CPython" or runtime.get("abi") != "cp313"
            or runtime.get("platform") != "win_amd64" or runtime.get("gil") != "enabled"):
        raise MaintenanceError("suite runtime lock is incompatible with its identity")
    try:
        packages = suite_package_artifacts(identity, source)
        files = {row.path: row for row in _file_records(manifest["files"])}
        if {name for name in files if name.startswith("spec_packages/")} != {row["path"] for row in packages}:
            raise MaintenanceError("suite specification artifacts are missing or unregistered")
        for package in packages:
            if "package_identity" in package and files[package["path"]].sha256 != package["package_identity"]:
                raise MaintenanceError("suite specification artifact differs from SOURCE identity")
        _verify_suite_inventory(identity, source, lock, manifest, read)
    except MaintenanceError:
        raise
    except AppConfigError as exc:
        raise MaintenanceError(str(exc)) from exc
    except (KeyError, TypeError, ValueError, AttributeError, csv.Error, UnicodeError) as exc:
        raise MaintenanceError("suite source/distribution control inventory is invalid") from exc
    return source


def _verify_invoice_artifact(identity: dict, path: Path) -> None:
    """Use the installed kernel's unchanged verifier, never the candidate package."""
    from local_doc_output.phase_b.errors import PackageArtifactError
    from local_doc_output.phase_b.packages import verify_ldospkg

    try:
        verified = verify_ldospkg(path)
    except PackageArtifactError as exc:
        raise MaintenanceError(f"suite Invoice artifact is not installable ({exc.code})") from exc
    declaration = verified.manifest
    if (declaration.package_id != "invoice-pl"
            or declaration.package_version != identity["versions"]["invoice-pl"]
            or declaration.as_dict()["required_kernel_contract"] != identity["compatibility"]["kernel_contract"]):
        raise MaintenanceError("suite Invoice artifact version/contract differs")


def _verify_suite_package(identity: dict, source: dict, package: dict, path: Path) -> None:
    if "package_identity" not in package:
        # Existing single-package suites predate the SOURCE package registry.
        _verify_invoice_artifact(identity, path)
        return
    from local_doc_output.phase_b.errors import PackageArtifactError
    from local_doc_output.phase_b.packages import verify_ldospkg
    try:
        verified = verify_ldospkg(path)
    except PackageArtifactError as exc:
        raise MaintenanceError(f"suite specification artifact is not installable ({exc.code})") from exc
    if (verified.package_identity != package["package_identity"]
            or verified.manifest_identity != package["manifest_identity"]
            or verified.manifest.package_id != package["package_id"]
            or verified.manifest.package_version != package["package_version"]
            or verified.manifest.as_dict()["required_kernel_contract"] != identity["compatibility"]["kernel_contract"]):
        raise MaintenanceError("suite specification package/manifest identity differs")
    prefix = package["source_prefix"]
    projected = {row["path"][len(prefix):]: (row["bytes"], row["sha256"])
                 for row in source["files"] if row["path"].startswith(prefix)}
    actual = {row.path: (row.size_bytes, row.sha256) for row in verified.files}
    if not projected or actual != projected:
        raise MaintenanceError("suite specification contents differ from exact SOURCE projection")


def _set_windows_hidden(path: Path) -> None:
    """Change only the Windows display attribute; never alter file bytes."""
    import ctypes
    from ctypes import wintypes
    api = ctypes.WinDLL("kernel32", use_last_error=True)
    api.GetFileAttributesW.argtypes = [wintypes.LPCWSTR]
    api.GetFileAttributesW.restype = wintypes.DWORD
    api.SetFileAttributesW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD]
    api.SetFileAttributesW.restype = wintypes.BOOL
    attributes = api.GetFileAttributesW(str(path))
    if attributes == 0xFFFFFFFF:
        raise ctypes.WinError(ctypes.get_last_error())
    if attributes & 0x400:
        raise OSError("legacy entry is a reparse point")
    if attributes & 0x2:
        return
    # NORMAL applies only in the absence of other attributes.
    if not api.SetFileAttributesW(str(path), (attributes & ~0x80) | 0x2):
        raise ctypes.WinError(ctypes.get_last_error())


def _hide_legacy_start_aliases(root: Path, identity: dict,
                             files: tuple[BundleFile, ...]) -> tuple[str, ...]:
    """Called only after complete suite verification, under its lifecycle lock.

    The unchanged v1 inventory already owns these optional compatibility files.
    Failure to change a display attribute does not make startup unavailable.
    """
    from .config import SUITE_LEGACY_START_ALIASES
    if os.name != "nt" or tuple(map(int, identity["versions"]["app"].split("."))) < (0, 5, 0):
        return ()
    records = {item.path: item for item in files}
    present = set(SUITE_LEGACY_START_ALIASES) & records.keys()
    if not present:
        return ()
    if present != set(SUITE_LEGACY_START_ALIASES):
        raise MaintenanceError("legacy entry aliases must be present as one pair")
    start = records["启动文档本地输出.cmd"]
    for name in SUITE_LEGACY_START_ALIASES:
        record = records[name]
        path = root / name
        if (record.byte_length != start.byte_length or record.sha256 != start.sha256
                or _indirect(path) or not path.is_file()
                or path.stat().st_size != record.byte_length or _sha256_file(path) != record.sha256):
            raise MaintenanceError("legacy entry differs from the verified unified start")
    failed = []
    for name in SUITE_LEGACY_START_ALIASES:
        try:
            _set_windows_hidden(root / name)
        except OSError:
            failed.append(name)
    return tuple(failed)


def read_installed_suite_inventory(root: Path, *, for_uninstall: bool = False) -> tuple[dict, tuple[BundleFile, ...]]:
    """Bounded installation metadata for daily startup, not a full byte audit."""
    try:
        validate_application_bundle_root(root, require_complete=not for_uninstall)
        identity = validate_suite_identity(bundle_identity(root))
    except AppConfigError as exc:
        raise MaintenanceError(str(exc)) from exc
    path = root / SUITE_MANIFEST_FILENAME
    if _indirect(path) or not path.is_file() or path.stat().st_size > MAX_BUNDLE_MANIFEST_BYTES:
        raise MaintenanceError("installed suite manifest is missing, indirect, or oversized")
    data = path.read_bytes()
    files = _suite_manifest(data, identity)
    complete = tuple(sorted((*files, BundleFile(SUITE_MANIFEST_FILENAME, len(data), hashlib.sha256(data).hexdigest())),
                            key=lambda item: item.path))
    return identity, complete


def verify_installed_suite(root: Path) -> tuple[dict, tuple[BundleFile, ...]]:
    identity, complete = read_installed_suite_inventory(root)
    _known_tree(root, complete, complete_required=True)
    data = (root / SUITE_MANIFEST_FILENAME).read_bytes()
    def controls(name: str) -> bytes:
        path = root.joinpath(*PurePosixPath(name).parts)
        if _indirect(path) or not path.is_file() or path.stat().st_size > MAX_BUNDLE_MANIFEST_BYTES:
            raise MaintenanceError("suite control file is missing, oversized, or indirect")
        return path.read_bytes()
    source = _verify_suite_controls(identity, _strict_json(data), controls)
    try:
        for package in suite_package_artifacts(identity, source):
            _verify_suite_package(identity, source, package, root / package["path"])
    except MaintenanceError:
        raise
    except Exception as exc:
        raise MaintenanceError(f"suite specification archive is unreadable ({type(exc).__name__})") from exc
    return identity, complete


def _safe_uninstall_tree(root: Path) -> None:
    """User content may differ; indirect/special paths may never enter deletion."""
    if _indirect(root) or not root.is_dir():
        raise MaintenanceError(f"卸载目录不存在，或路径包含快捷方式/链接，未继续卸载：{root}")
    def failed(error):
        raise error
    for directory, dirs, names in os.walk(root, followlinks=False, onerror=failed):
        for name in (*dirs, *names):
            child = Path(directory) / name
            info = child.lstat()
            if (stat.S_ISLNK(info.st_mode) or getattr(info, "st_file_attributes", 0) & 0x400
                    or not (stat.S_ISREG(info.st_mode) or stat.S_ISDIR(info.st_mode))):
                raise MaintenanceError(f"卸载时发现快捷方式/链接或特殊文件，为保证安全未继续删除：{child}")


def verify_uninstall_suite(root: Path) -> tuple[dict, tuple[BundleFile, ...]]:
    identity, files = read_installed_suite_inventory(root, for_uninstall=True)
    expected = {item.path: item for item in files}
    # Installation ownership/control records remain strict; mutable guides and
    # absent ordinary payloads do not prevent a data-preserving uninstall.
    for name in (APP_IDENTITY_FILENAME, "SOURCE.json", "release-runtime-lock.json"):
        item = expected.get(name); path = root / name
        if (item is None or _indirect(path) or not path.is_file()
                or path.stat().st_size != item.byte_length or _sha256_file(path) != item.sha256):
            raise MaintenanceError(f"应用安装核对文件缺失或已被修改：{path}；为避免误删其他文件，卸载已停止，请使用原完整安装包核对。")
    source = _strict_json((root / "SOURCE.json").read_bytes())
    manifest = _strict_json((root / SUITE_MANIFEST_FILENAME).read_bytes())
    if (source.get("versions") != identity["versions"] or source.get("commit") != manifest["source_commit"]
            or source.get("tree") != manifest["source_tree"]):
        raise MaintenanceError("待卸载目录的应用版本记录与文件清单不一致，为避免误删其他文件，卸载已停止。")
    _safe_uninstall_tree(root)
    return identity, files


def _remove_unmodified_files(root: Path, files: tuple[BundleFile, ...]) -> str | None:
    if not root.exists() and not root.is_symlink():
        return None
    _safe_uninstall_tree(root)
    for item in files:
        path = root.joinpath(*PurePosixPath(item.path).parts)
        if _indirect(path):
            raise MaintenanceError(f"卸载过程中发现该路径变成了链接，已停止删除以防误删：{path}")
        if not path.is_file():
            continue
        if path.stat().st_size != item.byte_length or _sha256_file(path) != item.sha256:
            continue  # Preserve any user-modified file, regardless of its extension.
        if _indirect(path):
            raise MaintenanceError(f"卸载过程中发现该路径变成了链接，已停止删除以防误删：{path}")
        path.unlink()
    # Only remove original package ancestors; retain user-created empty folders.
    directories = {parent for item in files for parent in PurePosixPath(item.path).parents if str(parent) != "."}
    for relative in sorted(directories, key=lambda path: len(path.parts), reverse=True):
        path = root.joinpath(*relative.parts)
        if _indirect(path):
            raise MaintenanceError(f"卸载过程中发现该目录变成了链接，已停止删除以防误删：{path}")
        if path.is_dir() and not any(path.iterdir()):
            path.rmdir()
    if not any(root.iterdir()):
        root.rmdir()
        return None
    return str(root)


def _known_tree(root: Path, files: tuple[BundleFile, ...], *, complete_required: bool) -> list[Path]:
    """Check an exact inventory or a deletion journal's remaining subset.

    Unknown empty directories are unknown content too. Never traverse reparse
    points and never follow a foreign tree during cleanup or interrupted cleanup.
    """
    if _indirect(root) or not root.is_dir():
        raise MaintenanceError("suite tree is missing or indirect")
    expected = {item.path: item for item in files}
    allowed_dirs = {str(parent) for item in files for parent in PurePosixPath(item.path).parents if str(parent) != "."}
    seen: set[str] = set(); current: list[Path] = []
    # The root's ancestry is checked once. os.walk then visits only directory
    # entries checked below; do not rescan every ancestor for each of thousands of files.
    for directory, dirs, names in os.walk(root, followlinks=False):
        base = Path(directory)
        for name in dirs:
            child = base / name
            info = child.lstat()
            if (stat.S_ISLNK(info.st_mode) or getattr(info, "st_file_attributes", 0) & 0x400
                    or child.relative_to(root).as_posix() not in allowed_dirs):
                raise MaintenanceError("suite tree contains an unknown or indirect directory")
        for name in names:
            child = base / name
            relative = child.relative_to(root).as_posix()
            item = expected.get(relative)
            info = child.lstat()
            if (item is None or stat.S_ISLNK(info.st_mode) or getattr(info, "st_file_attributes", 0) & 0x400
                    or not stat.S_ISREG(info.st_mode) or info.st_size != item.byte_length
                    or _sha256_file(child) != item.sha256):
                raise MaintenanceError("suite tree contains unknown or changed bytes")
            seen.add(relative); current.append(child)
    if complete_required and seen != set(expected):
        raise MaintenanceError("suite tree is incomplete")
    return current


def _remove_known_tree(root: Path, files: tuple[BundleFile, ...]) -> None:
    if not root.exists() and not root.is_symlink():
        return
    current = _known_tree(root, files, complete_required=False)
    expected = {item.path: item for item in files}
    for path in current:
        item = expected[path.relative_to(root).as_posix()]
        if _indirect(path) or path.stat().st_size != item.byte_length or _sha256_file(path) != item.sha256:
            raise MaintenanceError("suite cleanup encountered changed bytes")
        path.unlink()
    # rmdir is deliberately used instead of recursive deletion of unchecked data.
    for directory, dirs, names in os.walk(root, topdown=False, followlinks=False):
        path = Path(directory)
        if _indirect(path) or names:
            raise MaintenanceError("suite cleanup encountered new content")
        path.rmdir()


def _require_external_runtime(config: AppConfig) -> None:
    target = config.bundle_path
    if any(_paths_overlap(target, Path(os.path.abspath(path))) for path in (sys.executable, __file__)):
        raise MaintenanceError("EXTERNAL_MAINTENANCE_REQUIRED: use 卸载文档本地输出.cmd or the existing maintenance recovery entry")
    if _paths_overlap(target, Path.cwd()):
        raise MaintenanceError("external maintenance working directory is inside the target")


def handoff_path(config: AppConfig) -> Path:
    return config.control_path / "maintenance" / "handoff.json"


def _retained_identity(config: AppConfig) -> dict:
    config_file = config.control_path / "config.json"
    if _indirect(config_file):
        raise MaintenanceError("retained configuration is indirect")
    if config_file.exists() and (not config_file.is_file() or config_file.stat().st_size > MAX_BUNDLE_MANIFEST_BYTES):
        raise MaintenanceError("retained configuration is not a bounded regular file")
    return {"control": str(config.control_path), "data": str(config.data_path), "export": str(config.export_path),
            "config_sha256": _sha256_file(config_file) if config_file.is_file() else None}


def _suite_transaction(config: AppConfig, operation: str, identity: dict,
                       old_files: tuple[BundleFile, ...], verified: VerifiedApplicationBundle | None,
                       operation_id: str | None = None) -> dict:
    value = _transaction(config, operation=operation, operation_id=operation_id or uuid.uuid4().hex,
                         phase="PREPARED", verified=verified)
    value.update(schema_version=SUITE_TRANSACTION_SCHEMA, old_identity=identity,
                 old_files=[asdict(item) for item in old_files], retained_identity=_retained_identity(config))
    return value


def _validate_suite_transaction(config: AppConfig, value: dict) -> dict:
    extra = {"old_identity", "old_files", "retained_identity"}
    legacy = {key: item for key, item in value.items() if key not in extra}
    legacy["schema_version"] = MAINTENANCE_TRANSACTION_SCHEMA
    if value.get("phase") == "ROLLBACK_PREPARED":
        if value.get("operation") != "update":
            raise MaintenanceError("only suite updates have rollback intent")
        legacy["phase"] = "OLD_MOVED"  # Validate common fields using the unchanged leaf schema.
    _validate_transaction(config, legacy)
    if set(value) != set(legacy) | extra:
        raise MaintenanceError("suite transaction fields are invalid")
    try:
        validate_suite_identity(value["old_identity"])
    except AppConfigError as exc:
        raise MaintenanceError(str(exc)) from exc
    old = _file_records(value["old_files"])
    required = {APP_IDENTITY_FILENAME, SUITE_MANIFEST_FILENAME, *suite_required_paths(value["old_identity"])}
    if not required <= {item.path for item in old}:
        raise MaintenanceError("old suite journal is missing required owned identity/layout")
    if value["operation"] == "update":
        _file_records(value["files"])
    if value["retained_identity"] != _retained_identity(config):
        raise MaintenanceError("retained data/configuration identity changed during maintenance")
    return value


def _old_files(value: dict) -> tuple[BundleFile, ...]:
    return _file_records(value["old_files"])


def _verify_old_suite(root: Path, value: dict) -> None:
    identity, files = (verify_uninstall_suite(root) if value.get("operation") == "uninstall" else verify_installed_suite(root))
    if identity != value["old_identity"] or files != _old_files(value):
        raise MaintenanceError("实际安装的身份或文件清单与原记录不一致，未继续维护。")


def _restore_suite(config: AppConfig, value: dict, *, reason: str) -> None:
    target = Path(value["target_path"]); backup = Path(value["backup_path"])
    if value["phase"] != "ROLLBACK_PREPARED":
        # PREPARED can fail before the old target moves. The same durable
        # rollback intent/receipt also closes that attempt without touching stage.
        if value["phase"] == "PREPARED" and target.exists() and not backup.exists():
            _verify_old_suite(target, value)
        else:
            _verify_old_suite(backup, value)
        # Persist intent before either quarantine or restore rename. Recovery can
        # then distinguish an already restored old target from an active new one.
        _set_phase(config, value, "ROLLBACK_PREPARED")
    quarantine = target.parent / f".{target.name}.failed-{value['operation_id']}"
    if backup.exists():
        _verify_old_suite(backup, value)
        if target.exists() or target.is_symlink():
            if _indirect(target) or not target.is_dir() or quarantine.exists() or quarantine.is_symlink():
                raise MaintenanceError("rollback refuses to replace an unknown or indirect root")
            # Preserve corrupt/unknown bytes for diagnosis; never delete them.
            os.replace(target, quarantine)
        os.replace(backup, target)
    # A crash after restoring old but before receipt/ledger completion comes here
    # with no backup; the entire original identity must still match the target.
    _verify_old_suite(target, value)
    _write_receipt(config, MaintenanceReceipt("update", value["operation_id"], "ROLLED_BACK", _utc_now(),
                                             str(target), True, value["source_bundle_sha256"]))
    transaction_path(config).unlink(missing_ok=True)
    reservation = handoff_path(config)
    if reservation.is_file() and not _indirect(reservation) and reservation.stat().st_size <= 65536:
        pointer = _strict_json(reservation.read_bytes())
        if type(pointer) is dict and pointer.get("request_id") == value["operation_id"]:
            reservation.unlink()
    raise MaintenanceError(f"old complete suite restored; {reason}; any failed staging is retained")


def _recovery_entry(config: AppConfig) -> Path:
    return config.control_path / "maintenance" / "恢复维护.cmd"


def _remove_recovery_entry(config: AppConfig) -> None:
    recovery = _recovery_entry(config)
    if _indirect(recovery) or (recovery.exists() and not recovery.is_file()):
        raise MaintenanceError("maintenance recovery file is indirect")
    recovery.unlink(missing_ok=True)


def _file_users(path: Path) -> list[str]:
    """仅对有共享冲突的单个文件查询，不把批量结果归给某个文件。"""
    import ctypes as c
    from ctypes import wintypes as w

    class ProcessInfo(c.Structure):
        _fields_ = [("pid", w.DWORD), ("start", w.FILETIME), ("name", w.WCHAR * 256),
                    ("service", w.WCHAR * 64), ("kind", w.DWORD), ("status", w.DWORD),
                    ("session", w.DWORD), ("restartable", w.BOOL)]

    rm = c.WinDLL("rstrtmgr")
    session = w.DWORD()
    if rm.RmStartSession(c.byref(session), 0, c.create_unicode_buffer(33)):
        return []
    try:
        if rm.RmRegisterResources(session, 1, (w.LPCWSTR * 1)(str(path)), 0, None, 0, None):
            return []
        entries = (ProcessInfo * 16)()
        count = w.UINT(len(entries))
        if rm.RmGetList(session, c.byref(w.UINT()), c.byref(count), entries, c.byref(w.DWORD())):
            return []
        return sorted({item.name for item in entries[:count.value] if item.name})[:3]
    finally:
        rm.RmEndSession(session)


def _rename_clues(target: Path, clues: list[str]) -> None:
    import ctypes as c
    from ctypes import wintypes as w

    kernel = c.WinDLL("kernel32", use_last_error=True)
    kernel.CreateFileW.restype = w.HANDLE
    deadline = time.monotonic() + 0.6
    directories = [target]
    failed: list[Path] = []
    candidates: list[Path] = []
    # 广度优先，先查安装根和第一层。仅探测根及改名失败目录中的少量普通文件。
    probes = 0
    for directory in directories:
        if time.monotonic() >= deadline:
            break
        try:
            if _indirect(directory):
                continue
            if directory != target:
                try:
                    os.replace(directory, directory)
                except PermissionError:
                    failed = [p for p in failed if p not in directory.parents]
                    failed.append(directory)
            with os.scandir(directory) as entries:
                for entry in entries:
                    if time.monotonic() >= deadline:
                        break
                    info = entry.stat(follow_symlinks=False)
                    if info.st_file_attributes & stat.FILE_ATTRIBUTE_REPARSE_POINT:
                        continue
                    if stat.S_ISDIR(info.st_mode):
                        directories.append(Path(entry.path))
                    elif (stat.S_ISREG(info.st_mode) and (directory == target or directory in failed)
                          and probes < 128 and len(candidates) < 3):
                        probes += 1
                        # 只请求打开，不设置删除标记；仅共享冲突是查询线索。
                        handle = kernel.CreateFileW(entry.path, 0x10000, 7, None, 3, 0x00200000, None)
                        if handle != w.HANDLE(-1).value:
                            kernel.CloseHandle(w.HANDLE(handle))
                        elif c.get_last_error() == 32:
                            candidates.append(Path(entry.path))
        except OSError:
            continue
    clues.extend(f"无法改名，请检查：{p}" for p in sorted(failed, key=lambda p: -len(p.parts))[:3])
    for path in candidates:
        if not _indirect(path):
            users = _file_users(path)
            if users:
                clues.append(f"以下程序正在使用文件：{'、'.join(users)}（{path}）")


def _rename_blocked_copy(target: Path) -> str:
    import threading
    clues = [f"安装文件夹无法改名：{target}", "可能有程序正在使用其中的内容，或当前账号没有修改权限。"]
    if os.name == "nt":
        def diagnose():
            try:
                _rename_clues(target, clues)
            except (OSError, AttributeError):
                pass  # 诊断不可用不影响原票重试。
        thread = threading.Thread(target=diagnose, daemon=True)
        thread.start()
        thread.join(timeout=1.2)
    return "\n".join([*clues, "请关闭相关文件，把资源管理器相关标签页切换到安装目录以外。",
                      "若“快速访问”里还有对应的未固定记录，可右键选择“从快速访问中删除”，不会删除文件夹。"])


def _rename_with_retry(config: AppConfig, destination: Path, *, pending: dict | None, operation: str) -> None:
    target = config.bundle_path
    started = time.monotonic()
    for attempt in range(11):
        if attempt:
            time.sleep(0.5)
            if pending is not None:
                _verify_old_suite(target, pending)
                if pending["retained_identity"] != _retained_identity(config) or _indirect(destination) or destination.exists():
                    raise MaintenanceError("保留目录、配置或备份位置已改变，未继续改名。")
        try:
            os.replace(target, destination)
            return
        except PermissionError as exc:
            if attempt < 10:
                continue
            diagnostic_start = time.monotonic()
            message = _rename_blocked_copy(target)
            print(f"改名重试用时 {diagnostic_start - started:.3f} 秒，路径诊断用时 {time.monotonic() - diagnostic_start:.3f} 秒。",
                  file=sys.stderr, flush=True)
            if operation == "update":
                if pending is not None:
                    raise MaintenanceError(f"{message}\n请运行恢复文件：{_recovery_entry(config)}") from exc
                handoff_path(config).unlink()
                _remove_recovery_entry(config)
                message += "\n处理后请重新运行更新。"
            raise MaintenanceRenameBlocked(message, exit_code=5 if pending is not None else 4) from exc


def _move_installed_suite(config: AppConfig, value: dict) -> None:
    _rename_with_retry(config, Path(value["backup_path"]), pending=value, operation=value["operation"])


def _probe_installed_suite_rename(config: AppConfig, *, operation: str = "uninstall") -> None:
    if os.name == "nt":
        # Windows 在不移动目录的情况下检查改名共享权限。
        _rename_with_retry(config, config.bundle_path, pending=None, operation=operation)


def _finish_suite_transaction(config: AppConfig, value: dict) -> MaintenanceReceipt:
    _validate_suite_transaction(config, value)
    _require_external_runtime(config)
    _preflight_boundaries(config, require_target=False)
    target, backup = Path(value["target_path"]), Path(value["backup_path"])
    if any(_indirect(path) for path in (target, backup)):
        raise MaintenanceError("suite transaction path is indirect")
    old_files = _old_files(value); phase = value["phase"]
    if phase == "ROLLBACK_PREPARED":
        _restore_suite(config, value, reason="interrupted rollback completed")
    if value["operation"] == "uninstall":
        if phase == "PREPARED":
            if target.exists() and not backup.exists():
                _verify_old_suite(target, value)
                _move_installed_suite(config, value)
            elif target.exists() or not backup.exists():
                raise MaintenanceError("uninstall does not match the recorded complete suite")
            _verify_old_suite(backup, value)
            _set_phase(config, value, "REMOVED")
        if value["phase"] == "REMOVED":
            _verify_old_suite(backup, value)
            _set_phase(config, value, "CLEANUP_PENDING")
        if target.exists():
            raise MaintenanceError("uninstall refuses an unexpected re-created target")
        try:
            retained_root = _remove_unmodified_files(backup, old_files)
        except (OSError, MaintenanceError):
            return MaintenanceReceipt("uninstall", value["operation_id"], "UNINSTALL_CLEANUP_PENDING",
                                      _utc_now(), str(target), True, None)
        receipt = MaintenanceReceipt("uninstall", value["operation_id"], "UNINSTALLED_APPLICATION_FILES",
                                     _utc_now(), str(target), True, None, retained_files_root=retained_root)
        _write_receipt(config, receipt)
        transaction_path(config).unlink(missing_ok=True)
        return receipt
    staging = Path(value["staging_path"]); files = _files_from_transaction(value)
    if phase == "PREPARED":
        if target.exists() and not backup.exists():
            _verify_old_suite(target, value)
            try:
                _known_tree(staging, files, complete_required=True)
                verify_installed_suite(staging)
            except (OSError, MaintenanceError):
                _restore_suite(config, value, reason="prepared candidate failed; old target was never moved")
            _move_installed_suite(config, value)
        elif target.exists() or not backup.exists():
            raise MaintenanceError("suite update does not match the recorded complete old suite")
        _verify_old_suite(backup, value)
        _set_phase(config, value, "OLD_MOVED")
        phase = "OLD_MOVED"
    if _indirect(staging):
        raise MaintenanceError("suite staging is indirect")
    if phase == "OLD_MOVED":
        _verify_old_suite(backup, value)
        try:
            if not target.exists():
                _known_tree(staging, files, complete_required=True)
                os.replace(staging, target)
            _known_tree(target, files, complete_required=True)
            verify_installed_suite(target)
        except (OSError, MaintenanceError):
            _restore_suite(config, value, reason="new suite was missing or failed verification")
        _set_phase(config, value, "NEW_ACTIVE")
        phase = "NEW_ACTIVE"
    if phase == "NEW_ACTIVE":
        try:
            _known_tree(target, files, complete_required=True)
            verify_installed_suite(target)
        except (OSError, MaintenanceError):
            _restore_suite(config, value, reason="new suite failed post-swap verification")
        _set_phase(config, value, "CLEANUP_PENDING")
    # The old backup may already be partially removed in this phase; never claim
    # it can be rolled back. Every remaining file must match its saved identity.
    _known_tree(target, files, complete_required=True)
    verify_installed_suite(target)
    receipt = MaintenanceReceipt("update", value["operation_id"], "UPDATED", _utc_now(),
                                 str(target), True, value["source_bundle_sha256"])
    try:
        _remove_known_tree(backup, old_files)
        if staging.exists():
            _remove_known_tree(staging, files)
    except (OSError, MaintenanceError):
        return MaintenanceReceipt("update", value["operation_id"], "UPDATED_CLEANUP_PENDING", receipt.completed_at,
                                  str(target), True, value["source_bundle_sha256"])
    _write_receipt(config, receipt)
    transaction_path(config).unlink(missing_ok=True)
    return receipt


def _apply_suite_locked(config: AppConfig, bundle_path: Path, *, operation_id: str | None = None) -> MaintenanceReceipt:
    _require_external_runtime(config)
    identity, old_files = verify_installed_suite(config.bundle_path)
    if _indirect(bundle_path) or _paths_overlap(config.bundle_path, bundle_path):
        raise MaintenanceError("update input is indirect or inside the owned suite")
    verified = verify_offline_bundle(bundle_path)
    if (verified.schema_version != SUITE_UPDATE_SCHEMA or verified.identity is None
            or verified.identity["compatibility"] != identity["compatibility"]):
        raise MaintenanceError("whole-suite update requires a complete compatible suite candidate")
    value = _suite_transaction(config, "update", identity, old_files, verified, operation_id)
    staging = Path(value["staging_path"])
    backup = Path(value["backup_path"])
    if staging.exists() or staging.is_symlink() or backup.exists() or backup.is_symlink():
        raise MaintenanceError("suite staging or backup already exists; it is not owned by this attempt")
    # Extraction creates its own new directory. Never delete a pre-existing or
    # partial stage on an exception: until the validated transaction is durable,
    # cleanup ownership is deliberately not inferred from matching file hashes.
    _extract_verified_bundle(verified, staging)
    verify_installed_suite(staging)
    _write_transaction(config, value)
    return _finish_suite_transaction(config, value)


def _uninstall_suite_locked(config: AppConfig, *, request: dict | None = None) -> MaintenanceReceipt:
    _require_external_runtime(config)
    identity, old_files = verify_uninstall_suite(config.bundle_path)
    value = _suite_transaction(config, "uninstall", identity, old_files, None, request["request_id"] if request else None)
    if request is not None:
        _check_pending_owner(value, request)
    _write_transaction(config, value)
    return _finish_suite_transaction(config, value)


def _bootstrap_manifest(root: Path, expected_sha256: str) -> dict:
    path = root / "BOOTSTRAP.json"
    if (_indirect(path) or not path.is_file() or path.stat().st_size > MAX_BUNDLE_MANIFEST_BYTES
            or type(expected_sha256) is not str or not _SHA256.fullmatch(expected_sha256)
            or _sha256_file(path) != expected_sha256):
        raise MaintenanceError("external bootstrap manifest identity mismatch")
    value = _strict_json(path.read_bytes())
    if type(value) is not dict or set(value) != {"schema_version", "request_id", "files"} or value["schema_version"] != BOOTSTRAP_SCHEMA:
        raise MaintenanceError("external bootstrap manifest fields are invalid")
    files = _file_records(value["files"])
    complete = tuple(sorted((*files, BundleFile("BOOTSTRAP.json", path.stat().st_size, expected_sha256)), key=lambda x: x.path))
    _known_tree(root, complete, complete_required=True)
    return value


def retire_missing_installation_maintenance(config: AppConfig) -> bool:
    """Archive a different, deleted installation's reservation under the caller's lock.

    Retain bootstrap, staging, backups and all user data. Existing/indirect targets
    still use normal recovery; this is not a bypass for a live maintenance task.
    """
    pending_path, pointer_path = transaction_path(config), handoff_path(config)
    def read_record(path):
        if not path.exists() and not path.is_symlink():
            return None
        if _indirect(path) or not path.is_file() or path.stat().st_size > MAX_BUNDLE_MANIFEST_BYTES:
            raise MaintenanceError("maintenance record is not a bounded direct file")
        value = _strict_json(path.read_bytes())
        if type(value) is not dict:
            raise MaintenanceError("maintenance record is invalid")
        return value
    pending, pointer = read_record(pending_path), read_record(pointer_path)
    if pending is None and pointer is None:
        return False
    request = None
    if pointer is not None:
        request_id = pointer.get("request_id")
        if type(request_id) is not str or not re.fullmatch(r"[0-9a-f]{32}", request_id):
            raise MaintenanceError("maintenance reservation identity is invalid")
        bootstrap = config.control_path / "maintenance" / f"bootstrap-{request_id}"
        if pointer.get("bootstrap_root") != str(bootstrap):
            raise MaintenanceError("maintenance bootstrap location differs")
        request = read_record(bootstrap / "REQUEST.json")
        if request is None or request.get("request_id") != request_id:
            return False
        old_config = validate_config(request.get("config"))
        if old_config.control_path != config.control_path:
            raise MaintenanceError("maintenance control location differs")
        old_target = old_config.bundle_path
    else:
        request_id = pending.get("operation_id")
        if type(pending.get("target_path")) is not str:
            raise MaintenanceError("maintenance target is unavailable")
        old_target = Path(pending["target_path"])
        old_config = replace(config, app_bundle_root=str(old_target))
    if (old_target == config.bundle_path or not old_target.is_absolute()
            or old_target.exists() or _indirect(old_target)):
        return False
    _preflight_boundaries(old_config, require_target=False)
    if pending is not None:
        _validate_transaction(old_config, pending)
        if pending["operation_id"] != request_id:
            raise MaintenanceError("maintenance transaction identity differs")
    _require_stopped(config)
    archive = config.control_path / "maintenance" / f"retired-{request_id}"
    if _indirect(archive):
        raise MaintenanceError("maintenance archive is indirect")
    archive.mkdir(exist_ok=True)
    for source in (pending_path, pointer_path, config.control_path / "maintenance" / "恢复维护.cmd"):
        if not source.exists():
            continue
        if _indirect(source) or not source.is_file():
            raise MaintenanceError("maintenance recovery file is indirect")
        destination = archive / source.name
        if destination.exists() and destination.read_bytes() != source.read_bytes():
            raise MaintenanceError("maintenance archive differs from reservation")
        os.replace(source, destination)
    _atomic_json(archive / "retirement.json", {"reason": "original_installation_missing",
        "target_path": str(old_target), "retired_at": _utc_now(), "user_data_retained": True,
        "backup_and_staging_retained": True})
    return True


def _current_user_id() -> str:
    if os.name != "nt":
        return f"uid:{os.geteuid()}"
    import ctypes as c
    from ctypes import wintypes as w
    # Windows 10+ GetCurrentProcessToken() 返回伪句柄 -4；TOKEN_USER 首字段为 SID 指针。
    api = c.WinDLL("advapi32", use_last_error=True)
    user = c.create_string_buffer(256)  # TOKEN_USER + SECURITY_MAX_SID_SIZE (68)
    text = w.LPWSTR()
    if (not api.GetTokenInformation(w.HANDLE(-4), 1, user, len(user), c.byref(w.DWORD()))
            or not api.ConvertSidToStringSidW(c.c_void_p.from_buffer(user), c.byref(text))):
        raise MaintenanceError("无法核对当前 Windows 用户，未继续维护。")
    try:
        return text.value
    finally:
        c.windll.kernel32.LocalFree(text)


def _external_request(root: Path, manifest: dict) -> tuple[dict, AppConfig]:
    request = _strict_json((root / "REQUEST.json").read_bytes())
    fields = {"schema_version", "request_id", "config", "operation", "bundle_path", "bundle_sha256",
              "old_files", "old_identity", "retained_identity", "user_id"}
    if type(request) is not dict or not request.get("user_id"):
        raise MaintenanceError("无法确认上次维护的发起用户，请用原账号和原恢复入口处理。")
    if (set(request) != fields or request["schema_version"] != TICKET_SCHEMA
            or request["request_id"] != manifest["request_id"] or not isinstance(request["request_id"], str)
            or not re.fullmatch(r"[0-9a-f]{32}", request["request_id"]) or request["operation"] not in ("update", "uninstall")):
        raise MaintenanceError("外置维护请求的内容、编号或操作不一致。")
    if request["user_id"] != _current_user_id():
        raise MaintenanceError("当前用户与上次维护的发起用户不同，请使用原账号。")
    config = validate_config(request["config"])
    if root != config.control_path / "maintenance" / f"bootstrap-{request['request_id']}":
        raise MaintenanceError("维护副本的位置与原控制目录或请求编号不一致。")
    return request, config


def _check_pending_owner(pending: dict, request: dict) -> None:
    if (pending["schema_version"] != SUITE_TRANSACTION_SCHEMA
            or pending["operation_id"] != request["request_id"]
            or pending["source_bundle_sha256"] != request["bundle_sha256"]
            or any(pending[key] != request[key] for key in ("operation", "old_files", "old_identity", "retained_identity"))):
        raise MaintenanceError("待办的编号、操作、安装内容或保留目录与原请求不一致，未继续维护。")


def _prior_external_maintenance(config: AppConfig, operation: str) -> dict | None:
    pointer_path = handoff_path(config)
    pending_path = transaction_path(config)
    if not any(path.exists() or path.is_symlink() for path in (pending_path, pointer_path)):
        return
    if pointer_path.exists() or pointer_path.is_symlink():
        if _indirect(pointer_path) or not pointer_path.is_file() or pointer_path.stat().st_size > 65536:
            raise MaintenanceError("上次维护的票据位置或大小异常。")
        pointer = _strict_json(pointer_path.read_bytes())
        request_id = pointer.get("request_id") if isinstance(pointer, dict) else None
        if not isinstance(request_id, str) or not re.fullmatch(r"[0-9a-f]{32}", request_id):
            raise MaintenanceError("上次维护的票据编号无效。")
        root = config.control_path / "maintenance" / f"bootstrap-{request_id}"
        if pointer.get("bootstrap_root") != str(root):
            raise MaintenanceError("上次维护的副本位置与票据编号或控制目录不一致。")
        if set(pointer) != {"bootstrap_root", "bootstrap_sha256", "request_id"}:
            raise MaintenanceError("上次维护的票据内容不完整或已改变。")
        try:
            manifest = _bootstrap_manifest(root, pointer["bootstrap_sha256"])
        except (OSError, MaintenanceError) as exc:
            raise MaintenanceError(f"上次维护的外置副本校验失败，已保留现场：{root}") from exc
        old, original = _external_request(root, manifest)
        if operation == "uninstall":
            if old["operation"] != "uninstall":
                raise MaintenanceError(f"上次的维护是更新，不是卸载。请先运行恢复文件：{_recovery_entry(config)}")
            if original.bundle_path != config.bundle_path:
                raise MaintenanceError(f"上次卸载的目标是 {original.bundle_path}，与本次 {config.bundle_path} 不同。")
            # 对比建票时的原值；validate_config 会为旧配置中的空选项补入默认值。
            if old["config"] != asdict(config) or old["retained_identity"] != _retained_identity(config):
                raise MaintenanceError("本次控制目录、保留目录或配置与上次卸载不一致。")
            try:
                pending = _read_transaction(config)
            except (MaintenanceError, ValueError, OSError) as exc:
                raise MaintenanceError("上次维护的待办与本次配置不符或内容已损坏。") from exc
            if pending is not None:
                _check_pending_owner(pending, old)
                if pending["phase"] != "PREPARED" or Path(pending["backup_path"]).exists():
                    raise MaintenanceError(f"上次卸载已进入清理阶段，请运行恢复文件：{_recovery_entry(config)}")
            _verify_old_suite(config.bundle_path, old)
            return pointer
    elif operation == "uninstall":
        raise MaintenanceError("上次维护只有待办，缺少对应票据，无法继续卸载。请保留现场并联系维护人员。")
    else:
        old = _read_transaction(config)
    identity = old.get("old_identity", {})
    version = identity.get("versions", {}).get("app") or old.get("version")
    label = {"uninstall": "卸载", "update": "更新"}.get(old.get("operation"), "维护")
    version_text = f"应用 {version} " if version else "应用"
    raise MaintenanceError(
        f"上次{label}{version_text}尚未完成。请先关闭占用安装文件夹的窗口，再双击下面的恢复文件：\n"
        f"{_recovery_entry(config)}"
    )


def prepare_external_maintenance(config: AppConfig, *, operation: str,
                                 bundle_path: Path | None = None, confirmation: str = "",
                                 maintenance_source: Path | None = None) -> dict:
    """Validate/copy only; the caller must exit before the external worker starts."""
    from .launcher import stop
    if operation not in {"update", "uninstall"}:
        raise MaintenanceError("invalid external maintenance operation")
    if operation == "uninstall" and confirmation != UNINSTALL_CONFIRMATION:
        raise MaintenanceError("application uninstall confirmation is required")
    if operation == "uninstall" and maintenance_source is not None and os.environ.get(APP_BUNDLE_ROOT_ENV):
        configured = Path(os.environ[APP_BUNDLE_ROOT_ENV])
        if not configured.is_absolute() or configured != config.bundle_path:
            raise MaintenanceError(f"环境中指定的应用目录 {configured} 与确认的卸载目标 {config.bundle_path} 不同。")
    _preflight_boundaries(config, for_uninstall=operation == "uninstall")
    verify_target = verify_uninstall_suite if operation == "uninstall" else verify_installed_suite
    identity, files = verify_target(config.bundle_path)
    source_root = maintenance_source or config.bundle_path
    if source_root != config.bundle_path and _paths_overlap(source_root, config.bundle_path):
        raise MaintenanceError("维护程序与卸载目标不能互相包含。")
    source_files = verify_installed_suite(source_root)[1] if source_root != config.bundle_path else files
    if operation == "update":
        if bundle_path is None:
            if config.update_bundle_path is None:
                raise MaintenanceError("--bundle is required")
            bundle_path = Path(config.update_bundle_path)
        bundle_path = Path(os.path.abspath(bundle_path))
        if _indirect(bundle_path) or _paths_overlap(config.bundle_path, bundle_path):
            raise MaintenanceError("offline input must be outside the suite and not indirect")
        verified = verify_offline_bundle(bundle_path)
        if verified.schema_version != SUITE_UPDATE_SCHEMA or verified.identity["compatibility"] != identity["compatibility"]:
            raise MaintenanceError("offline input is not a compatible whole-suite update")
    else:
        verified = None
    current = status(config)
    if current.pid is not None and "不匹配" in current.detail:
        raise MaintenanceError("MAINTENANCE_INSTANCE_IDENTITY_UNCONFIRMED")
    if current.running:
        if operation == "uninstall":
            # stop 自己获取生命周期锁，不能嵌套。停应用前先核对，重新取锁后再判一次。
            with application_lifecycle_lock(config.control_path):
                _prior_external_maintenance(config, operation)
        stop(config)
    with application_lifecycle_lock(config.control_path):
        _require_stopped(config)
        if operation == "update":
            retire_missing_installation_maintenance(config)
        prior = _prior_external_maintenance(config, operation)
        if prior is not None:
            print(f"继续上次未完成的卸载：{config.bundle_path}", file=sys.stderr, flush=True)
            return prior
        # Recheck all bytes after stopping and under the shared lifecycle lock.
        if verify_target(config.bundle_path) != (identity, files):
            raise MaintenanceError("准备维护时安装内容已改变，未继续操作。")
        request_id = uuid.uuid4().hex
        root = config.control_path / "maintenance" / f"bootstrap-{request_id}"
        if _indirect(root) or root.exists():
            raise MaintenanceError("external bootstrap root is not new and direct")
        root.mkdir(parents=True)
        copied: list[BundleFile] = []
        for item in source_files:
            parts = PurePosixPath(item.path).parts
            app_prefix = f"{SUITE_SITE}/local_doc_output_app/"
            required = (len(parts) == 2 and parts[0] == "runtime") or item.path == "维护引导.ps1"
            required = required or (item.path.startswith(app_prefix) and item.path[len(app_prefix):] in BOOTSTRAP_FILES)
            kernel_prefix = f"{SUITE_SITE}/local_doc_output/"
            required = required or (item.path.startswith(kernel_prefix) and item.path[len(kernel_prefix):] in BOOTSTRAP_KERNEL_FILES)
            if not required:
                continue
            source = source_root.joinpath(*parts); target = root.joinpath(*parts)
            if (_indirect(source) or not source.is_file() or source.stat().st_size != item.byte_length
                    or _sha256_file(source) != item.sha256):
                raise MaintenanceError(f"维护程序缺失或已改变：{source}；请从新版完整安装包运行卸载旧版入口。")
            target.parent.mkdir(parents=True, exist_ok=True)
            with source.open("rb") as reader, target.open("xb") as writer:
                shutil.copyfileobj(reader, writer, 1024 * 1024)
                writer.flush(); os.fsync(writer.fileno())
            if target.stat().st_size != item.byte_length or _sha256_file(target) != item.sha256:
                raise MaintenanceError("external bootstrap copied bytes differ")
            copied.append(item)
        request = {
            "schema_version": TICKET_SCHEMA, "request_id": request_id, "config": asdict(config), "user_id": _current_user_id(),
            "operation": operation, "bundle_path": str(bundle_path) if bundle_path else None,
            "bundle_sha256": verified.bundle_sha256 if verified else None,
            "old_files": [asdict(item) for item in files], "old_identity": identity,
            "retained_identity": _retained_identity(config),
        }
        _atomic_json(root / "REQUEST.json", request)
        request_bytes = (root / "REQUEST.json").read_bytes()
        copied.append(BundleFile("REQUEST.json", len(request_bytes), hashlib.sha256(request_bytes).hexdigest()))
        _atomic_json(root / "BOOTSTRAP.json", {"schema_version": BOOTSTRAP_SCHEMA, "request_id": request_id,
                                               "files": [asdict(item) for item in sorted(copied, key=lambda x: x.path)]})
        boot_sha = _sha256_file(root / "BOOTSTRAP.json")
        _bootstrap_manifest(root, boot_sha)
        pointer = {"request_id": request_id, "bootstrap_root": str(root), "bootstrap_sha256": boot_sha}
        # This recovery entry is outside the replaceable root and survives loss of
        # that root between OLD_MOVED and NEW_ACTIVE. It contains no credentials.
        recovery = config.control_path / "maintenance" / "恢复维护.cmd"
        escaped_script = str(root / "维护引导.ps1").replace("%", "%%")
        escaped_root = str(root).replace("%", "%%")
        data = ('@echo off\r\nsetlocal DisableDelayedExpansion\r\nchcp 65001 >nul\r\n'
                'cd /d "%SystemRoot%"\r\n'
                f'if not exist "{escaped_script}" (echo No pending bootstrap. & exit /b 0)\r\n'
                # Exit the batch before the child removes this entry, as the
                # normal uninstall launcher does when its suite goes away.
                f'(goto) 2>nul & cd /d "%SystemRoot%" && '
                f'"%SystemRoot%\\System32\\WindowsPowerShell\\v1.0\\powershell.exe" -NoProfile -ExecutionPolicy Bypass '
                f'-File "{escaped_script}" -Ticket "{escaped_root}" -BootstrapSha "{boot_sha}"\r\n').encode("utf-8")
        if _indirect(recovery) or (recovery.exists() and not recovery.is_file()):
            raise MaintenanceError("recovery entry is indirect")
        # Publish the durable outside-root recovery route before reserving the
        # application. A crash before handoff publication leaves the old suite
        # launchable; a crash after it always leaves the recovery route present.
        temporary = recovery.with_name(f".{recovery.name}.{request_id}.tmp")
        with temporary.open("xb") as writer:
            writer.write(data); writer.flush(); os.fsync(writer.fileno())
        os.replace(temporary, recovery)
        _atomic_json(handoff_path(config), pointer)
        return pointer


def run_external_maintenance(root: Path, expected_sha256: str, *, cancel: bool = False) -> MaintenanceReceipt:
    """Run only from the verified external copy, never from the target runtime."""
    root = Path(os.path.abspath(root))
    manifest = _bootstrap_manifest(root, expected_sha256)
    if not sys.dont_write_bytecode or not sys.flags.isolated:
        raise MaintenanceError("external runtime must use -I -B")
    if (Path(os.path.abspath(sys.executable)) != root / "runtime" / "python.exe"
            or Path(os.path.abspath(__file__)) != root / SUITE_SITE / "local_doc_output_app" / "maintenance.py"):
        raise MaintenanceError("external maintenance executable/code location is not the pinned copy")
    request, config = _external_request(root, manifest)
    _preflight_boundaries(config, require_target=False)
    _require_external_runtime(config)
    pointer = {"request_id": request["request_id"], "bootstrap_root": str(root), "bootstrap_sha256": expected_sha256}
    with application_lifecycle_lock(config.control_path):
        if request["retained_identity"] != _retained_identity(config):
            raise MaintenanceError("维护请求中的保留目录或配置已改变。")
        if (_indirect(handoff_path(config)) or not handoff_path(config).is_file()
                or handoff_path(config).stat().st_size > 65536
                or _strict_json(handoff_path(config).read_bytes()) != pointer):
            raise MaintenanceError("external maintenance handoff reservation differs")
        _require_stopped(config)
        pending = _read_transaction(config)
        if cancel:
            if pending is not None:
                raise MaintenanceError("卸载或更新已有待办，不能撤销。请继续原来的维护。")
            _verify_old_suite(config.bundle_path, request)
            handoff_path(config).unlink()
            _remove_recovery_entry(config)
            return MaintenanceReceipt(request["operation"], request["request_id"], "CANCELLED_KEEP_DATA",
                                      _utc_now(), str(config.bundle_path), True, request["bundle_sha256"])
        receipt_path = config.control_path / "maintenance" / f"{request['operation']}-{request['request_id']}.json"
        if pending is None and receipt_path.is_file():
            if _indirect(receipt_path) or receipt_path.stat().st_size > 65536:
                raise MaintenanceError("completed external receipt is invalid")
            receipt = MaintenanceReceipt(**_strict_json(receipt_path.read_bytes()))
            if (receipt.operation != request["operation"] or receipt.operation_id != request["request_id"]
                    or receipt.app_bundle_root != str(config.bundle_path) or receipt.user_data_retained is not True
                    or receipt.source_bundle_sha256 != request["bundle_sha256"]):
                raise MaintenanceError("completed external receipt identity differs")
            if receipt.result == "UPDATED":
                verified = verify_offline_bundle(Path(request["bundle_path"]))
                if verified.bundle_sha256 != request["bundle_sha256"]:
                    raise MaintenanceError("completed update source identity differs")
                _known_tree(config.bundle_path, verified.files, complete_required=True)
                verify_installed_suite(config.bundle_path)
            elif receipt.result == "UNINSTALLED_APPLICATION_FILES":
                if config.bundle_path.exists() or config.bundle_path.is_symlink():
                    raise MaintenanceError("completed uninstall target unexpectedly exists")
            elif receipt.result == "ROLLED_BACK":
                _verify_old_suite(config.bundle_path, request)
            else:
                raise MaintenanceError("external receipt is not a completed operation")
            handoff_path(config).unlink()
            _remove_recovery_entry(config)
            return receipt
        if pending is not None:
            _check_pending_owner(pending, request)
            receipt = _finish_suite_transaction(config, pending)
        else:
            _verify_old_suite(config.bundle_path, request)
            _probe_installed_suite_rename(config, operation=request["operation"])
            if request["operation"] == "update":
                path = Path(request["bundle_path"])
                if _indirect(path) or _sha256_file(path) != request["bundle_sha256"]:
                    raise MaintenanceError("external offline input changed after handoff")
                receipt = _apply_suite_locked(config, path, operation_id=request["request_id"])
            else:
                receipt = _uninstall_suite_locked(config, request=request)
        if not receipt.result.endswith("CLEANUP_PENDING"):
            handoff_path(config).unlink(missing_ok=True)
            _remove_recovery_entry(config)
        return receipt
