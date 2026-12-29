"""Fixed ``.ldospkg`` verification, installation, registry, activation, update, and uninstall."""

from __future__ import annotations

import hashlib
import importlib.util
import json
import os
import re
import shutil
import stat
import sys
import time
import unicodedata
import uuid
from contextlib import contextmanager
from dataclasses import dataclass, field
from pathlib import Path, PurePosixPath
from typing import BinaryIO, Iterator
from zipfile import ZIP_STORED, ZipFile, ZipInfo

from .canonical_json import parse_canonical_json_bytes, parse_strict_json, stable_json_bytes
from .errors import ManifestContractError, PackageArtifactError, StableJsonError, WorkspaceContractError
from .manifest import PhaseBManifest, _SEMVER_PATTERN, attach_execution_preferences, validate_phase_b_manifest
from .workspaces import (
    WorkspaceLayout,
    _workspace_record,
    atomic_write_json,
    cleanup_residual_candidates,
    create_workspace,
    ensure_contained,
    ensure_regular_file,
    is_workspace_stable_idle,
    read_stable_json,
    regular_tree_files,
    replace_directory,
    validate_workspace,
    workspace_mutation_lock,
)

PACKAGE_FILE_MANIFEST = "package_files.sha256.json"
PACKAGE_MANIFEST_CONTRACT = "ldos-package-files:v1"
REGISTRY_SCHEMA = "phase-b-registry:v1"
ACTIVE_PACKAGE_SCHEMA = "phase-b-active-package:v1"
INSTALL_REPORT_SCHEMA = "phase-b-package-install-report:v1"
LIFECYCLE_SCHEMA = "phase-b-package-lifecycle:v1"
LIFECYCLE_REPORT_SCHEMA = "phase-b-package-lifecycle-report:v1"
LIFECYCLE_PHASES = frozenset({"PREPARED", "REGISTRY_REPLACED", "ACTIVE_REPLACED", "VERIFIED", "CLEANUP_PENDING", "ROLLBACK_CLEANUP_PENDING"})
LIFECYCLE_OPERATIONS = frozenset({"update", "uninstall"})
WORKSPACE_MIGRATION_STATUSES = frozenset({"NOT_REQUIRED", "STAGED", "VERIFIED"})
DURABLE_WORKSPACE_DIRECTORIES = (
    "inputs",
    "references",
    "state/current",
    "state/backups",
    "runs",
    "outputs",
    "history",
)
_SHA256_PATTERN = re.compile(r"[0-9a-f]{64}\Z")
_WINDOWS_RESERVED_BASENAMES = frozenset(
    {"con", "prn", "aux", "nul"}
    | {f"com{number}" for number in range(1, 10)}
    | {f"lpt{number}" for number in range(1, 10)}
)
_WINDOWS_FORBIDDEN = frozenset('<>:"|?*')


@dataclass(frozen=True, slots=True)
class PackageFileEntry:
    path: str
    size_bytes: int
    sha256: str


@dataclass(frozen=True, slots=True)
class VerifiedPackageArtifact:
    path: Path
    package_identity: str
    manifest_identity: str
    files: tuple[PackageFileEntry, ...]
    manifest: PhaseBManifest


@dataclass(frozen=True, slots=True)
class InstalledPackage:
    package_id: str
    package_version: str
    display_name: str
    package_identity: str
    manifest_identity: str
    artifact_path: Path
    content_path: Path
    workspace_path: Path
    workspace_id: str
    integrity_status: str
    same_artifact_binding: bool


class _RuntimeLease:
    """Exclusive cross-process claim kept alive by one runtime ActivePackage."""

    __slots__ = ("_stream", "_closed")

    def __init__(self, stream) -> None:
        self._stream = stream
        self._closed = False

    def close(self) -> None:
        if self._closed:
            return
        self._closed = True
        stream = self._stream
        try:
            stream.seek(0)
            if os.name == "nt":
                import msvcrt
                msvcrt.locking(stream.fileno(), msvcrt.LK_UNLCK, 1)
            else:
                import fcntl
                fcntl.flock(stream.fileno(), fcntl.LOCK_UN)
        finally:
            stream.close()

    def __del__(self) -> None:
        try:
            self.close()
        except Exception:
            pass


@dataclass(frozen=True, slots=True)
class ActivePackage:
    installed: InstalledPackage
    manifest: PhaseBManifest
    workspace: WorkspaceLayout
    _runtime_lease: _RuntimeLease | None = field(default=None, compare=False, repr=False)

    def release_runtime_claim(self) -> None:
        if self._runtime_lease is not None:
            self._runtime_lease.close()


def _sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def _sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        while chunk := stream.read(1024 * 1024):
            digest.update(chunk)
    return digest.hexdigest()


def _json_payload_sha(value: object) -> str:
    data = (json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(",", ":")) + "\n").encode("utf-8")
    return _sha256_bytes(data)


def _is_link_or_junction(path: Path) -> bool:
    if path.is_symlink():
        return True
    isjunction = getattr(os.path, "isjunction", None)
    return bool(isjunction is not None and isjunction(path))


def validate_package_relative_path(value: object) -> str:
    """Apply the same NFC, archive, and Windows-safe grammar everywhere."""
    if type(value) is not str or not value:
        raise PackageArtifactError("INVALID_PACKAGE_PATH", "package path must be a non-empty string")
    if unicodedata.normalize("NFC", value) != value:
        raise PackageArtifactError("INVALID_PACKAGE_PATH", f"package path is not NFC: {value!r}")
    if "\\" in value or value.startswith("/") or "\x00" in value:
        raise PackageArtifactError("INVALID_PACKAGE_PATH", f"package path is not a canonical relative POSIX path: {value!r}")
    path = PurePosixPath(value)
    if path.is_absolute() or path.as_posix() != value:
        raise PackageArtifactError("INVALID_PACKAGE_PATH", f"package path is not canonical: {value!r}")
    segments = value.split("/")
    if any(segment in {"", ".", ".."} for segment in segments):
        raise PackageArtifactError("INVALID_PACKAGE_PATH", f"package path contains an empty or traversal segment: {value!r}")
    for segment in segments:
        if segment.endswith((".", " ")):
            raise PackageArtifactError("INVALID_PACKAGE_PATH", f"package path has a Windows alias segment: {value!r}")
        if any(ord(character) < 0x20 for character in segment) or any(character in _WINDOWS_FORBIDDEN for character in segment):
            raise PackageArtifactError("INVALID_PACKAGE_PATH", f"package path has a Windows-forbidden character: {value!r}")
        if segment.split(".", 1)[0].casefold() in _WINDOWS_RESERVED_BASENAMES:
            raise PackageArtifactError("INVALID_PACKAGE_PATH", f"package path uses a Windows reserved device: {value!r}")
    return value


def _validate_path_set(paths: tuple[str, ...]) -> None:
    exact: set[str] = set()
    aliases: dict[str, str] = {}
    for value in paths:
        path = validate_package_relative_path(value)
        if path in exact:
            raise PackageArtifactError("DUPLICATE_PACKAGE_ENTRY", f"duplicate archive entry {path!r}")
        exact.add(path)
        alias = unicodedata.normalize("NFC", path).casefold()
        if alias in aliases:
            raise PackageArtifactError("PACKAGE_PATH_COLLISION", f"package paths collide on Windows: {aliases[alias]!r} and {path!r}")
        aliases[alias] = path


def _regular_zip_entry(info: ZipInfo) -> bool:
    if info.is_dir() or info.filename.endswith("/"):
        return False
    if info.create_system == 3:
        mode = (info.external_attr >> 16) & 0xFFFF
        if stat.S_IFMT(mode) not in {0, stat.S_IFREG}:
            return False
    return True


@dataclass(frozen=True, slots=True)
class BoundedZipPolicy:
    max_members: int
    max_member_bytes: int
    max_total_bytes: int
    max_compression_ratio: float
    max_metadata_bytes: int


PACKAGE_ZIP_POLICY = BoundedZipPolicy(2048, 64 * 1024 * 1024, 512 * 1024 * 1024, 200.0, 4 * 1024 * 1024)
OOXML_ZIP_POLICY = BoundedZipPolicy(4096, 64 * 1024 * 1024, 256 * 1024 * 1024, 200.0, 4 * 1024 * 1024)
_ZIP_CHUNK_BYTES = 64 * 1024


def _bounded_zip_path(info: ZipInfo, *, allow_directories: bool) -> tuple[str, bool]:
    is_directory = info.is_dir() or info.filename.endswith("/")
    if is_directory:
        if not allow_directories:
            raise PackageArtifactError("INVALID_PACKAGE_ENTRY_TYPE", "archive permits regular file entries only")
        value = info.filename.rstrip("/")
        if not value:
            raise PackageArtifactError("INVALID_PACKAGE_PATH", "archive directory path is empty")
        validate_package_relative_path(value)
        return value, True
    validate_package_relative_path(info.filename)
    if not _regular_zip_entry(info):
        raise PackageArtifactError("INVALID_PACKAGE_ENTRY_TYPE", "archive contains a non-regular file entry")
    return info.filename, False


def preflight_bounded_zip(
    archive: ZipFile,
    policy: BoundedZipPolicy,
    *,
    allow_directories: bool = False,
) -> dict[str, ZipInfo]:
    """Validate ZIP metadata before any member is decompressed."""

    if not isinstance(policy, BoundedZipPolicy):
        raise TypeError("policy must be a BoundedZipPolicy")
    infos = archive.infolist()
    if len(infos) > policy.max_members:
        raise PackageArtifactError("ZIP_MEMBER_LIMIT_EXCEEDED", "archive member count exceeds the controlled limit")
    files: dict[str, ZipInfo] = {}
    aliases: dict[str, str] = {}
    total = 0
    for info in infos:
        name, is_directory = _bounded_zip_path(info, allow_directories=allow_directories)
        alias = unicodedata.normalize("NFC", name).casefold()
        if alias in aliases:
            raise PackageArtifactError("DUPLICATE_PACKAGE_ENTRY", f"archive paths collide: {aliases[alias]!r} and {name!r}")
        aliases[alias] = name
        if info.flag_bits & 0x1:
            raise PackageArtifactError("ZIP_ENCRYPTION_FORBIDDEN", "encrypted ZIP members are not supported")
        if is_directory:
            if info.file_size != 0:
                raise PackageArtifactError("INVALID_PACKAGE_ENTRY_TYPE", "directory ZIP entry has payload bytes")
            continue
        if info.file_size < 0 or info.compress_size < 0:
            raise PackageArtifactError("ZIP_SIZE_INVALID", f"invalid declared size for {name!r}")
        if info.file_size > policy.max_member_bytes:
            raise PackageArtifactError("ZIP_MEMBER_LIMIT_EXCEEDED", f"declared member size exceeds the controlled limit for {name!r}")
        total += info.file_size
        if total > policy.max_total_bytes:
            raise PackageArtifactError("ZIP_TOTAL_LIMIT_EXCEEDED", "declared aggregate size exceeds the controlled limit")
        if info.file_size:
            if info.compress_size == 0 or info.file_size / info.compress_size > policy.max_compression_ratio:
                raise PackageArtifactError("ZIP_COMPRESSION_RATIO_EXCEEDED", f"compression ratio exceeds the controlled limit for {name!r}")
        files[name] = info
    return files


def iter_bounded_zip_member(
    archive: ZipFile,
    info: ZipInfo,
    policy: BoundedZipPolicy,
    *,
    byte_limit: int | None = None,
) -> Iterator[bytes]:
    """Yield one member while enforcing declared and live decompressed limits."""

    limit = policy.max_member_bytes if byte_limit is None else min(policy.max_member_bytes, byte_limit)
    if info.file_size > limit:
        raise PackageArtifactError("ZIP_MEMBER_LIMIT_EXCEEDED", f"member exceeds the live limit for {info.filename!r}")
    total = 0
    try:
        with archive.open(info, "r") as stream:
            while True:
                chunk = stream.read(min(_ZIP_CHUNK_BYTES, limit + 1 - total))
                if not chunk:
                    break
                total += len(chunk)
                if total > limit or total > info.file_size:
                    raise PackageArtifactError("ZIP_LIVE_SIZE_EXCEEDED", f"live member bytes exceed the declared limit for {info.filename!r}")
                yield chunk
    except PackageArtifactError:
        raise
    except Exception as exc:
        raise PackageArtifactError("INVALID_PACKAGE_ARTIFACT", f"member {info.filename!r} is truncated or malformed") from exc
    if total != info.file_size:
        raise PackageArtifactError("ZIP_SIZE_MISMATCH", f"live member size differs for {info.filename!r}")


def read_bounded_zip_member(
    archive: ZipFile,
    info: ZipInfo,
    policy: BoundedZipPolicy,
    *,
    byte_limit: int | None = None,
) -> bytes:
    return b"".join(iter_bounded_zip_member(archive, info, policy, byte_limit=byte_limit))


def copy_bounded_zip_member(
    archive: ZipFile,
    info: ZipInfo,
    policy: BoundedZipPolicy,
    destination: BinaryIO,
) -> tuple[int, str]:
    digest = hashlib.sha256()
    total = 0
    for chunk in iter_bounded_zip_member(archive, info, policy):
        destination.write(chunk)
        digest.update(chunk)
        total += len(chunk)
    return total, digest.hexdigest()


def validate_all_bounded_zip_members(archive: ZipFile, files: dict[str, ZipInfo], policy: BoundedZipPolicy) -> None:
    """Consume every member under live caps before a parser receives the archive."""

    total = 0
    for name in sorted(files):
        info = files[name]
        for chunk in iter_bounded_zip_member(archive, info, policy):
            total += len(chunk)
            if total > policy.max_total_bytes:
                raise PackageArtifactError("ZIP_TOTAL_LIMIT_EXCEEDED", "live aggregate bytes exceed the controlled limit")


def _package_file_manifest(value: object, data: bytes) -> tuple[PackageFileEntry, ...]:
    if type(value) is not dict or set(value) != {"manifest_version", "algorithm", "files"}:
        raise PackageArtifactError("INVALID_PACKAGE_MANIFEST", "file manifest fields are invalid")
    if value["manifest_version"] != PACKAGE_MANIFEST_CONTRACT or value["algorithm"] != "sha256":
        raise PackageArtifactError("INVALID_PACKAGE_MANIFEST", "file manifest contract is invalid")
    items = value["files"]
    if type(items) is not list:
        raise PackageArtifactError("INVALID_PACKAGE_MANIFEST", "file manifest files must be an array")
    entries: list[PackageFileEntry] = []
    for index, item in enumerate(items):
        if type(item) is not dict or set(item) != {"path", "size_bytes", "sha256"}:
            raise PackageArtifactError("INVALID_PACKAGE_MANIFEST", f"file manifest entry {index} has invalid fields")
        path = validate_package_relative_path(item["path"])
        if path == PACKAGE_FILE_MANIFEST:
            raise PackageArtifactError("MANIFEST_SELF_ENTRY_FORBIDDEN", "file manifest must exclude itself")
        size, digest = item["size_bytes"], item["sha256"]
        if type(size) is not int or size < 0:
            raise PackageArtifactError("INVALID_PACKAGE_MANIFEST", f"file manifest entry {index} size is invalid")
        if type(digest) is not str or _SHA256_PATTERN.fullmatch(digest) is None:
            raise PackageArtifactError("INVALID_PACKAGE_MANIFEST", f"file manifest entry {index} SHA-256 is invalid")
        entries.append(PackageFileEntry(path, size, digest))
    paths = tuple(item.path for item in entries)
    _validate_path_set(paths)
    if list(paths) != sorted(paths):
        raise PackageArtifactError("INVALID_PACKAGE_MANIFEST", "file manifest entries are not sorted by path")
    try:
        if stable_json_bytes(value) != data:
            raise PackageArtifactError("INVALID_PACKAGE_MANIFEST", "file manifest is not canonical utf8-json-stable-v1")
    except StableJsonError as exc:
        raise PackageArtifactError("INVALID_PACKAGE_MANIFEST", f"file manifest stable JSON is invalid ({exc.code})") from exc
    return tuple(entries)


def verify_ldospkg(path: Path) -> VerifiedPackageArtifact:
    """Verify a fixed artifact without executing package code or unbounded reads."""

    if not isinstance(path, Path):
        raise TypeError("path must be a pathlib.Path")
    if path.suffix.lower() != ".ldospkg" or _is_link_or_junction(path) or not path.is_file():
        raise PackageArtifactError("INVALID_PACKAGE_ARTIFACT", "artifact must be an existing non-link .ldospkg file")
    try:
        with path.open("rb") as source:
            digest = hashlib.sha256()
            while chunk := source.read(1024 * 1024):
                digest.update(chunk)
            package_identity = digest.hexdigest()
            source.seek(0)
            with ZipFile(source) as archive:
                files = preflight_bounded_zip(archive, PACKAGE_ZIP_POLICY)
                if PACKAGE_FILE_MANIFEST not in files:
                    raise PackageArtifactError("INVALID_PACKAGE_MANIFEST", "archive must contain exactly one root file manifest")
                manifest_bytes = read_bounded_zip_member(
                    archive,
                    files[PACKAGE_FILE_MANIFEST],
                    PACKAGE_ZIP_POLICY,
                    byte_limit=PACKAGE_ZIP_POLICY.max_metadata_bytes,
                )
                try:
                    manifest_value = parse_canonical_json_bytes(manifest_bytes)
                except StableJsonError as exc:
                    raise PackageArtifactError("INVALID_PACKAGE_MANIFEST", f"file manifest JSON is invalid ({exc.code})") from exc
                entries = _package_file_manifest(manifest_value, manifest_bytes)
                expected = {entry.path: entry for entry in entries}
                actual_names = set(files) - {PACKAGE_FILE_MANIFEST}
                missing, extra = sorted(set(expected) - actual_names), sorted(actual_names - set(expected))
                if missing:
                    raise PackageArtifactError("PACKAGE_FILE_MISSING", f"package files declared by the manifest are missing: {missing}")
                if extra:
                    raise PackageArtifactError("UNREGISTERED_PACKAGE_FILE", f"package contains files absent from the manifest: {extra}")
                spec_bytes: bytes | None = None
                preference_bytes: bytes | None = None
                for name, entry in expected.items():
                    info = files[name]
                    if info.file_size != entry.size_bytes:
                        raise PackageArtifactError("PACKAGE_FILE_SIZE_MISMATCH", f"declared ZIP size mismatch for {name!r}")
                    digest = hashlib.sha256()
                    total = 0
                    chunks: list[bytes] | None = [] if name in {"spec_package.json", "execution_preferences.json"} else None
                    for chunk in iter_bounded_zip_member(archive, info, PACKAGE_ZIP_POLICY):
                        total += len(chunk)
                        digest.update(chunk)
                        if chunks is not None:
                            if total > PACKAGE_ZIP_POLICY.max_metadata_bytes:
                                raise PackageArtifactError("ZIP_MEMBER_LIMIT_EXCEEDED", f"{name} exceeds the metadata limit")
                            chunks.append(chunk)
                    if total != entry.size_bytes:
                        raise PackageArtifactError("PACKAGE_FILE_SIZE_MISMATCH", f"size mismatch for {name!r}")
                    if digest.hexdigest() != entry.sha256:
                        raise PackageArtifactError("PACKAGE_FILE_SHA256_MISMATCH", f"SHA-256 mismatch for {name!r}")
                    if chunks is not None:
                        if name == "spec_package.json":
                            spec_bytes = b"".join(chunks)
                        else:
                            preference_bytes = b"".join(chunks)
                if "spec_package.json" not in expected or "__init__.py" not in expected or spec_bytes is None:
                    raise PackageArtifactError("PACKAGE_REQUIRED_FILE_MISSING", "package requires spec_package.json and __init__.py")
                try:
                    manifest = validate_phase_b_manifest(parse_strict_json(spec_bytes))
                    if preference_bytes is not None:
                        manifest = attach_execution_preferences(manifest, parse_strict_json(preference_bytes))
                except (StableJsonError, ManifestContractError) as exc:
                    raise PackageArtifactError("INVALID_SPEC_PACKAGE_MANIFEST", f"embedded manifest is invalid ({getattr(exc, 'code', 'INVALID_SPEC_PACKAGE_MANIFEST')})") from exc
    except PackageArtifactError:
        raise
    except Exception as exc:
        raise PackageArtifactError("INVALID_PACKAGE_ARTIFACT", f"artifact is not a readable package ({type(exc).__name__})") from exc
    return VerifiedPackageArtifact(path.resolve(), package_identity, _sha256_bytes(manifest_bytes), entries, manifest)



def _raw_update_identity(path: Path) -> tuple[object, object]:
    try:
        with path.open("rb") as source:
            with ZipFile(source) as archive:
                files = preflight_bounded_zip(archive, PACKAGE_ZIP_POLICY)
                info = files["spec_package.json"]
                data = read_bounded_zip_member(archive, info, PACKAGE_ZIP_POLICY, byte_limit=PACKAGE_ZIP_POLICY.max_metadata_bytes)
                value = parse_strict_json(data)
    except Exception:
        return None, None
    if type(value) is not dict:
        return None, None
    return value.get("package_id"), value.get("package_version")


def _fixed_zip_info(path: str) -> ZipInfo:
    info = ZipInfo(path, date_time=(1980, 1, 1, 0, 0, 0))
    info.compress_type = ZIP_STORED
    info.create_system = 3
    info.external_attr = (stat.S_IFREG | 0o644) << 16
    return info


def build_ldospkg(source_directory: Path, output_path: Path) -> VerifiedPackageArtifact:
    """Build one deterministic local artifact from a reviewed source directory."""
    if not isinstance(source_directory, Path) or not isinstance(output_path, Path):
        raise TypeError("source_directory and output_path must be pathlib.Path values")
    if _is_link_or_junction(source_directory) or not source_directory.is_dir() or output_path.suffix.lower() != ".ldospkg" or output_path.exists() or output_path.is_symlink():
        raise PackageArtifactError("INVALID_PACKAGE_BUILD_REQUEST", "source must be a real directory and output a new .ldospkg")
    source_root = source_directory.resolve()
    source_files: list[tuple[str, bytes]] = []
    for candidate in source_root.rglob("*"):
        if _is_link_or_junction(candidate):
            raise PackageArtifactError("INVALID_PACKAGE_ENTRY_TYPE", "package source contains a link or junction")
        if candidate.is_dir():
            continue
        if not candidate.is_file():
            raise PackageArtifactError("INVALID_PACKAGE_ENTRY_TYPE", "package source contains a non-regular entry")
        relative = candidate.relative_to(source_root).as_posix()
        if "__pycache__" in PurePosixPath(relative).parts or candidate.suffix.casefold() in {".pyc", ".pyo"}:
            continue
        validate_package_relative_path(relative)
        if relative != PACKAGE_FILE_MANIFEST:
            source_files.append((relative, candidate.read_bytes()))
    source_files.sort(key=lambda item: item[0])
    _validate_path_set(tuple(path for path, _ in source_files))
    if not {"spec_package.json", "__init__.py"}.issubset({path for path, _ in source_files}):
        raise PackageArtifactError("PACKAGE_REQUIRED_FILE_MISSING", "package source requires spec_package.json and __init__.py")
    file_manifest = {
        "manifest_version": PACKAGE_MANIFEST_CONTRACT,
        "algorithm": "sha256",
        "files": [{"path": relative, "size_bytes": len(content), "sha256": _sha256_bytes(content)} for relative, content in source_files],
    }
    manifest_bytes = stable_json_bytes(file_manifest)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    temporary = output_path.with_name(f".{output_path.name}.{os.getpid()}.tmp")
    if temporary.exists() or temporary.is_symlink():
        raise PackageArtifactError("PACKAGE_BUILD_TEMP_EXISTS", "package build temporary path exists")
    try:
        with ZipFile(temporary, "x", compression=ZIP_STORED) as archive:
            archive.writestr(_fixed_zip_info(PACKAGE_FILE_MANIFEST), manifest_bytes)
            for relative, content in source_files:
                archive.writestr(_fixed_zip_info(relative), content)
        os.replace(temporary, output_path)
        return verify_ldospkg(output_path)
    except Exception:
        temporary.unlink(missing_ok=True)
        output_path.unlink(missing_ok=True)
        raise


def _installed_to_dict(value: InstalledPackage) -> dict[str, object]:
    return {
        "package_id": value.package_id,
        "package_version": value.package_version,
        "display_name": value.display_name,
        "package_identity": value.package_identity,
        "manifest_identity": value.manifest_identity,
        "artifact_path": str(value.artifact_path),
        "content_path": str(value.content_path),
        "workspace_path": str(value.workspace_path),
        "workspace_id": value.workspace_id,
        "integrity_status": value.integrity_status,
        "same_artifact_binding": value.same_artifact_binding,
    }


def _installed_from_dict(value: object) -> InstalledPackage:
    fields = {"package_id", "package_version", "display_name", "package_identity", "manifest_identity", "artifact_path", "content_path", "workspace_path", "workspace_id", "integrity_status", "same_artifact_binding"}
    if type(value) is not dict or set(value) != fields:
        raise PackageArtifactError("INVALID_REGISTRY", "installed package record has invalid fields")
    for key in ("package_id", "package_version", "display_name", "workspace_id"):
        if type(value[key]) is not str or not value[key]:
            raise PackageArtifactError("INVALID_REGISTRY", f"invalid {key}")
    for key in ("package_identity", "manifest_identity"):
        if type(value[key]) is not str or _SHA256_PATTERN.fullmatch(value[key]) is None:
            raise PackageArtifactError("INVALID_REGISTRY", f"invalid {key}")
    for key in ("artifact_path", "content_path", "workspace_path"):
        if type(value[key]) is not str or not value[key]:
            raise PackageArtifactError("INVALID_REGISTRY", f"invalid {key}")
    if value["integrity_status"] != "verified" or value["same_artifact_binding"] is not True:
        raise PackageArtifactError("INVALID_REGISTRY", "invalid integrity binding")
    return InstalledPackage(
        value["package_id"], value["package_version"], value["display_name"], value["package_identity"], value["manifest_identity"],
        Path(value["artifact_path"]), Path(value["content_path"]), Path(value["workspace_path"]), value["workspace_id"], value["integrity_status"], value["same_artifact_binding"],
    )


def _registry_payload(records: tuple[InstalledPackage, ...]) -> dict[str, object]:
    ordered = tuple(sorted(records, key=lambda item: item.package_id))
    return {"schema_version": REGISTRY_SCHEMA, "packages": [_installed_to_dict(item) for item in ordered]}


def _active_payload(record: InstalledPackage) -> dict[str, object]:
    return {
        "schema_version": ACTIVE_PACKAGE_SCHEMA,
        "package_id": record.package_id,
        "package_version": record.package_version,
        "package_identity": record.package_identity,
        "manifest_identity": record.manifest_identity,
        "workspace_id": record.workspace_id,
        "integrity_status": record.integrity_status,
        "same_artifact_binding": record.same_artifact_binding,
        "workspace_path": str(record.workspace_path),
    }


def _semver_parts(value: str) -> tuple[tuple[int, int, int], tuple[str, ...] | None]:
    if _SEMVER_PATTERN.fullmatch(value) is None:
        raise PackageArtifactError("PACKAGE_UPDATE_VERSION_NOT_NEWER", "package version is outside the accepted SemVer grammar")
    core, separator, prerelease = value.partition("-")
    numbers = tuple(int(item) for item in core.split("."))
    return (numbers[0], numbers[1], numbers[2]), None if not separator else tuple(prerelease.split("."))


def _compare_prerelease(left: tuple[str, ...] | None, right: tuple[str, ...] | None) -> int:
    if left is None and right is None:
        return 0
    if left is None:
        return 1
    if right is None:
        return -1
    for a, b in zip(left, right):
        if a == b:
            continue
        an, bn = a.isdigit(), b.isdigit()
        if an and bn:
            return 1 if int(a) > int(b) else -1
        if an != bn:
            return -1 if an else 1
        return 1 if a > b else -1
    return (len(left) > len(right)) - (len(left) < len(right))


def _semver_compare(left: str, right: str) -> int:
    lc, lp = _semver_parts(left)
    rc, rp = _semver_parts(right)
    if lc != rc:
        return 1 if lc > rc else -1
    return _compare_prerelease(lp, rp)


def _copy_file_verified(source: Path, target: Path) -> None:
    target.parent.mkdir(parents=True, exist_ok=True)
    if target.exists() or target.is_symlink():
        raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "migration target is not empty")
    with source.open("rb") as reader, target.open("xb") as writer:
        shutil.copyfileobj(reader, writer, 1024 * 1024)
        writer.flush()
        os.fsync(writer.fileno())
    if _sha256_file(source) != _sha256_file(target):
        raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "durable workspace copy verification failed")
    shutil.copystat(source, target, follow_symlinks=False)


def _app_input_entries(manager_root: Path, parent: Path) -> tuple[tuple[object, ...], ...]:
    """Preserve the whole user intake tree, including backups and empty folders."""
    ensure_contained(manager_root, parent, must_exist=True)
    if not parent.is_dir() or not (parent / "inputs").is_dir():
        raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "app inputs directory is missing or invalid")
    values = []
    # Adjacent user backups/notes are durable data, not additional input roles.
    # Existing containment, regular-file and before/after identity checks apply
    # to every entry; none is silently ignored, linked or discarded.
    pending = list(parent.iterdir())
    while pending:
        candidate = pending.pop()
        ensure_contained(manager_root, candidate, must_exist=True)
        relative = candidate.relative_to(parent).as_posix()
        if candidate.is_dir():
            values.append((relative, "directory"))
            pending.extend(candidate.iterdir())
        else:
            ensure_regular_file(manager_root, candidate)
            size = candidate.stat().st_size
            digest = _sha256_file(candidate)
            if candidate.stat().st_size != size:
                raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "app input changed while being copied")
            values.append((relative, "file", size, digest))
    return tuple(sorted(values))


def _app_input_sha(manager_root: Path, parent: Path) -> str:
    return hashlib.sha256(stable_json_bytes({"entries": _app_input_entries(manager_root, parent)})).hexdigest()


def _copy_app_inputs(manager_root: Path, source: Path, target: Path) -> str:
    entries = _app_input_entries(manager_root, source)
    before = hashlib.sha256(stable_json_bytes({"entries": entries})).hexdigest()
    ensure_contained(manager_root, target)
    target.mkdir(parents=True, exist_ok=False)
    for item in entries:
        relative, kind = item[:2]
        destination = target.joinpath(*PurePosixPath(relative).parts)
        if kind == "directory":
            destination.mkdir(parents=True, exist_ok=True)
        else:
            origin = source.joinpath(*PurePosixPath(relative).parts)
            ensure_regular_file(manager_root, origin)
            _copy_file_verified(origin, destination)
    if _app_input_sha(manager_root, source) != before or _app_input_sha(manager_root, target) != before:
        raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "app input copy identity differs")
    return before


def _ensure_no_residual_candidates(layout: WorkspaceLayout) -> None:
    """Clean up settled residual candidate directories or fail before staging."""
    with workspace_mutation_lock(layout):
        remaining = cleanup_residual_candidates(layout)
    if remaining:
        raise PackageArtifactError(
            "RESIDUAL_CANDIDATE_CLEANUP_BLOCKED",
            "residual candidate directory is still in use",
        )


def _durable_entries(layout: WorkspaceLayout) -> tuple[tuple[str, bytes], ...]:
    validate_workspace(layout)
    values: list[tuple[str, bytes]] = []
    for relative in DURABLE_WORKSPACE_DIRECTORIES:
        root = layout.root.joinpath(*PurePosixPath(relative).parts)
        if _is_link_or_junction(root) or not root.is_dir():
            raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", f"durable workspace directory is invalid: {relative}")
        for candidate in sorted(root.rglob("*"), key=lambda item: item.as_posix()):
            if _is_link_or_junction(candidate):
                raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "durable workspace contains a link or junction")
            if candidate.is_dir():
                continue
            if not candidate.is_file():
                raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "durable workspace contains a non-regular entry")
            if relative == "runs":
                run_relative = candidate.relative_to(root)
                run_root = root / run_relative.parts[0]
                if (run_root / "candidate").exists() or not (run_root / "settlement.json").is_file():
                    raise PackageArtifactError("PACKAGE_UPDATE_BLOCKED", "volatile or unsettled run cannot enter an update snapshot")
            values.append((candidate.relative_to(layout.root).as_posix(), candidate.read_bytes()))
    return tuple(values)


def _durable_sha(layout: WorkspaceLayout) -> str:
    digest = hashlib.sha256()
    for relative, data in _durable_entries(layout):
        path_bytes = relative.encode("utf-8")
        digest.update(len(path_bytes).to_bytes(8, "big")); digest.update(path_bytes)
        digest.update(len(data).to_bytes(8, "big")); digest.update(hashlib.sha256(data).digest())
    return digest.hexdigest()


def _migrate_durable(source: WorkspaceLayout, target: WorkspaceLayout) -> str:
    if not is_workspace_stable_idle(source):
        raise PackageArtifactError("PACKAGE_UPDATE_BLOCKED", "source workspace is not stable IDLE")
    before = _durable_sha(source)
    if _durable_entries(target):
        if _durable_sha(target) != before:
            raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "existing target workspace has different durable state")
        return before
    for relative in DURABLE_WORKSPACE_DIRECTORIES:
        source_root = source.root.joinpath(*PurePosixPath(relative).parts)
        target_root = target.root.joinpath(*PurePosixPath(relative).parts)
        for candidate in sorted(source_root.rglob("*"), key=lambda item: item.as_posix()):
            if candidate.is_dir():
                continue
            _copy_file_verified(candidate, target_root / candidate.relative_to(source_root))
    if _durable_sha(target) != before or not is_workspace_stable_idle(target):
        raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "migrated workspace identity or stable state differs")
    return before


STATE_COMPATIBILITY_REQUEST_SCHEMA = "phase-b-state-compatibility-request:v1"
STATE_COMPATIBILITY_RESULT_SCHEMA = "phase-b-state-compatibility-result:v1"
STATE_COMPATIBILITY_HOOK = "validate_state_compatibility_v1"


def _workspace_has_state(layout: WorkspaceLayout) -> bool:
    return any(path.is_file() for root in (layout.state_current, layout.state_backups) for path in root.rglob("*"))


def _verify_generate_once_continuity(layout: WorkspaceLayout) -> None:
    for root in (layout.outputs, layout.history, layout.runs):
        for path in root.rglob("*"):
            if _is_link_or_junction(path):
                raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "durable generate-once state contains an indirect path")
            if path.is_dir():
                continue
            if not path.is_file():
                raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "durable generate-once state contains a non-regular entry")
            with path.open("rb") as stream:
                while stream.read(1024 * 1024):
                    pass


@contextmanager
def _load_state_compatibility_hook(content_path: Path, package_identity: str) -> Iterator[object]:
    entrypoint = content_path / "__init__.py"
    if _is_link_or_junction(entrypoint) or not entrypoint.is_file():
        raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "new package compatibility entrypoint is missing or indirect")
    module_name = f"_ldos_state_compat_{package_identity}"
    spec = importlib.util.spec_from_file_location(module_name, entrypoint, submodule_search_locations=[str(content_path)])
    if spec is None or spec.loader is None:
        raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "new package compatibility entrypoint cannot be loaded")
    module = importlib.util.module_from_spec(spec)
    module_prefix = f"{module_name}."
    previous_modules = {
        name: value
        for name, value in sys.modules.items()
        if name == module_name or name.startswith(module_prefix)
    }
    for name in previous_modules:
        sys.modules.pop(name, None)
    sys.modules[module_name] = module
    previous_dont_write = sys.dont_write_bytecode
    sys.dont_write_bytecode = True
    try:
        try:
            spec.loader.exec_module(module)
        except Exception as exc:
            raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", f"new package compatibility entrypoint failed ({type(exc).__name__})") from exc
        hook = getattr(module, STATE_COMPATIBILITY_HOOK, None)
        if not callable(hook):
            raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "stateful update requires validate_state_compatibility_v1")
        yield hook
    finally:
        sys.dont_write_bytecode = previous_dont_write
        for name in tuple(sys.modules):
            if name == module_name or name.startswith(module_prefix):
                sys.modules.pop(name, None)
        sys.modules.update(previous_modules)


def _validate_workspace_semantics(
    source: WorkspaceLayout,
    target: WorkspaceLayout,
    *,
    old_version: str,
    new_manifest: PhaseBManifest,
    new_content_path: Path,
    new_package_identity: str,
) -> str:
    """Provider-0 proof that the new identity can read retained durable state."""

    if not is_workspace_stable_idle(source) or not is_workspace_stable_idle(target):
        raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "compatibility validation requires stable IDLE workspaces")
    source_before = _durable_sha(source)
    target_before = _durable_sha(target)
    if source_before != target_before:
        raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "migrated durable bytes differ before semantic validation")
    if new_manifest.lifecycle_mode == "generate_once":
        _verify_generate_once_continuity(target)
        result = {
            "schema_version": STATE_COMPATIBILITY_RESULT_SCHEMA,
            "compatible": True,
            "continuation": "FORMAL_OUTPUT_AND_HISTORY_READABLE",
        }
    elif not _workspace_has_state(target):
        result = {
            "schema_version": STATE_COMPATIBILITY_RESULT_SCHEMA,
            "compatible": True,
            "continuation": "EMPTY_STATE_READY_FOR_FIRST_BATCH",
        }
    else:
        request = {
            "schema_version": STATE_COMPATIBILITY_REQUEST_SCHEMA,
            "provider_call_budget": 0,
            "package_id": new_manifest.package_id,
            "old_package_version": old_version,
            "new_package_version": new_manifest.package_version,
            "lifecycle_mode": new_manifest.lifecycle_mode,
            "source_workspace": str(source.root),
            "staged_workspace": str(target.root),
        }
        try:
            with _load_state_compatibility_hook(new_content_path, new_package_identity) as hook:
                result = hook(request)
        except Exception as exc:
            if isinstance(exc, PackageArtifactError):
                raise
            raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", f"state compatibility hook failed ({type(exc).__name__})") from exc
        if type(result) is not dict or set(result) != {"schema_version", "compatible", "continuation"}:
            raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "state compatibility result fields are invalid")
        if result["schema_version"] != STATE_COMPATIBILITY_RESULT_SCHEMA or result["compatible"] is not True:
            raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "new identity rejected the retained durable state")
        if type(result["continuation"]) is not str or not result["continuation"]:
            raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "state compatibility continuation proof is invalid")
    if _durable_sha(source) != source_before or _durable_sha(target) != target_before:
        raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "compatibility validation modified durable state")
    result_bytes = stable_json_bytes(result)
    return f"PASS:{hashlib.sha256(result_bytes).hexdigest()}"


@contextmanager
def _manager_lifecycle_lock(manager: "PhaseBPackageManager"):
    path = manager.lifecycle_lock_path
    path.parent.mkdir(parents=True, exist_ok=True)
    if _is_link_or_junction(path.parent) or path.is_symlink():
        raise PackageArtifactError("PACKAGE_LIFECYCLE_RECOVERY_REQUIRED", "package lifecycle lock path is indirect")
    stream = path.open("a+b")
    locked = False
    try:
        if stream.seek(0, os.SEEK_END) == 0:
            stream.write(b"\0"); stream.flush(); os.fsync(stream.fileno())
        stream.seek(0)
        try:
            if os.name == "nt":
                import msvcrt
                msvcrt.locking(stream.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl
                fcntl.flock(stream.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
            locked = True
        except OSError as exc:
            raise PackageArtifactError("PACKAGE_LIFECYCLE_BUSY", "another process owns the package lifecycle lock") from exc
        yield
    finally:
        if locked:
            stream.seek(0)
            if os.name == "nt":
                import msvcrt
                msvcrt.locking(stream.fileno(), msvcrt.LK_UNLCK, 1)
            else:
                import fcntl
                fcntl.flock(stream.fileno(), fcntl.LOCK_UN)
        stream.close()


def _acquire_package_runtime_lease(manager: "PhaseBPackageManager") -> _RuntimeLease:
    path = manager.runtime_lock_path
    path.parent.mkdir(parents=True, exist_ok=True)
    if _is_link_or_junction(path.parent) or path.is_symlink():
        raise PackageArtifactError("PACKAGE_RUNTIME_BUSY", "package runtime claim path is indirect")
    stream = path.open("a+b")
    if stream.seek(0, os.SEEK_END) == 0:
        stream.write(b"\0"); stream.flush(); os.fsync(stream.fileno())
    stream.seek(0)
    try:
        if os.name == "nt":
            import msvcrt
            msvcrt.locking(stream.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl
            fcntl.flock(stream.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
    except OSError as exc:
        stream.close()
        raise PackageArtifactError(
            "PACKAGE_RUNTIME_BUSY",
            "a run or package lifecycle operation owns the active package binding",
        ) from exc
    return _RuntimeLease(stream)


@contextmanager
def _package_runtime_exclusion(manager: "PhaseBPackageManager"):
    lease = _acquire_package_runtime_lease(manager)
    try:
        yield
    finally:
        lease.close()


class RetainedWorkspaceChoice(PackageArtifactError):
    """Installation needs an explicit choice between distinct retained workspaces."""

    def __init__(self, workspace_ids: tuple[str, ...]):
        super().__init__("PACKAGE_INSTALL_RETAINED_WORKSPACE_AMBIGUOUS",
                         "multiple compatible retained workspaces contain different durable state")
        self.workspace_ids = workspace_ids


FRESH_WORKSPACE_PROOF = "PASS:FRESH_WORKSPACE"
UPDATE_MODE_CHANGED = "lifecycle mode changed"
UPDATE_INPUT_FOLDERS_CHANGED = "app input folder declarations changed"
STRUCTURAL_UPDATE_REASONS = frozenset({UPDATE_MODE_CHANGED, UPDATE_INPUT_FOLDERS_CHANGED})


def structural_update_reason(old: PhaseBManifest, new: PhaseBManifest, *, has_app_intake: bool) -> str | None:
    if old.lifecycle_mode != new.lifecycle_mode:
        return UPDATE_MODE_CHANGED
    if has_app_intake:
        new_names = {item.material_id: item.display_name for item in new.materials}
        # The scanner creates additional roles. Existing folders must keep their identity.
        if any(new_names.get(item.material_id) != item.display_name for item in old.materials):
            return UPDATE_INPUT_FOLDERS_CHANGED
    return None


class PhaseBPackageManager:
    """One registry, active pointer, package-bound workspaces, and durable lifecycle transaction."""

    def __init__(self, root: Path) -> None:
        if not isinstance(root, Path):
            raise TypeError("root must be a pathlib.Path")
        root.mkdir(parents=True, exist_ok=True)
        if _is_link_or_junction(root) or not root.is_dir():
            raise PackageArtifactError("INVALID_PACKAGE_MANAGER_ROOT", "manager root must be a real directory")
        self._bind_root(root)
        for directory in (self.packages_root, self.workspaces_root, self.reports_root, self.lifecycle_root):
            directory.mkdir(exist_ok=True)
            if _is_link_or_junction(directory):
                raise PackageArtifactError("INVALID_PACKAGE_MANAGER_ROOT", "manager directories must not be links or junctions")
        if not self.registry_path.exists():
            atomic_write_json(self.registry_path, _registry_payload(()), root=self.root)
        self.resume_pending_lifecycle()
        self._read_registry_raw()

    def _bind_root(self, root: Path) -> None:
        self.root = root.resolve()
        self.packages_root = self.root / "packages"
        self.workspaces_root = self.root / "workspaces"
        self.reports_root = self.root / "reports"
        self.lifecycle_root = self.root / ".package-lifecycle"
        self.registry_path = self.root / "registry.json"
        self.active_path = self.root / "active_package.json"
        self.lifecycle_path = self.root / "package_lifecycle_transaction.json"
        self.lifecycle_lock_path = self.root / ".package_lifecycle.lock"
        self.runtime_lock_path = self.root / ".package_runtime_claim.lock"
        self._resuming = False

    @classmethod
    def inspect_existing_root(cls, root: Path) -> tuple[InstalledPackage, ...]:
        """Read-only selection check; never initialize or repair the chosen root."""
        if not root.is_dir() or _is_link_or_junction(root):
            raise PackageArtifactError("INVALID_PACKAGE_MANAGER_ROOT", "请选择已有的保存位置文件夹。")
        manager = cls.__new__(cls)
        manager._bind_root(root)
        if manager.lifecycle_path.exists() or manager.lifecycle_path.is_symlink():
            raise PackageArtifactError("PACKAGE_LIFECYCLE_RECOVERY_REQUIRED", "所选工作区有未完成的功能安装或更新，请先处理。")
        records = manager._read_registry_raw()
        for record in records:
            manifest = manager.verify_installed(record)
            layout = WorkspaceLayout.at(record.workspace_path)
            validate_workspace(layout, _workspace_record(manifest, record.package_identity, record.workspace_id))
        active = manager._read_active_payload()
        if active is not None and not any(_active_payload(record) == active for record in records):
            raise PackageArtifactError("INVALID_ACTIVE_PACKAGE", "所选工作区当前功能与登记不符。")
        return records

    @classmethod
    @contextmanager
    def existing_root_exclusion(cls, root: Path):
        """Lock an existing root without attempting recovery or reading its registry."""
        if not root.exists():
            yield
            return
        if not root.is_dir() or _is_link_or_junction(root):
            raise PackageArtifactError("INVALID_PACKAGE_MANAGER_ROOT", "所选保存位置不是可直接访问的文件夹。")
        manager = cls.__new__(cls)
        manager._bind_root(root)
        with _manager_lifecycle_lock(manager), _package_runtime_exclusion(manager):
            yield

    @contextmanager
    def _lifecycle_entry(self):
        with _manager_lifecycle_lock(self):
            previous = self._resuming
            self._resuming = True
            try:
                self._resume_pending_lifecycle_locked()
                yield
            finally:
                self._resuming = previous

    def _read_registry_payload(self) -> dict[str, object]:
        try:
            value = read_stable_json(self.registry_path, root=self.root)
        except WorkspaceContractError as exc:
            raise PackageArtifactError("INVALID_REGISTRY", exc.detail) from exc
        if set(value) != {"schema_version", "packages"} or value["schema_version"] != REGISTRY_SCHEMA or type(value["packages"]) is not list:
            raise PackageArtifactError("INVALID_REGISTRY", "registry contract is invalid")
        records = tuple(_installed_from_dict(item) for item in value["packages"])
        if len({item.package_id for item in records}) != len(records):
            raise PackageArtifactError("INVALID_REGISTRY", "registry package ids repeat")
        if [item.package_id for item in records] != sorted(item.package_id for item in records):
            raise PackageArtifactError("INVALID_REGISTRY", "registry is not sorted")
        return value

    def _read_registry_raw(self) -> tuple[InstalledPackage, ...]:
        return tuple(_installed_from_dict(item) for item in self._read_registry_payload()["packages"])

    def _write_registry(self, records: tuple[InstalledPackage, ...]) -> None:
        atomic_write_json(self.registry_path, _registry_payload(records), root=self.root)

    def list_installed(self) -> tuple[InstalledPackage, ...]:
        with self._lifecycle_entry():
            return self._read_registry_raw()

    def _record_for(self, package_id: str) -> InstalledPackage:
        matches = tuple(item for item in self._read_registry_raw() if item.package_id == package_id)
        if len(matches) != 1:
            raise PackageArtifactError("PACKAGE_NOT_INSTALLED", f"package {package_id!r} is not installed")
        return matches[0]

    def verify_installed(self, record: InstalledPackage) -> PhaseBManifest:
        if not isinstance(record, InstalledPackage):
            raise TypeError("record must be an InstalledPackage")
        package_root = self.packages_root / record.package_id / record.package_version
        expected_artifact = package_root / "artifact.ldospkg"
        expected_content = package_root / "content"
        expected_workspace_id = f"ws-{record.package_id}-{record.package_identity[:16]}"
        expected_workspace = self.workspaces_root / expected_workspace_id
        if record.workspace_id != expected_workspace_id or record.integrity_status != "verified" or record.same_artifact_binding is not True:
            raise PackageArtifactError("INSTALLED_PACKAGE_IDENTITY_MISMATCH", "registry package/workspace integrity binding is invalid")
        actual = tuple(Path(os.path.abspath(value)) for value in (record.artifact_path, record.content_path, record.workspace_path))
        expected = tuple(Path(os.path.abspath(value)) for value in (expected_artifact, expected_content, expected_workspace))
        if actual != expected:
            raise PackageArtifactError("INSTALLED_PACKAGE_PATH_MISMATCH", "installed paths are not manager-derived")
        for directory in (package_root.parent, package_root, record.content_path):
            if _is_link_or_junction(directory):
                raise PackageArtifactError("INSTALLED_PACKAGE_CONTENT_INVALID", "installed package path contains a link or junction")
        artifact = verify_ldospkg(record.artifact_path)
        if artifact.package_identity != record.package_identity or artifact.manifest_identity != record.manifest_identity or artifact.manifest.package_id != record.package_id or artifact.manifest.package_version != record.package_version:
            raise PackageArtifactError("INSTALLED_PACKAGE_IDENTITY_MISMATCH", "installed artifact no longer matches registry")
        if _is_link_or_junction(record.content_path) or not record.content_path.is_dir():
            raise PackageArtifactError("INSTALLED_PACKAGE_CONTENT_INVALID", "installed content directory is missing or indirect")
        actual_paths: set[str] = set()
        for candidate in record.content_path.rglob("*"):
            if _is_link_or_junction(candidate):
                raise PackageArtifactError("INSTALLED_PACKAGE_CONTENT_INVALID", "installed content contains a link or junction")
            if candidate.is_dir():
                continue
            actual_paths.add(candidate.relative_to(record.content_path).as_posix())
        expected_paths = {PACKAGE_FILE_MANIFEST, *(item.path for item in artifact.files)}
        if actual_paths != expected_paths:
            raise PackageArtifactError("INSTALLED_PACKAGE_CONTENT_INVALID", "installed content file set differs from package")
        for item in artifact.files:
            candidate = record.content_path / PurePosixPath(item.path)
            if candidate.stat().st_size != item.size_bytes or _sha256_file(candidate) != item.sha256:
                raise PackageArtifactError("INSTALLED_PACKAGE_CONTENT_INVALID", f"installed content differs for {item.path!r}")
        if _sha256_file(record.content_path / PACKAGE_FILE_MANIFEST) != record.manifest_identity:
            raise PackageArtifactError("INSTALLED_PACKAGE_CONTENT_INVALID", "installed file manifest identity differs")
        return artifact.manifest

    def _install_files(self, artifact: VerifiedPackageArtifact, final_root: Path) -> None:
        temporary_root = final_root.parent / f".{final_root.name}.install-{uuid.uuid4().hex}"
        if final_root.exists() or final_root.is_symlink() or temporary_root.exists() or temporary_root.is_symlink():
            raise PackageArtifactError("PACKAGE_INSTALL_PATH_EXISTS", "package install path already exists")
        final_root.parent.mkdir(parents=True, exist_ok=True)
        if _is_link_or_junction(final_root.parent):
            raise PackageArtifactError("PACKAGE_INSTALL_PATH_INVALID", "package install parent is indirect")
        temporary_root.mkdir()
        artifact_copy, content_root = temporary_root / "artifact.ldospkg", temporary_root / "content"
        content_root.mkdir()
        try:
            shutil.copyfile(artifact.path, artifact_copy)
            if _sha256_file(artifact_copy) != artifact.package_identity:
                raise PackageArtifactError("PACKAGE_COPY_VERIFICATION_FAILED", "installed artifact copy changed")
            with artifact_copy.open("rb") as source:
                with ZipFile(source) as archive:
                    files = preflight_bounded_zip(archive, PACKAGE_ZIP_POLICY)
                    for relative in sorted(files):
                        info = files[relative]
                        destination = content_root.joinpath(*PurePosixPath(relative).parts)
                        destination.parent.mkdir(parents=True, exist_ok=True)
                        if _is_link_or_junction(destination.parent):
                            raise PackageArtifactError("PACKAGE_INSTALL_REPARSE_POINT", "installation destination contains a link or junction")
                        with destination.open("xb") as stream:
                            size_bytes, digest = copy_bounded_zip_member(archive, info, PACKAGE_ZIP_POLICY, stream)
                            stream.flush()
                            os.fsync(stream.fileno())
                        if size_bytes != info.file_size or _sha256_file(destination) != digest:
                            raise PackageArtifactError("PACKAGE_COPY_VERIFICATION_FAILED", f"installed content differs for {relative!r}")
            replace_directory(temporary_root, final_root)
        except Exception:
            if temporary_root.exists() and not _is_link_or_junction(temporary_root):
                shutil.rmtree(temporary_root)
            raise

    def _record_for_artifact(self, artifact: VerifiedPackageArtifact, final_root: Path, workspace: WorkspaceLayout) -> InstalledPackage:
        return InstalledPackage(
            artifact.manifest.package_id, artifact.manifest.package_version, artifact.manifest.display_name,
            artifact.package_identity, artifact.manifest_identity, (final_root / "artifact.ldospkg").resolve(),
            (final_root / "content").resolve(), workspace.root, workspace.root.name, "verified", True,
        )

    def _retained_workspace_for(
        self,
        manifest: PhaseBManifest,
        target: WorkspaceLayout,
        selected_id: str | None = None,
    ) -> WorkspaceLayout | None:
        candidates: list[WorkspaceLayout] = []
        for root in sorted(self.workspaces_root.iterdir(), key=lambda item: item.name):
            if root == target.root or _is_link_or_junction(root) or not root.is_dir():
                continue
            layout = WorkspaceLayout.at(root)
            try:
                record = read_stable_json(layout.workspace_record, root=layout.root)
            except WorkspaceContractError:
                continue
            if (
                record.get("package_id") != manifest.package_id
                or record.get("lifecycle_mode") != manifest.lifecycle_mode
            ):
                continue
            if not is_workspace_stable_idle(layout):
                raise PackageArtifactError(
                    "PACKAGE_INSTALL_RETAINED_WORKSPACE_BUSY",
                    "a compatible retained workspace is not stable IDLE",
                )
            candidates.append(layout)
        if selected_id is not None:
            selected = next((item for item in candidates if item.root.name == selected_id), None)
            if selected is None:
                raise PackageArtifactError("PACKAGE_INSTALL_RETAINED_WORKSPACE_MISSING", "chosen retained workspace is unavailable")
            return selected
        if not candidates:
            return None
        if len({_durable_sha(item) for item in candidates}) != 1:
            raise RetainedWorkspaceChoice(tuple(item.root.name for item in candidates))
        return candidates[0]

    def install(self, artifact_path: Path, *, retained_workspace_id: str | None = None) -> InstalledPackage:
        with self._lifecycle_entry(), _package_runtime_exclusion(self):
            artifact = verify_ldospkg(artifact_path)
            existing = self._read_registry_raw()
            if any(item.package_id == artifact.manifest.package_id for item in existing):
                raise PackageArtifactError("PACKAGE_ALREADY_INSTALLED", "Phase B permits one installed version per package_id")
            final_root = self.packages_root / artifact.manifest.package_id / artifact.manifest.package_version
            workspace_id = f"ws-{artifact.manifest.package_id}-{artifact.package_identity[:16]}"
            target = WorkspaceLayout.at(self.workspaces_root / workspace_id)
            workspace_preexisting = target.root.exists()
            if workspace_preexisting and retained_workspace_id is not None:
                raise PackageArtifactError("PACKAGE_INSTALL_RETAINED_WORKSPACE_MISSING", "target workspace appeared after selection")
            retained = (None if workspace_preexisting else
                        self._retained_workspace_for(artifact.manifest, target, retained_workspace_id))
            workspace = None
            files_installed = False
            report_path = None
            try:
                self._install_files(artifact, final_root)
                files_installed = True
                workspace = create_workspace(self.workspaces_root, artifact.manifest, artifact.package_identity)
                if retained is not None:
                    _migrate_durable(retained, workspace)
                    retained_record = read_stable_json(retained.workspace_record, root=retained.root)
                    _validate_workspace_semantics(
                        retained, workspace,
                        old_version=str(retained_record["package_version"]),
                        new_manifest=artifact.manifest,
                        new_content_path=final_root / "content",
                        new_package_identity=artifact.package_identity,
                    )
                record = self._record_for_artifact(artifact, final_root, workspace)
                self.verify_installed(record)
                report_path = self.reports_root / f"install-{record.package_identity}.json"
                atomic_write_json(report_path, {
                    "schema_version": INSTALL_REPORT_SCHEMA, "package_id": record.package_id, "package_version": record.package_version,
                    "package_identity": record.package_identity, "manifest_identity": record.manifest_identity, "workspace_id": record.workspace_id,
                    "integrity_status": record.integrity_status, "same_artifact_binding": True, "result": "INSTALLED",
                }, root=self.root)
                self._write_registry(existing + (record,))
                return record
            except Exception:
                if report_path is not None:
                    report_path.unlink(missing_ok=True)
                if files_installed and final_root.exists() and not _is_link_or_junction(final_root):
                    shutil.rmtree(final_root)
                if workspace is not None and not workspace_preexisting and workspace.root.exists() and not _is_link_or_junction(workspace.root):
                    shutil.rmtree(workspace.root)
                raise

    def _read_active_payload(self) -> dict[str, object] | None:
        if not self.active_path.exists() and not self.active_path.is_symlink():
            return None
        try:
            value = read_stable_json(self.active_path, root=self.root)
        except WorkspaceContractError as exc:
            raise PackageArtifactError("INVALID_ACTIVE_PACKAGE", exc.detail) from exc
        fields = {"schema_version", "package_id", "package_version", "package_identity", "manifest_identity", "workspace_id", "integrity_status", "same_artifact_binding", "workspace_path"}
        if set(value) != fields or value["schema_version"] != ACTIVE_PACKAGE_SCHEMA:
            raise PackageArtifactError("INVALID_ACTIVE_PACKAGE", "active package record is invalid")
        return value

    def _write_active_payload(self, value: dict[str, object] | None) -> None:
        if value is None:
            if self.active_path.is_symlink():
                raise PackageArtifactError("INVALID_ACTIVE_PACKAGE", "active package path is indirect")
            self.active_path.unlink(missing_ok=True)
        else:
            atomic_write_json(self.active_path, value, root=self.root)

    def _active_unchecked(self, *, acquire_runtime: bool = False) -> ActivePackage | None:
        value = self._read_active_payload()
        if value is None:
            return None
        record = self._record_for(str(value["package_id"]))
        if _active_payload(record) != value:
            raise PackageArtifactError("INVALID_ACTIVE_PACKAGE", "active package does not match registry")
        manifest = self.verify_installed(record)
        workspace = create_workspace(self.workspaces_root, manifest, record.package_identity)
        lease = _acquire_package_runtime_lease(self) if acquire_runtime else None
        try:
            return ActivePackage(record, manifest, workspace, lease)
        except Exception:
            if lease is not None:
                lease.close()
            raise

    def active(self) -> ActivePackage | None:
        with self._lifecycle_entry():
            return self._active_unchecked(acquire_runtime=True)

    def bound_workspace(self, package_id: str, workspace_id: str, package_identity: str) -> ActivePackage:
        """Claim an existing installed workspace without changing the UI's active package."""
        with self._lifecycle_entry():
            installed = self._record_for(package_id)
            if (installed.workspace_id, installed.package_identity) != (workspace_id, package_identity):
                raise PackageArtifactError("PACKAGE_IDENTITY_CHANGED", "绑定的累计工作区或安装版本已变化，请重新绑定。")
            manifest = self.verify_installed(installed)
            workspace = WorkspaceLayout.at(installed.workspace_path)
            validate_workspace(workspace)
            identity = read_stable_json(workspace.workspace_record, root=workspace.root)
            if identity.get("workspace_id") != workspace_id or identity.get("package_id") != package_id:
                raise PackageArtifactError("WORKSPACE_IDENTITY_INVALID", "绑定的累计工作区身份不符。")
            return ActivePackage(installed, manifest, workspace, _acquire_package_runtime_lease(self))

    def activate(self, package_id: str) -> ActivePackage:
        with self._lifecycle_entry(), _package_runtime_exclusion(self):
            target = self._record_for(package_id)
            manifest = self.verify_installed(target)
            workspace = create_workspace(self.workspaces_root, manifest, target.package_identity)
            current = self._active_unchecked()
            if current is not None and current.installed.package_id != package_id and not is_workspace_stable_idle(current.workspace):
                raise PackageArtifactError("PACKAGE_SWITCH_BLOCKED", "active workspace has a run, candidate, or unresolved recovery")
            if not is_workspace_stable_idle(workspace):
                raise PackageArtifactError("PACKAGE_SWITCH_BLOCKED", "target workspace is not stable IDLE")
            self._write_active_payload(_active_payload(target))
            active = self._active_unchecked()
            assert active is not None
            return active

    def ensure_default_active(self) -> ActivePackage | None:
        default_package_id: str | None = None
        with self._lifecycle_entry():
            current = self._active_unchecked()
            if current is not None:
                return current
            installed = self._read_registry_raw()
            if len(installed) == 1:
                default_package_id = installed[0].package_id
        return None if default_package_id is None else self.activate(default_package_id)

    def _relative_owned_path(self, path: Path) -> str:
        absolute = Path(os.path.abspath(path))
        try:
            relative = absolute.relative_to(self.root)
        except ValueError as exc:
            raise PackageArtifactError("PACKAGE_LIFECYCLE_RECOVERY_REQUIRED", "lifecycle path escapes manager root") from exc
        if not relative.parts:
            raise PackageArtifactError("PACKAGE_LIFECYCLE_RECOVERY_REQUIRED", "manager root cannot be lifecycle-owned")
        return relative.as_posix()

    def _owned_path(self, relative: str) -> Path:
        validate_package_relative_path(relative)
        path = self.root.joinpath(*PurePosixPath(relative).parts)
        try:
            path.resolve(strict=False).relative_to(self.root)
        except (OSError, ValueError) as exc:
            raise PackageArtifactError("PACKAGE_LIFECYCLE_RECOVERY_REQUIRED", "lifecycle owned path escapes manager root") from exc
        return path

    def _new_transaction(self, *, operation: str, operation_id: str, package_id: str, old_records: tuple[InstalledPackage, ...], new_records: tuple[InstalledPackage, ...], old_active: dict[str, object] | None, new_active: dict[str, object] | None, old_package_identity: str | None, new_package_identity: str | None, old_workspace_identity: str | None, new_workspace_identity: str | None, snapshot_sha: str | None, migration_status: str, validation_result: str, staging: list[str], cleanup: list[str], app_intake_migration: dict[str, object] | None = None) -> dict[str, object]:
        old_registry, new_registry = _registry_payload(old_records), _registry_payload(new_records)
        return {
            "schema_version": LIFECYCLE_SCHEMA,
            "operation": operation,
            "operation_id": operation_id,
            "package_id": package_id,
            "old_registry": old_registry,
            "old_registry_sha256": _json_payload_sha(old_registry),
            "new_registry": new_registry,
            "new_registry_sha256": _json_payload_sha(new_registry),
            "old_active": old_active,
            "old_active_sha256": _json_payload_sha(old_active),
            "new_active": new_active,
            "new_active_sha256": _json_payload_sha(new_active),
            "old_package_identity": old_package_identity,
            "new_package_identity": new_package_identity,
            "old_workspace_identity": old_workspace_identity,
            "new_workspace_identity": new_workspace_identity,
            "workspace_snapshot_sha256": snapshot_sha,
            "workspace_migration_status": migration_status,
            "workspace_validation_result": validation_result,
            "owned_staging_paths": sorted(staging),
            "owned_cleanup_paths": sorted(cleanup),
            "phase": "PREPARED",
            **({"app_intake_migration": app_intake_migration} if app_intake_migration is not None else {}),
        }

    def _validate_transaction(self, value: object) -> dict[str, object]:
        fields = {
            "schema_version", "operation", "operation_id", "package_id", "old_registry", "old_registry_sha256", "new_registry", "new_registry_sha256",
            "old_active", "old_active_sha256", "new_active", "new_active_sha256", "old_package_identity", "new_package_identity", "old_workspace_identity",
            "new_workspace_identity", "workspace_snapshot_sha256", "workspace_migration_status", "workspace_validation_result", "owned_staging_paths",
            "owned_cleanup_paths", "phase",
        }
        if type(value) is not dict or set(value) not in (fields, fields | {"app_intake_migration"}) or value["schema_version"] != LIFECYCLE_SCHEMA:
            raise PackageArtifactError("PACKAGE_LIFECYCLE_RECOVERY_REQUIRED", "lifecycle transaction fields are invalid")
        if value["operation"] not in LIFECYCLE_OPERATIONS or value["phase"] not in LIFECYCLE_PHASES or value["workspace_migration_status"] not in WORKSPACE_MIGRATION_STATUSES:
            raise PackageArtifactError("PACKAGE_LIFECYCLE_RECOVERY_REQUIRED", "lifecycle transaction enum is invalid")
        for payload, digest_key in (("old_registry", "old_registry_sha256"), ("new_registry", "new_registry_sha256"), ("old_active", "old_active_sha256"), ("new_active", "new_active_sha256")):
            if value[digest_key] != _json_payload_sha(value[payload]):
                raise PackageArtifactError("PACKAGE_LIFECYCLE_RECOVERY_REQUIRED", f"lifecycle {payload} identity differs")
        for key in ("owned_staging_paths", "owned_cleanup_paths"):
            if type(value[key]) is not list or any(type(item) is not str for item in value[key]) or value[key] != sorted(set(value[key])):
                raise PackageArtifactError("PACKAGE_LIFECYCLE_RECOVERY_REQUIRED", f"lifecycle {key} is invalid")
            for item in value[key]:
                self._owned_path(item)
        migration = value.get("app_intake_migration")
        if migration is not None:
            if (value["operation"] != "update" or type(migration) is not dict
                    or set(migration) != {"schema_version", "source", "target", "sha256"}
                    or migration["schema_version"] != "phase-b-app-intake-migration:v1"
                    or type(migration["sha256"]) is not str or not _SHA256_PATTERN.fullmatch(migration["sha256"])):
                raise PackageArtifactError("PACKAGE_LIFECYCLE_RECOVERY_REQUIRED", "app input migration record is invalid")
            for key, identity in (("source", "old_workspace_identity"), ("target", "new_workspace_identity")):
                workspace_id = value[identity]
                if (type(workspace_id) is not str or not re.fullmatch(r"ws-[A-Za-z0-9_-]+", workspace_id)
                        or migration[key] != f"user-workspaces/{workspace_id}"):
                    raise PackageArtifactError("PACKAGE_LIFECYCLE_RECOVERY_REQUIRED", "app input migration path differs from workspace identity")
                self._owned_path(migration[key])
            source = PurePosixPath(migration["source"])
            target = PurePosixPath(migration["target"])
            owned = value["owned_staging_paths"] + value["owned_cleanup_paths"]
            if (source == target or migration["target"] not in value["owned_staging_paths"]
                    or any(source == PurePosixPath(item) or PurePosixPath(item) in source.parents for item in owned)
                    or migration["target"] in value["owned_cleanup_paths"]):
                raise PackageArtifactError("PACKAGE_LIFECYCLE_RECOVERY_REQUIRED", "app input migration ownership is invalid")
        return value

    def _read_transaction(self) -> dict[str, object]:
        return self._validate_transaction(read_stable_json(self.lifecycle_path, root=self.root))

    def _write_transaction(self, value: dict[str, object]) -> None:
        atomic_write_json(self.lifecycle_path, self._validate_transaction(value), root=self.root)

    def _set_phase(self, value: dict[str, object], phase: str, *, migration_status: str | None = None, validation_result: str | None = None) -> None:
        value["phase"] = phase
        if migration_status is not None:
            value["workspace_migration_status"] = migration_status
        if validation_result is not None:
            value["workspace_validation_result"] = validation_result
        self._write_transaction(value)

    def _remove_paths(self, paths: list[str]) -> bool:
        complete = True
        for relative in paths:
            path = self._owned_path(relative)
            try:
                if path.is_symlink():
                    raise PackageArtifactError("PACKAGE_LIFECYCLE_RECOVERY_REQUIRED", "owned cleanup path is indirect")
                if path.is_dir():
                    def remove_readonly(function, filename, error):
                        if not isinstance(error[1], PermissionError):
                            raise error[1]
                        # Only this transaction's already-validated owned path.
                        os.chmod(filename, os.stat(filename).st_mode | stat.S_IWRITE | stat.S_IREAD)
                        function(filename)
                    shutil.rmtree(path, onerror=remove_readonly)
                elif path.exists():
                    os.chmod(path, path.stat().st_mode | stat.S_IWRITE | stat.S_IREAD)
                    path.unlink()
            except OSError:
                complete = False
        return complete

    def _lifecycle_report_path(self, transaction: dict[str, object]) -> Path:
        return self.reports_root / f"{transaction['operation']}-{transaction['operation_id']}.json"

    def _lifecycle_report_payload(self, transaction: dict[str, object]) -> dict[str, object]:
        if transaction["operation"] == "update":
            return {
                "schema_version": LIFECYCLE_REPORT_SCHEMA,
                "operation": "update",
                "operation_id": transaction["operation_id"],
                "package_id": transaction["package_id"],
                "old_package_identity": transaction["old_package_identity"],
                "new_package_identity": transaction["new_package_identity"],
                "old_workspace_identity": transaction["old_workspace_identity"],
                "new_workspace_identity": transaction["new_workspace_identity"],
                "workspace_snapshot_sha256": transaction["workspace_snapshot_sha256"],
                "workspace_migration_status": "VERIFIED",
                "result": "UPDATED",
            }
        return {
            "schema_version": LIFECYCLE_REPORT_SCHEMA,
            "operation": "uninstall",
            "operation_id": transaction["operation_id"],
            "package_id": transaction["package_id"],
            "old_package_identity": transaction["old_package_identity"],
            "retained_workspace_identity": transaction["old_workspace_identity"],
            "replacement_package_id": (
                None if transaction["new_active"] is None else transaction["new_active"]["package_id"]
            ),
            "user_data_retained": True,
            "result": "UNINSTALLED",
        }

    def _write_lifecycle_report(self, transaction: dict[str, object]) -> None:
        path = self._lifecycle_report_path(transaction)
        payload = self._lifecycle_report_payload(transaction)
        if path.exists() or path.is_symlink():
            if path.is_symlink() or read_stable_json(path, root=self.root) != payload:
                raise PackageArtifactError(
                    "PACKAGE_LIFECYCLE_RECOVERY_REQUIRED",
                    "lifecycle report conflicts with the recorded transaction",
                )
            return
        atomic_write_json(path, payload, root=self.root)

    def _complete_rollback_cleanup(self, transaction: dict[str, object]) -> None:
        """Restore the recorded old pair and retry owned cleanup idempotently.

        The dedicated phase is persisted before either formal pointer is
        rewritten.  A crash at any later instruction therefore resumes this
        method instead of interpreting the restored old pair as a malformed
        REGISTRY_REPLACED or ACTIVE_REPLACED transaction.
        """

        registry = self._read_registry_payload()
        active = self._read_active_payload()
        if registry not in (transaction["old_registry"], transaction["new_registry"]) or active not in (
            transaction["old_active"], transaction["new_active"]
        ):
            raise PackageArtifactError(
                "PACKAGE_LIFECYCLE_RECOVERY_REQUIRED",
                "rollback cleanup contains an unrecorded registry or active value",
            )
        old_records = tuple(_installed_from_dict(item) for item in transaction["old_registry"]["packages"])
        self._write_registry(old_records)
        self._write_active_payload(transaction["old_active"])
        if self._read_registry_payload() != transaction["old_registry"] or self._read_active_payload() != transaction["old_active"]:
            raise PackageArtifactError(
                "PACKAGE_LIFECYCLE_RECOVERY_REQUIRED",
                "rollback cleanup could not restore the recorded complete old pair",
            )
        report_path = self._lifecycle_report_path(transaction)
        if report_path.is_symlink():
            raise PackageArtifactError(
                "PACKAGE_LIFECYCLE_RECOVERY_REQUIRED",
                "rollback report path is indirect",
            )
        try:
            report_path.unlink(missing_ok=True)
        except OSError as error:
            raise PackageArtifactError(
                "PACKAGE_LIFECYCLE_RECOVERY_REQUIRED",
                "rollback restored the old pair but its report still requires cleanup",
            ) from error
        migration = transaction.get("app_intake_migration")
        if migration is not None:
            target = self._owned_path(migration["target"])
            if target.exists() or target.is_symlink():
                try:
                    unchanged = _app_input_sha(self.root, target) == migration["sha256"]
                except (OSError, WorkspaceContractError, PackageArtifactError):
                    unchanged = False
                if not unchanged:
                    raise PackageArtifactError("PACKAGE_LIFECYCLE_RECOVERY_REQUIRED", "new app inputs changed after migration; retained for recovery")
        if not self._remove_paths(transaction["owned_staging_paths"]):
            raise PackageArtifactError(
                "PACKAGE_LIFECYCLE_RECOVERY_REQUIRED",
                "rollback restored the old pair but owned new paths still require cleanup",
            )
        try:
            self.lifecycle_path.unlink(missing_ok=True)
        except OSError as error:
            raise PackageArtifactError(
                "PACKAGE_LIFECYCLE_RECOVERY_REQUIRED",
                "rollback cleanup completed but the lifecycle transaction is still retained",
            ) from error

    def _restore_old(self, transaction: dict[str, object]) -> None:
        if transaction["phase"] != "ROLLBACK_CLEANUP_PENDING":
            self._set_phase(transaction, "ROLLBACK_CLEANUP_PENDING")
        self._complete_rollback_cleanup(transaction)

    def _verify_new_pair(self, transaction: dict[str, object], *, require_old_pair: bool) -> None:
        if self._read_registry_payload() != transaction["new_registry"] or self._read_active_payload() != transaction["new_active"]:
            raise PackageArtifactError("PACKAGE_LIFECYCLE_RECOVERY_REQUIRED", "disk state does not match the recorded complete new pair")
        migration = transaction.get("app_intake_migration")
        if migration is not None and require_old_pair:
            for key in ("source", "target"):
                if _app_input_sha(self.root, self._owned_path(migration[key])) != migration["sha256"]:
                    raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "app inputs changed during upgrade")
        records = tuple(_installed_from_dict(item) for item in transaction["new_registry"]["packages"])
        for record in records:
            self.verify_installed(record)
        active_payload = transaction["new_active"]
        if active_payload is not None:
            active = self._active_unchecked()
            if active is not None:
                active.release_runtime_claim()
        if transaction["operation"] == "update":
            target = tuple(item for item in records if item.package_id == transaction["package_id"])
            if len(target) != 1:
                raise PackageArtifactError("PACKAGE_LIFECYCLE_RECOVERY_REQUIRED", "updated package identity is missing from the new pair")
            manifest = self.verify_installed(target[0])
            workspace = create_workspace(self.workspaces_root, manifest, target[0].package_identity)
            if not is_workspace_stable_idle(workspace) or _durable_sha(workspace) != transaction["workspace_snapshot_sha256"]:
                raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "updated workspace cannot continue recorded durable state")
            if require_old_pair and transaction["workspace_validation_result"] == FRESH_WORKSPACE_PROOF:
                intake = self.root / "user-workspaces" / target[0].workspace_id
                if _durable_entries(workspace) or migration is not None or intake.exists() or intake.is_symlink():
                    raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "fresh workspace or intake is not empty")
            elif require_old_pair:
                old_records = tuple(_installed_from_dict(item) for item in transaction["old_registry"]["packages"])
                old_target = tuple(item for item in old_records if item.package_id == transaction["package_id"])
                if len(old_target) != 1:
                    raise PackageArtifactError("PACKAGE_LIFECYCLE_RECOVERY_REQUIRED", "updated package identity is missing from the old pair")
                old_manifest = self.verify_installed(old_target[0])
                old_workspace = create_workspace(self.workspaces_root, old_manifest, old_target[0].package_identity)
                validation_result = _validate_workspace_semantics(
                    old_workspace, workspace,
                    old_version=old_target[0].package_version,
                    new_manifest=manifest,
                    new_content_path=target[0].content_path,
                    new_package_identity=target[0].package_identity,
                )
                if validation_result != transaction["workspace_validation_result"]:
                    raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "semantic compatibility proof differs after formal switch")
            elif (
                transaction["workspace_migration_status"] != "VERIFIED"
                or transaction["workspace_validation_result"] != "PASS"
            ):
                raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "persisted compatibility proof is incomplete")
        elif any(item.package_id == transaction["package_id"] for item in records):
            raise PackageArtifactError("PACKAGE_LIFECYCLE_RECOVERY_REQUIRED", "uninstalled package remains in new registry")

    def _complete_new(self, transaction: dict[str, object]) -> None:
        cleanup_only = transaction["phase"] in {"VERIFIED", "CLEANUP_PENDING"}
        try:
            self._verify_new_pair(transaction, require_old_pair=not cleanup_only)
        except WorkspaceContractError as error:
            code = (
                "PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE"
                if transaction["operation"] == "update"
                else "PACKAGE_LIFECYCLE_RECOVERY_REQUIRED"
            )
            raise PackageArtifactError(
                code,
                "recorded new workspace evidence is missing or invalid",
            ) from error
        self._write_lifecycle_report(transaction)
        if not cleanup_only:
            self._set_phase(
                transaction,
                "VERIFIED",
                migration_status=("VERIFIED" if transaction["operation"] == "update" else "NOT_REQUIRED"),
                validation_result="PASS",
            )
        if transaction["owned_cleanup_paths"] and not self._remove_paths(transaction["owned_cleanup_paths"]):
            self._set_phase(transaction, "CLEANUP_PENDING")
            return
        retained: set[str] = set()
        if transaction["operation"] == "update":
            records = tuple(_installed_from_dict(item) for item in transaction["new_registry"]["packages"])
            target = next(item for item in records if item.package_id == transaction["package_id"])
            retained = {
                self._relative_owned_path(target.artifact_path.parent),
                self._relative_owned_path(target.workspace_path),
            }
        migration = transaction.get("app_intake_migration")
        if migration is not None:
            retained.add(migration["target"])
        staging_only = [item for item in transaction["owned_staging_paths"] if item not in retained]
        if staging_only and not self._remove_paths(staging_only):
            self._set_phase(transaction, "CLEANUP_PENDING")
            return
        self.lifecycle_path.unlink(missing_ok=True)

    def _rollback_only_if_preverified(self, transaction: dict[str, object]) -> None:
        """Rollback validation failures, never a cleanup-only restart after old bytes may be gone."""

        if not self.lifecycle_path.exists():
            return
        current = self._read_transaction()
        if current["phase"] in {"REGISTRY_REPLACED", "ACTIVE_REPLACED"}:
            self._restore_old(current)

    def _resume_pending_lifecycle_locked(self) -> None:
        if not self.lifecycle_path.exists() and not self.lifecycle_path.is_symlink():
            return
        transaction = self._read_transaction()
        registry = self._read_registry_payload()
        active = self._read_active_payload()
        new_pair = registry == transaction["new_registry"] and active == transaction["new_active"]
        if transaction["phase"] == "ROLLBACK_CLEANUP_PENDING":
            self._complete_rollback_cleanup(transaction)
            return
        if transaction["phase"] == "PREPARED":
            registry_known = registry in (transaction["old_registry"], transaction["new_registry"])
            active_known = active in (transaction["old_active"], transaction["new_active"])
            if registry_known and active_known:
                self._restore_old(transaction)
            else:
                raise PackageArtifactError(
                    "PACKAGE_LIFECYCLE_RECOVERY_REQUIRED",
                    "PREPARED transaction contains an unrecorded registry or active value",
                )
            return
        if transaction["phase"] == "REGISTRY_REPLACED":
            if registry != transaction["new_registry"]:
                raise PackageArtifactError("PACKAGE_LIFECYCLE_RECOVERY_REQUIRED", "registry replacement phase does not match recorded registry")
            if active == transaction["old_active"]:
                self._write_active_payload(transaction["new_active"])
                self._set_phase(transaction, "ACTIVE_REPLACED")
            elif active != transaction["new_active"]:
                raise PackageArtifactError("PACKAGE_LIFECYCLE_RECOVERY_REQUIRED", "active pointer is not a recorded pair")
            try:
                self._complete_new(transaction)
            except PackageArtifactError:
                self._rollback_only_if_preverified(transaction)
                raise
            return
        if transaction["phase"] == "ACTIVE_REPLACED":
            if not new_pair:
                raise PackageArtifactError("PACKAGE_LIFECYCLE_RECOVERY_REQUIRED", "post-active phase does not match the recorded new pair")
            try:
                self._complete_new(transaction)
            except PackageArtifactError:
                self._rollback_only_if_preverified(transaction)
                raise
            return
        if transaction["phase"] in {"VERIFIED", "CLEANUP_PENDING"}:
            if not new_pair:
                raise PackageArtifactError("PACKAGE_LIFECYCLE_RECOVERY_REQUIRED", "cleanup phase does not match the recorded complete new pair")
            self._complete_new(transaction)

    def resume_pending_lifecycle(self) -> None:
        if self._resuming:
            return
        with _manager_lifecycle_lock(self):
            self._resuming = True
            try:
                self._resume_pending_lifecycle_locked()
            finally:
                self._resuming = False

    def _require_no_open_files(self, directory: Path) -> None:
        """Clearing is all or nothing: a file held by Excel or WPS is reported before anything changes."""
        for path in regular_tree_files(self.root, directory):
            if os.access(path, os.W_OK):
                try:
                    path.open("r+b").close()
                except PermissionError as error:
                    raise PackageArtifactError("WORKSPACE_FILE_IN_USE", path.name) from error

    def _discard_directory(self, directory: Path) -> None:
        """Move out in one step, then delete; on failure the directory stays whole where the user sees it."""
        moved = self.lifecycle_root / f"cleared-{uuid.uuid4().hex}"
        try:
            replace_directory(directory, moved)
        except OSError:
            return
        self._remove_paths([self._relative_owned_path(moved)])

    def update(self, artifact_path: Path, *, preserve_app_intake: bool = False,
               fresh_start_for: str | None = None, clear_original: bool = False) -> InstalledPackage:
        """Atomically install a strictly newer same-id artifact and migrate durable state.

        A structurally changed version starts empty (``fresh_start_for``). The original
        workspace is kept beside it, or deleted after the switch with ``clear_original``.
        """
        if type(preserve_app_intake) is not bool:
            raise TypeError("preserve_app_intake must be bool")
        if type(clear_original) is not bool or clear_original and fresh_start_for is None:
            raise TypeError("clear_original must be bool and needs a confirmed fresh start")
        with self._lifecycle_entry(), _package_runtime_exclusion(self):
            operation_root: Path | None = None
            try:
                try:
                    artifact = verify_ldospkg(artifact_path)
                except PackageArtifactError as error:
                    if error.code == "INVALID_SPEC_PACKAGE_MANIFEST":
                        raw_package_id, raw_version = _raw_update_identity(artifact_path)
                        installed_ids = {item.package_id for item in self._read_registry_raw()}
                        if type(raw_package_id) is str and raw_package_id not in installed_ids:
                            raise PackageArtifactError(
                                "PACKAGE_UPDATE_ID_MISMATCH",
                                "update package_id is not installed",
                            ) from error
                        if type(raw_version) is str and _SEMVER_PATTERN.fullmatch(raw_version) is None:
                            raise PackageArtifactError(
                                "PACKAGE_UPDATE_VERSION_NOT_NEWER",
                                "package version is outside the accepted SemVer grammar",
                            ) from error
                    raise
                old_records = self._read_registry_raw()
                matches = tuple(item for item in old_records if item.package_id == artifact.manifest.package_id)
                if len(matches) != 1:
                    raise PackageArtifactError("PACKAGE_UPDATE_ID_MISMATCH", "update package_id is not installed")
                old = matches[0]
                if artifact.package_identity == old.package_identity or _semver_compare(artifact.manifest.package_version, old.package_version) <= 0:
                    raise PackageArtifactError("PACKAGE_UPDATE_VERSION_NOT_NEWER", "update version must be strictly newer")
                old_manifest = self.verify_installed(old)
                source_intake = self.root / "user-workspaces" / old.workspace_id
                structural_reason = structural_update_reason(
                    old_manifest, artifact.manifest,
                    has_app_intake=preserve_app_intake and (source_intake.exists() or source_intake.is_symlink()),
                )
                fresh_start = fresh_start_for is not None
                if fresh_start and (fresh_start_for != old.package_identity or structural_reason is None):
                    raise PackageArtifactError("PACKAGE_UPDATE_FRESH_CONFIRMATION_STALE", "fresh installation confirmation has changed")
                if structural_reason is not None and not fresh_start:
                    raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", structural_reason)
                old_workspace = create_workspace(self.workspaces_root, old_manifest, old.package_identity)
                if not is_workspace_stable_idle(old_workspace):
                    raise PackageArtifactError("PACKAGE_UPDATE_BLOCKED", "old package workspace is not stable IDLE")
                old_active = self._read_active_payload()
                current = self._active_unchecked()
                if current is not None and not is_workspace_stable_idle(current.workspace):
                    raise PackageArtifactError("PACKAGE_UPDATE_BLOCKED", "active workspace is not stable IDLE")
                original = tuple(path for path in (old_workspace.root, source_intake) if path.exists()) if clear_original else ()
                for path in original:
                    self._require_no_open_files(path)
                if not fresh_start:
                    _ensure_no_residual_candidates(old_workspace)
                if not fresh_start and current is not None and current.workspace.root != old_workspace.root:
                    with workspace_mutation_lock(current.workspace):
                        cleanup_residual_candidates(current.workspace)
                operation_id = uuid.uuid4().hex
                operation_root = self.lifecycle_root / operation_id
                staged_package_parent = operation_root / "packages" / artifact.manifest.package_id
                staged_workspace_parent = operation_root / "workspaces"
                operation_root.mkdir(parents=True)
                staged_final = staged_package_parent / artifact.manifest.package_version
                self._install_files(artifact, staged_final)
                staged_workspace = create_workspace(staged_workspace_parent, artifact.manifest, artifact.package_identity)
                if fresh_start:
                    snapshot_sha = _durable_sha(staged_workspace)
                    validation_result = FRESH_WORKSPACE_PROOF
                else:
                    snapshot_sha = _migrate_durable(old_workspace, staged_workspace)
                    validation_result = _validate_workspace_semantics(
                        old_workspace, staged_workspace,
                        old_version=old.package_version,
                        new_manifest=artifact.manifest,
                        new_content_path=staged_final / "content",
                        new_package_identity=artifact.package_identity,
                    )
                final_root = self.packages_root / artifact.manifest.package_id / artifact.manifest.package_version
                final_workspace = self.workspaces_root / staged_workspace.root.name
                if final_root.exists() or final_workspace.exists():
                    raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "new package or workspace identity already exists")
                intake_migration = None
                final_intake = self.root / "user-workspaces" / staged_workspace.root.name
                staged_intake = operation_root / "app-intake" / staged_workspace.root.name
                if fresh_start and (final_intake.exists() or final_intake.is_symlink()):
                    raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "fresh app input location already exists")
                if not fresh_start and preserve_app_intake and (source_intake.exists() or source_intake.is_symlink()):
                    ensure_contained(self.root, final_intake)
                    if final_intake.exists() or final_intake.is_symlink():
                        raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "new app input location already exists")
                    input_sha = _copy_app_inputs(self.root, source_intake, staged_intake)
                    intake_migration = {"schema_version": "phase-b-app-intake-migration:v1",
                                        "source": self._relative_owned_path(source_intake),
                                        "target": self._relative_owned_path(final_intake), "sha256": input_sha}
                new_record = InstalledPackage(
                    artifact.manifest.package_id, artifact.manifest.package_version, artifact.manifest.display_name,
                    artifact.package_identity, artifact.manifest_identity, (final_root / "artifact.ldospkg").resolve(),
                    (final_root / "content").resolve(), final_workspace.resolve(), staged_workspace.root.name, "verified", True,
                )
                new_records = tuple(new_record if item.package_id == old.package_id else item for item in old_records)
                new_active = _active_payload(new_record) if old_active is not None and old_active.get("package_id") == old.package_id else old_active
                transaction = self._new_transaction(
                    operation="update", operation_id=operation_id, package_id=old.package_id, old_records=old_records, new_records=new_records,
                    old_active=old_active, new_active=new_active, old_package_identity=old.package_identity, new_package_identity=new_record.package_identity,
                    old_workspace_identity=old.workspace_id, new_workspace_identity=new_record.workspace_id, snapshot_sha=snapshot_sha,
                    migration_status="STAGED", validation_result=validation_result, staging=[self._relative_owned_path(operation_root), self._relative_owned_path(final_root), self._relative_owned_path(final_workspace)],
                    cleanup=[self._relative_owned_path(old.artifact_path.parent)],
                    app_intake_migration=intake_migration,
                )
                if intake_migration is not None:
                    transaction["owned_staging_paths"] = sorted(transaction["owned_staging_paths"] + [intake_migration["target"]])
                self._write_transaction(transaction)
                final_root.parent.mkdir(parents=True, exist_ok=True)
                replace_directory(staged_final, final_root)
                replace_directory(staged_workspace.root, final_workspace)
                if intake_migration is not None:
                    if _app_input_sha(self.root, source_intake) != intake_migration["sha256"]:
                        raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "app inputs changed before activation")
                    ensure_contained(self.root, final_intake)
                    if final_intake.exists() or final_intake.is_symlink():
                        raise PackageArtifactError("PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE", "new app input location appeared during migration")
                    final_intake.parent.mkdir(parents=True, exist_ok=True)
                    replace_directory(staged_intake, final_intake)
                self._write_registry(new_records)
                self._set_phase(transaction, "REGISTRY_REPLACED")
                self._write_active_payload(new_active)
                self._set_phase(transaction, "ACTIVE_REPLACED")
                self._complete_new(transaction)
                for path in original:
                    self._discard_directory(path)
                return new_record
            except Exception as error:
                if self.lifecycle_path.exists() and not self.lifecycle_path.is_symlink():
                    transaction = self._read_transaction()
                    if transaction["phase"] in {"PREPARED", "REGISTRY_REPLACED", "ACTIVE_REPLACED"}:
                        try:
                            self._restore_old(transaction)
                        except Exception as rollback_error:
                            raise PackageArtifactError(
                                "PACKAGE_LIFECYCLE_RECOVERY_REQUIRED",
                                "update failed and rollback could not close all owned paths",
                            ) from rollback_error
                elif operation_root is not None and not self._remove_paths([self._relative_owned_path(operation_root)]):
                    raise PackageArtifactError(
                        "PACKAGE_LIFECYCLE_RECOVERY_REQUIRED",
                        "update failed before transaction persistence and owned staging still requires cleanup",
                    ) from error
                raise error

    def uninstall(self, package_id: str, *, confirm_preserve_data: bool = False, replacement_package_id: str | None = None) -> None:
        """Remove owned package content while retaining the package-bound workspace."""
        if type(package_id) is not str or not package_id:
            raise TypeError("package_id must be a non-empty string")
        with self._lifecycle_entry(), _package_runtime_exclusion(self):
            try:
                old_records = self._read_registry_raw()
                matches = tuple(item for item in old_records if item.package_id == package_id)
                if len(matches) != 1:
                    raise PackageArtifactError("PACKAGE_NOT_INSTALLED", f"package {package_id!r} is not installed")
                target = matches[0]
                manifest = self.verify_installed(target)
                workspace = create_workspace(self.workspaces_root, manifest, target.package_identity)
                if not is_workspace_stable_idle(workspace):
                    raise PackageArtifactError("PACKAGE_UNINSTALL_BLOCKED", "package workspace is not stable IDLE")
                old_active = self._read_active_payload()
                target_active = old_active is not None and old_active.get("package_id") == package_id
                remaining = tuple(item for item in old_records if item.package_id != package_id)
                new_active = old_active
                replacement_workspace: WorkspaceLayout | None = None
                if target_active:
                    if not confirm_preserve_data:
                        raise PackageArtifactError("PACKAGE_UNINSTALL_CONFIRMATION_REQUIRED", "confirm uninstall with retained user data")
                    if remaining:
                        replacement = tuple(item for item in remaining if item.package_id == replacement_package_id)
                        if len(replacement) != 1:
                            raise PackageArtifactError("PACKAGE_UNINSTALL_CONFIRMATION_REQUIRED", "select one installed replacement package")
                        replacement_manifest = self.verify_installed(replacement[0])
                        replacement_workspace = create_workspace(self.workspaces_root, replacement_manifest, replacement[0].package_identity)
                        if not is_workspace_stable_idle(replacement_workspace):
                            raise PackageArtifactError("PACKAGE_UNINSTALL_BLOCKED", "replacement workspace is not stable IDLE")
                        new_active = _active_payload(replacement[0])
                    else:
                        if replacement_package_id is not None:
                            raise PackageArtifactError("PACKAGE_UNINSTALL_CONFIRMATION_REQUIRED", "no replacement exists")
                        new_active = None
                elif replacement_package_id is not None:
                    raise PackageArtifactError("PACKAGE_UNINSTALL_CONFIRMATION_REQUIRED", "replacement is only valid for the active target")
                _ensure_no_residual_candidates(workspace)
                if replacement_workspace is not None and replacement_workspace.root != workspace.root:
                    with workspace_mutation_lock(replacement_workspace):
                        cleanup_residual_candidates(replacement_workspace)
                operation_id = uuid.uuid4().hex
                operation_root = self.lifecycle_root / operation_id
                operation_root.mkdir(parents=True)
                transaction = self._new_transaction(
                    operation="uninstall", operation_id=operation_id, package_id=package_id, old_records=old_records, new_records=remaining,
                    old_active=old_active, new_active=new_active, old_package_identity=target.package_identity, new_package_identity=None,
                    old_workspace_identity=target.workspace_id, new_workspace_identity=None if new_active is None else str(new_active["workspace_id"]),
                    snapshot_sha=_durable_sha(workspace), migration_status="NOT_REQUIRED", validation_result="STAGED",
                    staging=[self._relative_owned_path(operation_root)], cleanup=[self._relative_owned_path(target.artifact_path.parent)],
                )
                self._write_transaction(transaction)
                self._write_registry(remaining)
                self._set_phase(transaction, "REGISTRY_REPLACED")
                self._write_active_payload(new_active)
                self._set_phase(transaction, "ACTIVE_REPLACED")
                self._complete_new(transaction)
            except Exception as error:
                if self.lifecycle_path.exists() and not self.lifecycle_path.is_symlink():
                    transaction = self._read_transaction()
                    if transaction["phase"] in {"PREPARED", "REGISTRY_REPLACED", "ACTIVE_REPLACED"}:
                        try:
                            self._restore_old(transaction)
                        except Exception as rollback_error:
                            raise PackageArtifactError(
                                "PACKAGE_LIFECYCLE_RECOVERY_REQUIRED",
                                "uninstall failed and rollback could not close all owned paths",
                            ) from rollback_error
                raise error
