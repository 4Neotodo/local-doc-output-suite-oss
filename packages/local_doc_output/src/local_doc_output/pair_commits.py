"""Test-only pair commit; not the Frozen SC1 D4 publication_commit_record."""

from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
from dataclasses import dataclass
from datetime import date
from enum import Enum
from pathlib import Path, PurePosixPath, PureWindowsPath

from openpyxl import load_workbook

from .candidate_outputs import CandidateDocument
from .offline_runs import (
    OFFLINE_RUN_EVIDENCE_SCHEMA_VERSION,
    OfflineRunEvidence,
    OfflineRunResult,
)


OFFLINE_PAIR_COMMIT_SCHEMA_VERSION = "offline-pair-commit:v1"
OFFLINE_PAIR_COMMIT_FILENAME = "offline_pair_commit.json"
OFFLINE_PAIR_COMMIT_TEMP_FILENAME = ".offline_pair_commit.json.tmp"
COMMITTED_RUN_EVIDENCE_FILENAME = "run_evidence.json"
_EXPECTED_ROLES = ("invoice", "packing-list")
_DIRECTORY_PREFIX = "offline-pair-"
_SHA256_RE = re.compile(r"[0-9a-f]{64}\Z")


class OfflinePairCommitStage(str, Enum):
    REQUEST_VALIDATION = "request-validation"
    RUN_BINDING_VERIFICATION = "run-binding-verification"
    STAGING = "staging"
    COMMIT = "commit"
    PAIR_VERIFICATION = "pair-verification"


class OfflinePairCommitError(RuntimeError):
    def __init__(self, stage: OfflinePairCommitStage, reason: str) -> None:
        self.stage = stage
        super().__init__(f"offline pair commit failed during {stage.value}: {reason}")


@dataclass(frozen=True, slots=True)
class CommittedDocument:
    role: str
    filename: str
    sha256: str
    path: Path


@dataclass(frozen=True, slots=True)
class CommittedOfflinePair:
    committed_directory: Path
    evidence_path: Path
    documents: tuple[CommittedDocument, ...]
    commit_path: Path


def _fail(
    stage: OfflinePairCommitStage,
    reason: str,
    cause: Exception | None = None,
) -> None:
    error = OfflinePairCommitError(stage, reason)
    if cause is None:
        raise error
    raise error from cause


def _exists(path: Path) -> bool:
    return path.exists() or path.is_symlink()


def _sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        while chunk := stream.read(1024 * 1024):
            digest.update(chunk)
    return digest.hexdigest()


def _canonical_bytes(payload: dict[str, object]) -> bytes:
    text = json.dumps(
        payload,
        ensure_ascii=False,
        sort_keys=True,
        separators=(",", ":"),
    )
    return (text + "\n").encode("utf-8")


def _object(
    value: object,
    fields: frozenset[str],
    path: str,
) -> dict[str, object]:
    if type(value) is not dict:
        raise ValueError(f"{path} must be a plain object")
    if set(value) != set(fields):
        raise ValueError(f"{path} must contain exactly {sorted(fields)!r}")
    return value


def _filename(value: object, path: str) -> str:
    if not isinstance(value, str) or not value:
        raise ValueError(f"{path} must be a non-empty string")
    posix = PurePosixPath(value)
    windows = PureWindowsPath(value)
    if (
        value in (".", "..")
        or posix.is_absolute()
        or windows.is_absolute()
        or bool(windows.drive)
        or posix.name != value
        or windows.name != value
        or len(posix.parts) != 1
        or len(windows.parts) != 1
    ):
        raise ValueError(f"{path} must be one cross-platform file name")
    return value


def _sha256(value: object, path: str) -> str:
    if not isinstance(value, str) or _SHA256_RE.fullmatch(value) is None:
        raise ValueError(f"{path} must be a lowercase SHA-256 digest")
    return value


def _iso_date(value: object, path: str) -> date:
    if not isinstance(value, str):
        raise ValueError(f"{path} must be a string")
    parsed = date.fromisoformat(value)
    if parsed.isoformat() != value:
        raise ValueError(f"{path} must use canonical ISO form")
    return parsed


def _evidence_payload(evidence: OfflineRunEvidence) -> dict[str, object]:
    return {
        "schema_version": evidence.schema_version,
        "specification_package": {
            "package_id": evidence.package_descriptor.package_id,
            "package_version": evidence.package_descriptor.package_version,
        },
        "document_date": evidence.document_date.isoformat(),
        "sources": [
            {"source_name": item.source_name, "sha256": item.sha256}
            for item in evidence.source_files
        ],
        "candidates": [
            {
                "role": item.role,
                "relative_path": item.relative_path,
                "sha256": item.sha256,
            }
            for item in evidence.candidate_files
        ],
    }


def _validate_request(result: OfflineRunResult, commit_root: Path) -> Path:
    if not isinstance(result, OfflineRunResult):
        raise TypeError("result must be an OfflineRunResult")
    if not isinstance(commit_root, Path):
        raise TypeError("commit_root must be a pathlib.Path")
    if (
        commit_root.is_symlink()
        or not commit_root.exists()
        or not commit_root.is_dir()
    ):
        raise ValueError("commit_root must be an existing non-symlink directory")
    return commit_root.resolve()


def _bind_run(
    result: OfflineRunResult,
) -> tuple[Path, str, tuple[tuple[CandidateDocument, str], ...]]:
    evidence = result.evidence
    if (
        not isinstance(evidence, OfflineRunEvidence)
        or evidence.schema_version != OFFLINE_RUN_EVIDENCE_SCHEMA_VERSION
        or evidence.package_descriptor != result.package_descriptor
        or evidence.document_date != result.document_date
        or evidence.path.is_symlink()
    ):
        raise ValueError("result metadata does not match its evidence")

    evidence_path = evidence.path.resolve()
    if (
        evidence_path.name != COMMITTED_RUN_EVIDENCE_FILENAME
        or not evidence_path.is_file()
        or evidence_path.read_bytes() != _canonical_bytes(_evidence_payload(evidence))
    ):
        raise ValueError("run evidence bytes are invalid")
    evidence_sha256 = _sha256_file(evidence_path)

    candidate_directory = result.candidate_directory
    if (
        not isinstance(candidate_directory, Path)
        or candidate_directory.is_symlink()
        or candidate_directory.resolve()
        != (evidence_path.parent / "candidates").resolve()
        or type(result.candidate_documents) is not tuple
        or len(result.candidate_documents) != 2
        or type(evidence.candidate_files) is not tuple
        or len(evidence.candidate_files) != 2
    ):
        raise ValueError("candidate bindings are incomplete")

    bound: list[tuple[CandidateDocument, str]] = []
    names: set[str] = set()
    for index, role in enumerate(_EXPECTED_ROLES):
        document = result.candidate_documents[index]
        item_evidence = evidence.candidate_files[index]
        if (
            not isinstance(document, CandidateDocument)
            or document.role != role
            or item_evidence.role != role
            or document.path.is_symlink()
        ):
            raise ValueError("candidate role or type is invalid")
        name = _filename(document.filename, f"candidate[{index}].filename")
        expected_relative = (
            PurePosixPath("candidates") / PurePosixPath(name)
        ).as_posix()
        expected_sha256 = _sha256(
            item_evidence.sha256,
            f"candidate[{index}].sha256",
        )
        path = document.path.resolve()
        if (
            name in names
            or path.parent != candidate_directory.resolve()
            or path.name != name
            or path.suffix.lower() != ".xlsx"
            or not path.is_file()
            or path.stat().st_size == 0
            or item_evidence.relative_path != expected_relative
            or _sha256_file(path) != expected_sha256
        ):
            raise ValueError(f"candidate {role!r} no longer matches evidence")
        names.add(name)
        bound.append((CandidateDocument(role, name, path), expected_sha256))

    specs = tuple(
        (document.role, document.filename, sha256)
        for document, sha256 in bound
    )
    _verify_evidence_copy(
        evidence_path,
        package_id=result.package_descriptor.package_id,
        package_version=result.package_descriptor.package_version,
        document_date=result.document_date,
        specs=specs,
    )
    return evidence_path, evidence_sha256, tuple(bound)


def _copy(source: Path, target: Path, expected_sha256: str) -> None:
    before = _sha256_file(source)
    if before != expected_sha256:
        raise ValueError(f"source changed before copying '{source.name}'")
    digest = hashlib.sha256()
    with source.open("rb") as input_stream, target.open("xb") as output_stream:
        while chunk := input_stream.read(1024 * 1024):
            output_stream.write(chunk)
            digest.update(chunk)
        output_stream.flush()
        os.fsync(output_stream.fileno())
    if (
        digest.hexdigest() != expected_sha256
        or _sha256_file(source) != before
        or _sha256_file(target) != expected_sha256
    ):
        raise RuntimeError(f"copy verification failed for '{source.name}'")


def _open_workbook(path: Path) -> None:
    workbook = load_workbook(path, read_only=True, data_only=False)
    workbook.close()


def _write_commit(path: Path, temp_path: Path, payload: dict[str, object]) -> None:
    if _exists(path) or _exists(temp_path):
        raise FileExistsError("offline pair commit path already exists")
    data = _canonical_bytes(payload)
    created = False
    try:
        with temp_path.open("xb") as stream:
            created = True
            stream.write(data)
            stream.flush()
            os.fsync(stream.fileno())
        if temp_path.read_bytes() != data or _exists(path):
            raise RuntimeError("offline pair commit precondition changed")
        temp_path.replace(path)
        created = False
    except Exception:
        if created:
            try:
                temp_path.unlink(missing_ok=True)
            except OSError:
                pass
        raise


def commit_offline_run_pair(
    result: OfflineRunResult,
    commit_root: Path,
) -> CommittedOfflinePair:
    """Copy a verified pair, then establish one test-only commit gate."""

    try:
        root = _validate_request(result, commit_root)
    except Exception as exc:
        _fail(OfflinePairCommitStage.REQUEST_VALIDATION, "invalid request", exc)
    try:
        evidence_path, evidence_sha256, bound = _bind_run(result)
    except Exception as exc:
        _fail(
            OfflinePairCommitStage.RUN_BINDING_VERIFICATION,
            "run no longer matches its evidence",
            exc,
        )

    directory = root / f"{_DIRECTORY_PREFIX}{evidence_sha256}"
    if _exists(directory):
        _fail(
            OfflinePairCommitStage.REQUEST_VALIDATION,
            "deterministic committed directory already exists",
        )

    created = False
    try:
        directory.mkdir()
        created = True
        documents: list[CommittedDocument] = []
        for source_document, sha256 in bound:
            target = directory / source_document.filename
            _copy(source_document.path, target, sha256)
            _open_workbook(target)
            documents.append(
                CommittedDocument(
                    source_document.role,
                    source_document.filename,
                    sha256,
                    target.resolve(),
                )
            )

        committed_evidence = directory / COMMITTED_RUN_EVIDENCE_FILENAME
        _copy(evidence_path, committed_evidence, evidence_sha256)
        if committed_evidence.read_bytes() != evidence_path.read_bytes():
            raise RuntimeError("committed evidence is not byte-identical")

        documents_tuple = tuple(documents)
        staged_names = {
            COMMITTED_RUN_EVIDENCE_FILENAME,
            *(item.filename for item in documents_tuple),
        }
        if {item.name for item in directory.iterdir()} != staged_names:
            raise RuntimeError("pair staging set is not exact")

        commit_path = directory / OFFLINE_PAIR_COMMIT_FILENAME
        commit_temp_path = directory / OFFLINE_PAIR_COMMIT_TEMP_FILENAME
        commit_payload = {
            "schema_version": OFFLINE_PAIR_COMMIT_SCHEMA_VERSION,
            "specification_package": {
                "package_id": result.package_descriptor.package_id,
                "package_version": result.package_descriptor.package_version,
            },
            "document_date": result.document_date.isoformat(),
            "run_evidence": {
                "filename": COMMITTED_RUN_EVIDENCE_FILENAME,
                "sha256": evidence_sha256,
            },
            "documents": [
                {
                    "role": item.role,
                    "filename": item.filename,
                    "sha256": item.sha256,
                }
                for item in documents_tuple
            ],
        }
    except Exception as exc:
        if created:
            try:
                shutil.rmtree(directory)
            except OSError:
                pass
        _fail(OfflinePairCommitStage.STAGING, "could not stage committed pair", exc)

    try:
        _write_commit(commit_path, commit_temp_path, commit_payload)
        return verify_committed_offline_pair(directory)
    except Exception as exc:
        try:
            commit_path.unlink(missing_ok=True)
        except OSError:
            pass
        if created:
            try:
                shutil.rmtree(directory)
            except OSError:
                pass
        _fail(
            OfflinePairCommitStage.COMMIT,
            "could not establish and verify pair commit",
            exc,
        )


def _parse_commit(
    path: Path,
) -> tuple[
    str,
    str,
    date,
    str,
    tuple[tuple[str, str, str], ...],
]:
    try:
        value = json.loads(path.read_text(encoding="utf-8"))
    except Exception as exc:
        raise ValueError("commit record is not valid UTF-8 JSON") from exc
    commit = _object(
        value,
        frozenset(
            {
                "schema_version",
                "specification_package",
                "document_date",
                "run_evidence",
                "documents",
            }
        ),
        "$",
    )
    if (
        commit["schema_version"] != OFFLINE_PAIR_COMMIT_SCHEMA_VERSION
        or path.read_bytes() != _canonical_bytes(commit)
    ):
        raise ValueError("commit version or canonical encoding is invalid")

    package = _object(
        commit["specification_package"],
        frozenset({"package_id", "package_version"}),
        "$.specification_package",
    )
    package_id = package["package_id"]
    package_version = package["package_version"]
    if not isinstance(package_id, str) or not package_id:
        raise ValueError("$.specification_package.package_id is invalid")
    if not isinstance(package_version, str) or not package_version:
        raise ValueError("$.specification_package.package_version is invalid")

    evidence = _object(
        commit["run_evidence"],
        frozenset({"filename", "sha256"}),
        "$.run_evidence",
    )
    if evidence["filename"] != COMMITTED_RUN_EVIDENCE_FILENAME:
        raise ValueError("$.run_evidence.filename is invalid")
    evidence_sha256 = _sha256(evidence["sha256"], "$.run_evidence.sha256")

    documents = commit["documents"]
    if type(documents) is not list or len(documents) != 2:
        raise ValueError("$.documents must contain exactly two entries")
    specs: list[tuple[str, str, str]] = []
    names: set[str] = set()
    for index, role in enumerate(_EXPECTED_ROLES):
        item = _object(
            documents[index],
            frozenset({"role", "filename", "sha256"}),
            f"$.documents[{index}]",
        )
        name = _filename(item["filename"], f"$.documents[{index}].filename")
        if item["role"] != role or name in names:
            raise ValueError("$.documents role order or filenames are invalid")
        names.add(name)
        specs.append(
            (role, name, _sha256(item["sha256"], f"$.documents[{index}].sha256"))
        )
    return (
        package_id,
        package_version,
        _iso_date(commit["document_date"], "$.document_date"),
        evidence_sha256,
        tuple(specs),
    )


def _verify_evidence_copy(
    path: Path,
    *,
    package_id: str,
    package_version: str,
    document_date: date,
    specs: tuple[tuple[str, str, str], ...],
) -> None:
    try:
        value = json.loads(path.read_text(encoding="utf-8"))
    except Exception as exc:
        raise ValueError("run evidence is not valid UTF-8 JSON") from exc
    evidence = _object(
        value,
        frozenset(
            {
                "schema_version",
                "specification_package",
                "document_date",
                "sources",
                "candidates",
            }
        ),
        "run_evidence",
    )
    package = _object(
        evidence["specification_package"],
        frozenset({"package_id", "package_version"}),
        "run_evidence.specification_package",
    )
    if (
        evidence["schema_version"] != OFFLINE_RUN_EVIDENCE_SCHEMA_VERSION
        or evidence["document_date"] != document_date.isoformat()
        or package
        != {"package_id": package_id, "package_version": package_version}
        or path.read_bytes() != _canonical_bytes(evidence)
    ):
        raise ValueError("run evidence metadata or encoding is invalid")
    sources = evidence["sources"]
    if type(sources) is not list or not sources:
        raise ValueError("run evidence source set is empty")
    source_names: set[str] = set()
    for index, value in enumerate(sources):
        item = _object(
            value,
            frozenset({"source_name", "sha256"}),
            f"run_evidence.sources[{index}]",
        )
        source_name = _filename(
            item["source_name"],
            f"run_evidence.sources[{index}].source_name",
        )
        if source_name in source_names:
            raise ValueError("run evidence source names are duplicated")
        source_names.add(source_name)
        _sha256(
            item["sha256"],
            f"run_evidence.sources[{index}].sha256",
        )

    candidates = evidence["candidates"]
    if type(candidates) is not list or len(candidates) != 2:
        raise ValueError("run evidence candidate set is incomplete")
    for index, (role, name, sha256) in enumerate(specs):
        item = _object(
            candidates[index],
            frozenset({"role", "relative_path", "sha256"}),
            f"run_evidence.candidates[{index}]",
        )
        expected = {
            "role": role,
            "relative_path": (
                PurePosixPath("candidates") / PurePosixPath(name)
            ).as_posix(),
            "sha256": sha256,
        }
        if item != expected:
            raise ValueError("run evidence candidate binding is invalid")


def verify_committed_offline_pair(directory: Path) -> CommittedOfflinePair:
    """Verify the test-only commit gate, exact set, hashes, and openability."""

    try:
        if not isinstance(directory, Path):
            raise TypeError("directory must be a pathlib.Path")
        if directory.is_symlink():
            raise ValueError("directory must not be a symlink")
        directory = directory.resolve()
        if not directory.is_dir():
            raise ValueError("directory must exist")

        commit_path = directory / OFFLINE_PAIR_COMMIT_FILENAME
        temp_path = directory / OFFLINE_PAIR_COMMIT_TEMP_FILENAME
        if commit_path.is_symlink() or not commit_path.is_file() or _exists(temp_path):
            raise ValueError("commit gate is missing or incomplete")

        package_id, package_version, document_date, evidence_sha256, specs = (
            _parse_commit(commit_path)
        )
        if directory.name != f"{_DIRECTORY_PREFIX}{evidence_sha256}":
            raise ValueError("committed directory identity is invalid")

        committed_documents: list[CommittedDocument] = []
        for role, name, sha256 in specs:
            path = directory / name
            if (
                path.is_symlink()
                or not path.is_file()
                or path.stat().st_size == 0
                or _sha256_file(path) != sha256
            ):
                raise ValueError(f"committed {role!r} document is invalid")
            _open_workbook(path)
            committed_documents.append(CommittedDocument(role, name, sha256, path.resolve()))

        evidence_path = directory / COMMITTED_RUN_EVIDENCE_FILENAME
        if (
            evidence_path.is_symlink()
            or not evidence_path.is_file()
            or _sha256_file(evidence_path) != evidence_sha256
        ):
            raise ValueError("committed run evidence is invalid")
        _verify_evidence_copy(
            evidence_path,
            package_id=package_id,
            package_version=package_version,
            document_date=document_date,
            specs=specs,
        )

        documents = tuple(committed_documents)
        expected_names = {
            OFFLINE_PAIR_COMMIT_FILENAME,
            COMMITTED_RUN_EVIDENCE_FILENAME,
            *(item.filename for item in documents),
        }
        entries = list(directory.iterdir())
        if (
            {item.name for item in entries} != expected_names
            or any(item.is_symlink() or not item.is_file() for item in entries)
        ):
            raise ValueError("committed pair exact-set validation failed")
        return CommittedOfflinePair(
            directory,
            evidence_path.resolve(),
            documents,
            commit_path.resolve(),
        )
    except OfflinePairCommitError:
        raise
    except Exception as exc:
        _fail(
            OfflinePairCommitStage.PAIR_VERIFICATION,
            "directory is not a valid committed pair",
            exc,
        )
