"""Minimal offline composition of the current Phase A execution steps."""

from __future__ import annotations

import hashlib
import json
from dataclasses import dataclass
from datetime import date
from enum import Enum
from pathlib import Path
from local_doc_output.workbook_materialization import NonCriticalTemporaryDirectory as TemporaryDirectory
from typing import Protocol, runtime_checkable

from openpyxl import load_workbook

from .ai_structuring import AITextService, structure_business_input
from .candidate_outputs import CandidateDocument, create_candidate_outputs
from .source_materials import (
    AITextMaterial,
    serialize_workbook_to_text_material,
    serialize_legacy_workbook_to_text_material,
)
from .spec_packages import (
    SpecificationPackageDescriptor,
    discover_specification_packages,
    load_specification_package,
)
from .workbook_materialization import (
    SUPPORTED_SOURCE_WORKBOOK_SUFFIXES,
    LegacyWorkbookConverter,
    LibreOfficeWorkbookConverter,
    WorkbookMaterializationError,
    validate_legacy_xls_signature,
)


OFFLINE_RUN_EVIDENCE_SCHEMA_VERSION = "offline-run-evidence:v1"
_EXPECTED_CANDIDATE_ROLES = ("invoice", "packing-list")
_EVIDENCE_FILE_NAME = "run_evidence.json"
_EVIDENCE_TEMP_FILE_NAME = ".run_evidence.json.tmp"


class OfflineRunStage(str, Enum):
    """Stable stage names for the narrow offline run boundary."""

    REQUEST_VALIDATION = "request-validation"
    PACKAGE_LOADING = "package-loading"
    SOURCE_SERIALIZATION = "source-serialization"
    AI_STRUCTURING = "ai-structuring"
    CANDIDATE_GENERATION = "candidate-generation"
    POST_RENDER_VERIFICATION = "post-render-verification"
    EVIDENCE_COMMIT = "evidence-commit"


@dataclass(frozen=True, slots=True)
class OfflineRunRequest:
    """Caller-owned context for one isolated offline run."""

    specification_package_root: Path
    source_workbooks: tuple[Path, ...]
    ai_service: AITextService
    document_date: date
    run_root: Path
    legacy_workbook_converter: LegacyWorkbookConverter | None = None


@dataclass(frozen=True, slots=True)
class OfflineRunSourceEvidence:
    """Content binding for one ordered source workbook."""

    source_name: str
    sha256: str


@dataclass(frozen=True, slots=True)
class OfflineRunCandidateEvidence:
    """Content binding for one verified candidate workbook."""

    role: str
    relative_path: str
    sha256: str


@dataclass(frozen=True, slots=True)
class OfflineRunEvidence:
    """Minimal non-publishing evidence for one completed offline run."""

    schema_version: str
    package_descriptor: SpecificationPackageDescriptor
    document_date: date
    source_files: tuple[OfflineRunSourceEvidence, ...]
    candidate_files: tuple[OfflineRunCandidateEvidence, ...]
    path: Path


@dataclass(frozen=True, slots=True)
class OfflineRunResult:
    """Controlled result for generated candidates that have not been published."""

    package_descriptor: SpecificationPackageDescriptor
    source_workbooks: tuple[Path, ...]
    document_date: date
    candidate_directory: Path
    candidate_documents: tuple[CandidateDocument, ...]
    evidence: OfflineRunEvidence


@runtime_checkable
class _RenderedBusinessVerificationPackage(Protocol):
    """Package-owned readback verification required by this offline path."""

    def verify_candidate_documents(
        self,
        structured_result: dict[str, object],
        candidate_documents: tuple[CandidateDocument, ...],
        document_date: date,
    ) -> None:
        """Fail unless rendered business values match the prepared package data."""


class OfflineRunError(RuntimeError):
    """Failure of one named stage in the narrow offline execution path."""

    def __init__(self, stage: OfflineRunStage, reason: str) -> None:
        self.stage = stage
        super().__init__(f"offline run failed during {stage.value}: {reason}")


def _fail(stage: OfflineRunStage, reason: str, cause: Exception | None = None) -> None:
    error = OfflineRunError(stage, reason)
    if cause is None:
        raise error
    raise error from cause


def _path_exists(path: Path) -> bool:
    return path.exists() or path.is_symlink()


def _validate_request(
    request: OfflineRunRequest,
) -> tuple[tuple[Path, ...], Path, Path, Path]:
    if not isinstance(request, OfflineRunRequest):
        _fail(
            OfflineRunStage.REQUEST_VALIDATION,
            "request must be an OfflineRunRequest",
        )

    package_root = request.specification_package_root
    if not isinstance(package_root, Path):
        _fail(
            OfflineRunStage.REQUEST_VALIDATION,
            "specification_package_root must be a pathlib.Path",
        )

    source_workbooks = request.source_workbooks
    if type(source_workbooks) is not tuple or not source_workbooks:
        _fail(
            OfflineRunStage.REQUEST_VALIDATION,
            "source_workbooks must be a non-empty tuple",
        )

    source_names: set[str] = set()
    for index, workbook_path in enumerate(source_workbooks):
        if not isinstance(workbook_path, Path):
            _fail(
                OfflineRunStage.REQUEST_VALIDATION,
                f"source_workbooks[{index}] must be a pathlib.Path",
            )
        suffix = workbook_path.suffix.lower()
        if suffix not in SUPPORTED_SOURCE_WORKBOOK_SUFFIXES:
            _fail(
                OfflineRunStage.REQUEST_VALIDATION,
                f"source_workbooks[{index}] must name an .xls or .xlsx file",
            )
        if not workbook_path.exists() or not workbook_path.is_file():
            _fail(
                OfflineRunStage.REQUEST_VALIDATION,
                f"source_workbooks[{index}] does not name an existing file",
            )
        if suffix == ".xls":
            if workbook_path.is_symlink():
                _fail(
                    OfflineRunStage.REQUEST_VALIDATION,
                    f"source_workbooks[{index}] must not be a symlink",
                )
            try:
                validate_legacy_xls_signature(workbook_path)
            except WorkbookMaterializationError as exc:
                _fail(
                    OfflineRunStage.REQUEST_VALIDATION,
                    f"source_workbooks[{index}] is not a valid legacy .xls "
                    "workbook",
                    exc,
                )
        source_name = workbook_path.name
        if source_name in source_names:
            _fail(
                OfflineRunStage.REQUEST_VALIDATION,
                f"source_name is duplicated: {source_name!r}",
            )
        source_names.add(source_name)

    converter = request.legacy_workbook_converter
    if converter is not None and not callable(getattr(converter, "convert", None)):
        _fail(
            OfflineRunStage.REQUEST_VALIDATION,
            "legacy_workbook_converter must provide convert(...) or be None",
        )

    if type(request.document_date) is not date:
        _fail(
            OfflineRunStage.REQUEST_VALIDATION,
            "document_date must be a datetime.date",
        )

    run_root = request.run_root
    if not isinstance(run_root, Path):
        _fail(
            OfflineRunStage.REQUEST_VALIDATION,
            "run_root must be a pathlib.Path",
        )
    if not run_root.exists() or not run_root.is_dir():
        _fail(
            OfflineRunStage.REQUEST_VALIDATION,
            "run_root must name an existing directory",
        )

    candidate_directory = run_root / "candidates"
    if candidate_directory.exists():
        if not candidate_directory.is_dir():
            _fail(
                OfflineRunStage.REQUEST_VALIDATION,
                "candidate path exists and is not a directory",
            )
        if any(candidate_directory.iterdir()):
            _fail(
                OfflineRunStage.REQUEST_VALIDATION,
                "candidate directory must be empty",
            )

    evidence_path = run_root / _EVIDENCE_FILE_NAME
    evidence_temp_path = run_root / _EVIDENCE_TEMP_FILE_NAME
    if _path_exists(evidence_path):
        _fail(
            OfflineRunStage.REQUEST_VALIDATION,
            "run evidence path must not already exist",
        )
    if _path_exists(evidence_temp_path):
        _fail(
            OfflineRunStage.REQUEST_VALIDATION,
            "run evidence temporary path must not already exist",
        )

    return (
        source_workbooks,
        candidate_directory,
        evidence_path,
        evidence_temp_path,
    )


def _sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        while chunk := stream.read(1024 * 1024):
            digest.update(chunk)
    return digest.hexdigest()


def _validated_materialized_path(
    path: object,
    destination_directory: Path,
) -> Path:
    if not isinstance(path, Path):
        raise WorkbookMaterializationError(
            "legacy workbook converter must return a pathlib.Path"
        )
    if (
        path.is_symlink()
        or path.suffix.lower() != ".xlsx"
        or not path.is_file()
        or path.stat().st_size == 0
        or path.resolve().parent != destination_directory.resolve()
    ):
        raise WorkbookMaterializationError(
            "legacy workbook converter returned an invalid .xlsx artifact"
        )
    return path.resolve()


def _serialize_sources_in_workspace(
    source_workbooks: tuple[Path, ...],
    *,
    materialization_root: Path | None,
    legacy_workbook_converter: LegacyWorkbookConverter | None,
) -> tuple[
    tuple[AITextMaterial, ...],
    tuple[OfflineRunSourceEvidence, ...],
]:
    source_materials: list[AITextMaterial] = []
    source_evidence: list[OfflineRunSourceEvidence] = []
    converter = legacy_workbook_converter
    for index, workbook_path in enumerate(source_workbooks, start=1):
        before_sha256 = _sha256_file(workbook_path)
        serialization_path = workbook_path
        is_legacy_xls = workbook_path.suffix.lower() == ".xls"
        if is_legacy_xls:
            if materialization_root is None:
                raise WorkbookMaterializationError(
                    "legacy workbook materialization workspace is unavailable"
                )
            if converter is None:
                converter = LibreOfficeWorkbookConverter.discover()
            destination_directory = materialization_root / f"source-{index:04d}"
            destination_directory.mkdir()
            try:
                converted_path = converter.convert(
                    workbook_path,
                    destination_directory,
                )
            except WorkbookMaterializationError:
                raise
            except Exception as exc:
                raise WorkbookMaterializationError(
                    "legacy workbook converter failed"
                ) from exc
            serialization_path = _validated_materialized_path(
                converted_path,
                destination_directory,
            )

        if is_legacy_xls:
            # The converted workbook supplies layout/text only. The same original
            # XLS supplies NUMBER/RK values and same-cell formula caches. The
            # before/after source hash and temporary workspace semantics remain.
            source_material = serialize_legacy_workbook_to_text_material(
                workbook_path,
                serialization_path,
                source_name=workbook_path.name,
            )
        else:
            source_material = serialize_workbook_to_text_material(
                serialization_path
            )
        source_materials.append(source_material)

        after_sha256 = _sha256_file(workbook_path)
        if before_sha256 != after_sha256:
            raise RuntimeError("source workbook changed during serialization")
        source_evidence.append(
            OfflineRunSourceEvidence(
                source_name=workbook_path.name,
                sha256=before_sha256,
            )
        )
    return tuple(source_materials), tuple(source_evidence)


def _serialize_sources_with_evidence(
    source_workbooks: tuple[Path, ...],
    *,
    run_root: Path,
    legacy_workbook_converter: LegacyWorkbookConverter | None,
) -> tuple[
    tuple[AITextMaterial, ...],
    tuple[OfflineRunSourceEvidence, ...],
]:
    if not any(path.suffix.lower() == ".xls" for path in source_workbooks):
        return _serialize_sources_in_workspace(
            source_workbooks,
            materialization_root=None,
            legacy_workbook_converter=legacy_workbook_converter,
        )
    with TemporaryDirectory(
        prefix=".source-materialization-",
        dir=run_root,
    ) as temporary_directory:
        return _serialize_sources_in_workspace(
            source_workbooks,
            materialization_root=Path(temporary_directory),
            legacy_workbook_converter=legacy_workbook_converter,
        )


def _load_single_package(package_root: Path) -> object:
    try:
        candidates = discover_specification_packages(package_root)
        if len(candidates) != 1:
            raise ValueError(
                "specification package root must discover exactly one package"
            )
        return load_specification_package(candidates[0])
    except Exception as exc:
        _fail(
            OfflineRunStage.PACKAGE_LOADING,
            "the requested specification package could not be loaded",
            exc,
        )


def _verify_candidate_workbook(path: Path) -> None:
    workbook = load_workbook(path, read_only=True, data_only=False)
    workbook.close()


def _verify_candidates(
    candidate_documents: tuple[CandidateDocument, ...],
    *,
    candidate_directory: Path,
    run_root: Path,
) -> tuple[OfflineRunCandidateEvidence, ...]:
    if type(candidate_documents) is not tuple:
        raise TypeError("candidate documents must be a tuple")

    documents_by_role: dict[str, CandidateDocument] = {}
    for document in candidate_documents:
        if not isinstance(document, CandidateDocument):
            raise TypeError("candidate result contains a non-CandidateDocument value")
        if document.role in documents_by_role:
            raise ValueError("candidate roles must be unique")
        documents_by_role[document.role] = document

    if set(documents_by_role) != set(_EXPECTED_CANDIDATE_ROLES):
        raise ValueError("candidate roles do not match the required exact set")

    normalized_candidate_directory = candidate_directory.resolve()
    normalized_run_root = run_root.resolve()
    candidate_evidence: list[OfflineRunCandidateEvidence] = []
    for role in _EXPECTED_CANDIDATE_ROLES:
        document = documents_by_role[role]
        if not isinstance(document.filename, str) or not document.filename:
            raise ValueError("candidate filename must be a non-empty string")
        if not isinstance(document.path, Path):
            raise TypeError("candidate path must be a pathlib.Path")

        normalized_path = document.path.resolve()
        if normalized_path.parent != normalized_candidate_directory:
            raise ValueError("candidate path must be directly inside candidate_directory")
        if normalized_path.name != document.filename:
            raise ValueError("candidate filename and path name must match")
        if normalized_path.suffix.lower() != ".xlsx":
            raise ValueError("candidate file must be an .xlsx workbook")
        if not normalized_path.exists() or not normalized_path.is_file():
            raise ValueError("candidate file must exist and be a regular file")
        if normalized_path.stat().st_size == 0:
            raise ValueError("candidate file must not be empty")

        _verify_candidate_workbook(normalized_path)
        relative_path = normalized_path.relative_to(normalized_run_root).as_posix()
        candidate_evidence.append(
            OfflineRunCandidateEvidence(
                role=role,
                relative_path=relative_path,
                sha256=_sha256_file(normalized_path),
            )
        )

    return tuple(candidate_evidence)


def _evidence_payload(evidence: OfflineRunEvidence) -> dict[str, object]:
    return {
        "schema_version": evidence.schema_version,
        "specification_package": {
            "package_id": evidence.package_descriptor.package_id,
            "package_version": evidence.package_descriptor.package_version,
        },
        "document_date": evidence.document_date.isoformat(),
        "sources": [
            {
                "source_name": source.source_name,
                "sha256": source.sha256,
            }
            for source in evidence.source_files
        ],
        "candidates": [
            {
                "role": candidate.role,
                "relative_path": candidate.relative_path,
                "sha256": candidate.sha256,
            }
            for candidate in evidence.candidate_files
        ],
    }


def _commit_evidence_document(
    evidence: OfflineRunEvidence,
    *,
    evidence_path: Path,
    evidence_temp_path: Path,
) -> None:
    if _path_exists(evidence_path):
        raise FileExistsError("run evidence path already exists")
    if _path_exists(evidence_temp_path):
        raise FileExistsError("run evidence temporary path already exists")

    serialized = json.dumps(
        _evidence_payload(evidence),
        ensure_ascii=False,
        sort_keys=True,
        separators=(",", ":"),
    ) + "\n"
    temporary_created = False
    try:
        with evidence_temp_path.open(
            "x",
            encoding="utf-8",
            newline="\n",
        ) as stream:
            temporary_created = True
            stream.write(serialized)
            stream.flush()
        if _path_exists(evidence_path):
            raise FileExistsError("run evidence path appeared during commit")
        evidence_temp_path.replace(evidence_path)
        temporary_created = False
    except Exception:
        if temporary_created:
            try:
                evidence_temp_path.unlink(missing_ok=True)
            except OSError:
                pass
        raise


def execute_offline_run(request: OfflineRunRequest) -> OfflineRunResult:
    """Execute one fresh, single-call, unpublished offline candidate run."""

    (
        source_workbooks,
        candidate_directory,
        evidence_path,
        evidence_temp_path,
    ) = _validate_request(request)

    try:
        source_materials, source_evidence = _serialize_sources_with_evidence(
            source_workbooks,
            run_root=request.run_root,
            legacy_workbook_converter=request.legacy_workbook_converter,
        )
    except Exception as exc:
        _fail(
            OfflineRunStage.SOURCE_SERIALIZATION,
            "the ordered source workbooks could not be serialized and bound",
            exc,
        )

    package = _load_single_package(request.specification_package_root)

    try:
        structured_result = structure_business_input(
            package,
            request.ai_service,
            source_materials,
        )
    except Exception as exc:
        _fail(
            OfflineRunStage.AI_STRUCTURING,
            "the single AI structuring call did not complete",
            exc,
        )

    try:
        candidate_directory.mkdir(exist_ok=True)
        candidate_documents = create_candidate_outputs(
            package,
            structured_result,
            candidate_directory,
            request.document_date,
        )
    except Exception as exc:
        _fail(
            OfflineRunStage.CANDIDATE_GENERATION,
            "candidate generation did not complete",
            exc,
        )

    try:
        normalized_candidate_directory = candidate_directory.resolve()
        evidence_before_readback = _verify_candidates(
            candidate_documents,
            candidate_directory=normalized_candidate_directory,
            run_root=request.run_root,
        )
        if not isinstance(package, _RenderedBusinessVerificationPackage):
            raise TypeError(
                "specification package does not provide rendered business verification"
            )
        package.verify_candidate_documents(
            structured_result,
            candidate_documents,
            request.document_date,
        )
        candidate_evidence = _verify_candidates(
            candidate_documents,
            candidate_directory=normalized_candidate_directory,
            run_root=request.run_root,
        )
        if candidate_evidence != evidence_before_readback:
            raise RuntimeError(
                "candidate files changed during post-render business verification"
            )
    except Exception as exc:
        _fail(
            OfflineRunStage.POST_RENDER_VERIFICATION,
            "the candidate set or rendered business values did not pass verification",
            exc,
        )

    evidence = OfflineRunEvidence(
        schema_version=OFFLINE_RUN_EVIDENCE_SCHEMA_VERSION,
        package_descriptor=package.descriptor,
        document_date=request.document_date,
        source_files=source_evidence,
        candidate_files=candidate_evidence,
        path=evidence_path.resolve(),
    )
    try:
        _commit_evidence_document(
            evidence,
            evidence_path=evidence_path,
            evidence_temp_path=evidence_temp_path,
        )
    except Exception as exc:
        _fail(
            OfflineRunStage.EVIDENCE_COMMIT,
            "the verified run evidence could not be committed",
            exc,
        )

    return OfflineRunResult(
        package_descriptor=package.descriptor,
        source_workbooks=source_workbooks,
        document_date=request.document_date,
        candidate_directory=normalized_candidate_directory,
        candidate_documents=candidate_documents,
        evidence=evidence,
    )
