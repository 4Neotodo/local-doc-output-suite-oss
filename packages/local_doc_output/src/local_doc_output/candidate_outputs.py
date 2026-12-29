"""Minimal deterministic candidate-document generation contract."""

from __future__ import annotations

import re
import stat
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Protocol, runtime_checkable

from .spec_packages import (
    SpecificationPackage,
    SpecificationPackageDescriptor,
)


CANDIDATE_DOCUMENT_GENERATION_CAPABILITY = "documents.candidate.generate"
_PACKAGE_ID_PATTERN = re.compile(r"[a-z0-9][a-z0-9._-]*\Z")


class CandidateOutputError(Exception):
    """Base error for the A4.2 candidate-output execution path."""


class CandidateOutputContractError(CandidateOutputError):
    """The package, inputs, directory, or generated result violates the contract."""


class CandidateGenerationError(CandidateOutputError):
    """The specification package failed while generating candidate documents."""


@dataclass(frozen=True, slots=True)
class CandidateDocument:
    """One generated candidate document and its package-assigned role."""

    role: str
    filename: str
    path: Path


@runtime_checkable
class CandidateOutputSpecificationPackage(Protocol):
    """A4.2 add-on protocol for deterministic candidate generation."""

    descriptor: SpecificationPackageDescriptor

    def create_candidate_documents(
        self,
        structured_result: dict[str, object],
        candidate_directory: Path,
        document_date: date,
    ) -> tuple[CandidateDocument, ...]:
        """Generate complete candidate documents inside the supplied directory."""


def _identity_from_descriptor(descriptor: object) -> str:
    if isinstance(descriptor, SpecificationPackageDescriptor):
        return f"{descriptor.package_id}@{descriptor.package_version}"
    return "<unknown>@<unknown>"


def _error_message(identity: str, stage: str, reason: str) -> str:
    return (
        f"Candidate output failed for specification package '{identity}' "
        f"during {stage}: {reason}"
    )


def _normalized_descriptor_string(value: object) -> str | None:
    if not isinstance(value, str):
        return None
    normalized = value.strip()
    if not normalized or normalized != value:
        return None
    return normalized


def _valid_capabilities(value: object) -> bool:
    if not isinstance(value, tuple):
        return False
    if any(
        _normalized_descriptor_string(capability) is None
        for capability in value
    ):
        return False
    return len(value) == len(set(value))


def _validate_descriptor(
    descriptor: object,
    *,
    identity: str,
) -> SpecificationPackageDescriptor:
    stage = "package descriptor validation"
    if not isinstance(descriptor, SpecificationPackageDescriptor):
        raise CandidateOutputContractError(
            _error_message(
                identity,
                stage,
                "descriptor is not a SpecificationPackageDescriptor",
            )
        )

    package_id = _normalized_descriptor_string(descriptor.package_id)
    if (
        type(descriptor.contract_version) is not int
        or descriptor.contract_version != 1
        or package_id is None
        or _PACKAGE_ID_PATTERN.fullmatch(package_id) is None
        or _normalized_descriptor_string(descriptor.package_version) is None
        or _normalized_descriptor_string(descriptor.display_name) is None
        or not _valid_capabilities(descriptor.required_kernel_capabilities)
        or not _valid_capabilities(descriptor.provided_business_capabilities)
    ):
        raise CandidateOutputContractError(
            _error_message(
                identity,
                stage,
                "descriptor fields do not satisfy the validated A2 contract",
            )
        )
    return descriptor


def _validate_candidate_directory(
    candidate_directory: object,
    *,
    identity: str,
) -> Path:
    stage = "candidate directory validation"
    if not isinstance(candidate_directory, Path):
        raise CandidateOutputContractError(
            _error_message(
                identity,
                stage,
                "candidate_directory must be a Path supplied by the caller",
            )
        )

    try:
        normalized_directory = candidate_directory.resolve()
    except (OSError, RuntimeError) as exc:
        raise CandidateOutputContractError(
            _error_message(
                identity,
                stage,
                f"could not resolve candidate_directory ({type(exc).__name__})",
            )
        ) from exc

    if not normalized_directory.exists():
        raise CandidateOutputContractError(
            _error_message(
                identity,
                stage,
                f"candidate_directory does not exist: '{normalized_directory}'",
            )
        )
    if not normalized_directory.is_dir():
        raise CandidateOutputContractError(
            _error_message(
                identity,
                stage,
                f"candidate_directory is not a directory: '{normalized_directory}'",
            )
        )

    try:
        has_entries = next(normalized_directory.iterdir(), None) is not None
    except OSError as exc:
        raise CandidateOutputContractError(
            _error_message(
                identity,
                stage,
                f"could not inspect candidate_directory ({type(exc).__name__})",
            )
        ) from exc
    if has_entries:
        raise CandidateOutputContractError(
            _error_message(
                identity,
                stage,
                "candidate_directory must be empty before generation",
            )
        )

    return normalized_directory


def _normalize_candidate_documents(
    generated: object,
    *,
    candidate_directory: Path,
    identity: str,
) -> tuple[CandidateDocument, ...]:
    stage = "candidate result validation"
    if type(generated) is not tuple:
        raise CandidateOutputContractError(
            _error_message(
                identity,
                stage,
                "package must return a tuple of CandidateDocument values",
            )
        )
    if not generated:
        raise CandidateOutputContractError(
            _error_message(
                identity,
                stage,
                "package must return at least one CandidateDocument",
            )
        )

    normalized_documents: list[CandidateDocument] = []
    seen_roles: set[str] = set()
    seen_filenames: set[str] = set()
    for index, document in enumerate(generated):
        item_stage = f"{stage} item {index}"
        if not isinstance(document, CandidateDocument):
            raise CandidateOutputContractError(
                _error_message(
                    identity,
                    item_stage,
                    "value is not a CandidateDocument",
                )
            )

        if not isinstance(document.role, str) or not document.role.strip():
            raise CandidateOutputContractError(
                _error_message(
                    identity,
                    item_stage,
                    "role must be a non-empty string",
                )
            )
        role = document.role.strip()

        if not isinstance(document.filename, str) or not document.filename.strip():
            raise CandidateOutputContractError(
                _error_message(
                    identity,
                    item_stage,
                    "filename must be a non-empty string",
                )
            )
        filename = document.filename.strip()
        filename_path = Path(filename)
        if (
            filename in (".", "..")
            or filename_path.is_absolute()
            or filename_path.name != filename
            or len(filename_path.parts) != 1
        ):
            raise CandidateOutputContractError(
                _error_message(
                    identity,
                    item_stage,
                    "filename must be a single file name without traversal",
                )
            )

        if not isinstance(document.path, Path):
            raise CandidateOutputContractError(
                _error_message(
                    identity,
                    item_stage,
                    "path must be a Path",
                )
            )
        if document.path.name != filename:
            raise CandidateOutputContractError(
                _error_message(
                    identity,
                    item_stage,
                    "path.name must equal the normalized filename",
                )
            )

        try:
            normalized_path = document.path.resolve()
            normalized_path.relative_to(candidate_directory)
        except ValueError as exc:
            raise CandidateOutputContractError(
                _error_message(
                    identity,
                    item_stage,
                    "path must remain inside candidate_directory",
                )
            ) from exc
        except (OSError, RuntimeError) as exc:
            raise CandidateOutputContractError(
                _error_message(
                    identity,
                    item_stage,
                    f"could not resolve path ({type(exc).__name__})",
                )
            ) from exc

        if role in seen_roles:
            raise CandidateOutputContractError(
                _error_message(
                    identity,
                    item_stage,
                    f"duplicate role '{role}'",
                )
            )
        if filename in seen_filenames:
            raise CandidateOutputContractError(
                _error_message(
                    identity,
                    item_stage,
                    f"duplicate filename '{filename}'",
                )
            )

        try:
            file_status = normalized_path.stat()
        except OSError as exc:
            raise CandidateOutputContractError(
                _error_message(
                    identity,
                    item_stage,
                    f"candidate file is not accessible ({type(exc).__name__})",
                )
            ) from exc
        if not stat.S_ISREG(file_status.st_mode) or document.path.is_symlink():
            raise CandidateOutputContractError(
                _error_message(
                    identity,
                    item_stage,
                    "candidate file must exist and be a regular file",
                )
            )
        if file_status.st_size == 0:
            raise CandidateOutputContractError(
                _error_message(
                    identity,
                    item_stage,
                    "candidate file must not be empty",
                )
            )

        seen_roles.add(role)
        seen_filenames.add(filename)
        normalized_documents.append(
            CandidateDocument(
                role=role,
                filename=filename,
                path=normalized_path,
            )
        )

    return tuple(normalized_documents)


def create_candidate_outputs(
    package: SpecificationPackage,
    structured_result: dict[str, object],
    candidate_directory: Path,
    document_date: date,
) -> tuple[CandidateDocument, ...]:
    """Generate and validate package-authored candidate documents once."""

    try:
        descriptor = getattr(package, "descriptor", None)
    except Exception as exc:
        raise CandidateOutputContractError(
            _error_message(
                "<unknown>@<unknown>",
                "package descriptor access",
                f"could not read descriptor ({type(exc).__name__})",
            )
        ) from exc
    identity = _identity_from_descriptor(descriptor)

    try:
        supports_candidate_output = isinstance(
            package,
            CandidateOutputSpecificationPackage,
        )
    except Exception as exc:
        raise CandidateOutputContractError(
            _error_message(
                identity,
                "package protocol validation",
                f"could not inspect the A4.2 add-on protocol ({type(exc).__name__})",
            )
        ) from exc
    if not supports_candidate_output:
        raise CandidateOutputContractError(
            _error_message(
                identity,
                "package protocol validation",
                "package does not satisfy CandidateOutputSpecificationPackage",
            )
        )

    descriptor = _validate_descriptor(descriptor, identity=identity)
    identity = _identity_from_descriptor(descriptor)

    if (
        CANDIDATE_DOCUMENT_GENERATION_CAPABILITY
        not in descriptor.provided_business_capabilities
    ):
        raise CandidateOutputContractError(
            _error_message(
                identity,
                "package capability validation",
                "package does not declare provided capability "
                f"'{CANDIDATE_DOCUMENT_GENERATION_CAPABILITY}'",
            )
        )

    if type(structured_result) is not dict:
        raise CandidateOutputContractError(
            _error_message(
                identity,
                "structured result validation",
                "structured_result must be a plain dict",
            )
        )

    if type(document_date) is not date:
        raise CandidateOutputContractError(
            _error_message(
                identity,
                "document date validation",
                "document_date must be a datetime.date",
            )
        )

    normalized_directory = _validate_candidate_directory(
        candidate_directory,
        identity=identity,
    )

    try:
        generated = package.create_candidate_documents(
            structured_result,
            normalized_directory,
            document_date,
        )
    except Exception as exc:
        raise CandidateGenerationError(
            _error_message(
                identity,
                "candidate generation",
                f"package generation failed ({type(exc).__name__})",
            )
        ) from exc

    return _normalize_candidate_documents(
        generated,
        candidate_directory=normalized_directory,
        identity=identity,
    )
