"""Minimal specification package description, discovery, and loading."""

from __future__ import annotations

import hashlib
import importlib.util
import os
import re
import sys
import threading
from dataclasses import dataclass
from pathlib import Path
from types import ModuleType
from typing import Protocol, runtime_checkable

from .phase_b.canonical_json import parse_strict_json
from .phase_b.errors import ManifestContractError, StableJsonError
from .phase_b.manifest import PhaseBManifest, read_phase_b_manifest


_MANIFEST_NAME = "spec_package.json"
_ENTRY_MODULE_NAME = "__init__.py"
_FACTORY_NAME = "create_spec_package"
_PACKAGE_ID_PATTERN = re.compile(r"[a-z0-9][a-z0-9._-]*\Z")
_BYTECODE_WRITE_LOCK = threading.RLock()
_PHASE_B_KERNEL_OWNED_CAPABILITIES = frozenset(
    {
        "workbook.materialize",
        "workbook.render",
        "workbook.visuals.on-demand",
        "outputs.atomic.publish",
    }
)
_LEGACY_MANIFEST_FIELDS = frozenset(
    {
        "contract_version",
        "package_id",
        "package_version",
        "display_name",
        "required_kernel_capabilities",
        "provided_business_capabilities",
    }
)
_MODULE_PREFIX = "_local_doc_output_spec_package_"


class SpecificationPackageError(Exception):
    """Base error for specification package contract operations."""


class SpecificationPackageManifestError(SpecificationPackageError):
    """A specification package manifest is invalid or unreadable."""


class SpecificationPackageDiscoveryError(SpecificationPackageError):
    """Specification package discovery could not complete safely."""


class SpecificationPackageLoadError(SpecificationPackageError):
    """A discovered specification package could not be loaded."""


@dataclass(frozen=True, slots=True)
class SpecificationPackageDescriptor:
    """Compatibility descriptor consumed by the established Phase A runtime.

    ``contract_version`` remains the already-shipped descriptor protocol version
    (1).  A strict Phase B manifest keeps its independent version in
    ``manifest_contract_version`` and in :class:`PhaseBManifest`.  This narrow
    compatibility seam avoids weakening the v2 installer while preserving the
    existing execution modules until their separately governed migration.
    """

    contract_version: int
    package_id: str
    package_version: str
    display_name: str
    required_kernel_capabilities: tuple[str, ...]
    provided_business_capabilities: tuple[str, ...]
    manifest_contract_version: int = 1
    required_kernel_contract: str | None = None


@dataclass(frozen=True, slots=True)
class DiscoveredSpecificationPackage:
    """A validated manifest associated with its package directory."""

    package_directory: Path
    descriptor: SpecificationPackageDescriptor
    phase_b_manifest: PhaseBManifest | None = None


@runtime_checkable
class SpecificationPackage(Protocol):
    """The only object surface required from a loaded package in A2."""

    descriptor: SpecificationPackageDescriptor


def _manifest_error(manifest_path: Path, reason: str) -> SpecificationPackageManifestError:
    return SpecificationPackageManifestError(
        f"Invalid specification package manifest at '{manifest_path}': {reason}"
    )


def _normalized_string(
    value: object,
    *,
    field_name: str,
    manifest_path: Path,
) -> str:
    if not isinstance(value, str):
        raise _manifest_error(manifest_path, f"field '{field_name}' must be a string")

    normalized = value.strip()
    if not normalized:
        raise _manifest_error(
            manifest_path,
            f"field '{field_name}' must not be empty or whitespace",
        )
    return normalized


def _capability_tuple(
    value: object,
    *,
    field_name: str,
    manifest_path: Path,
) -> tuple[str, ...]:
    if not isinstance(value, list):
        raise _manifest_error(
            manifest_path,
            f"field '{field_name}' must be an array of strings",
        )

    capabilities: list[str] = []
    seen: set[str] = set()
    for index, item in enumerate(value):
        if not isinstance(item, str):
            raise _manifest_error(
                manifest_path,
                f"field '{field_name}' item {index} must be a string",
            )
        capability = item.strip()
        if not capability:
            raise _manifest_error(
                manifest_path,
                f"field '{field_name}' item {index} must not be empty or whitespace",
            )
        if capability in seen:
            raise _manifest_error(
                manifest_path,
                f"field '{field_name}' contains duplicate capability '{capability}'",
            )
        seen.add(capability)
        capabilities.append(capability)

    return tuple(capabilities)


def _read_package_contract(
    package_directory: Path,
) -> tuple[SpecificationPackageDescriptor, PhaseBManifest | None]:
    manifest_path = package_directory / _MANIFEST_NAME
    try:
        manifest_bytes = manifest_path.read_bytes()
    except OSError as exc:
        raise _manifest_error(
            manifest_path,
            f"cannot read UTF-8 JSON ({type(exc).__name__}: {exc})",
        ) from exc

    try:
        manifest = parse_strict_json(manifest_bytes)
    except StableJsonError as exc:
        raise _manifest_error(
            manifest_path,
            f"invalid JSON ({exc.code}: {exc.detail})",
        ) from exc

    if not isinstance(manifest, dict):
        raise _manifest_error(manifest_path, "top-level JSON value must be an object")

    manifest_contract_version = manifest.get("contract_version")
    if type(manifest_contract_version) is not int:
        raise _manifest_error(
            manifest_path,
            "field 'contract_version' must be an integer",
        )
    if manifest_contract_version == 2:
        try:
            phase_b_manifest = read_phase_b_manifest(manifest_path)
        except ManifestContractError as exc:
            raise _manifest_error(manifest_path, exc.detail) from exc
        # Keep the established descriptor a Phase A compatibility view.  The
        # full v2 declarations remain authoritative on ``phase_b_manifest`` and
        # on the kernel-issued production runner binding.
        descriptor = SpecificationPackageDescriptor(
            contract_version=1,
            package_id=phase_b_manifest.package_id,
            package_version=phase_b_manifest.package_version,
            display_name=phase_b_manifest.display_name,
            required_kernel_capabilities=tuple(
                capability
                for capability in phase_b_manifest.required_kernel_capabilities
                if capability not in _PHASE_B_KERNEL_OWNED_CAPABILITIES
            ),
            provided_business_capabilities=tuple(
                capability
                for capability in phase_b_manifest.provided_business_capabilities
                if capability
                != f"{phase_b_manifest.package_id}.documents.generate"
            ),
            manifest_contract_version=2,
            required_kernel_contract="phase-b-kernel:v1",
        )
        return descriptor, phase_b_manifest

    fields = set(manifest)
    missing_fields = sorted(_LEGACY_MANIFEST_FIELDS - fields)
    unknown_fields = sorted(fields - _LEGACY_MANIFEST_FIELDS)
    if missing_fields or unknown_fields:
        details: list[str] = []
        if missing_fields:
            details.append(f"missing fields: {', '.join(missing_fields)}")
        if unknown_fields:
            details.append(f"unknown fields: {', '.join(unknown_fields)}")
        raise _manifest_error(manifest_path, "; ".join(details))

    if manifest_contract_version != 1:
        raise _manifest_error(
            manifest_path,
            f"unsupported contract_version {manifest_contract_version}; "
            "only legacy 1 and current 2 are accepted",
        )

    package_id = _normalized_string(
        manifest["package_id"],
        field_name="package_id",
        manifest_path=manifest_path,
    )
    if _PACKAGE_ID_PATTERN.fullmatch(package_id) is None:
        raise _manifest_error(
            manifest_path,
            "field 'package_id' must start with an ASCII lowercase letter or digit "
            "and contain only ASCII lowercase letters, digits, dots, underscores, "
            "and hyphens",
        )

    return SpecificationPackageDescriptor(
        contract_version=1,
        package_id=package_id,
        package_version=_normalized_string(
            manifest["package_version"],
            field_name="package_version",
            manifest_path=manifest_path,
        ),
        display_name=_normalized_string(
            manifest["display_name"],
            field_name="display_name",
            manifest_path=manifest_path,
        ),
        required_kernel_capabilities=_capability_tuple(
            manifest["required_kernel_capabilities"],
            field_name="required_kernel_capabilities",
            manifest_path=manifest_path,
        ),
        provided_business_capabilities=_capability_tuple(
            manifest["provided_business_capabilities"],
            field_name="provided_business_capabilities",
            manifest_path=manifest_path,
        ),
    ), None


def _read_descriptor(package_directory: Path) -> SpecificationPackageDescriptor:
    """Return only the compatibility descriptor for legacy internal callers."""

    return _read_package_contract(package_directory)[0]


def discover_specification_packages(
    root: Path,
) -> tuple[DiscoveredSpecificationPackage, ...]:
    """Discover and validate manifests in direct child directories of ``root``."""

    try:
        normalized_root = Path(root).resolve()
    except (OSError, RuntimeError) as exc:
        raise SpecificationPackageDiscoveryError(
            f"Cannot resolve specification package root '{root}': "
            f"{type(exc).__name__}: {exc}"
        ) from exc

    if not normalized_root.exists():
        raise SpecificationPackageDiscoveryError(
            f"Specification package root does not exist: '{normalized_root}'"
        )
    if not normalized_root.is_dir():
        raise SpecificationPackageDiscoveryError(
            f"Specification package root is not a directory: '{normalized_root}'"
        )

    try:
        child_directories = sorted(
            (child for child in normalized_root.iterdir() if child.is_dir()),
            key=lambda child: child.name,
        )
    except OSError as exc:
        raise SpecificationPackageDiscoveryError(
            f"Cannot inspect specification package root '{normalized_root}': "
            f"{type(exc).__name__}: {exc}"
        ) from exc

    candidates: list[DiscoveredSpecificationPackage] = []
    for child in child_directories:
        if not (child / _MANIFEST_NAME).is_file():
            continue
        package_directory = child.resolve()
        descriptor, phase_b_manifest = _read_package_contract(package_directory)
        candidates.append(
            DiscoveredSpecificationPackage(
                package_directory=package_directory,
                descriptor=descriptor,
                phase_b_manifest=phase_b_manifest,
            )
        )

    candidates.sort(
        key=lambda candidate: (
            candidate.descriptor.package_id,
            candidate.descriptor.package_version,
            candidate.package_directory.name,
        )
    )

    identities: dict[tuple[str, str], Path] = {}
    for candidate in candidates:
        identity = (
            candidate.descriptor.package_id,
            candidate.descriptor.package_version,
        )
        existing_directory = identities.get(identity)
        if existing_directory is not None:
            raise SpecificationPackageDiscoveryError(
                "Duplicate specification package identity "
                f"{identity[0]}@{identity[1]} declared by "
                f"'{existing_directory}' and '{candidate.package_directory}'"
            )
        identities[identity] = candidate.package_directory

    return tuple(candidates)


def _module_name_for(package_directory: Path) -> str:
    normalized_path = os.path.normcase(str(package_directory.resolve()))
    path_digest = hashlib.sha256(normalized_path.encode("utf-8")).hexdigest()
    return f"{_MODULE_PREFIX}{path_digest}"


def _module_namespace(module_name: str) -> dict[str, ModuleType]:
    return {
        name: module
        for name, module in sys.modules.items()
        if name == module_name or name.startswith(f"{module_name}.")
    }


def _restore_module_namespace(
    module_name: str,
    previous_modules: dict[str, ModuleType],
) -> None:
    for name in tuple(sys.modules):
        if name == module_name or name.startswith(f"{module_name}."):
            sys.modules.pop(name, None)
    sys.modules.update(previous_modules)


def load_specification_package(
    candidate: DiscoveredSpecificationPackage,
) -> SpecificationPackage:
    """Load one discovered package through its fixed entry module and factory."""

    if not isinstance(candidate, DiscoveredSpecificationPackage):
        raise SpecificationPackageLoadError(
            "load_specification_package requires a discovered package candidate"
        )

    package_directory = candidate.package_directory.resolve()
    entry_path = package_directory / _ENTRY_MODULE_NAME
    if not entry_path.is_file():
        raise SpecificationPackageLoadError(
            f"Cannot load specification package at '{package_directory}': "
            f"missing required entry file '{_ENTRY_MODULE_NAME}'"
        )

    module_name = _module_name_for(package_directory)
    previous_modules = _module_namespace(module_name)
    stage = "creating the entry module"

    try:
        module_spec = importlib.util.spec_from_file_location(
            module_name,
            entry_path,
            submodule_search_locations=[str(package_directory)],
        )
        if module_spec is None or module_spec.loader is None:
            raise SpecificationPackageLoadError(
                f"Cannot load specification package at '{package_directory}': "
                "could not create an import specification"
            )

        module = importlib.util.module_from_spec(module_spec)
        sys.modules[module_name] = module
        stage = "executing the entry module"
        with _BYTECODE_WRITE_LOCK:
            previous_dont_write_bytecode = sys.dont_write_bytecode
            sys.dont_write_bytecode = True
            try:
                module_spec.loader.exec_module(module)
            finally:
                sys.dont_write_bytecode = previous_dont_write_bytecode

        stage = f"resolving factory '{_FACTORY_NAME}'"
        factory = getattr(module, _FACTORY_NAME, None)
        if factory is None:
            raise SpecificationPackageLoadError(
                f"Cannot load specification package at '{package_directory}': "
                f"entry module does not expose '{_FACTORY_NAME}'"
            )
        if not callable(factory):
            raise SpecificationPackageLoadError(
                f"Cannot load specification package at '{package_directory}': "
                f"'{_FACTORY_NAME}' is not callable"
            )

        stage = f"calling factory '{_FACTORY_NAME}'"
        package = factory(candidate.descriptor)
        stage = "validating the returned package object"
        if not isinstance(package, SpecificationPackage):
            raise SpecificationPackageLoadError(
                f"Cannot load specification package at '{package_directory}': "
                "factory result does not satisfy SpecificationPackage"
            )
        if not isinstance(package.descriptor, SpecificationPackageDescriptor):
            raise SpecificationPackageLoadError(
                f"Cannot load specification package at '{package_directory}': "
                "factory result descriptor is not a SpecificationPackageDescriptor"
            )
        if package.descriptor != candidate.descriptor:
            raise SpecificationPackageLoadError(
                f"Cannot load specification package at '{package_directory}': "
                "factory result descriptor does not match the discovered descriptor"
            )
    except SpecificationPackageLoadError:
        _restore_module_namespace(module_name, previous_modules)
        raise
    except Exception as exc:
        _restore_module_namespace(module_name, previous_modules)
        raise SpecificationPackageLoadError(
            f"Cannot load specification package at '{package_directory}' while "
            f"{stage}: {type(exc).__name__}: {exc}"
        ) from exc

    return package
