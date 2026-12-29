"""Formal Frozen-SC1 publication records for verified Invoice/PL pairs.

``offline_pair_commit.json`` remains an upstream, test-only logical pair gate.
A document pair is formally published only after the exact Frozen-SC1
``publication_commit_record`` wrapper becomes visible and independently
verifies against the staged output bytes, the closed run basis, and the full
upstream root chain.
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import struct
from dataclasses import dataclass
from enum import Enum
from itertools import permutations
from pathlib import Path, PurePosixPath, PureWindowsPath
from typing import Mapping, Sequence

from openpyxl import load_workbook

from .pair_commits import CommittedOfflinePair, verify_committed_offline_pair


STAGE_CONTRACT_VERSION = "a5.6-provider-neutral-stage-contract:v0.1-r2-f3"
TEST_ONLY_SCHEMA_VERSION = "a5.6-test-only-stage-schema:v0.1-r2-f3"
HASH_PROFILE_VERSION = "a5.6-hash-canonical-json:v1"
ORDER_DERIVATION_VERSION = "a5.6-order-derivation:v1"
AUTHORITATIVE_HASH_REGISTER_VERSION = "a5.6-authoritative-hash-register:v1"
RUN_BASIS_SCHEMA_VERSION = "a5.6-run-basis:v1"
RESULT_AFFECTING_CONFIG_SCHEMA_VERSION = "a5.6-result-affecting-config:v1"
OUTPUT_CONTENT_SCHEMA_VERSION = "output-content:v1"
PUBLICATION_PAYLOAD_SCHEMA_VERSION = "publication-commit-payload:v1"
PUBLICATION_RECORD_SCHEMA_VERSION = "publication-commit-record:v1"
PUBLICATION_STATE_COMMITTED = "committed"
COMMITTED_OUTPUT_SET_CARDINALITY = 2
PUBLICATION_RECORD_FILENAME = "publication_commit_record.json"
PUBLICATION_RECORD_TEMP_FILENAME = ".publication_commit_record.json.tmp"
RUN_BASIS_FILENAME = "run_basis.json"
RESULT_AFFECTING_CONFIG_FILENAME = "result_affecting_config.json"
OUTPUT_MEDIA_TYPE = (
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)

_EXPECTED_PAIR_ROLES = ("invoice", "packing-list")
_EXPECTED_OUTPUT_SLOT_KEYS = ("invoice", "packing_list")
_PUBLICATION_DIRECTORY_PREFIX = "publication-"
_SHA256_TEXT_RE = re.compile(r"sha256:([0-9a-f]{64})\Z")
_RUN_ID_RE = re.compile(r"run:v1:[0-9a-f]{32}\Z")

_ROOT_FIELDS = (
    "material_manifest_root",
    "evidence_unit_manifest_root",
    "coverage_disposition_root",
    "validated_l1_artifact_root",
    "registry_root",
    "obligation_manifest_root",
    "relation_root",
)
_RUN_BASIS_FIELDS = frozenset(
    {
        "basis_schema_version",
        "ordered_material_basis",
        "stage_contract_version",
        "test_only_schema_version",
        "workflow_policy_version",
        "canonical_serialization_version",
        "hash_profile_version",
        "order_derivation_version",
        "authoritative_hash_register_version",
        "frozen_result_affecting_config_hash",
        "output_slot_keys",
    }
)
_RESULT_AFFECTING_CONFIG_FIELDS = frozenset(
    {
        "config_schema_version",
        "whole_file_planner_policy_version",
        "coverage_rule_set_version",
        "obligation_rule_set_version",
        "deterministic_calculation_rule_set_version",
        "publication_policy_version",
    }
)
_OUTPUT_CONTENT_FIELDS = frozenset(
    {
        "output_content_schema_version",
        "run_id",
        "run_basis_hash",
        "stage_contract_version",
        "test_only_schema_version",
        "material_manifest_root",
        "output_slot_manifest_root",
        "registry_root",
        "obligation_manifest_root",
        "relation_root",
        "output_slot_id",
        "output_slot_key",
        "role",
        "media_type",
        "output_bytes_hash",
    }
)
_PUBLICATION_OUTPUT_BINDING_FIELDS = frozenset(
    {"output_slot_id", "output_slot_key", "role", "media_type", "output_content_hash"}
)
_PUBLICATION_PAYLOAD_FIELDS = frozenset(
    {
        "publication_payload_schema_version",
        "run_id",
        "run_basis_hash",
        "stage_contract_version",
        "test_only_schema_version",
        *_ROOT_FIELDS,
        "output_slot_manifest_root",
        "invoice",
        "packing_list",
        "publication_state",
        "committed_output_set_cardinality",
    }
)
_PUBLICATION_WRAPPER_FIELDS = frozenset(
    {
        "publication_record_schema_version",
        "payload",
        "publication_commit_payload_hash",
    }
)
_RESERVED_FILENAMES = frozenset(
    {
        PUBLICATION_RECORD_FILENAME,
        PUBLICATION_RECORD_TEMP_FILENAME,
        RUN_BASIS_FILENAME,
        RESULT_AFFECTING_CONFIG_FILENAME,
    }
)


class PublicationStage(str, Enum):
    REQUEST_VALIDATION = "request-validation"
    PAIR_VERIFICATION = "pair-verification"
    STAGING = "staging"
    COMMIT = "commit"
    PUBLICATION_VERIFICATION = "publication-verification"


class PublicationError(RuntimeError):
    """Failure of one named stage in the formal publication path."""

    def __init__(self, stage: PublicationStage, reason: str) -> None:
        self.stage = stage
        super().__init__(f"formal publication failed during {stage.value}: {reason}")


def _fail(
    stage: PublicationStage,
    reason: str,
    cause: Exception | None = None,
) -> None:
    error = PublicationError(stage, reason)
    if cause is None:
        raise error
    raise error from cause


def _exists(path: Path) -> bool:
    return path.exists() or path.is_symlink()


def _reject_float(value: object, path: str = "$") -> None:
    if isinstance(value, float):
        raise ValueError(f"{path} must not contain binary float values")
    if type(value) is dict:
        for key, item in value.items():
            if not isinstance(key, str):
                raise ValueError(f"{path} object keys must be strings")
            _reject_float(item, f"{path}.{key}")
        return
    if type(value) is list:
        for index, item in enumerate(value):
            _reject_float(item, f"{path}[{index}]")
        return
    if type(value) is int and not (-(2**63) <= value <= 2**63 - 1):
        raise ValueError(f"{path} integer is outside signed 64-bit range")


def _canonical_json_bytes(value: object) -> bytes:
    _reject_float(value)
    return json.dumps(
        value,
        ensure_ascii=False,
        allow_nan=False,
        sort_keys=True,
        separators=(",", ":"),
    ).encode("utf-8")


def _authoritative_hash(domain: str, payload: bytes | object) -> str:
    try:
        domain_bytes = domain.encode("ascii")
    except UnicodeEncodeError as exc:
        raise ValueError("authoritative hash domain must be ASCII") from exc
    if not domain_bytes or len(domain_bytes) > 0xFFFF:
        raise ValueError("authoritative hash domain length is invalid")
    payload_bytes = payload if isinstance(payload, bytes) else _canonical_json_bytes(payload)
    frame = (
        struct.pack(">H", len(domain_bytes))
        + domain_bytes
        + struct.pack(">Q", len(payload_bytes))
        + payload_bytes
    )
    return "sha256:" + hashlib.sha256(frame).hexdigest()


def _raw_sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        while chunk := stream.read(1024 * 1024):
            digest.update(chunk)
    return digest.hexdigest()


def _plain_object(
    value: object,
    expected_fields: frozenset[str],
    path: str,
) -> dict[str, object]:
    if type(value) is not dict:
        raise ValueError(f"{path} must be a plain object")
    if set(value) != set(expected_fields):
        raise ValueError(f"{path} must contain exactly {sorted(expected_fields)!r}")
    return value


def _parse_json_no_duplicates(path: Path) -> object:
    def pairs_hook(pairs: list[tuple[str, object]]) -> dict[str, object]:
        result: dict[str, object] = {}
        for key, value in pairs:
            if key in result:
                raise ValueError(f"duplicate JSON object key: {key}")
            result[key] = value
        return result

    try:
        return json.loads(
            path.read_text(encoding="utf-8"),
            object_pairs_hook=pairs_hook,
            parse_constant=lambda constant: (_ for _ in ()).throw(
                ValueError(f"non-finite JSON number: {constant}")
            ),
        )
    except Exception as exc:
        raise ValueError(f"{path.name} is not valid strict UTF-8 JSON") from exc


def _canonical_file(path: Path, value: object, description: str) -> None:
    if path.is_symlink() or not path.is_file():
        raise ValueError(f"{description} is missing or not a regular file")
    if path.read_bytes() != _canonical_json_bytes(value):
        raise ValueError(f"{description} is not canonical JSON")


def _sha256_text(value: object, path: str) -> str:
    if not isinstance(value, str) or _SHA256_TEXT_RE.fullmatch(value) is None:
        raise ValueError(f"{path} must be sha256:<64-lowercase-hex>")
    return value


def _run_id(value: object, path: str) -> str:
    if not isinstance(value, str) or _RUN_ID_RE.fullmatch(value) is None:
        raise ValueError(f"{path} must be a canonical run:v1 identifier")
    return value


def _normalized_string(value: object, path: str) -> str:
    if not isinstance(value, str) or not value or value != value.strip():
        raise ValueError(f"{path} must be a non-empty normalized string")
    return value


def _filename(value: object, path: str) -> str:
    if not isinstance(value, str) or not value:
        raise ValueError(f"{path} must be a non-empty string")
    posix = PurePosixPath(value)
    windows = PureWindowsPath(value)
    if (
        value in {".", ".."}
        or posix.is_absolute()
        or windows.is_absolute()
        or bool(windows.drive)
        or posix.name != value
        or windows.name != value
        or len(posix.parts) != 1
        or len(windows.parts) != 1
        or value in _RESERVED_FILENAMES
    ):
        raise ValueError(f"{path} must be one non-reserved cross-platform filename")
    return value


def _output_slot_id(value: object, path: str) -> str:
    if (
        not isinstance(value, str)
        or not value
        or value != value.strip()
        or len(value) > 256
        or value in {".", ".."}
        or "/" in value
        or "\\" in value
        or any(ord(character) < 32 for character in value)
    ):
        raise ValueError(f"{path} must be one opaque non-empty output slot ID")
    return value


def _open_workbook(path: Path) -> None:
    workbook = load_workbook(path, read_only=True, data_only=False)
    workbook.close()


def _write_bytes_no_overwrite(path: Path, payload: bytes) -> None:
    with path.open("xb") as stream:
        stream.write(payload)
        stream.flush()
        os.fsync(stream.fileno())


def _copy_file(source: Path, destination: Path, expected_raw_sha256: str) -> None:
    digest = hashlib.sha256()
    with source.open("rb") as source_stream, destination.open("xb") as target_stream:
        while chunk := source_stream.read(1024 * 1024):
            target_stream.write(chunk)
            digest.update(chunk)
        target_stream.flush()
        os.fsync(target_stream.fileno())
    if (
        digest.hexdigest() != expected_raw_sha256
        or _raw_sha256(source) != expected_raw_sha256
        or _raw_sha256(destination) != expected_raw_sha256
    ):
        raise RuntimeError("copied output is not byte-identical")


def _fsync_directory(path: Path) -> None:
    if os.name == "nt":
        return
    descriptor = os.open(path, os.O_RDONLY)
    try:
        os.fsync(descriptor)
    finally:
        os.close(descriptor)


@dataclass(frozen=True, slots=True)
class ResultAffectingConfig:
    whole_file_planner_policy_version: str
    coverage_rule_set_version: str
    obligation_rule_set_version: str
    deterministic_calculation_rule_set_version: str
    publication_policy_version: str

    def __post_init__(self) -> None:
        for field_name in (
            "whole_file_planner_policy_version",
            "coverage_rule_set_version",
            "obligation_rule_set_version",
            "deterministic_calculation_rule_set_version",
            "publication_policy_version",
        ):
            _normalized_string(getattr(self, field_name), field_name)

    def object(self) -> dict[str, object]:
        return {
            "config_schema_version": RESULT_AFFECTING_CONFIG_SCHEMA_VERSION,
            "whole_file_planner_policy_version": self.whole_file_planner_policy_version,
            "coverage_rule_set_version": self.coverage_rule_set_version,
            "obligation_rule_set_version": self.obligation_rule_set_version,
            "deterministic_calculation_rule_set_version": (
                self.deterministic_calculation_rule_set_version
            ),
            "publication_policy_version": self.publication_policy_version,
        }

    @property
    def authoritative_hash(self) -> str:
        return _authoritative_hash("result-affecting-config:v1", self.object())

    @classmethod
    def from_object(cls, value: object) -> "ResultAffectingConfig":
        config = _plain_object(value, _RESULT_AFFECTING_CONFIG_FIELDS, "config")
        if config["config_schema_version"] != RESULT_AFFECTING_CONFIG_SCHEMA_VERSION:
            raise ValueError("config_schema_version is invalid")
        return cls(
            whole_file_planner_policy_version=_normalized_string(
                config["whole_file_planner_policy_version"],
                "whole_file_planner_policy_version",
            ),
            coverage_rule_set_version=_normalized_string(
                config["coverage_rule_set_version"], "coverage_rule_set_version"
            ),
            obligation_rule_set_version=_normalized_string(
                config["obligation_rule_set_version"], "obligation_rule_set_version"
            ),
            deterministic_calculation_rule_set_version=_normalized_string(
                config["deterministic_calculation_rule_set_version"],
                "deterministic_calculation_rule_set_version",
            ),
            publication_policy_version=_normalized_string(
                config["publication_policy_version"], "publication_policy_version"
            ),
        )


@dataclass(frozen=True, slots=True)
class MaterialBasisEntry:
    material_source_order: int
    source_name: str
    material_root_hash: str

    def __post_init__(self) -> None:
        if type(self.material_source_order) is not int or self.material_source_order < 0:
            raise ValueError("material_source_order must be a non-negative integer")
        _filename(self.source_name, "source_name")
        _sha256_text(self.material_root_hash, "material_root_hash")

    def object(self) -> dict[str, object]:
        return {
            "material_source_order": self.material_source_order,
            "source_name": self.source_name,
            "material_root_hash": self.material_root_hash,
        }


@dataclass(frozen=True, slots=True)
class PublicationRunBasis:
    ordered_material_basis: tuple[MaterialBasisEntry, ...]
    workflow_policy_version: str
    canonical_serialization_version: str
    result_affecting_config: ResultAffectingConfig

    def __post_init__(self) -> None:
        if type(self.ordered_material_basis) is not tuple or not self.ordered_material_basis:
            raise ValueError("ordered_material_basis must be a non-empty tuple")
        expected_orders = tuple(range(len(self.ordered_material_basis)))
        actual_orders = tuple(
            entry.material_source_order for entry in self.ordered_material_basis
        )
        if actual_orders != expected_orders:
            raise ValueError("material_source_order must be continuous from zero")
        names = [entry.source_name for entry in self.ordered_material_basis]
        if len(names) != len(set(names)):
            raise ValueError("ordered material source names must be unique")
        _normalized_string(self.workflow_policy_version, "workflow_policy_version")
        _normalized_string(
            self.canonical_serialization_version, "canonical_serialization_version"
        )
        if not isinstance(self.result_affecting_config, ResultAffectingConfig):
            raise TypeError("result_affecting_config must be ResultAffectingConfig")

    def object(self) -> dict[str, object]:
        return {
            "basis_schema_version": RUN_BASIS_SCHEMA_VERSION,
            "ordered_material_basis": [
                entry.object() for entry in self.ordered_material_basis
            ],
            "stage_contract_version": STAGE_CONTRACT_VERSION,
            "test_only_schema_version": TEST_ONLY_SCHEMA_VERSION,
            "workflow_policy_version": self.workflow_policy_version,
            "canonical_serialization_version": self.canonical_serialization_version,
            "hash_profile_version": HASH_PROFILE_VERSION,
            "order_derivation_version": ORDER_DERIVATION_VERSION,
            "authoritative_hash_register_version": (
                AUTHORITATIVE_HASH_REGISTER_VERSION
            ),
            "frozen_result_affecting_config_hash": (
                self.result_affecting_config.authoritative_hash
            ),
            "output_slot_keys": list(_EXPECTED_OUTPUT_SLOT_KEYS),
        }

    @property
    def run_basis_hash(self) -> str:
        return _authoritative_hash("run-basis:v1", self.object())

    @classmethod
    def from_objects(
        cls,
        basis_value: object,
        config_value: object,
    ) -> "PublicationRunBasis":
        config = ResultAffectingConfig.from_object(config_value)
        basis = _plain_object(basis_value, _RUN_BASIS_FIELDS, "run_basis")
        literals = {
            "basis_schema_version": RUN_BASIS_SCHEMA_VERSION,
            "stage_contract_version": STAGE_CONTRACT_VERSION,
            "test_only_schema_version": TEST_ONLY_SCHEMA_VERSION,
            "hash_profile_version": HASH_PROFILE_VERSION,
            "order_derivation_version": ORDER_DERIVATION_VERSION,
            "authoritative_hash_register_version": (
                AUTHORITATIVE_HASH_REGISTER_VERSION
            ),
        }
        for field_name, expected in literals.items():
            if basis[field_name] != expected:
                raise ValueError(f"{field_name} is invalid")
        if basis["output_slot_keys"] != list(_EXPECTED_OUTPUT_SLOT_KEYS):
            raise ValueError("output_slot_keys are invalid")
        if basis["frozen_result_affecting_config_hash"] != config.authoritative_hash:
            raise ValueError("frozen_result_affecting_config_hash is invalid")
        entries = basis["ordered_material_basis"]
        if type(entries) is not list or not entries:
            raise ValueError("ordered_material_basis is invalid")
        parsed_entries: list[MaterialBasisEntry] = []
        for index, value in enumerate(entries):
            entry = _plain_object(
                value,
                frozenset(
                    {"material_source_order", "source_name", "material_root_hash"}
                ),
                f"ordered_material_basis[{index}]",
            )
            parsed_entries.append(
                MaterialBasisEntry(
                    material_source_order=entry["material_source_order"],
                    source_name=_filename(
                        entry["source_name"], f"ordered_material_basis[{index}].source_name"
                    ),
                    material_root_hash=_sha256_text(
                        entry["material_root_hash"],
                        f"ordered_material_basis[{index}].material_root_hash",
                    ),
                )
            )
        instance = cls(
            ordered_material_basis=tuple(parsed_entries),
            workflow_policy_version=_normalized_string(
                basis["workflow_policy_version"], "workflow_policy_version"
            ),
            canonical_serialization_version=_normalized_string(
                basis["canonical_serialization_version"],
                "canonical_serialization_version",
            ),
            result_affecting_config=config,
        )
        if instance.object() != basis:
            raise ValueError("run basis is not in canonical closed form")
        return instance


@dataclass(frozen=True, slots=True)
class PublicationOutputSlot:
    output_slot_key: str
    output_slot_id: str

    def __post_init__(self) -> None:
        if self.output_slot_key not in _EXPECTED_OUTPUT_SLOT_KEYS:
            raise ValueError("output_slot_key is invalid")
        _output_slot_id(self.output_slot_id, "output_slot_id")

    def object(self) -> dict[str, object]:
        return {
            "output_slot_key": self.output_slot_key,
            "output_slot_id": self.output_slot_id,
        }


@dataclass(frozen=True, slots=True)
class PublicationAuthority:
    run_id: str
    run_basis: PublicationRunBasis
    material_manifest_root: str
    evidence_unit_manifest_root: str
    coverage_disposition_root: str
    validated_l1_artifact_root: str
    registry_root: str
    obligation_manifest_root: str
    relation_root: str
    output_slots: tuple[PublicationOutputSlot, PublicationOutputSlot]

    def __post_init__(self) -> None:
        _run_id(self.run_id, "run_id")
        if not isinstance(self.run_basis, PublicationRunBasis):
            raise TypeError("run_basis must be PublicationRunBasis")
        for field_name in _ROOT_FIELDS:
            _sha256_text(getattr(self, field_name), field_name)
        if type(self.output_slots) is not tuple or len(self.output_slots) != 2:
            raise ValueError("output_slots must contain exactly two entries")
        if tuple(slot.output_slot_key for slot in self.output_slots) != (
            _EXPECTED_OUTPUT_SLOT_KEYS
        ):
            raise ValueError("output_slots must use invoice, packing_list order")
        slot_ids = [slot.output_slot_id for slot in self.output_slots]
        if len(set(slot_ids)) != 2:
            raise ValueError("output_slot_id values must be unique")

    @property
    def run_basis_hash(self) -> str:
        return self.run_basis.run_basis_hash

    @property
    def output_slot_manifest_root(self) -> str:
        return _authoritative_hash(
            "output-slot-manifest:v1",
            [slot.object() for slot in self.output_slots],
        )

    def root_payload(self) -> dict[str, object]:
        return {
            field_name: getattr(self, field_name) for field_name in _ROOT_FIELDS
        }


@dataclass(frozen=True, slots=True)
class PublishedDocument:
    output_slot_key: str
    output_slot_id: str
    role: str
    filename: str
    raw_sha256: str
    output_bytes_hash: str
    output_content_hash: str
    path: Path


@dataclass(frozen=True, slots=True)
class FormalPublication:
    publication_directory: Path
    record_path: Path
    run_basis_path: Path
    result_affecting_config_path: Path
    publication_commit_payload_hash: str
    authority: PublicationAuthority
    documents: tuple[PublishedDocument, PublishedDocument]


def _pair_source_names(pair: CommittedOfflinePair) -> tuple[str, ...]:
    try:
        evidence = _parse_json_no_duplicates(pair.evidence_path)
    except Exception as exc:
        raise ValueError("committed pair run evidence is unreadable") from exc
    if type(evidence) is not dict:
        raise ValueError("committed pair run evidence must be an object")
    sources = evidence.get("sources")
    if type(sources) is not list or not sources:
        raise ValueError("committed pair run evidence has no sources")
    names: list[str] = []
    for index, value in enumerate(sources):
        source = _plain_object(
            value,
            frozenset({"source_name", "sha256"}),
            f"run_evidence.sources[{index}]",
        )
        name = _filename(source["source_name"], f"sources[{index}].source_name")
        _sha256_text(
            "sha256:" + _normalized_string(source["sha256"], "source sha256"),
            f"sources[{index}].sha256",
        )
        names.append(name)
    return tuple(names)


def _validate_pair_against_authority(
    pair: CommittedOfflinePair,
    authority: PublicationAuthority,
) -> None:
    if tuple(document.role for document in pair.documents) != _EXPECTED_PAIR_ROLES:
        raise ValueError("committed pair roles are invalid")
    expected_source_names = tuple(
        entry.source_name for entry in authority.run_basis.ordered_material_basis
    )
    if _pair_source_names(pair) != expected_source_names:
        raise ValueError("committed pair source order does not match run basis")


def _output_content_object(
    *,
    authority: PublicationAuthority,
    slot: PublicationOutputSlot,
    role: str,
    output_bytes_hash: str,
) -> dict[str, object]:
    value = {
        "output_content_schema_version": OUTPUT_CONTENT_SCHEMA_VERSION,
        "run_id": authority.run_id,
        "run_basis_hash": authority.run_basis_hash,
        "stage_contract_version": STAGE_CONTRACT_VERSION,
        "test_only_schema_version": TEST_ONLY_SCHEMA_VERSION,
        "material_manifest_root": authority.material_manifest_root,
        "output_slot_manifest_root": authority.output_slot_manifest_root,
        "registry_root": authority.registry_root,
        "obligation_manifest_root": authority.obligation_manifest_root,
        "relation_root": authority.relation_root,
        "output_slot_id": slot.output_slot_id,
        "output_slot_key": slot.output_slot_key,
        "role": role,
        "media_type": OUTPUT_MEDIA_TYPE,
        "output_bytes_hash": output_bytes_hash,
    }
    if set(value) != set(_OUTPUT_CONTENT_FIELDS):
        raise AssertionError("output content fields changed unexpectedly")
    return value


def _published_documents(
    *,
    pair: CommittedOfflinePair,
    authority: PublicationAuthority,
    directory: Path | None,
) -> tuple[PublishedDocument, PublishedDocument]:
    result: list[PublishedDocument] = []
    for index, document in enumerate(pair.documents):
        slot = authority.output_slots[index]
        role = slot.output_slot_key
        filename = _filename(document.filename, f"{role}.filename")
        source_path = document.path
        raw_sha256 = _raw_sha256(source_path)
        if raw_sha256 != document.sha256:
            raise ValueError(f"committed {role} output changed")
        output_bytes_hash = _authoritative_hash(
            "output-bytes:v1", source_path.read_bytes()
        )
        content_object = _output_content_object(
            authority=authority,
            slot=slot,
            role=role,
            output_bytes_hash=output_bytes_hash,
        )
        target_path = source_path if directory is None else directory / filename
        result.append(
            PublishedDocument(
                output_slot_key=slot.output_slot_key,
                output_slot_id=slot.output_slot_id,
                role=role,
                filename=filename,
                raw_sha256=raw_sha256,
                output_bytes_hash=output_bytes_hash,
                output_content_hash=_authoritative_hash(
                    "output-content:v1", content_object
                ),
                path=target_path.resolve(),
            )
        )
    return result[0], result[1]


def _publication_payload(
    authority: PublicationAuthority,
    documents: Sequence[PublishedDocument],
) -> dict[str, object]:
    if len(documents) != 2:
        raise ValueError("publication requires exactly two documents")
    bindings: dict[str, object] = {}
    for document in documents:
        binding = {
            "output_slot_id": document.output_slot_id,
            "output_slot_key": document.output_slot_key,
            "role": document.role,
            "media_type": OUTPUT_MEDIA_TYPE,
            "output_content_hash": document.output_content_hash,
        }
        if set(binding) != set(_PUBLICATION_OUTPUT_BINDING_FIELDS):
            raise AssertionError("publication output binding fields changed")
        bindings[document.output_slot_key] = binding
    if set(bindings) != set(_EXPECTED_OUTPUT_SLOT_KEYS):
        raise ValueError("publication output slots are incomplete")
    payload = {
        "publication_payload_schema_version": PUBLICATION_PAYLOAD_SCHEMA_VERSION,
        "run_id": authority.run_id,
        "run_basis_hash": authority.run_basis_hash,
        "stage_contract_version": STAGE_CONTRACT_VERSION,
        "test_only_schema_version": TEST_ONLY_SCHEMA_VERSION,
        "material_manifest_root": authority.material_manifest_root,
        "output_slot_manifest_root": authority.output_slot_manifest_root,
        "evidence_unit_manifest_root": authority.evidence_unit_manifest_root,
        "coverage_disposition_root": authority.coverage_disposition_root,
        "validated_l1_artifact_root": authority.validated_l1_artifact_root,
        "registry_root": authority.registry_root,
        "obligation_manifest_root": authority.obligation_manifest_root,
        "relation_root": authority.relation_root,
        "invoice": bindings["invoice"],
        "packing_list": bindings["packing_list"],
        "publication_state": PUBLICATION_STATE_COMMITTED,
        "committed_output_set_cardinality": COMMITTED_OUTPUT_SET_CARDINALITY,
    }
    if set(payload) != set(_PUBLICATION_PAYLOAD_FIELDS):
        raise AssertionError("publication payload fields changed unexpectedly")
    return payload


def _record_wrapper(payload: Mapping[str, object]) -> tuple[dict[str, object], str]:
    payload_hash = _authoritative_hash(
        "publication-commit-payload:v1", dict(payload)
    )
    wrapper = {
        "publication_record_schema_version": PUBLICATION_RECORD_SCHEMA_VERSION,
        "payload": dict(payload),
        "publication_commit_payload_hash": payload_hash,
    }
    if set(wrapper) != set(_PUBLICATION_WRAPPER_FIELDS):
        raise AssertionError("publication wrapper fields changed unexpectedly")
    return wrapper, payload_hash


def _authority_from_record_inputs(
    *,
    payload: Mapping[str, object],
    run_basis: PublicationRunBasis,
) -> PublicationAuthority:
    invoice = _plain_object(
        payload.get("invoice"), _PUBLICATION_OUTPUT_BINDING_FIELDS, "payload.invoice"
    )
    packing = _plain_object(
        payload.get("packing_list"),
        _PUBLICATION_OUTPUT_BINDING_FIELDS,
        "payload.packing_list",
    )
    slots = (
        PublicationOutputSlot(
            _normalized_string(invoice["output_slot_key"], "invoice.output_slot_key"),
            _output_slot_id(invoice["output_slot_id"], "invoice.output_slot_id"),
        ),
        PublicationOutputSlot(
            _normalized_string(
                packing["output_slot_key"], "packing_list.output_slot_key"
            ),
            _output_slot_id(
                packing["output_slot_id"], "packing_list.output_slot_id"
            ),
        ),
    )
    authority = PublicationAuthority(
        run_id=_run_id(payload.get("run_id"), "payload.run_id"),
        run_basis=run_basis,
        material_manifest_root=_sha256_text(
            payload.get("material_manifest_root"), "material_manifest_root"
        ),
        evidence_unit_manifest_root=_sha256_text(
            payload.get("evidence_unit_manifest_root"),
            "evidence_unit_manifest_root",
        ),
        coverage_disposition_root=_sha256_text(
            payload.get("coverage_disposition_root"),
            "coverage_disposition_root",
        ),
        validated_l1_artifact_root=_sha256_text(
            payload.get("validated_l1_artifact_root"),
            "validated_l1_artifact_root",
        ),
        registry_root=_sha256_text(payload.get("registry_root"), "registry_root"),
        obligation_manifest_root=_sha256_text(
            payload.get("obligation_manifest_root"), "obligation_manifest_root"
        ),
        relation_root=_sha256_text(payload.get("relation_root"), "relation_root"),
        output_slots=slots,
    )
    if payload.get("run_basis_hash") != authority.run_basis_hash:
        raise ValueError("run_basis_hash is invalid")
    if payload.get("output_slot_manifest_root") != authority.output_slot_manifest_root:
        raise ValueError("output_slot_manifest_root is invalid")
    literals = {
        "publication_payload_schema_version": PUBLICATION_PAYLOAD_SCHEMA_VERSION,
        "stage_contract_version": STAGE_CONTRACT_VERSION,
        "test_only_schema_version": TEST_ONLY_SCHEMA_VERSION,
        "publication_state": PUBLICATION_STATE_COMMITTED,
        "committed_output_set_cardinality": COMMITTED_OUTPUT_SET_CARDINALITY,
    }
    for field_name, expected in literals.items():
        if payload.get(field_name) != expected:
            raise ValueError(f"payload.{field_name} is invalid")
    for name, binding in (("invoice", invoice), ("packing_list", packing)):
        if (
            binding["output_slot_key"] != name
            or binding["role"] != name
            or binding["media_type"] != OUTPUT_MEDIA_TYPE
        ):
            raise ValueError(f"payload.{name} binding literals are invalid")
        _sha256_text(binding["output_content_hash"], f"payload.{name}.output_content_hash")
    return authority


def _match_directory_outputs(
    directory: Path,
    *,
    authority: PublicationAuthority,
    payload: Mapping[str, object],
) -> tuple[PublishedDocument, PublishedDocument]:
    workbooks = sorted(
        (
            entry
            for entry in directory.iterdir()
            if entry.is_file()
            and not entry.is_symlink()
            and entry.suffix.lower() == ".xlsx"
        ),
        key=lambda path: path.name,
    )
    if len(workbooks) != 2:
        raise ValueError("publication must contain exactly two workbook outputs")
    expected_hashes = {
        key: _plain_object(
            payload[key], _PUBLICATION_OUTPUT_BINDING_FIELDS, f"payload.{key}"
        )["output_content_hash"]
        for key in _EXPECTED_OUTPUT_SLOT_KEYS
    }
    candidates: list[tuple[PublishedDocument, PublishedDocument]] = []
    for ordered_paths in permutations(workbooks):
        documents: list[PublishedDocument] = []
        matched = True
        for index, output_slot_key in enumerate(_EXPECTED_OUTPUT_SLOT_KEYS):
            path = ordered_paths[index]
            _open_workbook(path)
            raw_sha256 = _raw_sha256(path)
            output_bytes_hash = _authoritative_hash(
                "output-bytes:v1", path.read_bytes()
            )
            slot = authority.output_slots[index]
            content_object = _output_content_object(
                authority=authority,
                slot=slot,
                role=output_slot_key,
                output_bytes_hash=output_bytes_hash,
            )
            output_content_hash = _authoritative_hash(
                "output-content:v1", content_object
            )
            if output_content_hash != expected_hashes[output_slot_key]:
                matched = False
                break
            documents.append(
                PublishedDocument(
                    output_slot_key=output_slot_key,
                    output_slot_id=slot.output_slot_id,
                    role=output_slot_key,
                    filename=_filename(path.name, f"{output_slot_key}.filename"),
                    raw_sha256=raw_sha256,
                    output_bytes_hash=output_bytes_hash,
                    output_content_hash=output_content_hash,
                    path=path.resolve(),
                )
            )
        if matched:
            candidates.append((documents[0], documents[1]))
    if len(candidates) != 1:
        raise ValueError("publication output-to-slot binding is missing or ambiguous")
    return candidates[0]


def verify_formal_publication(
    directory: Path,
    *,
    expected_authority: PublicationAuthority | None = None,
    expected_committed_pair: CommittedOfflinePair | None = None,
) -> FormalPublication:
    """Verify exact Frozen-SC1 publication bytes, roots, and both-or-none set."""

    try:
        if not isinstance(directory, Path):
            raise TypeError("directory must be a pathlib.Path")
        if directory.is_symlink():
            raise ValueError("publication directory must not be a symlink")
        directory = directory.resolve()
        if not directory.is_dir():
            raise ValueError("publication directory must exist")
        record_path = directory / PUBLICATION_RECORD_FILENAME
        temp_path = directory / PUBLICATION_RECORD_TEMP_FILENAME
        basis_path = directory / RUN_BASIS_FILENAME
        config_path = directory / RESULT_AFFECTING_CONFIG_FILENAME
        if (
            record_path.is_symlink()
            or not record_path.is_file()
            or _exists(temp_path)
        ):
            raise ValueError("formal publication commit gate is missing or incomplete")
        wrapper = _plain_object(
            _parse_json_no_duplicates(record_path),
            _PUBLICATION_WRAPPER_FIELDS,
            "$",
        )
        _canonical_file(record_path, wrapper, "publication commit record")
        if wrapper["publication_record_schema_version"] != PUBLICATION_RECORD_SCHEMA_VERSION:
            raise ValueError("publication_record_schema_version is invalid")
        payload = _plain_object(
            wrapper["payload"], _PUBLICATION_PAYLOAD_FIELDS, "$.payload"
        )
        payload_hash = _sha256_text(
            wrapper["publication_commit_payload_hash"],
            "$.publication_commit_payload_hash",
        )
        if payload_hash != _authoritative_hash(
            "publication-commit-payload:v1", payload
        ):
            raise ValueError("publication_commit_payload_hash is invalid")

        config_value = _parse_json_no_duplicates(config_path)
        basis_value = _parse_json_no_duplicates(basis_path)
        _canonical_file(
            config_path, config_value, "result-affecting configuration"
        )
        _canonical_file(basis_path, basis_value, "run basis")
        run_basis = PublicationRunBasis.from_objects(basis_value, config_value)
        authority = _authority_from_record_inputs(
            payload=payload, run_basis=run_basis
        )
        if expected_authority is not None and authority != expected_authority:
            raise ValueError("publication authority does not match expected authority")

        directory_digest = _SHA256_TEXT_RE.fullmatch(payload_hash)
        if (
            directory_digest is None
            or directory.name
            != f"{_PUBLICATION_DIRECTORY_PREFIX}{directory_digest.group(1)}"
        ):
            raise ValueError("publication directory identity is invalid")
        documents = _match_directory_outputs(
            directory, authority=authority, payload=payload
        )

        expected_names = {
            PUBLICATION_RECORD_FILENAME,
            RUN_BASIS_FILENAME,
            RESULT_AFFECTING_CONFIG_FILENAME,
            *(document.filename for document in documents),
        }
        entries = list(directory.iterdir())
        if (
            {entry.name for entry in entries} != expected_names
            or any(entry.is_symlink() or not entry.is_file() for entry in entries)
        ):
            raise ValueError("formal publication exact-set validation failed")

        if expected_committed_pair is not None:
            pair = verify_committed_offline_pair(
                expected_committed_pair.committed_directory
            )
            _validate_pair_against_authority(pair, authority)
            if [
                (document.output_slot_key, document.filename, document.raw_sha256)
                for document in documents
            ] != [
                (
                    authority.output_slots[index].output_slot_key,
                    pair_document.filename,
                    pair_document.sha256,
                )
                for index, pair_document in enumerate(pair.documents)
            ]:
                raise ValueError("publication outputs do not match committed pair")

        return FormalPublication(
            publication_directory=directory,
            record_path=record_path.resolve(),
            run_basis_path=basis_path.resolve(),
            result_affecting_config_path=config_path.resolve(),
            publication_commit_payload_hash=payload_hash,
            authority=authority,
            documents=documents,
        )
    except PublicationError:
        raise
    except Exception as exc:
        _fail(
            PublicationStage.PUBLICATION_VERIFICATION,
            "directory is not a valid formal publication",
            exc,
        )


def publish_committed_offline_pair(
    committed_pair: CommittedOfflinePair,
    publication_root: Path,
    authority: PublicationAuthority,
) -> FormalPublication:
    """Publish one verified Invoice/PL pair through the unique record gate."""

    try:
        if not isinstance(committed_pair, CommittedOfflinePair):
            raise TypeError("committed_pair must be a CommittedOfflinePair")
        if not isinstance(publication_root, Path):
            raise TypeError("publication_root must be a pathlib.Path")
        if (
            publication_root.is_symlink()
            or not publication_root.exists()
            or not publication_root.is_dir()
        ):
            raise ValueError("publication_root must be an existing non-symlink directory")
        publication_root = publication_root.resolve()
        if not isinstance(authority, PublicationAuthority):
            raise TypeError("authority must be PublicationAuthority")
    except Exception as exc:
        _fail(PublicationStage.REQUEST_VALIDATION, "publication request is invalid", exc)

    try:
        pair = verify_committed_offline_pair(committed_pair.committed_directory)
        _validate_pair_against_authority(pair, authority)
    except Exception as exc:
        _fail(
            PublicationStage.PAIR_VERIFICATION,
            "committed pair did not match its verified authority",
            exc,
        )

    try:
        source_documents = _published_documents(
            pair=pair, authority=authority, directory=None
        )
        payload = _publication_payload(authority, source_documents)
        wrapper, payload_hash = _record_wrapper(payload)
        match = _SHA256_TEXT_RE.fullmatch(payload_hash)
        if match is None:
            raise AssertionError("publication payload hash is not canonical")
        directory = publication_root / f"{_PUBLICATION_DIRECTORY_PREFIX}{match.group(1)}"
        if _exists(directory):
            raise FileExistsError("deterministic publication directory already exists")
        directory.mkdir()
    except Exception as exc:
        _fail(PublicationStage.STAGING, "could not initialize publication staging", exc)

    try:
        staged_documents = _published_documents(
            pair=pair, authority=authority, directory=directory
        )
        for index, pair_document in enumerate(pair.documents):
            destination = staged_documents[index].path
            _copy_file(pair_document.path, destination, pair_document.sha256)
            _open_workbook(destination)
        config_path = directory / RESULT_AFFECTING_CONFIG_FILENAME
        basis_path = directory / RUN_BASIS_FILENAME
        _write_bytes_no_overwrite(
            config_path,
            _canonical_json_bytes(authority.run_basis.result_affecting_config.object()),
        )
        _write_bytes_no_overwrite(
            basis_path, _canonical_json_bytes(authority.run_basis.object())
        )
        staged_names = {
            RESULT_AFFECTING_CONFIG_FILENAME,
            RUN_BASIS_FILENAME,
            *(document.filename for document in staged_documents),
        }
        entries = list(directory.iterdir())
        if (
            {entry.name for entry in entries} != staged_names
            or any(entry.is_symlink() or not entry.is_file() for entry in entries)
        ):
            raise RuntimeError("publication staging set is not exact")
        _fsync_directory(directory)
    except Exception as exc:
        try:
            shutil.rmtree(directory)
        except OSError:
            pass
        _fail(PublicationStage.STAGING, "could not stage formal publication", exc)

    record_path = directory / PUBLICATION_RECORD_FILENAME
    temp_path = directory / PUBLICATION_RECORD_TEMP_FILENAME
    record_visible = False
    try:
        _write_bytes_no_overwrite(temp_path, _canonical_json_bytes(wrapper))
        if _exists(record_path):
            raise FileExistsError("publication commit record appeared during commit")
        os.replace(temp_path, record_path)
        record_visible = True
        _fsync_directory(directory)
        return verify_formal_publication(
            directory,
            expected_authority=authority,
            expected_committed_pair=pair,
        )
    except Exception as exc:
        if not record_visible:
            try:
                temp_path.unlink(missing_ok=True)
            except OSError:
                pass
            try:
                shutil.rmtree(directory)
            except OSError:
                pass
        _fail(
            PublicationStage.COMMIT,
            "could not establish and verify formal publication record",
            exc,
        )
