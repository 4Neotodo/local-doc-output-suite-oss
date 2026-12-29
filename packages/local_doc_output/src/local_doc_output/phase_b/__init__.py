"""Phase B shared contracts.

Heavy filesystem and UI integrations are imported from their concrete modules so
that the base package remains cheap and safe to import.
"""

from .canonical_json import (
    MAX_SAFE_INTEGER,
    MIN_SAFE_INTEGER,
    parse_canonical_json_bytes,
    parse_strict_json,
    stable_json_bytes,
    stable_json_identity,
)
from .errors import (
    ManifestContractError,
    MaterialIngressError,
    PackageArtifactError,
    PhaseBError,
    RunContractError,
    StableJsonError,
    WorkspaceContractError,
)
from .manifest import (
    ALLOWED_MEDIA_TYPES,
    CONTRACT_VERSION,
    MAX_MATERIAL_BYTES,
    DeliverableDeclaration,
    MaterialDeclaration,
    PhaseBManifest,
    StateArtifactDeclaration,
    UISectionDeclaration,
    UITabDeclaration,
    read_phase_b_manifest,
    validate_phase_b_manifest,
)

__all__ = [
    "ALLOWED_MEDIA_TYPES",
    "CONTRACT_VERSION",
    "DeliverableDeclaration",
    "MAX_MATERIAL_BYTES",
    "MAX_SAFE_INTEGER",
    "MIN_SAFE_INTEGER",
    "ManifestContractError",
    "MaterialDeclaration",
    "MaterialIngressError",
    "PackageArtifactError",
    "PhaseBError",
    "PhaseBManifest",
    "RunContractError",
    "StableJsonError",
    "StateArtifactDeclaration",
    "UISectionDeclaration",
    "UITabDeclaration",
    "WorkspaceContractError",
    "parse_canonical_json_bytes",
    "parse_strict_json",
    "read_phase_b_manifest",
    "stable_json_bytes",
    "stable_json_identity",
    "validate_phase_b_manifest",
]
