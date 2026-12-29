"""Canonical shared-loader runtime for the shipped purchase-order package.

``implementation.py`` owns deterministic business and workbook primitives.
``runtime_contracts.py`` owns evidence, registry, recovery, budget and
transaction primitives.  ``audit_closure.py`` is installed by the package entry
module after this class is defined and closes the changed-source delta and
historical-authority contracts without creating another public runtime class.
"""

from __future__ import annotations

import copy
from datetime import date
from pathlib import Path
from typing import Mapping, Sequence

from local_doc_output.ai_structuring import AITextRequest, AITextResponse
from local_doc_output.source_materials import AITextMaterial, validate_ai_text_materials

from . import implementation as _core
from . import runtime_contracts as _contracts


for _name in dir(_core):
    if not _name.startswith("__"):
        globals()[_name] = getattr(_core, _name)
for _name in dir(_contracts):
    if not _name.startswith("__"):
        globals()[_name] = getattr(_contracts, _name)


def _disabled_legacy_machine_log(*args: object, **kwargs: object) -> dict[str, object]:
    del args, kwargs
    raise _core.ShippedPOValidationError(
        "legacy hard-coded machine log is disabled; use measured machine trace"
    )


_core._machine_log = _disabled_legacy_machine_log


def build_machine_trace(**kwargs: object) -> dict[str, object]:
    """Delegate to the installed trace contract with a safe candidate fallback.

    Direct deterministic preparation does not yet contain the cumulative
    document registry.  This adapter supplies explicit candidate classifications
    for unit-level trace inspection; cumulative execution replaces them with the
    real registry before writing the official machine trace.
    """

    effective = dict(kwargs)
    data = copy.deepcopy(effective["data"])
    documents = data.get("state", {}).get("documents", {})
    if isinstance(documents, dict):
        for entry in documents.values():
            if isinstance(entry, dict):
                entry.setdefault("classification", "candidate-not-committed")
                entry.setdefault("affected_scope", {})
    data.setdefault("registry_changes", [])
    data.setdefault("row_state_changes", {})
    effective["data"] = data
    return _contracts.build_machine_trace(**effective)


class ShippedPurchaseOrderManagementSpecificationPackage(
    _core.ShippedPurchaseOrderManagementSpecificationPackage
):
    """Single package object returned by the repository specification loader."""

    def __init__(self, descriptor) -> None:
        super().__init__(descriptor)
        self._runtime_catalog: dict[str, dict[str, object]] = {}
        self._runtime_required_roles: dict[str, str] = {}
        self._runtime_historical_source_name: str | None = None
        self._runtime_historical_rows: tuple[Mapping[str, object], ...] = ()
        self._runtime_clear_source_name_gate = False
        self._runtime_context_explicit = False
        self._runtime_prior_result: Mapping[str, object] | None = None

    def _bind_runtime_context(
        self,
        *,
        catalog: Mapping[str, Mapping[str, object]],
        required_roles: Mapping[str, str],
        historical_source_name: str | None,
        historical_rows: Sequence[Mapping[str, object]],
        clear_source_name_gate: bool = False,
    ) -> None:
        self._runtime_catalog = {
            str(name): copy.deepcopy(dict(entry)) for name, entry in catalog.items()
        }
        self._runtime_required_roles = {
            str(name): str(role) for name, role in required_roles.items()
        }
        self._runtime_historical_source_name = historical_source_name
        self._runtime_historical_rows = tuple(
            copy.deepcopy(dict(row)) for row in historical_rows
        )
        self._runtime_clear_source_name_gate = clear_source_name_gate
        self._runtime_context_explicit = True

    @staticmethod
    def _validate_document_registry(raw: Mapping[str, object]) -> None:
        documents = raw.get("documents")
        if not isinstance(documents, list):
            raise _core.ShippedPOValidationError("$.documents must be an array")
        names: set[str] = set()
        fingerprints: dict[str, str] = {}
        for index, document in enumerate(documents):
            if not isinstance(document, Mapping):
                raise _core.ShippedPOValidationError(
                    f"$.documents[{index}] must be an object"
                )
            source_name = str(document.get("source_name") or "")
            fingerprint = str(document.get("semantic_fingerprint") or "")
            if not source_name or source_name in names:
                raise _core.ShippedPOValidationError(
                    f"$.documents[{index}].source_name is empty or duplicated"
                )
            if not fingerprint or (fingerprint in fingerprints and not (
                    fingerprints[fingerprint] == document.get("role") == "shipping_document")):
                raise _core.ShippedPOValidationError(
                    "$.documents contains an empty or duplicate semantic_fingerprint"
                )
            names.add(source_name)
            fingerprints[fingerprint] = document.get("role")

    def build_ai_request(
        self,
        source_materials: tuple[AITextMaterial, ...],
    ) -> AITextRequest:
        materials = validate_ai_text_materials(source_materials)
        request_catalog = _contracts.build_evidence_catalog(materials)
        if not self._runtime_context_explicit:
            self._runtime_catalog = request_catalog
            self._sales_materials = materials
            self._runtime_required_roles = {}
            self._runtime_historical_source_name = None
            self._runtime_historical_rows = ()
            self._runtime_clear_source_name_gate = False
        else:
            for name, entry in request_catalog.items():
                retained = self._runtime_catalog.get(name, {})
                merged = copy.deepcopy(dict(entry))
                if "required_role" in retained:
                    merged["required_role"] = retained["required_role"]
                self._runtime_catalog[name] = merged
        return super().build_ai_request(materials)

    def _required_roles_for(self, raw: Mapping[str, object]) -> dict[str, str]:
        document_names = {
            str(document.get("source_name"))
            for document in raw.get("documents", [])
            if isinstance(document, Mapping)
            and document.get("source_name") is not None
        }
        return {
            name: role
            for name, role in self._runtime_required_roles.items()
            if name in document_names
        }

    def _prepare_and_validate_raw(
        self,
        raw: Mapping[str, object],
        *,
        source_material_names: tuple[str, ...] | None,
        full_role_gate: bool,
    ) -> tuple[dict[str, object], dict[str, object]]:
        annotated, _ = _contracts.annotate_document_identity_conflicts(raw)
        resolved, _ = _contracts.resolve_purchase_order_identity_conflicts(
            annotated
        )
        prepared = _contracts.inject_historical_authority(
            resolved,
            historical_source_name=self._runtime_historical_source_name,
            historical_rows=self._runtime_historical_rows,
            historical_catalog=self._runtime_catalog,
        )
        self._validate_document_registry(prepared)
        normalized = _core._normalize_response(
            prepared,
            source_material_names=source_material_names,
        )
        required_roles = (
            self._runtime_required_roles
            if full_role_gate
            else self._required_roles_for(prepared)
        )
        _contracts.validate_source_evidence(
            normalized,
            catalog=self._runtime_catalog,
            required_roles=required_roles,
            historical_source_name=self._runtime_historical_source_name,
        )
        return prepared, normalized

    def parse_ai_response(self, response: AITextResponse) -> dict[str, object]:
        if not isinstance(response, AITextResponse):
            raise TypeError("response must be an AITextResponse")
        raw = _core._strict_json_loads(response.content)
        from .compact_refs import decode
        raw = decode(raw, getattr(self, "_source_ref_aliases", {}))
        source_gate = (
            None
            if self._runtime_clear_source_name_gate
            else tuple(self._source_material_names or ())
        )
        prepared, _ = self._prepare_and_validate_raw(
            raw,
            source_material_names=source_gate,
            full_role_gate=False,
        )
        return prepared

    def _normalize_combined_result(
        self, structured_result: Mapping[str, object]
    ) -> dict[str, object]:
        _, normalized = self._prepare_and_validate_raw(
            structured_result,
            source_material_names=None,
            full_role_gate=True,
        )
        return normalized

    def prepare_document_data(
        self,
        structured_result: dict[str, object],
        document_date: date,
        *,
        current_rows: Sequence[Mapping[str, object]] = (),
        prior_state: Mapping[str, object] | None = None,
        source_hashes: Mapping[str, str] | None = None,
        batch_id: str = "candidate",
    ) -> dict[str, object]:
        if type(document_date) is not date:
            raise _core.ShippedPOValidationError(
                "document_date must be a datetime.date"
            )
        normalized = self._normalize_combined_result(structured_result)
        return _core._build_document_data(
            normalized,
            current_rows=current_rows,
            prior_state=prior_state,
            source_hashes=source_hashes,
            materials=getattr(self, '_sales_materials', ()),
            batch_id=batch_id,
        )

    def execute_cumulative_run(
        self, request: _contracts.ShippedPORunRequest
    ) -> _contracts.ShippedPORunResult:
        self._runtime_prior_result = None
        if isinstance(request, _contracts.ShippedPORunRequest):
            state_path = request.state_directory / "state.json"
            try:
                prior_state = _core._load_state(state_path)
            except Exception:
                prior_state = None
            if isinstance(prior_state, Mapping) and isinstance(
                prior_state.get("normalized_result"), Mapping
            ):
                self._runtime_prior_result = copy.deepcopy(
                    prior_state["normalized_result"]
                )
        try:
            return _contracts.execute_cumulative_run(self, request)
        finally:
            self._runtime_prior_result = None
            self._runtime_context_explicit = False


__all__ = tuple(
    sorted(
        name
        for name in globals()
        if not name.startswith("_")
        and name
        not in {
            "copy",
            "re",
            "date",
            "Path",
            "Mapping",
            "Sequence",
            "AITextMaterial",
            "AITextRequest",
            "AITextResponse",
        }
    )
)
