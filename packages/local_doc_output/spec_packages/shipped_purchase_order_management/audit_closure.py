"""Install the final DEV1 deterministic authority closures on the public runtime."""

from __future__ import annotations

from typing import Mapping

from .audit_delta import install_delta_contracts
from .audit_history import install_history_contracts
from .audit_trace import install_trace_contracts


def install_audit_closure(runtime: object) -> None:
    if getattr(runtime, "_DEV1_AUDIT_CLOSURE_INSTALLED", False):
        return

    core = runtime._core
    package_class = runtime.ShippedPurchaseOrderManagementSpecificationPackage
    original_build_request = package_class.build_ai_request

    item_sources = install_delta_contracts(runtime)
    mapping_candidates, reject_model_history_facts = install_history_contracts(
        runtime, item_sources
    )
    install_trace_contracts(runtime, mapping_candidates)

    def delta_request(self, source_materials):
        # Incremental AI sees only changed materials. Prior normalized facts are
        # retained and merged deterministically after the response.
        previous = getattr(self, "_runtime_prior_result", None)
        self._runtime_prior_result = None
        try:
            return original_build_request(self, source_materials)
        finally:
            self._runtime_prior_result = previous

    def delta_response(self, response):
        if not isinstance(response, runtime.AITextResponse):
            raise TypeError("response must be an AITextResponse")
        raw = core._strict_json_loads(response.content)
        from .compact_refs import decode
        raw = decode(raw, getattr(self, "_source_ref_aliases", {}))
        from .order_identity import unique_line_ids
        raw = unique_line_ids(raw)
        from .invoice_versions import select, unique_block_ids
        active = {
            str(name)
            for name, entry in getattr(self, "_runtime_catalog", {}).items()
            if isinstance(entry, Mapping) and entry.get("active", True)
        }
        reject_model_history_facts(
            raw, getattr(self, "_runtime_historical_source_name", None)
        )
        material_names = set(self._source_material_names or ())
        prior = getattr(self, "_runtime_prior_result", None)
        if not isinstance(raw, dict) or not all(isinstance(raw.get(key), list) for key in ('documents', 'shipments', 'matches', 'unresolved')):
            return self._prepare_and_validate_raw(raw, source_material_names=tuple(material_names), full_role_gate=False)[0]
        unique_block_ids(raw)
        prior, selected, _ = select(prior, raw, active)
        if isinstance(prior, Mapping):
            # Validate cross-references against retained facts without returning
            # a model-authored complete result. The transaction later performs
            # the single authoritative merge using the same deterministic rule.
            validation_full = runtime.merge_changed_source_delta(
                prior,
                selected,
                changed_sources=material_names,
                rename_map={},
                current_source_names=active,
            )
            self._prepare_and_validate_raw(
                validation_full,
                source_material_names=None,
                full_role_gate=True,
            )
            return raw
        prepared, _ = self._prepare_and_validate_raw(
            selected,
            source_material_names=tuple(material_names),
            full_role_gate=False,
        )
        return raw if selected is not raw else prepared

    core._machine_log = runtime._disabled_legacy_machine_log
    package_class.build_ai_request = delta_request
    package_class.parse_ai_response = delta_response

    runtime._DEV1_AUDIT_CLOSURE_INSTALLED = True
