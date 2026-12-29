"""Deterministic changed-source delta and persistent registry contracts."""

from __future__ import annotations

import copy
from typing import Mapping

from .order_identity import document_sales_orders, separate_shared_orders


def install_delta_contracts(runtime: object):
    core = runtime._core
    contracts = runtime._contracts

    def item_sources(value: object) -> set[str]:
        result: set[str] = set()
        if isinstance(value, Mapping):
            for key, child in value.items():
                refs: list[object] | None = None
                if key == "source_refs" and isinstance(child, list):
                    refs = child
                elif key == "source_ref" and isinstance(child, str):
                    refs = [child]
                if refs is not None:
                    for reference in refs:
                        if isinstance(reference, str):
                            source = contracts._reference_source(reference)
                            if source is not None:
                                result.add(source)
                else:
                    result.update(item_sources(child))
        elif isinstance(value, list):
            for child in value:
                result.update(item_sources(child))
        return result

    def business_rename_map(
        prior: Mapping[str, object] | None,
        delta: Mapping[str, object],
        current_names: set[str],
    ) -> dict[str, str]:
        if not isinstance(prior, Mapping):
            return {}
        old_documents = {
            str(document["source_name"]): document
            for document in prior.get("documents", [])
            if isinstance(document, Mapping)
            and document.get("source_name")
            and str(document["source_name"]) not in current_names
        }
        result: dict[str, str] = {}
        for document in delta.get("documents", []):
            if not isinstance(document, Mapping):
                continue
            identity = document.get("business_identity")
            if identity is None or document.get("role") == "shipping_document":
                continue
            matches = [
                name
                for name, prior_document in old_documents.items()
                if prior_document.get("role") == document.get("role")
                and prior_document.get("business_identity") == identity
            ]
            if document.get("role") == "purchase_order":
                # 采购单号相同、销售订单不同的是另一张采购单，不是旧单改了文件名。
                sales = document_sales_orders(delta, document.get("source_name"), core, item_sources)
                matches = [name for name in matches
                           if not sales or not (old := document_sales_orders(prior, name, core, item_sources)) or sales & old]
            if len(matches) == 1 and matches[0] != document.get("source_name"):
                result[matches[0]] = str(document["source_name"])
        return result

    def merge_changed_source_delta(
        prior: Mapping[str, object] | None,
        delta: Mapping[str, object],
        *,
        changed_sources: set[str],
        rename_map: Mapping[str, str],
        current_source_names: set[str] | None = None,
        internal_id_evidence: list | None = None,
    ) -> dict[str, object]:
        """Merge changed-source facts without confusing independent internal IDs."""
        changed = set(changed_sources)
        delta_documents = [copy.deepcopy(dict(item)) for item in delta.get("documents", [])
                           if isinstance(item, Mapping)]
        if {str(item.get("source_name")) for item in delta_documents} != changed:
            raise core.ShippedPOValidationError(
                "incremental delta documents must equal the changed material set"
            )
        contracts._internal_objects(delta)
        if prior is None:
            return copy.deepcopy(dict(delta))
        effective_rename = dict(rename_map)
        effective_rename.update(business_rename_map(
            prior, delta,
            set(current_source_names or getattr(runtime, "_DEV1_CURRENT_SOURCE_NAMES", changed)),
        ))
        if isinstance(rename_map, dict):
            rename_map.update(effective_rename)
        retained = contracts.remap_result_sources(prior, effective_rename)
        sections = ("shipments", "purchase_orders", "logistics_records", "payment_rules",
                    "customs_type_rules", "historical_rows", "unresolved")
        kept = {section: [copy.deepcopy(dict(item)) for item in retained.get(section, [])
                          if isinstance(item, Mapping) and not (item_sources(item) & changed)]
                for section in sections}
        kept["documents"] = [copy.deepcopy(dict(item)) for item in retained.get("documents", [])
                             if isinstance(item, Mapping) and str(item.get("source_name")) not in changed]
        kept["unresolved"] = contracts._retained_internal_issues(retained, kept)
        # 同号的不同采购单在合并前分开，后来一张不会挤掉已保存的那张及其配对。
        delta = copy.deepcopy(dict(delta))
        matched = {**{name: kept[name] for name in ("shipments", "purchase_orders")},
                   "matches": [copy.deepcopy(dict(item)) for item in retained.get("matches", [])]}
        separate_shared_orders(core, matched, delta)
        retained = {**retained, "matches": matched["matches"]}
        delta = contracts._isolate_internal_ids(delta, kept, evidence=internal_id_evidence,
                                               external_references=True)
        result = {"schema_version": core.AI_RESPONSE_SCHEMA_VERSION,
                  "documents": kept["documents"] + delta_documents}
        for section in sections:
            incoming = []
            for raw in delta.get(section, []):
                if not isinstance(raw, Mapping):
                    continue
                item = copy.deepcopy(dict(raw))
                sources = item_sources(item)
                if section != "unresolved" and not sources:
                    raise core.ShippedPOValidationError(
                        f"incremental {section} item lacks changed-source evidence"
                    )
                outside = sorted(sources - changed)
                if outside:
                    raise core.ShippedPOValidationError(
                        f"incremental {section} rewrites retained sources: {outside}"
                    )
                incoming.append(item)
            # Preserve mapping conflicts as evidence, rather than key-collapsing them.
            result[section] = kept[section] + incoming
        changed_invoices = {core.normalize_invoice_no(item["invoice_no"])
                            for item in delta.get("shipments", [])}
        changed_pos = {core.normalize_purchase_order_no(item["purchase_order_no"])
                       for item in delta.get("purchase_orders", [])}
        kept_objects = contracts._internal_objects(kept)
        kept_pos = {core.normalize_purchase_order_no(item["purchase_order_no"])
                    for item in kept["purchase_orders"]}

        def affected(match):
            return (core.normalize_invoice_no(match["invoice_no"]) in changed_invoices
                    or core.normalize_purchase_order_no(match["purchase_order_no"]) in changed_pos)

        matches = []
        for match in retained.get("matches", []):
            block, line = contracts._match_internal_keys(match)
            if (not affected(match) and block in kept_objects and (line is None or line in kept_objects)
                    and core.normalize_purchase_order_no(match["purchase_order_no"]) in kept_pos):
                matches.append(copy.deepcopy(dict(match)))
        for match in delta.get("matches", []):
            if not affected(match):
                raise core.ShippedPOValidationError(
                    "incremental match is not anchored to a changed shipment or PO"
                )
            matches.append(copy.deepcopy(dict(match)))
        result["matches"] = matches
        return result

    def persistent_registry(
        structured: Mapping[str, object],
        *,
        source_hashes: Mapping[str, str],
        prior_state: Mapping[str, object] | None,
        batch_id: str,
        rename_map: Mapping[str, str],
    ) -> dict[str, dict[str, object]]:
        raw_prior = prior_state.get("documents") if isinstance(prior_state, Mapping) else {}
        prior = {
            str(name): copy.deepcopy(dict(entry))
            for name, entry in raw_prior.items()
            if isinstance(raw_prior, Mapping)
            and isinstance(name, str)
            and isinstance(entry, Mapping)
        }
        inverse_rename = {new: old for old, new in rename_map.items()}
        registry: dict[str, dict[str, object]] = {}
        current_document_names: set[str] = set()
        batch = 1 + max((entry.get("first_seen_batch", 0) for entry in prior.values()), default=0)
        for document in structured.get("documents", []):
            if not isinstance(document, Mapping):
                continue
            name = str(document["source_name"])
            current_document_names.add(name)
            old_name = inverse_rename.get(name, name)
            old = prior.get(old_name) or prior.get(name)
            if old is None and document.get("role") != "shipping_document" and document.get("business_identity") is not None:
                candidates = [
                    entry
                    for entry in prior.values()
                    if entry.get("role") == document.get("role")
                    and entry.get("business_identity") == document.get("business_identity")
                ]
                old = candidates[0] if len(candidates) == 1 else None
            current_sha = source_hashes.get(name)
            active = current_sha is not None
            stored_sha = (
                current_sha
                if active
                else old.get("content_sha256")
                if isinstance(old, Mapping)
                else None
            )
            if not active:
                classification = "absent-from-current-input"
            elif document.get("role") == "unrecognized":
                classification = "unresolved"
            elif old is None:
                classification = "new"
            elif old_name != name and old.get("content_sha256") == current_sha:
                classification = "renamed-same-content"
            elif old.get("content_sha256") == current_sha:
                classification = "unchanged"
            elif old.get("semantic_fingerprint") == document.get("semantic_fingerprint"):
                classification = "byte-changed-semantic-unchanged"
            else:
                classification = "byte-changed-semantic-changed"
            known_names = {name}
            if isinstance(old, Mapping):
                known_names.update(str(item) for item in old.get("known_names", []))
                known_names.add(old_name)
            registry[name] = {
                "byte_identity": stored_sha,
                "content_sha256": stored_sha,
                "semantic_identity": document.get("semantic_fingerprint"),
                "semantic_fingerprint": document.get("semantic_fingerprint"),
                "business_identity": document.get("business_identity"),
                "role": document.get("role"),
                "known_names": sorted(known_names),
                "active": active,
                "classification": classification,
                "affected_scope": contracts._document_scope(document, structured),
                "normalized_facts": contracts._facts_for_source(structured, name),
                "last_successful_batch_id": batch_id,
            }
            if document.get("role") == "shipping_document":
                known = old and old.get("content_sha256") == stored_sha
                registry[name]["first_seen_batch"] = old.get("first_seen_batch", 0) if known else batch
                if known and old.get("pending_selection") and not active:
                    registry[name]["pending_selection"] = True
        for old_name, old in prior.items():
            new_name = rename_map.get(old_name, old_name)
            if new_name in current_document_names or new_name in registry:
                continue
            entry = copy.deepcopy(old)
            entry["active"] = False
            entry["classification"] = "absent-from-current-input"
            entry["last_successful_batch_id"] = batch_id
            registry[new_name] = entry
        return registry

    contracts.merge_structured_results = merge_changed_source_delta
    contracts.build_document_registry = persistent_registry
    runtime.item_sources = item_sources
    runtime.merge_changed_source_delta = merge_changed_source_delta
    runtime.build_persistent_registry = persistent_registry
    return item_sources
