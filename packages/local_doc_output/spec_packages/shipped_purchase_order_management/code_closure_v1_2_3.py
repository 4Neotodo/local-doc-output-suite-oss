"""DEV1 v1.2.3 code-level contract closure.

This module performs only deterministic repository-code closure.  It does not
claim that real workbooks, platform-specific replacement semantics, or model
semantic quality have been validated.
"""

from __future__ import annotations

import copy
import json
from datetime import date, datetime
from decimal import Decimal
from typing import Mapping, Sequence


TRACE_CONTRACT_VERSION = "shipped-po-machine-trace:v3"


def _json_scalar(value: object) -> object:
    if isinstance(value, (date, datetime)):
        return value.isoformat()
    if isinstance(value, Decimal):
        return format(value, "f")
    return value


def _business_payload(value: object) -> object:
    """Return a stable payload with transport/evidence identity removed."""

    if isinstance(value, Mapping):
        return {
            str(key): _business_payload(child)
            for key, child in sorted(value.items(), key=lambda item: str(item[0]))
            if key
            not in {
                "source_ref",
                "source_refs",
                "issues",
                "semantic_fingerprint",
                "semantic_identity",
                "byte_identity",
                "content_sha256",
                "known_names",
                "active",
                "classification",
                "last_successful_batch_id",
            }
        }
    if isinstance(value, (list, tuple)):
        children = [_business_payload(child) for child in value]
        return sorted(
            children,
            key=lambda child: json.dumps(
                child, ensure_ascii=False, sort_keys=True, separators=(",", ":")
            ),
        )
    return _json_scalar(value)


def _signatures(
    result: Mapping[str, object] | None,
    section: str,
    source_name: str,
    item_sources,
) -> tuple[str, ...]:
    if not isinstance(result, Mapping):
        return ()
    signatures = []
    for item in result.get(section, []):
        if not isinstance(item, Mapping) or source_name not in item_sources(item):
            continue
        signatures.append(
            json.dumps(
                _business_payload(item),
                ensure_ascii=False,
                sort_keys=True,
                separators=(",", ":"),
            )
        )
    return tuple(sorted(signatures))


def _source_linked_identities(
    result: Mapping[str, object] | None,
    source_name: str,
    item_sources,
) -> dict[str, set[str]]:
    identities = {
        "invoices": set(),
        "blocks": set(),
        "purchase_orders": set(),
        "lines": set(),
        "customers": set(),
        "suppliers": set(),
    }
    if not isinstance(result, Mapping):
        return identities
    for shipment in result.get("shipments", []):
        if not isinstance(shipment, Mapping) or source_name not in item_sources(shipment):
            continue
        identities["invoices"].add(str(shipment.get("invoice_no")))
        if shipment.get("customer_code") not in (None, ""):
            identities["customers"].add(str(shipment["customer_code"]))
        for block in shipment.get("blocks", []):
            if isinstance(block, Mapping) and block.get("block_id") not in (None, ""):
                identities["blocks"].add(str(block["block_id"]))
    for purchase_order in result.get("purchase_orders", []):
        if (
            not isinstance(purchase_order, Mapping)
            or source_name not in item_sources(purchase_order)
        ):
            continue
        identities["purchase_orders"].add(str(purchase_order.get("purchase_order_no")))
        if purchase_order.get("supplier_name") not in (None, ""):
            identities["suppliers"].add(str(purchase_order["supplier_name"]))
        for line in purchase_order.get("lines", []):
            if isinstance(line, Mapping) and line.get("line_id") not in (None, ""):
                identities["lines"].add(str(line["line_id"]))
    return identities


def _relevant_match_signatures(
    result: Mapping[str, object] | None,
    identities: Mapping[str, set[str]],
) -> tuple[str, ...]:
    if not isinstance(result, Mapping):
        return ()
    signatures = []
    for match in result.get("matches", []):
        if not isinstance(match, Mapping):
            continue
        relevant = (
            str(match.get("invoice_no")) in identities["invoices"]
            or str(match.get("shipment_block_id")) in identities["blocks"]
            or str(match.get("purchase_order_no")) in identities["purchase_orders"]
            or str(match.get("purchase_order_line_id")) in identities["lines"]
        )
        if relevant:
            signatures.append(
                json.dumps(
                    _business_payload(match),
                    ensure_ascii=False,
                    sort_keys=True,
                    separators=(",", ":"),
                )
            )
    return tuple(sorted(signatures))


def _items_with_values(
    result: Mapping[str, object] | None,
    section: str,
) -> list[Mapping[str, object]]:
    if not isinstance(result, Mapping):
        return []
    return [
        item
        for item in result.get(section, [])
        if isinstance(item, Mapping)
    ]


def affected_invoices_from_business_diff(
    prior: Mapping[str, object] | None,
    merged: Mapping[str, object],
    *,
    changed_sources: set[str],
    item_sources,
) -> set[str]:
    """Select refresh scope from normalized business differences, not bytes."""

    if prior is None:
        return {
            str(shipment["invoice_no"])
            for shipment in merged.get("shipments", [])
            if isinstance(shipment, Mapping) and shipment.get("invoice_no") is not None
        }

    affected_invoices: set[str] = set()
    changed_po_numbers: set[str] = set()
    changed_customers: set[str] = set()
    changed_suppliers: set[str] = set()

    fact_sections = (
        "shipments",
        "purchase_orders",
        "logistics_records",
        "payment_rules",
        "customs_type_rules",
        "historical_rows",
    )

    for source_name in changed_sources:
        changed_sections = {
            section
            for section in fact_sections
            if _signatures(prior, section, source_name, item_sources)
            != _signatures(merged, section, source_name, item_sources)
        }
        linked_prior = _source_linked_identities(prior, source_name, item_sources)
        linked_merged = _source_linked_identities(merged, source_name, item_sources)
        linked = {
            name: linked_prior[name] | linked_merged[name]
            for name in linked_prior
        }

        if "shipments" in changed_sections:
            affected_invoices.update(linked["invoices"])
            changed_customers.update(linked["customers"])
        if "purchase_orders" in changed_sections:
            changed_po_numbers.update(linked["purchase_orders"])
            changed_suppliers.update(linked["suppliers"])
        if "logistics_records" in changed_sections:
            for result in (prior, merged):
                for record in _items_with_values(result, "logistics_records"):
                    if source_name in item_sources(record) and record.get("invoice_no") not in (None, ""):
                        affected_invoices.add(str(record["invoice_no"]))
        if "payment_rules" in changed_sections:
            for result in (prior, merged):
                for rule in _items_with_values(result, "payment_rules"):
                    if source_name in item_sources(rule):
                        supplier = rule.get("supplier_name")
                        if supplier not in (None, ""):
                            changed_suppliers.add(str(supplier))
        if "historical_rows" in changed_sections:
            for result in (prior, merged):
                for historical in _items_with_values(result, "historical_rows"):
                    if source_name not in item_sources(historical):
                        continue
                    values = historical.get("values")
                    if not isinstance(values, Mapping):
                        continue
                    if values.get("发票号") not in (None, ""):
                        affected_invoices.add(str(values["发票号"]))
                    if values.get("采购订单号") not in (None, ""):
                        changed_po_numbers.add(str(values["采购订单号"]))

        prior_matches = _relevant_match_signatures(prior, linked)
        merged_matches = _relevant_match_signatures(merged, linked)
        if prior_matches != merged_matches:
            for result in (prior, merged):
                if not isinstance(result, Mapping):
                    continue
                for match in result.get("matches", []):
                    if not isinstance(match, Mapping):
                        continue
                    if (
                        str(match.get("invoice_no")) in linked["invoices"]
                        or str(match.get("shipment_block_id")) in linked["blocks"]
                        or str(match.get("purchase_order_no"))
                        in linked["purchase_orders"]
                        or str(match.get("purchase_order_line_id")) in linked["lines"]
                    ):
                        affected_invoices.add(str(match.get("invoice_no")))

    purchase_orders: dict[str, Mapping[str, object]] = {}
    for result in (prior, merged):
        if not isinstance(result, Mapping):
            continue
        for purchase_order in result.get("purchase_orders", []):
            if isinstance(purchase_order, Mapping):
                purchase_orders[str(purchase_order.get("purchase_order_no"))] = purchase_order

    for result in (prior, merged):
        if not isinstance(result, Mapping):
            continue
        for shipment in result.get("shipments", []):
            if not isinstance(shipment, Mapping):
                continue
            customer = shipment.get("customer_code")
            if customer not in (None, "") and str(customer) in changed_customers:
                affected_invoices.add(str(shipment.get("invoice_no")))
        for match in result.get("matches", []):
            if not isinstance(match, Mapping):
                continue
            po_no = str(match.get("purchase_order_no"))
            purchase_order = purchase_orders.get(po_no)
            supplier = (
                purchase_order.get("supplier_name")
                if isinstance(purchase_order, Mapping)
                else None
            )
            if po_no in changed_po_numbers or (
                supplier not in (None, "") and str(supplier) in changed_suppliers
            ):
                affected_invoices.add(str(match.get("invoice_no")))

    affected_invoices.discard("None")
    return affected_invoices


def validate_changed_source_delta(
    delta: Mapping[str, object],
    *,
    changed_sources: set[str],
    catalog: Mapping[str, Mapping[str, object]],
    required_roles: Mapping[str, str],
    historical_source_name: str | None,
    item_sources,
    error_type,
) -> dict[str, object]:
    """Validate the evidence boundary of a changed-source-only model delta."""

    del historical_source_name
    documents = [
        document
        for document in delta.get("documents", [])
        if isinstance(document, Mapping)
    ]
    names = {str(document.get("source_name")) for document in documents}
    if names != set(changed_sources):
        raise error_type("incremental delta documents must equal the changed source set")
    for document in documents:
        name = str(document.get("source_name"))
        if name not in catalog:
            raise error_type(f"incremental delta references unbound source {name!r}")
        expected_role = required_roles.get(name)
        if expected_role is not None and document.get("role") != expected_role:
            raise error_type(
                f"incremental source {name!r} declares role {document.get('role')!r}, "
                f"expected {expected_role!r}"
            )
    for section in (
        "shipments",
        "purchase_orders",
        "logistics_records",
        "payment_rules",
        "customs_type_rules",
        "historical_rows",
    ):
        for item in delta.get(section, []):
            if not isinstance(item, Mapping):
                continue
            sources = item_sources(item)
            if not sources:
                raise error_type(f"incremental {section} item lacks changed-source evidence")
            outside = sorted(sources - set(changed_sources))
            if outside:
                raise error_type(
                    f"incremental {section} rewrites unchanged source facts: {outside}"
                )
    return copy.deepcopy(dict(delta))


def _trace_row_state_changes(data: Mapping[str, object]) -> dict[str, list[str]]:
    changes = {"added": [], "updated": [], "removed": [], "unchanged": []}
    for event in data.get("events", []):
        if not isinstance(event, Mapping):
            continue
        event_type = event.get("type")
        row_key = event.get("row_key")
        if row_key is None:
            continue
        if event_type == "state_row_added":
            changes["added"].append(str(row_key))
        elif event_type == "state_row_updated":
            changes["updated"].append(str(row_key))
        elif event_type == "state_row_removed":
            changes["removed"].append(str(row_key))
    current_keys = {
        str(row.get("发票号")) + "|"
        + (
            "<placeholder>"
            if row.get("采购订单号") in (None, "")
            else str(row.get("采购订单号"))
        )
        for row in data.get("output_one_rows", [])
        if isinstance(row, Mapping)
    }
    changed_current = set(changes["added"]) | set(changes["updated"])
    changes["unchanged"] = sorted(current_keys - changed_current)
    for name in changes:
        changes[name] = sorted(set(changes[name]))
    return changes


def install_v1_2_3_code_closure(runtime: object) -> None:
    """Install one public code contract after the v1.2.2 closure modules."""

    if getattr(runtime, "_DEV1_V1_2_3_CODE_CLOSURE_INSTALLED", False):
        return

    core = runtime._core
    contracts = runtime._contracts

    core._machine_log = runtime._disabled_legacy_machine_log

    item_sources = runtime.item_sources
    persistent_registry = runtime.build_persistent_registry

    def affected(
        prior: Mapping[str, object] | None,
        merged: Mapping[str, object],
        *,
        changed_sources: set[str],
    ) -> set[str]:
        numbers = affected_invoices_from_business_diff(
            prior,
            merged,
            changed_sources=changed_sources,
            item_sources=item_sources,
        )
        return {runtime._core.normalize_invoice_no(number) for number in numbers}

    def validate_delta(
        delta: Mapping[str, object],
        *,
        changed_sources: set[str],
        catalog: Mapping[str, Mapping[str, object]],
        required_roles: Mapping[str, str],
        historical_source_name: str | None,
    ) -> dict[str, object]:
        return validate_changed_source_delta(
            delta,
            changed_sources=changed_sources,
            catalog=catalog,
            required_roles=required_roles,
            historical_source_name=historical_source_name,
            item_sources=item_sources,
            error_type=core.ShippedPOValidationError,
        )

    previous_trace = contracts.build_machine_trace

    def trace_v3(**kwargs: object) -> dict[str, object]:
        trace = previous_trace(**kwargs)
        data = kwargs["data"]
        trace["schema_version"] = TRACE_CONTRACT_VERSION
        trace["trace_contract_version"] = TRACE_CONTRACT_VERSION
        accepted_matches = [
            copy.deepcopy(dict(item))
            for item in trace.get("accepted_matches", [])
            if isinstance(item, Mapping)
        ]
        for row in trace.get("rows", []):
            if not isinstance(row, dict):
                continue
            selections = row.get("mapping_selections")
            if not isinstance(selections, Mapping):
                selections = {}
            row["mapping_selections"] = copy.deepcopy(dict(selections))
            row["selected_mappings"] = copy.deepcopy(dict(selections))
            invoice_no = str(row.get("normalized_identity", {}).get("invoice_no"))
            purchase_order_no = row.get("normalized_identity", {}).get(
                "purchase_order_no"
            )
            evidence = []
            for match in accepted_matches:
                if str(match.get("invoice_no")) != invoice_no:
                    continue
                if purchase_order_no not in (None, "") and str(
                    match.get("purchase_order_no")
                ) != str(purchase_order_no):
                    continue
                declared_reason = (
                    match.get("reason")
                    or match.get("accepted_match_path")
                    or "declared-high-confidence-match"
                )
                evidence.append(
                    {
                        **copy.deepcopy(match),
                        "declared_reason": declared_reason,
                        "accepted_match_path": match.get("accepted_match_path")
                        or declared_reason,
                        "confidence": match.get("confidence") or "high",
                    }
                )
            row["match_evidence"] = evidence

        row_changes = _trace_row_state_changes(data)
        trace["row_state_changes"] = row_changes
        state_changes = trace.get("state_changes")
        if not isinstance(state_changes, dict):
            state_changes = {}
        state_changes["row_state_changes"] = copy.deepcopy(row_changes)
        trace["state_changes"] = state_changes
        trace["field_source_contract"] = (
            "Every output-one field is bound to source evidence, current/history "
            "manual authority, or an explicit deterministic formula."
        )
        return trace

    contracts.affected_invoices = affected
    contracts.MACHINE_TRACE_SCHEMA_VERSION = TRACE_CONTRACT_VERSION
    contracts.build_machine_trace = trace_v3

    runtime.affected_invoices = affected
    runtime.validate_changed_source_delta = validate_delta
    runtime.build_document_registry_preserving_absent = persistent_registry
    runtime.build_complete_machine_trace = trace_v3
    runtime.TRACE_CONTRACT_VERSION = TRACE_CONTRACT_VERSION
    runtime.TRACE_CLOSURE_VERSION = "shipped-po-dev1-v1.2.3-code-closure:v1"
    runtime._DEV1_V1_2_3_CODE_CLOSURE_INSTALLED = True
