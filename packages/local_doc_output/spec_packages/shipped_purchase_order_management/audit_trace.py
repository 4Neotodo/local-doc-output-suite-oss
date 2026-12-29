"""Audit-complete machine trace enrichment for shipped-PO runs."""

from __future__ import annotations

import copy
from datetime import date
from typing import Mapping, Sequence

from .order_identity import order_for_row, printed_no


def install_trace_contracts(runtime: object, mapping_candidates):
    core = runtime._core
    contracts = runtime._contracts
    original_trace = contracts.build_machine_trace

    def selected_mapping(
        entries: Sequence[Mapping[str, object]],
        event_date: date | None,
        value_fields: tuple[str, ...],
    ) -> dict[str, object]:
        selected, issue = core._effective_choice(
            entries, event_date=event_date, value_fields=value_fields
        )
        return {
            "status": "selected" if selected is not None else "unresolved",
            "issue": issue,
            "effective_date": (
                None
                if selected is None or selected.get("effective_date") is None
                else selected["effective_date"].isoformat()
            ),
            "source_refs": [] if selected is None else list(selected.get("source_refs", [])),
            "values": (
                None
                if selected is None
                else {field: selected.get(field) for field in value_fields}
            ),
        }

    def selected_customs(entries: Sequence[Mapping[str, object]]) -> dict[str, object]:
        identities = {
            (item.get("declaration_company_name"), item.get("declaration_company_type"))
            for item in entries
        }
        selected = entries[0] if entries and len(identities) == 1 else None
        return {
            "status": "selected" if selected is not None else "unresolved",
            "issue": None if selected is not None else "no or conflicting customs mapping",
            "source_refs": [] if selected is None else list(selected.get("source_refs", [])),
            "values": (
                None
                if selected is None
                else {
                    "declaration_company_name": selected.get("declaration_company_name"),
                    "declaration_company_type": selected.get("declaration_company_type"),
                }
            ),
        }

    def complete_machine_trace(**kwargs):
        trace = original_trace(**kwargs)
        normalized = kwargs["normalized"]
        raw = kwargs["structured_raw"]
        data = kwargs["data"]
        raw_shipments = list(raw.get("shipments", []))
        raw_purchase_orders = list(raw.get("purchase_orders", []))
        shipments = {
            str(item["invoice_no"]): item for item in normalized.get("shipments", [])
        }
        blocks = {
            str(block["block_id"]): block
            for shipment in normalized.get("shipments", [])
            for block in shipment.get("blocks", [])
        }
        lines = {
            str(line["line_id"]): line
            for purchase_order in normalized.get("purchase_orders", [])
            for line in purchase_order.get("lines", [])
        }
        matches_by_row: dict[tuple[str, str], list[Mapping[str, object]]] = {}
        for match in normalized.get("matches", []):
            if match.get("confidence") == "high":
                matches_by_row.setdefault(
                    (str(match["invoice_no"]), printed_no(match["purchase_order_no"])), []
                ).append(match)
        fallbacks = {
            (str(event["row_key"]), str(event["field"]))
            for event in data.get("events", [])
            if event.get("type") == "historical_field_fallback"
        }

        for row_trace, row in zip(trace.get("rows", []), data.get("output_one_rows", []), strict=True):
            invoice = str(row.get("发票号") or "")
            purchase_order_no = row.get("采购订单号")
            shipment = shipments.get(invoice)
            purchase_order = order_for_row(core, normalized, row)
            row_trace["raw_identity"] = {
                "invoice_no": next(
                    (
                        item.get("invoice_no")
                        for item in raw_shipments
                        if core.normalize_invoice_no(item.get("invoice_no")) == invoice
                    ),
                    None,
                ),
                "purchase_order_no": next(
                    (
                        printed_no(item.get("purchase_order_no"))
                        for item in raw_purchase_orders
                        if purchase_order_no not in (None, "")
                        and printed_no(core.normalize_purchase_order_no(item.get("purchase_order_no")))
                        == purchase_order_no
                    ),
                    None,
                ),
            }
            row_trace["normalized_identity"] = {
                "invoice_no": invoice,
                "purchase_order_no": purchase_order_no,
            }
            candidates = mapping_candidates(normalized, row)
            loading_value = row.get("装柜时间")
            event_date = (
                date.fromisoformat(str(loading_value)[:10]) if loading_value not in (None, "") else None
            )
            logistics_trace = dict((data.get("logistics_trace") or {}).get(str(row_trace.get("row_key")), {}))
            selections = {
                "sales": {"status": "selected" if logistics_trace.get("sales_refs") else "not-selected",
                          "source_refs": list(logistics_trace.get("sales_refs", [])),
                          "basis": "current-logistics-record"},
                "payment": selected_mapping(candidates["payment"], event_date, ("rule_text",)),
                "customs": {"status": "selected" if logistics_trace.get("customs_refs") else "not-selected",
                            "source_refs": list(logistics_trace.get("customs_refs", [])),
                            "pairs": logistics_trace.get("customs_pairs", [])},
                "loading": {"status": "selected" if logistics_trace.get("loading_refs") else "not-selected",
                            "source_refs": list(logistics_trace.get("loading_refs", [])),
                            "factory_links": logistics_trace.get("factory_links", [])},
            }
            row_trace["mapping_selections"] = selections

            shipping_refs = list(shipment.get("source_refs", [])) if isinstance(shipment, Mapping) else []
            purchase_order_refs = (
                list(purchase_order.get("source_refs", []))
                if isinstance(purchase_order, Mapping)
                else []
            )
            match_refs: list[str] = []
            for match in matches_by_row.get((invoice, str(purchase_order_no)), []):
                block = blocks.get(str(match.get("shipment_block_id")), {})
                line = lines.get(str(match.get("purchase_order_line_id")), {})
                match_refs.extend(str(ref) for ref in block.get("source_refs", []))
                match_refs.extend(str(ref) for ref in line.get("source_refs", []))
            match_refs = sorted(set(match_refs))
            selection = data['state'].get('sales_order_sources', {}).get(core._row_key(row), {})
            row_trace['sales_order_source'] = selection
            field_sources: dict[str, list[str]] = {
                '发票号': sorted(set(shipping_refs)),
                '销售订单编号': sorted({entry['source_ref'] for entry in selection.get('evidence', [])})
                            or selection.get('source_refs', []),
            }
            field_sources.update(
                {
                    field: sorted(set(purchase_order_refs))
                    for field in (
                        "下单日期",
                        "供应商名称",
                        "采购订单号",
                        "产品",
                        "采购数量",
                        "采购金额",
                        "币种1", "币种2", "币种4",
                        "是否含税",
                    )
                }
            )
            field_sources["采购出货数量"] = match_refs
            field_sources["采购出货金额"] = match_refs
            field_sources["销售"] = list(selections["sales"]["source_refs"])
            field_sources["装柜时间"] = list(selections["loading"]["source_refs"])
            field_sources["付款条款"] = list(selections["payment"]["source_refs"])
            field_sources["应付到期日"] = list(selections["payment"]["source_refs"])
            field_sources["报关公司抬头"] = list(selections["customs"]["source_refs"])
            field_sources["报关公司类型"] = list(selections["customs"]["source_refs"])
            for field in core.MANUAL_FIELDS:
                field_sources[field] = ["current-output:manual-field"]
            field_sources["应付货款"] = ["deterministic-formula:same-currency-shipment-minus-prepaid;RMB-expenses-excluded"]
            for field in core.OUTPUT_ONE_HEADERS:
                if (str(row_trace["row_key"]), field) in fallbacks:
                    field_sources[field] = ["historical_output_one"]
            row_trace["field_sources"] = field_sources

        trace["accepted_matches"] = [
            {
                "invoice_no": match["invoice_no"],
                "shipment_block_id": match["shipment_block_id"],
                "purchase_order_no": printed_no(match["purchase_order_no"]),
                "purchase_order_line_id": match["purchase_order_line_id"],
                "confidence": "high",
                "accepted_match_path": match.get("reason") or "declared-high-confidence-match",
                "source_evidence": sorted(
                    set(
                        list(blocks.get(str(match["shipment_block_id"]), {}).get("source_refs", []))
                        + list(lines.get(str(match.get("purchase_order_line_id")), {}).get("source_refs", []))
                    )
                ),
            }
            for match in normalized.get("matches", [])
            if match.get("confidence") == "high"
        ]
        trace["placeholder_and_restoration_events"] = [
            copy.deepcopy(dict(event))
            for event in data.get("events", [])
            if event.get("type")
            in {
                "placeholder_created",
                "placeholder_replaced",
                "row_restored",
                "historical_row_imported",
                "historical_manual_fields_imported",
                "historical_field_fallback",
                "state_recovered",
                "damaged_state_quarantined",
                "system_fields_restored",
            }
        ]
        trace["state_changes"] = {
            "affected_invoice_ids": data["state"].get("affected_invoice_ids", []),
            "row_events": [
                copy.deepcopy(dict(event))
                for event in data.get("events", [])
                if str(event.get("type", "")).startswith("state_row_")
            ],
        }
        return trace

    contracts.build_machine_trace = complete_machine_trace
    runtime.build_complete_machine_trace = complete_machine_trace
    return complete_machine_trace
