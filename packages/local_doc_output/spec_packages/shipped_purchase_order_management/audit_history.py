"""Deterministic historical-output authority and row-state contracts."""

from __future__ import annotations

import copy
from typing import Mapping, Sequence

from .order_identity import order_for_row


def install_history_contracts(runtime: object, item_sources):
    core = runtime._core
    contracts = runtime._contracts
    original_build = core._build_document_data

    def mapping_candidates(
        normalized: Mapping[str, object], row: Mapping[str, object]
    ) -> dict[str, list[Mapping[str, object]]]:
        invoice = str(row.get("发票号") or "")
        shipment = next(
            (
                item
                for item in normalized.get("shipments", [])
                if str(item.get("invoice_no")) == invoice
            ),
            None,
        )
        purchase_order = order_for_row(core, normalized, row)
        supplier = purchase_order.get("supplier_name") if isinstance(purchase_order, Mapping) else None
        payment = [
            item
            for item in normalized.get("payment_rules", [])
            if supplier is not None
            and str(item.get("supplier_name", "")).casefold() == str(supplier).casefold()
        ]
        logistics = [
            item
            for item in normalized.get("logistics_records", [])
            if str(item.get("invoice_no")) == invoice
        ]
        return {
            "sales": logistics,
            "payment": payment,
            "customs": logistics,
        }

    def normal_authority_fields(
        normalized: Mapping[str, object], row: Mapping[str, object]
    ) -> set[str]:
        invoice = str(row.get("发票号") or "")
        authority = {"发票号", "应付货款"}
        shipment_exists = any(
            str(item.get("invoice_no")) == invoice
            for item in normalized.get("shipments", [])
        )
        purchase_order_exists = order_for_row(core, normalized, row) is not None
        if shipment_exists:
            authority.add("销售订单编号")
        if purchase_order_exists:
            authority.update(
                {
                    "下单日期",
                    "供应商名称",
                    "采购订单号",
                    "产品",
                    "采购数量",
                    "采购金额",
                    "币种1", "币种2", "币种3", "币种4",
                    "是否含税",
                    "采购出货数量",
                    "采购出货金额",
                }
            )
        candidates = mapping_candidates(normalized, row)
        if candidates["sales"]:
            authority.update({"销售", "装柜时间"})
        if candidates["payment"]:
            authority.update({"付款条款", "应付到期日"})
        if candidates["customs"]:
            authority.update({"报关公司抬头", "报关公司类型"})
        return authority

    def reject_model_history_facts(raw: Mapping[str, object], history_name: str | None) -> None:
        if history_name is None:
            return
        for section in (
            "shipments",
            "purchase_orders",
            "logistics_records",
            "payment_rules",
            "customs_type_rules",
        ):
            if any(
                history_name in item_sources(item)
                for item in raw.get(section, [])
                if isinstance(item, Mapping)
            ):
                raise core.ShippedPOValidationError(
                    "historical output cannot become model-authored normal-source facts"
                )

    def inject_deterministic_history(
        raw: Mapping[str, object],
        *,
        historical_source_name: str | None,
        historical_rows: Sequence[Mapping[str, object]] | None,
        historical_sha256: str | None = None,
    ) -> dict[str, object]:
        del historical_sha256
        reject_model_history_facts(raw, historical_source_name)
        return contracts.inject_historical_authority(
            raw,
            historical_source_name=historical_source_name,
            historical_rows=historical_rows,
        )

    def build_document_data_with_history(
        structured: Mapping[str, object],
        *,
        current_rows: Sequence[Mapping[str, object]],
        prior_state: Mapping[str, object] | None,
        source_hashes: Mapping[str, str] | None,
        batch_id: str,
        quantity_context: Mapping[str, object] | None = None,
        materials=(),
        apply_logistics_fields: bool = True,
        logistics_service=None,
    ) -> dict[str, object]:
        data = original_build(
            structured,
            current_rows=current_rows,
            prior_state=prior_state,
            source_hashes=source_hashes,
            batch_id=batch_id,
            quantity_context=quantity_context, materials=materials,
            apply_logistics_fields=False,
        )
        history = {
            core._row_key(item["values"]): dict(item["values"])
            for item in structured.get("historical_rows", [])
            if isinstance(item, Mapping)
        }
        current = {
            core._row_key(row): core._normalize_historical_values(dict(row), "current-output")
            for row in current_rows
        }
        prior_rows, _ = core._state_rows(prior_state)
        prior_placeholder_invoices = {
            core.normalize_invoice_no(row.get("发票号"))
            for row in prior_rows.values()
            if row.get("采购订单号") in (None, "")
        }
        current_placeholder_invoices = {
            core.normalize_invoice_no(row.get("发票号"))
            for row in current.values()
            if row.get("采购订单号") in (None, "")
        }
        output_by_key = {
            core._row_key(row): row for row in data["output_one_rows"]
        }
        events: list[dict[str, object]] = []

        # Historical rows remain a lower-authority baseline; normal source facts
        # override only their owned fields and never imply deletion.
        for key, historical in history.items():
            row = output_by_key.get(key)
            if row is None:
                if (historical.get("采购订单号") and core.row_type(historical) == "placeholder"
                        and key.split("|", 1)[0] in data.get("recalculated_invoices", ())
                        and not any(historical.get(field) for field in core.MANUAL_FIELDS if field != "币种3")):
                    continue  # 历史表带来的空占位行：这票已按单据重算，不属于它的采购单不再占行。
                row = copy.deepcopy(historical)
                row["应付货款"] = core._payable_amount(row)
                data["output_one_rows"].append(row)
                output_by_key[key] = row
                events.append({"type": "historical_row_imported", "row_key": key})
            for field in core.MANUAL_FIELDS:
                if key in current:
                    chosen = current[key].get(field)
                elif key in prior_rows:
                    chosen = prior_rows[key].get(field)
                else:
                    chosen = historical.get(field)
                row[field] = chosen
                if key not in current and key not in prior_rows and chosen not in (None, ""):
                    events.append(
                        {"type": "historical_field_fallback", "row_key": key, "field": field}
                    )
            authority = normal_authority_fields(structured, row)
            for field in core.SYSTEM_FIELDS:
                if (
                    field not in authority
                    and row.get(field) in (None, "")
                    and historical.get(field) not in (None, "")
                ):
                    row[field] = historical[field]
                    events.append(
                        {"type": "historical_field_fallback", "row_key": key, "field": field}
                    )
            row["应付货款"] = core._payable_amount(row)

        # A formal row, including a legal historical row, supersedes the Invoice
        # placeholder without treating missing input as a deletion signal.
        formal_invoices = {
            core.normalize_invoice_no(row.get("发票号"))
            for row in data["output_one_rows"]
            if row.get("采购订单号") not in (None, "")
        }
        def row_type(row):
            return core.row_type(row, data["state"]["rows"].get(core._row_key(row), {}).get("row_type"))

        # 只有发票信息的占位行与其他行并存到这票的货都找到采购单为止；历史表补来其余行后也移除。
        partial = data.pop("partial_placeholders", {})
        recalculated = data.pop("recalculated_invoices", set())
        formal_keys: dict[str, set[str]] = {}
        prior_formal = {row.get("发票号") for row in prior_rows.values() if row.get("采购订单号") not in (None, "")}
        for row in data["output_one_rows"]:
            if row.get("采购订单号") not in (None, ""):
                formal_keys.setdefault(core.normalize_invoice_no(row.get("发票号")), set()).add(core._row_key(row))

        def coexists(invoice, key):
            if key in partial:
                return formal_keys.get(invoice, set()) <= partial[key]
            return (invoice not in recalculated and key in prior_rows and invoice in prior_formal
                    and formal_keys.get(invoice, set()) <= set(prior_rows))

        replaced_invoices: set[str] = set()
        coexisting: set[str] = set()
        kept_rows: list[dict[str, object]] = []
        for row in data["output_one_rows"]:
            invoice = core.normalize_invoice_no(row.get("发票号"))
            if row.get("采购订单号") in (None, "") and invoice in formal_invoices:
                if coexists(invoice, core._row_key(row)):
                    coexisting.add(invoice)
                    kept_rows.append(row)
                    continue
                events.append(
                    {
                        "type": "placeholder_replaced",
                        "invoice_no": invoice,
                        "formal_row_keys": sorted(
                            core._row_key(candidate)
                            for candidate in data["output_one_rows"]
                            if core.normalize_invoice_no(candidate.get("发票号")) == invoice
                            and candidate.get("采购订单号") not in (None, "")
                        ),
                    }
                )
                replaced_invoices.add(invoice)
                continue
            kept_rows.append(row)
        for invoice in sorted(
            (prior_placeholder_invoices | current_placeholder_invoices)
            & formal_invoices
            - replaced_invoices
            - coexisting
        ):
            events.append(
                {
                    "type": "placeholder_replaced",
                    "invoice_no": invoice,
                    "formal_row_keys": sorted(
                        core._row_key(candidate)
                        for candidate in data["output_one_rows"]
                        if core.normalize_invoice_no(candidate.get("发票号")) == invoice
                        and candidate.get("采购订单号") not in (None, "")
                    ),
                }
            )
        for row in kept_rows:
            po = order_for_row(core, structured, row)
            if po is not None:
                currency = core._currency.po_currency(po)
                row["币种1"] = row["币种2"] = row["币种4"] = currency
                core._currency.bind_prepaid(row, currency)
            core._currency.report_row(row, data["unresolved"])
            row["应付货款"] = core._payable_amount(row)
        if apply_logistics_fields:
            from . import logistics as _logistics
            history_keys = set((prior_state or {}).get("history_row_keys", []) or []) | set(history)
            by_key = {core._row_key(row): row for row in kept_rows}
            outcome = _logistics.apply_logistics(
                by_key, structured, prior_state, data["unresolved"], service=logistics_service,
                import_authority=lambda key: key in history_keys,
                placeholders={key for key, row in by_key.items() if row_type(row) == "placeholder"},
            )
            for row in kept_rows:
                row["应付货款"] = core._payable_amount(row)
            _logistics.persist(data["state"], outcome)
            data["state"]["history_row_keys"] = sorted(key for key in history_keys if key in by_key)
            data["logistics_trace"] = outcome.trace
        data["output_one_rows"] = kept_rows
        data["output_two_rows"] = core._output_two_rows(kept_rows)

        current_state: dict[str, object] = {}
        row_order: list[str] = []
        for row in kept_rows:
            key = core._row_key(row)
            row_order.append(key)
            current_state[key] = {
                "row_type": row_type(row),
                "values": core._serialize_state_row(row),
                "system_snapshot": {
                    field: core._json_value(row.get(field)) for field in core.SYSTEM_FIELDS
                },
                "manual_snapshot": {
                    field: core._json_value(row.get(field)) for field in core.MANUAL_FIELDS
                },
                "last_successful_batch_id": batch_id,
            }
        data["state"]["rows"] = current_state
        data["state"]["row_order"] = row_order

        before = {key: core._serialize_state_row(value) for key, value in prior_rows.items()}
        after = {key: entry["values"] for key, entry in current_state.items()}
        for key in sorted(set(after) - set(before)):
            events.append({"type": "state_row_added", "row_key": key})
        for key in sorted(set(before) - set(after)):
            events.append({"type": "state_row_removed", "row_key": key})
        for key in sorted(set(before) & set(after)):
            if before[key] != after[key]:
                events.append({"type": "state_row_updated", "row_key": key})
        data["events"].extend(events)

        summary = data["summary"]
        summary["added_row_count"] = len(set(after) - set(before))
        summary["removed_row_count"] = len(set(before) - set(after))
        summary["updated_row_count"] = sum(
            before[key] != after[key] for key in set(before) & set(after)
        )
        summary["unchanged_row_count"] = sum(
            before[key] == after[key] for key in set(before) & set(after)
        )
        summary["placeholder_row_count"] = sum(
            entry["row_type"] == "placeholder" for entry in current_state.values()
        )
        summary["row_count"] = len(kept_rows)
        summary["blank_system_field_count"] = sum(
            1
            for row in kept_rows
            for field in core.SYSTEM_FIELDS
            if row.get(field) in (None, "")
        )
        return data

    core._build_document_data = build_document_data_with_history
    runtime.mapping_candidates = mapping_candidates
    runtime.normal_authority_fields = normal_authority_fields
    runtime.reject_model_history_facts = reject_model_history_facts
    runtime.inject_deterministic_history = inject_deterministic_history
    runtime.build_document_data_with_history = build_document_data_with_history
    return mapping_candidates, reject_model_history_facts
