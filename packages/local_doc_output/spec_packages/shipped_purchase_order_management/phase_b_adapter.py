"""Cumulative business preparation over the existing Phase B transaction owner.

No formal file, state, backup transaction or Provider client is created here.
History is read from the explicitly declared input; retained facts and immutable
source references stay attached to the kernel's candidate state and reports.
"""
from __future__ import annotations

import copy
import json
import re
from collections.abc import Mapping
from datetime import date, datetime, timezone
from pathlib import Path

from local_doc_output.ai_structuring import AI_TEXT_GENERATION_CAPABILITY, AITextService
from local_doc_output.phase_b.canonical_json import parse_canonical_json_bytes
from local_doc_output.phase_b.errors import PhaseBError, diagnostic_stage
from local_doc_output.phase_b.materials import MaterialSnapshot
from local_doc_output.phase_b.manifest import read_phase_b_manifest
from local_doc_output.phase_b.runtime import (
    BudgetedAITextService, CandidateArtifact, PackageExecutionResult, PackageRunContext,
)
from local_doc_output.phase_b.workspaces import (
    WorkspaceLayout, ensure_contained, ensure_regular_file, validate_workspace,
)
from local_doc_output.source_materials import AITextMaterial, AIImageMaterial, validate_source_name
from local_doc_output.spec_packages import SpecificationPackageDescriptor

from . import implementation as _core
from . import order_identity as _orders
from . import invoice_versions as _versions
from .order_identity import order_for_row, printed_no
from . import runtime_contracts as _contracts
from . import semantic_regions as _semantic_regions

UPDATE_MATERIALS = ("shipping_documents", "purchase_orders", "logistics_records")
REFERENCE_MATERIALS = ("customs_type_reference", "payment_rule_reference")
INPUT_SLOT_LABELS = {
    "shipping_documents": "PL／Invoice 出货单据",
    "purchase_orders": "采购订单 PO",
    "logistics_records": "物流出货记录表（同一张持续更新的累计表）",
    "customs_type_reference": "报关公司抬头与类型对应表（基础档）",
    "payment_rule_reference": "付款条款和应付到期日计算对应表（基础档）",
}


def _text_material(snapshot: MaterialSnapshot) -> AITextMaterial:
    sections: list[str] = []
    for part in snapshot.content_view.parts:
        if part.text is not None:
            sections.append(part.text)
        elif part.binary_sha256 is not None:
            sections.append(
                "BINARY CONTENT PART "
                f"{part.index} {part.kind} {part.media_type} "
                f"SHA256 {part.binary_sha256}"
            )
    if not sections:
        raise ValueError(f"material {snapshot.material_id!r} has no readable content")
    images = tuple(
        AIImageMaterial(snapshot.source_name, snapshot.sha256, part.media_type, part.binary,
                        part.worksheet_name, part.page_number or part.index + 1)
        for part in snapshot.content_view.parts if part.binary is not None
    )
    from .semantic_regions import layout_metadata
    content = "\n\n".join(sections)
    if "WORKBOOK_SOURCE_BEGIN" in content:
        content += layout_metadata(snapshot.snapshot_path)
    return AITextMaterial(snapshot.source_name, content, images=images)



def _history_input(snapshots):
    selected = [item for item in snapshots if item.role == "current_state_import"]
    if len(selected) > 1:
        raise _core.ShippedPOValidationError("only one explicit historical workbook is allowed")
    if not selected:
        return None, []
    snapshot = selected[0]
    if (not snapshot.snapshot_path.is_file() or snapshot.snapshot_path.is_symlink()
            or snapshot.snapshot_path.stat().st_size != snapshot.size_bytes
            or _core._sha256_file(snapshot.snapshot_path) != snapshot.sha256):
        raise _core.ShippedPOValidationError("historical input identity changed")
    rows = _contracts.validate_historical_rows(
        _core._read_output_one(
            snapshot.snapshot_path,
            table_label=f"历史状态导入（{snapshot.source_name}）",
            is_historical_import=True,
        )
    )
    if _core._sha256_file(snapshot.snapshot_path) != snapshot.sha256:
        raise _core.ShippedPOValidationError("historical input changed while being read")
    return snapshot, rows


def prepare_current_state(package, *, state_bytes, material_snapshots, workspace):
    """Read-only P3 hook: a bad baseline is usable only with explicit legal history."""
    history, rows = _history_input(material_snapshots)
    damaged = False
    state = None
    if state_bytes is not None:
        try:
            state = _validate_retained_state(package, parse_canonical_json_bytes(state_bytes), workspace)
        except (PhaseBError, ValueError, TypeError, KeyError, OSError):
            damaged = True
    has_outputs = workspace.formal_output_current.exists() and any(workspace.formal_output_current.iterdir())
    if damaged or (state is None and has_outputs):
        if history is None:
            raise _core._validation_error(
                "state is missing or damaged; an explicit legal historical output one is required",
                user_message=(
                    "当前工作区的累计状态记录缺失或已损坏，无法直接继续累计。"
                    "请在“结果 → 历史版本与恢复”中恢复之前的正式版本，"
                    "或在“工作”页的“历史状态导入”入口提供合法的《已出货采购订单管理表》重建基线后再开始。"
                ),
            )
        state = _contracts.recovered_state_from_rows(rows, batch_id="history-baseline-not-committed")
        state["_history_recovery"] = {
            "type": "state_recovered", "authority": history.source_name,
            "input_sha256": history.sha256,
            "previous_state": "damaged" if damaged else "missing",
        }
    return state



def required_material_content(package, *, material_snapshots, state_bytes, workspace):
    """Reuse the normal state/source rules before expensive generic decoding."""
    state = prepare_current_state(package, state_bytes=state_bytes,
                                  material_snapshots=material_snapshots, workspace=workspace)
    snapshots, _aliases = _distinct_snapshots(material_snapshots)
    changed, _renames = _contracts.classify_sources_before_ai(
        {item.source_name: item.sha256 for item in snapshots}, state,
        prior_result_available=isinstance((state or {}).get("normalized_result"), Mapping))
    from .semantic_regions import refresh_needed
    changed.update(refresh_needed({item.source_name: item.sha256 for item in snapshots
                                   if item.role != "current_state_import"}, state))
    # Explicit historical output has its own authoritative workbook reader.
    # It never needs an LLM or worksheet images, even on first import.
    return frozenset((item.material_id, item.source_name) for item in snapshots
                     if item.source_name in changed and item.role != "current_state_import")


def _validate_retained_state(package, state, workspace):
    """Use the normal next-batch gate, rebinding registered paths only in memory."""
    if type(state) is not dict:
        raise _core.ShippedPOValidationError("retained state must be an object")
    state = _core._currency.upgrade_retained_state(copy.deepcopy(state), _core.OUTPUT_ONE_HEADERS)
    _core._state_rows(state)
    raw, catalog = state.get("normalized_result"), state.get("evidence_catalog")
    if not isinstance(raw, dict) or not isinstance(catalog, dict) or not isinstance(state.get("documents"), dict):
        raise _core.ShippedPOValidationError("retained business/evidence registry is damaged")
    package._bind_runtime_context(catalog=catalog, required_roles={},
                                  historical_source_name=None, historical_rows=())
    package._prepare_and_validate_raw(raw, source_material_names=None, full_role_gate=True)
    references = _prior_reference_snapshots(workspace, state)
    if "base_information_snapshots" in state:
        state["base_information_snapshots"] = references
    return state


def _validate_retained_outputs(workspace, directory):
    """Existing workbook readers validate headers/rows without saving or Office."""
    if not directory.exists() and not directory.is_symlink():
        return False
    ensure_contained(workspace.root, directory, must_exist=True)
    if not directory.is_dir():
        raise _core.ShippedPOValidationError("retained output directory is invalid")
    one, two = directory / _core.OUTPUT_ONE_FILENAME, directory / _core.OUTPUT_TWO_FILENAME
    for path in (one, two):
        if not path.exists() and not path.is_symlink():
            continue
        ensure_regular_file(workspace.root, path, must_exist=True)
        if path == one:
            _contracts.validate_historical_rows(_core._read_output_one(path, allow_legacy=True))
        else:
            _core._validate_existing_output_two(path, allow_legacy=True)
    return any(directory.iterdir())


def validate_retained_workspace_for_update(request, *, package_factory):
    """Implement only the existing Provider-0 compatibility hook protocol."""
    fields = {"schema_version", "provider_call_budget", "package_id", "old_package_version",
              "new_package_version", "lifecycle_mode", "source_workspace", "staged_workspace"}
    if (type(request) is not dict or set(request) != fields
            or request["schema_version"] != "phase-b-state-compatibility-request:v1"
            or type(request["provider_call_budget"]) is not int or request["provider_call_budget"] != 0):
        raise _core.ShippedPOValidationError("state compatibility requires the Provider-0 request contract")
    manifest = read_phase_b_manifest(Path(__file__).with_name("spec_package.json"))
    if (request["package_id"] != manifest.package_id
            or request["new_package_version"] != manifest.package_version
            or request["lifecycle_mode"] != manifest.lifecycle_mode
            or manifest.lifecycle_mode != "cumulative_update"
            or type(request["old_package_version"]) is not str or not request["old_package_version"]):
        raise _core.ShippedPOValidationError("state compatibility package identity is invalid")
    for key in ("source_workspace", "staged_workspace"):
        if type(request[key]) is not str or not Path(request[key]).is_absolute():
            raise _core.ShippedPOValidationError("state compatibility workspace path is invalid")
    # The source path identifies the transaction only; never open its old references.
    workspace = WorkspaceLayout.at(Path(request["staged_workspace"]))
    record = validate_workspace(workspace)
    if (record.get("package_id") != manifest.package_id
            or record.get("package_version") != manifest.package_version
            or record.get("lifecycle_mode") != manifest.lifecycle_mode):
        raise _core.ShippedPOValidationError("staged workspace belongs to a different package identity")
    descriptor = SpecificationPackageDescriptor(
        contract_version=1, package_id=manifest.package_id, package_version=manifest.package_version,
        display_name=manifest.display_name, required_kernel_capabilities=manifest.required_kernel_capabilities,
        provided_business_capabilities=manifest.provided_business_capabilities,
        manifest_contract_version=2, required_kernel_contract="phase-b-kernel:v1",
    )
    package = package_factory(descriptor)
    state_path = workspace.state_current / "current_state.json"
    has_state = state_path.exists() or state_path.is_symlink()
    if has_state:
        ensure_regular_file(workspace.root, state_path, must_exist=True)
        _validate_retained_state(package, parse_canonical_json_bytes(state_path.read_bytes()), workspace)
    if _validate_retained_outputs(workspace, workspace.formal_output_current) and not has_state:
        raise _core.ShippedPOValidationError("formal outputs require a readable current business state")
    for backup in sorted(workspace.state_backups.iterdir()):
        ensure_contained(workspace.root, backup, must_exist=True)
        if not backup.is_dir():
            continue  # Other retained metadata is owned by the kernel, not business state.
        backup_state = backup / "state" / "current_state.json"
        if backup_state.exists() or backup_state.is_symlink():
            ensure_regular_file(workspace.root, backup_state, must_exist=True)
            _validate_retained_state(package, parse_canonical_json_bytes(backup_state.read_bytes()), workspace)
        _validate_retained_outputs(workspace, backup / "outputs")
    return {"schema_version": "phase-b-state-compatibility-result:v1", "compatible": True,
            "continuation": "SHIPPED_PO_RETAINED_STATE_AND_REFERENCES_READABLE"}


def _current_business_rows(context):
    one = context.workspace.formal_output_current / _core.OUTPUT_ONE_FILENAME
    two = context.workspace.formal_output_current / _core.OUTPUT_TWO_FILENAME
    for path in (one, two):
        if path.exists() or path.is_symlink():
            ensure_regular_file(context.workspace.root, path, must_exist=True)
    if two.exists():
        _core._validate_existing_output_two(two, allow_legacy=True)
    # A deleted file is restored from a valid registered baseline, not treated as cancellation.
    return _core._read_output_one(one, allow_legacy=True) if one.exists() else []


def _empty_result():
    return {"schema_version": _core.AI_RESPONSE_SCHEMA_VERSION, **{
        name: [] for name in (
            "documents", "shipments", "purchase_orders", "matches", "logistics_records",
            "payment_rules", "customs_type_rules", "historical_rows", "unresolved",
        )
    }}


def _distinct_snapshots(snapshots):
    names, identities, kept, aliases = set(), {}, [], {}
    for item in snapshots:
        if item.source_name in names:
            raise _core.ShippedPOValidationError("source names must be unique across material roles")
        names.add(item.source_name)
        key = item.role, item.sha256
        if key in identities:
            aliases[item.source_name] = identities[key]
        else:
            identities[key] = item.source_name
            kept.append(item)
    return tuple(kept), aliases


def _budget_snapshot(service, authorization):
    if isinstance(service, BudgetedAITextService):
        return {
            "schema_version": _contracts.RUNTIME_BUDGET_SCHEMA_VERSION,
            "service_id": "phase-b-budgeted-ai", "generation_calls": service.invocations,
            "provider_calls": service.provider_calls_used,
            "network_tokenization_calls": None, "external_business_network_calls": None,
            "api_key_reads": None, "measured": True,
            "measurement_method": "kernel invocation/provider counters; other counters not exposed",
        }
    # Direct package tests may inject the existing measured zero-Provider boundary.
    return _contracts.runtime_budget_evidence(service, authorization).as_dict()


def _registered_reference_path(workspace, item):
    if type(item) is not dict:
        raise _core.ShippedPOValidationError("base-information registry entry is invalid")
    sha, size, name = item.get("sha256"), item.get("size_bytes"), item.get("source_name")
    if (type(sha) is not str or re.fullmatch(r"[0-9a-f]{64}", sha) is None
            or type(size) is not int or size < 0 or type(name) is not str
            or item.get("role") not in _contracts.BASE_INFORMATION_ROLES
            or type(item.get("snapshot_path")) is not str or not item["snapshot_path"]):
        raise _core.ShippedPOValidationError("base-information registry identity is invalid")
    validate_source_name(name)
    suffix = Path(name).suffix.casefold()
    if suffix not in {".xlsx", ".xls"}:
        raise _core.ShippedPOValidationError("base-information source type is unsupported")
    # Both are existing ingest slots: older runs could recognize a base file
    # among shipment updates. Never derive a read path from snapshot_path.
    matches = []
    parents = [workspace.references / material for material in REFERENCE_MATERIALS]
    parents += [workspace.inputs / material for material in UPDATE_MATERIALS]
    for parent in parents:
        path = parent / (sha + suffix)
        if not path.exists() and not path.is_symlink():
            continue
        ensure_regular_file(workspace.root, path, must_exist=True)
        if path.stat().st_size != size or _core._sha256_file(path) != sha:
            raise _core.ShippedPOValidationError("base-information backup reference is unavailable")
        matches.append(path)
    if not matches:
        raise _core.ShippedPOValidationError("base-information backup reference is unavailable")
    # Exact duplicate bytes may exist in both slots. Persisted candidate binding
    # uses the deterministic reference-first choice, without modifying old state.
    return matches[0]


def _prior_reference_snapshots(workspace, prior_state):
    old = copy.deepcopy((prior_state or {}).get("base_information_snapshots", []))
    if not isinstance(old, list):
        raise _core.ShippedPOValidationError("base-information snapshot registry is damaged")
    for item in old:
        item["snapshot_path"] = str(_registered_reference_path(workspace, item))
    return old


def _reference_snapshots(context, normalized, prior_state, rename_map):
    """Reuse actual immutable reference originals; do not call a second backup writer."""
    old = _prior_reference_snapshots(context.workspace, prior_state)
    current_by_name = {item.source_name: item for item in context.material_snapshots}
    updated = {rename_map.get(item["source_name"], item["source_name"]): dict(item) for item in old}
    for document in normalized["documents"]:
        if document["role"] not in _contracts.BASE_INFORMATION_ROLES:
            continue
        snapshot = current_by_name.get(document["source_name"])
        if snapshot is None:
            continue
        # Kernel ingress has already proved current snapshot containment.
        path = snapshot.snapshot_path
        if (not path.is_file() or path.is_symlink() or path.stat().st_size != snapshot.size_bytes
                or _core._sha256_file(path) != snapshot.sha256):
            raise _core.ShippedPOValidationError("base-information input identity changed")
        updated[snapshot.source_name] = {
            "source_name": snapshot.source_name, "role": document["role"],
            "snapshot_path": str(path), "size_bytes": snapshot.size_bytes,
            "sha256": snapshot.sha256, "last_successful_batch_id": context.run_id,
        }
    return list(updated.values()), old


# 占位行里可由人先补填的格；发票号、采购订单号是行的身份，物流和付款各列跟随当前资料。
_FILL_IN_FIELDS = ("下单日期", "销售订单编号", "供应商名称", "产品", "采购数量", "采购金额", "币种1", "是否含税",
                   "采购出货数量", "采购出货金额", "币种2", "币种4")


def _own_rows(prior_state, prior, current):
    """用户在只有发票信息的占位行上自己写了采购订单号，或给这张发票加的行。返回这些行，以及用户因此去掉的行。"""
    before = set((prior_state or {}).get("typed_rows", ()))
    if not current:
        return before, set()  # 整份表被删掉时按登记恢复。
    invoices = {prior[key]["发票号"] for key in prior if key in before or prior[key].get("采购订单号") in (None, "")}
    own = {key for key, row in current.items()
           if key in before or key not in prior and row.get("采购订单号") and row["发票号"] in invoices}
    replaced = {f"{current[key]['发票号']}|<placeholder>" for key in own} - set(current)
    return own, (before - own) | replaced


def _filled_in(prior_state, prior, current, imported):
    """占位行里由人补填的值：程序留空而当前表填了，或导入的历史表带来。清掉的不再保留，删掉的行照旧恢复。"""
    kept = (prior_state or {}).get("placeholder_entries", {})
    found = {}
    for key, entry in ((prior_state or {}).get("rows") or {}).items():
        if entry.get("row_type") != "placeholder":
            continue
        mine = kept.get(key, {})
        found[key] = dict(mine) if key not in current else {
            field: _core._normalized_cell(current[key].get(field)) for field in _FILL_IN_FIELDS
            if field in mine or prior[key].get(field) in (None, "")}
    for key, row in imported.items():
        found.setdefault(key, {}).update({field: _core._normalized_cell(row.get(field)) for field in _FILL_IN_FIELDS
                                          if row.get(field) not in (None, "")})
    return {key: {field: value for field, value in values.items() if value not in (None, "")}
            for key, values in found.items()}


def _refresh_rows(data, normalized, prior_state, prior_raw, current_rows, imported_rows, batch_id, *,
                  recalculated_invoices, selection, changed_sources=frozenset(), service=None, concurrency=1, allow_retry=False):
    """Complete the existing row owner rules for maintenance/history-only runs."""
    prior, order = _core._state_rows(prior_state)
    current = {_core._row_key(row): row for row in current_rows}
    imported = {_core._row_key(row): row for row in imported_rows}
    by_key = {_core._row_key(row): row for row in data["output_one_rows"]}
    own, gone = _own_rows(prior_state, prior, current)
    invoices_with_orders = {row["发票号"] for row in by_key.values() if row.get("采购订单号")}
    # 替换票的历史表只能带回人工列，不能把旧出货数量填进新占位行。
    history = {key: row for key, row in imported.items() if row['发票号'] not in selection.replaced}
    filled = _filled_in(prior_state, prior, current, {**{key: current[key] for key in own if key not in prior}, **history})
    row_types = {key: entry["row_type"] for key, entry in data["state"]["rows"].items()}
    for invoice in selection.placeholders - invoices_with_orders:
        row = {**_core._blank_row(), '发票号': invoice}
        key = _core._row_key(row)
        by_key.setdefault(key, row)
        row_types[key] = 'placeholder'
    unmatched = {}
    # 换单后，原占位行上用户亲自补的出货数量和手加行一样留存，不把历史表的量当手填。
    for key in prior.keys() - by_key.keys() - gone:
        if (prior[key]['发票号'] in selection.replaced and prior[key].get('采购订单号')
                and filled.get(key, {}).get('采购出货数量') is not None
                and key not in prior_state.get('history_row_keys', ())):
            own.add(key)
    # §11.1：原件缺席不撤销历史行；本轮按在场出货原件重算的票不能恢复失效旧键。
    for key in gone - set(imported):
        by_key.pop(key, None)
    for key in own - set(by_key):
        by_key[key] = {field: _core._normalized_cell(value) for field, value in (current.get(key) or prior[key]).items()}
        row_types[key] = "placeholder"
    for key in [*order, *(key for key in imported.keys() - prior.keys() if key not in history)]:
        if key in by_key or key in gone:
            continue
        row = prior.get(key) or imported[key]
        invoice, po_no = row["发票号"], row["采购订单号"]
        if invoice in recalculated_invoices:
            manual = _core._manual_values(imported.get(key) or current.get(key, row))
            # 币种3 在无预付时由 PO 自动填充，不是用户录入的值。
            if manual["预付货款"] is None:
                manual.pop("币种3")
            manual = {**filled.get(key, {}), **manual}
            values = "、".join(f"{field}：{value}" for field, value in manual.items() if value is not None)
            if values and invoice in selection.replaced:
                label = f'原采购订单“{po_no}”本次未生成对应行' if po_no else '原发票占位行已移除'
                unmatched.setdefault(invoice, []).append(f'{label}，手工填写的内容未转入其他行：{values}')
            elif values:
                data["unresolved"].append({
                    "scope": "field", "source_ref": key, "notice_level": "important",
                    "notice_category": "identity", "notice_title": "原行的人工填写内容待核对",
                    "reason": ((f"发票“{invoice}”的原采购订单“{po_no}”本次未生成对应行，" if po_no else
                                f"发票“{invoice}”原来只有发票信息的占位行已由采购订单行代替，")
                               + f"以下人工填写内容未转入其他行：{values}"),
                    "suggested_action": "请核对订单归属，确认对应行后在已出货采购订单管理表中手动补填",
                })
                data["summary"]["status"] = "partial"
            continue
        if po_no or invoice not in invoices_with_orders:
            by_key[key] = copy.deepcopy(row)
            row_types[key] = prior_state["rows"][key].get("row_type")
            data["events"].append({"type": "row_restored", "row_key": key})
    row_types = {key: _core.row_type(row, row_types.get(key)) for key, row in by_key.items()}
    waiting = {key for key, kind in row_types.items() if kind == "placeholder"}
    for key, values in ((prior_state or {}).get("placeholder_entries") or {}).items():
        for field, value in values.items() if key in waiting else ():
            if by_key[key].get(field) == value:
                by_key[key][field] = None  # 先还原成程序留空，再按这次的表重新填。

    def fill_in(key):
        values = {field: value for field, value in filled.get(key, {}).items() if by_key[key].get(field) in (None, "", value)}
        by_key[key].update(values)
        return values

    for key in waiting:
        fill_in(key)
    from .canonical_runtime import normal_authority_fields
    for key, row in by_key.items():
        if key in history:
            owned = normal_authority_fields(normalized, row)
            for field in _core.SYSTEM_FIELDS:
                if field not in owned:
                    row[field] = imported[key].get(field)
        po = order_for_row(_core, normalized, row)
        if po is not None:
            row["供应商名称"] = po["supplier_name"]
        authority = imported.get(key) or current.get(key) or prior.get(key)
        if authority is not None:
            for field in _core.MANUAL_FIELDS:
                row[field] = authority.get(field)
        if key not in imported and key in prior:
            row["币种3"] = prior[key].get("币种3")
        if po is not None:
            currency = _core._currency.po_currency(po)
            row["币种1"] = row["币种2"] = row["币种4"] = currency
            if not currency:
                legacy_sources = set((prior_state or {}).get("legacy_currency_sources", []))
                retained_po = (_contracts._item_sources(po) & legacy_sources) - set(changed_sources)
                same_quantities = key in prior and all(
                    row.get(field) == prior[key].get(field) for field in ("采购数量", "采购出货数量"))
                for field in ("采购金额", "采购出货金额"):
                    row[field] = authority.get(field) if retained_po and same_quantities and authority else None
            _core._currency.bind_prepaid(row, currency)
        _core._currency.report_row(row, data["unresolved"])
        row["应付货款"] = _core._payable_amount(row)
    from . import logistics as _logistics
    history_keys = set((prior_state or {}).get("history_row_keys", []) or []) | set(imported)
    outcome = _logistics.apply_logistics(
        by_key, normalized, prior_state, data["unresolved"], service=service, concurrency=concurrency,
        allow_retry=allow_retry, import_authority=lambda key: key in history_keys, placeholders=waiting,
    )
    entries = {key: fill_in(key) for key in sorted(waiting)}
    data["state"]["placeholder_entries"] = {key: values for key, values in entries.items() if values}
    data["state"]["typed_rows"] = sorted(own & waiting)
    selection.report_changes(prior, by_key, entries, unmatched)
    data['unresolved'].extend(selection.issues)
    data['paused_invoices'] = sorted(selection.placeholders)
    for key, row in by_key.items():
        row["应付货款"] = _core._payable_amount(row)
    data["logistics_trace"] = outcome.trace
    data["logistics_outcome"] = {"association_calls": outcome.association_calls,
                                 "classification_calls": outcome.classification_calls,
                                 "cached_invoices": len(outcome.association_cache),
                                 "cached_names": len(outcome.classification_cache)}
    keys = [key for key in order if key in by_key] + [key for key in by_key if key not in order]
    rows = [by_key[key] for key in keys]
    data["output_one_rows"], data["output_two_rows"] = rows, _core._output_two_rows(rows)
    data["state"]["row_order"] = keys
    _logistics.persist(data["state"], outcome)
    data["state"]["history_row_keys"] = sorted(key for key in history_keys if key in by_key)
    data["state"]["rows"] = {
        key: {"row_type": row_types[key],
              "values": _core._serialize_state_row(row),
              "system_snapshot": {field: _core._json_value(row.get(field)) for field in _core.SYSTEM_FIELDS},
              "manual_snapshot": {field: _core._json_value(row.get(field)) for field in _core.MANUAL_FIELDS},
              "last_successful_batch_id": batch_id}
        for key, row in zip(keys, rows, strict=True)
    }
    # Reflect final maintained values, not a pre-maintenance intermediate count.
    data["events"] = [event for event in data["events"] if not str(event.get("type", "")).startswith("state_row_")]
    for key in set(prior) | set(by_key):
        kind = "added" if key not in prior else "removed" if key not in by_key else (
            "updated" if _core._serialize_state_row(prior[key]) != _core._serialize_state_row(by_key[key]) else "unchanged")
        data["events"].append({"type": "state_row_" + kind, "row_key": key})
    for kind in ("added", "updated", "removed", "unchanged"):
        data["summary"][kind + "_row_count"] = sum(event.get("type") == "state_row_" + kind for event in data["events"])
    data["summary"].update(
        row_count=len(rows), placeholder_row_count=len(waiting),
        restored_row_count=len({event["row_key"] for event in data["events"] if event.get("type") == "row_restored"}),
        blank_system_field_count=sum(row.get(field) in (None, "") for row in rows for field in _core.SYSTEM_FIELDS),
        unresolved_count=len(data["unresolved"]),
    )


def _dispositions(normalized, data, aliases):
    rows = {_core._row_key(row) for row in data["output_one_rows"]}
    waiting = {key for key, entry in data["state"]["rows"].items() if entry["row_type"] == "placeholder"}
    accepted = [match for match in normalized["matches"] if match["confidence"] == "high"
                and match["invoice_no"] + "|" + printed_no(match["purchase_order_no"]) in rows]
    counts = {}
    for match in accepted:
        key = match["invoice_no"] + "|" + printed_no(match["purchase_order_no"])
        counts.setdefault(key, set()).add(match["shipment_block_id"])
    blocks = []
    for shipment in normalized["shipments"]:
        for block in shipment["blocks"]:
            keys = sorted({match["invoice_no"] + "|" + printed_no(match["purchase_order_no"]) for match in accepted
                           if match["shipment_block_id"] == block["block_id"]})
            goods = f"“{block['item_no'] or block['description'] or '未写货号'}”" + (
                f"{_core._quantity(block['quantity'])} " if block["quantity"] is not None else "")
            written = _core._shipping_identity(block, shipment).get("sales_order_no")
            blocks.append({
                "invoice_no": shipment["invoice_no"], "block_id": block["block_id"],
                "source_names": sorted(_contracts._item_sources(block)), "row_keys": keys,
                "disposition": ("same-key-merged" if any(len(counts[key]) > 1 for key in keys) else "formed") if keys else "not-formed",
                "reason": "已确认关系进入对应业务行" if keys else (
                    f"这一行 {goods}" + (f"写的销售订单是“{written}”，" if written else "没有写销售订单，")
                    + "暂时不能确认对应哪张采购订单"),
                "suggested_action": None if keys else "请核对相关发票号、采购订单号和货品；已识别的发票信息仍会保留",
            })
    documents = []
    for document in normalized["documents"]:
        name, role = document["source_name"], document["role"]
        linked = [block for block in blocks if name in block["source_names"]]
        keys = {key for block in linked for key in block["row_keys"]}
        if role == "purchase_order":
            pos = {po["purchase_order_no"] for po in normalized["purchase_orders"] if name in _contracts._item_sources(po)}
            keys.update(match["invoice_no"] + "|" + printed_no(match["purchase_order_no"]) for match in accepted if match["purchase_order_no"] in pos)
            keys.update(key for key in waiting if key.split("|", 1)[1] in {printed_no(number) for number in pos})
        if role == "historical_output_one":
            keys.update(_core._row_key(item["values"]) for item in normalized["historical_rows"]
                        if name in _contracts._item_sources(item) and _core._row_key(item["values"]) in rows)
        if role == "shipping_document":
            for shipment in normalized["shipments"]:
                key = _core._row_key({"发票号": shipment["invoice_no"], "采购订单号": None})
                if name in _contracts._item_sources(shipment) and key in rows:
                    keys.add(key)
        status = "formed" if keys else "reference-only" if role in {"logistics_record", "customs_type_mapping", "payment_rule", "historical_output_one"} else "not-formed"
        if role == 'shipping_document' and name in data.get('shipping_status', {}) and not linked:
            documents.append(dict(source_name=name, role=role, business_identity=document['business_identity'],
                                  disposition='not-used', row_keys=[], unformed_block_count=0,
                                  reason=data['shipping_status'][name], suggested_action=None))
            continue
        documents.append({
            "source_name": name, "role": role, "business_identity": document["business_identity"],
            "disposition": status, "row_keys": sorted(keys),
            "unformed_block_count": sum(block["disposition"] == "not-formed" for block in linked),
            "reason": ("已写入报表；尚未对应采购订单的发票信息也会保留" if keys
                       else "用于补充销售、装柜时间和报关信息；只使用当前版本" if role == "logistics_record"
                       else "仅参与基础规则/对应表选择" if status == "reference-only"
                       else "；".join(document["issues"]) or "暂时不能确认发票号或对应的采购订单"),
            "suggested_action": None if status != "not-formed" else "请核对材料中的发票号、采购订单号和货品是否清楚一致",
        })
    documents.extend({"source_name": name, "disposition": "same-key-merged", "same_content_as": original,
                      "reason": "同角色、同原始内容副本，不重复调用", "row_keys": []}
                     for name, original in aliases.items())
    data["source_dispositions"], data["block_dispositions"] = documents, blocks
    data["summary"]["unformed_document_count"] = sum(item["disposition"] == "not-formed" for item in documents)
    data["summary"]["unformed_block_count"] = sum(item["disposition"] == "not-formed" for item in blocks)
    if data["unresolved"] or data["summary"]["unformed_document_count"] or data["summary"]["unformed_block_count"]:
        data["summary"]["status"] = "partial"


def execute_phase_b(package, context: PackageRunContext) -> PackageExecutionResult:
    if not isinstance(context, PackageRunContext) or context.manifest.package_id != package.descriptor.package_id:
        raise _core.ShippedPOValidationError("package/context identity mismatch")
    service = context.services.services.get(AI_TEXT_GENERATION_CAPABILITY)
    if not isinstance(service, AITextService):
        raise _core.ShippedPOValidationError("kernel AI service is required")
    document_date = context.services.services.get("run.document_date")
    if not isinstance(document_date, date):
        raise _core.ShippedPOValidationError("kernel document date is required")
    concurrency = context.services.services.get("run.model_concurrency", 1)
    if type(concurrency) is not int or not 1 <= concurrency <= _contracts.MAX_L1_MAX_CONCURRENCY:
        raise _core.ShippedPOValidationError("kernel model concurrency is invalid")
    # This is response-format recovery, never a second business interpretation.
    allow_schema_recovery = (
        context.authorization.provider_call_budget > 0
        and getattr(service, "provider_call_cost", 1) == 1
    )
    snapshots, aliases = _distinct_snapshots(context.material_snapshots)
    history, history_rows = _history_input(snapshots)
    prior_state = context.current_state
    current_rows = _current_business_rows(context)
    if prior_state is None and current_rows:
        if history is None:
            raise _core._validation_error(
                "explicit historical input is required to rebuild missing state",
                user_message=(
                    "当前工作区的累计状态记录缺失，无法直接覆盖现有正式报表。"
                    "请在“结果 → 历史版本与恢复”中恢复之前的正式版本，"
                    "或在“工作”页的“历史状态导入”入口提供合法的《已出货采购订单管理表》重建基线后再开始。"
                ),
            )
        prior_state = _contracts.recovered_state_from_rows(history_rows, batch_id="history-baseline-not-committed")
    has_business_or_history = any(item.role in {"update_input", "current_state_import"} for item in snapshots)
    if (not snapshots or not has_business_or_history) and prior_state is None:
        raise _core._validation_error(
            "empty first input has no business or historical baseline",
            user_message=(
                "当前没有可用的业务输入文件，也没有已保存的累计记录或历史导入报表，本次已停止处理。"
                "请先在“工作”页添加 PL／Invoice 出货单据、采购订单，或提供合法的历史状态导入报表后再开始。"
            ),
        )
    # Verify retained base originals before any potentially charged generation.
    _reference_snapshots(context, {"documents": []}, prior_state, {})
    prior_raw = (prior_state or {}).get("normalized_result")
    source_hashes = {item.source_name: item.sha256 for item in snapshots}
    changed, rename_map = _contracts.classify_sources_before_ai(
        source_hashes, prior_state, prior_result_available=isinstance(prior_raw, Mapping),
    )
    from .semantic_regions import POLICY, carry_shipping_notes, select_regions, validate_split_coverage, refresh_needed, refreshed_sources
    refresh = refresh_needed({item.source_name: item.sha256 for item in snapshots
                              if item.role != "current_state_import"}, prior_state)
    changed.update(refresh)
    # Recheck against the execution baseline: no stale plan may silently reuse
    # changed sources. Missing required content fails before any Provider call.
    materials = tuple(_text_material(item) for item in snapshots
                      if item.source_name in changed and item.role != "current_state_import")
    scope_evidence = []
    if materials:
        with diagnostic_stage("STRUCTURING"):
            materials, scope_evidence = select_regions(materials, service, concurrency)
        # Region/provenance evidence survives downstream failures; no raw response.
        diagnostic_path = context.workspace.run_root(context.run_id) / "diagnostics" / "shippedpo_regions.json"
        diagnostic_path.parent.mkdir(parents=True, exist_ok=True)
        diagnostic_path.write_text(json.dumps(scope_evidence, ensure_ascii=False, indent=2), encoding="utf-8")
    current_catalog = _contracts.build_evidence_catalog(materials) if materials else {}
    for entry in scope_evidence:
        # 已核对但没有备注，与旧工作区尚未存过备注位置不同。
        current_catalog[entry['source_name']]['note_cells'] = entry['note_cells']
        if entry['pi_cells']:
            current_catalog[entry['source_name']]['pi_cells'] = entry['pi_cells']
    required_roles = {}
    if history is not None and history.source_name in changed:
        from local_doc_output.source_materials import serialize_workbook_to_text_material
        history_material = serialize_workbook_to_text_material(
            history.snapshot_path, source_name=history.source_name)
        current_catalog.update(_contracts.build_evidence_catalog((history_material,)))
        required_roles[history.source_name] = "historical_output_one"
        current_catalog[history.source_name].update(
            required_role="historical_output_one", historical_rows=_contracts._json_safe(history_rows),
        )
    catalog = _contracts.merge_evidence_catalogs(current_catalog, (prior_state or {}).get("evidence_catalog"), rename_map=rename_map)
    for name in source_hashes:
        if name in catalog:
            catalog[name]["active"] = True
    importing = history is not None and history.source_name in changed
    history_name = history.source_name if importing else None
    package._runtime_input_slots = {item.source_name: INPUT_SLOT_LABELS[item.material_id]
                                    for item in snapshots if item.material_id in INPUT_SLOT_LABELS}
    package._runtime_prior_result = _versions.trial_prior(prior_raw, rename_map, changed)
    # L1 never receives or authors historical rows. Bind the newly read history
    # only after L1, otherwise its document would be required in a changed-only response.
    package._bind_runtime_context(catalog=catalog, required_roles={},
                                  historical_source_name=None, historical_rows=())
    try:
        changed_materials = tuple(material for material in materials
                                  if material.source_name in changed and (history is None or material.source_name != history.source_name))
        delta = None
        workflow = {"policy": "no_call_retained", "l1_group_count": 0, "logical_generation_calls": 0,
                    "groups": [], "relation_stage": {"called": False}}
        task_budget = _contracts.TaskBudgetAuthorization(
            provider_calls=context.authorization.provider_call_budget,
            authority="kernel RunAuthorization; other networks are not authorized",
        )
        if changed_materials:
            request = _contracts.ShippedPORunRequest(
                source_workbooks=(), ai_service=service, document_date=document_date,
                output_directory=context.candidate_directory, state_directory=context.workspace.state_current,
                backup_directory=context.workspace.state_backups, log_directory=context.workspace.run_root(context.run_id),
                task_budget_authorization=task_budget, l1_max_concurrency=concurrency,
            )
            with diagnostic_stage("STRUCTURING"):
                delta, workflow = _contracts.structure_changed_materials(package, request, changed_materials, allow_retry=allow_schema_recovery)
        if delta is None:
            delta = _empty_result()
        validate_split_coverage(delta, scope_evidence)
        from . import pi_references as pi
        loose = _orders.anchor_lines(_core, delta, changed_materials)
        carry_shipping_notes(delta, scope_evidence, loose)
        pi.bind(delta, scope_evidence, changed_materials, loose)
        _orders.drop_unwritten_sales_orders(_core, delta, changed_materials, _contracts._item_sources)
        workflow["semantic_regions"] = scope_evidence
        workflow["region_selection_calls"] = sum(item.get("region_call_count", 1) for item in scope_evidence)
        workflow["logical_generation_calls"] += len(scope_evidence)
        if importing:
            delta = copy.deepcopy(delta)
            delta["documents"].append(_contracts.historical_document(history.source_name, history_rows))
            delta = _contracts.inject_historical_authority(
                delta, historical_source_name=history_name, historical_rows=history_rows, historical_catalog=catalog,
            )
        known = {rename_map.get(name, name): entry for name, entry in (prior_state or {}).get('documents', {}).items()
                 if source_hashes.get(rename_map.get(name, name), entry['content_sha256']) == entry['content_sha256']}
        retained = _contracts.remap_result_sources(prior_raw, rename_map) if prior_raw else None
        retained, delta, selection = _versions.select(retained, delta, set(source_hashes), known)
        if changed:
            raw = _contracts.merge_structured_results(
                retained, delta, changed_sources=changed, rename_map=rename_map,
                current_source_names=set(source_hashes),
                internal_id_evidence=workflow.setdefault("internal_id_remap", []),
            )
        else:
            raw = retained or _empty_result()
        # Logistics and both base tables are consumed as the current snapshot only (§4.3, §3.4, §3.5).
        from .logistics import keep_current_snapshot_facts
        raw = keep_current_snapshot_facts(raw, set(source_hashes))
        # A newer explicit history table updates matching keys, not unrelated retained history.
        if importing:
            raw = _contracts.inject_historical_authority(
                raw, historical_source_name=history_name, historical_rows=history_rows, historical_catalog=catalog,
            )
        from .payment_dates import interpret_missing
        with diagnostic_stage("STRUCTURING"):
            raw, semantic_calls = interpret_missing(raw, service)
        workflow["logical_generation_calls"] += semantic_calls
        workflow["payment_semantics_calls"] = semantic_calls
        _contracts.validate_internal_references(raw)
        _orders.fill_missing_bases(_core, raw)
        group_by_source = {name: index for index, group in enumerate(workflow["groups"]) for name in group["source_names"]}
        changed_invoices = {_core.normalize_invoice_no(item["invoice_no"]) for item in raw["shipments"] if _contracts._item_sources(item) & changed}
        changed_pos = {item["purchase_order_no"] for item in raw["purchase_orders"] if _contracts._item_sources(item) & changed}

        working = pi.shipped(raw)
        rechecked = {_core.normalize_invoice_no(n) for n in pi.affected(working, changed_pos)}
        changed_invoices.update(rechecked)

        def affected_match(item):
            return _core.normalize_invoice_no(item["invoice_no"]) in changed_invoices or item["purchase_order_no"] in changed_pos
        if changed_materials and _contracts.needs_relation_stage(working, delta, group_by_source=group_by_source):
            with diagnostic_stage("RELATING"):
                matches, relation = _contracts.run_relation_stage(
                    service, working, allow_retry=allow_schema_recovery, schema_only=True,
                )
            working["matches"] = [item for item in working["matches"] if not affected_match(item)] + [item for item in matches if affected_match(item)]
            # 以前的票本次不改行，但没对上的原因照样告诉用户。
            relation["unresolved_blocks"] = relation["unresolved_blocks"] + [
                {field: item[field] for field in ("invoice_no", "shipment_block_id", "reason")}
                for item in matches if item["confidence"] != "high" and not affected_match(item)]
            workflow["logical_generation_calls"] += relation["logical_generation_calls"]
            workflow["relation_stage"] = {"called": True, **relation}
        share_issues, ref_notices, supplements = [], {}, []
        if changed_materials:
            notes = {r: texts for entry in catalog.values() for r, texts in entry.get('note_cells', {}).items()}
            prior_blocks = {b['block_id'] for s in (prior_raw or {}).get('shipments', ()) for b in s['blocks']}
            with diagnostic_stage('RELATING'):
                different_goods = pi.review(service, working, affected_match, workflow)
            ref_notices, supplements = pi.check(working, affected_match, changed_pos, prior_blocks, notes, different_goods)
            unavailable = {name for name, entry in catalog.items() if name not in source_hashes and 'note_cells' not in entry}
            share_issues = _orders.gate_new_matches(_core, working, affected_match, notes, unavailable)
            _orders.suggest_written_orders(_core, working, affected_match, {
                (item["invoice_no"], item["shipment_block_id"]): item["reason"]
                for item in workflow.get("relation_stage", {}).get("unresolved_blocks", [])})
        raw['matches'], raw['unresolved'] = working['matches'], working['unresolved']
        package._bind_runtime_context(catalog=catalog, required_roles=required_roles,
                                      historical_source_name=history_name, historical_rows=history_rows if importing else (),
                                      clear_source_name_gate=True)
        # Persist exactly the conflict-resolved, history-bound raw representation
        # accepted by the existing normalizer, not an unresolved prevalidation delta.
        raw, normalized = package._prepare_and_validate_raw(
            raw, source_material_names=None, full_role_gate=True,
        )
        for result in (raw, normalized):
            result['historical_rows'] = [item for item in result['historical_rows']
                                         if _core.normalize_invoice_no(item['values']['发票号']) not in selection.replaced]
        affected = _contracts.affected_invoices(prior_raw, raw, changed_sources=changed)
        affected.update(selection.replaced)
        affected.update(rechecked)
        normalized = pi.shipped(normalized)
        if refresh and prior_raw:
            # 策略换版后，即使识别回答逐字相同，旧表的截短值也要重写。
            affected.update(item['invoice_no'] for item in normalized['shipments']
                            if _contracts._item_sources(item) & refresh)
            refreshed_pos = {po['purchase_order_no'] for po in normalized['purchase_orders']
                             if _contracts._item_sources(po) & refresh}
            affected.update(match['invoice_no'] for match in normalized['matches']
                            if match['purchase_order_no'] in refreshed_pos)
        if importing:
            affected.update(_core.normalize_invoice_no(row["发票号"]) for row in history_rows)
        processing = _contracts.filter_normalized_for_invoices(normalized, affected)
        recalculated_invoices = {item["invoice_no"] for item in processing["shipments"]
                                 if _contracts._item_sources(item) & source_hashes.keys()}
        data = _core._build_document_data(processing, current_rows=current_rows, prior_state=prior_state,
                                         source_hashes=source_hashes, batch_id=context.run_id,
                                         quantity_context=normalized, materials=materials, apply_logistics_fields=False)
        with diagnostic_stage("RELATING"):
            _refresh_rows(data, normalized, prior_state, prior_raw, current_rows, history_rows if importing else (),
                          context.run_id, recalculated_invoices=recalculated_invoices, selection=selection, changed_sources=changed,
                          service=service, concurrency=concurrency, allow_retry=allow_schema_recovery)
        workflow["logistics_stage"] = dict(data.pop("logistics_outcome", {}))
        data["unresolved"].extend(share_issues)
        pi.report(ref_notices, supplements, normalized, data, prior_state, affected)
        workflow["logical_generation_calls"] += (workflow["logistics_stage"].get("association_calls", 0)
                                                 + workflow["logistics_stage"].get("classification_calls", 0))
        affected.update(event["row_key"].split("|", 1)[0] for event in data["events"]
                        if event.get("type") in {"state_row_added", "state_row_updated", "state_row_removed"})
        evidence = _budget_snapshot(service, task_budget)
        recovery = (prior_state or {}).get("_history_recovery")
        missing_base_roles = sorted(set(_contracts.BASE_INFORMATION_ROLES) - {item["role"] for item in normalized["documents"]})
        data = _contracts.augment_document_data(
            data, structured_raw=raw, source_hashes=source_hashes, prior_state=prior_state,
            batch_id=context.run_id, evidence_catalog=catalog, runtime_evidence=evidence, task_budget=task_budget,
            rename_map=rename_map, affected_invoice_ids=affected,
            recovery_events=[recovery] if recovery else (), missing_base_roles=missing_base_roles,
        )
        references, previous_references = _reference_snapshots(context, normalized, prior_state, rename_map)
        data["state"]["base_information_snapshots"] = references
        legacy_sources = (prior_state or {}).get("legacy_currency_sources", [])
        remaining = sorted({rename_map.get(name, name) for name in legacy_sources} - changed)
        if remaining:
            data["state"]["legacy_currency_sources"] = remaining
        data["state"]["recognition_scope_policy"] = POLICY
        data["state"]["recognition_scope_sources"] = refreshed_sources(
            prior_state, materials, source_hashes, rename_map)
        for name, entry in data['state']['documents'].items():
            if name in selection.pending:
                entry['pending_selection'] = True
                data['state']['recognition_scope_sources'].pop(name, None)
            if entry['role'] == 'shipping_document' and not entry['normalized_facts'].get('shipments'):
                selection.status.setdefault(name, '这份暂未计入' if entry.get('pending_selection') else '已由其他出货单据替换，不重复计算')
        data['shipping_status'] = selection.status
        _core.assign_batch_tones(data["state"], prior_state, {
            _core._row_key(row) for row in (history_rows if importing else ())
            if row["发票号"] not in recalculated_invoices})
        data["processing_performance"] = {"ai_workflow_plan": workflow}
        _dispositions(normalized, data, aliases)
        relation_unresolved = {
            (item["invoice_no"], item["shipment_block_id"]): item["reason"]
            for item in workflow.get("relation_stage", {}).get("unresolved_blocks", [])
        }
        for block in data["block_dispositions"]:
            key = (block["invoice_no"], block["block_id"])
            if block["disposition"] == "not-formed" and key in relation_unresolved:
                block["reason"] = relation_unresolved[key]
        one, two = context.candidate_directory / _core.OUTPUT_ONE_FILENAME, context.candidate_directory / _core.OUTPUT_TWO_FILENAME
        with diagnostic_stage("RENDERING"):
            _core._render_and_verify(data, one, two)
        detail = _contracts._run_user_report(context.run_id, normalized, data)
        detail_path = context.candidate_directory / "user_detail_report.txt"
        detail_path.write_text(detail, encoding="utf-8", newline="\n")
        diagnostics = _contracts.build_machine_trace(
            batch_id=context.run_id, now=datetime.now(timezone.utc), source_hashes=source_hashes,
            structured_raw=raw, normalized=normalized, data=data, runtime_evidence=evidence,
            task_budget=task_budget, evidence_catalog=catalog,
            backup_manifest=[{**item, "batch_id": context.run_id, "storage": "immutable-reference-snapshot"}
                             for item in previous_references + references],
        )
        diagnostics.update(source_dispositions=data["source_dispositions"], block_dispositions=data["block_dispositions"],
                           base_information_snapshots=references)
        from .notice_adapter import build_notices
        diagnostics["user_notices"] = build_notices(normalized, data)
        diagnostics["terminal_state"] = "CANDIDATE_READY_NOT_COMMITTED"
        diagnostics["base_snapshot_proof"] = "kernel ingress identity and retained reference byte verification; not an installation acceptance"
        summary = data["summary"]
        return PackageExecutionResult(
            artifacts=(CandidateArtifact("management_workbook", one), CandidateArtifact("profit_interface_workbook", two),
                       CandidateArtifact("user_detail_report", detail_path)),
            state_value=data["state"],
            user_summary=(f"本次结果：新增 {summary['added_row_count']} 条，更新 {summary['updated_row_count']} 条，"
                          f"占位 {summary['placeholder_row_count']}，恢复 {summary['restored_row_count']}；"
                          f"未形成资料 {summary['unformed_document_count']}，明细块 {summary['unformed_block_count']}。等待确认保存。"),
            user_detail=detail, machine_diagnostics=_contracts._json_safe(diagnostics),
        )
    finally:
        package._runtime_prior_result = None
        package._runtime_context_explicit = False
        package._runtime_clear_source_name_gate = False
