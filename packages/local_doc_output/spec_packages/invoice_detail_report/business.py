"""Invoice-owned business identity and candidate merge; Phase B owns persistence."""
from __future__ import annotations

import copy
import hashlib
import json

from .fixed_contract import BY_ID, FIELD_IDS, definitions

STATE_SCHEMA = "invoice-detail-report-state:v1"
BUSINESS_CONTRACT = "invoice-detail-business:fixed-v2"
OUTPUT_NAME = "Invoice明细报表.xlsx"
FIXED_COLUMNS = FIELD_IDS


def stable(value):
    return json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(",", ":"), allow_nan=False)


def digest(value):
    return hashlib.sha256(stable(value).encode("utf-8")).hexdigest()


def normalized_identity(value):
    return " ".join(str(value or "").split()).casefold()


def document_key(seller, invoice_no):
    return digest([normalized_identity(seller), normalized_identity(invoice_no)])


def empty_state():
    return {"schema_version": STATE_SCHEMA, "business_contract": BUSINESS_CONTRACT,
            "documents": {}, "materials": {}, "columns": list(FIELD_IDS), "fields": definitions()}


def field_metadata(document, key):
    column = BY_ID[key]
    return {"label": column["title"], "scope": column["scope"], "role": key}


def merge_field_labels(target, incoming):
    """Preserve actual alternate labels and each label's original source."""
    if not incoming.get("source_labels"):
        return
    labels = target.setdefault("source_labels", [])
    for label in incoming["source_labels"]:
        if label not in labels:
            labels.append(copy.deepcopy(label))


def cell_value(cell):
    """Only business meaning. Physical coordinates and bitmap layout are provenance."""
    result = {"text": cell.get("text", ""), "kind": cell.get("kind", "text")}
    if cell.get("kind") == "number" or cell.get("format") not in (None, "", "@", "General"):
        result["format"] = cell.get("format", "General")
    pricing = cell.get("pricing_scope")
    if pricing:
        # Source rows identify the evidence; their count expresses shared pricing.
        if isinstance(pricing, dict):
            result["pricing_scope"] = {k: v for k, v in pricing.items()
                                       if k not in {"refs", "sheet", "anchor", "anchor_row", "rows", "source"}}
            if "rows" in pricing:
                result["pricing_scope"]["row_count"] = len(pricing["rows"])
        else:
            result["pricing_scope"] = pricing
    images = cell.get("images", [])
    if images:
        result["images"] = [entry["sha256"] for entry in images]
    elif cell.get("image_sha256"):
        result["images"] = [cell["image_sha256"]]
    return result


def business_value(document):
    keys = FIELD_IDS
    return {"identity": {name: normalized_identity(document["identity"].get(name))
                         for name in ("seller", "invoice_no")},
            "fields": {key: field_metadata(document, key) for key in keys},
            "rows": [{key: cell_value(row["values"].get(key, {})) for key in keys}
                     for row in document["rows"]]}


def validate_document(document):
    if (not isinstance(document, dict) or not isinstance(document.get("identity"), dict)
            or document.get("business_contract") != BUSINESS_CONTRACT):
        raise ValueError("Invoice 累计登记的票据身份损坏；请显式导入合法历史表重建。")
    identity = document["identity"]
    if (not normalized_identity(identity.get("invoice_no"))
            or document.get("key") != document_key(identity["seller"], identity["invoice_no"])):
        raise ValueError("Invoice 累计登记的编号或保存身份无法核对。")
    rows = document.get("rows")
    if not isinstance(rows, list) or not rows:
        raise ValueError("Invoice 累计登记缺少完整明细。")
    for row in rows:
        if not isinstance(row, dict) or not isinstance(row.get("values"), dict) or not row["values"]:
            raise ValueError("Invoice 累计登记的明细结构损坏。")
        if any(key not in BY_ID or not isinstance(cell, dict)
               or not isinstance(cell.get("text", ""), str) for key, cell in row["values"].items()):
            raise ValueError("Invoice 累计登记的字段结构损坏。")
    try:
        calculated = digest(business_value(document))
    except (KeyError, TypeError, ValueError) as exc:
        raise ValueError("Invoice 累计登记的业务字段损坏。") from exc
    if calculated != document.get("business_hash"):
        raise ValueError("Invoice 累计登记内容身份不一致；请显式导入合法历史表重建。")
    return document


def validate_state(value):
    if (not isinstance(value, dict) or value.get("schema_version") != STATE_SCHEMA
            or value.get("business_contract") != BUSINESS_CONTRACT
            or not isinstance(value.get("documents"), dict)
            or not isinstance(value.get("materials"), dict) or not isinstance(value.get("columns"), list)
            or value.get("columns") != list(FIELD_IDS)
            or not isinstance(value.get("fields", {}), dict)):
        raise ValueError("Invoice 累计登记缺失或损坏；请显式导入合法历史表重建。")
    for key, document in value["documents"].items():
        validate_document(document)
        if document["key"] != key:
            raise ValueError("Invoice 累计登记的票据键不一致。")
    return value


def valid_payload(value):
    if not isinstance(value, list) or not value:
        return False
    try:
        for document in value:
            validate_document(document)
    except (TypeError, ValueError, KeyError):
        return False
    return True


def _complete_change(old, new, reason):
    return [{"type": "whole_ticket", "invoice_no": new["identity"]["invoice_no"],
             "line": "整票", "field": "整票明细", "before": f"{len(old['rows'])} 行",
             "after": f"{len(new['rows'])} 行", "before_rows": len(old["rows"]),
             "after_rows": len(new["rows"]), "reason": reason,
             "before_document": copy.deepcopy(old), "after_document": copy.deepcopy(new),
             "before_source": old.get("source", {}), "after_source": new.get("source", {})}]


def document_changes(old, new):
    if business_value(old) == business_value(new):
        return []
    old_ids = [row.get("row_identity") for row in old["rows"]]
    new_ids = [row.get("row_identity") for row in new["rows"]]
    # A physical row or a repeated SKU is never an alignment key.
    if (any(not isinstance(key, str) or not key for key in old_ids + new_ids)
            or len(set(old_ids)) != len(old_ids) or len(set(new_ids)) != len(new_ids)
            or old_ids != new_ids):
        return _complete_change(old, new, "前后明细无法可靠逐行对应，或有新增、删除、顺序变化；请核对整张发票修改前后的完整明细。")
    changes = []
    for before_row, after_row, key in zip(old["rows"], new["rows"], old_ids):
        before, after = before_row["values"], after_row["values"]
        for name in dict.fromkeys([*before, *after]):
            aa = None if name not in before else {"value": cell_value(before[name]), "field": field_metadata(old, name)}
            bb = None if name not in after else {"value": cell_value(after[name]), "field": field_metadata(new, name)}
            if aa != bb:
                changes.append({"type": "field", "invoice_no": new["identity"]["invoice_no"],
                                "line": key, "field": name, "before": aa, "after": bb,
                                "before_source": before.get(name, {}).get("source") or before_row.get("source", {}),
                                "after_source": after.get(name, {}).get("source") or after_row.get("source", {})})
    return changes or _complete_change(old, new, "发票识别信息、列名或内容用途发生变化；请核对整张发票修改前后的内容。")


def ordered_columns(columns, fields=None):
    return list(FIELD_IDS)


def _invoice_conflict(document, others, problem):
    number = document["identity"]["invoice_no"]
    error = ValueError(problem + "：" + number)
    error.invoice_conflict = True
    related = [document] + [doc for doc in others
                            if normalized_identity(doc["identity"]["invoice_no"]) == normalized_identity(number)]
    error.source_name = "；".join(dict.fromkeys(" / ".join(str(doc.get("source", {}).get(key, ""))
                                                       for key in ("file", "sheet")) for doc in related))
    return error


def _replacement_key(document, existing):
    key = document["key"]
    if key in existing:
        return key
    identity = document["identity"]
    seller, number = normalized_identity(identity["seller"]), normalized_identity(identity["invoice_no"])
    matches = [old_key for old_key, old in existing.items()
               if normalized_identity(old["identity"]["invoice_no"]) == number
               and (not seller or not normalized_identity(old["identity"]["seller"]))]
    if len(matches) > 1:
        raise _invoice_conflict(document, [existing[key] for key in matches],
                                "同一 Invoice 号对应多张已有发票，无法确定本次替换哪一张；原报表保持不变")
    return matches[0] if matches else None


def select_incoming(state, historical, finals):
    """Choose whole tickets before merging; keep ambiguous tickets unchanged.

    This only constructs one candidate. Phase B still confirms and publishes
    that entire candidate in its existing atomic transaction.
    """
    selected, protected, issues = [], set(), []
    numbers = dict.fromkeys(normalized_identity(doc["identity"]["invoice_no"])
                            for doc in [*historical, *finals])
    for number in numbers:
        matches = lambda docs: [doc for doc in docs
                               if normalized_identity(doc["identity"]["invoice_no"]) == number]
        old, history, final = matches(state["documents"].values()), matches(historical), matches(finals)
        all_docs = [*old, *history, *final]
        sellers = {normalized_identity(doc["identity"]["seller"]) for doc in all_docs} - {""}
        unknown_seller = any(not normalized_identity(doc["identity"]["seller"]) for doc in all_docs)
        groups = [(history, final)] if unknown_seller else [
            ([doc for doc in history if normalized_identity(doc["identity"]["seller"]) == seller],
             [doc for doc in final if normalized_identity(doc["identity"]["seller"]) == seller])
            for seller in sorted(sellers)]
        for history_group, final_group in groups:
            options = final_group or history_group
            if not options:
                continue
            ambiguous = (unknown_seller and len(sellers) > 1
                         or len({doc["business_hash"] for doc in options}) > 1
                         or any(doc.get("version_status") == "uncertain" for doc in options))
            if not ambiguous:
                selected.append(options[0])
                continue
            affected = [*history_group, *final_group]
            protected.update((doc["key"], doc["business_hash"]) for doc in affected)
            sources = [{"file": doc.get("source", {}).get("file", ""),
                        "sheet": doc.get("source", {}).get("sheet", ""), "relation": "context"}
                       for doc in affected]
            invoice = options[0]["identity"]["invoice_no"]
            issues.append({"field": "invoice_no", "title": "本次未更新发票 " + invoice,
                           "problem": "发票 " + invoice + " 的本次版本或替换对象不能唯一确定。",
                           "effect": "该票原正式记录保持不变；其他已确定发票列入同一个待确认报表。",
                           "action": "请对照所列来源，保留需要采用的完整最终版本后重新处理。",
                           "level": "important", "category": "identity", "kind": "uncertain",
                           "blocking": False, "locations": sources})
    return selected, protected, issues


def merge_documents(state, incoming):
    validate_state(state)
    next_state = copy.deepcopy(state)
    next_state["fields"] = definitions()
    next_state["business_contract"] = BUSINESS_CONTRACT
    batch, replacements, changes, summary = {}, {}, [], {"added": 0, "revised": 0, "unchanged": 0}
    for document in incoming:
        validate_document(document)
        key = document["key"]
        peer = _replacement_key(document, batch)
        old_key = _replacement_key(document, state["documents"])
        if ((peer is not None and (peer != key or batch[peer]["business_hash"] != document["business_hash"]))
                or (old_key is not None and old_key in replacements.values() and replacements.get(key) != old_key)):
            raise _invoice_conflict(document, list(batch.values()),
                                    "同批存在同一 Invoice 的竞争版本，请明确本次版本后重试")
        batch.setdefault(key, document)
        replacements[key] = old_key
    for key, document in batch.items():
        old_key = replacements[key]
        old = state["documents"].get(old_key)
        if old and old["business_hash"] == document["business_hash"]:
            summary["unchanged"] += 1
            continue
        if old:
            changes.extend(document_changes(old, document))
            summary["revised"] += 1
        else:
            summary["added"] += 1
        if old_key is not None and old_key != key:
            next_state["documents"].pop(old_key)
        next_state["documents"][key] = copy.deepcopy(document)
        for row in document["rows"]:
            for name in row["values"]:
                if name not in next_state["columns"]:
                    next_state["columns"].append(name)
                next_state["fields"][name] = copy.deepcopy(document.get("fields", {}).get(name, field_metadata(document, name)))
    for name, field in next_state["fields"].items():
        current = [doc["fields"][name] for doc in next_state["documents"].values() if name in doc.get("fields", {})]
        if current:
            field.pop("source_labels", None)
            for definition in current:
                merge_field_labels(field, definition)
    next_state["columns"] = ordered_columns(next_state["columns"], next_state["fields"])
    return next_state, changes, summary
