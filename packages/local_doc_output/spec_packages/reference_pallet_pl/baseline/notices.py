"""LLM explanations attached to final facts; optional notices never gate output."""
from copy import deepcopy
from .semantic_data import identity, rows, text

EMPTY_REASON = "未取得可用值，具体原因尚未确定"


def metadata(entry):
    result={}
    for key in ("level","category","kind","title"):
        value=entry.get(key)
        if isinstance(value,str) and value.strip(): result[key]=value
    if isinstance(entry.get("locations"),list): result["locations"]=deepcopy(entry["locations"])
    return result


def bind(entries, source, *, base=0, allowed=None):
    """Bind transport-owned source/indexes without inventing a business reason."""
    result = []
    for entry in rows(entries):
        if not isinstance(entry, dict) or not text(entry.get("reason")):
            continue
        paths = []
        for path in rows(entry.get("paths")):
            if not isinstance(path, str) or not path.startswith(("/invoice/", "/packing_list/")):
                continue
            if allowed is not None and not any(path == a or path.startswith(a + "/") for a in allowed):
                continue
            if path.startswith("/packing_list/lines/"):
                bits = path.split("/")
                try:
                    if int(bits[3]) < 0:
                        continue
                    bits[3] = str(int(bits[3]) + base)
                except (ValueError, IndexError):
                    pass  # A collection/field shorthand is expanded after assembly.
                path = "/".join(bits)
            paths.append(path)
        if entry.get("category") == "amount" and entry.get("kind") == "total_difference" and any(p.rsplit("/",1)[-1] in {"amount", "grand_total", "merchandise_total", "total_amount", "say", "say_amount"} for p in paths):
            paths = [p for p in paths if p.rsplit("/",1)[-1] not in {"quantity", "total_quantity"}]
        if paths:
            result.append({**metadata(entry), "paths": paths, "source_name": source,
                           "reason": entry["reason"].strip()[:1200],
                           "suggestion": (text(entry.get("suggestion")) or "")[:600],
                           "status": entry.get("status") if entry.get("status") in
                           ("missing", "invalid", "uncertain", "difference", "info") else "uncertain"})
    return result


def revise(value, entries, source, accepted, allowed):
    # Repaired fields must not keep yesterday's explanation. An omitted new
    # explanation falls back to the final facts, never to a stale blank claim.
    def family(path):
        parts=path.split("/") if isinstance(path,str) else []
        return tuple(parts[:3]+[parts[-1]]) if len(parts)==5 and parts[2]=="lines" and parts[3].isdigit() else None
    accepted_families={family(p) for p in accepted if family(p)}
    old = []
    for entry in rows(value.get("notices")):
        if not isinstance(entry, dict):
            continue
        kept = [p for p in rows(entry.get("paths")) if not (
            p in accepted or (isinstance(p, str) and any(p.startswith(a + "/") for a in accepted)))
            or entry.get("source_name") not in (None, source)]
        if kept:
            same_source=entry.get("source_name") in (None,source)
            superseded=same_source and (len(kept)!=len(rows(entry.get("paths"))) or
                any(family(p) in accepted_families for p in kept if family(p)))
            if superseded:
                # Free prose can mention siblings outside its declared paths. Keep the
                # old text in diagnostics, not as a current assertion after review.
                value.setdefault("_superseded_notice_records",[]).append(deepcopy(entry))
                current={**entry,"paths":kept,"reason":"同类字段已在后续复核中调整，本项仍需核对；请查看所列原件位置。","suggestion":""}
                current.pop("title",None)
                old.append(current)  # Preserve risk/status/category for unresolved facts.
            else:
                old.append({**entry, "paths": kept})
    value["notices"] = old + bind(entries, source, allowed=allowed)


def final_feedback(package, raw, data, warnings):
    from .feedback import LABELS
    sources = package._source_material_names or ()
    shipping = getattr(package, "_shipping_source_name", None) or (sources[0] if sources else "出货 PI")
    states = {}

    def add(path, value, source, ref=None, item=None):
        parsed = identity(ref)
        location = (f"{parsed.worksheet_name} 第{parsed.physical_row}行" if parsed and
                    parsed.source_name == source and (source, parsed.worksheet_name) in package._source_sheet_order else
                    f"识别明细第{item}项（原件位置未确定）" if item else "")
        states[path] = {"value": value, "source_name": source, "location": location, "source_row_ref": ref}

    inv, pl = data["invoice"], data["packing_list"]
    for key in ("invoice_no", "pi_no", "seller_name", "seller_address", "customer_name",
                "customer_address", "customer_contract_no", "delivery_term", "main_mark", "side_mark",
                "shipped_from", "shipped_to", "currency", "customer_code", "shipped_per", "container_no", "footer_text", "invoice_date"):
        add("/invoice/"+key, inv.get(key), shipping)
    for i, row in enumerate(inv["lines"]):
        for key in ("item_no", "description", "pi_no", "po_no", "quantity", "unit_price", "amount"):
            add(f"/invoice/lines/{i}/{key}", row.get(key), row.get("_source_name") or shipping, row.get("source_ref"), i+1)
    for i, row in enumerate(inv["additional_charges"]):
        add(f"/invoice/additional_charges/{i}/amount", row.get("amount"), row.get("_source_name") or shipping, row.get("source_ref"), i+1)
    for key in ("total_quantity", "grand_total"):
        add("/invoice/"+key, inv.get(key), shipping)
    final_lines = {row["line_id"]: row for row in pl["lines"]}
    groups = {g["pallet_group_id"]: g for g in pl["pallet_groups"]}
    for i, original in enumerate(rows(raw.get("packing_list", {}).get("lines"))):
        if not isinstance(original, dict):
            continue
        row = final_lines.get(text(original.get("line_id")) or f"packing-{i+1}")
        if row is None:
            continue
        group = groups[row["pallet_group_id"]]
        source = group["source_file"] or "箱单"
        for key in ("item_no", "description", "row_po_no", "header_po_no", "po_no", "matched_invoice_line_id",
                    "quantity", "pcs_per_carton", "cartons", "net_weight", "gross_weight", "carton_size_cm",
                    "pallet_group_id", "crate_pallets", "pallet_size_cm", "pallet_tare_weight", "pallet_tare_included"):
            value = group.get(key) if key in ("crate_pallets", "pallet_size_cm", "pallet_tare_weight", "pallet_tare_included") else row.get(key)
            if key in ("row_po_no", "header_po_no"):
                value = row["po_no"]
            if key == "pallet_group_id":
                value = group["source_pallet_group_id"]
            add(f"/packing_list/lines/{i}/{key}", value, source, row.get("source_pl_ref"), i+1)
    for i, group in enumerate(pl["pallet_groups"]):
        for key in ("crate_pallets", "pallet_size_cm"):
            add(f"/packing_list/pallet_groups/{i}/{key}", group.get(key), group["source_file"], group.get("source_pl_ref"))
    for key in ("shipped_from_country", "shipped_to_country", "total_quantity", "total_cartons",
                "total_pallets", "total_net_weight", "total_gross_weight", "total_cbm"):
        add("/packing_list/"+key, pl.get(key), shipping if not key.startswith("total_") else "全部箱单")

    def effect(path, state, entry=None):
        if state["value"] is not None:
            return "本次保留识别值，请核对。" if entry and entry.get("status") == "uncertain" else "本次已保留确定内容。"
        impacts = []
        if path.startswith("/invoice/lines/") and path.rsplit("/",1)[-1] in ("quantity", "unit_price", "amount"):
            if inv["grand_total"] is None:
                impacts.append("相关金额、总金额及大写金额")
        if path.startswith("/invoice/additional_charges/") and inv["grand_total"] is None:
            impacts.append("总金额及大写金额")
        key = path.rsplit("/",1)[-1]
        if path.startswith("/packing_list/"):
            total_key = {"quantity":"total_quantity", "cartons":"total_cartons", "net_weight":"total_net_weight",
                         "gross_weight":"total_gross_weight", "crate_pallets":"total_pallets", "pallet_size_cm":"total_cbm",
                         "pallet_tare_included":"total_gross_weight"}.get(key)
            if total_key and pl[total_key] is None:
                impacts.append(LABELS[total_key])
        return "本次该项留空。" + ("以下相关输出也留空："+"、".join(impacts)+"。" if impacts else "")

    def expanded(path, entry=None):
        if not isinstance(path, str):
            return ()
        parts = path.strip("/").split("/")
        if len(parts) == 4 and parts[:2] == ["invoice", "lines"] and parts[-1] in {"source_amount", "bag_fee_applicable", "label_fee_applicable", "bag_fee_per_piece", "label_fee_per_carton", "billing_cartons"}:
            return ("/" + "/".join(parts[:-1] + ["amount"]),)
        category = (entry or {}).get("category")
        if parts[:2] == ["invoice", "source_summary"] and (len(parts) == 2 or parts[2:] == ["totals"]):
            # The model already supplied business meaning; do not infer it from prose.
            field = {"amount":"grand_total", "quantity":"total_quantity"}.get(category) if isinstance(category,str) else None
            return ("/invoice/"+field,) if field else (path,)
        if (parts[:2] == ["packing_list", "source_summaries"] and len(parts) in (3,4)
                and parts[2].isdigit() and (len(parts)==3 or parts[3]=="totals")):
            family = {"quantity":{"total_quantity","total_cartons","total_pallets"},
                      "weight_volume":{"total_net_weight","total_gross_weight","total_cbm"}}.get(category,set()) if isinstance(category,str) else set()
            candidates = {w["path"] for w in warnings if w.get("code")=="SOURCE_TOTAL_DIFFERS"
                          and w.get("source_name")==(entry or {}).get("source_name")
                          and w.get("path","").rsplit("/",1)[-1] in family}
            # A family can contain several independent totals. Bind only if unique.
            return tuple(candidates) if len(candidates)==1 else (path,)
        if parts[:2] == ["packing_list", "lines"] and parts[-1] in {"row_po_no", "header_po_no", "row_factory_po_no", "header_factory_po_no"}:
            # All source PO spellings describe the same rendered PO field.
            return expanded("/" + "/".join(parts[:-1] + ["po_no"]), entry)
        if len(parts) >= 3 and parts[:2] == ["invoice", "source_summary"]:
            field = parts[-1]
            return ("/invoice/" + ("grand_total" if field in {"total_amount", "say", "say_amount", "say_amount_basis"} else field),)
        if len(parts) == 5 and parts[:2] == ["packing_list", "source_summaries"] and parts[3] == "totals":
            return ("/packing_list/" + parts[-1],)
        if len(parts) == 3 and parts[1] == "lines" and not parts[2].isdigit():
            return tuple(p for p in states if p.startswith("/"+parts[0]+"/lines/") and p.endswith("/"+parts[2]))
        return (path,)

    def resolved(path, source=None):
        state = states.get(path)
        if state is None:
            return None
        if not source or source == state["source_name"]:
            return state
        if path.startswith("/packing_list/total_") and source in sources and source != shipping:
            return {**state, "source_name": source}
        if path in {"/invoice/total_quantity", "/invoice/grand_total", "/invoice/merchandise_total"} and source in getattr(package, "_shipping_source_names", (shipping,)):
            return {**state, "source_name": source}
        return None

    explanations = {}
    unbound_audits = {}
    for entry in rows(raw.get("notices")):
        if not isinstance(entry, dict) or not text(entry.get("reason")):
            continue
        for path in dict.fromkeys(p for original in rows(entry.get("paths")) for p in expanded(original,entry)):
            state = resolved(path, entry.get("source_name"))
            if state is None:
                if (path.startswith(("/invoice/source_summary", "/packing_list/source_summaries/"))
                        and entry.get("source_name") in sources and entry.get("status") in ("difference","uncertain","invalid")):
                    # An ambiguous audit-container path cannot establish an output effect.
                    # Preserve the model's source-bound issue without choosing a business field.
                    unbound_audits[(path,entry["source_name"])]=entry
                continue
            if entry.get("status", "uncertain") in ("missing", "invalid") and state["value"] is not None:
                continue
            explanations[(path, state["source_name"])] = (entry, state)
    package._notice_process = [deepcopy(n) for n in rows(raw.get("notices")) if isinstance(n,dict)
        and n.get("status")=="info" and n.get("level")=="explanation" and isinstance(n.get("kind"),str) and n["kind"] in {"normalization","location"}
        and text(n.get("reason")) and not any(
            isinstance(p, str) and (p.startswith(("/invoice/source_summary", "/packing_list/source_summaries"))
            or p in {"/invoice/total_quantity", "/invoice/grand_total", "/invoice/merchandise_total"}
            or p.startswith("/packing_list/total_")) for p in rows(n.get("paths")))]
    output, covered = [], set()
    for original in warnings:
        candidates = expanded(original["path"], original)
        path = candidates[0] if len(candidates) == 1 else original["path"]
        state = resolved(path, original.get("source_name"))
        key = (path, state["source_name"] if state else original.get("source_name"))
        entry = explanations.get(key, (None, None))[0]
        if original.get("po_coverage") and state and state["value"] is not None:
            continue
        # A general confirmation is not an explanation of a calculated mismatch.
        # Keep the source/calculated facts when the model did not report a difference.
        arithmetic_fact = original.get("code") in {"SOURCE_TOTAL_DIFFERS", "SOURCE_SAY_AMOUNT_DIFFERS", "SOURCE_LINE_AMOUNT_DIFFERS", "CROSS_ROLE_TOTAL_DIFFERS"}
        arithmetic_entry = entry if arithmetic_fact else None
        if arithmetic_fact:
            entry = None  # Free prose must not override the verified output calculation.
        item = deepcopy(original)
        item["path"] = path
        if arithmetic_entry:
            for location in metadata(arithmetic_entry).get("locations", []):
                if location not in item.setdefault("locations", []):
                    item["locations"].append(location)
        if state:
            actual_effect = effect(path,state,entry)
            if original.get("code") in {"SOURCE_TOTAL_DIFFERS", "SOURCE_SAY_AMOUNT_DIFFERS", "SOURCE_LINE_AMOUNT_DIFFERS", "CROSS_ROLE_TOTAL_DIFFERS"} and original.get("calculated_source_value") is not None:
                actual_effect = "本文件按已识别明细计算的值为 " + str(original["calculated_source_value"]) + "。"
                if state["value"] is None:
                    actual_effect += ("全部发票" if path.startswith("/invoice/") else "全部箱单") + "的该项合计因仍有未确定项而留空。"
            item.update(source_name=state["source_name"], location=state["location"], source_row_ref=state["source_row_ref"], value_missing=state["value"] is None, dependent_missing=path.endswith("/pallet_tare_included") and pl["total_gross_weight"] is None, effect=actual_effect)
        if original.get("code") == "CROSS_ROLE_TOTAL_DIFFERS":
            item["effect"] = original.get("effect", "双方按各自可信来源取值。")
        if entry:
            item.update(reason=entry["reason"], suggestion=entry.get("suggestion", ""), origin="llm")
            details=metadata(entry)
            if "locations" in details:
                merged=deepcopy(item.get("locations",[]))
                for location in details["locations"]:
                    if location not in merged: merged.append(location)
                details["locations"]=merged
            item.update(details)
            if isinstance(entry.get("status"),str): item["status"]=entry["status"]
        if key not in covered or entry is None:
            output.append(item)
        covered.add(key)
    for key, (entry, state) in explanations.items():
        if key in covered:
            continue
        # Successful recognition commentary stays in the raw diagnostic evidence.
        # Only unresolved facts and differences belong in the user's warning list;
        # free-form arithmetic inside an info note is not a verified output fact.
        if entry.get("status") == "info" and state["value"] is not None:
            continue
        path = key[0]
        output.append({"path":path,"source_name":state["source_name"],"location":state["location"],
                       "reason":entry["reason"],"suggestion":entry.get("suggestion", ""),
                       "origin":"llm", "effect":effect(path,state,entry), "review":False,
                       "value_missing":state["value"] is None,"source_row_ref":state["source_row_ref"],
                       **metadata(entry), **({"status":entry["status"]} if isinstance(entry.get("status"),str) else {})})
        covered.add(key)
    for (path,source),entry in unbound_audits.items():
        output.append({"path":path,"source_name":source,"location":"","source_row_ref":None,
                       "reason":entry["reason"],"suggestion":entry.get("suggestion",""),
                       "origin":"llm","effect":"请按所列原件位置核对。","review":False,
                       "value_missing":False,"status":entry["status"],**metadata(entry)})
    for path, state in states.items():
        optional = path.rsplit("/",1)[-1] in ("pallet_tare_included", "header_po_no", "row_po_no")
        if any(p == path for p, _ in covered) or state["value"] is not None or optional:
            continue
        output.append({"path":path,"source_name":state["source_name"],"location":state["location"],
                       "reason":("未取得可用的托盘自重，尚不能区分原件未单列还是识别未确定；本次未单列该项，请按所列区域核对。" if path.endswith("/pallet_tare_weight") else EMPTY_REASON),"suggestion":"", "origin":"fallback",
                       "effect":effect(path,state), "review":False,"value_missing":True,"source_row_ref":state["source_row_ref"],
                       **({"status":"uncertain","kind":"missing"} if path.endswith("/pallet_tare_weight") else {})})
    return output
