"""LLM explanations attached to final facts; optional notices never gate output."""
from copy import deepcopy
from decimal import Decimal, InvalidOperation
import json
import re

from local_doc_output.source_materials import validate_cell_coordinate

from .semantic_data import identity, is_carton_override_entry, is_carton_override_path, number, rows, text

EMPTY_REASON = "未取得可用值，具体原因尚未确定"
# 箱单抬头 SHIPPED FROM … TO … 的国别：不是“行”上的值，通用的“请核对原件这些行是否确实没有…”说法会误导（B901 82e06ce9：表头起运地、目的地都有值）。
COUNTRY_PLACES = {"/packing_list/shipped_from_country": ("shipped_from", "起运"), "/packing_list/shipped_to_country": ("shipped_to", "目的")}


# 成品版式不印托号、托数、托盘尺寸的客户版式（E901 版式只印纸箱行、材积和托盘自重行；见 customer_workbooks.e901）。
PALLET_NOT_PRINTED_LAYOUTS = {"E901"}
PALLET_FACT_FIELDS = {"pallet_size_cm", "pallet_group_id", "crate_pallets", "pallet_no"}


def country_reason(country, place):
    label = country[1]
    return (f"表头已识别{label}地“{place}”，但没有取得对应的{label}国别，输出箱单抬头的该处留空。" if place
            else f"{label}地和{label}国别都没有取得，输出箱单抬头的该处留空。")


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
    fresh = bind(entries, source, allowed=allowed)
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
                # 首轮说明被局部复核取代：不再展示（复核给出的新说明在 fresh 里）。原文只留在诊断记录。
                value.setdefault("_superseded_notice_records",[]).append(deepcopy(entry))
                continue
            old.append({**entry, "paths": kept})
    value["notices"] = old + fresh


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
            if row.get('quantity') == 0 and key in {'unit_price', 'po_no'}:
                continue
            add(f"/invoice/lines/{i}/{key}", row.get(key), row.get("_source_name") or shipping, row.get("source_ref"), i+1)
    for i, row in enumerate(inv["additional_charges"]):
        add(f"/invoice/additional_charges/{i}/amount", row.get("amount"), row.get("_source_name") or shipping, row.get("source_ref"), i+1)
    for key in ("total_quantity", "grand_total"):
        add("/invoice/"+key, inv.get(key), shipping)
    pure_carton_sources = set(getattr(package, "_pure_carton_sources", ()))
    zero_pallet_group_ids = set(getattr(package, "_zero_pallet_group_ids", ()))
    carton_override_sources = set(getattr(package, "_carton_override_sources", ()))
    final_lines = {row["line_id"]: row for row in pl["lines"]}
    groups = {g["pallet_group_id"]: g for g in pl["pallet_groups"]}
    group_index_by_id = {g["pallet_group_id"]: idx for idx, g in enumerate(pl["pallet_groups"])}
    line_to_group_idx = {}
    for i, original in enumerate(rows(raw.get("packing_list", {}).get("lines"))):
        if not isinstance(original, dict):
            continue
        row = final_lines.get(text(original.get("line_id")) or f"packing-{i+1}")
        if row is None or row.get('quantity') == 0:
            continue
        group = groups[row["pallet_group_id"]]
        line_to_group_idx[i] = group_index_by_id[row["pallet_group_id"]]
        source = group["source_file"] or "箱单"
        for key in ("item_no", "description", "row_po_no", "header_po_no", "po_no", "matched_invoice_line_id",
                    "quantity", "pcs_per_carton", "cartons", "net_weight", "gross_weight", "carton_size_cm",
                    "pallet_group_id", "crate_pallets", "pallet_size_cm", "pallet_tare_weight", "pallet_tare_included"):
            value = group.get(key) if key in ("crate_pallets", "pallet_size_cm", "pallet_tare_weight", "pallet_tare_included") else row.get(key)
            if key in ("pallet_tare_weight", "pallet_tare_included") and source in raw.get("_whole_pallet_tares", {}):
                continue  # 已核实整票自重，各托留空不是缺项。
            if key in ("row_po_no", "header_po_no"):
                value = row["po_no"]
            if key == "pallet_group_id":
                value = group["source_pallet_group_id"]
            if key in ("item_no", "matched_invoice_line_id") and (row.get("invoice_scope") == "other" or row.get('_reference_problem')):
                continue  # 另票行本就不对应本票 PI，PI 货号和对应为空不是缺失（规格 §4）
            add(f"/packing_list/lines/{i}/{key}", value, source, row.get("source_pl_ref"), i+1)
    for i, group in enumerate(pl["pallet_groups"]):
        if group.get('zero_only'):
            continue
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
            if state["source_name"] in pure_carton_sources and key in ("crate_pallets", "pallet_size_cm", "pallet_tare_weight"):
                if key == "pallet_size_cm":
                    return "本次该项留空（原件为纯纸箱出货，已按纸箱尺寸计算体积）。"
                if key == "crate_pallets":
                    return "本次该项留空（原件为纯纸箱出货无托盘；总托盘数留空）。" if pl["total_pallets"] is None else "本次该项留空（原件为纯纸箱出货无托盘）。"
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
            candidates = {w["path"] for w in warnings if w.get("code") in {"SOURCE_TOTAL_DIFFERS","SOURCE_SUMMARY_UNVERIFIED"}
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

    def pi_row(path):
        """货号路径所在的 PI 行（箱单行取所关联的 PI 行）。"""
        _, section, _, index, _ = path.split("/")
        row = rows(raw.get(section, {}).get("lines"))[int(index)]
        if section == "packing_list":
            line_id = final_lines[text(row.get("line_id")) or f"packing-{int(index)+1}"]["matched_invoice_line_id"]
            row = next((r for r, line in zip(rows(raw.get("invoice", {}).get("lines")), inv["lines"]) if line["line_id"] == line_id), None)
        return row

    def only_own_item(path):
        """客户货号留空的行：其 PI 行（箱单行取所关联的 PI 行）模型给了我方货号、且该号能在该原件行回读时返回该号。"""
        row = pi_row(path)
        own, ref = (text(row.get("our_item_no")), identity(row.get("source_ref"))) if isinstance(row, dict) else (None, None)
        if not own or ref is None:
            return None
        def squash(value):
            return "".join(value.split()).casefold()
        on_row = [fact for (sheet, coordinate), fact in getattr(package, "_source_cells", {}).get(ref.source_name, {}).items()
                  if sheet == ref.worksheet_name and validate_cell_coordinate(coordinate)[0] == ref.physical_row and fact.value_text is not None]
        return own if any(squash(own) in squash(str(json.loads(f.value_text)) if f.value_type == "STRING" else f.value_text) for f in on_row) else None

    def pallet_facts_unused(source):
        """该客户版式不印托盘事实，且该来源每个原生组的体积按纸箱尺寸算、没有托盘自重进毛重：托盘字段对成品没有影响。"""
        groups = [g for g in pl["pallet_groups"] if g.get("source_file") == source]
        return (data.get("layout") in PALLET_NOT_PRINTED_LAYOUTS and bool(groups)
                and all(g.get("cbm_basis") == "carton_dimensions" and g.get("pallet_tare_weight") is None
                        and g.get("pallet_tare_included") is None for g in groups))

    def attention_flags(path, state):
        """Facts the adapter needs to grade a notice: tare already counted by the output; pallet grouping of a carton-only source."""
        field = path.rsplit("/", 1)[-1]
        flags = {}
        if field == "pallet_tare_weight" and state["value"] is not None and states.get(
                path.rsplit("/", 1)[0] + "/pallet_tare_included", {}).get("value") is not None:
            flags["tare_resolved"] = True       # 托重和含入口径都已有值：输出已按此计入毛重
        if field == "pallet_group_id" and state["source_name"] in pure_carton_sources:
            flags["pure_carton_group"] = True    # 纸箱直装来源没有托盘，组托说明并入“纸箱直装”一条
        if field in PALLET_FACT_FIELDS and pallet_facts_unused(state["source_name"]):
            flags["pallet_facts_unused"] = True  # 成品不印托盘事实、该来源材积按纸箱算、毛重不含托重：托盘说明改不了成品上的任何值
        return flags

    def billing_marks(entry):
        """只挂在计费箱数、标签费费率和原行金额上的说明所涉的行路径；说到别的字段（单价、数量等）不算。"""
        marks = [re.fullmatch(r"(/invoice/lines/\d+)/(billing_cartons|source_amount|label_fee_per_carton)", p) if isinstance(p, str) else None
                 for p in rows(entry.get("paths"))]
        return marks if all(marks) and any(m[2] == "billing_cartons" for m in marks) else None

    def billing_note(entry):
        """只说计费箱数、且所涉各行金额都取回读到的原行金额：计费箱数不印，改不了成品上的任何值。"""
        marks = billing_marks(entry)
        return bool(marks) and all(m[1] in raw.get("_source_amounts", {}) for m in marks)

    def with_billing_rows(entry):
        """仍为重要的计费箱数说明（有行金额没有回读到）必须列出所涉行；原因里没有行号时用户无从下手（E901-a 82e06ce9 “底座类标签费”）。"""
        marks = billing_marks(entry)
        if not marks or billing_note(entry):
            return entry
        places = []
        for line in dict.fromkeys(m[1] for m in marks):
            state = states.get(line + "/amount")
            if state:
                places.append(f"{state['source_name']} {state['location']}")
        listed = "；".join(places[:8]) + (f" 等共 {len(places)} 行" if len(places) > 8 else "")
        return {**entry, "reason": entry["reason"] + f"（涉及：{listed}）"} if places else entry

    all_pl_sources = {g["source_file"] for g in pl["pallet_groups"] if g.get("source_file")}
    sole_pl_source = len(all_pl_sources) == 1
    override_entry_ids = set()
    override_locations = {src: [] for src in carton_override_sources}
    for entry in rows(raw.get("notices")):
        if not isinstance(entry, dict) or not text(entry.get("reason")):
            continue
        for src in carton_override_sources:
            if is_carton_override_entry(entry, src, sole_pl_source=sole_pl_source):
                override_entry_ids.add(id(entry))
                for loc in metadata(entry).get("locations", []):
                    if loc not in override_locations[src]:
                        override_locations[src].append(loc)
                break

    def _plain_decimal(value):
        rendered = format(value, "f")
        if "." in rendered:
            rendered = rendered.rstrip("0").rstrip(".")
        return rendered

    def _weight_text(value):
        exponent = value.as_tuple().exponent
        if isinstance(exponent, int) and exponent < -2:
            return f"{value:,f}"
        return f"{value:,.2f}"

    def _find_source_number_cell(source, value, preferred_locations=()):
        """核对模型读到的原件合计值确能在 summary 所引区域内回读（AGENTS §14 ①）；所引区域外同值的格不作依据，回读不到就不列该项。
        实例：0.7.2 第二轮验收离线变体把托板数改成 25，曾按全来源搜到明细 G7 的 25 箱而写成“托板 25 块”。"""
        given = number(value)
        if given is None:
            return None
        source_cells = getattr(package, "_source_cells", {}).get(source)
        if not source_cells:
            return None
        tolerance = abs(given) * Decimal("0.0000001")

        def matches(fact):
            try:
                if abs(Decimal(str(fact.numeric_value())) - given) <= tolerance:
                    return True
            except (ValueError, InvalidOperation, TypeError):
                pass
            if fact.value_type == "STRING" and fact.value_text is not None:
                try:
                    raw_text = str(json.loads(fact.value_text))
                except (ValueError, TypeError):
                    raw_text = str(fact.value_text)
                for token in re.findall(r"\d+(?:,\d{3})*(?:\.\d+)?", raw_text):
                    parsed = number(token.replace(",", ""))
                    if parsed is not None and abs(parsed - given) <= tolerance:
                        return True
            return False

        preferred = []
        for loc in rows(preferred_locations):
            if not isinstance(loc, dict) or loc.get("source_name") not in (None, source):
                continue
            sheet = loc.get("worksheet_name") or loc.get("sheet")
            if not isinstance(sheet, str):
                continue
            addr = loc.get("cell_range") or loc.get("range") or loc.get("cell")
            if isinstance(addr, str) and addr.strip():
                parts = addr.replace("$", "").upper().split(":")
                try:
                    r1, c1 = validate_cell_coordinate(parts[0])
                    r2, c2 = validate_cell_coordinate(parts[-1])
                except ValueError:
                    continue
                for (sh, coord), fact in source_cells.items():
                    if sh == sheet:
                        r, c = validate_cell_coordinate(coord)
                        if min(r1, r2) <= r <= max(r1, r2) and min(c1, c2) <= c <= max(c1, c2):
                            preferred.append((sh, coord, fact))
            elif isinstance(loc.get("physical_row"), int):
                target_row = loc["physical_row"]
                for (sh, coord), fact in source_cells.items():
                    if sh == sheet and validate_cell_coordinate(coord)[0] == target_row:
                        preferred.append((sh, coord, fact))

        for sh, coord, fact in preferred:
            if matches(fact):
                return {"source_name": source, "worksheet_name": sh, "cell_range": coord, "relation": "evidence"}
        return None

    def _build_carton_override_notice(source):
        summary = next(
            (s for s in rows(raw.get("packing_list", {}).get("source_summaries"))
             if isinstance(s, dict) and s.get("scope") == "whole_file" and s.get("source_name") == source),
            None,
        )
        totals = summary.get("totals") if isinstance(summary, dict) and isinstance(summary.get("totals"), dict) else {}
        summary_locs = rows(summary.get("locations")) if isinstance(summary, dict) else []
        locs = list(override_locations.get(source, []))
        for loc in summary_locs:
            if isinstance(loc, dict) and loc not in locs:
                locs.append(deepcopy(loc))
        parts = []
        raw_pallets = number(totals.get("total_pallets"), integer=True)
        if raw_pallets is not None and raw_pallets > 0:
            cell_loc = _find_source_number_cell(source, raw_pallets, summary_locs)
            if cell_loc is not None:
                parts.append(f"托板 {int(raw_pallets)} 块")
                if cell_loc not in locs:
                    locs.append(cell_loc)
        if isinstance(summary, dict) and summary.get("cbm_basis") == "pallets":
            raw_cbm = number(totals.get("total_cbm"))
            if raw_cbm is not None:
                cell_loc = _find_source_number_cell(source, raw_cbm, summary_locs)
                if cell_loc is not None:
                    parts.append(f"按托计材积 {_plain_decimal(raw_cbm)}")
                    if cell_loc not in locs:
                        locs.append(cell_loc)
        if isinstance(summary, dict) and summary.get("gross_weight_basis") == "includes_pallets":
            raw_gross = number(totals.get("total_gross_weight"))
            if raw_gross is not None:
                cell_loc = _find_source_number_cell(source, raw_gross, summary_locs)
                if cell_loc is not None:
                    parts.append(f"含托合计毛重 {_weight_text(raw_gross)}")
                    if cell_loc not in locs:
                        locs.append(cell_loc)
        prefix = f"{source} " if len(all_pl_sources) > 1 else ""
        unused_clause = f"原件另印有{'、'.join(parts)}，未采用。" if parts else ""
        reason = (
            f"{prefix}原件写明不打托，已按纸箱直装输出：毛重只计货物，材积按纸箱尺寸计算。"
            f"{unused_clause}如实际打了托，请让工厂改箱单后重新放入。"
        )
        return {
            "path": "/packing_list/total_cbm",
            "source_name": source,
            "location": "",
            "source_row_ref": None,
            "reason": reason,
            "suggestion": "如实际打了托，请让工厂改箱单后重新放入。",
            "origin": "program",
            "effect": "本文件按纸箱直装输出：毛重只计货物，材积按纸箱尺寸计算，托盘资料未采用。",
            "review": False,
            "value_missing": False,
            "status": "info",
            "kind": "normalization",
            "level": "important",
            "category": "weight_volume",
            "title": "原件写明不打托，已按纸箱直装",
            "locations": locs,
            "carton_override_notice": True,
        }

    explanations, all_explanations = {}, {}
    unbound_audits = {}
    for entry in rows(raw.get("notices")):
        if not isinstance(entry, dict) or not text(entry.get("reason")):
            continue
        is_absorbed_override = id(entry) in override_entry_ids
        entry = with_billing_rows(entry)
        for path in dict.fromkeys(p for original in rows(entry.get("paths")) for p in expanded(original,entry)):
            if is_absorbed_override and is_carton_override_path(path):
                continue  # 该来源不打托说明已由程序组织的唯一重要提醒承载，不另出卡片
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
            all_explanations.setdefault((path, state["source_name"]), []).append((entry, state))
    package._notice_process = [deepcopy(n) for n in rows(raw.get("notices")) if isinstance(n,dict)
        and n.get("status")=="info" and n.get("level")=="explanation" and isinstance(n.get("kind"),str) and n["kind"] in {"normalization","location"}
        and text(n.get("reason")) and not any(
            isinstance(p, str) and (p.startswith(("/invoice/source_summary", "/packing_list/source_summaries"))
            or p in {"/invoice/total_quantity", "/invoice/grand_total", "/invoice/merchandise_total"}
            or p.startswith("/packing_list/total_")) for p in rows(n.get("paths")))]
    def cited_rows(locations):
        found = set()
        for location in rows(locations):
            if not isinstance(location, dict):
                continue
            sheet = (location.get("source_name"), location.get("worksheet_name"))
            if isinstance(location.get("physical_row"), int):
                found.add(sheet + (location["physical_row"],))
            if isinstance(location.get("cell_range"), str):
                try:
                    ends = [validate_cell_coordinate(part)[0] for part in location["cell_range"].split(":")]
                except ValueError:
                    continue
                found.update(sheet + (row,) for row in range(min(ends), max(ends) + 1))
        return found

    def other_fact(entry, original):
        """模型说明所引原件行与程序这条提示所引的行没有一行相同：说的是同一字段上的另一件事，不并入、不被取代。
        90a117ee 验收：B901、E901 的“定金比例未列扣减金额”引付款条款行，被并进大写金额提示后降为一般或整条消失。"""
        if original.get("code") is None:
            return False
        own = cited_rows(metadata(entry).get("locations"))
        if not own:
            # 没引原件位置时按模型声明的状态区分：程序提示报的是差异、模型说明报的是未确定（或反之），不是同一件事
            # （b7b57e00 E901 第1次两读的定金说明都没给位置，被并进大写金额差异提示后消失）。
            # “尚未能核对”类提示（未确定）本就要与模型的差异说明合并（test_invoice_pl_f11），不在此列。
            return (original.get("status") in {"difference", "info"} and isinstance(entry.get("status"), str)
                    and entry["status"] != original["status"])
        return not (own & cited_rows(original.get("locations")))

    output, covered = [], set()
    same_fact, other_facts = set(), set()
    for src in sorted(carton_override_sources):
        output.append(_build_carton_override_notice(src))
    for original in warnings:
        candidates = expanded(original["path"], original)
        path = candidates[0] if len(candidates) == 1 else original["path"]
        state = resolved(path, original.get("source_name"))
        key = (path, state["source_name"] if state else original.get("source_name"))
        entry = explanations.get(key, (None, None))[0]
        arithmetic_fact = original.get("code") in {"SOURCE_TOTAL_DIFFERS", "SOURCE_SAY_AMOUNT_DIFFERS", "SOURCE_LINE_AMOUNT_DIFFERS", "CROSS_ROLE_TOTAL_DIFFERS",
                                                   "CHARGE_OUTSIDE_SOURCE_TOTAL", "INVOICE_DESCRIPTION_MISSING"}
        for candidate, _ in all_explanations.get(key, ()):
            (other_facts if other_fact(candidate, original) else same_fact).add(id(candidate))
        if entry is not None and other_fact(entry, original):
            # 同一字段上模型的另一条说明若与本提示同事，取最后那条并入（与原先一致）。
            entry = next((c for c, _ in reversed(all_explanations[key]) if not other_fact(c, original)), None)
        if original.get("po_coverage") and state and state["value"] is not None:
            continue
        # A general confirmation is not an explanation of a calculated mismatch.
        # Keep the source/calculated facts when the model did not report a difference.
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
            item.update(attention_flags(path, state))
        if original.get("code") in {"CROSS_ROLE_TOTAL_DIFFERS", "PI_ROW_NOT_PACKED", "PL_SOURCES_OVERLAP", "PI_HEADER_DIFFERS"}:
            item["effect"] = original.get("effect", "Invoice 按 PI 填，PL 按箱单填。")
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
            if entry.get("status") in {"uncertain", "difference", "invalid"}:
                item.pop("pallet_absent_optional", None)
            if billing_note(entry) and original.get("code") is None and original.get("status") == "info":
                item["billing_note"] = True      # 程序的“计费箱数按原金额反算”与模型的计费箱数说明是同一件事
        if key not in covered or entry is None:
            output.append(item)
        covered.add(key)
    # 程序已按同一重量字段给出合计差异（原件合计或 PI 对箱单）时，模型对同一重量的行级差异说明是同一事实，不再另出一条。
    total_diffs = {w["path"].rsplit("/", 1)[-1] for w in warnings
                   if w.get("code") in {"SOURCE_TOTAL_DIFFERS", "CROSS_ROLE_TOTAL_DIFFERS"}}
    pending = [(key, value) for key, value in explanations.items() if key not in covered]
    # 程序已有提示的字段上，与这些提示所引原件行都不重合的模型说明是另一件事，单独列出（规格“提示分级表”下的合并说明）。
    pending += [(key, value) for key, values in all_explanations.items() if key in covered for value in values
                if id(value[0]) in other_facts and id(value[0]) not in same_fact]
    for key, (entry, state) in pending:
        if (entry.get("status") == "difference" and key[0].startswith("/packing_list/lines/")
                and key[0].rsplit("/", 1)[-1] in {"gross_weight", "net_weight"}
                and "total_" + key[0].rsplit("/", 1)[-1] in total_diffs):
            raw.setdefault("_superseded_weight_notices", []).append(deepcopy(entry))
            continue
        # Successful recognition commentary stays in the raw diagnostic evidence.
        # Only unresolved facts and differences belong in the user's warning list;
        # free-form arithmetic inside an info note is not a verified output fact.
        if entry.get("status") == "info" and state["value"] is not None:
            continue
        path = key[0]
        field_name = path.rsplit("/", 1)[-1]
        extra_flags = {}
        if (state["value"] is None and state["source_name"] in pure_carton_sources
                and field_name in ("crate_pallets", "pallet_size_cm", "pallet_tare_weight")
                and entry.get("status") == "missing"):
            extra_flags["pallet_absent_optional"] = True
        output.append({"path":path,"source_name":state["source_name"],"location":state["location"],
                       "reason":entry["reason"],"suggestion":entry.get("suggestion", ""),
                       "origin":"llm", "effect":effect(path,state,entry), "review":False,
                       "value_missing":state["value"] is None,"source_row_ref":state["source_row_ref"],
                       **metadata(entry), **({"status":entry["status"]} if isinstance(entry.get("status"),str) else {}),
                       **extra_flags, **attention_flags(path, state), **({"billing_note": True} if billing_note(entry) else {})})
        covered.add(key)
    for (path,source),entry in unbound_audits.items():
        output.append({"path":path,"source_name":source,"location":"","source_row_ref":None,
                       "reason":entry["reason"],"suggestion":entry.get("suggestion",""),
                       "origin":"llm","effect":"请按所列原件位置核对。","review":False,
                       "value_missing":False,"status":entry["status"],**metadata(entry)})
    for path, state in states.items():
        field_name = path.rsplit("/",1)[-1]
        # PI 行上的采购 PO 通常本就不印；空白不是缺失（见规格“提示分级表”）。
        optional = field_name in ("pallet_tare_included", "header_po_no", "row_po_no") or (
            field_name == "po_no" and path.startswith("/invoice/lines/"))
        if any(p == path for p, _ in covered) or state["value"] is not None or optional:
            continue
        parts = path.strip("/").split("/")
        if len(parts) == 4 and parts[:2] == ["packing_list", "lines"] and parts[2].isdigit():
            line_idx = int(parts[2])
            g_idx = line_to_group_idx.get(line_idx)
            if (g_idx is not None and pl["pallet_groups"][g_idx]["pallet_group_id"] in zero_pallet_group_ids
                    and state["source_name"] not in pure_carton_sources
                    and field_name in ("pallet_size_cm", "pallet_tare_weight", "pallet_group_id")):
                continue
            if field_name in ("crate_pallets", "pallet_size_cm") and line_idx in line_to_group_idx:
                g_path = f"/packing_list/pallet_groups/{line_to_group_idx[line_idx]}/{field_name}"
                if g_path in states:
                    continue
            if field_name == "pallet_group_id" and state["source_name"] in pure_carton_sources:
                continue
        if len(parts) == 4 and parts[:2] == ["packing_list", "pallet_groups"] and parts[2].isdigit():
            g_idx = int(parts[2])
            if (g_idx < len(pl["pallet_groups"])
                    and pl["pallet_groups"][g_idx]["pallet_group_id"] in zero_pallet_group_ids
                    and state["source_name"] not in pure_carton_sources
                    and field_name in ("pallet_size_cm", "pallet_tare_weight")):
                continue
        if field_name == "item_no" and (row := pi_row(path)) is not None and row.get("_item_no_unresolved"):
            continue                                       # 货号出处列复核未能确认而留空：已有一条重要提示（item_column.recheck）
        own_item = only_own_item(path) if field_name == "item_no" else None
        country = COUNTRY_PLACES.get(path)
        pure_optional = state["source_name"] in pure_carton_sources and field_name in ("crate_pallets", "pallet_size_cm", "pallet_tare_weight")
        reason = ("未取得可用的托盘自重，尚不能区分原件未单列还是识别未确定；本次未单列该项，请按所列区域核对。" if path.endswith("/pallet_tare_weight")
                  else country_reason(country, inv.get(country[0])) if country else EMPTY_REASON)
        output.append({"path":path,"source_name":state["source_name"],"location":state["location"],
                       "reason":reason,"suggestion":"请在输出的箱单抬头补填该国别。" if country else "", "origin":"fallback",
                       "effect":effect(path,state), "review":False,"value_missing":True,"source_row_ref":state["source_row_ref"],
                       **({"status":"uncertain","kind":"missing"} if path.endswith("/pallet_tare_weight") else {"status":"missing","kind":"missing"}),
                       **({"pallet_absent_optional":True} if pure_optional else {}),
                       **({"own_item_no":own_item} if own_item else {})})
    return output
