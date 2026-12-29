"""Nonblocking comparisons of LLM-identified summaries, on the same basis."""
from .semantic_data import number, rows, total, decimal_text, identity, issue, size, product
from .invoice_workbook import _rounded

def detail_locations(records, key, source=None):
    """Carry established source rows only; never guess a numerical source column."""
    result=[]
    for row in records:
        ref=identity(row.get(key)) if isinstance(row,dict) else None
        if ref and (source is None or ref.source_name==source):
            item={"source_name":ref.source_name,"worksheet_name":ref.worksheet_name,
                  "physical_row":ref.physical_row,"relation":"detail"}
            if item not in result: result.append(item)
    return result


def with_details(locations, details):
    result=list(rows(locations))
    for item in details:
        if item not in result: result.append(item)
    return result


def compare_summaries(raw, data):
    comparisons, warnings = [], []
    # Each PI's printed totals refer to its own rows, never the combined invoice.
    for entry in rows(raw.get("_pi_source_summaries")):
        if not isinstance(entry, dict):
            continue
        source = entry.get("source_name")
        original = entry.get("invoice", {})
        lines = [r for r in data["invoice"]["lines"] if r.get("_source_name") == source]
        charges = [r for r in data["invoice"]["additional_charges"] if r.get("_source_name") == source]
        merchandise = total(number(r["amount"]) for r in lines) if lines else None
        grand = total([merchandise, total(number(r["amount"], signed=True) for r in charges)])
        currencies = {r.get("currency") for r in lines + charges if r.get("currency")}
        if len(currencies) > 1:
            merchandise = grand = None
        scoped = {**data["invoice"], "lines": lines, "additional_charges": charges,
                  "total_quantity": total(number(r["quantity"]) for r in lines) if lines else None,
                  "merchandise_total": decimal_text(merchandise, 2), "grand_total": decimal_text(grand, 2),
                  "currency": original.get("currency")}
        checks, notices = compare_summaries({"invoice": original, "packing_list": {}},
            {"invoice": scoped, "packing_list": {"lines": [], "pallet_groups": []}})
        comparisons.extend({**c, "source_name": source} for c in checks)
        warnings.extend({**w, "source_name": source,
            **({"calculated_source_value": w["calculated_value"]} if "calculated_value" in w else {})} for w in notices)
    def unavailable(source, field=None, reason="原件汇总的完整范围或明细对应关系尚未确定"):
        label={"total_quantity":"数量", "total_cartons":"箱数", "total_pallets":"托数", "total_net_weight":"净重", "total_gross_weight":"毛重", "total_cbm":"材积"}.get(field, "汇总")
        locations=[]
        for summary in rows(raw.get("packing_list",{}).get("source_summaries")):
            if isinstance(summary,dict) and summary.get("source_name")==source:
                locations=with_details(locations,rows(summary.get("locations")))
        locations=with_details(locations,detail_locations(rows(data["packing_list"].get("lines")),"source_pl_ref",source))
        warnings.append({**issue("/packing_list" + ("/" + field if field else ""), f"原件{label}尚未能核对：{reason}；保留已确定的明细，未据此改写输出。", source=source, review=False),
                         "code":"SOURCE_SUMMARY_UNVERIFIED","locations":locations})
    for source in rows(raw.get("_summary_unavailable_sources")):
        unavailable(source)
    inv_summary = raw.get("invoice",{}).get("source_summary")
    if isinstance(inv_summary, dict) and inv_summary.get("scope") == "whole_file":
        original = inv_summary.get("totals", {})
        inv = data["invoice"]
        if isinstance(original, dict):
            expected = {"total_quantity":inv["total_quantity"]}
            basis = inv_summary.get("amount_basis")
            if basis in {"merchandise_total", "grand_total"}:
                expected["total_amount"] = inv[basis]
            for field, value in expected.items():
                records=rows(inv.get("lines")) + (rows(inv.get("additional_charges")) if field=="total_amount" and basis=="grand_total" else [])
                locations=with_details(inv_summary.get("locations",[]),detail_locations(records,"source_ref"))
                before, after = number(original.get(field),signed=True), number(value,signed=True)
                if before is None or after is None:
                    continue
                if field == "total_amount":
                    before, after = _rounded(before,"0.01"), _rounded(after,"0.01")
                comparisons.append({"field":field,"status":"MATCH" if before==after else "DIFFERS", "basis":basis,
                                    "source_value":decimal_text(before),"calculated_value":decimal_text(after)})
                if before != after:
                    component_note = "；本PI按完整组件展开展示，原汇总仍保留原行计数，请核对两种口径" if field == "total_quantity" and any(r.get("_component_parent_id") for r in rows(raw.get("invoice", {}).get("lines"))) else ""
                    warnings.append({**issue("/invoice/"+("grand_total" if field=="total_amount" else field),f"原件合计 {before}，按明细计算 {after}；请核对差异，输出采用已确定明细的计算值{component_note}",review=False),"code":"SOURCE_TOTAL_DIFFERS","locations":locations,"source_value":str(before),"calculated_value":str(after)})
        original_say=inv_summary.get("say")
        say_amount=number(inv_summary.get("say_amount"), signed=True)
        say_basis=inv_summary.get("say_amount_basis", inv_summary.get("amount_basis"))
        current_amount=number(inv.get(say_basis), signed=True) if say_basis in {"merchandise_total", "grand_total"} else None
        if say_amount is not None and current_amount is not None and _rounded(say_amount,"0.01") != _rounded(current_amount,"0.01"):
            warnings.append({**issue("/invoice/grand_total",f"原件大写金额表示 {say_amount}，按明细计算 {current_amount}；输出采用明细计算值，请核对差异",review=False),
                "code":"SOURCE_SAY_AMOUNT_DIFFERS","status":"difference","kind":"total_difference","level":"important",
                "source_value":str(say_amount),"calculated_value":str(current_amount),
                "locations":with_details(inv_summary.get("locations",[]),detail_locations(rows(inv.get("lines"))+rows(inv.get("additional_charges")),"source_ref"))})
        elif isinstance(original_say,str) and inv["grand_total"] is not None:
            from .invoice_workbook import format_total_amount_text
            calculated_say=format_total_amount_text(decimal_text(current_amount, 2) if current_amount is not None else inv["grand_total"], inv.get("currency"))
            if " ".join(original_say.upper().split()) != " ".join(calculated_say.upper().split()):
                warnings.append({**issue("/invoice/grand_total","原件大写金额文字与本次按明细生成的文字不同，请核对原件；文字差异不直接代表金额错误",review=False),"code":"SOURCE_SAY_TEXT_DIFFERS","status":"info","kind":"info","level":"explanation","locations":with_details(inv_summary.get("locations",[]),detail_locations(rows(inv.get("lines"))+rows(inv.get("additional_charges")),"source_ref"))})
    pl=data["packing_list"]
    for summary in rows(raw.get("packing_list",{}).get("source_summaries")):
        if not isinstance(summary,dict):
            unavailable(None)
            continue
        source=summary.get("source_name")
        totals=summary.get("totals")
        if summary.get("scope")!="whole_file" or not isinstance(totals,dict):
            unavailable(source)
            continue
        groups=[g for g in pl["pallet_groups"] if g["source_file"]==source]
        group_ids={g["pallet_group_id"] for g in groups}
        lines=[r for r in pl["lines"] if r["pallet_group_id"] in group_ids]
        if not lines:
            unavailable(source)
            continue
        calculated={"total_"+k:total(number(r[k]) for r in lines) for k in ("quantity","cartons","net_weight","gross_weight")}
        calculated["total_pallets"]=total(number(g["crate_pallets"]) for g in groups)
        volume_basis=summary.get("cbm_basis")
        if volume_basis == "pallets":
            calculated["total_cbm"]=total(number(g["cbm_unrounded"]) for g in groups)
        elif volume_basis == "cartons":
            volumes=[]
            for row in lines:
                dimensions=size(row.get("carton_size_cm"))
                volume=(product(*(number(dimensions[k]) for k in ("length","width","height")), number(row.get("cartons")), number("0.000001"))
                        if dimensions else None)
                volumes.append(volume)
            calculated["total_cbm"]=total(volumes)
        else:
            calculated["total_cbm"]=None
        basis=summary.get("gross_weight_basis")
        weights=[g for g in groups if g.get("pallet_tare_weight") is not None]
        if basis=="includes_pallets":
            extras=[number(g["pallet_tare_weight"]) if g["pallet_tare_included"] is False else 0 if g["pallet_tare_included"] is True else None for g in weights]
            calculated["total_gross_weight"]=total([calculated["total_gross_weight"],total(extras)])
        elif basis=="goods_only":
            included=[number(g["pallet_tare_weight"]) if g["pallet_tare_included"] is True else 0 if g["pallet_tare_included"] is False else None for g in weights]
            subtract=total(included)
            calculated["total_gross_weight"]=None if subtract is None else total([calculated["total_gross_weight"],-subtract])
        else:
            calculated["total_gross_weight"]=None
        for field,actual in calculated.items():
            if totals.get(field) is None:
                continue
            source_value=number(totals[field])
            places=3 if field=="total_cbm" else 2 if "weight" in field else None
            if source_value is None or actual is None:
                reason = "原件数值未能确定" if source_value is None else "对应明细操作数尚未完整确定"
                if field == "total_gross_weight" and basis not in {"includes_pallets", "goods_only"}:
                    reason = "原件毛重是否包含托盘自重尚未确定"
                elif field == "total_cbm" and volume_basis not in {"pallets", "cartons"}:
                    reason = "原件材积采用托盘还是纸箱口径尚未确定"
                unavailable(source, field, reason)
                continue
            normalized=_rounded(actual,"0.001" if places==3 else "0.01") if places else actual
            source_value=_rounded(source_value,"0.001" if places==3 else "0.01") if places else source_value
            equal=source_value==normalized
            entry={"source_name":source,"field":field,"status":"MATCH" if equal else "DIFFERS",
                   "source_value":decimal_text(source_value),"calculated_value":decimal_text(normalized),
                   "basis":basis if field=="total_gross_weight" else volume_basis if field=="total_cbm" else "detail"}
            comparisons.append(entry)
            if not equal:
                records=groups if field=="total_pallets" or (field=="total_cbm" and volume_basis=="pallets") else lines
                if field=="total_gross_weight": records=list(records)+weights
                locations=with_details(summary.get("locations",[]),detail_locations(records,"source_pl_ref",source))
                label = {"pallets":"托盘尺寸", "cartons":"纸箱尺寸",
                         "includes_pallets":"含托盘自重", "goods_only":"不含托盘自重的货物毛重"}.get(entry["basis"], "明细")
                reason = (f"原件标示合计 {entry['source_value']}，按本次识别给定的{label}计算 {entry['calculated_value']}；"
                          "请核对原件汇总口径及明细，未改写明细事实")
                warnings.append({**issue("/packing_list/"+field, reason,
                    source=source,review=False),"code":"SOURCE_TOTAL_DIFFERS", "calculated_source_value":entry["calculated_value"],"source_value":entry["source_value"],"calculated_value":entry["calculated_value"],"locations":locations})
    return comparisons,warnings

