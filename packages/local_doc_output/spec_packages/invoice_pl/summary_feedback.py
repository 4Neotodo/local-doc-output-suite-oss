"""Nonblocking comparisons of LLM-identified summaries, on the same basis."""
from decimal import Decimal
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


def _printed_places(raw_value, field_places):
    """原件合计的印出小数位：带小数点的写法取其位数（0.94 为 2 位），上限为输出位数；
    整数写法（20、20.0 转写后无法区分印的是 20 还是 20.000）按输出位数比较，不放宽。
    原件例子：S7 B901-03 原件 0.94CBM，明细整托 0.9405，输出 0.941，按印出位数相等。"""
    raw=str(raw_value).strip().lower()
    if "." in raw and "e" not in raw:
        return min(len(raw.split(".",1)[1]), field_places)
    return field_places


def _row_labels(records):
    """“文件 工作表 第N行（货号 X）”；位置未知的行用识别序号之外的现有标识，不猜。"""
    result=[]
    for row in records:
        ref=identity(row.get("source_pl_ref"))
        item=text_value(row.get("source_item_no") or row.get("item_no"))
        place=f"{ref.source_name} {ref.worksheet_name} 第{ref.physical_row}行" if ref else "位置未确定的行"
        result.append(place + (f"（货号 {item}）" if item else ""))
    return result


def text_value(value):
    return value.strip() if isinstance(value, str) and value.strip() else None


def _missing_operand_rows(field, volume_basis, lines, groups):
    """原件合计无法核对时，列出是哪些行的哪项值未确定；只对能逐行判定的合计给出，其余返回 None。"""
    if field == "total_cbm" and volume_basis == "cartons":
        found, what = [r for r in lines if size(r.get("carton_size_cm")) is None or number(r.get("cartons")) is None], "纸箱尺寸或箱数"
    elif field == "total_cbm" and volume_basis == "pallets":
        found, what = [{"source_pl_ref": g.get("source_pl_ref")} for g in groups if g.get("cbm_unrounded") is None], "托数或托盘尺寸"
    elif field in {"total_quantity", "total_cartons", "total_net_weight"}:
        key = field[6:]
        found, what = [r for r in lines if number(r.get(key)) is None], {"quantity": "数量", "cartons": "箱数", "net_weight": "净重"}[key]
    else:
        return None
    return (found, what) if found else None


def _rounding_bound(values, source_value):
    """逐行按印出位数舍入、合计又按印出位数舍入时，合计差的可算上界：每个带小数的行取半个末位，合计取半个末位；整数值按精确值计。"""
    bound = Decimal(0)
    for v in list(values) + [source_value]:
        exponent = v.as_tuple().exponent
        if isinstance(exponent, int) and exponent < 0:
            bound += Decimal(5).scaleb(exponent - 1)
    return bound


def _collapsed_quantity(raw, lines):
    """套件展开成多个组件行时，每个套件只数一次（与发票侧同一规则）；各组件合计不相等或有缺值则不折叠，返回 None。"""
    parent_of = {r.get("line_id"): (r.get("_source_name"), r.get("_component_parent_id"))
                 for r in rows(raw.get("invoice", {}).get("lines"))
                 if isinstance(r, dict) and r.get("_component_parent_id") is not None}
    plain, parents = [], {}
    for line in lines:
        parent = parent_of.get(line.get("matched_invoice_line_id"))
        quantity = number(line.get("quantity"))
        if parent is None:
            plain.append(quantity)
        else:
            parents.setdefault(parent, {}).setdefault(line["matched_invoice_line_id"], []).append(quantity)
    if not parents:
        return None
    for components in parents.values():
        sums = {total(quantities) for quantities in components.values()}
        if len(sums) != 1 or None in sums:
            return None
        plain.append(next(iter(sums)))
    return total(plain)


def compare_summaries(raw, data, *, carton_override_sources=()):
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
        currencies = {r.get("currency") for r in lines if r.get("currency") and r.get('quantity') != 0}
        currencies.update(c['currency'] for c in charges if c.get('currency'))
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
    def unavailable(source, field=None, reason="原件汇总的完整范围或明细对应关系尚未确定", missing=None):
        label={"total_quantity":"数量", "total_cartons":"箱数", "total_pallets":"托数", "total_net_weight":"净重", "total_gross_weight":"毛重", "total_cbm":"材积"}.get(field, "汇总")
        locations=[]
        for summary in rows(raw.get("packing_list",{}).get("source_summaries")):
            if isinstance(summary,dict) and summary.get("source_name")==source:
                locations=with_details(locations,rows(summary.get("locations")))
        if missing:
            # 已知缺的是哪些行：只列这些行，不把整份明细都当作位置。
            records, what = missing
            locations=with_details(locations,detail_locations(records,"source_pl_ref",source))
            reason=f"以下行缺少{what}，算不出明细合计：" + "、".join(_row_labels(records)[:8]) + (f" 等共 {len(records)} 行" if len(records) > 8 else "")
        else:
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
                    component_note = "；本PI按完整组件展开展示，原汇总仍保留原行计数，请核对两种计数方式" if field == "total_quantity" and any(r.get("_component_parent_id") for r in rows(raw.get("invoice", {}).get("lines"))) else ""
                    reason = f"原件合计 {before}，按明细计算 {after}；请核对差异，输出采用已确定明细的计算值{component_note}"
                    explained = False
                    if component_note:
                        # 每个套件母行只数一次：这样合计与原件相等，说明差只来自组件展开，数量没有多算或漏算。
                        parents, collapsed = set(), []
                        for r in rows(raw.get("invoice", {}).get("lines")):
                            parent = r.get("_component_parent_id") if isinstance(r, dict) else None
                            if parent is None:
                                collapsed.append(number(r.get("quantity")) if isinstance(r, dict) else None)
                            elif parent not in parents:
                                parents.add(parent)
                                collapsed.append(number(r.get("pricing_quantity")))
                        explained = total(collapsed) == before
                        if explained:
                            reason = (f"原件合计 {before} 按原 PI 商品行计数；本票套件按完整组件展开展示，明细计算 {after}。"
                                      "两者采用不同的计数方式，数量没有多算或漏算。")
                    warnings.append({**issue("/invoice/"+("grand_total" if field=="total_amount" else field),reason,review=False),"code":"SOURCE_TOTAL_DIFFERS","locations":locations,"source_value":str(before),"calculated_value":str(after),
                                     **({"explained_by_components":True} if explained else {})})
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
        groups=[g for g in pl["pallet_groups"] if g["source_file"]==source and not g.get('zero_only')]
        group_ids={g["pallet_group_id"] for g in groups}
        lines=[r for r in pl["lines"] if r["pallet_group_id"] in group_ids and r.get('quantity') != 0]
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
            # 原件合计覆盖整份箱单；即使含他票不能用于本票，仍按整份说明核对。
            whole = raw.get("_whole_pallet_tares", {}).get(source)
            if whole is not None:
                extras.append(number(whole))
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
            # 原件已按不打托纸箱直装输出时，不再拿原件按托计的材积、含托毛重、托数合计与输出比对（规格 §7/§9）。
            if source in carton_override_sources:
                if (field == "total_cbm" and volume_basis == "pallets") or (
                    field == "total_gross_weight" and basis == "includes_pallets"
                ) or (field == "total_pallets" and source_value is not None and source_value > 0):
                    continue
            places=3 if field=="total_cbm" else 2 if "weight" in field else None
            if source_value is None or actual is None:
                reason = "原件数值未能确定" if source_value is None else "对应明细操作数尚未完整确定"
                missing_rows = _missing_operand_rows(field, volume_basis, lines, groups) if source_value is not None else None
                if field == "total_gross_weight" and basis not in {"includes_pallets", "goods_only"}:
                    reason = "原件毛重是否包含托盘自重尚未确定"
                elif field == "total_cbm" and volume_basis not in {"pallets", "cartons"}:
                    reason = "原件材积是按托盘还是按纸箱计算，仍待核对"
                unavailable(source, field, reason, missing_rows)
                continue
            normalized=_rounded(actual,"0.001" if places==3 else "0.01") if places else actual
            if places:
                quantum=Decimal(1).scaleb(-_printed_places(totals[field], places))
                equal=_rounded(actual,quantum)==_rounded(source_value,quantum)
            else:
                equal=source_value==actual
            source_value=_rounded(source_value,"0.001" if places==3 else "0.01") if places else source_value
            entry={"source_name":source,"field":field,"status":"MATCH" if equal else "DIFFERS",
                   "source_value":decimal_text(source_value),"calculated_value":decimal_text(normalized),
                   "basis":basis if field=="total_gross_weight" else volume_basis if field=="total_cbm" else "detail"}
            comparisons.append(entry)
            if not equal:
                records=groups if field=="total_pallets" or (field=="total_cbm" and volume_basis=="pallets") else lines
                if field=="total_gross_weight": records=list(records)+weights
                locations=with_details(summary.get("locations",[]),detail_locations(records,"source_pl_ref",source))
                zero_pallet_carton = bool(groups) and all(
                    g.get("crate_pallets") == 0 and g.get("cbm_basis") == "carton_dimensions"
                    and g.get("pallet_size_cm") is None and g.get("pallet_tare_weight") is None
                    for g in groups
                )
                label = {"pallets":"托盘尺寸", "cartons":"纸箱尺寸",
                         "includes_pallets":"含托盘自重", "goods_only":"不含托盘自重的货物毛重"}.get(entry["basis"], "明细")
                if zero_pallet_carton and field == "total_cbm" and volume_basis == "pallets":
                    reason = (f"原件按托盘口径标示合计 {entry['source_value']}，本次按纸箱尺寸计算 {entry['calculated_value']}；"
                              "请核对原件口径与明细，本次保留按纸箱计算的明细")
                elif zero_pallet_carton and field == "total_gross_weight" and basis == "includes_pallets":
                    reason = (f"原件按含托盘自重标示合计 {entry['source_value']}，本次按不含托盘自重的货物毛重计算 {entry['calculated_value']}；"
                              "请核对原件口径与明细，本次保留不含托重的明细")
                else:
                    reason = (f"原件标示合计 {entry['source_value']}，按本次识别给定的{label}计算 {entry['calculated_value']}；"
                              "请核对原件的汇总方式和明细，本次保留原明细")
                flags = {}
                if field == "total_quantity" and (collapsed := _collapsed_quantity(raw, lines)) is not None and collapsed == source_value:
                    # 套件在箱单里按组件展开列出，原合计按套数：每个套件只数一次即与原合计相等。
                    flags = {"explained_by_components": True}
                    reason = (f"原件合计 {entry['source_value']} 按套数计；本批套件按完整组件展开列出，明细计算 {entry['calculated_value']}。"
                              "两者采用不同的计数方式，数量没有多算或漏算。")
                elif field in {"total_net_weight", "total_gross_weight"}:
                    row_values = [number(r[field[6:]]) for r in lines if number(r[field[6:]]) is not None]
                    raw_source, raw_actual = number(totals[field]), actual
                    bound = _rounding_bound(row_values, raw_source)
                    if abs(raw_source - raw_actual) <= bound:
                        flags = {"explained_by_rounding": True, "rounding_bound": decimal_text(bound)}
                        reason = (f"原件标示合计 {entry['source_value']}，按明细逐行相加 {entry['calculated_value']}，"
                                  f"差 {decimal_text(abs(raw_source - raw_actual))} 不超过 {len(row_values)} 行按印出位数舍入的上界 {decimal_text(bound)}，属舍入差异。")
                warnings.append({**issue("/packing_list/"+field, reason,
                    source=source,review=False),"code":"SOURCE_TOTAL_DIFFERS", "calculated_source_value":entry["calculated_value"],"source_value":entry["source_value"],"calculated_value":entry["calculated_value"],"locations":locations, **flags})
    _scope_to_one_file(raw, warnings)
    return comparisons,warnings


def _scope_to_one_file(raw, warnings):
    """同角色有多份来源时，单份文件的原件合计差异写明是哪一份，避免读成整票数（B901-03、B901-07 实例）。"""
    pi = {e.get("source_name") for e in rows(raw.get("_pi_source_summaries")) if isinstance(e, dict)}
    pl = {s.get("source_name") for s in rows(raw.get("packing_list", {}).get("source_summaries")) if isinstance(s, dict)}
    for w in warnings:
        source = w.get("source_name")
        if w.get("code") not in {"SOURCE_TOTAL_DIFFERS", "SOURCE_SAY_AMOUNT_DIFFERS"} or not source:
            continue
        if len(pi if source in pi else pl) > 1 and not str(w.get("reason", "")).startswith("仅 "):
            w["reason"] = f"仅 {source} 一份：" + str(w.get("reason", ""))

