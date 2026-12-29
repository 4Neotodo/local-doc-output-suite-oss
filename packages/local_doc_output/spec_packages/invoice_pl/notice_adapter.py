"""Invoice-specific attention rules; no extraction or output-value changes."""
from local_doc_output.phase_b.user_notices import notice, report, source_location
from local_doc_output.source_materials import validate_cell_coordinate, workbook_declared_extent
from .semantic_data import identity, rows
from .feedback import LABELS
from .notices import EMPTY_REASON

AMOUNT={"amount","unit_price","grand_total","total_amount","merchandise_total","additional_charges","pricing_quantity","bag_fee_per_piece","label_fee_per_carton","billing_cartons","currency"}
QUANTITY={"quantity","total_quantity","cartons","total_cartons","pcs_per_carton","crate_pallets","total_pallets","matched_invoice_line_id","packing_list"}
MEASURE={"net_weight","gross_weight","total_net_weight","total_gross_weight","total_cbm","pallet_size_cm","carton_size_cm","pallet_group_id","pallet_tare_weight","pallet_tare_included"}
IDENTITY={"invoice_no","pi_no","po_no","row_po_no","header_po_no","customer_contract_no","seller_name","customer_name","item_no"}


def category(field):
    return "amount" if field in AMOUNT else "quantity" if field in QUANTITY else "weight_volume" if field in MEASURE else "identity" if field in IDENTITY else "recognition" if field in {"source_ref","source_pl_ref","source_pi_ref","line_id","review_note"} else "supplement"


def locations(package, entries, default_source):
    result=[]
    cells=getattr(package,"_source_cells",{})
    for entry in rows(entries):
        if not isinstance(entry,dict):
            continue
        source=entry.get("source_name") or default_source
        if not isinstance(source,str) or source not in (package._source_material_names or ()):
            continue
        sheet=entry.get("worksheet_name") or entry.get("sheet")
        if not isinstance(sheet,str) or (source,sheet) not in package._source_sheet_order:
            continue
        relation=entry.get("relation","evidence")
        address=entry.get("cell_range") or entry.get("range") or entry.get("cell")
        if isinstance(address,str):
            address=address.replace("$","").upper()
            parts=address.split(":")
            try:
                if len(parts) not in (1,2):
                    continue
                start=validate_cell_coordinate(parts[0]); end=validate_cell_coordinate(parts[-1])
                if start[0]>end[0] or start[1]>end[1]:
                    continue
                facts=[validate_cell_coordinate(coord) for name,coord in cells.get(source,{}) if name==sheet]
                # Verify a real source region, without identifying any business field.
                if not facts or not any(start[0]<=r<=end[0] and start[1]<=c<=end[1] for r,c in facts):
                    continue
                max_row,max_col=workbook_declared_extent(getattr(package,"_source_materials",{}).get(source),sheet,cells.get(source,{}))
                if end[0]>max_row or end[1]>max_col:
                    continue
            except (ValueError,TypeError):
                continue
            location=source_location(source,sheet=sheet,cell_range=address,relation=relation)
        elif type(entry.get("physical_row",entry.get("row"))) is int and entry.get("physical_row",entry.get("row"))>0:
            row=entry.get("physical_row",entry.get("row"))
            if not any(sh==sheet and validate_cell_coordinate(coord)[0]==row for sh,coord in cells.get(source,{})):
                continue
            location=source_location(source,sheet=sheet,row=row,relation=relation)
        elif type(entry.get("page_number")) is int and entry["page_number"]>0:
            material=getattr(package,"_source_materials",{}).get(source)
            if not any(image.worksheet_name==sheet and image.page_number==entry["page_number"] for image in getattr(material,"images",())):
                continue
            location=source_location(source,sheet=sheet,page=entry["page_number"],region=entry.get("region") or "行列未定位",relation=relation)
        else:
            continue
        if location not in result:
            result.append(location)
    return result


def fallback_location(package,item):
    source=item.get("source_name") or "来源文件未确定"
    ref=identity(item.get("source_row_ref"))
    if ref and ref.source_name==source:
        facts=getattr(package,"_source_cells",{}).get(source,{})
        row_cells=[coord for sheet,coord in facts if sheet==ref.worksheet_name and validate_cell_coordinate(coord)[0]==ref.physical_row]
        if row_cells:
            if item.get("value_missing"):
                ordered=sorted(row_cells,key=lambda coord:validate_cell_coordinate(coord)[1])
                return source_location(source,sheet=ref.worksheet_name,cell_range=ordered[0]+":"+ordered[-1],relation="context")
            return source_location(source,sheet=ref.worksheet_name,row=ref.physical_row)
    return source_location(source)


NOT_FOUND = "原件里没有找到"
OWN_ITEM_ONLY = "该行客户货号为空（原件只有我方货号），输出留空。"
PALLET = {"crate_pallets", "total_pallets", "pallet_size_cm", "pallet_tare_weight", "pallet_tare_included", "pallet_group_id"}
SOURCE_CODES = {"SOURCE_TOTAL_DIFFERS", "SOURCE_SAY_AMOUNT_DIFFERS", "SOURCE_LINE_AMOUNT_DIFFERS",
                "CROSS_ROLE_TOTAL_DIFFERS", "PI_ROW_NOT_PACKED", "PL_SOURCES_OVERLAP", "PI_PL_QUANTITY_DIFFERS"}
# 暂不能比较／尚未能核对：没有可核对的差额。与同一字段的模型差异说明合并、或输出该合计因此留空时不按此降级。
UNVERIFIED_CODES = {"CROSS_ROLE_TOTAL_UNVERIFIED", "SOURCE_SUMMARY_UNVERIFIED"}
# 出货时才有的信息：PI 上本来没有，由用户出单时填写，合成一条一般提示。
TO_FILL = {"invoice_date": "发票日期", "shipped_per": "船名", "container_no": "柜号"}


def grade(field, cat, status, kind, code, missing, dependent_missing, declared, origin):
    """按 human_spec.md「提示分级表」判级：只看这一项对用户使用输出的影响，不再按“字段类别＋状态”一刀切。"""
    if code == "CROSS_ROLE_TOTAL_DIFFERS" and field == "total_cbm":   # PI 材积是订单估算口径，与箱单的差用户无具体可做的事：一般（毛重、净重仍为重要）
        return "general"
    if code in SOURCE_CODES:                                   # 原件合计/大写/行金额与明细不符；跨文件差异；PI 明细无包装行；两类来源重复
        return "important"
    if code in UNVERIFIED_CODES:                               # 暂不能比较／尚未能核对：一般；合并了差异说明或合计因此留空：重要
        return "important" if status in {"difference", "invalid"} or kind == "conflict" or missing else "general"
    if code == "INVOICE_DESCRIPTION_MISSING":                  # 发票明细没有商品描述：这份发票不能直接用，重要（b2d3789c E901 第1次）
        return "important"
    if code == "PL_QUANTITY_UNIT_UNCONFIRMED":                 # 箱单数量单位待核：一般
        return "general"
    if code == "PI_HEADER_DIFFERS":                            # 多份 PI 表头表尾：关键项不同为重要，其余一般（级别由生成处按表给出）
        return declared
    if code == "SOURCE_SAY_TEXT_DIFFERS":
        return "important" if status == "difference" else "explanation" if status == "info" else "general"
    if field == "invoice_no":                                  # 发票号为空
        return "important" if missing or status in {"invalid", "uncertain", "difference"} else "general"
    if field == "review_note":                                 # 历史 PL 覆盖或分组尚未确认
        return "important"
    if field in PALLET:                                        # 托数、托盘尺寸、托盘自重缺失为一般；有值待核或毛重合计受影响才重要
        return "important" if status in {"difference", "invalid"} or dependent_missing or (status == "uncertain" and not missing) else "general"
    if cat in {"quantity", "amount", "weight_volume"}:         # 数量、货物对应、金额、重量体积、计费口径
        if status in {"difference", "invalid", "uncertain"} or missing or kind == "conflict":
            return "important"
        return "explanation" if declared == "explanation" and status == "info" else "general"
    if field in IDENTITY and (kind == "conflict" or status == "difference"):   # 业务号冲突
        return "important"
    if origin != "llm" and declared == "important":            # 包自己声明的重要提醒（如分别包装组件未确认）
        return "important"
    return "explanation" if declared == "explanation" and not (missing or status in {"difference", "invalid", "uncertain"}) else "general"


def _facts(warning):
    field = warning.get("path", "").rsplit("/", 1)[-1]
    # 模型声明为说明、未给状态的（局部复核的说明常不带 status）按说明，不按“待确认”升为重要：
    # a2bb8c6c B902 第1、3次“毛重合计含独立托板自重…属正常相加”被列为重要提示。
    status = warning.get("status") or ("info" if warning.get("level") == "explanation" and not warning.get("value_missing") else "uncertain")
    status = status if isinstance(status, str) else "uncertain"
    missing = warning.get("value_missing", False)
    kind = warning.get("kind")
    kind = kind if isinstance(kind, str) and kind else ("missing" if missing and status == "missing" else "conflict" if status == "difference" else "uncertain")
    return field, status, missing, kind


def _pure_carton_absent(warning):
    field, status, missing, kind = _facts(warning)
    return (bool(warning.get("pallet_absent_optional"))
            and field in {"crate_pallets", "pallet_size_cm", "pallet_tare_weight"}
            and bool(missing)
            and status not in {"difference", "invalid"}
            and kind != "conflict"
            and not warning.get("dependent_missing")
            and not (warning.get("origin") == "llm" and status == "uncertain"))


def build(package):
    items = []
    to_fill, to_fill_sources = {}, []
    carton_sources, carton_locs = [], []
    unverified = []
    empty_places = {}                                          # (分组键, 通用说明) -> 各行位置
    no_po, no_po_sources = [], []
    pallet_unused = {}                                         # 来源 -> 不影响成品的托盘说明
    warnings = list(package._run_warnings)
    carton_note = any(_pure_carton_absent(w) for w in warnings)
    for warning in warnings:
        field, status, missing, kind = _facts(warning)
        label = LABELS.get(field, "相关内容")
        cat = category(field)
        supplied_category = warning.get("category")
        if field not in LABELS and isinstance(supplied_category, str) and supplied_category in {"identity", "quantity", "amount", "weight_volume", "supplement", "recognition"}:
            cat = supplied_category
        code = warning.get("code")
        supplied_level = warning.get("level")
        declared = supplied_level if isinstance(supplied_level, str) and supplied_level in {"important", "general", "explanation"} else "general"
        locs = locations(package, warning.get("locations"), warning.get("source_name"))
        if not locs:
            locs = [fallback_location(package, warning)]
        else:
            ref = identity(warning.get("source_row_ref"))
            if ref and ref.source_name == warning.get("source_name"):
                covered = False
                for loc in locs:
                    if loc.get("file") != ref.source_name or loc.get("sheet") != ref.worksheet_name:
                        continue
                    address = loc.get("cell_range")
                    if address:
                        parts = address.split(":")
                        covered = covered or validate_cell_coordinate(parts[0])[0] <= ref.physical_row <= validate_cell_coordinate(parts[-1])[0]
                    covered = covered or loc.get("row") == ref.physical_row
                if not covered:
                    contextual = fallback_location(package, {**warning, "value_missing": True})
                    if contextual.get("cell_range") and contextual not in locs:
                        locs.append(contextual)
        # 待填写项：发票日期、船名、柜号合成一条一般提示。
        if field in TO_FILL and missing and status in {"missing", "uncertain"}:
            to_fill[field] = TO_FILL[field]
            to_fill_sources.extend(loc for loc in locs if loc not in to_fill_sources)
            continue
        # 纸箱直装、无托盘信息：整票最多一条说明（含纸箱直装来源的组托关系说明）。
        if _pure_carton_absent(warning) or warning.get("pure_carton_group") or (carton_note and field == "total_pallets" and missing):
            source = warning.get("source_name")
            if field != "total_pallets" and source and source not in carton_sources:
                carton_sources.append(source)
                carton_locs.append(source_location(source))
            continue
        # 采购 PO 只出现在打印区外的来源列，各来源“未印采购 PO”合并为一条一般提示。
        if field in {"po_no", "row_po_no", "header_po_no"} and missing and status in {"missing", "uncertain"} and code is None and declared != "important":
            source = warning.get("source_name")
            if source and source not in no_po:
                no_po.append(source)
            no_po_sources.extend(loc for loc in locs if loc not in no_po_sources)
            continue
        # 成品版式不印托盘事实、材积按纸箱算、毛重不含托重：该来源的托盘说明合并为一条一般提示（E901 82e06ce9 E901-b：托盘尺寸为推算值、托号缺失原为重要）。
        if warning.get("pallet_facts_unused") and warning.get("source_name"):
            reason = warning.get("reason")
            entry = pallet_unused.setdefault(warning["source_name"], {"reasons": [], "sources": []})
            if warning.get("origin") == "llm" and isinstance(reason, str) and reason and reason not in entry["reasons"]:
                entry["reasons"].append(reason)
            entry["sources"].extend(loc for loc in locs if loc not in entry["sources"])
            continue
        # 暂不能完成跨文件比较：统一为一般，合并为一条。
        if code == "CROSS_ROLE_TOTAL_UNVERIFIED" and status not in {"difference", "invalid"}:
            unverified.append((warning, locs))
            continue
        level = grade(field, cat, status, kind, code, missing, warning.get("dependent_missing"), declared, warning.get("origin"))
        if warning.get("carton_override_notice"):
            level = "important"                                # 规格 §9 分级表：按纸箱直装输出但原件印有托盘资料的说明为重要提醒
        if field == "item_no" and str(warning.get("path", "")).startswith("/packing_list/lines/") and level == "important":
            level = "general"                                  # 箱单货号写法与 PI 不同：输出按已关联的 PI 货号，原文保留，只需核对（S7 7217afa6 E901-02 08.0.183）
        if warning.get("tare_resolved") and level == "important" and status == "uncertain":
            level = "general"                                  # 托重与含入口径已有值、输出已按此计入毛重：只需核对，不是未决风险
        if warning.get("billing_note") and level == "important":
            level = "general"                                  # 单纯说明计费箱数口径：计费箱数不印、金额取原件；算不平由程序另行提示（S7 7271f04e E901-b）
        if warning.get("explained_by_components") or warning.get("explained_by_rounding"):
            level = "explanation"                              # 套件按模板展开造成的合计计数差：说明，不是数量风险
        title = warning.get("title") or (label + "缺失" if missing else label + "需核对")
        message = warning.get("reason", "该项需核对")
        # 没有信息量的话改为字段名加当前状态。
        empty_where = None
        if message == EMPTY_REASON:
            message = f"原件对应行未取得{label}，输出中该栏留空；请按所列原件位置核对。"
            ref = identity(warning.get("source_row_ref"))
            where = (f"{ref.source_name} {ref.worksheet_name} 第{ref.physical_row}行" if ref else warning.get("location") or
                     warning.get("source_name") or "来源位置未确定")
            on_pi = warning.get("path", "").startswith("/invoice/")
            empty_where = ("PI " if on_pi else "箱单 ") + where
            if warning.get("own_item_no"):                     # 客户货号确为空，原件只有我方货号：不再让用户核对有没有货号
                message = OWN_ITEM_ONLY
                empty_where += f"（{'原件' if on_pi else '对应的 PI 行'}只有我方货号 {warning['own_item_no']}）"
        # A multi-field model title cannot hide this field's required attention.
        if field == "invoice_no" and missing and code != "PI_HEADER_DIFFERS":
            title = "缺少发票号"
        if code == "SOURCE_TOTAL_DIFFERS":
            title = ("数量合计按组件展开展示" if warning.get("explained_by_components") else
                     label + "合计差在舍入范围内" if warning.get("explained_by_rounding") else
                     label + "不一致：原件 " + str(warning.get("source_value", "待核对")) + "，明细计算 " + str(warning.get("calculated_value", "待核对")))
        group_key = None
        if missing and level == "general" and kind == "missing":
            group_key = "missing:" + field + ":" + str(warning.get("dependent_missing", False))
            title = NOT_FOUND + label
            if message == OWN_ITEM_ONLY:
                title, group_key = "客户货号为空", group_key + ":own"
        items.append(notice(level=level, category=cat, kind=kind, field=field, title=title,
                            message=message, effect=warning.get("effect", ""),
                            action=warning.get("suggestion", ""), sources=locs, group_key=group_key))
        if empty_where and group_key:
            places = empty_places.setdefault((group_key, message), [])
            if empty_where not in places:
                places.append(empty_where)
    if to_fill:
        names = [name for key, name in TO_FILL.items() if key in to_fill]
        items.append(notice(level="general", category="supplement", kind="missing", field="shipped_per",
                            title="待填写项：" + "、".join(names),
                            message="以下各项原件未提供，请在输出文件中填写：" + "、".join(names) + "。",
                            effect="本次这些项留空。", action="", sources=to_fill_sources, group_key="to_fill"))
    if carton_sources:
        items.append(notice(level="general", category="weight_volume", kind="missing", field="crate_pallets",
                            title="纸箱直装，无托盘信息",
                            message=f"{len(carton_sources)} 份箱单为纸箱直装，无托盘信息（" + "、".join(carton_sources)
                                    + "）：托数、托盘尺寸、托盘自重留空，体积按纸箱尺寸计算。",
                            effect="本次这些项留空。", action="", sources=carton_locs, group_key="pure_carton"))
    for source, entry in pallet_unused.items():
        said = "；".join(r.rstrip("。；") for r in entry["reasons"])
        items.append(notice(level="general", category="weight_volume", kind="uncertain", field="pallet_size_cm",
                            title="托盘信息未能确定（不影响成品）",
                            message=f"《{source}》：" + (f"{said}。" if said else "")
                                    + "成品版式不印托号、托数和托盘尺寸，体积按纸箱尺寸计算，毛重不含托重。",
                            effect="本次这些项留空。", action="", sources=entry["sources"], group_key="pallet_unused:" + source))
    if no_po:
        items.append(notice(level="general", category="identity", kind="missing", field="po_no",
                            title=NOT_FOUND + "采购PO",
                            message="以下来源未印可识别的采购 PO，对应的 PO 栏（打印区外）留空：" + "、".join(no_po) + "。",
                            effect="本次该项留空。", action="如需追溯采购单，请按所列原件位置或对应工厂箱单核对。",
                            sources=no_po_sources, group_key="missing_po"))
    if unverified:
        pieces = []
        for warning, _ in unverified:
            body = str(warning.get("reason", "")).removesuffix("，暂不能完成跨文件比较。").rstrip("。")
            pieces.append(f"{warning.get('source_name') or '来源文件'}：{body}")
        sources = []
        for _, locs in unverified:
            sources.extend(loc for loc in locs if loc not in sources)
        items.append(notice(level="general", category="weight_volume", kind="uncertain", field="total_cbm",
                            title="PI 与箱单的部分合计暂不能比较",
                            message="以下 PI 原件合计暂不能与箱单明细比较，双方按各自取值保留：" + "；".join(pieces) + "。",
                            effect="本次已保留确定内容。", action="", sources=sources, group_key="cross_role_unverified"))
    for entry in getattr(package, "_notice_process", []):
        locs = locations(package, entry.get("locations"), entry.get("source_name"))
        items.append(notice(level="explanation", category="recognition", kind=entry["kind"],
                            title=entry.get("title") or "来源识别说明", message=entry["reason"],
                            sources=locs or [source_location(entry.get("source_name") or "来源文件未确定")]))
    consolidated = []
    by_sig = {}
    for item in items:
        # 标题、正文、级别等相同即合并，合并键不含字段名；来源位置并集。
        sig = (item["level"], item["category"], item["kind"], item["title"], item["message"],
               item["effect"], item["action"], item.get("group_key"))
        existing = by_sig.get(sig)
        if existing is None:
            by_sig[sig] = item
            consolidated.append(item)
        else:
            for src in item.get("sources", []):
                if src not in existing["sources"]:
                    existing["sources"].append(src)
    for item in consolidated:
        places = empty_places.get((item.get("group_key"), item["message"]))
        if places:
            listed = "；".join(places[:8]) + (f" 等共 {len(places)} 行" if len(places) > 8 else "")
            if item["message"] == OWN_ITEM_ONLY:
                item["message"] = f"以下行客户货号为空，输出留空：{listed}。"
                continue
            item["_places"] = places
            label = item["title"].removeprefix(NOT_FOUND)
            item["message"] = f"以下行未取得{label}，输出中该栏留空：{listed}。请核对原件这些行是否确实没有{label}。"
    # 托盘尺寸、托盘自重都没写时只出一条，不按字段各出一条。
    pallets = [item for item in consolidated if item["field"] in {"pallet_size_cm", "pallet_tare_weight"}
               and item["level"] == "general" and item["title"].startswith(NOT_FOUND)]
    if len({item["field"] for item in pallets}) > 1:
        merged = pallets[0]
        names = [item["title"].removeprefix(NOT_FOUND) for item in pallets]
        merged.update(title="箱单没有写" + "和".join(dict.fromkeys(names)),
                      message="箱单没有写" + "和".join(dict.fromkeys(names)) + "，已留空。" + "".join(
                          f"{name}：{'；'.join(places[:8])}" + (f" 等共 {len(places)} 行" if len(places) > 8 else "") + "。"
                          for name, item in zip(names, pallets) for places in [item.pop("_places", [])] if places),
                      action="需要按整托申报时，请向工厂补要。", group_key="missing:pallet",
                      sources=[src for i, item in enumerate(pallets) for src in item["sources"]
                               if not any(src in other["sources"] for other in pallets[:i])])
        consolidated = [item for item in consolidated if item is merged or not any(item is other for other in pallets)]
    for item in consolidated:
        item.pop("_places", None)
    consolidated.sort(key=lambda item: {"important": 0, "general": 1, "explanation": 2}.get(item.get("level"), 9))
    return report(consolidated, overview="结果已生成；请优先核对重要提醒，再查看一般提示。提醒不改变本次输出数据。")
