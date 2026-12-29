"""Invoice-specific attention rules; no extraction or output-value changes."""
from local_doc_output.phase_b.user_notices import notice, report, source_location
from local_doc_output.source_materials import validate_cell_coordinate, workbook_declared_extent
from .semantic_data import identity, rows
from .feedback import LABELS

AMOUNT={"amount","unit_price","grand_total","total_amount","currency"}
QUANTITY={"quantity","total_quantity","cartons","total_cartons","crate_pallets","total_pallets","matched_invoice_line_id","packing_list"}
MEASURE={"net_weight","gross_weight","total_net_weight","total_gross_weight","total_cbm","pallet_size_cm","carton_size_cm","pallet_tare_weight","pallet_tare_included"}
IDENTITY={"invoice_no","pi_no","po_no","row_po_no","header_po_no","customer_contract_no","seller_name","customer_name","item_no"}


def category(field):
    return "amount" if field in AMOUNT else "quantity" if field in QUANTITY else "weight_volume" if field in MEASURE else "identity" if field in IDENTITY else "recognition" if field in {"source_ref","source_pl_ref","source_pi_ref","line_id"} else "supplement"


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


def build(package):
    items=[]
    for warning in package._run_warnings:
        field=warning.get("path","").rsplit("/",1)[-1]
        label=LABELS.get(field,"相关内容")
        cat=category(field)
        supplied_category=warning.get("category")
        if field not in LABELS and isinstance(supplied_category,str) and supplied_category in {"identity","quantity","amount","weight_volume","supplement","recognition"}:
            cat=supplied_category
        status=warning.get("status","uncertain")
        status=status if isinstance(status,str) else "uncertain"
        missing=warning.get("value_missing",False)
        code=warning.get("code")
        supplied_level=warning.get("level")
        level=supplied_level if isinstance(supplied_level,str) and supplied_level in {"important","general","explanation"} else "general"
        kind=warning.get("kind")
        kind=kind if isinstance(kind,str) and kind else ("missing" if missing and status=="missing" else "conflict" if status=="difference" else "uncertain")
        # Minimum attention is declarative and independent of P0. Optional fields
        # may remain blank; numeric defects and absent invoice identity stay visible.
        if ((field=="invoice_no" and (missing or status in {"invalid","uncertain","difference"})) or code in {"SOURCE_TOTAL_DIFFERS","SOURCE_SAY_AMOUNT_DIFFERS","SOURCE_LINE_AMOUNT_DIFFERS","SOURCE_SUMMARY_UNVERIFIED"}
                or (field in AMOUNT|QUANTITY|MEASURE and status in {"difference","invalid"})
                or (field in AMOUNT|QUANTITY|MEASURE and field not in {"pallet_tare_weight","pallet_tare_included"} and (missing or status=="uncertain"))
                or (field in IDENTITY and (kind=="conflict" or status=="difference"))
                or (field not in LABELS and cat in {"quantity","amount","weight_volume"} and status in {"difference","invalid","uncertain"})
                or (field not in LABELS and cat=="identity" and kind=="conflict")
                or (field=="pallet_tare_included" and warning.get("dependent_missing"))):
            level="important"
        elif (missing or status in {"difference","invalid","uncertain"}) and level=="explanation":
            level="general"
        if code=="SOURCE_SAY_TEXT_DIFFERS" and status=="info":
            level="explanation"
        if code=="SOURCE_SAY_TEXT_DIFFERS" and status=="difference":
            level="important"
        title=warning.get("title") or (label+"缺失" if missing else label+"需核对")
        # A multi-field model title cannot hide this field's required attention.
        if field=="invoice_no" and missing:
            title="缺少发票号"
        if code=="SOURCE_TOTAL_DIFFERS":
            title=label+"不一致：原件 "+str(warning.get("source_value","待核对"))+"，明细计算 "+str(warning.get("calculated_value","待核对"))
        locs=locations(package,warning.get("locations"),warning.get("source_name"))
        if not locs:
            locs=[fallback_location(package,warning)]
        else:
            ref=identity(warning.get("source_row_ref"))
            if ref and ref.source_name==warning.get("source_name"):
                covered=False
                for loc in locs:
                    if loc.get("file")!=ref.source_name or loc.get("sheet")!=ref.worksheet_name:
                        continue
                    address=loc.get("cell_range")
                    if address:
                        parts=address.split(":")
                        covered=covered or validate_cell_coordinate(parts[0])[0]<=ref.physical_row<=validate_cell_coordinate(parts[-1])[0]
                    covered=covered or loc.get("row")==ref.physical_row
                if not covered:
                    contextual=fallback_location(package,{**warning,"value_missing":True})
                    if contextual.get("cell_range") and contextual not in locs:
                        locs.append(contextual)
        group_key=None
        if missing and level=="general" and kind=="missing":
            group_key="missing:"+field+":"+str(warning.get("dependent_missing",False))
            title=label+"未取得可用值"
        items.append(notice(level=level,category=cat,kind=kind,field=field,title=title,
                            message=warning.get("reason","该项需核对"),effect=warning.get("effect",""),
                            action=warning.get("suggestion",""),sources=locs,group_key=group_key))
    for entry in getattr(package,"_notice_process",[]):
        locs=locations(package,entry.get("locations"),entry.get("source_name"))
        items.append(notice(level="explanation",category="recognition",kind=entry["kind"],
                            title=entry.get("title") or "来源识别说明",message=entry["reason"],
                            sources=locs or [source_location(entry.get("source_name") or "来源文件未确定")]))
    return report(items,overview="结果已生成；请优先核对重要提醒，再查看一般提示。提醒不改变本次输出数据。")
