"""Exchange observations for the independently maintained customer master."""
from collections import defaultdict
from decimal import Decimal
from .customer_workbooks import Sheet
from .semantic_data import number, decimal_text, identity, product

HEADERS = ("客户代码","客户名称","工厂代码","客户产品型号","产品描述","包装口径","每箱数量",
           "箱长(cm)","箱宽(cm)","箱高(cm)","单箱净重(kg)","单箱毛重(kg)","单品托装数量",
           "托长(cm)","托宽(cm)","托高(cm)","单托净重(kg)","单托毛重(kg)","来源文件","来源SHA256",
           "来源工作表","来源行","来源单据号","单箱材积(m³)","单托材积(m³)","包装方式","完整来源")


def build(data, source_hashes):
    pl=data["packing_list"];inv=data["invoice"]
    lines=pl.get("source_lines",pl["lines"]);groups={g["pallet_group_id"]:g for g in pl.get("source_pallet_groups",pl["pallet_groups"])}
    members=defaultdict(list)
    for line in lines:members[line["pallet_group_id"]].append(line)
    observations=[];seen={}
    def add(line, kind, count, dimensions, quantity, net, gross, cbm=None):
        if not count or count<=0:return
        ref=identity(line.get("source_pl_ref"));dims=dimensions or {}
        packing_text = line.get("_packing_product_context") if "_packing_product_context" in line else "\n".join(dict.fromkeys(str(line[k]) for k in ("description_group","description","specification","packaging_method") if line.get(k)))
        description = "\n".join(x for x in (
            "箱单原文：\n" + packing_text if packing_text else None,
            "出货PI原文：\n" + line["_pi_product_context"] if line.get("_pi_product_context") else None) if x) or None
        values=[None]*len(HEADERS)
        values[:6]=[inv.get("customer_code"),inv.get("customer_name"),line.get("factory_code"),line.get("item_no") or line.get("source_item_no"),description,kind]
        offset=6 if kind=="carton" else 12
        values[offset:offset+6]=[decimal_text(quantity/count) if quantity is not None else None,
            dims.get("length"),dims.get("width"),dims.get("height"),
            decimal_text(net/count) if net is not None else None,decimal_text(gross/count) if gross is not None else None]
        values[18:23]=[ref.source_name if ref else None,source_hashes.get(ref.source_name) if ref else None,
                       ref.worksheet_name if ref else None,ref.physical_row if ref else None,line.get("po_no")]
        values[23 if kind=="carton" else 24]=decimal_text(cbm/count) if cbm is not None else None
        values[25]=line.get("_identified_packaging_methods",line.get("packaging_method"))
        values[26]="\n".join(dict.fromkeys(x for x in (line.get("source_pl_ref"),line.get("source_pi_ref")) if x)) or None
        # Numeric spelling (1 versus 1.00) is not a new packaging observation.
        key=tuple(values[i] if i not in set(range(6,18))|{23,24} else number(values[i])
                  for i in (0,2,3,4,5,*range(6,18),23,24,25))
        if not values[0] or not (values[3] and values[4]):key += (values[26],)
        if key in seen:
            old=observations[seen[key]]
            old[26]="\n".join(dict.fromkeys(x for x in (old[26],values[26]) if x))
        else:seen[key]=len(observations);observations.append(values)
    for line in lines:
        cartons=number(line.get("cartons"));q=number(line.get("quantity"));net=number(line.get("net_weight"));gross=number(line.get("gross_weight"))
        dimensions=line.get("carton_size_cm")
        volume=product(*(number(dimensions[k]) for k in ("length","width","height")),cartons,Decimal("0.000001")) if dimensions else None
        add(line,"carton",cartons,dimensions,q,net,gross,volume)
        group=groups[line["pallet_group_id"]]
        if len(members[line["pallet_group_id"]])==1:
            count=number(group.get("crate_pallets"))
            tare=number(group.get("pallet_tare_weight"))
            if tare is not None and group.get("pallet_tare_included") is False and gross is not None:gross+=tare
            elif tare and group.get("pallet_tare_included") is None:gross=None
            add(line,"single_product_pallet",count,group.get("pallet_size_cm"),q,net,gross,number(group.get("cbm_unrounded")))
    s=Sheet("产品包装明细",[15,24,15,24,55,25]+[16]*12+[35,66,24,12,24,18,18,30,70])
    for c,title in enumerate(HEADERS,1):s.put(1,c,title,bold=True)
    for r,record in enumerate(observations,2):
        for c,value in enumerate(record,1):s.put(r,c,value,numeric=(7<=c<=18 or c in (22,24,25)),fmt="0.########")
    s.ws.freeze_panes="A2";s.ws.auto_filter.ref=f"A1:AA{len(observations)+1}";s.finish(len(observations)+1)
    return s
