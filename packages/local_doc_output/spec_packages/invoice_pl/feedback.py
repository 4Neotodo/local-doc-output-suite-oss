"""Short business-language feedback; detailed paths remain in diagnostics."""
from copy import deepcopy

LABELS = {
    "invoice_date":"单据日期", "footer_text":"付款及银行表尾", "image_ref":"产品图片", "customer_code":"客户代码", "shipped_per":"船名或运输方式", "container_no":"柜号",
    "invoice_no":"发票号", "pi_no":"PI号", "seller_name":"卖方名称", "seller_address":"卖方地址",
    "customer_name":"客户名称", "customer_address":"客户地址", "customer_contract_no":"客户合同号",
    "delivery_term":"交货条款", "main_mark":"主唛头", "side_mark":"侧唛头", "currency":"币种",
    "shipped_from":"起运地", "shipped_to":"目的地", "shipped_from_country":"起运国别",
    "shipped_to_country":"目的国别", "quantity":"数量", "unit_price":"单价", "amount":"金额",
    "item_no":"货号", "description":"描述", "description_group":"品类", "po_no":"PO号",
    "row_po_no":"PO号", "header_po_no":"PO号", "cartons":"箱数", "pcs_per_carton":"每箱数量",
    "net_weight":"净重", "gross_weight":"毛重", "crate_pallets":"托盘数",
    "pallet_size_cm":"托盘尺寸", "carton_size_cm":"纸箱尺寸", "pallet_group_id":"组托关系",
    "pallet_tare_weight":"托盘自重", "pallet_tare_included":"托盘重量口径",
    "matched_invoice_line_id":"PI明细对应", "source_ref":"原件位置", "source_pl_ref":"箱单原件位置",
    "source_pi_ref":"PI原件位置", "line_id":"明细对应", "packing_list":"箱单明细",
    "total_quantity":"总数量", "total_cartons":"总箱数", "total_pallets":"总托盘数",
    "total_net_weight":"总净重", "total_gross_weight":"总毛重", "total_cbm":"总体积",
    "total_amount":"总金额", "grand_total":"总金额", "merchandise_total":"商品小计",
    "additional_charges":"附加费用或扣减", "pricing_quantity":"计价数量",
    "bag_fee_per_piece":"每件包装费", "label_fee_per_carton":"每箱标签费",
    "billing_cartons":"计费箱数", "review_note":"复核说明",
}
def feedback(package):
    from .notice_adapter import build
    structured=build(package)
    groups={}
    for item in package._run_warnings:
        path=str(item.get("path",""))
        parts=path.strip("/").split("/")
        location=item.get("location") or ""
        if not location and len(parts)>=4 and parts[1] in ("lines","additional_charges","pallet_groups"):
            try:
                location=("明细" if parts[1]=="lines" else "费用" if parts[1]=="additional_charges" else "组托")+str(int(parts[2])+1)
            except ValueError:
                pass
        label=LABELS.get(parts[-1],"相关内容")
        source=item.get("source_name") or ("出货 PI" if parts[0]=="invoice" else "箱单")
        key=(source,item.get("reason","该项需核对"),item.get("effect",""),item.get("suggestion",""))
        groups.setdefault(key,[])
        title=(location+" "+label).strip()
        if title not in groups[key]:
            groups[key].append(title)
    messages=[f"{source}：{'、'.join(labels)}。{str(reason).rstrip('。')}。{effect}" + (f"建议：{suggestion}" if suggestion else "")
              for (source,reason,effect,suggestion),labels in groups.items()]
    return {"user_detail":"\n".join(messages),"machine_diagnostics":{
        "responsibility":"package","user_notices":structured,"warnings":deepcopy(package._run_warnings),
        "summary_comparisons":deepcopy(package._summary_comparisons),
        "local_reviews":deepcopy(getattr(package,"_review_evidence",[])),
    }}

