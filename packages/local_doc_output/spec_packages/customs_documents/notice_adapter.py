"""Adapt customs issues into prioritized user notices and readable Chinese text."""
import re
from local_doc_output.phase_b.user_notices import notice, report, source_location

# These are producer field identifiers, not words searched in model explanations.
_FIELDS={
    **{k:('important','amount') for k in ('amount','total_amount','unit_price','currency','purchase_currency','金额','数量/金额','分柜金额','原发票总额','华汇采购金额','华汇币种','主体丙采购金额','当次汇率','共享金额','工厂直供金额','币种精度')},
    **{k:('important','quantity') for k in ('quantity','legal_quantity','second_quantity','数量','法定单位','Invoice/PL关联','货物归属','商品匹配','重复源行','product_master')},
    **{k:('important','weight_volume') for k in ('net_weight','gross_weight','volume','重量','托盘自重','包装范围')},
    **{k:('important','identity') for k in ('invoice_number','customs_invoice_number','po_number','contract_number','材料入口','文件识别','报关抬头','补充表作用域','明细修正','container_type','company_master')},
    '金额显示舍入差':('general','amount'),
}
# human_spec §3.5 / §14.2：普通缺项与影响主体、金额、计量的缺项分开。
_FIELDS.update({k:('general','supplement') for k in ('From','origin_port','pl_date','出货日期','运输方式','transport_mode','packaging','包装方式','model','customs_model','报关型号','shipping_mark','唛头','container','柜号','document_date','采购PO','采购引用','来源引用','PI号','supplement_scope')})
_FIELDS.update({k:('important','identity') for k in ('buyer','交易客户','consignee','境外收货人','exporter','exporter_id','factory','factory_id','成交方式','trade_term','trade_term_code')})
_FIELDS.update({k:('important','quantity') for k in ('unit','customs_unit','legal_unit','报关单位','product_name','hs_code','material','use','supply_place','brand','brand_status','品牌状态','package_group','包装组')})
_FIELDS['销售金额']=('important','amount')

FIELD_DISPLAY_NAMES={
    'container_type':'柜型',
    'product_master':'报关品名信息表',
    'supplement_scope':'本次补充信息',
    'exporter':'报关抬头',
    'exporter_id':'报关抬头',
    'company_master':'公司基础信息表',
    'container':'柜号',
    'document_date':'单据日期',
    'pl_date':'PL日期',
    'net_weight':'净重',
    'gross_weight':'毛重',
    'volume':'体积',
    'pallets':'托数',
    'cartons':'箱数',
    'pallet_cartons':'托内箱数',
    'loose_cartons':'散箱数',
    'pallet_tare':'托盘自重',
    'packaging':'包装方式',
    'package_group':'包装组',
    'package_count_basis':'包装件数计算方式',
    'quantity':'数量',
    'legal_quantity':'法定数量',
    'second_quantity':'第二数量',
    'unit':'产品单位',
    'customs_unit':'报关单位',
    'legal_unit':'法定单位',
    'amount':'金额',
    'total_amount':'总金额',
    'unit_price':'单价',
    'currency':'币种',
    'purchase_currency':'采购币种',
    'purchase_amount':'采购金额',
    'customs_amount':'报关金额',
    'customs_currency':'报关币种',
    'model':'型号',
    'customs_model':'报关型号',
    'specification':'规格',
    'description':'英文描述',
    'product_name':'报关品名',
    'hs_code':'海关编码',
    'material':'材质',
    'use':'用途',
    'supply_place':'货源地',
    'brand':'品牌',
    'sub_logo':'子标识',
    'brand_status':'品牌状态',
    'buyer':'买方名称',
    'buyer_address':'买方地址',
    'company_name':'报关公司名称',
    'address':'公司地址',
    'address_en':'公司英文地址',
    'tax_id':'统一社会信用代码',
    'company_customs_code':'企业海关备案代码',
    'consignee':'境外收货人',
    'factory':'生产工厂',
    'factory_id':'工厂代码',
    'trade_term':'成交方式',
    'trade_term_code':'成交方式',
    'transport_mode':'运输方式',
    'shipping_mark':'唛头',
    'invoice_number':'发票号',
    'customs_invoice_number':'报关发票号',
    'po_number':'采购PO',
    'pi_number':'PI号',
    'contract_number':'合同号',
    'origin_port':'起运港',
    'loading_port':'装运港',
    'discharge_port':'目的港',
    'final_destination':'PL目的地',
    'final_destination_country':'PL最终目的国',
    'destination_country':'目的国',
    'trade_country':'贸易国',
    'exit_port':'离境口岸',
    'From':'起运地（From）',
    'SO':'SO/订舱单',
    'payment':'付款方式',
    'insurance':'保险',
    'delivery_date':'装运期',
    '卸货港':'装运港/目的国',
    '装货港':'装运港',
}

_RELATION_TERMS=(
    ('document_links及exporter_assignments','单据关联与抬头分配'),
    ('document_links','单据关联'),
    ('exporter_assignments','报关抬头分配'),
    ('packing_links','PL关联'),
    ('purchase_links','采购关联'),
    ('product_candidates','可能对应的品名'),
    ('supplement_links','补充信息关联'),
    ('applicability_reviews','适用范围复核'),
    ('场景四','BL审核及最终单据'),
    ('字段文字不在所指原单元格中','这一项没能从原件核实，已留空'),
)

_DIAGNOSTIC_CODE_TERMS={
    'PRODUCT_IDENTITY_EVIDENCE_REQUIRED':'报关品名与生产工厂的对应需核对',
    'PRODUCT_RELATION_MISSING':'报关品名信息表未找到可能对应的记录',
    'RELATION_APPLICABILITY_UNRESOLVED':'适用范围或报关抬头归属未确定',
    'SUPPLEMENT_SCOPE_UNRESOLVED':'补充信息适用范围未确定',
    'RELATION_AMOUNT_UNRESOLVED':'跨单据金额未能核实闭合',
    'RELATION_QUANTITY_UNIT_UNRESOLVED':'数量或计量单位未对齐',
    'DESCRIPTION_NOT_CARRIED':'共有商品描述未带入部分明细行',
    'INVOICE_RELATION_MISSING':'发票货物与装箱行未建立对应',
    'PACKING_OWNERSHIP_UNRESOLVED':'装箱行归属关系不唯一',
    'INVOICE_CUSTOMER_SOURCE_CONFLICT':'客户开票资料来源存在冲突',
    'INVALID_STRUCTURE':'智能服务返回的内容不完整或格式不对',
    'INVALID_JSON':'返回格式不是有效JSON',
    'RECOGNITION_FAILED':'文件识别异常',
    'SOURCE_BINDING_INVALID':'原件位置引用未核实',
    'PACKAGING_SCOPE_UNRESOLVED':'包装计量范围未明确',
    'PACKAGING_GROUP_UNRESOLVED':'包装分组范围未明确',
    'SOURCE_METRIC_MISMATCH':'表头合计与明细行合计不一致',
    'MARK_LABELS_NOT_COPIED':'唛头栏目标签未完整抄录',
    'MASTER_BRAND_TYPE_NOT_BOUND':'品牌类型字段未绑定原件',
    'CUSTOMS_COUNT_EXCEPTION_REVIEW':'请核对按纸箱以外的单位计算的报关件数',
    'CUSTOMS_COUNT_UNRESOLVED':'报关件数的计算方式不明确',
    'SOURCE_FIELD_DEPENDENCY_UNRESOLVED':'关联依赖字段未闭合',
    'SOURCE_ROW_ROLE_UNRESOLVED':'原件行类别未确认',
    'DOCUMENT_CAPABILITY_UNRESOLVED':'资料角色未明确',
    'ESSENTIAL_BUYER_MISSING':'买方信息缺失',
    'BUYER_ADDRESS_SOURCE_REVIEW':'买方地址来源待复核',
    'CLASSIFICATION_SEMANTIC_REVIEW':'行分类语义待复核',
    'FACTORY_IDENTITY_UNRESOLVED':'无法确认生产工厂',
    'PALLET_BASIS_MISSING':'托数依据缺失',
    'PACKAGING_CLASSIFICATION_CONFLICT':'包装分组与托/散箱分类冲突',
    'SOURCE_AMOUNT_SCOPE_REVIEW':'原件金额作用范围待复核',
    'ACTUAL_PACKING_MISSING':'缺少实际装箱资料',
}
_DIAGNOSTIC_SUFFIXES=('_REQUIRED','_UNRESOLVED','_MISSING','_MISMATCH','_CONFLICT','_REVIEW','_FAILED','_INVALID','_CARRIED','_COPIED','_BOUND')
_DIAGNOSTIC_CODE=re.compile(r'(?<![A-Za-z0-9_])([A-Z]{2,}(?:_[A-Z0-9]{2,})+)(?![A-Za-z0-9_])')


def display_field_name(field):
    text=str(field or '')
    if text in FIELD_DISPLAY_NAMES:
        return FIELD_DISPLAY_NAMES[text]
    return re.sub(r'\b([a-z]+_[a-z_]+)\b',lambda m:FIELD_DISPLAY_NAMES.get(m.group(1),m.group(1)),text)


def default_notice_level(field, default='general'):
    return _FIELDS.get(field,(default,'supplement'))[0]


_ADDRESS=re.compile(r'[A-Z]{1,3}[1-9][0-9]*(?::[A-Z]{1,3}[1-9][0-9]*)?')
_TAG_SHEET_REF=re.compile(r'(?<![A-Za-z0-9_.])(F\d+(?:\.\d+)?)\s*/\s*([^\s/!]+)!\s*(\d+|[A-Z]{1,3}\d+(?::[A-Z]{1,3}\d+)?)(?![A-Za-z0-9_:])')
_TAG_MASH_REF=re.compile(r'(?<![A-Za-z0-9_.])(F\d+(?:\.\d+)?)([^\s/!]*![A-Z]{1,3}\d+(?::[A-Z]{1,3}\d+)?)(?![A-Za-z0-9_:])')
_TAG_BARE=re.compile(r'(?<![A-Za-z0-9_.])(F\d+(?:\.\d+)?)(?![A-Za-z0-9_.])')
_ROW_RANGE=re.compile(r'(?<![A-Za-z0-9_:])(?:exchange:[0-9a-f]+:)?(x\d+)\s*[-–~～至]\s*(?:exchange:[0-9a-f]+:)?(x\d+)(?![A-Za-z0-9_])')
_ROW_SINGLE=re.compile(r'(?<![A-Za-z0-9_:])(?:exchange:[0-9a-f]+:)?(x\d+)(?![A-Za-z0-9_])')
_FIELD_SUFFIX=re.compile(r'(?<![A-Za-z0-9_])([A-Za-z][A-Za-z_]{1,30})字段')
_SNAKE_KEY=re.compile(r'(?<![A-Za-z0-9_])([a-z]+_[a-z_]+)(?![A-Za-z0-9_])')
_TICKET_ID=re.compile(r'(?<![A-Za-z0-9_-])(CD-[0-9a-f]{8,})(?![A-Za-z0-9_-])')


def _format_row_spans(numbers):
    ordered=sorted({int(n) for n in numbers})
    if not ordered:return ''
    spans=[];start=prev=ordered[0]
    for n in ordered[1:]:
        if n==prev+1:prev=n
        else:spans.append(f'{start}–{prev}' if start!=prev else str(start));start=prev=n
    spans.append(f'{start}–{prev}' if start!=prev else str(start))
    return '、'.join(spans)


def _first_val(fields,*keys):
    if not isinstance(fields,dict):return None
    for k in keys:
        item=fields.get(k)
        if isinstance(item,dict) and item.get('value') not in (None,''):return str(item['value']).strip()
        if isinstance(item,str) and item.strip():return item.strip()
    return None


def build_ref_map(model, documents=None, tag_files=None):
    tags={}
    for k,v in (tag_files or {}).items():
        if v:tags[str(k)]=str(v)
    doc_files={};doc_sheets={}
    row_full={};short_candidates={}
    for doc in documents or []:
        if not isinstance(doc,dict):continue
        src=str(doc.get('source') or '')
        if doc.get('id') and src:doc_files[str(doc['id'])]=src
        sheets=doc_sheets.setdefault(src,set())
        if isinstance(doc.get('sheet'),str) and doc['sheet']:sheets.add(doc['sheet'])
        for row in doc.get('rows',[]):
            if not isinstance(row,dict):continue
            anchor=row.get('anchor') if isinstance(row.get('anchor'),dict) else {}
            sh=str(anchor.get('sheet') or '')
            rn=anchor.get('row')
            if sh:sheets.add(sh)
            loc=(src,sh,rn)
            rid=str(row.get('id') or '')
            if rid:
                row_full[rid]=loc
                tail=rid.rsplit(':',1)[-1]
                if re.fullmatch(r'x\d+',tail):
                    short_candidates.setdefault(tail,set()).add(loc)
    for row in (model or {}).get('source_rows',[]) or []:
        if not isinstance(row,dict):continue
        rid=str(row.get('id') or '')
        anchor=row.get('anchor') if isinstance(row.get('anchor'),dict) else {}
        src=str(row.get('location') or '').split(' / ')[0]
        if rid and src and rid not in row_full:
            loc=(src,str(anchor.get('sheet') or ''),anchor.get('row'))
            row_full[rid]=loc
            tail=rid.rsplit(':',1)[-1]
            if re.fullmatch(r'x\d+',tail):short_candidates.setdefault(tail,set()).add(loc)
    row_short={k:next(iter(v)) for k,v in short_candidates.items() if len(v)==1}
    ticket_labels={};ticket_sources={}
    for idx,t in enumerate((model or {}).get('tickets',[]) or [],1):
        if not isinstance(t,dict) or not t.get('id'):continue
        tid=str(t['id'])
        kind='1039 PL' if t.get('kind')=='1039' else f'第{idx}套报关单'
        exp=_first_val(t.get('fields'),'exporter')
        cur=_first_val(t.get('fields'),'currency')
        ticket_labels[tid]='｜'.join(p for p in (kind,exp,cur) if p)
        srcs=list(dict.fromkeys(loc for line in t.get('lines',[]) for loc in line.get('sources',[])))
        ticket_sources[tid]=srcs
    return {'tags':tags,'doc_files':doc_files,'doc_sheets':doc_sheets,
            'row_full':row_full,'row_short':row_short,
            'ticket_labels':ticket_labels,'ticket_sources':ticket_sources}


def _resolve_tag(ref_map, tag):
    tags=ref_map.get('tags',{})
    if tag in tags:return tags[tag]
    base=tag.split('.',1)[0]
    return tags.get(base)


def _format_row_loc(loc, *, with_file=True):
    src,sh,rn=loc
    if sh and isinstance(rn,int):cell_desc=f'{sh}第{rn}行'
    elif sh and rn is not None:cell_desc=f'{sh}第{rn}行'
    elif sh:cell_desc=sh
    else:cell_desc=str(rn or '')
    if with_file and src:return f'{src} / {cell_desc}' if cell_desc else src
    return cell_desc or src


def sanitize_text(text, ref_map=None):
    out=str(text or '')
    if not out:return ''
    ref_map=ref_map or {}
    for old,new in _RELATION_TERMS:
        out=out.replace(old,new)
    seen_tags=set()
    def sub_tag_slash(m):
        fname=_resolve_tag(ref_map,m.group(1))
        if not fname:return m.group(0)
        prefix='' if fname in seen_tags or fname in out[:m.start()] else f'{fname} / '
        seen_tags.add(fname)
        tail=m.group(3)
        if tail.isdigit():return f'{prefix}{m.group(2)}第{tail}行'
        return f'{prefix}{m.group(2)}!{tail}'
    out=_TAG_SHEET_REF.sub(sub_tag_slash,out)
    def sub_tag_mash(m):
        fname=_resolve_tag(ref_map,m.group(1))
        if not fname:return m.group(0)
        prefix='' if fname in seen_tags or fname in out[:m.start()] else f'{fname} / '
        seen_tags.add(fname)
        rest=m.group(2)
        sheet_part,_,cell_part=rest.partition('!')
        for sh in sorted(ref_map.get('doc_sheets',{}).get(fname,()),key=len,reverse=True):
            if sh and sheet_part.endswith(sh):
                return f'{prefix}{sh}!{cell_part}'
        return f'{prefix}{rest}'
    out=_TAG_MASH_REF.sub(sub_tag_mash,out)
    def sub_tag_bare(m):
        fname=_resolve_tag(ref_map,m.group(1))
        return fname if fname else m.group(0)
    out=_TAG_BARE.sub(sub_tag_bare,out)
    row_full=ref_map.get('row_full',{})
    row_short=ref_map.get('row_short',{})
    def lookup_x(xid):
        return row_full.get(xid) or row_short.get(xid)
    def sub_row_range(m):
        a,b=m.group(1),m.group(2)
        la,lb=lookup_x(a),lookup_x(b)
        if la is None or lb is None:return m.group(0)
        n1,n2=int(a[1:]),int(b[1:])
        lo,hi=min(n1,n2),max(n1,n2)
        grouped={}
        for n in range(lo,hi+1):
            loc=lookup_x(f'x{n}')
            if loc and isinstance(loc[2],int):grouped.setdefault((loc[0],loc[1]),[]).append(loc[2])
            elif loc:grouped.setdefault((loc[0],loc[1]),[])
        if not grouped:return m.group(0)
        parts=[]
        for (src,sh),nums in grouped.items():
            prefix=f'{src} / ' if src and src not in out else ''
            if nums:parts.append(f'{prefix}{sh}第{_format_row_spans(nums)}行')
            else:parts.append(f'{prefix}{sh}')
        return '、'.join(parts)
    out=_ROW_RANGE.sub(sub_row_range,out)
    def sub_row_single(m):
        loc=lookup_x(m.group(1))
        if loc is None:return m.group(0)
        return _format_row_loc(loc,with_file=bool(loc[0] and loc[0] not in out))
    out=_ROW_SINGLE.sub(sub_row_single,out)
    out=re.sub(r'(\s*/\s*)([^\s/!]+)!\s*(\d+)(?![A-Za-z0-9_])',r'\1\2第\3行',out)
    tlabels=ref_map.get('ticket_labels',{})
    out=_TICKET_ID.sub(lambda m:tlabels.get(m.group(1),m.group(1)),out)
    out=_FIELD_SUFFIX.sub(lambda m:FIELD_DISPLAY_NAMES.get(m.group(1),m.group(1))+'字段',out)
    out=_SNAKE_KEY.sub(lambda m:FIELD_DISPLAY_NAMES.get(m.group(1),m.group(1)),out)
    def sub_diag_code(m):
        code=m.group(1)
        if code in _DIAGNOSTIC_CODE_TERMS:
            return _DIAGNOSTIC_CODE_TERMS[code]
        if code.endswith(_DIAGNOSTIC_SUFFIXES):
            return '请核对原件和本次结果'
        return code
    out=_DIAGNOSTIC_CODE.sub(sub_diag_code,out)
    return out


def locations(where, candidate=None):
    result=[]
    # source field is generated by this package as file / sheet!row or file / sheet / A1.
    for part in str(where or '').split(' → '):
        bits=part.split(' / ')
        if not bits or not bits[0]: continue
        name=bits[0]
        if len(bits)==2 and '!' in bits[1]:
            sheet,row=bits[1].rsplit('!',1)
            if row.isdigit() and int(row)>0: result.append(source_location(name,sheet=sheet,row=int(row)))
            elif _ADDRESS.fullmatch(row): result.append(source_location(name,sheet=sheet,cell_range=row))
            else: result.append(source_location(name))
        elif len(bits)>=3 and all(_ADDRESS.fullmatch(x.strip()) for x in bits[2].split(',')):
            result.extend(source_location(name,sheet=bits[1],cell_range=x.strip()) for x in bits[2].split(','))
        else:
            result.append(source_location(name))
    # Recognition failures retain the exact selected reference in candidate.ref.
    if isinstance(candidate,dict) and isinstance(candidate.get('ref'),dict):
        ref=candidate['ref']; name=str(where or '来源文件未确定').split(' / ')[0]
        cells=ref.get('cells') or [ref.get('cell')]
        exact=[]
        for cell in cells if isinstance(cells,list) else []:
            if isinstance(cell,str) and _ADDRESS.fullmatch(cell):
                sheet=ref.get('sheet')
                exact.append(source_location(name,sheet=sheet if isinstance(sheet,str) and sheet else None,cell_range=cell))
        if exact: return exact
        if type(ref.get('page')) is int and ref['page']>0:
            region=ref.get('region')
            return [source_location(name,page=ref['page'],region=region if isinstance(region,str) and region else None)]
    return result


def build_notices(model,failures,overview,source_names=(),documents=None,tag_files=None,relations=None):
    from .notice_text import render_issues
    known=set(source_names)
    known.update(str(row.get('location','')).split(' / ')[0] for row in (model or {}).get('source_rows',[]))
    items=render_issues(model,failures,documents=documents,tag_files=tag_files,relations=relations,known=known)
    return report([notice(level=item['level'],category=item['category'],kind=item['kind'],field=item['field'],title=item['title'],
        message=item['message'],action=item['action'],sources=item['sources']) for item in items],overview=overview)
