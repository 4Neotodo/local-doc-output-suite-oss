"""报关四单唯一业务模型：可追溯关系、Decimal、未知留空及保全源明细。"""
from __future__ import annotations
import copy
import datetime as dt
import hashlib
import json
import re
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP, ROUND_FLOOR, localcontext
from .recognition import SHIPPING_ENTRY, norm, number, text, document_has_role, issue_review_fact, product_identity_evidence, pallet_carton_conflicts, measurement_count, customs_count_decision, no_cartons_selected, invoice_source_ids, uses_1039, assignment_uses_1039, supplement_scope
from .notice_adapter import default_notice_level

MONEY=Decimal('0.01')
HEADERS=['序号','出货日期','invoice','采购订单号','工厂简称','报关抬头公司','报关公司类型','报关单应用虚拟ID','invoice行号','PO行号','报关单明细行号']
SHEETS=['报关合同','报关装箱单','报关发票','报关单']
PRODUCT_FIELDS=('product_name','hs_code','material','use','origin','supply_place','legal_unit','second_unit','conversion_factor','preferential_status','brand_type')
TICKET_FIELDS=('shipment_id','buyer','buyer_address','consignee','consignee_address','exporter','exporter_id','company_type','seller','production_company','currency','trade_term','trade_term_code','transport_mode','trade_country','destination_country','final_country','loading_port','discharge_port','final_destination','origin_port','exit_port','transit_country','shipping_mark','seal_number','contract_number','customs_invoice_number','actual_shipping_date','document_date','contract_date','delivery_date','declaration_reference_date','actual_declaration_date','signing_place','packaging','package_count_basis','payment','insurance','freight','premium','other_fee','business_filing_number','mode','output_mode','pricing_basis','purchase_basis','purchase_currency','tax_fee_basis','transaction_relation','simulated','currency_decimals','loading_port_cn','loading_port_display','destination_country_cn','pl_date','pi_number','amount_basis','amount_confirmed','purchase_tax_included','purchase_amount_scope','customs_amount','customs_currency','customs_amount_confirmed','regulatory_mode','levy_nature','vessel_voyage','bill_number','license_number','customs_office','attached_documents')

def stable(value):
    return json.dumps(value,ensure_ascii=False,sort_keys=True,separators=(',',':'),default=str)

def digest(value): return hashlib.sha256(stable(value).encode()).hexdigest()
def value(fields,key): return fields.get(key,{}).get('value')


def fact(v,source='程序计算',kind='derived'): return {'value':text(v),'location':source,'provenance':kind}

NO_BRAND={'无牌','unbranded','no brand'}
NO_BRAND_LITERALS=NO_BRAND|{'无唛头','无品牌','无','none'}
VIA_BL='请先经“BL审核及最终Invoice/PL输出”生成带报关交换表的最终PL，再做报关'

def is_exchange(document): return str(document.get('id','')).startswith('exchange:')

def given_brand(fields,origin):
    """Spec 7.2 (2026-11-09 Q2): customs reads the brand, it does not judge it.

    origin 'exchange': the upstream exchange sheet, taken as written.
    origin 'regular': a PL without exchange sheets — only facts bound to the PL's own upstream
    brand columns (品牌、品牌状态、品牌名称) count.
    origin 'direct': factory-direct material is its own source — any brand bound to its cells.
    "无牌" always needs the cited cell itself to say so; a confirmed supplement always counts.
    Everything else (marks, row text, a "read completely" claim) is dropped.
    Returns whether the row's brand state is known."""
    def given(item,literal=False):
        if not item or not item.get('value'):return False
        if origin=='exchange' or item.get('provenance')=='confirmed_supplement':return True
        if origin=='regular' and not item.get('upstream_column'):return False
        if not literal:return item.get('provenance') in {'source','visual_source','recalculated_formula'}
        cells=[e.get('value') for e in item.get('evidence',[])] or [item.get('value')]
        return all(norm(c) in NO_BRAND_LITERALS for c in cells)
    for key in ('brand','customs_brand','sub_logo'):
        if key in fields and not given(fields[key]):fields.pop(key)
    status=fields.get('brand_status')
    if status is not None and not (norm(status.get('value')) in NO_BRAND and given(status,literal=True)):fields.pop('brand_status')
    fields.pop('brand_read_complete',None)
    if not (origin=='exchange' or fields.get('sub_logo_status',{}).get('provenance')=='confirmed_supplement'):fields.pop('sub_logo_status',None)
    known=bool(value(fields,'brand') or value(fields,'customs_brand') or fields.get('brand_status'))
    if known and not value(fields,'sub_logo') and not value(fields,'sub_logo_status'):
        fields['sub_logo_status']=fact('无子logo','来源已给出本行品牌，未另列子logo','derived')
    return known

TRANSPORT_MODES=(('海运 BY SEA',('海运','海路','船运'),('sea','ocean','vessel')),
                 ('铁路 BY RAIL',('铁路','铁运'),('rail','railway','train')),
                 ('空运 BY AIR',('空运','航空'),('air',)),
                 ('公路 BY ROAD',('公路','陆运','汽运'),('road','truck')))

def standard_transport(raw):
    """Fixed bilingual Means of Transport wording; only when exactly one mode is named."""
    if raw is None: return None
    t=str(raw).casefold()
    found={label for label,cn,en in TRANSPORT_MODES
           if any(k in t for k in cn) or any(re.search(r'(?<![a-z])'+k+r'(?![a-z])',t) for k in en)}
    return found.pop() if len(found)==1 else None

DECLARATION_ELEMENTS=(('material','材质'),('use','用途'),('origin','原产国'),('brand_type','品牌类型'),('supply_place','货源地'))
DEFAULT_PREFERENTIAL_STATUS='不能确定在最终目的国（地区）享受优惠关税'
UNCERTAIN_PREFERENTIAL_LITERALS={
    '','不确定','不能确定','不确定享惠','待确定','未知',
    '不确定在最终目的国享受优惠关税','不能确定在最终目的国享受优惠关税',
    '不确定在最终目的国(地区)享受优惠关税','不确定在最终目的国（地区）享受优惠关税',
    '不能确定在最终目的国(地区)享受优惠关税','不能确定在最终目的国（地区）享受优惠关税',
}

def standard_preferential_status(raw):
    """报关单商品明细享惠申报要素规范文案：上游缺省或写明不确定简写时统一输出固定规范文案；上游明确给出其他有据享惠状态时按原事实展示。"""
    if raw is None: return DEFAULT_PREFERENTIAL_STATUS
    cleaned=str(raw).strip()
    if not cleaned or norm(cleaned) in {norm(x) for x in UNCERTAIN_PREFERENTIAL_LITERALS}:
        return DEFAULT_PREFERENTIAL_STATUS
    return cleaned

def line_ranges(numbers):
    """1,2,3,5 -> 1–3、5"""
    numbers=sorted(set(numbers));parts=[];start=prev=None
    for n in numbers+[None]:
        if start is None: start=prev=n;continue
        if n is not None and n==prev+1: prev=n;continue
        parts.append(str(start) if start==prev else f'{start}–{prev}');start=prev=n
    return '、'.join(parts)

TICKET_NOTICE_FIELDS={'From','出货日期','成交方式','交易客户','境外收货人','运输方式','loading_port','装货港','卸货港','SO','主体丁SO'}
CJK=re.compile(r'[　-〿㐀-鿿＀-￯]')

def contract_loading_port(f):
    """Contract port of loading: the SO port in English. The model's English port
    name first, else the SO original when it is already English; a Chinese-only
    name is never shown and nothing is translated here."""
    for key in ('loading_port_display','loading_port'):
        v=value(f,key)
        if v and re.search(r'[A-Za-z]',str(v)) and not CJK.search(str(v)): return str(v).strip()
    return None
def dec(fields,key): return number(value(fields,key))


def _english(v):
    return bool(v) and re.search(r'[A-Za-z]',str(v)) is not None and not CJK.search(str(v))


def _from_pl(item,label):
    return {**copy.deepcopy(item),'location':str(item.get('location') or 'PL')+f'（缺SO时取PL{label}）'}


def pl_header_documents(row,by_doc):
    return [doc for did in row['source_document_ids'] if (doc:=by_doc.get(did))
            and (document_has_role(doc,'packing') or doc['role']=='direct_supply')]


def pl_origin_ports(pl_documents,relations):
    headers={doc['id']:doc['fields'].get('origin_port',{}) for doc in pl_documents}
    candidates=[]
    for item in relations.get('pl_destination_countries',[]):
        if not isinstance(item,dict) or not _english(item.get('origin_port_display')):continue
        header=headers.get(item.get('document'),{})
        original=header.get('value')
        if not original or norm(item.get('origin_text'))!=norm(original):continue
        display=text(item['origin_port_display'])
        verbatim=norm(display) in norm(original)
        if _english(original) and not verbatim:continue
        candidates.append({'value':display,'location':header['location'],
                           'provenance':'source' if verbatim else 'model_inference',
                           'pl_text':text(original),'source_evidence':copy.deepcopy(header)})
    return candidates


def pl_destination_countries(row,by_doc,documents,relations=None):
    """Spec v1.2 §5.4: the destination country bound on this row's own actual PL
    (packing, Invoice/PL or factory PL document), kept apart from the SO-authority
    fields before they are selected or cleared. A pure Invoice, a notice or a value
    without source evidence never enters; one candidate per document."""
    candidates=[]
    inferred_by_doc={entry.get('document'):entry for entry in (relations or {}).get('pl_destination_countries',[])
                     if isinstance(entry,dict) and entry.get('document') and entry.get('country')}
    for d in pl_header_documents(row,by_doc):
        did=d['id']
        chosen=None
        for key in ('final_destination_country','destination_country'):
            item=issue_review_fact(documents,{'document':did,'row':None,'field':key})
            if item is not None and _english(item.get('value')):
                chosen=item;break
        if chosen is not None:
            candidates.append(chosen);continue
        entry=inferred_by_doc.get(did)
        if entry and _english(entry.get('country')) and text(entry.get('pl_text')):
            dest_fact=d['fields'].get('final_destination') or d['fields'].get('discharge_port') or {}
            candidates.append({
                'value':text(entry['country']),
                'location':dest_fact.get('location') or f"{d.get('source')} / PL目的地",
                'provenance':'model_inference',
                'pl_text':text(entry['pl_text']),
                'reason':text(entry.get('basis')) or '模型按PL目的地推断国家',
                'source_evidence':copy.deepcopy(dest_fact),
            })
    return candidates


BLANK_WHEN_MISSING={'装运港':('合同装运口岸',),'目的港':('发票To',),'目的国':('合同目的地','运抵国','指运港')}


def _pl_origin_text(item):
    if not isinstance(item,dict):return None
    if text(item.get('pl_text')):return text(item.get('pl_text'))
    ev=item.get('evidence') or []
    if isinstance(ev,list) and ev and isinstance(ev[0],dict) and text(ev[0].get('value')):
        return text(ev[0]['value'])
    se=item.get('source_evidence')
    if isinstance(se,dict) and text(se.get('value')):return text(se['value'])
    return None


def ship_ports(row,f,selected_sos,issues,notices,pl_countries=(),*,pl_origins=(),pl_sources=()):
    """Spec v1.2 §5.4: ports and destination country come from an SO, entry slip or
    booking confirmation when it gives them; each one still missing is taken from
    the PL header (origin / destination, with the model's English port and country
    names bound to PL cells) and the user is told this is a without-SO output.
    Nothing blocks; what neither gives stays blank with a notice."""
    conflicted=set(row.get('conflicted_fields',[]))
    filled=[];missing=[];origin_notes=[];country_notes=[];taken_notes=[]
    header_source=' → '.join(pl_sources) or 'PL表头'
    if not value(f,'loading_port') and not contract_loading_port(f) and 'loading_port' not in conflicted:
        selected=f['origin_port_display'] if _english(value(f,'origin_port_display')) else resolve(pl_origins,issues,header_source,'装货港')
        if selected:
            f['loading_port_display']=_from_pl(selected,'起运地');filled.append('装运港')
            original=_pl_origin_text(selected)
            if original:
                suffix='（标为待复核）' if selected.get('provenance')=='model_inference' else ''
                origin_notes.append(f"装运港补值为 {selected['value']}，依据PL起运地原文「{original}」{suffix}")
                taken_notes.append({'label':'装运港','value':selected['value'],'text':original})
        elif not pl_origins:missing.append('装运港')
    if not value(f,'discharge_port') and 'discharge_port' not in conflicted:
        if value(f,'final_destination'):
            f['discharge_port']=_from_pl(f['final_destination'],'目的地');filled.append('目的港')
        else:missing.append('目的港')
    if not value(f,'destination_country') and 'destination_country' not in conflicted:
        before=len(issues)
        selected=resolve(list(pl_countries),issues,row['location'],'destination_country')
        if selected:
            f['destination_country']=_from_pl(selected,'目的地国家');filled.append('目的国')
            pl_orig=_pl_origin_text(selected)
            if pl_orig:
                note=f"目的国补值为 {selected['value']}，依据PL目的地原文「{pl_orig}」"
                taken_notes.append({'label':'目的国','value':selected['value'],'text':pl_orig})
                if selected.get('provenance')=='model_inference':note+='（标为待复核）'
                country_notes.append(note)
        elif len(issues)>before:row.setdefault('conflicted_fields',[]).append('destination_country')
        else:missing.append('目的国')
    # Spec 5.1 final destination country: the PL's own destination country, with
    # or without an SO; a field apart from the destination country above.
    if not value(f,'final_country') and 'final_country' not in conflicted:
        before=len(issues)
        selected=resolve(list(pl_countries),issues,row['location'],'final_country')
        if selected:
            f['final_country']=copy.deepcopy(selected)
            pl_orig=_pl_origin_text(selected)
            if pl_orig and not country_notes:
                note=f"最终目的国补值为 {selected['value']}，依据PL目的地原文「{pl_orig}」"
                taken_notes.append({'label':'最终目的国','value':selected['value'],'text':pl_orig})
                if selected.get('provenance')=='model_inference':note+='（标为待复核）'
                country_notes.append(note)
        elif len(issues)>before:row.setdefault('conflicted_fields',[]).append('final_country')
        elif ('FINAL',)+tuple(row['source_document_ids']) not in notices:
            notices.add(('FINAL',)+tuple(row['source_document_ids']))
            problem(issues,row['location'],'最终目的国','本票PL没有可采用的最终目的国，报关单最终目的国留空；未用运抵国、Invoice目的港或出货通知国家代替',
                    action='如需填写最终目的国，请在输出报关单上手动填写，或补充PL目的国/SO后重新生成')
    key=(tuple(sorted(d['id'] for d in selected_sos)),tuple(filled),tuple(missing))
    if (filled or not selected_sos) and ('SO',)+key not in notices:
        notices.add(('SO',)+key)
        detail=('本票没有SO、入仓单或Booking Confirmation' if not selected_sos else 'SO类资料缺'+'、'.join(filled))
        taken=('；'+'、'.join(filled)+'已按PL补') if filled else ''
        notes=origin_notes+[n+'；用于合同目的地、运抵国、指运港及最终目的国' for n in country_notes]
        if notes:taken+='（'+'；'.join(notes)+'）'
        problem(issues,header_source,'SO','当前是缺SO情况下的输出：'+detail+taken+'，需要时请在输出中手动修改',
                action='核对装运港、目的港和目的国，需要时手动修改',notice_level='important')
        issues[-1].update(important=True,without_so={'absent':not selected_sos,'filled':filled,'notes':taken_notes})
    if missing and ('MISSING',)+key not in notices:
        notices.add(('MISSING',)+key)
        # Only the output cells that read the missing item (workbooks.py): contract C11
        # = loading port + destination country; customs 运抵国/指运港 = contract L3 =
        # destination country; invoice To = invoice_to(), blank without discharge port.
        blank=[]
        for item in missing:
            for cell in BLANK_WHEN_MISSING[item]:
                if cell not in blank:blank.append(cell)
        problem(issues,header_source,'卸货港' if missing!=['装运港'] else '装货港',
                '、'.join(missing)+'在SO类资料和PL中都没有，'+'、'.join(blank)+'相应留空；未用Invoice目的港、出货通知国家或成交条款地点代替',
                action='可在生成的报关单与合同中手动补充，或补充SO类资料后重新生成')

def problem(issues,where,field,reason,values=None,action='修改源材料或本次补充信息后重新生成',*,notice_level=None,notice_category=None):
    notice_level=notice_level or default_notice_level(field)
    issue={'source':where,'field':field,'reason':reason,'values':values,'action':action,'important':notice_level=='important'}
    if notice_level is not None: issue['notice_level']=notice_level
    if notice_category is not None: issue['notice_category']=notice_category
    issues.append(issue)

def comparison_key(field,raw):
    """仅比较明确同义写法；原值及来源保持原样，未知名称不猜测。"""
    key=norm(raw)
    if field in {'currency','purchase_currency'}:
        if key in {'rmb','cny','人民币'}: return 'cny'
        if key in {'usd','us$','美元','美金'}: return 'usd'
    if field=='origin' and key in {'china','中国','cn','chn'}: return 'cn'
    if field=='preferential_status': return norm(standard_preferential_status(raw))
    return key

def resolve(candidates,issues,where,field):
    present=[c for c in candidates if c is not None and c.get('value') not in ('',None)]
    unique={comparison_key(field,c['value']) for c in present}
    if len(unique)>1:
        problem(issues,where,field,'来源冲突，四单统一留空',present)
        return None
    return present[0] if present else None

def ticket_packaging_description(members,issues,where):
    origins=defaultdict(list)
    for row in members:
        item=row['fields'].get('packaging')
        if item and item.get('value'):
            origins[(item.get('raw_sha256'),item.get('location') or row['id'])].append(item)
    selected=[resolve(items,issues,where,'packaging') for items in origins.values()]
    if any(item is None for item in selected):return None
    if not selected:return None
    values=list(dict.fromkeys(item['value'] for item in selected))
    return {**selected[0],'value':'；'.join(values),'location':'；'.join(dict.fromkeys(item.get('location','') for item in selected)),
            'provenance':'source_reference','evidence':[copy.deepcopy(item) for item in selected]}


def total(values):
    values=list(values)
    return sum(values,Decimal(0)) if values and all(v is not None for v in values) else None

def unit(v):
    aliases={'pcs':'只','pc':'只','piece':'只','pieces':'只','只':'只','sets':'套','set':'套','套':'套','kgs':'kg','公斤':'kg','千克':'kg'}
    return aliases.get(norm(v),text(v).strip())

def currency_precision(currency,fields,issues,where):
    if comparison_key('currency',currency) in {'usd','cny'}: return 2
    explicit=dec(fields,'currency_decimals')
    if explicit is not None and explicit==explicit.to_integral() and 0<=explicit<=6: return int(explicit)
    problem(issues,where,'币种精度','币种未配置金额精度，不能宣称已确认',currency)
    return 2

def allocate_amount(amount,quantities,places=2):
    """仅用于同质源行且数量完整闭合的最大余数法；稳定业务顺序破同分。"""
    quantities=[number(v) for v in quantities]
    if amount is None or not quantities or any(v is None or v<0 for v in quantities) or sum(quantities)<=0: raise ValueError('金额分配缺少正数闭合依据')
    quantum=Decimal(1).scaleb(-places)
    with localcontext() as ctx:
        ctx.prec=60
        units=(amount/quantum).quantize(Decimal(1),rounding=ROUND_HALF_UP)
        quotas=[units*q/sum(quantities) for q in quantities]
        floors=[q.to_integral_value(rounding=ROUND_FLOOR) for q in quotas]
        residual=int(units-sum(floors))
        for i in sorted(range(len(quotas)),key=lambda i:(-(quotas[i]-floors[i]),i))[:residual]: floors[i]+=1
        return [q*quantum for q in floors]

def confirmed_relation(link):
    # The LLM establishes semantic identity; literal labels/number systems are
    # not a second matcher. Source IDs, roles, ownership, units and amounts are
    # independently checked by the caller and allocation rules.
    return bool(link.get('basis')) and link.get('identity_status')=='confirmed'

def whole_ticket_supplements(doc):
    """补充表的整票内容有时只写在各行、没有汇到表头。同一票、取值唯一的按整票补充采用；其余行交回提示。"""
    given=[(r,key,item) for r in doc['rows'] if r['kind'] in {'header','note'} for key,item in r['fields'].items()
           if not key.startswith('target_') and key not in doc['fields']]
    tickets={norm(value(x['fields'],'target_invoice_number')) for x in [doc,*(r for r,_,_ in given)]}-{''}
    fields=dict(doc['fields']);left=[]
    for r,key,item in given:
        narrower=any(k.startswith('target_') and k!='target_invoice_number' for k in r['fields'])
        values={comparison_key(k,i.get('value')) for _,k,i in given if k==key}
        if len(tickets)<=1 and not narrower and len(values)==1:fields[key]=item
        elif r not in left:left.append(r)
    return fields,left,tickets


def shared_notice_fact(doc,key):
    """出货通知表头没给、但每个分组行都写且相同的本票事实（如境外收货人），就是整份通知的事实。"""
    rows=[r for r in doc['rows'] if r['kind'] in {'header','mapping','goods'} and r['fields']]
    values={comparison_key(key,value(r['fields'],key)) for r in rows}
    return rows[0]['fields'][key] if len(values)==1 and value(rows[0]['fields'],key) else None


def apply_supplements(documents,relations,issues):
    def apply_fields(target,fields):
        target.update({k:{**v,'provenance':'confirmed_supplement'} for k,v in fields.items() if not k.startswith('target_')})
    links={x.get('document'):x.get('target_documents',[]) for x in relations.get('document_links',[]) if x.get('basis')}
    primary=[d for d in documents if d['role'] in {'invoice','invoice_packing','packing','direct_supply'}]
    for doc in documents:
        if doc['role']!='supplement': continue
        fields,left,tickets=whole_ticket_supplements(doc)
        # 没给文档关联时，补充表自己写明的唯一票号与资料票号完全相同，即为该票。
        targets=[d for d in primary if d['id'] in links.get(doc['id'],[])] or [
            d for d in primary if len(tickets)==1 and norm(value(d['fields'],'invoice_number')) in tickets]
        for r in left:
            problem(issues,r['location'],'补充表作用域','这一行补充适用于哪些货物还需核对，未采用，原有内容保持原样')
        # 表头只在明确本票作用域使用，不将一个补充表扩散到全部客户。
        for dest in targets:
            apply_fields(dest['fields'],fields)
        if fields and not targets:
            problem(issues,doc['source'],'补充表作用域','多票时无法确定补充表归属，未覆盖任一票')
        for change in doc['rows']:
            if change['kind']!='correction': continue
            cf=change['fields']
            proposed=supplement_scope(relations,change['id'])
            matches=[r for d in primary for r in d['rows'] if r['kind']=='goods' and proposed and r['id'] in proposed]
            if not proposed or len(matches)!=len(proposed):
                problem(issues,change['location'],'明细修正','补充内容适用于哪些货物还需核对，原有明细保持原样',len(matches)); continue
            for match in matches:
                apply_fields(match['fields'],cf)


def match_product(row,masters,candidates,issues,documents=(),relations=None):
    f=row['fields']
    factory=value(f,'factory_id') or value(f,'factory')
    relations=relations or {}
    selected_links=[link for rid in row.get('source_ids',[row['id']]) for link in candidates.get(rid,[])]
    # Existing literal identity remains a valid check, but a source-bound LLM
    # claim can explain a missing factory and explicitly different ID systems.
    # It cannot override another explicit factory or a same-system ID conflict.
    proven={mid:link for link in selected_links if isinstance(link,dict) and product_identity_evidence(link,documents,relations)
            for mid in link.get('master_rows',[])}
    permitted=[]
    for m in masters:
        mf=m['fields']
        aliases=[value(mf,'factory_id'),value(mf,'factory')]+text(value(mf,'factory_alias')).split('|')
        if factory and norm(factory) in {norm(x) for x in aliases if x} or not factory and m['id'] in proven: permitted.append(m)
    # Only the semantic relationship response may nominate a master row. Exact
    # strings and even an explicit product code are validation, never a matcher.
    # A confirmed LLM nomination is the match; the factory literal (permitted)
    # or, without one, the two-sided evidence (proven) is the program check.
    claimed={mid:link for link in selected_links if isinstance(link,dict) and link.get('identity_status','confirmed')=='confirmed'
             for mid in link.get('master_rows',[])}
    proposed={mid for link in selected_links for mid in (link.get('master_rows',[]) if isinstance(link,dict) else [link])
              if not isinstance(link,dict) or link.get('identity_status','confirmed')=='confirmed'}
    selected=[m for m in permitted if m['id'] in proposed]
    explicit=value(f,'product_id')
    if explicit:
        selected=[m for m in selected if not value(m['fields'],'product_id') or norm(value(m['fields'],'product_id'))==norm(explicit)
                  or claimed.get(m['id'],{}).get('identifier_relation')=='different_systems']
    if len(selected)==1:
        m=selected[0]
        # The model-selected master already passed the factory identity check.
        # Fill only missing identity facts; keep their original source evidence.
        mf=m['fields']
        aliases={norm(value(mf,key)) for key in ('factory_id','factory') if value(mf,key)}
        aliases.update(norm(alias) for alias in text(value(mf,'factory_alias')).split('|') if alias)
        for key in ('factory_id','factory'):
            if value(f,key) and value(mf,key) and norm(value(f,key)) not in aliases:
                problem(issues,row['location'],key,'本票写明的工厂与基础表不一致。本次保留原值，请核对工厂信息',[f[key],mf[key]])
            elif not value(f,key) and value(mf,key): f[key]=copy.deepcopy(mf[key])
        for key in PRODUCT_FIELDS:
            # 3.5.1/5.1: the master is consulted only for what the PL lacks; a
            # PL value is kept as given and never compared with the master.
            if key=='product_name' and key in row.get('conflicted_fields',[]): continue
            if key not in f and key in m['fields']: f[key]=m['fields'][key]
        row['product_key']=m['id']
        if not value(f,'unit') and value(m['fields'],'unit'): f['unit']=m['fields']['unit']
        for key in ('brand_status','model_rule'):
            if value(m['fields'],key) and value(f,'model' if key=='model_rule' else 'brand'):
                problem(issues,row['location'],key,'基础默认与本票明确事实分开保留，不抹去本票事实',m['fields'][key])
    elif not selected and value(f,'product_name'):
        row['product_key']='declared:'+digest([factory,value(f,'product_name'),value(f,'hs_code')])[:16]
    else:
        row['product_key']=None
        problem(issues,row['location'],'商品匹配','商品没有找到明确的对应记录。本次保留原描述，并按来源分别列出',[m['id'] for m in selected])
    if not value(f,'hs_code'):
        problem(issues,row['location'],'商品编码','缺少明确来源编码；不补零、截断或凭常识生成',value(f,'hs_code'))
    for key in ('material','use'):
        if not value(f,key): problem(issues,row['location'],key,'缺少商品申报要素，保留输出并提示')

def company_records(documents):
    """Inherit only the shared scope selected in this record's own document.

    A row remains an explicit model-selected company, never a join to another
    document. Row facts override document defaults with their original binding;
    the source documents remain untouched for conflict review and traceability.
    """
    return [{**row,'fields':copy.deepcopy({**doc['fields'],**row['fields']})}
        for doc in documents if doc['role']=='company_master'
        for row in doc['rows'] if row['kind']=='mapping']


def company_for(fields,companies,issues,where,*,selected_rows=None):
    key=value(fields,'exporter_id') or value(fields,'exporter')
    matches=[]
    for row in companies:
        f=row['fields']
        aliases=[value(f,x) for x in ('company_id','company_short','company_name','company_name_en')]+text(value(f,'company_alias')).split('|')
        if (row['id'] in selected_rows if selected_rows is not None
            else key and norm(key) in {norm(x) for x in aliases if x}): matches.append(row)
    if len(matches)!=1:
        problem(issues,where,'报关抬头','未明确选择唯一报关公司或基础档缺失',key)
        return {}
    selected=matches[0]
    result=copy.deepcopy(selected['fields'])
    for key in ('company_name','tax_id','company_customs_code'):
        if not value(result,key):
            problem(issues,selected['location'],key,'所选公司基础档行未取得可采用的字段值，留空',
                    action='核对所列公司基础档行，明确补充后重新生成',notice_level='important')
    return result

def as_date(raw):
    if not raw: return None
    if isinstance(raw,dt.date): return raw
    for fmt in ('%Y-%m-%d','%Y/%m/%d','%m/%d/%Y','%B %d, %Y','%b %d, %Y','%Y年%m月%d日'):
        try: return dt.datetime.strptime(str(raw).strip(),fmt).date()
        except ValueError: pass
    return None

def ticket_dates(fields,run_date,defaults,issues,where,conflicts=()):
    # The generated contract is deliberately unnumbered on EVERY execution.
    fields.pop('contract_number',None)
    fields['document_date']=fact(run_date.isoformat(),'本次制单日期')
    fields['contract_date']=fields['document_date']
    for key,default in (('payment','T/T'),('insurance','买方自理'),('delivery_date',f'{run_date.year}-12-30')):
        if not value(fields,key) and key not in conflicts:
            fields[key]=fact(default,'规格10.1模板条款','template_default')
            defaults.append({'field':key,'value':default,'reason':'模板条款，不是已发生事实'})
    delivery=as_date(value(fields,'delivery_date'))
    if delivery and delivery<run_date:
        problem(issues,where,'装运期','模板或明确装运期已过，未自动顺延',delivery.isoformat())
    if norm(value(fields,'insurance'))=='买方自理' and value(fields,'trade_term_code') in {'CIF','CIP'}:
        problem(issues,where,'保险条款','买方自理模板与本票成交方式存在冲突，待补充')
    return run_date


def ordered(values):
    return list(dict.fromkeys(v for v in values if v not in (None,'')))


def truth(raw):
    return norm(raw) in {'true','yes','是','已确认','confirmed','含税','tax_included','complete','完整'}


def purchase_mode(fields):
    # Values are semantic modes read from the maintained facts, never company names.
    return norm(value(fields,'mode'))=='purchase_tax_conversion'


def confirmed_target(fields):
    amount=dec(fields,'customs_amount')
    currency=value(fields,'customs_currency')
    confirmed=truth(value(fields,'customs_amount_confirmed'))
    if amount is None and truth(value(fields,'amount_confirmed')) and norm(value(fields,'amount_basis')) in {'confirmed_converted','confirmed_target','已确认换算金额'}:
        amount=dec(fields,'amount'); currency=value(fields,'currency'); confirmed=True
    return amount if confirmed and comparison_key('currency',currency)=='usd' else None


def source_business_lines(fields,key):
    # Business numbers only. Physical coordinates remain in source records.
    return ordered(x.strip() for x in text(value(fields,key)).split('/') if x.strip())


def prepare_rows(documents,relations,issues):
    """PL defines shipped goods; Invoice/PO supply the associated price facts."""
    index={r['id']:r for d in documents for r in d['rows']}
    doc_for={r['id']:d for d in documents for r in d['rows']}
    invoice_ids=invoice_source_ids(documents,relations)
    invoices=[r for d in documents for r in d['rows'] if r['id'] in invoice_ids]
    packing=[r for d in documents if document_has_role(d,'packing') for r in d['rows'] if r['kind']=='goods']
    direct=[r for d in documents if d['role']=='direct_supply' for r in d['rows'] if r['kind']=='goods']
    for doc in documents:
        if not document_has_role(doc,'invoice') or dec(doc['fields'],'total_amount') is None: continue
        goods=[r for r in doc['rows'] if r['kind']=='goods']
        amounts=[]
        for row in goods:
            f={**doc['fields'],**row['fields']};a=dec(f,'amount')
            if a is None and dec(f,'quantity') is not None and dec(f,'unit_price') is not None: a=dec(f,'quantity')*dec(f,'unit_price')
            amounts.append(a)
        subtotal=total(amounts)
        declared=dec(doc['fields'],'total_amount')
        quantum=Decimal(1).scaleb(-currency_precision(value(doc['fields'],'currency'),doc['fields'],issues,doc['source']))
        if subtotal is not None and subtotal.quantize(quantum,rounding=ROUND_HALF_UP)!=declared.quantize(quantum,rounding=ROUND_HALF_UP):
            problem(issues,goods[0]['location'] if goods else doc['source'],'原发票总额','原Invoice完整明细与源总额不一致，未调整行金额凑平',{'detail':str(subtotal),'source':value(doc['fields'],'total_amount')})
    links=defaultdict(list); owners=defaultdict(list); link_info={}
    # Combined-role selection is itself the LLM's explicit assertion that one
    # physical goods row carries both sale and packing facts. Never duplicate it.
    combined_links=[{'invoice_row':r['id'],'packing_rows':[r['id']],
        'basis':'LLM确认同一物理行同时承载Invoice与PL','identity_status':'confirmed'}
        for d in documents if d['role']=='invoice_packing' for r in d['rows'] if r['id'] in invoice_ids]
    for link in combined_links+relations.get('packing_links',[]):
        inv=index.get(link.get('invoice_row'))
        if inv not in invoices or not link.get('basis'): continue
        for rid in ordered(link.get('packing_rows',[])):
            pl=index.get(rid)
            compatible=pl in packing and confirmed_relation(link)
            if compatible:
                # A model may repeat the intrinsic combined-row edge. Count each
                # source identity once while preserving genuinely different owners.
                if not any(r['id']==rid for r in links[inv['id']]): links[inv['id']].append(pl)
                if not any(r['id']==inv['id'] for r in owners[rid]): owners[rid].append(inv)
                link_info[rid]=link
            else: problem(issues,inv['location'],'Invoice/PL关联','关系缺少有效角色或模型明确同一性确认，保留未决来源',{'packing_row':rid,'identity_status':link.get('identity_status')})
    for pl in packing:
        if len({r['id'] for r in owners[pl['id']]})>1:
            problem(issues,pl['location'],'Invoice/PL关联','可能对应多条发票明细。本次保留装箱单原行，金额待确认')
            owners[pl['id']]=[]
    allocations={};purchase_allocations={};target_allocations={}
    for inv in invoices:
        members=ordered(r['id'] for r in links[inv['id']] if len(owners[r['id']])==1)
        if not members: continue
        inf={**doc_for[inv['id']]['fields'],**inv['fields']}
        amount=dec(inf,'amount');iq=dec(inf,'quantity');price=dec(inf,'unit_price')
        if amount is None and iq is not None and price is not None: amount=iq*price
        pl_fields=[{**doc_for[rid]['fields'],**index[rid]['fields']} for rid in members]
        qs=[dec(f,'quantity') for f in pl_fields]
        units_known=bool(unit(value(inf,'unit'))) and all(unit(value(f,'unit')) for f in pl_fields)
        same=units_known and all(unit(value(f,'unit'))==unit(value(inf,'unit')) for f in pl_fields)
        components=any(link_info.get(rid,{}).get('relationship')=='components' for rid in members)
        explicit=[dec(f,'amount') for f in pl_fields]
        if components and units_known:
            for rid in members: allocations[rid]=(amount,'pricing:'+inv['id'])
        elif any(a is not None for a in explicit):
            compatible=all(comparison_key('currency',value(f,'currency') or value(inf,'currency'))==comparison_key('currency',value(inf,'currency')) for f in pl_fields)
            all_exchange_sales=all(is_exchange(doc_for[rid]) and norm(value(doc_for[rid]['fields'],'amount_basis') or value(index[rid]['fields'],'amount_basis'))=='sales' for rid in members)
            if compatible and same and total(qs)==iq and (total(explicit)==amount or (all_exchange_sales and total(a for a in explicit if a is not None)==amount)):
                # A row-declared shared pricing group (exchange sheet) is counted once.
                for rid,a in zip(members,explicit): allocations[rid]=(a,index[rid].get('pricing_group'))
            else:
                for rid in members: allocations[rid]=(None,None)
                problem(issues,inv['location'],'分柜金额','明确PL金额的范围、币种或合计未与Invoice闭合，未覆盖为平均分配值',{'invoice':str(amount),'packing':str(total(explicit))})
        elif amount is not None and same and iq is not None and iq>0 and total(qs)==iq:
            # Preserve the source total through allocation; round only the final
            # declaration display, not each Invoice row before grouping.
            places=max(currency_precision(value(inf,'currency'),inf,issues,inv['location']),-amount.as_tuple().exponent)
            amounts=allocate_amount(amount,qs,places)
            for rid,a in zip(members,amounts): allocations[rid]=(a,None)
        elif same and price is not None and truth(value(inf,'homogeneous_pricing')):
            for rid,q in zip(members,qs): allocations[rid]=(price*q if q is not None else None,None)
        elif amount is None and same and iq is not None and total(qs)==iq:
            # §5.1/8.3：已有本次采购含税原币或确认目标币时，不把另一金额口径的空值报成缺价。
            # 实际所选模式仍由后续金额计算检查，不能因此凭空得到销售金额。
            shared_amount=(is_exchange(doc_for[inv['id']]) and inv.get('pricing_group') and any(
                r.get('pricing_group')==inv['pricing_group'] and dec(r['fields'],'amount') is not None
                for r in doc_for[inv['id']]['rows']))
            if not shared_amount and confirmed_target(inf) is None and not (dec(inf,'purchase_amount') is not None
                    and norm(value(inf,'purchase_amount_scope')) in {'current_shipment','本次出货'}):
                problem(issues,inv['location'],'销售金额','数量及原单位已闭合，但Invoice缺少已绑定金额或数量×单价；不能把缺价当作零金额',
                        {'invoice_row':inv['id'],'packing_rows':members})
        else:
            problem(issues,inv['location'],'数量','Invoice/PL数量或单位未闭合；保留PL范围，未按异质货物任意分配销售金额',{'invoice':str(iq),'packing':str(total(qs))})
        # A confirmed target or purchase fact on one Invoice row covers that source
        # row, not every associated PL component independently.
        for destination,source_amount in ((target_allocations,confirmed_target(inf)),
            (purchase_allocations,dec(inf,'purchase_amount') if norm(value(inf,'purchase_amount_scope')) in {'current_shipment','本次出货'} else None)):
            if source_amount is None: continue
            if components and units_known:
                for rid in members: destination[rid]=(source_amount,'pricing:'+inv['id'])
            elif same and iq is not None and iq>0 and total(qs)==iq:
                for rid,a in zip(members,allocate_amount(source_amount,qs,max(2,-source_amount.as_tuple().exponent))):
                    destination[rid]=(a,index[rid].get('pricing_group'))
    output=[]
    packing_entries={doc_for[r['id']].get('material_id') for r in packing}
    orphaned=[r for r in invoices if not links[r['id']]]
    for r in orphaned:
        if doc_for[r['id']].get('material_id') in packing_entries:
            problem(issues,r['location'],'PL关联范围','Invoice行未与本次PL建立明确关联，仅保留来源及待核对项，未将它另加为出货货物')
    sources=packing+direct+[r for r in orphaned if doc_for[r['id']].get('material_id') not in packing_entries]
    for original in sources:
        d=doc_for[original['id']]; inv=(owners[original['id']][0] if owners[original['id']] else None)
        invd=doc_for[inv['id']] if inv else d if d['role']=='invoice' else None
        base={**(invd['fields'] if invd else {}),**(inv['fields'] if inv else {}),**d['fields'],**original['fields']}
        row=copy.deepcopy(original);row['fields']=base;row['doc_id']=d['id'];row['invoice_doc_id']=invd['id'] if invd else None
        row['direct']=d['role']=='direct_supply';row['unassigned']=False
        row['packing_rows']=[original] if document_has_role(d,'packing') or d['role']=='direct_supply' else []
        row['source_ids']=ordered(([inv['id']] if inv else [])+[original['id']])
        row['source_records']=[copy.deepcopy(index[rid]) for rid in row['source_ids']]
        row['source_document_ids']=ordered([d['id'],invd['id'] if invd else None])
        row['customs_count_choices']=[copy.deepcopy(choice) for rid in row['source_ids']
            if (choice:=index[rid]['fields'].get('customs_count_basis') or doc_for[rid]['fields'].get('customs_count_basis')) is not None]
        if not row['direct']:
            # 10.1: the final Invoice owns the transaction customer. A packing
            # party remains a source fact, never a fallback for a missing buyer.
            customer={**(invd['fields'] if invd else {}),**(inv['fields'] if inv else original['fields'] if invd else {})}
            native={**d['fields'],**original['fields']}
            customer_scopes=([invd['fields'],inv['fields'] if inv else original['fields']] if invd else [])
            if document_has_role(d,'packing'):customer_scopes.extend([d['fields'],original['fields']])
            for key in ('buyer','buyer_address'):
                invoice_fact=customer.get(key);packing_fact=native.get(key) if document_has_role(d,'packing') else None
                supplements=[s[key] for s in customer_scopes if s.get(key,{}).get('provenance')=='confirmed_supplement']
                candidates=supplements or ([invoice_fact,packing_fact] if invoice_fact else [])
                before=len(issues)
                selected=resolve(candidates,issues,row['location'],key)
                base.pop(key,None)
                if selected:base[key]=selected  # equal values retain the Invoice ref/hash
                elif len(issues)>before:
                    row.setdefault('conflicted_fields',[]).append(key)
                    issues[-1].update(kind='conflict',important=True,diagnostic={
                        'code':'INVOICE_CUSTOMER_SOURCE_CONFLICT','path':'$.packing_links','field':key,
                        'invoice_row':inv['id'] if inv else original['id'],'packing_row':original['id'],
                        'reason':'same_selected_customer_role_has_conflicting_bound_facts_no_priority_override'})
        for key,item in (inv['fields'].items() if inv else []):
            if key not in {'buyer','buyer_address'} and item.get('provenance')=='confirmed_supplement': base[key]=item
        name_scopes=([invd['fields'],inv['fields']] if inv else [])+[d['fields'],original['fields']]
        name_supplements=[scope['product_name'] for scope in name_scopes if scope.get('product_name',{}).get('provenance')=='confirmed_supplement']
        if name_supplements:
            # A scoped document supplement also overrides an ordinary row name.
            # Contradictory confirmed names remain unresolved, never master-filled.
            selected=resolve(name_supplements,issues,row['location'],'product_name')
            base.pop('product_name',None)
            if selected:base['product_name']=selected
            else:
                row.setdefault('conflicted_fields',[]).append('product_name')
                issues[-1].update(kind='conflict',important=True,notice_level='important',notice_category='identity')
        if inv:
            # 3.3/5.1: customs names belong to the PL or its confirmed master,
            # not to the Invoice's commercial description/identifier selection.
            # Original Invoice fields remain in source_records and documents.
            for key in ('product_name','brand','customs_brand','brand_status','sub_logo','sub_logo_status','brand_read_complete'):
                if key not in original['fields'] and key not in d['fields'] and base.get(key,{}).get('provenance')!='confirmed_supplement': base.pop(key,None)
            for key in ('invoice_number','invoice_line','pi_number'):
                if key=='pi_number':
                    # The exchange's bound shipment PI keeps its own scope when
                    # a separately linked Invoice supplies pricing and identity.
                    if base.get(key,{}).get('provenance')=='confirmed_supplement' or (
                        is_exchange(d) and (value(original['fields'],key) or value(d['fields'],key))
                    ):
                        continue
                selected=inv['fields'].get(key) or invd['fields'].get(key)
                if selected: base[key]=selected
            if original['id'] in allocations:
                amount,shared_id=allocations[original['id']]
                base.pop('amount',None);base.pop('unit_price',None)
                if amount is not None: base['amount']=fact(amount,inv['location'],'source_reference')
                if shared_id: row['pricing_group']=shared_id
            elif not (is_exchange(d) and norm(value(original['fields'],'amount_basis'))=='sales' and 'amount' in original['fields']):
                base.pop('amount',None);base.pop('unit_price',None)
            if inv['fields'].get('currency') or invd['fields'].get('currency'):
                base['currency']=inv['fields'].get('currency') or invd['fields']['currency']
            for key,mapping in (('customs_amount',target_allocations),('purchase_amount',purchase_allocations)):
                if key in original['fields'] or key in d['fields']: continue
                base.pop(key,None)
                if original['id'] in mapping:
                    allocated,shared_id=mapping[original['id']];base[key]=fact(allocated,inv['location'],'source_reference')
                    if shared_id: row['pricing_group']=shared_id
        elif d['role']=='packing':
            if norm(value(base,'amount_basis')) not in {'sales','销售金额','confirmed_converted','confirmed_target'}:
                base.pop('amount',None);base.pop('unit_price',None)
                problem(issues,row['location'],'销售金额','装箱单金额的计价方式不明，或缺少明确对应的发票。本次销售金额待核对')
        if d['role']=='invoice': problem(issues,row['location'],'PL范围','未找到对应PL；保留Invoice可检查输出，不冒充完整装箱范围')
        # Shipping date always comes from packing Date, not run date or invoice date.
        shipping=original['fields'].get('pl_date') or d['fields'].get('pl_date') if row['packing_rows'] else None
        base.pop('actual_shipping_date',None)
        if shipping: base['pl_date']=shipping
        else: base.pop('pl_date',None)
        if base.get('exporter',{}).get('provenance')!='confirmed_supplement' and d['role']=='invoice':
            if value(base,'exporter') and not value(base,'exporter_id'):
                problem(issues,row['location'],'报关抬头','Invoice单据主体不是已确认报关选择，未直接采用',base['exporter'])
            base.pop('exporter',None)
        declared_quantity=dec(base,'customs_quantity')
        declared_count=declared_quantity is not None and bool(value(base,'customs_unit'))
        if any(token in norm(value(base,'unit')) for token in ('/', '／')) and not declared_count:
            base.pop('unit',None);base.pop('quantity',None)
            problem(issues,row['location'],'报关单位','混合单位表头不能证明本行单位，数量与单价待补充')
        row['shipment_source_quantity']=dec(base,'quantity');row['shipment_source_unit']=unit(value(base,'unit'))
        if declared_count:
            # §8.1: a bound declaration count is already in its declared unit.
            # Preserve shipment quantities for sales/purchase pricing; do not convert twice.
            base['quantity']=copy.deepcopy(base['customs_quantity'])
            base['unit']=base['customs_unit']
        elif value(base,'customs_unit'):
            old_unit=unit(value(base,'unit'));new_unit=unit(value(base,'customs_unit'))
            if old_unit and old_unit!=new_unit:
                factor=dec(base,'conversion_factor');q=dec(base,'quantity')
                if factor is not None and q is not None: base['quantity']=fact(q*factor,base['conversion_factor']['location'])
                else:
                    base.pop('quantity',None);problem(issues,row['location'],'报关单位','源数量与报关单位不同且缺少换算依据')
            base['unit']=base['customs_unit']
        if not value(base,'model') and value(base,'customs_model'): base['model']=base['customs_model']
        output.append(row)
    # Related PO rows are facts, never additional shipment goods.
    for link in relations.get('purchase_links',[]):
        purchase=index.get(link.get('purchase_row'))
        if not purchase or doc_for[purchase['id']]['role']!='purchase_order' or not link.get('basis'): continue
        pf={**doc_for[purchase['id']]['fields'],**purchase['fields']}
        for row in output:
            if not set(row['source_ids'])&set(link.get('goods_rows',[])): continue
            f=row['fields']
            if value(f,'po_number') and value(pf,'po_number') and norm(value(f,'po_number'))!=norm(value(pf,'po_number')): continue
            row.setdefault('purchase_candidates',[]).append(purchase['id'])
            if len(row['purchase_candidates'])>1:
                for k in ('purchase_amount','purchase_unit_price','purchase_tax_included'): f.pop(k,None)
                problem(issues,row['location'],'采购依据','可能对应多条采购订单明细，本次采购价格留空');continue
            for source,target in (('po_number','po_number'),('po_line','po_line'),('currency','purchase_currency'),('tax_included','purchase_tax_included'),('unit_price','purchase_unit_price')):
                if pf.get(source): f[target]=pf[source]
            if not source_business_lines(f,'po_line'):
                status=purchase['fields'].get('po_line_status',{})
                if (status.get('value')!='not_stated' or status.get('provenance')!='model_interpretation'
                        or not status.get('evidence')):
                    problem(issues,purchase['location'],'采购业务行号','已关联采购订单，尚无可确认的业务行号，当前只能按订单追溯',
                        action='原单有可引用的业务行号时核对并明确补充；原单未载时无需补填',notice_level='general')
            row['source_records'].append(copy.deepcopy(purchase));row['source_ids']=ordered(row['source_ids']+[purchase['id']])
            po_unit=unit(value(pf,'unit'))
            q=row['shipment_source_quantity'] if row['shipment_source_unit']==po_unit else dec(f,'quantity') if unit(value(f,'unit'))==po_unit else None
            pq=dec(pf,'quantity');price=dec(pf,'unit_price')
            if truth(value(f,'purchase_tax_included')) and q is not None and po_unit:
                amount=dec(pf,'amount') if pq==q else None
                if amount is None and price is not None: amount=q*price
                if amount is not None:
                    f['purchase_amount']=fact(amount,purchase['location']+'；本次PL数量范围')
                    f['purchase_amount_scope']=fact('current_shipment',purchase['location'],'model_interpretation')
    return output,doc_for

METRICS=('cartons','pallets','pallet_cartons','loose_cartons','net_weight','gross_weight','volume','customs_package_count')


def customs_count_value(physical,basis,*,no_cartons=False,all_loose=False):
    """Calculate only from the current group's verified metric coverage."""
    if basis=='outer_packages':
        pallets=Decimal(0) if all_loose else physical.get('pallets')
        loose=Decimal(0) if no_cartons else physical.get('loose_cartons')
        count=pallets+loose if pallets is not None and loose is not None else None
    else:
        metric={'cartons':'cartons','pallets':'pallets','source_count':'customs_package_count'}.get(basis)
        count=physical.get(metric) if metric else None
    return count if count is not None and count>0 and count==count.to_integral_value() else None


def customs_count(members,physical,issues,where):
    """9.1 defaults to cartons; only the model can select an evidenced exception.

    Every real member must have the same applicable output basis. A source
    description, or one member's exception, cannot authorize the other members.
    Physical observations and free-text packaging explanations remain intact.
    """
    per_member=[r.get('customs_count_choices',[r['fields']['customs_count_basis']] if 'customs_count_basis' in r['fields'] else []) for r in members]
    bases={customs_count_decision(c) for choices in per_member for c in choices}
    if any(not choices for choices in per_member):bases.add('cartons')
    basis=next(iter(bases)) if len(bases)==1 else 'unknown'
    originals=[p for r in members for p in (r.get('packing_rows') or [r])]
    kinds=[r['fields'].get('carton_kind',{}) for r in members]
    all_loose=bool(kinds) and all(k.get('value')=='loose' and k.get('evidence') for k in kinds)
    no_cartons=bool(per_member) and all(any(c.get('condition')=='no_cartons' for c in choices) for choices in per_member)
    contradictory=any(any(c.get('condition')=='no_cartons' for c in choices) and any(
        dec(p['fields'],'cartons') is not None and dec(p['fields'],'cartons')>0
        for p in (r.get('packing_rows') or [r])) for r,choices in zip(members,per_member))
    if contradictory or no_cartons and physical.get('cartons') is not None and physical['cartons']>0 or basis=='pallets' and any(k.get('value')=='loose' for k in kinds):basis='unknown'
    count=customs_count_value(physical,basis,no_cartons=no_cartons,all_loose=all_loose)
    labels={'cartons':('总箱数','件数（箱）'),'pallets':('托数','件数（托）'),
        'outer_packages':('外包装件数','件数（外包装）'),'source_count':('明确资料件数','件数'),
        'unknown':('待确认','件数（待确认）')}
    label,column=labels[basis]
    if count is None:
        problem(issues,where,'报关件数','本组件数或统计范围未确认，件数留空。请核对本组纸箱数。有原件说明无纸箱或需按其他方式报关时，请按原件核对；其他包装说明不改变默认的件数计算方式。',
            ordered(r['location'] for r in originals),notice_level='important',notice_category='supplement')
    return {'package_count':count,'count_basis':label,'count_basis_code':basis,'count_column':column,
        'count_no_cartons':no_cartons,'count_all_loose':all_loose}


SOURCE_TOTAL_CONFLICT='同范围源总值与完整明细合计冲突，统一留空'


def pallet_basis_check(documents,rows,issues):
    """每托口径乘托数前，先判断原格是否已是多托合计（P1 遗留项，2026-11-09）。

    只用原件自己的合计核对，不按数值规律猜：某份资料某指标有行按 per_pallet 计量，且按
    “原值×托数”求和与同范围源总值冲突时，再按“原值即本组合计”求和——
    - 原值之和与源总值一致：这些原格已是多托合计，按原值计，不再乘托数（说明级提示）；
    - 两种都不一致：口径无法确认，乘数不为 1 的行该值留空待复核（成品行不留错值）。
    返回 {(资料ID, 指标): 'total' | 'conflict'}。"""
    decisions={}
    source_doc={r['id']:d for d in documents for r in d['rows']}
    def materials(r): return r.get('packing_rows') or [r]
    for d in documents:
        metrics=sorted({k for r in d['rows'] for k,item in r['fields'].items() if k in METRICS
            and isinstance(item,dict) and (item.get('measurement') or {}).get('basis')=='per_pallet'})
        if not metrics:continue
        members=[r for r in rows if any(source_doc.get(p['id'],{}).get('id')==d['id'] for p in materials(r))]
        if not members:continue
        for metric in metrics:
            multiplied=[];result=packaging(members,documents,multiplied,d['source'],rows)
            if result[metric] is not None or not any(i['field']==metric and i['reason']==SOURCE_TOTAL_CONFLICT for i in multiplied):
                continue
            as_total=packaging(members,documents,[],d['source'],rows,pallet_basis={(d['id'],metric):'total'})
            decisions[(d['id'],metric)]='total' if as_total[metric] is not None else 'conflict'
            if decisions[(d['id'],metric)]=='total':
                problem(issues,d['source'],metric,'原表该列各行相加与原件合计一致，已是本组多托合计。本次采用各行原值',
                        notice_level='explanation')
                issues[-1]['important']=False
    return decisions


def packaging(members,documents,issues,where,all_rows,*,coverage_review=None,pallet_basis=None):
    """每指标独立以原格观察和已解释的覆盖集合求和；不以相同数值判重。

    pallet_basis：pallet_basis_check 的结论；'total' 的每托原格按本组合计计，
    'conflict' 的每托原格在乘数不为 1 时不计入（该值留空待复核）。"""
    pallet_basis=pallet_basis or {};withheld=set()
    source_doc={r['id']:d for d in documents for r in d['rows']}
    def materials(r): return r.get('packing_rows') or [r]
    current={p['id']:p for r in members for p in materials(r)}
    full={p['id']:p for r in all_rows for p in materials(r)}
    required=frozenset(current)
    observations=defaultdict(list)
    doc_scope={}
    for d in documents:
        scope=set()
        for r in all_rows:
            if r['doc_id']==d['id']: scope.update(p['id'] for p in materials(r))
            scope.update(p['id'] for p in materials(r) if source_doc.get(p.get('source_ids',[p['id']])[0],{}).get('id')==d['id'])
        doc_scope[d['id']]=frozenset(scope)
    def location(row,metric): return row['fields'].get(metric,{}).get('location',row['location']+':'+metric)
    def add(metric,value_,coverage,fact_,measurement):
        if value_ is None or not coverage: return
        if not coverage<=required:
            if coverage&required: problem(issues,where,metric,'源计量范围跨越当前票，不按数量比例摊入',fact_)
            return
        observations[metric].append({'coverage':coverage,'value':value_,'fact':fact_,'measurement':measurement})
    def row_scope(row,did,m):
        scope=m.get('scope','unknown')
        if scope=='row': return frozenset([row['id']]) if row['id'] in full else frozenset()
        if scope=='document': return doc_scope.get(did,frozenset())
        if scope=='package':
            anchors=m.get('coverage_anchors',[])
            wanted={(a.get('sheet'),a.get('row')) for a in anchors}
            selected={rid for rid,p in full.items() if source_doc.get(p.get('source_ids',[rid])[0],{}).get('id')==did and (p['anchor'].get('sheet'),p['anchor'].get('row')) in wanted}
            if not selected or len(wanted)!=len(anchors) or len(selected)!=len(wanted): return frozenset()
            # Spec 9.3 (2026-11-09 Q2): a pallet shared by several goods rows of a regular PL counts
            # only when the upstream gave its package group (exchange sheet or the PL's own
            # 包装组 column); customs does not work out shared pallets from the layout.
            if len(selected)>1 and not any(source_doc.get(full[rid].get('source_ids',[rid])[0],{}).get('role')=='direct_supply' for rid in selected) \
                    and not all(full[rid]['fields'].get('package_id',{}).get('upstream_column') for rid in selected):
                if not any(i['source']==where and i['field']=='包装组' for i in issues):
                    problem(issues,where,'包装组','PL没有上游给出的包装组，报关不自行拆分共享托；共享托的托数、重量、体积记待补',
                            anchors,VIA_BL,notice_level='important')
                return frozenset()
            packaging_ids={value(full[rid]['fields'],'package_id') for rid in selected}
            containers={value(full[rid]['fields'],'container') for rid in selected if value(full[rid]['fields'],'container')}
            groups=[full[rid].get('package_group',{}) for rid in selected]
            shared_source=bool(groups) and all(g.get('provenance')=='model_interpretation' and g.get('identity')
                and g['identity']==groups[0].get('identity') and g.get('evidence')
                and {(a['sheet'],a['row']) for a in g['coverage_anchors']}==wanted for g in groups)
            literal_id=len(packaging_ids)==1 and not packaging_ids&{None,''}
            if len(containers)>1 or len(packaging_ids-{None,''})>1 or not (literal_id or shared_source):
                problem(issues,where,'包装范围','该组货物的包装或柜号无法核对一致',anchors)
                return frozenset()
            return frozenset(selected)
        return frozenset()
    contradictory_cartons=set().union(*(pallet_carton_conflicts(d) for d in documents))
    def carton_classification(row):
        if row['id'] in contradictory_cartons:
            problem(issues,row['location'],'carton_kind','托内箱/散箱解释与已确认托组范围冲突，托内箱与散箱留空；不自动改判')
            return {}
        classified=row['fields'].get('carton_kind') or source_doc.get(row['id'],{}).get('fields',{}).get('carton_kind')
        return classified if classified and classified.get('provenance')=='model_interpretation' and classified.get('evidence') else {}
    for did,scope in doc_scope.items():
        if not scope or not scope<=required: continue
        d=next(d for d in documents if d['id']==did)
        # 文档表头字段明确表达整份原件的总量。
        for metric in METRICS:
            f=d['fields'].get(metric)
            if f:
                m=f.get('measurement',{'scope':'document','basis':'total'})
                if m.get('scope')=='document' and m.get('basis')=='total':add(metric,number(f['value']),scope,f,m)
                else:problem(issues,d['source'],metric,'表头原值不是已确认整票总量，未当作总值累计',f)
    extra=[]
    for d in documents:
        if doc_scope.get(d['id'],frozenset())&required:
            extra.extend((r,d['id']) for r in d['rows'] if r['kind']=='package')
    for row,did in [(r,source_doc.get(r.get('source_ids',[rid])[0],{}).get('id')) for rid,r in current.items()]+extra:
        f=row['fields']
        group=row.get('package_group',{})
        group_measure={'scope':'package','basis':'total','coverage_anchors':group.get('coverage_anchors',[])}
        group_scope=row_scope(row,did,group_measure) if group else frozenset()
        range_count=number(group.get('pallet_count')) if group_scope else None
        if range_count is not None:
            add('pallets',range_count,group_scope,{'value':str(range_count),'location':stable(group['identity']),
                'provenance':'derived','source_evidence':group},group_measure)
        for metric in METRICS+('pallet_tare',):
            selected=f.get(metric)
            per_key={'net_weight':'per_carton_net','gross_weight':'per_carton_gross'}.get(metric)
            if selected is None and per_key and f.get(per_key):
                selected=f[per_key];basis='per_carton'
            else: basis=None
            if selected is None: continue
            m=selected.get('measurement',{})
            coverage=row_scope(row,did,m)
            amount=number(selected['value'])
            calc_basis=basis or m.get('basis')
            decision=pallet_basis.get((did,metric)) if calc_basis=='per_pallet' else None
            if decision=='total':
                # Already the group's multi-pallet total (checked against the source total).
                calc_basis='total'
            if calc_basis in {'per_carton','per_pallet'}:
                count_key='cartons' if calc_basis=='per_carton' else 'pallets'
                count_fact=f.get(count_key,{})
                count_measure=count_fact.get('measurement',{'scope':m.get('scope'),'basis':'total',
                                                           'coverage_anchors':m.get('coverage_anchors',[])})
                count=dec(f,count_key) if count_measure.get('basis')=='total' and row_scope(row,did,count_measure)==coverage else None
                document=next((d for d in documents if d['id']==did),None)
                shared=measurement_count(document,row,count_key,m) if document is not None else {'value':None,'conflict':False}
                if shared['conflict']:
                    reason='明确托数与已绑定连续托号范围冲突，未选择其一计算' if range_count is not None else '同一已确认物理范围的乘数来源冲突，未选取任一值'
                    problem(issues,row['location'],count_key,reason);count=None
                elif shared['value'] is not None:
                    if count is not None and count!=shared['value']:
                        reason='明确托数与已绑定连续托号范围冲突，未选择其一计算' if range_count is not None else '本行乘数与同范围已绑定来源冲突'
                        problem(issues,row['location'],count_key,reason);count=None
                    else:count=shared['value']
                if calc_basis=='per_pallet' and coverage==group_scope and range_count is not None:
                    if count is not None and count!=range_count:
                        problem(issues,row['location'],'pallets','明确托数与已绑定连续托号范围冲突，未选择其一计算',
                                {'source':count_fact,'range':group});count=None
                    elif count is None and not count_fact and not shared['conflict']:count=range_count
                if decision=='conflict' and count is not None and count!=1:
                    problem(issues,row['location'],metric,'按每托乘托数与按原值都与原件合计不符，原格是否已是多托合计无法确认；该值留空待复核',selected)
                    withheld.add(metric);continue
                amount=amount*count if count is not None else None
            elif calc_basis!='total': coverage=frozenset()
            if not coverage or amount is None:
                problem(issues,row['location'],metric,'保留原值；计量范围或乘数依据不足，未纳入完整总计',selected)
            else:
                target_metric=metric
                if row['kind']=='package' and metric=='gross_weight':
                    # 纯包材行的重量是组成部分，不能冒充整票货物毛重。
                    target_metric='pallet_tare' if 'pallet_tare' in f else 'packaging_gross'
                add(target_metric,amount,coverage,selected,m)
                if metric=='cartons' and row['kind']=='goods':
                    kind=carton_classification(row)
                    classification=kind.get('value')
                    if classification in {'pallet','loose'}:
                        # Scope and quantities are already validated above. The
                        # complementary zero follows the explicit classification,
                        # never an empty cell or a missing pallet number.
                        kinds={carton_classification(full[rid]).get('value') for rid in coverage}
                        if kinds=={classification}:
                            for part,expected in (('pallet_cartons','pallet'),('loose_cartons','loose')):
                                if part not in f:
                                    add(part,amount if classification==expected else Decimal(0),coverage,
                                        {**selected,'classification_evidence':kind},m)
    # 同一原格是同一来源观察；相同覆盖范围的冲突不会被第三个值复活。
    def collapsed(metric):
        grouped=defaultdict(list);seen=set()
        for observation in observations[metric]:
            source=observation['fact'].get('raw_sha256','')+observation['fact'].get('location','')
            key=(source,observation['coverage'],observation['value'])
            if key in seen: continue
            seen.add(key);grouped[observation['coverage']].append(observation)
        result=[]
        for coverage,candidates in grouped.items():
            values={c['value'] for c in candidates}
            if len(values)!=1:
                problem(issues,where,metric,'同一计量范围存在冲突，相关总计留空',[c['fact'] for c in candidates])
                result.append({'coverage':coverage,'value':None,'measurement':{},'fact':{}})
            else: result.append(candidates[0])
        return result
    tare=collapsed('pallet_tare')
    packaging_components=tare+collapsed('packaging_gross')
    # 即使附加包材的具体覆盖仍待确认，货物行与含包材的整票总值也不是已证明同一范围。
    has_separate_packaging=bool(packaging_components) or any(any(k in row['fields'] for k in ('pallet_tare','gross_weight')) for row,did in extra)
    gross=observations['gross_weight']
    for g in gross:
        included=g['measurement'].get('tare_inclusion','unknown')
        matches=[t for t in tare if t['coverage']==g['coverage']]
        if included=='excluded':
            t=matches[0] if len(matches)==1 else None
            if t is None or t['value'] is None:
                problem(issues,where,'gross_weight','毛重明确未含托重但补加范围不闭合，完整毛重留空',g['fact']);g['value']=None
            else: g['value']+=t['value'];g['measurement']={**g['measurement'],'tare_inclusion':'included'}
        elif matches and included=='unknown':
            problem(issues,where,'托盘自重','原毛重是否已含托重不明确，未重复加重',[g['fact'],matches[0]['fact']])
    def aggregate(metric):
        candidates=collapsed(metric)
        if not candidates and coverage_review is None:return None
        # Pallets apply to the model-confirmed palletized part of a mixed PL.
        # An evidenced loose classification is not a fabricated numeric zero.
        # Unknown/conflicting classifications remain required; all source scope,
        # overlap and parent/detail checks still use the original observations.
        applicable=required
        if metric in {'cartons','pallet_cartons','loose_cartons'}:
            # Explicit, evidenced no-carton members are not missing cartons.
            # This changes applicability only; no original value or zero is
            # generated, and all coverage/conflict/overlap checks still run.
            applicable=required-frozenset(rid for rid,row in current.items()
                if no_cartons_selected(row['fields'],source_doc.get(rid,{}).get('fields',{})))
        if metric=='pallets':
            applicable=required-frozenset(rid for rid,row in current.items()
                if carton_classification(row).get('value')=='loose')
        if coverage_review is not None:
            observed=frozenset().union(*(c['coverage'] for c in candidates if c['value'] is not None))
            coverage_review[metric]={'required':sorted(applicable),'covered':sorted(observed),
                'uncovered':sorted(applicable-observed)}
        if metric in withheld:
            # A per-pallet cell left out above: a source total alone must not stand in for it.
            problem(issues,where,metric,'每托原格是否已是多托合计无法确认（按每托乘托数与按原值都与原件合计不符），相关总计留空');return None
        if not candidates:return None
        selected=[];covered=set()
        for candidate in sorted(candidates,key=lambda x:-len(x['coverage'])):
            scope=candidate['coverage']
            if scope<=covered: continue
            if scope&covered:
                problem(issues,where,metric,'源计量范围交叉，不能证明互斥或同范围，不自动相加');return None
            selected.append(candidate);covered.update(scope)
        if not applicable<=covered or any(c['value'] is None for c in selected): return None
        for parent in selected:
            children=[c for c in candidates if c['coverage']<parent['coverage']]
            child_set=set();child_total=Decimal(0);complete=True
            for c in sorted(children,key=lambda x:-len(x['coverage'])):
                if c['coverage']<=child_set: continue
                if c['coverage']&child_set or c['value'] is None: complete=False;break
                # 含托重与未知含重口径不能用于总分调平；明确源总值保留。
                same_scope_pallet=any(p['value'] is not None and p['value']>0 and p['coverage']==parent['coverage']
                                      for p in observations['pallets'])
                if metric=='gross_weight' and (has_separate_packaging or same_scope_pallet):
                    parent_basis=parent['measurement'].get('tare_inclusion','unknown')
                    child_basis=c['measurement'].get('tare_inclusion','unknown')
                    if parent_basis!=child_basis or parent_basis=='unknown':
                        problem(issues,where,metric,'包材重量和各行货物重量无法核对一致。本次沿用原件整票重量，未另外加入包材重量')
                        complete=False;break
                child_set.update(c['coverage']);child_total+=c['value']
            if complete and parent['coverage']&applicable<=child_set and children:
                quantum=Decimal('.001') if metric=='volume' else MONEY
                if child_total.quantize(quantum)!=parent['value'].quantize(quantum):
                    problem(issues,where,metric,SOURCE_TOTAL_CONFLICT,{'source':str(parent['value']),'detail':str(child_total)});return None
        return sum((c['value'] for c in selected),Decimal(0))
    result={metric:aggregate(metric) for metric in METRICS}
    if result['pallets'] is not None and result['pallets']>0 and result['cartons'] is not None and any(result[k] is None for k in ('pallet_cartons','loose_cartons')):
        problem(issues,where,'包装范围','托内箱与散箱范围尚未完整识别，相关结构留空；不能只以总托数和总箱数认定包装完整')
    if result['net_weight'] is not None and result['gross_weight'] is not None and result['net_weight']>result['gross_weight']:
        problem(issues,where,'重量','同范围净重大于毛重，需要核对原件',result)
    return result


def build_model(documents,relations,run_date,*,exchange_rates=None,execution_id=None,execution_time=None):
    documents=copy.deepcopy(documents)
    issues=[];defaults=[];exchange_rates=exchange_rates or {}
    apply_supplements(documents,relations,issues)
    rows,doc_for=prepare_rows(documents,relations,issues)
    if not rows: raise ValueError('没有可识别货物明细；不能生成看似完整的空白四单')
    # Spec 3.2 (2026-11-09 Q1): a regular PL without the exchange sheets is read by the model
    # from its visible columns. One general notice per file; the group is not made a draft.
    for source in ordered(d['source'] for d in documents if document_has_role(d,'packing') and not is_exchange(d)
                          and any(r['kind']=='goods' for r in d['rows'])):
        problem(issues,source,'最终PL','本次装箱单由其他方式生成，报关字段从表内可见内容识别。建议先用“BL审核及最终单据”生成装箱单，再处理报关文件。',
                action='请用“BL审核及最终单据”生成装箱单，再重新处理报关文件',notice_level='general')
        issues[-1]['important']=False
    by_doc={d['id']:d for d in documents}
    by_row={r['id']:r for d in documents for r in d['rows']}
    masters=[r for d in documents if d['role']=='product_master' for r in d['rows'] if r['kind']=='mapping']
    companies=company_records(documents)
    company_index={r['id']:r for r in companies}
    products=defaultdict(list)
    for candidate in relations.get('product_candidates',[]):
        if candidate.get('basis'):products[candidate.get('goods_row')].append(candidate)
    contextual=defaultdict(list)
    for link in relations.get('document_links',[]):
        source=by_doc.get(link.get('document'))
        if source and source['role'] in {'notice','shipping_order'} and link.get('basis'):
            for target in link.get('target_documents',[]):
                # v1.2: shipping documents from the shared entry may serve any route's ticket.
                if target in by_doc and (source.get('material_id')==by_doc[target].get('material_id')
                        or source['role']=='shipping_order' and source.get('material_id')==SHIPPING_ENTRY):
                    contextual[target].append(source)
    so_fields={'loading_port','loading_port_cn','loading_port_display','destination_country','destination_country_cn','discharge_port'}
    notice_fields={'shipment_id','exporter','exporter_id','company_type','mode','output_mode','consignee','consignee_address','production_company','transport_mode','trade_country','vessel_voyage','bill_number','license_number','customs_office','business_filing_number','regulatory_mode','levy_nature','attached_documents'}
    groups=defaultdict(list);fx_requests=[];port_notices=set()
    for row in rows:
        f=row['fields'];context=[]
        filing=f.get('business_filing_number',{})
        if filing.get('provenance')!='confirmed_supplement' and not filing.get('role_evidence'):
            f.pop('business_filing_number',None)
        if not row['direct']:
            # Regular customs parties come from the confirmed notice, not the
            # Invoice buyer/seller or PL shipping parties. Explicit supplements
            # keep their separately confirmed authority; source records stay intact.
            for key in ('consignee','consignee_address','trade_country','transport_mode'):
                if f.get(key,{}).get('provenance')!='confirmed_supplement': f.pop(key,None)
        for did in row['source_document_ids']:
            context.extend(contextual[did])
        context=list({d['id']:d for d in context}.values())
        # The existing confirmed document link supplies scope, not a new
        # recognition route. Retain each purpose claim so Invoice, PL and an
        # explicit notice cannot silently overwrite one another's count basis.
        for source in context:
            choice=source['fields'].get('customs_count_basis')
            if source['role']=='notice' and choice is not None:
                row['customs_count_choices'].append(copy.deepcopy(choice))
                row['source_document_ids']=ordered([*row['source_document_ids'],source['id']])
        if not row['direct'] and any(d['role']=='notice' and any(d['fields'].get(k) for k in ('exporter','exporter_id')) for d in context):
            # Field-specific authority: an Invoice party cannot contest the
            # notice's customs exporter. Keep explicit enhanced-PL instructions
            # and confirmed supplements for genuine same-role conflict checks.
            native={**by_doc[row['doc_id']]['fields'],**by_row[row['id']]['fields']}
            for key in ('exporter','exporter_id','company_type'):
                if f.get(key,{}).get('provenance')!='confirmed_supplement' and (document_has_role(by_doc[row['doc_id']],'invoice') or key not in native):
                    f.pop(key,None)
        # Before SO selection clears SO-authority fields: the actual PL's own country.
        pl_countries=pl_destination_countries(row,by_doc,documents,relations)
        for role,allowed in (('notice',notice_fields),('shipping_order',so_fields)):
            selected_docs=[d for d in context if d['role']==role]
            for key in allowed:
                candidates=[d['fields'].get(key) for d in selected_docs]
                if role=='notice' and key in {'consignee','consignee_address','trade_country','transport_mode'}:
                    candidates=[f0 or shared_notice_fact(d,key) for f0,d in zip(candidates,selected_docs)]
                if key=='business_filing_number':
                    candidates=[v for v in candidates if v and v.get('role_evidence')]
                if not any(candidates):
                    # Ports and the destination country have SO authority only.
                    # A value the SO does not give cannot be kept from an
                    # Invoice destination, a PL term place or a notice country.
                    if (role=='shipping_order' and selected_docs
                        and f.get(key,{}).get('provenance')!='confirmed_supplement'):
                        f.pop(key,None)
                    continue
                if f.get(key,{}).get('provenance')=='confirmed_supplement': continue
                if key in {'exporter_id','exporter','company_type'} and f.get(key): candidates.append(f[key])
                selected=resolve(candidates,issues,row['location'],key)
                if selected: f[key]=selected
                else: f.pop(key,None);row.setdefault('conflicted_fields',[]).append(key)
        for assignment in relations.get('exporter_assignments',[]):
            if not assignment.get('basis') or not set(row['source_ids'])&set(assignment.get('goods_rows',[])): continue
            company=company_index.get(assignment.get('company_row'))
            notice=by_doc.get(assignment.get('notice_document'))
            corrected_output=f.get('output_mode',{}).get('provenance')=='confirmed_supplement'
            corrected_identity=any(f.get(k,{}).get('provenance')=='confirmed_supplement' for k in ('exporter','exporter_id'))
            if notice and notice['role']=='notice' and notice.get('material_id')==by_doc[row['doc_id']].get('material_id'):
                if (corrected_identity or corrected_output) and assignment.get('mode') in {'sales','purchase_tax_conversion'} and f.get('mode',{}).get('provenance')!='confirmed_supplement':
                    f['mode']=fact(assignment['mode'],notice['source']+'；'+assignment['basis'],'model_interpretation')
                if corrected_identity and not corrected_output:
                    selected_output=assignment.get('output_mode') or ('1039' if assignment_uses_1039(assignment) else None)
                    if selected_output:
                        f['output_mode']=fact(selected_output,notice['source']+'；'+assignment['basis'],'model_interpretation')
            if corrected_identity or corrected_output and uses_1039(f):continue
            assignment_1039=uses_1039(f) if corrected_output else assignment_uses_1039(assignment)
            own_direct=assignment_1039 and row['direct'] and notice is by_doc[row['doc_id']]
            if not (company or assignment_1039) or not notice or not (notice['role']=='notice' or own_direct) or notice.get('material_id')!=by_doc[row['doc_id']].get('material_id'): continue
            row.setdefault('assigned_companies',set()).add('1039' if assignment_1039 else company['id'])
            if len(row['assigned_companies'])!=1:
                f.pop('exporter',None);f.pop('exporter_id',None);row['unassigned']=True
                problem(issues,row['location'],'货物归属','同一货物有多个未分配抬头，只保留一个待分配集合');continue
            cf=company['fields'] if company else {}
            for key,source in (('exporter','company_name'),('exporter_id','company_id'),('company_type','company_type'),('mode','mode')):
                if cf.get(source) and f.get(key,{}).get('provenance')!='confirmed_supplement': f[key]=cf[source]
            if assignment.get('mode') in {'sales','purchase_tax_conversion','1039'} and f.get('mode',{}).get('provenance')!='confirmed_supplement':
                f['mode']=fact(assignment['mode'],notice['source']+'；'+assignment['basis'],'model_interpretation')
            if assignment.get('output_mode') and not corrected_output:
                f['output_mode']=fact(assignment['output_mode'],notice['source']+'；'+assignment['basis'],'model_interpretation')
            if assignment_1039:
                f['output_mode']=fact('1039',notice['source']+'；'+assignment['basis'],'model_interpretation')
                f.pop('exporter',None);f.pop('exporter_id',None)
                f['company_type']=fact('其他',notice['source']+'；1039业务类型','model_interpretation')
            row['assignment_source']=notice['id']
            if assignment_1039:
                selected=assignment.get('notice_containers')
                if isinstance(selected,list):
                    notice_rows={r['id']:r for r in notice['rows']}
                    candidates=row.setdefault('notice_containers',[])
                    for reference in selected:
                        if not isinstance(reference,dict) or 'row' not in reference:continue
                        rid=reference['row']
                        owner=notice if rid is None else notice_rows.get(rid) if isinstance(rid,str) else None
                        identifier=owner and owner['fields'].get('container')
                        if identifier and identifier.get('role_evidence'):
                            candidates.append(identifier['value'])
        is1039=uses_1039(f)
        # Consume the model's existing, source-bound unresolved scope. A valid
        # company record is not confirmation of a disputed exporter choice.
        pending_exporter=[review for review in relations.get('applicability_reviews',[])
            if review['kind']=='exporter' and review['resolution']=='unresolved'
            and set(row['source_ids']).intersection(review['goods_rows'])]
        confirmed_identity=any(f.get(k,{}).get('provenance')=='confirmed_supplement' for k in ('exporter','exporter_id'))
        confirmed_1039=is1039 and f.get('output_mode',{}).get('provenance')=='confirmed_supplement'
        if pending_exporter and not (confirmed_identity or confirmed_1039):
            row['unassigned']=True
            for key in ('exporter','exporter_id','company_type'):f.pop(key,None)
            problem(issues,row['location'],'货物归属','这些货物的报关抬头尚未确认。本次保留原数量和金额，报关公司待确认',
                    pending_exporter,action='在本次补充中明确该范围报关抬头后重新生成')
        company={} if is1039 or row['unassigned'] else company_for(f,companies,issues,row['location'],
            selected_rows=row.get('assigned_companies'))
        row['company']=company
        for key in ('mode','company_type'):
            if not value(f,key) and company.get(key): f[key]=company[key]
        if company.get('company_name'):
            f['exporter']=company['company_name']
        if is1039:
            # 1039 is a business type, not a generated exporter identity.
            f['company_type']=fact('其他','规格13.4','template_default')
        if not value(f,'exporter') and not value(f,'exporter_id') and not is1039:
            row['unassigned']=True
        selected_sos=[d for d in context if d['role']=='shipping_order']
        if not is1039 and not selected_sos:
            # No SO-type document: SO-authority fields never come from another ticket.
            for key in so_fields:
                if f.get(key,{}).get('provenance')!='confirmed_supplement': f.pop(key,None)
        if not is1039:
            pl_docs=pl_header_documents(row,by_doc)
            pl_sources=ordered(header_fact['location'] for d in pl_docs for key in ('origin_port','final_destination','discharge_port')
                               if (header_fact:=d['fields'].get(key)) and header_fact.get('location'))
            if not pl_sources:pl_sources=ordered(d['source']+' / PL表头' for d in pl_docs)
            ship_ports(row,f,selected_sos,issues,port_notices,pl_countries,
                       pl_origins=pl_origin_ports(pl_docs,relations),pl_sources=pl_sources)
        standard=standard_transport(value(f,'transport_mode'))
        if standard and standard!=value(f,'transport_mode'):
            f['transport_mode']=fact(standard,f['transport_mode'].get('location','运输方式原文')+'；规格固定双语写法',f['transport_mode'].get('provenance','source_reference'))
        if (selected_sos and not any(d['fields'].get('loading_port_display') for d in selected_sos)
            and not value(f,'loading_port_display') and value(f,'loading_port')):
            # Reuse the resolved source fact verbatim. Do not translate or derive
            # a port from trade terms, and do not bypass a display conflict.
            f['loading_port_display']=copy.deepcopy(f['loading_port'])
        if selected_sos and not is1039 and value(f,'loading_port') and not contract_loading_port(f):
            problem(issues,row['location'],'装货港','SO装货港没有英文港名，合同装运口岸留空；未把中文港名或其他来源地点写入')
        # Invoice From and the exit port come from the PL header origin, a
        # different source from the SO loading port; the two may differ.
        if not value(f,'origin_port') and row['direct'] and value(f,'loading_port'):
            f['origin_port']=copy.deepcopy(f['loading_port'])
            problem(issues,row['location'],'From','工厂PL表头无起运地，发票From及离境口岸取对应SO装货港',
                    notice_level='explanation')
            issues[-1]['important']=False
        if value(f,'origin_port'): f['exit_port']=copy.deepcopy(f['origin_port'])
        else:
            f.pop('exit_port',None)
            if not is1039: problem(issues,row['location'],'From','PL表头未给出起运地，发票From及离境口岸留空；未用SO装货港代替')
        if not value(f,'pl_date'): problem(issues,row['location'],'出货日期','PL Date未确定，留空；未使用执行日或Invoice日期')
        if not value(f,'trade_term'): problem(issues,row['location'],'成交方式','PL未给出明确成交方式，未由运输方式推定FOB')
        elif not value(f,'trade_term_code') and not is1039:
            # The column shows only the clause: take it from the bound literal when
            # it names exactly one standard trade term; never inferred from transport.
            terms={t.replace('CNF','CFR').replace('C&F','CFR') for t in re.findall(r'(?<![A-Z&])(EXW|FCA|FAS|FOB|CFR|CNF|C&F|CIF|CPT|CIP|DAP|DPU|DDP)(?![A-Z&])',text(value(f,'trade_term')).upper())}
            if len(terms)==1: f['trade_term_code']=fact(terms.pop(),f['trade_term'].get('location','成交方式原文'),'source_reference')
            else: problem(issues,row['location'],'成交方式','成交方式原文中没有唯一的标准贸易术语，报关单该字段留空')
        if not is1039:
            for key,label in (('buyer','交易客户'),('consignee','境外收货人'),('transport_mode','运输方式')):
                if not value(f,key): problem(issues,row['location'],label,'缺少本票明确来源，未从其他角色或历史票据推填')
        # Spec 7.2 (2026-11-09 Q2): the brand is read as the source gave it; customs does not
        # judge it from marks, row text or a "read completely" claim.
        origin='direct' if row['direct'] else 'exchange' if is_exchange(by_doc[row['doc_id']]) else 'regular'
        if not given_brand(f,origin):
            if origin=='regular':
                problem(issues,row['location'],'申报品牌','PL没有上游给出的品牌状态，报关不自行判断，记“未知”待补；不按无牌处理',
                        action=VIA_BL,notice_level='important')
            elif origin=='exchange':
                problem(issues,row['location'],'申报品牌','上游交换表的品牌状态为“未知”或未给出品牌名称，申报品牌待补；不按无牌处理',
                        action='在“BL审核及最终Invoice/PL输出”补明品牌状态后重新生成')
            else:
                problem(issues,row['location'],'申报品牌','工厂PL没有写明品牌或无牌，申报品牌待补；不按无牌处理')
        match_product(row,masters,products,[] if is1039 else issues,documents,relations)
        if not value(f,'origin') and not is1039: f['origin']=fact('中国','规格10.5','template_default')
        elif value(f,'origin') and comparison_key('origin',value(f,'origin'))!='cn' and not is1039: problem(issues,row['location'],'原产国','本票与当前中国原产模板范围不同，保留来源待确认',value(f,'origin'))
        if value(f,'legal_unit') and unit(value(f,'legal_unit'))==unit(value(f,'unit')) and f.get('quantity'): f['legal_quantity']=f['quantity']
        elif value(f,'legal_unit'):
            factor=dec(f,'conversion_factor');q=dec(f,'quantity')
            if factor is not None and q is not None: f['legal_quantity']=fact(q*factor,f['conversion_factor']['location'])
            else: problem(issues,row['location'],'法定单位','不同单位缺少换算依据，法定数量留空')
        q=dec(f,'quantity');amount=dec(f,'amount')
        source_q=row.get('shipment_source_quantity')
        if amount is None and source_q is not None and dec(f,'unit_price') is not None: amount=source_q*dec(f,'unit_price')
        if q is None or q<=0: problem(issues,row['location'],'数量',f"{row['location']}：数量缺失、为零或负数，不能计算单价",action='在源文件中补正该行数量（或确认按0/赠品不计算单价）后重新生成')
        row['fx_record']=None
        if purchase_mode(f):
            target=confirmed_target(f);f['currency']=fact('USD','规格8.3目标币种','template_default')
            if target is not None: amount=target
            else:
                purchase=dec(f,'purchase_amount')
                # A source-selected purchase unit price is per the original
                # shipment unit. Never use a sales price or converted quantity.
                if purchase is None and row['direct'] and norm(value(f,'purchase_amount_scope'))=='current_shipment':
                    price=dec(f,'purchase_unit_price');original_q=row.get('shipment_source_quantity')
                    if price is not None and price>=0 and original_q is not None and original_q>=0 and row.get('shipment_source_unit'):
                        purchase=price*original_q
                        f['purchase_amount']=fact(purchase,f['purchase_unit_price']['location']+'；原出货数量×本次范围采购单价')
                valid=(purchase is not None and purchase>=0 and comparison_key('purchase_currency',value(f,'purchase_currency'))=='cny'
                    and truth(value(f,'purchase_tax_included')) and norm(value(f,'purchase_amount_scope')) in {'current_shipment','本次出货'})
                amount=None
                if valid:
                    request={'option_id':'cny_per_usd','label':'1美元＝多少人民币（R）','source_currency':'CNY','target_currency':'USD','direction':'1 USD = R CNY','minimum_exclusive':'0.05'}
                    if request not in fx_requests: fx_requests.append(request)
                    rate=number(exchange_rates.get('cny_per_usd'))
                    if rate is not None and rate>Decimal('0.05'):
                        with localcontext() as ctx:
                            ctx.prec=60; amount=purchase/Decimal('1.115')/(rate-Decimal('0.05'))
                        row['fx_record']={'source_currency':'CNY','target_currency':'USD','direction':'1 USD = R CNY',
                            'rate':rate,'divisor':rate-Decimal('0.05'),'coefficient':Decimal('1.115'),'purchase_amount':purchase,
                            'source':f['purchase_amount']['location'],'formula':'A / 1.115 / (R - 0.05)','execution_time':execution_time or run_date.isoformat()}
                    else: problem(issues,row['location'],'当次汇率','缺少本次用户填写的R（必须大于0.05），USD金额与单价留空；不取历史值',{'purchase_amount':str(purchase),'currency':value(f,'purchase_currency')})
                else: problem(issues,row['location'],'主体丙采购金额','缺本次范围、含税依据或人民币采购金额；保留原币事实，不使用整PO或销售价',{'amount':value(f,'purchase_amount'),'scope':value(f,'purchase_amount_scope'),'currency':value(f,'purchase_currency')})
        row['calculated_amount']=amount
        currency=value(f,'currency')
        if not currency: problem(issues,row['location'],'币种','币种未知，按来源独立保留，不合并金额')
        notices=ordered(d['id'] for d in context if d['role']=='notice')
        scope=value(f,'shipment_id') or row.get('assignment_source') or ('notice:'+digest(notices) if notices else row['doc_id'])
        key=(by_doc[row['doc_id']].get('material_id'),scope,value(f,'exporter_id') or value(f,'exporter') or ('1039' if is1039 else row['doc_id']),
             comparison_key('currency',currency) or row['id'],value(f,'buyer'),value(f,'consignee'),value(f,'trade_term'),value(f,'destination_country'),
             value(f,'final_destination'),value(f,'final_country'),value(f,'transport_mode'),is1039,row['unassigned'])
        groups[key].append(row)
    # Shared invoice/set amounts may only be counted once in one compatible declaration group.
    def declaration_key(row):
        f=row['fields'];brand=value(f,'customs_brand') or value(f,'brand') or ('无牌' if norm(value(f,'brand_status')) in {'无牌','unbranded','no brand'} else None)
        logo=value(f,'sub_logo') or ('无子logo' if norm(value(f,'sub_logo_status')) in {'无','无子logo','none','no logo'} else None)
        factory=value(f,'factory_id') or value(f,'factory')
        key=(factory,row.get('product_key'),brand,logo,unit(value(f,'unit')),value(f,'container'))+tuple(comparison_key(k,value(f,k)) for k in PRODUCT_FIELDS)
        scope=by_doc[row['doc_id']]['fields'].get('declaration_group_scope',{})
        declared_group=(row['direct'] and scope.get('value')=='whole_document'
                        and scope.get('provenance')=='model_interpretation' and bool(scope.get('evidence')))
        compatible=row.get('product_key') and brand is not None and logo is not None
        if declared_group and compatible:
            # Only the model's bound whole-document relation can replace a missing
            # factory grouping identity; keep all compatibility fields and source scope.
            return key+('direct_document',row['doc_id'])
        return key if factory and compatible else key+(row['id'],)
    shared_scopes=defaultdict(set)
    for group_key,members in groups.items():
        for r in members:
            if r.get('pricing_group'): shared_scopes[r['pricing_group']].add((group_key,declaration_key(r)))
    tickets=[];details=[];row_ticket={}
    pallet_basis=pallet_basis_check(documents,rows,issues)
    for sequence,(key,members) in enumerate(groups.items(),1):
        ticket_id='CD-'+digest([execution_id or run_date.isoformat(),key])[:20]
        row_ticket.update({r['location']:ticket_id for r in members})
        shared={};conflicts=set(k for r in members for k in r.get('conflicted_fields',[]))
        for field in TICKET_FIELDS:
            if field in {'seller','contract_number','contract_date','document_date','pi_number','pl_date','shipping_mark','customs_invoice_number','customs_amount','customs_currency','customs_amount_confirmed','amount_basis','amount_confirmed','purchase_amount_scope','purchase_tax_included','package_count_basis'}: continue
            if field=='packaging':
                selected=None if field in conflicts else ticket_packaging_description(members,issues,ticket_id)
                if selected:shared[field]=selected
                continue
            candidates=[r['fields'].get(field) for r in members]
            selected=resolve(candidates,issues,ticket_id,field)
            if selected: shared[field]=selected
            elif any(candidates): conflicts.add(field)
        is1039=key[-2];unassigned=key[-1]
        company=members[0]['company']
        if company.get('company_name'): shared['seller']=company['company_name']
        dates=ordered(value(r['fields'],'pl_date') for r in members)
        if len(dates)==1: shared['pl_date']=fact(dates[0],'关联PL Date','source_reference')
        elif len(dates)>1: problem(issues,ticket_id,'出货日期','同组多份PL Date不同，表头留空，对应表保留各关联日期',dates)
        invoices=ordered(value(r['fields'],'invoice_number') for r in members)
        pis=ordered(value(r['fields'],'pi_number') for r in members)
        containers=ordered(value(r['fields'],'container') for r in members)
        if is1039 and not containers:
            containers=ordered(v for r in members if not r['unassigned'] for v in r.get('notice_containers',[]))
        no_mark={'无','无牌','无子logo','none','no logo','no brand','unbranded'}
        marks=ordered(x for r in members for x in (value(r['fields'],'shipping_mark'),value(r['fields'],'brand'),value(r['fields'],'sub_logo')) if norm(x) not in no_mark)
        shared['shipping_mark']=fact('/'.join(marks),'本组PL唛头及行logo','source_reference')
        # Text check on the chosen mark only (user 2026-11-06): a line that is a column label with
        # nothing after its colon is printed on the carton as is, so it stays; ask the user to check it.
        if any(len(line.strip())>1 and line.strip().endswith((':','：')) for mark in marks for line in str(mark).splitlines()):
            shown='/'.join(' '.join(line.strip() for line in str(mark).splitlines() if line.strip()) for mark in marks)
            problem(issues,ticket_id,'唛头','唛头含没有具体值的栏目标签，已按原文照抄',None,f'请检查是否按“{shown}”输出唛头')
        invoice_candidates=[r['fields'].get('customs_invoice_number') for r in members]
        selected_invoice=resolve(invoice_candidates,issues,ticket_id,'报关发票号')
        if selected_invoice: shared['customs_invoice_number']=selected_invoice
        elif any(invoice_candidates): conflicts.add('customs_invoice_number')
        elif len(invoices)==1: shared['customs_invoice_number']=fact(invoices[0],'唯一原Invoice','source_reference')
        local_defaults=[];ticket_dates(shared,run_date,local_defaults,issues,ticket_id,conflicts)
        dg=defaultdict(list)
        for r in members: dg[declaration_key(r)].append(r)
        places=currency_precision(value(shared,'currency'),shared,issues,ticket_id);quantum=Decimal(1).scaleb(-places)
        declaration=[];fx_records=[]
        for line_no,(dkey,sources) in enumerate(dg.items(),1):
            f=sources[0]['fields'];quantity=total(dec(r['fields'],'quantity') for r in sources)
            priced=[];seen_price=set()
            for r in sources:
                pricing=r.get('pricing_group')
                if pricing and len(shared_scopes[pricing])>1:
                    priced.append(None);problem(issues,ticket_id,'共享金额','共享计价跨报关行或组，缺明确分配依据，相关金额留空',pricing);continue
                if pricing in seen_price: continue
                if pricing: seen_price.add(pricing)
                priced.append(r['calculated_amount'])
                if r['fx_record'] and r['fx_record'] not in fx_records: fx_records.append(r['fx_record'])
            amount=total(priced)
            if amount is None and all(r['direct'] for r in sources):
                contributions=[]
                for did in ordered(r['doc_id'] for r in sources):
                    local=[r for r in sources if r['doc_id']==did]
                    all_ids={r['id'] for r in rows if r['doc_id']==did}
                    part=total(r['calculated_amount'] for r in local)
                    if part is None and all_ids<={r['id'] for r in local}: part=dec(by_doc[did]['fields'],'total_amount')
                    contributions.append(part)
                amount=total(contributions)
            raw=amount
            if amount is not None: amount=amount.quantize(quantum,rounding=ROUND_HALF_UP)
            if amount is None: problem(issues,ticket_id,f'第{line_no}行金额','未知金额留空，已知金额仅作小计',notice_level='important',notice_category='amount')
            models=ordered(' / '.join(ordered([value(r['fields'],'customs_model') or value(r['fields'],'model'),value(r['fields'],'specification'),value(r['fields'],'description')])) for r in sources)
            # Line-level packaging findings are not separate user notices (the ticket level
            # reports them); they are kept so field states can mark the line values.
            line_findings=[]
            line_packaging=packaging(sources,documents,line_findings,ticket_id,rows,pallet_basis=pallet_basis)
            declaration.append({'line':line_no,'factory':value(f,'factory'),'name':value(f,'product_name') or value(f,'description') or value(f,'model'),
                'models':models,'brand':dkey[2],'sub_logo':dkey[3],'unit':unit(value(f,'unit')),'container':value(f,'container'),'quantity':quantity,
                'amount':amount,'source_amount':raw,'known_amount_subtotal':raw if raw is not None else sum((v for v in priced if v is not None),Decimal(0)),
                'unit_price':raw/quantity if raw is not None and quantity is not None and quantity>0 else None,
                'source_ids':ordered(s for r in sources for s in r['source_ids']),'sources':ordered(sr['location'] for r in sources for sr in r['source_records']),
                'fields':{k:value(f,k) for k in PRODUCT_FIELDS},'legal_quantity':total(dec(r['fields'],'legal_quantity') for r in sources),
                'second_quantity':total(dec(r['fields'],'second_quantity') for r in sources),'packaging':line_packaging,
                'packaging_review':sorted({str(i['field']) for i in line_findings if i.get('field')})})
            for r in sources:
                rf=r['fields']
                details.append({'ticket':ticket_id,'line':None if is1039 else str(line_no),'source_id':r['id'],'source':r['location'],
                    'shipping_date':value(rf,'pl_date'),'invoice':value(rf,'invoice_number'),'po':value(rf,'po_number'),'factory':value(rf,'factory'),
                    'exporter':value(shared,'exporter') or ('1039' if is1039 else None),'company_type':value(shared,'company_type'),
                    'invoice_line':'/'.join(source_business_lines(rf,'invoice_line')),'po_line':'/'.join(source_business_lines(rf,'po_line'))})
        if not is1039:
            # Spec 3.5.1 / 13.4: an identified exporter can still lack a confirmed company type.
            if value(shared,'exporter') and not value(shared,'company_type') and 'company_type' not in conflicts:
                company_source=company.get('company_name',{}).get('location') or ticket_id
                problem(issues,company_source,'报关公司类型','本组已选报关抬头，公司类型尚未确认，对应表留空',
                        action='核对该报关抬头在公司基础信息表中的类型，明确补充后重新生成',
                        notice_level='general',notice_category='supplement')
            # Declaration elements shown as 待补充: one notice per ticket naming them and their lines.
            gaps=defaultdict(list)
            for line in declaration:
                for key,label in DECLARATION_ELEMENTS:
                    if not line['fields'].get(key): gaps[label].append(line['line'])
            if gaps:
                problem(issues,ticket_id,'申报要素','报关单申报要素待补充：'+'；'.join(f'{label}（第{line_ranges(lines)}行）' for label,lines in gaps.items())+'；本次未取得可采用的字段值，未猜测填写',
                        action='核对资料及关联，或明确补充后重新生成，也可在报关单上手工填写',
                        notice_level='important' if '货源地' in gaps else 'general')
                issues[-1]['important']='货源地' in gaps
        physical=packaging(members,documents,issues,ticket_id,rows,pallet_basis=pallet_basis)
        for metric in ('net_weight','gross_weight','volume'):
            if physical[metric] is None: problem(issues,ticket_id,metric,'本组范围无完整确定总量，留空；未复制整票或共享托总值')
        physical.update(customs_count(members,physical,issues,ticket_id))
        for line in declaration:
            line['packaging']['package_count']=customs_count_value(line['packaging'],physical['count_basis_code'],
                no_cartons=physical['count_no_cartons'],all_loose=physical['count_all_loose'])
        raw_amount=total(x['source_amount'] for x in declaration);amount=raw_amount.quantize(quantum,rounding=ROUND_HALF_UP) if raw_amount is not None else None
        displayed=total(x['amount'] for x in declaration);difference=displayed-amount if displayed is not None and amount is not None else None
        if difference:
            problem(issues,ticket_id,'金额显示舍入差','逐行显示与源精度合计存在尾差，未跨商品调整',
                    {'difference':str(difference),'displayed':str(displayed),'source_total':str(amount)},
                    action='无需处理')
        units=ordered(x['unit'] for x in declaration)
        quantities={u:total(x['quantity'] for x in declaration if x['unit']==u) for u in units}
        if is1039 and any(not (r.get('packing_rows') or [r])[0].get('source_cells_complete',False) for r in members):
            problem(issues,ticket_id,'1039源行','部分源列语义尚未完整确认，仅保留已核实非联系信息和全部已绑定货物字段；本组相应字段待补充')
        related_sources={x for r in members for sr in r['source_records'] for x in (sr['location'],sr['source'])}
        ticket_issues=[i for i in issues if i['source']==ticket_id or i['source'] in related_sources]
        source_subtotals={}
        if is1039:
            subsets=defaultdict(list)
            for r in members:
                original=(r.get('packing_rows') or [r])[0]
                subsets[stable([original['source'],original['anchor'].get('sheet','PL')])].append(r)
            for source_key,subset in subsets.items():
                source_subtotals[source_key]={'packaging':packaging(subset,documents,[],ticket_id,rows,pallet_basis=pallet_basis),
                    'quantities_by_unit':{u:total(dec(r['fields'],'quantity') for r in subset if unit(value(r['fields'],'unit'))==u)
                        for u in ordered(unit(value(r['fields'],'unit')) for r in subset)}}
        tickets.append({'id':ticket_id,'sequence':sequence,'fields':shared,'company':company,'lines':declaration,'packaging':physical,'kind':'1039' if is1039 else 'four_sheets',
            'total_amount':amount,'displayed_line_amount_sum':displayed,'rounding_difference':difference,'currency_decimals':places,
            'known_amount_subtotal':sum((l['known_amount_subtotal'] for l in declaration),Decimal(0)).quantize(quantum,rounding=ROUND_HALF_UP),
            'total_quantity':quantities[units[0]] if len(units)==1 else None,'quantity_unit':units[0] if len(units)==1 else None,'quantities_by_unit':quantities,
            'source_invoices':invoices,'source_pis':pis,'containers':containers,'source_goods':members,'source_subtotals':source_subtotals,'fx_records':fx_records,'conflicted_fields':sorted(conflicts),
            'defaults':local_defaults,'unassigned':unassigned,'status':'未生成，需处理输入' if unassigned else '已生成'})
        defaults.extend({'ticket':ticket_id,**x} for x in local_defaults)
    mapping_groups=defaultdict(list)
    for r in details:
        # Missing keys are retained with their source identity rather than invented.
        mapping_groups[(r['invoice'],r['po'],r['ticket'],None if r['invoice'] and r['po'] else r['source_id'])].append(r)
    # 13.3: line numbers follow their source order. The Invoice's own rows rank
    # first; any other document carrying the same number only fills gaps.
    line_order={}
    for d in sorted(documents,key=lambda d:not document_has_role(d,'invoice')):
        sheets={}
        goods=[r for r in d['rows'] if r['kind']=='goods']
        for r in goods: sheets.setdefault(str(r.get('anchor',{}).get('sheet')),len(sheets))
        def position(r):
            row=r.get('anchor',{}).get('row')
            return (sheets[str(r.get('anchor',{}).get('sheet'))],row if isinstance(row,int) else 0)
        for r in sorted(goods,key=position):
            for field,number_key in (('invoice_line','invoice_number'),('po_line','po_number')):
                owner=value(r['fields'],number_key) or value(d['fields'],number_key)
                for x in source_business_lines(r['fields'],field): line_order.setdefault((field,owner,x),len(line_order))
    mapping=[]
    for related in mapping_groups.values():
        result=dict(related[0])
        for field in ('shipping_date','factory','invoice_line','po_line','line','source'):
            values=ordered(v for r in related for v in (text(r[field]).split('/') if field in {'invoice_line','po_line','line'} else [r[field]]))
            if field in {'invoice_line','po_line'}:
                owner=result['invoice' if field=='invoice_line' else 'po']
                values.sort(key=lambda x:line_order.get((field,owner,x),len(line_order)))
            result[field]='/'.join(values)
        mapping.append(result)
    type_groups=defaultdict(list)
    for r in mapping:
        missing=[label for key,label in (('invoice','Invoice号'),('po','采购订单号')) if not r[key]]
        if missing:
            problem(issues,r['source'],'对应表匹配键','缺少'+ '、'.join(missing)+'；仅保留已确认的部分关联，不能作为完整Invoice＋PO匹配键',
                {'invoice':r['invoice'],'po':r['po'],'group_id':r['ticket'],'missing_fields':missing},
                action='确认或补充来源中的匹配键；现有记录仍可确认保存，不自动拆单或复制其他订单号',
                notice_level='general',notice_category='identity')
            issues[-1].update(kind='missing',important=False)
        if r['invoice'] and r['po']: type_groups[(r['invoice'],r['po'])].append(r)
    for (invoice,po),related in type_groups.items():
        types=ordered(r['company_type'] for r in related)
        if len(types)>1:
            problem(issues,' / '.join(ordered(r['source'] for r in related)),'多报关公司类型',
                '同一Invoice＋PO对应多个报关公司类型，全部关联已输出；请人工判断处理，不自动拆PO或分摊采购成本',
                {'invoice':invoice,'po':po,'companies':ordered(r['exporter'] for r in related),'types':types,'groups':ordered(r['ticket'] for r in related),
                 'invoice_lines':ordered(r['invoice_line'] for r in related),'po_lines':ordered(r['po_line'] for r in related)},
                action='按实际业务人工处理；本次仍可确认保存',notice_level='important',notice_category='identity')
            issues[-1]['important']=True
    # Ticket-header findings (From, PL Date, trade term, ports, parties) are one
    # decision per ticket: raised once per goods row, only the first is kept.
    seen=set();kept=[]
    for issue in issues:
        ticket=row_ticket.get(issue['source'])
        if ticket is not None and issue['field'] in TICKET_NOTICE_FIELDS:
            mark=(ticket,issue['field'],issue['reason'],stable(issue.get('values')))
            if mark in seen: continue
            seen.add(mark)
        kept.append(issue)
    issues[:]=kept
    return {'tickets':tickets,'mapping':mapping,'mapping_details':details,'mapping_pending':[], 'issues':issues,'defaults':defaults,'exchange_requirements':fx_requests,
        'source_rows':[{'id':r['id'],'source_ids':r['source_ids'],'location':r['location']} for r in rows]}
