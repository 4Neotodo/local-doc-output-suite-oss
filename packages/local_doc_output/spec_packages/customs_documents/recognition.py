"""文档语义由模型选择；Excel 数值由原单元格独立回读取值。"""
from __future__ import annotations

import copy
import datetime as dt
import io
import json
import math
import re
import time
import unicodedata
from collections import defaultdict
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import load_workbook
from local_doc_output.ai_structuring import AITextRequest, StructuredResultError, structure_business_input
from local_doc_output.source_materials import AITextMaterial, AIImageMaterial, workbook_cell_facts
from local_doc_output.phase_b.errors import request_diagnostic_context, exception_chain
from local_doc_output.extraction.merged_view import MERGED_VIEW_PROMPT_NOTE, expand_merged_cells, merged_anchor_map
from local_doc_output.extraction.completeness import (CoverageDeclarations, header_text_above, parse_coverage_declarations,
    uncovered_by_column, worksheet_row_cells)
from local_doc_output.extraction.reask import (KIND_FIRST_PASS, KIND_REASK, KIND_REVIEW, DegradationController, WaitPolicy,
    call_mode_context, current_call_mode, run_targeted_reask)
import os
from .notice_adapter import default_notice_level

SCHEMA = 'customs-source:v6'
ROLES = {'invoice', 'invoice_packing', 'purchase_order', 'packing', 'direct_supply', 'notice', 'shipping_order', 'product_master', 'company_master', 'supplement', 'irrelevant'}
ROW_KINDS = {'goods','package','total','header','note','mapping','correction'}
GOODS_ROLES = {'invoice','invoice_packing','packing','direct_supply'}
# A goods row carries a brand judgement when any of these is present.
CUSTOMS_COUNT_BASES = {'cartons','pallets','outer_packages','source_count','unknown'}
CUSTOMS_COUNT_CONDITIONS = {'explicit_customs_instruction','no_cartons','unresolved'}
PACKAGING_METRICS = {'cartons','pallets','pallet_cartons','loose_cartons','net_weight','gross_weight','volume','per_carton_net','per_carton_gross','pallet_tare','customs_package_count'}
NUMERIC = {'quantity','customs_quantity','total_quantity','unit_price','amount','total_amount','net_weight','gross_weight','volume',
    'cartons','loose_cartons','pallet_cartons','pallets','per_carton_net','per_carton_gross','customs_package_count',
    'pallet_tare','legal_quantity','second_quantity','conversion_factor','purchase_amount','purchase_unit_price','customs_amount','currency_decimals','balance_due','deposit_amount'}


def text(value):
    return '' if value is None else str(value)


def norm(value):
    return ' '.join(unicodedata.normalize('NFKC',text(value)).split()).casefold()


def customs_count_decision(item):
    """Only an evidenced model choice authorizes a 9.1 exception.

    Source package_count_basis is deliberately not an input. Its free text
    describes the original packaging, not the purpose of a customs count.
    """
    if not isinstance(item,dict):return 'unknown'
    basis=item.get('value');condition=item.get('condition')
    if (not isinstance(basis,str) or basis not in CUSTOMS_COUNT_BASES
        or not isinstance(condition,str) or condition not in CUSTOMS_COUNT_CONDITIONS
        or item.get('provenance') not in {'model_interpretation','confirmed_supplement'}
        or not item.get('reason') or not item.get('evidence')):return 'unknown'
    if (basis=='unknown')!=(condition=='unresolved') or condition=='no_cartons' and basis=='cartons':return 'unknown'
    return basis


def no_cartons_selected(fields,header=None):
    choice=fields.get('customs_count_basis') or (header or {}).get('customs_count_basis')
    return (customs_count_decision(choice)!='unknown' and choice.get('condition')=='no_cartons'
        and number(fields.get('cartons',{}).get('value')) in (None,Decimal(0)))


def number(value):
    if value is None or value == '': return None
    if isinstance(value,(bool,float)): raise ValueError('数字必须为原始十进制文字')
    try: result=Decimal(str(value).replace(',','').strip())
    except InvalidOperation as exc: raise ValueError('不是十进制数字') from exc
    if not result.is_finite(): raise ValueError('数值不是有限数')
    return result


def excel_numeric(raw):
    """Excel数值的同一binary64最短十进制表示；原XML值另存，不处理文本编号。"""
    value=number(raw)
    if value is None: return value
    binary=float(value)
    if not math.isfinite(binary) or (binary==0 and value!=0):return value
    short=Decimal(str(binary))
    if len(short.as_tuple().digits)<len(value.as_tuple().digits) and float(short)==binary:return short
    return value

def source_numeric_text(candidate,original):
    token=text(candidate).strip();raw=text(original)
    if not token or not re.search(r'(?<![\d.,+\-])'+re.escape(token)+r'(?![\d.,])',raw):
        raise ValueError('数字必须为原格完整数字，不得截取数字片段')
    # The model chooses the complete token; this regex only validates its
    # source boundary. Never search the cell for a plausible business number.
    if ',' in token and not re.fullmatch(r'[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?',token):
        raise ValueError('数字分隔格式未确定，不能猜测十进制口径')
    return number(token)

class RecognitionFailure(ValueError):
    """Only program-defined codes/paths and content counts; no provider payload."""
    def __init__(self,code,path='$',**metadata):
        self.diagnostic={'code':code,'path':path,**metadata}
        super().__init__(code+' at '+path)


def failure_diagnostic(error):
    original=error
    seen=set()
    for _ in range(8):
        if error is None or id(error) in seen: break
        seen.add(id(error))
        if isinstance(error,RecognitionFailure): return dict(error.diagnostic)
        error=error.__cause__ or error.__context__
    return {'code':'RECOGNITION_FAILED','path':'$','exception_chain':exception_chain(original)}


def require_structure(condition,path,**metadata):
    if not condition: raise RecognitionFailure('INVALID_STRUCTURE',path,**metadata)


def evidence_shape(item):
    """Only schema shape, never a rejected value, sheet name or provider text."""
    result={'item_type':type(item).__name__}
    if not isinstance(item,dict):return result
    result.update(value_present='value' in item,ref_present='ref' in item,
                  unexpected_key_count=len(set(item)-{'value','ref','measurement'}))
    if 'value' in item:
        result.update(value_type=type(item['value']).__name__,value_empty=item['value'] is None or item['value']=='')
    ref=item.get('ref');result['reference_type']=type(ref).__name__
    if isinstance(ref,dict):
        result.update(reference_empty=not ref,reference_keys=sorted(set(ref)&{'sheet','cell','cells','page','region'}),
                      unexpected_reference_key_count=len(set(ref)-{'sheet','cell','cells','page','region'}))
        for key in ('cell','cells','page','region'):
            if key in ref:result[key+'_type']=type(ref[key]).__name__
        if isinstance(ref.get('cells'),list):
            result['cells_count']=len(ref['cells'])
            result['reference_member_types']=sorted({type(x).__name__ for x in ref['cells']})
    return result


def document_has_role(document,role):
    return document['role']==role or document['role']=='invoice_packing' and role in {'invoice','packing'}


def uses_1039(fields):
    # output_mode is independent of the pricing mode. Previously recorded
    # mode=1039 is the same declared output choice, never a company-name guess.
    selected=fields.get('output_mode',{}).get('value')
    return norm(selected)=='1039' if selected else norm(fields.get('mode',{}).get('value'))=='1039'


def assignment_uses_1039(assignment):
    return assignment.get('output_mode',assignment.get('mode'))=='1039'


def supplement_scope(relations, correction_id):
    scopes={frozenset(link.get('target_rows',[])) for link in relations.get('supplement_links',[])
            if link.get('correction_row')==correction_id and link.get('basis')}
    return next(iter(scopes)) if len(scopes)==1 and all(scopes) else None


def invoice_source_ids(documents, relations):
    """Exchange rows are virtual invoice facts, not a second physical invoice owner.

    A model-confirmed external invoice scope replaces only that virtual identity;
    multiple external scopes are still checked by the ordinary ownership guard.
    §3.1：带单价金额的最终装箱单与独立Invoice并存时同样处理，已确认对应的货物行以独立Invoice计价，
    两边金额是否一致仍由prepare_rows核对。
    """
    rows={r['id']:d for d in documents for r in d['rows'] if r['kind']=='goods'}
    invoices={rid for rid,d in rows.items() if document_has_role(d,'invoice')}
    external={rid for edge in relations.get('packing_links',[])
        if edge.get('identity_status')=='confirmed' and edge.get('basis')
        and edge.get('invoice_row') in invoices
        and not str(rows[edge['invoice_row']]['id']).startswith('exchange:')
        for rid in edge.get('packing_rows',[])
        if rid in rows and (str(rows[rid]['id']).startswith('exchange:')
            or rows[rid]['role']=='invoice_packing' and rows[edge['invoice_row']]['role']=='invoice')}
    return invoices-external


def evidence_context(value):
    """Request-only deduplication of identical evidence, never semantic merging.

    Definitions retain every value, reference and member. Responses still use
    the existing literal source/relationship contract, not context references.
    """
    counts={};objects={}
    def token(node):
        if not isinstance(node,(dict,list,str)):return None
        encoded=json.dumps(node,ensure_ascii=False,sort_keys=True,separators=(',',':'))
        return encoded if len(encoded)>=(48 if isinstance(node,str) else 120) else None
    def collect(node):
        key=token(node)
        if key is not None:counts[key]=counts.get(key,0)+1;objects[key]=node
        if isinstance(node,dict):
            for item in node.values():collect(item)
        elif isinstance(node,list):
            for item in node:collect(item)
    collect(value)
    repeated={key for key,n in counts.items() if n>1}
    if not repeated:return value
    indexes={};definitions=[]
    def pack(node):
        key=token(node)
        if key in repeated:
            if key not in indexes:
                indexes[key]=len(definitions);definitions.append(objects[key])
            # Flat, literal definitions: no recursive aliases or lost members.
            return {'context_ref':indexes[key]}
        if isinstance(node,dict):
            return {key:pack(item) for key,item in node.items()}
        if isinstance(node,list):return [pack(item) for item in node]
        return node
    data=pack(value);packed={'shared_evidence':definitions,'data':data}
    return packed if len(json.dumps(packed,ensure_ascii=False))<len(json.dumps(value,ensure_ascii=False)) else value


def compact_source_content(content):
    """Remove redundant serializer framing only; retain every cell and extent.

    The source contract uses actual sheet/cell/row refs, not serializer tokens.
    This is the same neutral framing reduction used by the BL package.
    """
    return '\n'.join(line for line in content.splitlines()
        if line not in {'SOURCE_ROW_BEGIN','SOURCE_ROW_END'} and not line.startswith('SOURCE_ROW_TOKEN '))


def _flag(name,default=True):
    value=os.environ.get(name)
    return default if value is None else value.strip() not in {'0','false','off','no'}


def merged_view_enabled():
    """P1 合并单元格展开视图；LDOS_CUSTOMS_MERGED_VIEW=0 关闭，仅供评测对照。"""
    return _flag('LDOS_CUSTOMS_MERGED_VIEW')


def cell_guard_enabled():
    """P1 格级完整性守卫（货物行原格覆盖）；LDOS_CUSTOMS_CELL_GUARD=0 关闭，仅供评测对照。"""
    return _flag('LDOS_CUSTOMS_CELL_GUARD')


COVERAGE_NOTE=('\n货物行原格覆盖：程序会检查每条goods行（含合并区域继承的格）的每个非空原格，是被某个字段或解释证据引用，'
    '还是你声明与本次报关输出无关。整列都与报关输出无关时（如序号、内部流水号），在该文档给'
    '"ignored_columns":[{"sheet":"实际表","columns":["A"],"reason":"为何与报关输出无关"}]；只是个别格无关可用"cells"代替"columns"。'
    '规格、型号、料厚、表面处理、柜号等报关需要的文字不能声明为无关，要写进对应字段。')


def recognition_notes(extractors):
    """按本批资料实际情况追加的固定说明：有展开记录才说明展开格式；守卫开启才说明覆盖声明。"""
    notes=''
    if any((getattr(x,'merged_view',None) or {}).get('records_added') for x in extractors):notes+='\n'+MERGED_VIEW_PROMPT_NOTE
    if cell_guard_enabled() and any(getattr(x,'book',None) is not None for x in extractors):notes+=COVERAGE_NOTE
    return notes


CELL_GUARD_CODE='SOURCE_CELLS_NOT_COVERED'
# Header names of the upstream (BL) per-row columns on a final PL (spec 3.2, exchange contract C1).
UPSTREAM_HEADERS={'brand':frozenset({'品牌','品牌状态','品牌名称'}),'package':frozenset({'包装组','包装组ID'})}

# v1.2: SO, entry slips and booking confirmations may sit in their own optional input,
# shared by both routes; such a document may serve a ticket from another entry.
SHIPPING_ENTRY='shipping_documents'


def entry_context(document,material):
    """A context document serves a ticket of `material`: same entry, or a shipping
    document from the shared shipping-documents entry."""
    return document.get('material_id')==material or (document.get('role')=='shipping_order' and document.get('material_id')==SHIPPING_ENTRY)


WAIT_SECONDS=540.0
DEGRADED_WAIT_SECONDS=300.0


def review_wait_policy():
    """Wait caps per call class (route v1.1 §6.9), per physical request: one request may
    wait this long for its complete answer; a configured fallback model gets its own wait.

    Basis (R9, 2026-11-07, deepseek-v4.1-flash): the longest successful call took 445 s
    (F901 review, 49k output tokens at ~111 tok/s); two primary reviews were cut by the
    service at ~601 s and rescued by the fallback in ~190–210 s. 540 s leaves about 20%
    over the longest success and ends before the service's cut, so the wait is ours and
    counts toward degradation. Degraded reviews run at low effort (~140 tok/s in R9), so
    300 s covers about 40k output tokens, most R9 review answers. After two review/re-ask
    timeouts in one run the remaining reviews degrade; a further timeout stops reviewing.
    Environment overrides (seconds; 0 = Provider default) exist for evaluation only."""
    def seconds(name,default):
        value=os.environ.get(name)
        if value is None:return default
        try:number=float(value)
        except ValueError:return default
        return number if number>0 else None
    wait=seconds('LDOS_CUSTOMS_WAIT_SECONDS',WAIT_SECONDS)
    return WaitPolicy(first_pass_seconds=wait,review_seconds=seconds('LDOS_CUSTOMS_REVIEW_WAIT_SECONDS',wait),
        reask_seconds=seconds('LDOS_CUSTOMS_REASK_WAIT_SECONDS',wait),other_seconds=wait,
        degraded_seconds=seconds('LDOS_CUSTOMS_DEGRADED_WAIT_SECONDS',DEGRADED_WAIT_SECONDS) or DEGRADED_WAIT_SECONDS)


# Waits scale with the material sent (run2, 2026-11-09, deepseek-v4.1-flash): successful
# first passes took 5.4–6 ms per input character (107: 38 s for 7.0k; E901: 218 s for
# 40.8k). Three times that, at least 180 s, at most the call class's cap; a small case no
# longer waits 540 s for an answer that normally comes in under a minute.
# Since P1 leftovers (2026-11-09) every call class scales the same way on what it sends
# beyond the fixed instructions: completeness re-asks resend the material (run3: up to
# 7.3 ms/char), reviews add the previous answer and open findings (run3: 0.1–3.2 ms/char),
# relations send the bound facts (run3: 0.3–0.6 ms/char). 107 run3's re-ask had waited
# 540 + 270 s on a 7.2k-character material; it now waits 180 s. Degraded reviews keep 300 s.
FIRST_PASS_SECONDS_PER_CHARACTER=0.018
FIRST_PASS_MIN_SECONDS=180.0
SECONDS_PER_SENT_CHARACTER=FIRST_PASS_SECONDS_PER_CHARACTER
MIN_WAIT_SECONDS=FIRST_PASS_MIN_SECONDS
# Reviews answer a short list of open items; high effort spent 20–55k mostly reasoning
# tokens per review (200–500 s) in run2. Low effort with thinking on keeps a reasoning pass
# at less cost (the kernel offers low, high and max only); degraded reviews also turn it off.
REVIEW_EFFORT='low'


def apply_call_mode(effort,thinking,input_characters=None):
    """The package's own effort choice adjusted by the current call mode (degraded reviews:
    low effort, thinking off) and that call class's per-request wait cap. Any call that
    states how many characters it sends (first pass, re-ask, review, relations) waits in
    proportion to them, never beyond the class cap; degraded calls keep their own cap."""
    mode=current_call_mode()
    if mode is None:return effort,thinking,None
    effort,thinking=mode.apply(effort,thinking)
    cap=float(mode.wait_seconds) if mode.wait_seconds else None
    if cap is not None and not mode.degraded and input_characters:
        cap=min(cap,max(MIN_WAIT_SECONDS,float(input_characters)*SECONDS_PER_SENT_CHARACTER))
    return effort,thinking,cap


def scoped_review_notices(payloads):
    """Located check/guard notices still open in bound payloads: code, row IDs, document IDs."""
    found=[]
    for payload in (payloads or {}).values():
        if not isinstance(payload,dict):continue
        for issue in payload.get('issues',[]):
            scope=issue.get('source_review_scope') if isinstance(issue,dict) else None
            if not isinstance(scope,dict) or issue.get('kind')=='info':continue
            code=issue.get('source_review_code') or (issue.get('diagnostic') or {}).get('code') or 'review'
            found.append({'code':str(code),'rows':sorted(set(scope.get('rows',[]))),'documents':sorted(set(scope.get('documents',[])))})
    return found


def guard_hit_records(first,final):
    """First-pass hits, each marked resolved when no final notice of the same code covers its rows/documents."""
    still={(h['code'],x) for h in final for x in h['rows']+['doc:'+d for d in h['documents']]}
    records=[];seen=set()
    for hit in first:
        key=json.dumps(hit,ensure_ascii=False,sort_keys=True)
        if key in seen:continue
        seen.add(key)
        targets=hit['rows']+['doc:'+d for d in hit['documents']]
        records.append({**hit,'resolved':not any((hit['code'],x) in still for x in targets)})
    return records


def pallet_carton_conflicts(document):
    """Contradictory LLM-selected scopes; never infer packaging from blanks."""
    rows=[r for r in document['rows'] if r['kind']=='goods'];pallet_members=set()
    anchors=lambda items:{(a.get('sheet'),a.get('row')) for a in items}
    for row in rows:
        group=row.get('package_group',{})
        if group.get('pallet_count') and group.get('provenance')=='model_interpretation':
            pallet_members.update(anchors(group.get('coverage_anchors',[])))
        for key,item in row['fields'].items():
            m=item.get('measurement',{})
            if not m.get('evidence') or not (m.get('basis')=='per_pallet' or key=='pallets' and (number(item.get('value')) or 0)>0):continue
            if m.get('scope')=='row':pallet_members.update(anchors([row['anchor']]))
            elif m.get('scope')=='package':pallet_members.update(anchors(m.get('coverage_anchors',[])))
    def kind(r): return (r['fields'].get('carton_kind') or document['fields'].get('carton_kind') or {}).get('value')
    def member(r): return (r.get('anchor',{}).get('sheet'),r.get('anchor',{}).get('row')) in pallet_members
    # Loose inside a confirmed pallet scope, or pallet outside every confirmed
    # pallet scope of a PL that does state pallet scopes, cannot both hold.
    return {r['id'] for r in rows if r.get('id') and (member(r) and kind(r)=='loose'
        or pallet_members and not member(r) and kind(r)=='pallet')}


def source_issues(items,source):
    """Model-classified information is separate from unresolved business facts."""
    from .notice_adapter import default_notice_level
    require_structure(isinstance(items,list),'$.issues')
    result=[]
    for i,item in enumerate(items):
        if isinstance(item,str):
            # Legacy untyped explanations are not silently declared resolved.
            result.append({'source':source,'field':'识别说明','reason':item,'action':'结合定位核对','kind':'uncertain','important':True,'legacy_untyped':True})
            continue
        path=f'$.issues[{i}]'
        require_structure(isinstance(item,dict) and item.get('kind') in {'info','missing','conflict','uncertain'}
            and isinstance(item.get('reason'),str) and bool(item['reason'].strip())
            and isinstance(item.get('field'),str) and bool(item['field'].strip()),path)
        information=item['kind']=='info'
        level='explanation' if information else default_notice_level(item['field'],'important')
        # 提示重要程度沿用既有缺项分级，不校验模型说明标志的表达格式。
        require_structure(item.get('scope','source') in {'source','batch'},path+'.scope')
        result.append({'source':source,'field':item['field'],'reason':item['reason'],
            'action':text(item.get('action')),'kind':item['kind'],'important':level=='important',
            'scope':item.get('scope','source'),
            'notice_level':level,
            'notice_category':'recognition',**({'review':copy.deepcopy(item['review'])} if item.get('review') else {})})
        if item.get('legacy_untyped'):result[-1]['legacy_untyped']=True
    return result


def buyer_address_policy(issues,documents,context_issues=(),*,relations=None):
    """Apply the user's ordinary-contact policy to a model-declared absence.

    Keep the original missing fact and its identity. A supplied importance flag is
    not authority: an original Invoice buyer and an actually absent address
    selection are required. Neither prose nor another party supplies a value.
    """
    result=[]
    # Only the existing, model-selected and validated packing edges can extend
    # this policy to a separate PL. Do not match source names or party labels.
    invoice_policies=[]
    if relations:
        invoice_policies=buyer_address_policy([*issues,*context_issues],documents)
    row_index={r['id']:(d,r) for d in documents for r in d['rows']}
    for issue in issues:
        prior=issue.get('draft_policy',{})
        if prior.get('rule')=='ordinary_buyer_address':
            issue={**issue,'important':True,'action':prior['original_action']}
            issue.pop('draft_policy')  # recheck against final bound conflicts, not a sticky exemption
        result.append(issue)
        if issue.get('kind')!='missing' or issue.get('field')!='buyer_address' or issue.get('diagnostic'):continue
        source=issue.get('source_sha256')
        own=[d for d in documents if d.get('raw_sha256')==source] if source else (
            list(documents) if issue.get('scope')=='batch' else [d for d in documents if d.get('source')==issue.get('source')])
        invoices=[d for d in own if document_has_role(d,'invoice') and any(r['kind']=='goods' for r in d['rows'])]
        linked_proof=[]
        if not invoices and relations:
            packing=[d for d in own if d['role']=='packing' and any(r['kind']=='goods' for r in d['rows'])]
            if not packing or any(d['role'] not in {'packing','invoice','invoice_packing'}
                and any('buyer_address' in t['fields'] for t in [d,*d['rows']]) for d in own):continue
            qualified=True;customers=set();linked_documents={}
            for doc in packing:
                for row in (r for r in doc['rows'] if r['kind']=='goods'):
                    owners={}
                    for n,edge in enumerate(relations.get('packing_links',[])):
                        if edge.get('identity_status')=='confirmed' and edge.get('basis') and row['id'] in edge.get('packing_rows',[]):
                            owners.setdefault(edge.get('invoice_row'),[]).append(n)
                    if len(owners)!=1 or next(iter(owners)) not in row_index:qualified=False;break
                    iid=next(iter(owners));inv,good=row_index[iid]
                    if not document_has_role(inv,'invoice') or good['kind']!='goods' or inv.get('material_id')!=doc.get('material_id'):
                        qualified=False;break
                    inf={**inv['fields'],**good['fields']};plf={**doc['fields'],**row['fields']}
                    buyer=inf.get('buyer',{})
                    policy=[i for i in invoice_policies if i.get('draft_policy',{}).get('rule')=='ordinary_buyer_address'
                        and inv['id'] in i['draft_policy']['documents'] and i.get('scope')!='batch']
                    if not policy or not buyer.get('value') or not buyer.get('location') or buyer.get('provenance') not in {'source','visual_source','recalculated_formula'} \
                        or inf.get('buyer_address',{}).get('value') or plf.get('buyer_address',{}).get('value') \
                        or any(plf.get(k,{}).get('value') and inf.get(k,{}).get('value')
                            and norm(plf[k]['value'])!=norm(inf[k]['value']) for k in ('buyer','invoice_number')):
                        qualified=False;break
                    customers.add(norm(buyer['value']));linked_documents[inv['id']]=inv
                    linked_proof.append({'packing_document':doc['id'],'packing_row':row['id'],
                        'invoice_document':inv['id'],'invoice_row':iid,
                        'relations':[{'collection':'packing_links','index':n} for n in owners[iid]],
                        'invoice_missing_issues':[{'source':i.get('source_sha256'),'issue':i.get('source_issue_index')} for i in policy]})
                if not qualified:break
            if not qualified or len(customers)!=1:continue
            invoices=list(linked_documents.values())
        if not invoices:continue
        # An unscoped issue from a multi-role source cannot reclassify another
        # role's buyer_address. Keep that ambiguity for the existing review.
        if not linked_proof and any(not document_has_role(d,'invoice') and any('buyer_address' in t['fields'] for t in [d,*d['rows']]) for d in own):continue
        hashes={d.get('raw_sha256') for d in [*own,*invoices]};names={d.get('source') for d in [*own,*invoices]}
        def related(other):
            if other.get('scope')=='batch' or other.get('source_sha256') in hashes-{None} or other.get('source') in names:return True
            # Existing consumer resolve() retains conflicting bound facts. Its
            # ticket ID is not a file name; use those original fact locations.
            values=other.get('values')
            return isinstance(values,list) and any(isinstance(v,dict) and isinstance(v.get('location'),str)
                and any(name and v['location'].startswith(name+' / ') for name in names) for v in values)
        if any(related(i) and i.get('field') in {'buyer','buyer_address'} and i.get('kind')!='info'
            and not (i.get('kind')=='missing' and i.get('field')=='buyer_address') for i in [*issues,*context_issues]):continue
        evidence=[];missing_documents=[];qualified=True
        for doc in invoices:
            for row in (r for r in doc['rows'] if r['kind']=='goods'):
                buyer=row['fields'].get('buyer') or doc['fields'].get('buyer') or {}
                if not buyer.get('value') or not buyer.get('location') or buyer.get('provenance') not in {'source','visual_source','recalculated_formula'}:
                    qualified=False;break
                if (row['fields'].get('buyer_address') or doc['fields'].get('buyer_address') or {}).get('value'):continue
                ref={'document':doc['id'],'row':row['id'] if row['fields'].get('buyer') else None,
                    'field':'buyer','location':buyer['location']}
                if ref not in evidence:evidence.append(ref)
                if doc['id'] not in missing_documents:missing_documents.append(doc['id'])
            if not qualified:break
        if not qualified or not evidence:continue
        result[-1]={**issue,'important':False,'notice_level':'general','notice_category':'supplement',
            'action':'买方地址按普通联系信息留空提示，其他字段继续；有明确原件时可补充，不借其他主体地址',
            'draft_policy':{'rule':'ordinary_buyer_address','documents':missing_documents,'buyer_evidence':evidence,
                'original_action':issue.get('action',''),**({'linked_packing_evidence':linked_proof} if linked_proof else {})}}
    return result


def measurement_count(document,row,key,measurement):
    """Consume a count only in the same LLM-declared physical extent.

    A member need not repeat a shared observation. Neither equal dimensions
    nor row order establishes that extent; conflicting observations stay empty.
    """
    scope=measurement.get('scope');anchors=lambda m:{(a.get('sheet'),a.get('row')) for a in m.get('coverage_anchors',[])}
    goods=[r for r in document['rows'] if r['kind']=='goods']
    own=(row.get('anchor',{}).get('sheet'),row.get('anchor',{}).get('row'))
    physical=anchors(measurement) if scope=='package' else {own} if scope=='row' else set()
    peers=[row]
    if scope=='package':
        peers=[r for r in goods if (r['anchor'].get('sheet'),r['anchor'].get('row')) in physical]
        ids={r['fields'].get('package_id',{}).get('value') for r in peers}
        containers={r['fields'].get('container',{}).get('value') for r in peers}-{None,''}
        groups=[r.get('package_group',{}) for r in peers]
        shared=bool(groups) and all(g.get('provenance')=='model_interpretation' and g.get('evidence') and g.get('identity')
            and g['identity']==groups[0].get('identity') and anchors(g)==physical for g in groups)
        if shared:
            from openpyxl.utils.cell import range_boundaries
            group=groups[0]
            try:
                _,top,_,bottom=range_boundaries(group['range']);sheet=group['identity'][1]
                actual={(r['anchor'].get('sheet'),r['anchor'].get('row')) for r in goods
                    if r['anchor'].get('sheet')==sheet and type(r['anchor'].get('row')) is int and top<=r['anchor']['row']<=bottom}
                shared=actual==physical
            except (KeyError,ValueError,TypeError,IndexError):shared=False
        if own not in physical or len(peers)!=len(physical) or len(physical)!=len(measurement.get('coverage_anchors',[])) \
                or len(containers)>1 or len(ids-{None,''})>1 or not (len(ids)==1 and not ids&{None,''} or shared):
            return {'value':None,'evidence':[],'conflict':False}
    elif scope=='document':peers=[document]
    elif scope!='row':return {'value':None,'evidence':[],'conflict':False}
    observations=[]
    for peer in peers:
        item=peer['fields'].get(key,{});m=item.get('measurement',{})
        if m.get('basis')=='total' and m.get('scope')==scope and anchors(m)==anchors(measurement) and m.get('evidence'):
            count=number(item.get('value'))
            if count is not None:observations.append((count,item))
        group=peer.get('package_group',{})
        if key=='pallets' and physical and anchors(group)==physical and group.get('provenance')=='model_interpretation' and group.get('evidence'):
            count=number(group.get('pallet_count'))
            if count is not None:observations.append((count,group))
    values={v for v,_ in observations}
    return {'value':next(iter(values)) if len(values)==1 else None,'evidence':[x for _,x in observations],'conflict':len(values)>1}


def wrap_bare_refs(value):
    """Format only: a field given as a bare location {"sheet","cell"|"cells"} gets the
    "ref" wrapper it lacks. Values and locations are untouched; returns how many were wrapped."""
    location=('sheet','cell','cells');count=0
    def fix(fields):
        nonlocal count
        if not isinstance(fields,dict):return
        for key,item in list(fields.items()):
            if isinstance(item,dict) and 'ref' not in item and ({'cell','cells'} & item.keys()):
                fields[key]={**{k:v for k,v in item.items() if k not in location},'ref':{k:item[k] for k in location if k in item}}
                count+=1
    documents=value.get('documents') if isinstance(value,dict) else None
    for doc in documents if isinstance(documents,list) else []:
        if not isinstance(doc,dict):continue
        fix(doc.get('fields'))
        for row in doc.get('rows') if isinstance(doc.get('rows'),list) else []:
            if isinstance(row,dict):fix(row.get('fields'))
    return count


def strict_json(response):
    # Same JSON boundary as InvoicePL.parse_ai_response; customs schema stays local.
    content=response.content.strip()
    fenced=re.fullmatch(r"```(?:json)?\s*\n(.*?)\n```",content,flags=re.DOTALL|re.IGNORECASE)
    if fenced: content=fenced.group(1).strip()
    def unique_object(pairs):
        result={}
        for key,value in pairs:
            if key in result: raise RecognitionFailure('INVALID_JSON',reason='duplicate_member')
            result[key]=value
        return result
    def reject_constant(_value):
        raise RecognitionFailure('INVALID_JSON',reason='non_finite_number')
    try:
        data=json.loads(content,parse_float=str,object_pairs_hook=unique_object,parse_constant=reject_constant)
    except json.JSONDecodeError as exc:
        raise RecognitionFailure('INVALID_JSON',position=exc.pos,line=exc.lineno,column=exc.colno,json_error=exc.msg) from exc
    except RecursionError as exc:
        raise RecognitionFailure('INVALID_JSON',reason='excessive_nesting') from exc
    require_structure(isinstance(data,dict),'$')
    return data


class Extractor:
    def __init__(self, snapshot, descriptor):
        self.descriptor=descriptor
        self.snapshot=snapshot
        parts=snapshot.content_view.parts
        error_code=getattr(snapshot.content_view,'error_code',None)
        if error_code or not parts:
            code=error_code if error_code in {'UNREADABLE_MATERIAL','MATERIAL_TYPE_UNSUPPORTED','MATERIAL_ADAPTER_UNAVAILABLE'} else 'CONTENT_UNAVAILABLE'
            raise RecognitionFailure('CONTENT_VIEW_FAILED',error_code=code,parts_count=len(parts),
                text_parts=sum(p.text is not None for p in parts),image_parts=sum(p.binary is not None for p in parts),
                editable_workbook_present=getattr(snapshot.content_view,'editable_workbook',None) is not None)
        images=tuple(AIImageMaterial(snapshot.source_name,snapshot.sha256,p.media_type,p.binary,p.worksheet_name,p.page_number or p.index+1) for p in parts if p.binary is not None)
        self.material=AITextMaterial(snapshot.source_name,'\n\n'.join(p.text for p in parts if p.text is not None),images)
        self.diagnostics={'logical_requests':0,'structure_repairs':0,'visual_service_calls':0,'visual_images':len(images)}
        self.book=None
        self.facts={}
        self.issues=[]
        if snapshot.media_type in {'application/vnd.ms-excel','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}:
            original=AITextMaterial(snapshot.source_name,'\n\n'.join(p.text for p in parts if p.text is not None and p.kind!='formula_results'),images)
            self.facts=workbook_cell_facts(original)
            editable=getattr(snapshot.content_view,'editable_workbook',None)
            self.book=load_workbook(io.BytesIO(editable) if editable is not None else snapshot.snapshot_path,data_only=False)
            compact=compact_source_content(self.material.content)
            # P1 合并单元格展开视图：只改送给模型的内容；单元格事实与证据仍绑定原格。
            # 无交换表的既有路线仍取展开前的字数；带交换表时按实际发送的资料正文判路。
            self.base_content_chars=len(compact)
            if merged_view_enabled():
                compact,stats=expand_merged_cells(compact)
                self.merged_view=stats.to_dict();self.diagnostics['merged_view']=self.merged_view
            self.material=AITextMaterial(self.material.source_name,compact,images)
        self.coverage={}
        self.unresolved_formula_fields=set()

    def source_rows(self):
        # 仅列中性非空行身份；货物语义及排除理由仍由模型识别。
        if not hasattr(self,'_source_row_inventory'):
            self._source_row_inventory={(ws.title,cells[0].row) for ws in self.book for cells in ws.iter_rows()
                if any(c.value is not None and str(c.value).strip() for c in cells)} if self.book is not None else set()
        return self._source_row_inventory

    def reject(self,error,path,field='来源结构'):
        """Quarantine one invalid part and continue inspecting independent parts."""
        diagnostic=failure_diagnostic(error)
        if diagnostic.get('path','$')=='$':diagnostic['path']=path
        self.issues.append({'source':self.snapshot.source_name,'field':field,
            'reason':'此处结构或来源未通过校验；该无效部分未采用，其他已绑定事实保留',
            'action':'核对原件后补充或修改，不猜测类别或值',
            'kind':'uncertain','important':default_notice_level(field,'important')=='important',
            'notice_level':default_notice_level(field,'important'),'diagnostic':diagnostic})
        if diagnostic['code'] in {'INVALID_STRUCTURE','DUPLICATE_SOURCE_ROW','EMPTY_GOODS_ROW','INCOMPLETE_ROW_COVERAGE','ROW_COVERAGE_MISMATCH'}:
            if not hasattr(self,'structure_diagnostics'):self.structure_diagnostics=[]
            if diagnostic not in self.structure_diagnostics:self.structure_diagnostics.append(diagnostic)
        return diagnostic

    def build_ai_request(self, source_materials):
        prompt=Path(__file__).with_name('prompt.txt').read_text(encoding='utf-8')+recognition_notes([self])
        prompt+='\n当前实际视觉证据：'+json.dumps([{'sheet':p.worksheet_name,'page':p.page_number} for p in self.material.images],ensure_ascii=False)
        content=prompt+'\n材料入口（用户选择，不是文件名规则）：'+self.snapshot.material_id+'\n'+self.material.content
        if hasattr(self,'diagnostics'):
            self.diagnostics.setdefault('request_sizes',[]).append({'characters':len(content),'images':len(self.material.images)})
        effort,thinking,cap=apply_call_mode('low','disabled',len(self.material.content))
        return AITextRequest(content,
            images=self.material.images, reasoning_effort=effort, thinking_policy=thinking, attempt_timeout_seconds=cap)


    def visual_ref(self,ref,sheet=None):
        name=ref.get('sheet',sheet);page=ref.get('page')
        return type(page) is int and bool(text(ref.get('region')).strip()) and any(
            p.worksheet_name==name and p.page_number==page for p in self.material.images)

    def source_coordinates(self,ref,sheet):
        """Expand only model-selected Excel references, without selecting business fields."""
        from openpyxl.utils.cell import range_boundaries,get_column_letter
        name=ref.get('sheet',sheet)
        if name not in self.book.sheetnames: raise ValueError('字段没有有效工作表')
        refs=ref.get('cells') if 'cells' in ref else [ref.get('cell')]
        if not isinstance(refs,list) or not refs: raise ValueError('字段没有原单元格定位')
        ws=self.book[name];result=[]
        for coordinate in refs:
            if isinstance(coordinate,dict):
                if set(coordinate)-{'sheet','cell'} or coordinate.get('sheet',name)!=name:
                    raise ValueError('单元格列表对象必须明确引用同一原工作表')
                coordinate=coordinate.get('cell')
            if not isinstance(coordinate,str) or not re.fullmatch(r'\$?[A-Z]{1,3}\$?[1-9][0-9]*(?::\$?[A-Z]{1,3}\$?[1-9][0-9]*)?',coordinate):
                raise ValueError('字段坐标无效')
            left,top,right,bottom=range_boundaries(coordinate)
            if not (1<=left<=right<=ws.max_column and 1<=top<=bottom<=ws.max_row):
                raise ValueError('字段定位超出原工作表范围')
            result.extend(f'{get_column_letter(c)}{r}' for r in range(top,bottom+1) for c in range(left,right+1))
        return list(dict.fromkeys(result))

    def merged_anchors(self,name,cells):
        """An empty child of a merged range shows its anchor's value (the MERGED_FROM view):
        a field citing it binds the anchor cell. The cited text is still checked against it."""
        ws=self.book[name];result=[]
        for coordinate in cells:
            if ws[coordinate].value is None:
                for merged in ws.merged_cells.ranges:
                    if coordinate in merged:
                        coordinate=merged.start_cell.coordinate;break
            if coordinate not in result:result.append(coordinate)
        return result

    def upstream_columns(self,kind):
        """Columns of the workbook headed by an upstream contract name (spec 3.2: 品牌、品牌名称、
        包装组ID…): {(sheet, column index): header row}. Detection of the header text only."""
        cache=self.__dict__.setdefault('_upstream_columns',{})
        if kind not in cache:
            found={}
            for ws in (self.book.worksheets if self.book is not None else []):
                for row in ws.iter_rows():
                    for cell in row:
                        if isinstance(cell.value,str) and re.sub(r'\s+','',cell.value) in UPSTREAM_HEADERS[kind]:
                            found.setdefault((ws.title,cell.column),cell.row)
            cache[kind]=found
        return cache[kind]

    def tag_upstream(self,fields,sheet):
        """Spec 7.2/9.3 (2026-11-09 Q2): mark the brand and package-group facts of a row that are
        bound to cells below an upstream contract header. Customs reads those as given and does
        not judge a brand or a shared pallet from anything else on a regular PL."""
        from openpyxl.utils.cell import coordinate_from_string,column_index_from_string
        def below_header(ref,columns):
            if not isinstance(ref,dict) or not ('cell' in ref or 'cells' in ref):return False
            name=ref.get('sheet',sheet)
            try:cells=self.merged_anchors(name,self.source_coordinates(ref,sheet))
            except (ValueError,KeyError,TypeError):return False
            for coordinate in cells:
                letter,row=coordinate_from_string(coordinate)
                header=columns.get((name,column_index_from_string(letter)))
                if header is None or row<=header:return False
            return bool(cells)
        for kind,keys in (('brand',('brand','customs_brand','sub_logo','brand_status')),('package',('package_id',))):
            columns=self.upstream_columns(kind)
            for key in keys:
                item=fields.get(key)
                if not columns or not isinstance(item,dict):continue
                refs=[e.get('ref') for e in item.get('evidence',[])] if item.get('provenance')=='model_interpretation' else [item.get('ref')]
                if refs and all(below_header(ref,columns) for ref in refs):item['upstream_column']=True

    def mark_labels_left_out(self,item):
        """Label-only lines (ending with a colon) directly below the bound mark cells
        that the bound mark value does not contain. Detection only, never a value."""
        from openpyxl.utils.cell import coordinate_from_string,column_index_from_string
        ref=item.get('ref')
        if self.book is None or not isinstance(ref,dict) or not isinstance(ref.get('sheet'),str):return []
        try:coords=self.source_coordinates(ref,ref['sheet'])
        except (ValueError,KeyError):return []
        ws=self.book[ref['sheet']];parsed=[coordinate_from_string(c) for c in coords]
        col=min(column_index_from_string(c) for c,_ in parsed);row=max(r for _,r in parsed)
        value=str(item.get('value') or '');labels=[]
        for r in range(row+1,min(ws.max_row,row+10)+1):
            cell=text(ws.cell(r,col).value).strip()
            if not cell:break
            labels.extend(line.strip() for line in cell.splitlines()
                          if len(line.strip())>1 and line.strip().endswith((':','：')) and line.strip() not in value)
        return labels

    def formula_cell(self,name,coordinate):
        """Read only the kernel's isolated result for this original missing-cache cell."""
        from local_doc_output.source_materials import FORMULA_RESULTS_POLICY,WorkbookFormulaResults
        fact=self.facts.get((name,coordinate))
        if fact is None or not fact.is_formula:return None,None
        if fact.value_type!='CACHED_RESULT_MISSING':
            return fact,None
        results=getattr(self.snapshot.content_view,'formula_results',None)
        cell=results.cell(name,coordinate) if isinstance(results,WorkbookFormulaResults) else None
        if (results is None or results.policy_id!=FORMULA_RESULTS_POLICY
                or results.original_sha256!=self.snapshot.sha256 or not results.derived_sha256
                or cell is None or cell.formula!=fact.formula_text):
            self.unresolved_formula_fields.add((name,coordinate))
            raise ValueError('原公式结果尚未取得，留空并保留独立依据；恢复计算工具后可重新生成')
        self.unresolved_formula_fields.discard((name,coordinate))
        return cell,{'policy_id':results.policy_id,'original_sha256':results.original_sha256,
            'derived_sha256':results.derived_sha256,'tool_version':results.tool_version,
            'sheet':name,'cell':coordinate,'formula':cell.formula,'value_type':cell.value_type,'value_text':cell.value_text}

    @staticmethod
    def formula_text_value(fact):
        if fact.value_type=='STRING':return json.loads(fact.value_text)
        if fact.value_type=='BOOLEAN':return fact.value_text
        if fact.value_type in {'NUMBER','INTEGER','DECIMAL'}:return str(fact.numeric_value())
        raise ValueError('公式结果不是可用标量')

    def field(self,key,item,sheet):
        if item is None: return None
        # A spreadsheet cell fact may give only its ref; the program reads the
        # original value, so the model need not echo cell contents (C5).
        omitted=(key in NUMERIC and isinstance(item,dict) and 'value' not in item and self.book is not None
                 and isinstance(item.get('ref'),dict) and ('cell' in item['ref'] or 'cells' in item['ref']))
        if not isinstance(item,dict) or ('value' not in item and not omitted):
            raise ValueError(f'{key}缺少原值和来源ref')
        if omitted:
            name=item['ref'].get('sheet',sheet)
            if name not in self.book.sheetnames: raise ValueError(f'{key}的ref工作表不存在')
            item={**item,'value':'\n'.join(text(self.book[name][c].value) for c in self.source_coordinates(item['ref'],sheet))}
        value=item['value']
        if value is None or value=='': return None
        if not isinstance(item.get('ref'),dict): raise ValueError(f'{key}缺少原值和来源ref')
        ref=item['ref']
        # Protocol field names, never words read from the source. Reject an
        # invented total_* metric key without renaming it or choosing its value.
        if key.startswith('total_') and key[6:] in PACKAGING_METRICS:
            raise RecognitionFailure('SOURCE_FIELD_CONTRACT_UNRESOLVED','$.fields.'+key,
                reason='document_total_uses_canonical_metric_and_measurement',allowed_fields=sorted(PACKAGING_METRICS),
                required_action='explicit_model_reselection_required_no_automatic_alias')
        if item.get('measurement') is not None:
            if key not in NUMERIC:
                raise RecognitionFailure('SOURCE_FIELD_CONTRACT_UNRESOLVED','$.fields.'+key,
                    reason='measurement_requires_canonical_numeric_field',allowed_fields=sorted(NUMERIC),
                    required_action='model_withdraws_wrong_field_and_selects_original_canonical_field_with_full_ref_no_alias_conversion')
        numeric_evidence={};formula_evidence=[]
        visual=self.book is not None and 'cell' not in ref and 'cells' not in ref and self.visual_ref(ref,sheet)
        if visual:
            location=f'{self.snapshot.source_name} / {ref.get("sheet",sheet)} / 第{ref["page"]}页 / {ref["region"]}'
            if key in NUMERIC: value=str(number(value))
        elif self.book is not None:
            name=ref.get('sheet',sheet)
            cells=self.merged_anchors(name,self.source_coordinates(ref,sheet))
            originals=[self.book[name][c].value for c in cells]
            location=f'{self.snapshot.source_name} / {name} / '+','.join(cells)
            if key in NUMERIC:
                if len(cells)!=1: raise ValueError('数值必须选择单个原数值格，不接收模型自行加总')
                fact=self.facts.get((name,cells[0]))
                if fact is None: raise ValueError('原数值格不存在')
                if fact.is_formula:
                    fact,derived=self.formula_cell(name,cells[0])
                    if fact.value_type=='STRING' and json.loads(fact.value_text)=='':return None
                    if derived:formula_evidence.append(derived)
                try:
                    raw_numeric=str(fact.numeric_value())
                    value=str(excel_numeric(raw_numeric))
                    numeric_evidence={'raw_numeric':raw_numeric,'numeric_normalization':'same-binary64-shortest-decimal' if value!=raw_numeric else 'none'}
                except ValueError:
                    if self.facts[(name,cells[0])].is_formula: raise ValueError('原公式结果不是可用数字，留空并保留数量/单价等独立依据')
                    value=str(source_numeric_text(value,originals[0]))
                    numeric_evidence={'raw_text':text(originals[0]),'numeric_normalization':'single-source-numeric-token'}
            else:
                for index,coordinate in enumerate(cells):
                    fact,derived=self.formula_cell(name,coordinate)
                    if fact is not None:
                        originals[index]=self.formula_text_value(fact)
                        if derived:formula_evidence.append(derived)
                raw='\n'.join(text(v) for v in originals)
                if not raw:return None
                if isinstance(originals[0],(dt.datetime,dt.date)) and len(cells)==1:
                    value=originals[0].date().isoformat() if isinstance(originals[0],dt.datetime) else originals[0].isoformat()
                elif key in {'hs_code','tax_id','company_customs_code','business_filing_number','invoice_number','po_number','sales_order','contract_number'} and not re.search(r'(?<![A-Za-z0-9])'+re.escape(text(value))+r'(?![A-Za-z0-9])',raw):
                    raise ValueError('编号或编码必须保留完整来源，不得截断')
                elif norm(value) not in norm(raw):
                    raise ValueError('文字不在原格中，不能替换为模型猜测') from RecognitionFailure('SOURCE_TEXT_MISMATCH','$.fields.'+key)
        else:
            page=ref.get('page')
            pages={p.page_number or 1 for p in self.snapshot.content_view.parts}
            if type(page) is not int or page not in pages: raise ValueError('字段没有有效页码')
            location=f'{self.snapshot.source_name} / 第{page}页 / {text(ref.get("region"))}'
            # PDF有文字时要求原文证据；纯图像识别单独标记视觉来源。
            page_text='\n'.join(p.text or '' for p in self.snapshot.content_view.parts if (p.page_number or 1)==page)
            visual=self.visual_ref(ref,sheet) and (not page_text.strip() or norm(value) not in norm(page_text))
            if page_text.strip() and norm(value) not in norm(page_text) and not visual:
                raise ValueError('字段不在原页文字中，也没有本页图像区域证据')
            if key in NUMERIC: value=str(number(value))
        if isinstance(value,(list,dict,bool)): raise ValueError('字段值应为标量')
        result={'value':text(value),'location':location,'ref':ref,'provenance':'visual_source' if visual else 'source','raw_sha256':self.snapshot.sha256}
        result.update(numeric_evidence)
        if formula_evidence:
            result.update(provenance='recalculated_formula',formula_evidence=formula_evidence)
        measurement=item.get('measurement')
        if measurement is not None:
            valid=isinstance(measurement,dict) and measurement.get('scope') in {'row','package','document','unknown'} and measurement.get('basis') in {'total','per_carton','per_pallet','unknown'} and measurement.get('tare_inclusion','unknown') in {'included','excluded','unknown'}
            evidence=[];failure_stage='measurement_shape_or_enum';cause={}
            if valid:
                try:
                    failure_stage='measurement_evidence'
                    # AGENTS.md §14 / spec 17A.2: cited reasoning cells are recorded,
                    # not validated. Keep those that bind; the measured number's own
                    # bound cell is always evidence of the value itself.
                    refs=measurement.get('evidence_refs',[])
                    evidence=[]
                    for i,ref in enumerate(refs if isinstance(refs,list) else []):
                        try:evidence.append(self.bind_evidence({'ref':ref},sheet,'$.fields.'+key+f'.measurement.evidence_refs[{i}]'))
                        except (ValueError,KeyError,TypeError):continue
                    if not evidence:
                        evidence=[{k:result[k] for k in ('value','location','ref','provenance','raw_sha256') if k in result}]
                    failure_stage='measurement_coverage'
                    anchors=measurement.get('coverage_anchors',[])
                    require_structure(isinstance(anchors,list),'$.fields.'+key+'.measurement.coverage_anchors')
                    if measurement['scope']=='package':
                        pairs=[(a.get('sheet',sheet),a.get('row')) for a in anchors if isinstance(a,dict)]
                        require_structure(bool(pairs) and len(pairs)==len(anchors) and all(isinstance(sh,str) and type(n) is int for sh,n in pairs)
                            and len(pairs)==len(set(pairs)) and (self.book is None or set(pairs)<=self.source_rows()),'$.fields.'+key+'.measurement.coverage_anchors')
                        # Resolve only the existing document-relative locator.
                        # Persist the same coordinates that the binder validated,
                        # so every downstream consumer sees an explicit sheet.
                        measurement={**measurement,'coverage_anchors':[{'sheet':sh,'row':n} for sh,n in pairs]}
                except (ValueError,KeyError,TypeError) as exc:
                    valid=False
                    diagnostic=failure_diagnostic(exc)
                    # Controlled protocol metadata and verified source positions
                    # only; never retain the rejected literal or Provider text.
                    cause={k:v for k,v in diagnostic.items() if k in
                        {'code','path','reason','shape','merged_anchor_positions','reference_member_types'}}
                    if cause.get('code')=='RECOGNITION_FAILED':
                        cause={'code':'SOURCE_BINDING_INVALID','reason':'selected_measurement_evidence_cannot_be_bound'}
            if valid and evidence:
                result['measurement']={**measurement,'provenance':'model_interpretation','evidence':evidence}
            else:
                self.issues.append({'source':self.snapshot.source_name,'field':key,'reason':'包装计量解释缺少有效来源依据，数值保留但范围未知','action':'提供每箱/每行/整托及含托重的明确说明','diagnostic':{'code':'PACKAGING_SCOPE_UNRESOLVED','path':'$.fields.'+key+'.measurement','reason':'invalid_measurement_evidence_or_scope',
                    'failure_stage':failure_stage,'cause':cause,'shape':contract_shape(measurement,{'scope','basis','evidence_refs'}, {'coverage_anchors','tare_inclusion'}),
                    'allowed_scope':['row','package','document','unknown'],'allowed_basis':['total','per_carton','per_pallet','unknown']}})
        return result

    def fill_omitted_cell_values(self,payload):
        """C5: a field under any "fields" map may give only an Excel cell ref.
        Fill its value from that cell once, before every later check."""
        from openpyxl.utils.cell import coordinate_from_string
        if self.book is None: return
        def sheet_of(node,inherited):
            return node['sheet'] if isinstance(node.get('sheet'),str) else inherited
        def walk(node,sheet):
            if isinstance(node,list):
                for x in node: walk(x,sheet)
                return
            if not isinstance(node,dict): return
            sheet=sheet_of(node,sheet)
            anchor=node.get('anchor') if isinstance(node.get('anchor'),dict) else {}
            anchor_row=anchor.get('row');anchor_sheet=anchor.get('sheet',sheet)
            fields=node.get('fields')
            if isinstance(fields,dict):
                for key,item in fields.items():
                    # Extra annotation keys beside value/ref/measurement never change
                    # the bound value: drop them instead of rejecting the field. A fact
                    # nested inside another field stays a structure error.
                    if isinstance(item,dict) and key!='package_group':
                        for extra in set(item)-{'value','ref','measurement'}:
                            nested=item[extra]
                            if not (isinstance(nested,dict) and ({'value','ref'}&set(nested))):item.pop(extra)
                    # Numeric facts, any field citing one number or date cell, and text
                    # spanning several cells (its value is by contract the cells joined
                    # by newlines): the program reads them anyway. A single text cell
                    # elsewhere may hold a token inside a label or composite cell, so
                    # it needs the model's value; only a row's own table cell on its
                    # anchor row is read whole.
                    ref=item.get('ref') if isinstance(item,dict) else None
                    if (isinstance(ref,dict) and 'value' not in item and set(item)<={'ref','measurement'}
                            and ('cell' in ref or 'cells' in ref)):
                        name=ref.get('sheet',sheet)
                        if name in self.book.sheetnames:
                            try: cells=self.source_coordinates(ref,sheet)
                            except ValueError: continue
                            values=[self.book[name][c].value for c in cells]
                            for index,coordinate in enumerate(cells):
                                if key in NUMERIC:continue
                                try:
                                    fact,_=self.formula_cell(name,coordinate)
                                    if fact is not None:values[index]=self.formula_text_value(fact)
                                except ValueError:pass  # normal binding retains the unresolved source finding
                            typed=len(values)==1 and isinstance(values[0],(int,float,dt.date,dt.datetime)) and not isinstance(values[0],bool)
                            own=len(cells)==1 and isinstance(anchor_row,int) and name==anchor_sheet and coordinate_from_string(cells[0])[1]==anchor_row and not any(m in text(values[0]) for m in (':','：','\n'))
                            if key not in NUMERIC and not typed and len(values)<2 and not own: continue
                            item['value']='\n'.join(text(v) for v in values)
            for key,child in node.items():
                if key!='fields': walk(child,sheet)
        walk(payload,None)

    def check_field_shape(self,item,sheet,path):
        require_structure(not path.endswith('.fields.package_group'),path,
            reason='package_group_requires_row_level',required_location='documents[].rows[].package_group')
        if item is None: return
        require_structure(isinstance(item,dict) and set(item)<={'value','ref','measurement'} and 'value' in item,path,
                          reason='field_shape',shape=evidence_shape(item))
        require_structure(item['value'] is None or isinstance(item['value'],(str,int,float)) and not isinstance(item['value'],bool),path+'.value',
                          reason='scalar_required',value_type=type(item['value']).__name__)
        if item['value'] is None or item['value']=='': return
        ref=item.get('ref');require_structure(isinstance(ref,dict) and bool(ref),path+'.ref',reason='nonempty_reference_required',shape=evidence_shape(item))
        if self.book is not None and not self.visual_ref(ref,sheet):
            require_structure(ref.get('sheet',sheet) in self.book.sheetnames,path+'.ref.sheet',reason='source_sheet_required')
            try: self.source_coordinates(ref,sheet)
            except ValueError as exc:
                coords=ref.get('cells') if 'cells' in ref else [ref.get('cell')]
                kinds=[type(c).__name__ for c in coords[:4]] if isinstance(coords,list) else [type(coords).__name__]
                raise RecognitionFailure('INVALID_STRUCTURE',path+'.ref.cells',reason='source_coordinates_invalid',reference_member_types=kinds) from exc
        if 'measurement' in item:
            m=item['measurement'];require_structure(isinstance(m,dict),path+'.measurement')
            for key in ('evidence_refs','coverage_anchors'):
                if key in m:
                    require_structure(isinstance(m[key],list),path+'.measurement.'+key,reason='array_required',item_type=type(m[key]).__name__)
                    for i,member in enumerate(m[key]):
                        require_structure(isinstance(member,dict),path+f'.measurement.{key}[{i}]',reason='reference_object_required',item_type=type(member).__name__)

    def binding_diagnostic(self,error,path,item,sheet,reason):
        """Safe shape and verified reference positions, never rejected text."""
        diagnostic=failure_diagnostic(error)
        if diagnostic['code']=='RECOGNITION_FAILED':diagnostic={'code':'SOURCE_BINDING_INVALID','reason':reason}
        if not diagnostic.get('path','').startswith(path):diagnostic['path']=path
        diagnostic.setdefault('shape',evidence_shape(item))
        if path.endswith('.fields.product_id_kind'):
            diagnostic['selection_contract']={'literal':'fields requires the exact original text and ref',
                'interpretation':'explicitly withdraw fields.product_id_kind with null and select interpretations.product_id_kind with original evidence in this same patch',
                'constraint':'an interpretation does not remove a rejected literal; no automatic move or guessed enum'}
        ref=item.get('ref') if isinstance(item,dict) else None
        if self.book is not None and isinstance(ref,dict):
            try:
                coords=self.source_coordinates(ref,sheet);name=ref.get('sheet',sheet)
                diagnostic['source_reference_count']=len(coords)
                diagnostic['source_positions']=[{'sheet_index':self.book.sheetnames.index(name)+1,
                    'row':self.book[name][c].row,'column':self.book[name][c].column} for c in coords[:8]]
                if len(coords)==1 and self.facts.get((name,coords[0])) is not None:
                    try:self.facts[(name,coords[0])].numeric_value()
                    except ValueError:pass
                    else:
                        diagnostic['source_cell_type']='numeric_or_cached_formula'
                        diagnostic['canonical_numeric_fields']=sorted(NUMERIC)
                        diagnostic['numeric_binding_contract']='select_the_canonical_field_from_original_meaning; document_totals_use_the_same_metric_key_and_document_total_measurement; no_automatic_alias_or_sum'
            except (ValueError,KeyError,TypeError):pass
        return diagnostic

    def check_coverage(self,value,docs,*,retain_valid=False):
        # AGENTS.md §14 / spec 17A.2: goods completeness is judged against the
        # Invoice and document totals in the business layer, not by requiring the
        # model to classify every non-empty source row.
        return

    def identifier_role_evidence(self,key,bound,sheet,path):
        """Bind the model's separately selected role quote and identifier value."""
        ref=bound['ref']
        claim=ref.get('role_evidence')
        expected={'container':'container_identifier','business_filing_number':'business_filing_identifier',
                  'invoice_line':'invoice_line_identifier','brand_type':'declaration_brand_type'}[key]
        if not isinstance(claim,dict) or claim.get('role')!=expected:
            return None
        try:
            label=self.bind_evidence({k:v for k,v in claim.items() if k!='role'},sheet,path)
        except (ValueError,KeyError,TypeError):
            return None
        label_text=norm(label['value']);identifier=norm(bound['value'])
        if not label_text or label_text==identifier:
            return None
        anchor=label['ref']
        excel_refs=self.book is not None and all('cell' in r or 'cells' in r for r in (ref,anchor))
        if excel_refs:
            value_sheet=ref.get('sheet',sheet);label_sheet=anchor.get('sheet',sheet)
            if key=='brand_type' and value_sheet!=label_sheet:
                return None
            if value_sheet==label_sheet:
                value_cells=self.merged_anchors(value_sheet,self.source_coordinates(ref,sheet))
                label_cells=self.merged_anchors(label_sheet,self.source_coordinates(anchor,sheet))
                if key=='brand_type' and (len(value_cells)!=1 or value_cells!=label_cells):
                    return None
                if set(value_cells)&set(label_cells):
                    # An identifier and its label can share an Excel cell, but
                    # selecting any part of the label as its value is insufficient.
                    cells=dict.fromkeys([*value_cells,*label_cells])
                    parts=[]
                    for cell in cells:
                        fact,_=self.formula_cell(value_sheet,cell)
                        parts.append(self.formula_text_value(fact) if fact is not None
                                     else text(self.book[value_sheet][cell].value))
                    if not self.distinct_identifier_text(norm(' '.join(parts)),label_text,identifier):
                        return None
        else:
            same_region=ref.get('page')==anchor.get('page') and ref.get('region')==anchor.get('region')
            if key=='brand_type' and (not same_region or not ref.get('region')):
                return None
            if same_region and (label_text in identifier or identifier in label_text):
                return None
        return {'role':expected,**label}

    @staticmethod
    def distinct_identifier_text(raw,label,identifier):
        labels=list(re.finditer(re.escape(label),raw))
        values=re.finditer(re.escape(identifier),raw)
        return any(a.end()<=b.start() or b.end()<=a.start() for b in values for a in labels)

    def fields(self,data,sheet,path='$',*,retain_valid=False,role=None):
        if not isinstance(data,dict):
            error=RecognitionFailure('INVALID_STRUCTURE',path,reason='fields_must_be_object',fields_type=type(data).__name__)
            if not retain_valid:raise error
            self.reject(error,path);return {}
        result={}
        for key,item in data.items():
            # §5.4: SO supplies port/country facts; the transaction unit
            # comes from the goods or purchase document, not the notice.
            if (role,key) in {('notice','unit'),('shipping_order','business_filing_number')}:
                continue
            field_path=path+'.'+key
            try:self.check_field_shape(item,sheet,field_path)
            except (ValueError,KeyError,TypeError) as exc:
                if not retain_valid:raise
                self.reject(exc,field_path,key);continue
            try:
                previous=len(self.issues)
                bound=self.field(key,item,sheet)
                for issue in self.issues[previous:]:
                    if issue.get('diagnostic',{}).get('path','').startswith('$.fields.'+key):
                        issue['diagnostic']['path']=field_path+issue['diagnostic']['path'][len('$.fields.'+key):]
                    cause=issue.get('diagnostic',{}).get('cause',{})
                    if cause.get('path','').startswith('$.fields.'+key):
                        cause['path']=field_path+cause['path'][len('$.fields.'+key):]
                if bound is None:continue
                if (key=='business_filing_number' and role not in {None,'supplement'}
                        or key=='container' and role=='notice'
                        or key=='invoice_line' and role in {'invoice','invoice_packing','packing','direct_supply'}
                        or key=='brand_type' and role=='product_master'):
                    evidence=self.identifier_role_evidence(key,bound,sheet,field_path+'.ref.role_evidence')
                    if evidence is None:continue
                    bound['role_evidence']=evidence
                    bound['ref']={k:v for k,v in bound['ref'].items() if k!='role_evidence'}
                result[key]=bound
            except (ValueError,KeyError,TypeError) as exc:
                diagnostic=self.binding_diagnostic(exc,field_path,item,sheet,'selected_literal_cannot_be_bound')
                issue={'source':self.snapshot.source_name,'field':key,'reason':'所选原值未通过来源绑定；未采用该字段',
                    'kind':'uncertain','important':default_notice_level(key,'important')=='important',
                    'notice_level':default_notice_level(key,'important'),'action':'选择准确原值及引用，或在同一次修复中显式撤回错误字段；计算范围另用已绑定计量依据',
                    'diagnostic':{**diagnostic,'path':field_path}}
                self.issues.append(issue)
        return result

    def bind_evidence(self,source,sheet,evidence_path):
        # The LLM selects the evidence location. Reading its literal
        # text here avoids asking it to transcribe/translate a quote.
        if isinstance(source,dict) and 'ref' in source and self.book is not None and not (isinstance(source['ref'],dict) and self.visual_ref(source['ref'],sheet)):
            require_structure(isinstance(source['ref'],dict) and bool(source['ref']),evidence_path+'.ref',
                              reason='nonempty_reference_required',shape=evidence_shape(source))
            try:coords=self.source_coordinates(source['ref'],sheet)
            except (ValueError,KeyError,TypeError) as exc:
                raise RecognitionFailure('INVALID_STRUCTURE',evidence_path+'.ref',reason='source_coordinates_invalid',shape=evidence_shape(source)) from exc
            name=source['ref'].get('sheet',sheet)
            original='\n'.join(text(self.book[name][c].value) for c in coords)
            if set(source)=={'ref'}:source={**source,'value':original}
            # A range that explicitly includes its real anchor is
            # valid. A child plus unrelated text cannot stand in for
            # the missing anchor, and is never redirected silently.
            merged=[{'sheet_index':self.book.sheetnames.index(name)+1,'row':r.min_row,'column':r.min_col}
                for r in self.book[name].merged_cells.ranges if r.start_cell.coordinate not in coords
                and any(c in r for c in coords)]
            if merged or not original.strip():
                raise RecognitionFailure('INVALID_STRUCTURE',evidence_path,reason='merged_non_anchor' if merged else 'empty_source_evidence',
                                         shape=evidence_shape(source),**({'merged_anchor_positions':merged} if merged else {}))
        self.check_field_shape(source,sheet,evidence_path)
        bound=self.field('interpretation_evidence',source,sheet)
        require_structure(bound is not None,evidence_path,reason='nonempty_bound_evidence_required',shape=evidence_shape(source))
        return bound

    def interpretations(self,items,sheet,path,*,retain_valid=False):
        """Keep language/role interpretation separate from literal source facts."""
        allowed={'mode','output_mode','company_type','brand_status','sub_logo_status','brand_read_complete','loading_port_cn',
            'loading_port_display','destination_country_cn','destination_country','origin_port_display','final_destination_country','transport_mode','purchase_tax_included',
            'tax_included','purchase_amount_scope','amount_basis','amount_confirmed','customs_amount_confirmed','homogeneous_pricing','trade_term_code','carton_kind','origin','packaging','package_count_basis','customs_count_basis','product_id_kind','total_amount_scope','factory_scope','packing_role','invoice_role','declaration_group_scope'}
        if not isinstance(items,list):
            error=RecognitionFailure('INVALID_STRUCTURE',path,reason='interpretations_must_be_array',item_type=type(items).__name__)
            if not retain_valid:raise error
            self.reject(error,path);return {}
        result={}
        # The same field repeated with the same value is one interpretation with
        # more evidence; only different values for one field are a conflict.
        variants=defaultdict(set)
        for x in items:
            if isinstance(x,dict) and isinstance(x.get('field'),str):variants[x['field']].add((repr(x.get('value')),repr(x.get('condition'))))
        status_fields={'po_line_status':('not_stated','uncertain'),
                       'company_address_status':('usable','placeholder','uncertain')}
        for i,item in enumerate(items):
            loc=path+f'[{i}]'
            status_field=item.get('field') if isinstance(item,dict) else None
            if isinstance(status_field,str) and status_field in status_fields:
                # Optional applicability decisions do not start a correction.
                sources=item.get('evidence')
                if (len(variants[status_field])==1 and item.get('value') in status_fields[status_field]
                        and isinstance(sources,list) and sources and isinstance(item.get('reason'),str)
                        and item['reason'].strip()):
                    try:
                        evidence=[self.bind_evidence(s,sheet,loc) for s in sources]
                    except (ValueError,KeyError,TypeError):
                        continue
                    result[status_field]={'value':item['value'],'location':'；'.join(e['location'] for e in evidence),
                        'provenance':'model_interpretation','evidence':evidence}
                continue
            failed=False
            def check(condition,suffix,**metadata):
                nonlocal failed
                if condition:return
                error=RecognitionFailure('INVALID_STRUCTURE',loc+suffix,**metadata)
                if not retain_valid:raise error
                self.reject(error,loc+suffix,'来源解释');failed=True
            check(isinstance(item,dict),'',reason='interpretation_must_be_object',item_type=type(item).__name__)
            if not isinstance(item,dict):continue
            valid_name=isinstance(item.get('field'),str) and item['field'] in allowed
            check(valid_name,'.field',reason='unsupported_interpretation_field',allowed_fields=sorted(allowed))
            if valid_name:check(len(variants[item['field']])==1,'.field',reason='duplicate_interpretation_field')
            check(isinstance(item.get('value'),str),'.value',reason='interpretation_value_must_be_text',value_type=type(item.get('value')).__name__)
            check(isinstance(item.get('reason'),str) and bool(item['reason'].strip()),'.reason',reason='interpretation_reason_required')
            sources=item.get('evidence')
            check(isinstance(sources,list) and bool(sources),'.evidence',reason='nonempty_evidence_array_required',evidence_type=type(sources).__name__)
            if item.get('field')=='carton_kind':
                check(isinstance(item.get('value'),str) and item['value'] in {'pallet','loose','unknown'},'.value',reason='carton_kind_enum',allowed_values=['pallet','loose','unknown'])
            if item.get('field')=='customs_count_basis':
                check(set(item)=={'field','value','condition','reason','evidence'},'',reason='customs_count_choice_shape')
                check(isinstance(item.get('value'),str) and item['value'] in CUSTOMS_COUNT_BASES,
                      '.value',reason='customs_count_basis_enum',allowed_values=sorted(CUSTOMS_COUNT_BASES))
                condition=item.get('condition')
                check(isinstance(condition,str) and condition in CUSTOMS_COUNT_CONDITIONS,
                      '.condition',reason='customs_count_condition_enum',allowed_values=sorted(CUSTOMS_COUNT_CONDITIONS))
                check((item.get('value')=='unknown')==(condition=='unresolved') and not (condition=='no_cartons' and item.get('value')=='cartons'),
                      '.condition',reason='customs_count_basis_condition_must_agree')
            for name,choices in {'output_mode':{'four_sheets','1039'},'invoice_role':{'commercial_invoice','not_invoice','unknown'},'packing_role':{'actual_shipment','reference_only','unknown'},'factory_scope':{'requires_related_source'},'declaration_group_scope':{'whole_document'},'product_id_kind':{'master_id','model','supplier_id','buyer_id','unknown'},'total_amount_scope':{'goods_value','balance_due','deposit','unknown'}}.items():
                if item.get('field')==name:check(item.get('value') in choices,'.value',reason=name+'_enum',allowed_values=sorted(choices))
            evidence=[]
            for j,source in enumerate(sources if isinstance(sources,list) else []):
                evidence_path=loc+f'.evidence[{j}]'
                try:
                    bound=self.bind_evidence(source,sheet,evidence_path)
                    evidence.append(bound)
                except (ValueError,KeyError,TypeError) as exc:
                    diagnostic=failure_diagnostic(exc)
                    if not diagnostic.get('path','').startswith(evidence_path):diagnostic['path']=evidence_path
                    diagnostic.setdefault('shape',evidence_shape(source))
                    error=RecognitionFailure(diagnostic.pop('code'),diagnostic.pop('path'),**diagnostic)
                    if not retain_valid:raise error from exc
                    self.reject(error,evidence_path,item['field'] if valid_name else '来源解释')
                    failed=True
            if failed:
                if item.get('field')=='customs_count_basis':
                    # An attempted but unproven exception cannot disappear and
                    # silently reactivate the default. Keep a controlled pending
                    # marker, not the rejected business value or authorization.
                    result['customs_count_basis']={'value':'unknown','condition':'unresolved',
                        'provenance':'unresolved_interpretation','location':path,
                        'reason':'customs_count_selection_not_validated','evidence':[]}
                continue
            if item['field'] in result and result[item['field']].get('provenance') in {'model_interpretation','model_inference'}:
                kept=result[item['field']];kept['evidence']=kept['evidence']+evidence
                kept['location']='；'.join(e['location'] for e in kept['evidence'])
                if kept.get('provenance')=='model_inference':
                    kept['pl_text']=' / '.join(str(e.get('value') or '') for e in kept['evidence'] if e.get('value'))
                continue
            inferred=item['field'] in {'final_destination_country','destination_country'}
            pl_text=' / '.join(str(e.get('value') or '') for e in evidence if e.get('value'))
            result[item['field']]={'value':item['value'],'location':'；'.join(e['location'] for e in evidence),
                'provenance':'model_inference' if inferred else 'model_interpretation',
                'reason':item['reason'],'evidence':evidence,
                **({'pl_text':pl_text} if inferred and pl_text else {}),
                **({'condition':item['condition']} if item['field']=='customs_count_basis' else {})}
        return result

    def package_group(self,item,sheet,path):
        """Bind a model-selected physical group to its real source cell extent.

        A source range is evidence identity, never a manufactured business ID.
        The caller validates all members after binding the document's rows.
        """
        require_structure(self.book is not None and isinstance(item,dict),path)
        require_structure(set(item)<={'ref','coverage_anchors','reason','pallet_range'} and isinstance(item.get('ref'),dict),path)
        require_structure(isinstance(item.get('reason'),str) and bool(item['reason'].strip()),path+'.reason')
        coords=self.source_coordinates(item['ref'],sheet);name=item['ref'].get('sheet',sheet)
        require_structure(len(coords)==1,path+'.ref')
        ws=self.book[name];cell=ws[coords[0]]
        ranges=[r for r in ws.merged_cells.ranges if cell.coordinate in r]
        require_structure(len(ranges)<=1 and cell.value is not None,path+'.ref',reason='nonempty_source_anchor_required')
        merged=ranges[0] if ranges else None
        require_structure(merged is None or merged.start_cell.coordinate==cell.coordinate,path+'.ref',reason='merged_anchor_required')
        top,bottom=(merged.min_row,merged.max_row) if merged else (cell.row,cell.row)
        source_range=str(merged) if merged else cell.coordinate
        anchors=item.get('coverage_anchors')
        require_structure(isinstance(anchors,list) and bool(anchors),path+'.coverage_anchors')
        members=[]
        for anchor in anchors:
            require_structure(isinstance(anchor,dict) and set(anchor)<={'sheet','row'} and anchor.get('sheet',sheet)==name
                and type(anchor.get('row')) is int and top<=anchor['row']<=bottom,path+'.coverage_anchors',reason='members_outside_source_extent',
                source_sheet_index=self.book.sheetnames.index(name)+1,first_source_row=top,last_source_row=bottom)
            members.append((name,anchor['row']))
        require_structure(len(members)==len(set(members)),path+'.coverage_anchors')
        result={'ref':item['ref'],'range':source_range,'coverage_anchors':[{'sheet':sh,'row':n} for sh,n in members],'reason':item['reason'],
                'identity':[self.snapshot.sha256,name,source_range],'provenance':'model_interpretation',
                'evidence':{'value':text(cell.value),'ref':item['ref'],'raw_sha256':self.snapshot.sha256}}
        if 'pallet_range' in item:
            # Endpoint spans are chosen by the model in the original group cell.
            # We check exact integer tokens and perform inclusive-count arithmetic;
            # no regex searches for a pallet number/range or business role.
            raw=text(cell.value);parts=item['pallet_range']
            require_structure(isinstance(parts,list) and len(parts)==2,path+'.pallet_range')
            if all(type(n) is int or isinstance(n,str) and n.isascii() and n.isdecimal() for n in parts):
                # Endpoints given as the two pallet numbers: they must be integer
                # tokens of the cell in this order (e.g. "14-14" -> [14,14]).
                tokens=[(m.start(),m.end()) for m in re.finditer(r'(?<!\d)\d+(?!\d)',raw)]
                spans=[];i=0
                for n in parts:
                    while i<len(tokens) and int(raw[tokens[i][0]:tokens[i][1]])!=int(n):i+=1
                    require_structure(i<len(tokens),path+'.pallet_range',reason='endpoint_not_in_source_cell')
                    spans.append(list(tokens[i]));i+=1
                parts=spans
            ends=[];previous=0
            for span in parts:
                require_structure(isinstance(span,list) and len(span)==2 and all(type(n) is int for n in span),path+'.pallet_range')
                a,b=span
                require_structure(0<=a<b<=len(raw) and a>=previous and raw[a:b].isascii() and raw[a:b].isdecimal()
                    and (a==0 or not raw[a-1].isdigit()) and (b==len(raw) or not raw[b].isdigit()),path+'.pallet_range')
                ends.append(int(raw[a:b]));previous=b
            require_structure(0<ends[0]<=ends[1],path+'.pallet_range')
            result['pallet_count']=str(ends[1]-ends[0]+1)
            result['pallet_range']={'spans':parts,'endpoints':[str(n) for n in ends],'operation':'last-first+1'}
        return result

    def packing_cells(self,doc,rows,sheet):
        if self.book is None or not (document_has_role(doc,'packing') or doc['role']=='direct_supply'): return
        columns=doc.get('pl_columns',[])
        if not isinstance(columns,list): raise RecognitionFailure('INVALID_STRUCTURE','$.documents.pl_columns')
        metadata={}
        for column in columns:
            if not isinstance(column,dict) or type(column.get('column')) is not int or column['column']<1 or column.get('role') not in {'goods','contact'}:
                raise RecognitionFailure('INVALID_STRUCTURE','$.documents.pl_columns')
            if column['column'] in metadata: raise RecognitionFailure('INVALID_STRUCTURE','$.documents.pl_columns')
            label=column.get('label')
            # A column label is a header cell used only to identify the column:
            # when only its ref is given, read the whole cell.
            if isinstance(label,dict) and 'value' not in label and isinstance(label.get('ref'),dict):
                try:label={**label,'value':'\n'.join(text(self.book[label['ref'].get('sheet',sheet)][c].value) for c in self.source_coordinates(label['ref'],sheet))}
                except (ValueError,KeyError,TypeError):pass
            label=self.field('column_label',label,sheet) if label else None
            metadata[column['column']]={'role':column['role'],'label':label['value'] if label else ''}
        for row in rows:
            if row['kind']!='goods': continue
            if row['anchor'].get('visual'):
                row['source_cells']=[];row['source_cells_complete']=False
                continue
            ws=self.book[row['anchor']['sheet']]; cells=[];complete=True
            for original in ws[row['anchor']['row']]:
                cell=original
                for merged in ws.merged_cells.ranges:
                    if original.coordinate in merged:
                        cell=ws.cell(merged.min_row,merged.min_col);break
                raw=cell.value
                if raw is None: continue
                meta=metadata.get(original.column)
                if meta is None: complete=False;continue
                if meta['role']=='contact': continue
                numeric=False;formula_evidence={}
                if cell.data_type=='f':
                    try:
                        cached,derived=self.formula_cell(ws.title,cell.coordinate)
                        numeric=cached.value_type in {'NUMBER','INTEGER','DECIMAL'}
                        raw=str(cached.numeric_value()) if numeric else self.formula_text_value(cached)
                        if derived:formula_evidence={'provenance':'recalculated_formula','raw_sha256':self.snapshot.sha256,'formula_evidence':[derived]}
                    except (AttributeError,ValueError): raw=None;complete=False
                elif isinstance(raw,(int,float,Decimal)) and not isinstance(raw,bool): raw=str(raw);numeric=True
                elif isinstance(raw,(dt.date,dt.datetime)): raw=raw.isoformat()
                else: raw=text(raw)
                cells.append({'column':original.column,'header':meta['label'],'value':raw,'numeric':numeric,'number_format':cell.number_format,**formula_evidence})
            row['source_cells']=cells;row['source_cells_complete']=complete and bool(metadata)
            # Other sheets, headers/footers, hidden metadata and images are never copied.

    def selected_source_columns(self,doc,sheet):
        role=doc.get('role')
        permitted={'purchase_order':('goods',('po_line',)),'invoice':('goods',('invoice_line',)),
                   'invoice_packing':('goods',('invoice_line',)),
                   'company_master':('mapping',('company_type','company_name','address','tax_id','company_customs_code')),
                   'product_master':('mapping',('brand_type',))}
        selection=doc.get('source_columns')
        if self.book is None or role not in permitted or not isinstance(selection,list):
            return {}
        kind,fields=permitted[role]
        allowed=set(fields)
        if role=='product_master':allowed.add('brand_status')
        choices=defaultdict(dict)
        for column in selection:
            if (not isinstance(column,dict) or not isinstance(column.get('field'),str)
                    or column['field'] not in allowed or not isinstance(column.get('rows'),list)):
                continue
            selected_role=column['field']
            try:
                header=self.bind_evidence(column.get('header'),sheet,'$.source_columns.header')
                ref=header['ref']
                source_sheet=ref.get('sheet',sheet)
                cells=self.source_coordinates(ref,sheet)
                if len(cells)!=1:
                    continue
                col=self.book[source_sheet][cells[0]]
            except (ValueError,KeyError,TypeError):
                continue
            for n in column['rows']:
                if type(n) is int and col.row<n<=self.book[source_sheet].max_row:
                    choices[(kind,source_sheet,n)][selected_role,cells[0]]=(selected_role,col.column,col.row,header)
        result={}
        for scope, columns in choices.items():
            status_columns={col for key,col,_,_ in columns.values() if key=='brand_status'}
            column_fields=defaultdict(set)
            values_by_field=defaultdict(list)
            for offered in columns.values():
                key,number,_,_=offered
                column_fields[number].add(key)
                if key in fields and number not in status_columns:
                    values_by_field[key].append(offered)
            result[scope]=([claims[0] for claims in values_by_field.values() if len(claims)==1
                           and len(column_fields[claims[0][1]])==1],status_columns)
        return result

    def bind_source_column(self,fields,choice,anchor):
        if choice is None:
            return
        offered_columns,status_columns=choice
        if status_columns and (claimed:=fields.get('brand_type')):
            from openpyxl.utils.cell import coordinate_from_string,column_index_from_string
            ref=claimed['ref']
            sheet=anchor['sheet']
            if ref.get('sheet',sheet)==sheet and ('cell' in ref or 'cells' in ref):
                columns={column_index_from_string(coordinate_from_string(p)[0])
                         for p in self.source_coordinates(ref,sheet)}
                if columns & status_columns:
                    fields.pop('brand_type')
        for key,column,header_row,header in offered_columns:
            if key in fields:
                continue  # An explicit bound row fact is more specific than a table column.
            sheet=anchor['sheet']
            pos=self.book[sheet].cell(anchor['row'],column).coordinate
            pos=self.merged_anchors(sheet,[pos])[0]
            cell=self.book[sheet][pos]
            if cell.row<=header_row:
                continue
            try:
                cached,_=self.formula_cell(sheet,pos)
                raw=self.formula_text_value(cached) if cached is not None else cell.value
                if not norm(raw) or norm(raw)==norm(header['value']):
                    continue
                item=self.field(key,{'value':text(raw),'ref':{'sheet':sheet,'cell':pos}},sheet)
            except (ValueError,KeyError,TypeError):
                continue
            if item is not None:
                fields[key]={**item,'role_evidence':{'role':key,**header}}

    def company_address_evidence_matches(self,address,status,sheet):
        if not address or not status or status.get('provenance')!='model_interpretation':
            return False
        evidence=status.get('evidence',[])
        ref=address['ref']
        refs=[item['ref'] for item in evidence]
        if self.book is not None:
            name=ref.get('sheet',sheet)
            if not refs or any(other.get('sheet',sheet)!=name for other in refs):
                return False
            try:
                original=set(self.merged_anchors(name,self.source_coordinates(ref,sheet)))
                witnessed={cell for other in refs
                           for cell in self.merged_anchors(name,self.source_coordinates(other,sheet))}
            except (ValueError,KeyError,TypeError):
                return False
            return bool(original and original==witnessed)
        return (len(evidence)==1 and bool(ref.get('region')) and refs[0].get('page')==ref.get('page')
                and refs[0].get('region')==ref.get('region')
                and norm(evidence[0]['value'])==norm(address['value']))

    def parse_ai_response(self,response):
        self.issues=[];self.structure_diagnostics=[];self.partial_result=None;self.coverage={};self.unresolved_formula_fields=set()
        if hasattr(self,'diagnostics'):self.diagnostics.setdefault('response_characters',[]).append(len(response.content))
        value=strict_json(response)
        wrapped=wrap_bare_refs(value)
        if wrapped and hasattr(self,'diagnostics'):self.diagnostics['bare_refs_wrapped']=wrapped
        self.fill_omitted_cell_values(value)
        self.source_payload=copy.deepcopy(value)
        require_structure(isinstance(value.get('documents'),list),'$.documents')
        self.issues=[];self.structure_diagnostics=[]
        docs=[];quarantined_rows=[];quarantined_documents=[]
        business_locations=set()
        for i,doc in enumerate(value['documents']):
            doc_path=f'$.documents[{i}]'
            if not isinstance(doc,dict):
                self.reject(RecognitionFailure('INVALID_STRUCTURE',doc_path,reason='document_must_be_object',document_type=type(doc).__name__),doc_path)
                continue
            valid_role=isinstance(doc.get('role'),str) and doc['role'] in ROLES
            if not valid_role:
                self.reject(RecognitionFailure('INVALID_STRUCTURE',doc_path+'.role',reason='role_enum',value_type=type(doc.get('role')).__name__,allowed_values=sorted(ROLES)),doc_path+'.role')
            source_rows=doc.get('rows',[])
            if not isinstance(source_rows,list):
                self.reject(RecognitionFailure('INVALID_STRUCTURE',doc_path+'.rows',reason='rows_must_be_array',rows_type=type(source_rows).__name__),doc_path+'.rows')
                source_rows=[]
            sheet=doc.get('sheet')
            if self.book is not None:
                self.coverage[doc_path]=parse_coverage_declarations(doc.get('ignored_columns'),sheet if isinstance(sheet,str) else None)
            header=self.fields(doc.get('fields',{}),sheet,doc_path+'.fields',retain_valid=True,role=doc.get('role') if valid_role else None)
            header.update(self.interpretations(doc.get('interpretations',[]),sheet,doc_path+'.interpretations',retain_valid=True))
            columns=self.selected_source_columns(doc,sheet) if valid_role else {}
            rows=[]
            seen=set()
            for j,row in enumerate(source_rows):
                row_path=doc_path+f'.rows[{j}]'
                if not isinstance(row,dict):
                    self.reject(RecognitionFailure('INVALID_STRUCTURE',row_path,reason='row_must_be_object',row_type=type(row).__name__),row_path)
                    continue
                anchor=row.get('anchor');locator=None
                try:
                    require_structure(isinstance(anchor,dict),row_path+'.anchor',reason='anchor_must_be_object',anchor_type=type(anchor).__name__)
                    if self.book is not None:
                        name=anchor.get('sheet',sheet);n=anchor.get('row')
                        require_structure(isinstance(name,str) and name in self.book.sheetnames,row_path+'.anchor.sheet',reason='source_sheet_required')
                        if self.visual_ref(anchor,sheet) and isinstance(n,str) and n.strip():
                            anchor={**anchor,'visual':True};locator=f'{name}!p{anchor["page"]}:{n}'
                        else:
                            require_structure(type(n) is int and 1<=n<=self.book[name].max_row,row_path+'.anchor.row',reason='source_row_required',row_type=type(n).__name__)
                            require_structure((name,n) in self.source_rows(),row_path+'.anchor.row',reason='row_not_in_source_inventory')
                            locator=f'{name}!{n}'
                        anchor={**anchor,'sheet':name}
                    else:
                        page=anchor.get('page')
                        require_structure(type(page) is int and page in {p.page_number or 1 for p in self.snapshot.content_view.parts},row_path+'.anchor.page',reason='source_page_required')
                        locator=f'p{page}:{text(anchor.get("row"))}'
                    if locator in seen:raise RecognitionFailure('DUPLICATE_SOURCE_ROW',row_path+'.anchor')
                    seen.add(locator)
                except (ValueError,KeyError,TypeError) as exc:
                    self.reject(exc,row_path+'.anchor');locator=None
                kind=row.get('kind',None if value.get('coverage_mode')=='remaining' else 'goods')
                if self.book is not None and 'kind' not in row and value.get('coverage_mode','all')=='all':
                    # Legacy coverage can be the model's explicit classification.
                    # Missing/conflicting coverage must not become guessed goods
                    # when a partially valid source is retained after failure.
                    groups=value.get('coverage',[])
                    chosen=[g.get('kind') for g in groups if isinstance(g,dict) and isinstance(g.get('rows'),list)
                        and locator is not None and g.get('sheet')==anchor.get('sheet') and anchor.get('row') in g['rows']] if isinstance(groups,list) else []
                    kind=chosen[0] if len(chosen)==1 else None
                if not isinstance(kind,str) or kind not in ROW_KINDS:
                    self.reject(RecognitionFailure('INVALID_STRUCTURE',row_path+'.kind',reason='row_kind_enum',value_type=type(kind).__name__,value_present='kind' in row,
                        allowed_values=sorted(ROW_KINDS)),row_path+'.kind','行类别')
                    kind=None  # Quarantine marker, never a replacement semantic class.
                bound=self.fields(row.get('fields',{}),sheet,row_path+'.fields',retain_valid=True,role=doc.get('role') if valid_role else None)
                bound.update(self.interpretations(row.get('interpretations',[]),sheet,row_path+'.interpretations',retain_valid=True))
                if self.book is not None:self.tag_upstream(bound,sheet)
                bound_row={'source_path':row_path,'kind':kind,'fields':bound,'source':self.snapshot.source_name}
                if locator is None:
                    quarantined_rows.append(bound_row);continue
                if columns:
                    self.bind_source_column(bound,columns.get((kind,anchor.get('sheet'),anchor.get('row'))),anchor)
                address_status=bound.pop('company_address_status',None)
                if doc.get('role')=='company_master' and kind=='mapping' and address_status:
                    bound_row['company_address_status']=address_status
                    if (address_status.get('value') in ('placeholder','uncertain')
                            and self.company_address_evidence_matches(bound.get('address'),address_status,anchor.get('sheet'))):
                        bound.pop('address',None)
                line_status=bound.get('po_line_status')
                if line_status and (doc.get('role')!='purchase_order' or kind!='goods'
                        or any(e['ref'].get('sheet',sheet)!=anchor.get('sheet')
                               for e in line_status.get('evidence',()))):
                    bound.pop('po_line_status')
                bound_row.update(id=f'{self.snapshot.sha256[:16]}:{i}:{locator}',anchor=anchor,
                                 location=f'{self.snapshot.source_name} / {locator}')
                if kind=='goods' and valid_role and doc['role'] in {'invoice','invoice_packing','packing','direct_supply'}:
                    if locator in business_locations:
                        self.issues.append({'source':self.snapshot.source_name,'field':'重复源行','reason':f'{locator}在多个业务文档重复识别，后续重复条目排除','action':'核对原件角色，货物只计一次'})
                        continue
                    business_locations.add(locator)
                if kind=='goods' and not bound:
                    self.reject(RecognitionFailure('EMPTY_GOODS_ROW',row_path+'.fields'),row_path+'.fields')
                rows.append(bound_row)
                if row.get('package_group') is not None:
                    try:rows[-1]['package_group']=self.package_group(row['package_group'],sheet,row_path+'.package_group')
                    except (ValueError,KeyError,TypeError) as exc:
                        self.issues.append({'source':self.snapshot.source_name,'field':'package_group','kind':'uncertain','important':True,
                            'reason':'共享包装来源未通过校验；未采用该身份，货物其他事实保留','action':'核对原合并区域与完整覆盖成员',
                            'diagnostic':{**failure_diagnostic(exc),'path':row_path+'.package_group'}})
            if valid_role:
                try:self.packing_cells(doc,rows,sheet)
                except (ValueError,KeyError,TypeError) as exc:
                    self.reject(exc,doc_path+'.pl_columns')
                    for row in rows:row['source_cells']=[];row['source_cells_complete']=False
            docs.append({'id':f'{self.snapshot.sha256[:16]}:{i}','source_path':doc_path,'role':doc['role'] if valid_role else None,'fields':header,'rows':rows,
                'source':self.snapshot.source_name,'raw_sha256':self.snapshot.sha256,'material_id':self.snapshot.material_id})
        all_goods=[r for d in docs for r in d['rows'] if r['kind']=='goods']
        unclassified=[r for d in docs for r in d['rows'] if r['kind'] is None]
        for di,doc in enumerate(docs):
            for ri,row in enumerate(doc['rows']):
                group=row.get('package_group')
                if group is None:continue
                from openpyxl.utils.cell import range_boundaries
                _,top,_,bottom=range_boundaries(group['range']);name=group['identity'][1]
                members={(r['anchor'].get('sheet'),r['anchor'].get('row')) for r in all_goods
                    if r['anchor'].get('sheet')==name and type(r['anchor'].get('row')) is int and top<=r['anchor']['row']<=bottom}
                declared={(a['sheet'],a['row']) for a in group['coverage_anchors']}
                pending=any(r['anchor'].get('sheet')==name and type(r['anchor'].get('row')) is int and top<=r['anchor']['row']<=bottom for r in unclassified)
                if not (row['kind']=='goods' and (row['anchor']['sheet'],row['anchor']['row']) in declared and members==declared and not pending):
                    row.pop('package_group')
                    self.issues.append({'source':self.snapshot.source_name,'field':'package_group','kind':'uncertain','important':True,
                        'reason':'共享包装成员与已识别原货物范围不完整一致；未采用该身份','action':'核对原件行语义及共享范围',
                        'diagnostic':{'code':'PACKAGING_GROUP_UNRESOLVED','path':row['source_path']+'.package_group.coverage_anchors'}})
        self.check_coverage(value,docs,retain_valid=True)
        accepted=[]
        for doc in docs:
            if doc['role'] is None:quarantined_documents.append(doc);continue
            quarantined_rows.extend(r for r in doc['rows'] if r['kind'] is None)
            doc['rows']=[r for r in doc['rows'] if r['kind'] is not None]
            accepted.append(doc)
        reported=[];quarantined_issues=[];items=value.get('issues',[])
        if not isinstance(items,list):self.reject(RecognitionFailure('INVALID_STRUCTURE','$.issues',reason='issues_must_be_array'),'$.issues')
        else:
            for i,item in enumerate(items):
                try:
                    reported.extend({**issue,'source_issue_index':i,'source_sha256':self.snapshot.sha256} for issue in source_issues([item],self.snapshot.source_name))
                except (ValueError,KeyError,TypeError) as exc:
                    quarantined_issues.append({'source_sha256':self.snapshot.sha256,'source_issue_index':i,'original':copy.deepcopy(item)})
                    diagnostic=failure_diagnostic(exc);diagnostic['path']=f'$.issues[{i}]'
                    self.reject(RecognitionFailure(diagnostic.pop('code'),diagnostic.pop('path'),**diagnostic),f'$.issues[{i}]')
        result={'schema_version':SCHEMA,'documents':accepted,'issues':buyer_address_policy(self.issues+reported,accepted)}
        if self.unresolved_formula_fields:result['recognition_reusable']=False
        if quarantined_rows:result['quarantined_rows']=quarantined_rows
        if quarantined_documents:result['quarantined_documents']=quarantined_documents
        if quarantined_issues:result['quarantined_issues']=quarantined_issues
        if self.structure_diagnostics:
            result['recognition_reusable']=False
            self.partial_result=result
            first=self.structure_diagnostics[0]
            raise RecognitionFailure(first['code'],first['path'],**{k:v for k,v in first.items() if k not in {'code','path'}})
        return result


    def unresolved_review_notices(self,payload,diagnostics):
        """Project remaining validator findings onto their bound source scope.

        Paths and member lists below come from our validators and existing LLM
        selections. They locate an unresolved dependency, never choose a value,
        classify packaging, or infer another row from a filename/nearby cell.
        """
        labels={
            'CUSTOMS_COUNT_UNRESOLVED':('报关件数','本组报关件数的适用口径、原件依据或完整范围尚未确认'),
            'PALLET_BASIS_MISSING':('托数及包装范围','实际托数或完整包装范围尚未确认'),
            'PACKAGING_GROUP_UNRESOLVED':('共享包装','共享包装身份及全部货物成员尚未确认'),
            'PACKAGING_SCOPE_UNRESOLVED':('包装计量范围','箱数、重量或体积的计量范围尚未确认'),
            'PACKAGING_CLASSIFICATION_CONFLICT':('包装分类','箱的包装分类与已选托盘范围仍有冲突'),
            'SOURCE_METRIC_MISMATCH':('来源总量','原件总值与明细范围仍存在差异'),
            'ESSENTIAL_BUYER_MISSING':('交易买方','交易买方的原件来源尚未确认'),
            'BUYER_ADDRESS_SOURCE_REVIEW':('买方地址来源','尚未确认原件地址或明确的普通联系信息缺失'),
            'ESSENTIAL_UNIT_MISSING':('数量单位','原件数量单位尚未确认'),
            'ESSENTIAL_AMOUNT_MISSING':('货物金额','原件金额或数量与单价依据尚未确认'),
            'FACTORY_IDENTITY_UNRESOLVED':('工厂来源','实际工厂或其相关资料作用范围尚未确认'),
            'IDENTIFIER_ROLE_UNRESOLVED':('商品标识','原件商品标识的含义尚未确认'),
            'SOURCE_AMOUNT_SCOPE_REVIEW':('金额范围','原件货值、付款范围或真实金额冲突尚未完成复核'),
            'SOURCE_FIELD_DEPENDENCY_UNRESOLVED':('字段来源','已选用途缺少相应原件字段或完整作用范围，尚未确认'),
            'SOURCE_FIELD_CONTRACT_UNRESOLVED':('字段含义','原件数值对应的标准字段及计量范围尚未确认'),
            'SOURCE_ROW_ROLE_UNRESOLVED':('补充作用范围','补充明细的用途和实际修正对象尚未确认'),
            'DOCUMENT_CAPABILITY_UNRESOLVED':('装箱资料角色','已列包装事实是否为本次实际装箱资料尚未确认'),
            'CLASSIFICATION_SEMANTIC_REVIEW':('原行类别','原件行类别及所需货物事实尚未确认'),
            'CUSTOMS_COUNT_EXCEPTION_REVIEW':('报关件数','报关件数未按纸箱数计，原件是否明确规定按该口径报关尚未确认'),
            'MARK_LABELS_NOT_COPIED':('唛头','唛头绑定格下方还有栏目标签未抄入唛头，请检查箱上实际印刷内容'),
            'MASTER_BRAND_TYPE_NOT_BOUND':('品牌类型','主档该行未取得品牌类型，报关单品牌类型待补充；请核对主档品牌类型列'),
            CELL_GUARD_CODE:('规格／型号等文字','货物行中有原件内容未写入任何字段，可能漏了规格、型号、料厚、表面处理或柜号等文字')}
        # The value stays as chosen; this notice only asks for confirmation.
        kept={'CUSTOMS_COUNT_EXCEPTION_REVIEW','MARK_LABELS_NOT_COPIED','MASTER_BRAND_TYPE_NOT_BOUND',CELL_GUARD_CODE}
        within=lambda path,base:isinstance(path,str) and bool(base) and (path==base or path.startswith(base+'.'))
        seen=set()
        for diagnostic in diagnostics:
            existing=[i for i in payload.get('issues',[]) if i.get('diagnostic')==diagnostic]
            path=diagnostic.get('path','');rows=[];documents=[]
            doc=next((d for d in payload.get('documents',[]) if within(path,d.get('source_path'))),None)
            if doc:
                explicit=[item.get('path') for key in ('affected_rows','uncovered_rows','member_targets')
                    for item in diagnostic.get(key,[]) if isinstance(item,dict)]
                rows=[r for r in doc['rows'] if any(within(p,r.get('source_path')) for p in explicit)]
                if not explicit:
                    rows=[r for r in doc['rows'] if within(path,r.get('source_path'))]
                    if rows and diagnostic.get('code') in {'PALLET_BASIS_MISSING','PACKAGING_GROUP_UNRESOLVED','PACKAGING_SCOPE_UNRESOLVED','PACKAGING_CLASSIFICATION_CONFLICT'}:
                        owner=rows[0];anchors=list(diagnostic.get('member_anchors',[]))
                        if path==owner['source_path'] or within(path,owner['source_path']+'.package_group'):
                            anchors.extend(owner.get('package_group',{}).get('coverage_anchors',[]))
                        for key,item in owner['fields'].items():
                            if path==owner['source_path'] or within(path,owner['source_path']+'.fields.'+key):
                                anchors.extend(item.get('measurement',{}).get('coverage_anchors',[]))
                        selected={(a.get('sheet'),a.get('row')) for a in anchors}
                        rows.extend(r for r in doc['rows'] if r['kind']=='goods' and
                            (r['anchor'].get('sheet'),r['anchor'].get('row')) in selected and r not in rows)
                    elif not rows and (path==doc['source_path'] or within(path,doc['source_path']+'.fields') or within(path,doc['source_path']+'.interpretations')):
                        documents=[doc['id']]
            scope={'rows':sorted({r['id'] for r in rows}),'documents':documents}
            locations=list(dict.fromkeys(r['location'] for r in rows))
            if documents:
                locations=list(dict.fromkeys(item['location'] for key,item in doc['fields'].items()
                    if item.get('location') and (within(path,doc['source_path']+'.fields.'+key) or key in diagnostic.get('fields',[]))))
            # Keep an existing rejection and its diagnostic; only attach the
            # same bound scope instead of manufacturing a duplicate notice.
            if existing:
                for issue in existing:
                    issue['source_review_scope']=copy.deepcopy(scope)
                    issue['notice_level']=default_notice_level(issue['field'],'important')
                    issue['important']=issue['notice_level']=='important'
                    if locations:issue['source']=' → '.join(locations)
                continue
            code=diagnostic.get('code');key=(code,tuple(scope['rows']),tuple(documents))
            if key in seen:continue
            seen.add(key)
            field,reason=labels.get(code,('来源复核','原件所选事实或作用范围仍未通过复核'))
            if code==CELL_GUARD_CODE:
                header=f'（表头附近：{diagnostic.get("header")}）' if diagnostic.get('header') else ''
                reason=(f'{diagnostic.get("sheet")}表{diagnostic.get("column")}列{header}在{len(diagnostic.get("source_rows",[]))}条货物行有内容'
                    f'（如：{"、".join(diagnostic.get("samples",[]))}），未写入任何字段，可能漏了规格、型号、料厚、表面处理或柜号等文字')
            yield {'source':' → '.join(locations) if locations else self.snapshot.source_name,
                'field':field,'reason':reason+('' if code in kept else '；已保留通过校验的其他事实，未确定值留空'),
                'action':'核对所列原件位置及其实际适用货物范围','kind':'uncertain','important':True,
                'notice_level':'important','notice_category':'supplement',
                'source_review_scope':scope,'source_review_code':code}

    def semantic_review_diagnostics(self,payload):
        # Only validate already model-selected facts. Never locate or replace an
        # input value, assign a packaging class, or alter an original here.
        for issue in payload.get('issues',[]):
            if issue.get('diagnostic'):yield issue['diagnostic']
        for position,doc in enumerate(payload.get('documents',[])):
            doc_path=doc.get('source_path',f'$.documents[{position}]')
            incomplete=any(r.get('source_path','').startswith(doc_path+'.rows[') for r in payload.get('quarantined_rows',[]))
            if document_has_role(doc,'invoice') and not incomplete:
                goods=[r for r in doc['rows'] if r['kind']=='goods']
                declared=number(doc['fields'].get('total_amount',{}).get('value'))
                parts=[number(r['fields'].get('amount',{}).get('value')) for r in goods]
                if goods and declared is not None and all(v is not None for v in parts) and abs(sum(parts)-declared)>Decimal('0.01'):
                    yield {'code':'SOURCE_METRIC_MISMATCH','path':doc_path+'.fields.total_amount','metric':'goods_amount','selected_header':str(declared),'verified_row_sum':str(sum(parts)),
                           'fields':['total_amount','total_amount_scope']+[k for k in ('balance_due','deposit_amount') if doc['fields'].get(k)],
                           'constraint':'payment_fields_are_optional_select_only_the_actual_confused_source_scope',
                           'repair_choices':['select_original_goods_value_and_separate_bound_payment_scope_if_source_explicit',
                                             'retain_original_values_and_confirm_same_goods_value_conflict_if_unresolved']}
            if not (document_has_role(doc,'packing') or doc['role']=='direct_supply'):continue
            rows=[r for r in doc['rows'] if r['kind']=='goods']
            if not rows:continue
            fields=doc['fields']
            for metric in ('cartons','pallets','pallet_cartons','loose_cartons','net_weight','gross_weight','volume'):
                if metric in fields and fields[metric].get('measurement',{}).get('basis') in {'per_pallet','per_carton','unknown'}:
                    yield {'code':'PACKAGING_SCOPE_UNRESOLVED','path':doc_path+f'.fields.{metric}',
                           'reason':'document_metric_is_not_confirmed_total'}
            for ri,row in enumerate(doc['rows']):
                row_path=row.get('source_path',doc_path+f'.rows[{ri}]')
                for metric,item in row['fields'].items():
                    m=item.get('measurement',{})
                    if m.get('scope')!='package' or not m.get('coverage_anchors'):continue
                    wanted={(a.get('sheet'),a.get('row')) for a in m['coverage_anchors']}
                    selected=[r for r in rows if (r.get('anchor',{}).get('sheet'),r.get('anchor',{}).get('row')) in wanted]
                    ids={r['fields'].get('package_id',{}).get('value') for r in selected}
                    groups=[r.get('package_group',{}) for r in selected]
                    grouped=bool(groups) and all(g.get('identity') and g['identity']==groups[0].get('identity')
                        and {(a['sheet'],a['row']) for a in g['coverage_anchors']}==wanted for g in groups)
                    if len(selected)!=len(wanted) or not (len(ids)==1 and None not in ids or grouped):
                        yield {'code':'PACKAGING_GROUP_UNRESOLVED','path':row_path+f'.fields.{metric}',
                               'fields':['package_id','package_group','coverage_anchors']}
            pallet_source=fields.get('pallets',{});pallet_measure=pallet_source.get('measurement',{})
            goods_anchors={(r.get('anchor',{}).get('sheet'),r.get('anchor',{}).get('row')) for r in rows}
            pallet_anchors={(a.get('sheet'),a.get('row')) for a in pallet_measure.get('coverage_anchors',[])}
            same_scope_pallet=((number(pallet_source.get('value')) or 0)>0
                and pallet_measure.get('scope')=='document' and pallet_measure.get('basis')=='total'
                and (not pallet_anchors or pallet_anchors==goods_anchors))
            for metric in ('cartons','pallets','net_weight','gross_weight','volume'):
                if incomplete:break  # An unclassified row is not evidence of a source-total conflict.
                header=fields.get(metric,{})
                if header.get('measurement',{}).get('scope')!='document' or header.get('measurement',{}).get('basis')!='total':continue
                declared=number(header.get('value'));parts=[]
                for row in rows:
                    item=row['fields'].get(metric,{})
                    if item.get('measurement',{}).get('scope')!='row' or item.get('measurement',{}).get('basis')!='total':break
                    if metric=='gross_weight' and same_scope_pallet:
                        parent_tare=header['measurement'].get('tare_inclusion','unknown')
                        child_tare=item['measurement'].get('tare_inclusion','unknown')
                        if parent_tare=='unknown' or parent_tare!=child_tare:break
                    amount=number(item.get('value'))
                    if amount is None:break
                    parts.append(amount)
                if declared is not None and len(parts)==len(rows) and abs(sum(parts)-declared)>Decimal('0.00000001'):
                    yield {'code':'SOURCE_METRIC_MISMATCH','path':doc_path+f'.fields.{metric}','metric':metric,'selected_header':str(declared),'verified_row_sum':str(sum(parts))}
            pallet_known=any((number(f.get('pallets',{}).get('value')) or 0)>0 for f in [fields,*[r['fields'] for r in doc['rows']]])
            if pallet_known and any('cartons' in r['fields'] for r in rows):
                if fields.get('carton_kind',{}).get('value') not in {'pallet','loose'} and any(r['fields'].get('carton_kind',{}).get('value') not in {'pallet','loose'} and not no_cartons_selected(r['fields'],fields) for r in rows):
                    yield {'code':'PACKAGING_SCOPE_UNRESOLVED','path':doc_path,'fields':['carton_kind','pallet_cartons','loose_cartons']}
        # A mark block continues below its bound cell; label-only lines left out of the
        # bound mark are pointed out for the model to re-judge (user rule: copy them).
        for position,doc in enumerate(payload.get('documents',[])):
            doc_path=doc.get('source_path',f'$.documents[{position}]')
            item=doc['fields'].get('shipping_mark')
            labels=self.mark_labels_left_out(item) if isinstance(item,dict) else []
            if labels:
                yield {'code':'MARK_LABELS_NOT_COPIED','path':doc_path+'.fields.shipping_mark','fields':['shipping_mark'],
                       'reason':'label_lines_below_bound_mark_not_in_value','labels':labels}
        # A master row with a brand judgement but no brand type: the master's brand-type
        # column (a declaration element) may have been given as a goods brand judgement.
        for position,doc in enumerate(payload.get('documents',[])):
            if doc['role']!='product_master':continue
            for ri,row in enumerate(doc['rows']):
                if row['kind']=='mapping' and row['fields'].get('brand_status') and not row['fields'].get('brand_type'):
                    yield {'code':'MASTER_BRAND_TYPE_NOT_BOUND','path':row.get('source_path',doc.get('source_path',f'$.documents[{position}]')+f'.rows[{ri}]'),
                        'fields':['brand_type','brand_status'],'reason':'master_row_has_brand_status_but_no_brand_type'}
        yield from self.required_semantic_reviews(payload)
        # Cell-level completeness guard (P1): last, so earlier findings keep their order.
        if getattr(self,'book',None) is not None and cell_guard_enabled():
            yield from self.coverage_diagnostics(payload)

    def text_cell(self,ws,cell):
        from openpyxl.utils.cell import coordinate_from_string,column_index_from_string
        letters,number_=coordinate_from_string(cell.anchor)
        source=ws.cell(number_,column_index_from_string(letters))
        if source.data_type in {'n','f','b','d'} or isinstance(source.value,(int,float,Decimal,dt.date,dt.datetime)):return False
        return not re.fullmatch(r'[\s\d.,:%/*×xX+\-=()（）]+',str(source.value or ''))

    def referenced_cells(self,node,sheet):
        """Source coordinates a bound fact cites: field refs, measurement and
        interpretation evidence, and a package group's merged range."""
        from openpyxl.utils.cell import range_boundaries,get_column_letter
        found=set()
        def walk(item):
            if isinstance(item,dict):
                ref=item.get('ref')
                if isinstance(ref,dict) and not self.visual_ref(ref,sheet):
                    try:found.update((ref.get('sheet',sheet),c) for c in self.source_coordinates(ref,sheet))
                    except (ValueError,KeyError,TypeError):pass
                identity=item.get('identity')
                if isinstance(item.get('range'),str) and isinstance(identity,list) and len(identity)==3:
                    try:
                        left,top,right,bottom=range_boundaries(item['range'])
                        found.update((identity[1],f'{get_column_letter(c)}{r}') for r in range(top,bottom+1) for c in range(left,right+1))
                    except (ValueError,TypeError):pass
                for value in item.values():walk(value)
            elif isinstance(item,list):
                for value in item:walk(value)
        walk(node)
        return found

    def coverage_diagnostics(self,payload):
        """Cell-level completeness (route v1.1 §6.2, R9 E901/105): each non-empty cell of
        a goods row, merged-inherited ones included, is cited by some field or declared
        irrelevant by the model. Only the uncovered cells are listed, one finding per
        column; the program never decides which field a cell belongs to."""
        anchor_maps={}
        for doc in payload.get('documents',[]):
            if doc.get('role') not in GOODS_ROLES:continue
            declarations=getattr(self,'coverage',{}).get(doc.get('source_path'),CoverageDeclarations())
            goods=[r for r in doc['rows'] if r['kind']=='goods' and not r['anchor'].get('visual')
                   and isinstance(r['anchor'].get('row'),int) and r['anchor'].get('sheet') in self.book.sheetnames]
            by_sheet={}
            for row in goods:by_sheet.setdefault(row['anchor']['sheet'],[]).append(row)
            for name,rows in by_sheet.items():
                shared=self.referenced_cells(doc.get('fields',{}),name)
                ws=self.book[name]
                if name not in anchor_maps:anchor_maps[name]=merged_anchor_map(ws)
                columns_declared=dict(declarations.columns)
                # Text cells only (spec 6.2 notice targets text fields such as 规格、型号、柜号):
                # numbers and formulas are already held by the arithmetic and conservation checks.
                cells={row['anchor']['row']:[c for c in worksheet_row_cells(ws,row['anchor']['row'],anchor_maps[name]) if self.text_cell(ws,c)]
                       for row in rows}
                referenced={row['anchor']['row']:{c for sh,c in self.referenced_cells(row,name) if sh==name} for row in rows}
                gaps=uncovered_by_column(document=doc['id'],sheet=name,rows=cells,referenced=referenced,
                    declarations=CoverageDeclarations(columns_declared,declarations.cells),
                    shared_referenced={c for sh,c in shared if sh==name},
                    header_of=lambda column,first=min(cells),ws=ws,amap=anchor_maps[name]:header_text_above(ws,column,first,anchor_map=amap))
                by_row={row['anchor']['row']:row for row in rows}
                for gap in gaps:
                    yield {'code':CELL_GUARD_CODE,'path':doc['source_path'],'reason':'goods_row_source_cells_not_cited_or_declared',
                        'sheet':name,'column':gap.column,'source_rows':list(gap.rows),'samples':list(gap.samples),
                        'header':gap.header,'affected_rows':[{'path':by_row[r]['source_path']} for r in gap.rows]}

    def package_membership_reviews(self,document):
        """Locate every member of a model-selected group for the one repair.

        This describes existing selections, not inferred group membership.
        Only explicit per-row model patches can bind a missing identity. Keep
        the consumer's literal-ID alternative and its container/ID conflicts.
        """
        goods=[r for r in document['rows'] if r['kind']=='goods'];seen=set()
        if not goods:return
        position=lambda r:(r['anchor'].get('sheet'),r['anchor'].get('row'))
        anchors=lambda g:{(a.get('sheet'),a.get('row')) for a in g.get('coverage_anchors',[])}
        raw_documents=(getattr(self,'source_payload',None) or {}).get('documents',[])
        di=next((i for i in range(len(raw_documents)) if document.get('source_path')==f'$.documents[{i}]'),None)
        indexes={f'$.documents[{di}].rows[{i}]':i for i in range(len(raw_documents[di].get('rows',[])))} if di is not None else {}
        for owner in goods:
            group=owner.get('package_group',{});identity=tuple(group.get('identity',[]));wanted=anchors(group)
            if not identity or identity in seen or len(wanted)<2:continue
            seen.add(identity);peers=[r for r in goods if position(r) in wanted];peer_positions={position(r) for r in peers}
            ids={r['fields'].get('package_id',{}).get('value') for r in peers}
            containers={r['fields'].get('container',{}).get('value') for r in peers}-{None,''}
            same=lambda r:bool(r.get('package_group',{}).get('evidence')) and r.get('package_group',{}).get('provenance')=='model_interpretation' \
                and tuple(r['package_group'].get('identity',[]))==identity and anchors(r['package_group'])==wanted
            literal_id=len(ids)==1 and not ids&{None,''}
            conflicts=[name for name,values in (('container',containers),('package_id',ids-{None,''})) if len(values)>1]
            if len(peers)==len(wanted) and not conflicts and (literal_id or all(same(r) for r in peers)):continue
            members=[];measurements=[]
            for peer in peers:
                path=peer['source_path'];current=peer.get('package_group',{})
                members.append({'document':di,'row':indexes.get(path),'path':path,'anchor':peer['anchor'],
                    'group_status':'same_selected_group' if same(peer) else 'different_selected_group' if current else 'not_selected',
                    'identity_field_paths':[path+'.fields.'+key for key in ('package_id','container') if peer['fields'].get(key)],
                    'group_path':path+'.package_group' if current else None})
                measurements.extend(path+'.fields.'+key for key,item in peer['fields'].items() if key in PACKAGING_METRICS
                    and item.get('measurement',{}).get('scope')=='package' and anchors(item['measurement'])==wanted)
            yield {'code':'PACKAGING_GROUP_UNRESOLVED','path':owner['source_path']+'.package_group',
                'reason':'selected_group_membership_incomplete_or_conflicting','fields':['package_group','package_id','container'],
                'selected_group_path':owner['source_path']+'.package_group','member_targets':members,
                'unlocated_member_anchors':[a for a in group['coverage_anchors'] if (a['sheet'],a['row']) not in peer_positions],
                'conflicting_fields':conflicts,'related_measurement_paths':measurements,
                'repair_contract':{'collection':'repairs','targets':'member_targets','one_per_document_row':True,
                    'explicit_model_selection_required':True,'unresolved_conflicts_retained':True}}

    def package_metric_reviews(self,document):
        """Ask about incomplete measurements within an already chosen group.

        The physical group and each numeric meaning are model selections. This
        check neither interprets a merged cell nor promotes a row value to a
        shared value; the same bounded repair must supply that decision.
        """
        goods=[r for r in document['rows'] if r['kind']=='goods'];seen=set()
        position=lambda row:(row['anchor'].get('sheet'),row['anchor'].get('row'))
        for row in goods:
            group=row.get('package_group',{});identity=tuple(group.get('identity',[]))
            if not identity or identity in seen:continue
            seen.add(identity)
            members={(a['sheet'],a['row']) for a in group['coverage_anchors']}
            peers=[r for r in goods if position(r) in members]
            if len(members)<2 or len(peers)!=len(members) or any(tuple(r.get('package_group',{}).get('identity',[]))!=identity for r in peers):continue
            for metric in ('cartons','net_weight','gross_weight','volume'):
                header=document['fields'].get(metric,{}).get('measurement',{})
                if header.get('scope')=='document' and header.get('basis')=='total' and header.get('evidence'):continue
                selected=[];covered=set()
                for peer in peers:
                    key=metric if metric in peer['fields'] else {'net_weight':'per_carton_net','gross_weight':'per_carton_gross'}.get(metric)
                    item=peer['fields'].get(key,{})
                    if not item:continue
                    path=peer['source_path']+'.fields.'+key;selected.append(path);m=item.get('measurement',{})
                    if not m.get('evidence') or m.get('basis') not in {'total','per_carton','per_pallet'}:continue
                    if m.get('scope')=='row':covered.add(position(peer))
                    elif m.get('scope')=='document':covered.update(members)
                    elif m.get('scope')=='package':
                        declared={(a.get('sheet'),a.get('row')) for a in m.get('coverage_anchors',[])}
                        if declared==members:covered.update(members)
                if selected and not members<=covered:
                    yield {'code':'PACKAGING_SCOPE_UNRESOLVED','path':selected[0]+'.measurement','metric':metric,
                        'reason':'confirmed_physical_group_metric_coverage_incomplete','fields':[metric,'package_group'],
                        'group_ref':group['ref'],'member_anchors':group['coverage_anchors'],
                        'uncovered_anchors':[{'sheet':sh,'row':n} for sh,n in sorted(members-covered)],
                        'selected_field_paths':selected,
                        'repair_choices':['confirm_original_shared_scope_basis_and_all_members',
                            'select_independently_evidenced_row_measurements_or_leave_missing_unresolved'],
                        'constraint':'source_total_stays_total_do_not_multiply_by_pallet_count_without_per_pallet_evidence'}

    def shipment_metric_reviews(self,document):
        """Use the consumer's actual coverage, even if no group was proposed.

        Existing source coordinates/merged extents describe structure only.
        They neither create a physical group nor decide a carton class.
        """
        from .business import packaging
        goods=[r for r in document['rows'] if r['kind']=='goods']
        if not goods:return
        prepared=[{**r,'doc_id':document['id'],'packing_rows':[r]} for r in goods]
        coverage={}
        packaging(prepared,[document],[],document['source'],prepared,coverage_review=coverage)
        raw_documents=(getattr(self,'source_payload',None) or {}).get('documents',[])
        default_sheet=next((raw.get('sheet') for i,raw in enumerate(raw_documents)
            if isinstance(raw,dict) and document['source_path']==f'$.documents[{i}]'),None)
        metrics={'net_weight','gross_weight','volume'}
        if any('cartons' in x['fields'] for x in [document,*goods]):metrics.add('cartons')
        for metric in sorted(metrics):
            missing=set(coverage[metric]['uncovered'])
            if not missing:continue
            selections=[];extents=[];seen=set()
            equivalent={'net_weight':'per_carton_net','gross_weight':'per_carton_gross'}.get(metric)
            for target in [document,*document['rows']]:
                for key in (metric,equivalent):
                    item=target['fields'].get(key,{})
                    if not item:continue
                    selections.append({'path':target['source_path']+'.fields.'+key,'ref':item.get('ref'),
                        'scope':item.get('measurement',{}).get('scope'),'basis':item.get('measurement',{}).get('basis')})
                    ref=item.get('ref')
                    if self.book is None or not isinstance(ref,dict):continue
                    sheet=ref.get('sheet',default_sheet)
                    try:coords=self.source_coordinates(ref,sheet)
                    except (ValueError,KeyError,TypeError):continue
                    ws=self.book[sheet]
                    for coordinate in coords:
                        cell=ws[coordinate];merged=next((r for r in ws.merged_cells.ranges if coordinate in r),None)
                        extent=str(merged) if merged else coordinate
                        if (sheet,extent) in seen:continue
                        seen.add((sheet,extent));top,bottom=(merged.min_row,merged.max_row) if merged else (cell.row,cell.row)
                        extents.append({'sheet':sheet,'range':extent,'merged':merged is not None,
                            'goods_anchors':[r['anchor'] for r in goods if r['anchor'].get('sheet')==sheet and type(r['anchor'].get('row')) is int and top<=r['anchor']['row']<=bottom]})
            yield {'code':'PACKAGING_SCOPE_UNRESOLVED','path':document['source_path']+'.fields.'+metric,
                'reason':'actual_goods_metric_coverage_incomplete','metric':metric,'fields':[metric,'package_group','carton_kind'],
                'uncovered_rows':[{'path':r['source_path'],'anchor':r['anchor']} for r in goods if r['id'] in missing],
                'selected_fields':selections,'source_extents':extents,
                'repair_choices':['select_source_bound_group_and_complete_measurement_scope_if_shared',
                    'select_independent_original_row_values_or_an_explicit_document_total',
                    'retain_real_goods_and_report_missing_or_uncertain_when_no_evidence'],
                'constraint':'merged_extent_is_not_a_group_decision; recheck_carton_kind_from_full_source_not_blank_cells; never_copy_or_apportion_a_value'}

    def customs_count_reviews(self,document):
        """Review explicit exception choices using the same metric consumer.

        A default source description adds no new semantic choice. An unresolved
        exception retains only its actual selected members for the existing
        single repair and scoped draft/cache handling.
        """
        from .business import packaging,customs_count
        if document['role']=='notice':
            choice=document['fields'].get('customs_count_basis')
            if choice and choice.get('condition')=='explicit_customs_instruction' and customs_count_decision(choice)!='cartons':
                yield {'code':'CUSTOMS_COUNT_EXCEPTION_REVIEW','path':document['source_path']+'.interpretations',
                    'fields':['customs_count_basis'],'reason':'explicit_customs_instruction_must_be_written_for_customs',
                    'count_choice':copy.deepcopy(choice),'applicable_scope':'only_goods_linked_to_this_notice'}
            return
        goods=[r for r in document['rows'] if r['kind']=='goods']
        prepared=[{**r,'fields':{**document['fields'],**r['fields']},'doc_id':document['id'],'packing_rows':[r]} for r in goods]
        selections={}
        for row in prepared:
            choice=row['fields'].get('customs_count_basis')
            if choice is None:continue
            basis=customs_count_decision(choice)
            condition=choice.get('condition') if isinstance(choice.get('condition'),str) else None
            selections.setdefault((basis,condition),[]).append(row)
        for (basis,condition),members in selections.items():
            if condition=='explicit_customs_instruction' and basis!='cartons':
                # Leaving the carton default is a high-impact choice: have it confirmed once.
                yield {'code':'CUSTOMS_COUNT_EXCEPTION_REVIEW','path':document['source_path']+'.interpretations',
                    'fields':['customs_count_basis'],'reason':'explicit_customs_instruction_must_be_written_for_customs',
                    'affected_rows':[{'path':r['source_path'],'anchor':r['anchor']} for r in members]}
            coverage={};physical=packaging(members,[document],[],document['source'],prepared,coverage_review=coverage)
            result=customs_count(members,physical,[],document['source'])
            if result['package_count'] is not None:continue
            metrics={'cartons':['cartons'],'pallets':['pallets'],'source_count':['customs_package_count'],
                'outer_packages':([] if result['count_all_loose'] else ['pallets'])+([] if result['count_no_cartons'] else ['loose_cartons'])}.get(basis,[])
            missing={rid for key in metrics for rid in coverage[key]['uncovered']}
            affected=[r for r in members if r['id'] in missing] or members
            yield {'code':'CUSTOMS_COUNT_UNRESOLVED','path':document['source_path']+'.interpretations',
                'fields':['customs_count_basis',*metrics],
                'affected_rows':[{'path':r['source_path'],'anchor':r['anchor']} for r in affected],
                'reason':'explicit_customs_count_choice_requires_bound_purpose_and_complete_applicable_count',
                'constraint':'source_outer_packaging_meaning_is_not_customs_authority; retain_real_goods_and_original_values'}

    def required_semantic_reviews(self,payload):
        """Review omissions in model-selected facts, without filling any value.

        These checks run on the first partial parse too, so structural and
        semantic defects share the same single repair request.
        """
        from .business import confirmed_target
        for position,doc in enumerate(payload.get('documents',[])):
            path=doc.get('source_path',f'$.documents[{position}]');header=doc['fields']
            goods=[r for r in doc['rows'] if r['kind']=='goods']
            if doc['role']=='shipping_order' and any(header.get(k) for k in ('loading_port_cn','loading_port_display')) \
                    and not header.get('loading_port',{}).get('value'):
                yield {'code':'SOURCE_FIELD_DEPENDENCY_UNRESOLVED','path':path+'.fields',
                    'fields':['loading_port','loading_port_cn','loading_port_display'],
                    'reason':'port_display_requires_original_canonical_loading_port_from_this_shipping_order',
                    'repair_choices':['bind_original_port_value_and_ref_before_display_interpretation',
                        'withdraw_wrong_display_selection_and_report_absent_or_uncertain_original_port'],
                    'constraint':'no_PL_trade_term_location_or_other_document_substitution'}
            if doc['role']=='supplement':
                for row in doc['rows']:
                    if row['kind']!='mapping':continue
                    yield {'code':'SOURCE_ROW_ROLE_UNRESOLVED','path':row['source_path'],
                        'fields':sorted(row['fields']),
                        'reason':'supplement_mapping_is_not_a_consumed_row_correction',
                        'repair_choices':['correction_for_explicit_goods_amendment_with_bound_target_keys',
                            'header_for_genuinely_document_wide_fields_or_note_for_information_only'],
                        'constraint':'model_selects_original_role_and_scope; no_automatic_mapping_conversion_or_business_key_join'}
            if doc['role'] in {'invoice','invoice_packing'}:
                candidates=[r for r in goods if {'net_weight','gross_weight','volume'}<={**header,**r['fields']}.keys()
                    and any(k in header or k in r['fields'] for k in ('cartons','pallets','customs_package_count'))]
                choice=header.get('packing_role',{})
                reference_only=choice.get('value')=='reference_only' and choice.get('provenance')=='model_interpretation' and bool(choice.get('evidence'))
                contradictory=bool(choice) and (choice.get('value')=='unknown' or
                    (choice.get('value')=='actual_shipment')!=(doc['role']=='invoice_packing'))
                contradictory=contradictory or header.get('invoice_role',{}).get('value') in {'not_invoice','unknown'}
                if contradictory or doc['role']=='invoice' and candidates and not reference_only:
                    yield {'code':'DOCUMENT_CAPABILITY_UNRESOLVED','path':path+'.role',
                        'fields':sorted(PACKAGING_METRICS|{'packing_role','invoice_role'}),
                        'affected_rows':[{'path':r['source_path'],'anchor':r['anchor']} for r in candidates or goods],
                        'reason':'invoice_has_selected_packing_facts_but_no_explicit_packing_capability_decision',
                        'repair_choices':['document_role_invoice_packing_with_evidenced_packing_role_actual_shipment',
                            'document_role_packing_only_with_same_patch_evidenced_invoice_role_not_invoice_and_packing_role_actual_shipment',
                            'retain_invoice_with_evidenced_packing_role_reference_only_or_unknown_and_unresolved'],
                        'same_patch_dependencies':'if_actual_packing_confirm_every_selected_metric_scope_basis_evidence_and_all_physical_members; retain_every_goods_row_once'}
            if doc['role']=='notice':yield from self.customs_count_reviews(doc)
            if doc['role'] not in {'invoice','invoice_packing','packing','direct_supply'}:
                if 'customs_count_basis' in doc['fields'] and customs_count_decision(doc['fields']['customs_count_basis'])=='unknown':
                    yield {'code':'CUSTOMS_COUNT_UNRESOLVED','path':doc['source_path']+'.interpretations',
                        'fields':['customs_count_basis'],'reason':'explicit_count_purpose_not_confirmed_for_linked_document_scope'}
                continue
            packing=document_has_role(doc,'packing') or doc['role']=='direct_supply'
            if packing:yield from self.customs_count_reviews(doc)
            carton_conflicts=pallet_carton_conflicts(doc) if packing else set()
            if document_has_role(doc,'invoice'):
                ordinary_address=any(i.get('draft_policy',{}).get('rule')=='ordinary_buyer_address'
                    and doc['id'] in i['draft_policy']['documents'] for i in payload.get('issues',[]))
                missing=[(r,[key for key in ('buyer','buyer_address')
                    if not (key=='buyer_address' and ordinary_address)
                    and not (r['fields'].get(key) or header.get(key) or {}).get('value')]) for r in goods]
                # User-confirmed: a bound buyer with no address is a general notice, not a check.
                missing=[(r,[k for k in keys if k!='buyer_address' or 'buyer' in keys]) for r,keys in missing]
                missing=[(r,keys) for r,keys in missing if keys]
                if missing:
                    buyer_missing=any('buyer' in keys for _,keys in missing)
                    yield {'code':'ESSENTIAL_BUYER_MISSING' if buyer_missing else 'BUYER_ADDRESS_SOURCE_REVIEW','path':path+'.fields',
                        'fields':sorted({key for _,keys in missing for key in keys}),
                        'affected_rows':[{'path':r['source_path'],'fields':keys} for r,keys in missing],
                        'reason':'final_invoice_transaction_customer_requires_original_role_evidence' if buyer_missing else 'select_original_buyer_address_or_explicitly_report_ordinary_contact_absence',
                        'repair_choices':['select_original_transaction_customer_and_address_at_their_actual_shared_or_row_scope',
                            'keep_empty_and_report_missing_or_uncertain_if_this_invoice_has_no_confirming_evidence',
                            'buyer_address_missing_with_bound_buyer_is_general_non_draft_notice_not_a_required_value'],
                        'constraint':'no_label_mapping_or_notice_consignee_shipper_beneficiary_historical_customer_substitution'}
            for pending in payload.get('quarantined_rows',[]):
                if pending.get('source_path','').startswith(path+'.rows['):
                    yield {'code':'CLASSIFICATION_SEMANTIC_REVIEW','path':pending['source_path'],
                           'if_goods_required':['unit','factory_or_related_source','identifier_role','measurement_scope_basis_coverage'],
                           'reason':'classify_from_original_then_complete_goods_contract_in_this_same_repair_do_not_delete_missing_value_goods'}
            for ri,row in enumerate(doc['rows']):
                if row['kind']!='goods':continue
                row_path=row.get('source_path',path+f'.rows[{ri}]');fields={**header,**row['fields']}
                if fields.get('mode',{}).get('value')=='purchase_tax_conversion' \
                        and fields.get('purchase_amount_scope',{}).get('value')=='current_shipment':
                    amount=fields.get('purchase_amount',{}).get('value')
                    price=fields.get('purchase_unit_price',{}).get('value')
                    has_purchase=amount not in (None,'') or price not in (None,'') and fields.get('quantity') and fields.get('unit')
                    missing=[] if has_purchase else ['purchase_amount_or_purchase_unit_price_with_original_quantity_unit']
                    missing.extend(k for k in ('purchase_currency','purchase_tax_included','purchase_amount_scope') if not fields.get(k,{}).get('value'))
                    if missing and confirmed_target(fields) is None:
                        yield {'code':'SOURCE_FIELD_DEPENDENCY_UNRESOLVED','path':row_path+'.fields',
                            'fields':['mode','quantity','unit','unit_price','amount','currency','total_amount','total_quantity',
                                'purchase_amount','purchase_unit_price','purchase_currency','purchase_tax_included','purchase_amount_scope'],
                            'missing_dependencies':missing,
                            'reason':'purchase_mode_requires_explicit_current_shipment_purchase_facts_not_sales_fields',
                            'repair_choices':['bind_original_purchase_amount_or_per_original_unit_purchase_price_and_currency_with_tax_and_scope_evidence',
                                'retain_missing_for_explicit_related_purchase_order_or_supplement_without_guessing'],
                            'constraint':'model_reviews_price_material_specification_name_and_total_roles_together; no_sales_price_currency_or_whole_PO_fallback'}
                if fields.get('quantity') and not fields.get('unit',{}).get('value'):
                    yield {'code':'ESSENTIAL_UNIT_MISSING','path':row_path+'.fields.unit',
                           'reason':'read_original_unit_and_its_header_or_block_scope_no_inference_from_packing'}
                if document_has_role(doc,'invoice') and number(fields.get('amount',{}).get('value')) is None \
                        and not (number(fields.get('quantity',{}).get('value')) is not None and number(fields.get('unit_price',{}).get('value')) is not None):
                    yield {'code':'ESSENTIAL_AMOUNT_MISSING','path':row_path+'.fields.amount','fields':['amount','quantity','unit_price','unit'],
                           'reason':'select_original_amount_or_original_quantity_and_price_including_explicit_zero_token_in_source_text_never_default_zero'}
                # Notes, templates and unshipped models are not goods; a real zero amount stays
                # (spec 3.3, prompt). No quantity and a zero amount (run2 E901 rows 21-22): the
                # model confirms the row's class; the program does not reclassify it.
                if document_has_role(doc,'invoice') and not number(fields.get('quantity',{}).get('value'))                         and number(fields.get('amount',{}).get('value'))==0:
                    yield {'code':'CLASSIFICATION_SEMANTIC_REVIEW','path':row_path,'fields':['quantity','amount'],
                           'reason':'goods_row_without_quantity_and_zero_amount_confirm_shipped_goods'}
                factory_scope=fields.get('factory_scope',{})
                deferred_factory=factory_scope.get('value')=='requires_related_source' and factory_scope.get('provenance')=='model_interpretation' and bool(factory_scope.get('evidence'))
                if any(fields.get(k) for k in ('quantity','model','product_id')) and not any(fields.get(k,{}).get('value') for k in ('factory','factory_id')) and not deferred_factory:
                    yield {'code':'FACTORY_IDENTITY_UNRESOLVED','path':row_path+'.fields',
                           'fields':['factory','factory_id'],'reason':'identify_actual_factory_from_source_context_or_report_missing'}
                # An identifier's owner annotation is a note, not a check (spec 17A.2):
                # product matching relies on factory and category, not on product_id_kind.
                if not packing:continue
                for metric in sorted(PACKAGING_METRICS & row['fields'].keys()):
                    m=row['fields'][metric].get('measurement',{})
                    if m.get('scope') not in {'row','package','document'} or m.get('basis') not in {'total','per_carton','per_pallet'} or not m.get('evidence'):
                        yield {'code':'PACKAGING_SCOPE_UNRESOLVED','path':row_path+'.fields.'+metric+'.measurement',
                               'reason':'numeric_value_without_confirmed_scope_basis_and_evidence'}
                    elif m['scope']=='package' and not m.get('coverage_anchors'):
                        yield {'code':'PACKAGING_GROUP_UNRESOLVED','path':row_path+'.fields.'+metric+'.measurement.coverage_anchors'}
                    if m.get('basis') in {'per_pallet','per_carton'}:
                        count_key='pallets' if m['basis']=='per_pallet' else 'cartons'
                        if measurement_count(doc,row,count_key,m)['value'] is None:
                            yield {'code':'PALLET_BASIS_MISSING' if count_key=='pallets' else 'PACKAGING_SCOPE_UNRESOLVED',
                                   'path':row_path+'.fields.'+metric+'.measurement',
                                   'fields':[count_key] if m.get('scope')=='row' else [count_key,'package_group'],
                                   'reason':'per_unit_multiplier_requires_same_confirmed_physical_scope',
                                   'per_unit_fact':{'metric':metric,**row['fields'][metric]},
                                   'instruction':'请补全原件中的'+('托数' if count_key=='pallets' else '箱数')+
                                       '计数事实（原值、来源、measurement的scope/basis及实际覆盖），使其适用于所附每单位量；'
                                       '范围由原件判断，无法确认则保留未确定。'+
                                       ('当前每单位量已确认为row范围，不要求另造package_group。' if m.get('scope')=='row' else '')}
                carton_kind=fields.get('carton_kind',{}).get('value')
                if row.get('id') in carton_conflicts:
                    yield {'code':'PACKAGING_CLASSIFICATION_CONFLICT','path':row_path+'.interpretations','fields':['carton_kind','package_group'],
                           'reason':'loose_classification_overlaps_model_confirmed_pallet_scope_review_source_not_blank_pallet_cell' if carton_kind=='loose'
                               else 'pallet_classification_outside_every_confirmed_pallet_scope_check_row_level_loose_or_missing_group_member'}
                if fields.get('cartons') and carton_kind not in {'pallet','loose'}:
                    yield {'code':'PACKAGING_SCOPE_UNRESOLVED','path':row_path+'.interpretations',
                           'fields':['carton_kind'],'reason':'carton_classification_required_even_without_selected_pallet_count'}
                per_pallet=any(x.get('measurement',{}).get('basis')=='per_pallet' for x in row['fields'].values())
                group=row.get('package_group',{})
                shared_measure={'scope':'package','coverage_anchors':group.get('coverage_anchors',[])}
                shared_count=measurement_count(doc,row,'pallets',shared_measure)['value'] if group else None
                if (carton_kind=='pallet' or per_pallet) and shared_count is None and not fields.get('pallets'):
                    yield {'code':'PALLET_BASIS_MISSING','path':row_path,
                           'fields':['pallets','package_group','package_id'],'reason':'read_actual_count_or_source_continuous_range_and_complete_scope_no_guessed_count'}
            if packing:
                yield from self.package_membership_reviews(doc)
                yield from self.package_metric_reviews(doc)
                yield from self.shipment_metric_reviews(doc)
                for metric in sorted(PACKAGING_METRICS & header.keys()):
                    m=header[metric].get('measurement',{})
                    if m.get('scope')!='document' or m.get('basis')!='total' or not m.get('evidence'):
                        yield {'code':'PACKAGING_SCOPE_UNRESOLVED','path':path+'.fields.'+metric+'.measurement',
                               'reason':'document_metric_requires_explicit_total_scope_and_evidence'}
            if document_has_role(doc,'invoice'):
                conflicts=[i['source_issue_index'] for i in payload.get('issues',[]) if i.get('kind')=='conflict'
                    and 'source_issue_index' in i and not i.get('review')]
                missing_amount=any(number(r['fields'].get('amount',{}).get('value')) is None
                    and not (number(r['fields'].get('quantity',{}).get('value')) is not None and number(r['fields'].get('unit_price',{}).get('value')) is not None) for r in goods)
                if (conflicts or missing_amount) and header.get('total_amount'):
                    yield {'code':'SOURCE_AMOUNT_SCOPE_REVIEW','path':path+'.fields',
                           'issue_indexes':conflicts,'fields':['total_amount','total_amount_scope']+[k for k in ('balance_due','deposit_amount') if header.get(k)],
                           'constraint':'do_not_expand_unrelated_payment_fields_to_fix_missing_goods_values',
                           'reason':'review_same_goods_value_conflict_versus_distinct_payment_scopes_without_changing_amounts' if conflicts else
                               'complete_missing_goods_amount_and_review_original_total_scope_in_same_repair_before_reconciliation'}


def relation_fact(documents,reference):
    """Resolve a model-selected fact pointer, never a value supplied by it."""
    if not isinstance(reference,dict) or set(reference)!={'document','row','field'}:return None
    doc=next((d for d in documents if d['id']==reference['document']),None)
    if doc is None:return None
    target=doc if reference['row'] is None else next((r for r in doc['rows'] if r['id']==reference['row']),None)
    if target is None or not isinstance(reference['field'],str):return None
    field=target['fields'].get(reference['field'])
    if not field or field.get('value') in (None,'') or not field.get('location') or field.get('provenance') not in {'source','visual_source','confirmed_supplement','recalculated_formula'}:return None
    return field


def product_identity_diagnostics(link,documents,relations,path='$'):
    """Validate the existing two-sided claim and locate every rejected pointer.

    Only this cargo, its confirmed Invoice goods and their document headers
    can establish its identity. A nearby note has no implied cargo scope.
    """
    errors=[]
    def problem(suffix,reason,**metadata):errors.append({'code':'PRODUCT_IDENTITY_EVIDENCE_REQUIRED','path':path+suffix,'reason':reason,**metadata})
    if link.get('identity_status')!='confirmed' or link.get('identifier_relation') not in {'same_system','different_systems','not_stated'}:
        problem('','explicit_identity_and_identifier_decision_required');return errors
    goods=link.get('goods_row');masters=link.get('master_rows',[])
    if not isinstance(masters,list) or len(masters)!=1:
        problem('.master_rows','unique_nominated_master_required');return errors
    if link.get('match_scope') not in {None,'factory_category','model'}:
        problem('.match_scope','factory_category_or_model_required');return errors
    source_ids={goods}
    for edge in relations.get('packing_links',[]):
        if edge.get('identity_status')=='confirmed' and edge.get('basis') and goods in edge.get('packing_rows',[]):source_ids.add(edge['invoice_row'])
    source_docs={d['id'] for d in documents if any(r['id'] in source_ids for r in d['rows'])}
    master_row=next((r for d in documents if d['role']=='product_master' for r in d['rows'] if r['id']==masters[0] and r['kind']=='mapping'),None)
    if master_row is None:
        problem('.master_rows','bound_product_master_required');return errors
    scope={'goods_rows':sorted(x for x in source_ids if isinstance(x,str)),'header_documents':sorted(source_docs),'master_rows':masters}
    factory_keys={'factory','factory_id','factory_alias','production_company'}
    product_keys={'product_id','model','customs_model','description','specification','product_name','keywords','model_rule'}
    diagnostic_fields=factory_keys|product_keys|{'hs_code','material','use','origin','supply_place','unit','quantity','amount','currency'}
    def available(allowed):
        return [{'document':d['id'],'row':None if target is d else target['id'],
                 'fields':[key for key in sorted(allowed&target['fields'].keys())
                    if relation_fact(documents,{'document':d['id'],'row':None if target is d else target['id'],'field':key})]}
            for d in documents for target in [d,*d['rows']]
            if (target is d and d['id'] in source_docs or target is not d and target['id'] in source_ids|set(masters))
            and any(key in target['fields'] for key in allowed)]
    for key,allowed in (('factory_evidence',factory_keys),('product_evidence',product_keys)):
        refs=link.get(key)
        if not isinstance(refs,list) or not refs:
            problem('.'+key,'two_sided_bound_evidence_required',allowed_fields=sorted(allowed),allowed_scope=scope);continue
        master=[];own=[]
        for i,ref in enumerate(refs):
            if not relation_fact(documents,ref) or ref['field'] not in allowed:
                metadata={'selected_field':ref['field']} if isinstance(ref,dict) and isinstance(ref.get('field'),str) and ref['field'] in diagnostic_fields else {'selected_field_type':type(ref.get('field') if isinstance(ref,dict) else None).__name__}
                problem(f'.{key}[{i}]','bound_identity_field_required',allowed_fields=sorted(allowed),allowed_scope=scope,
                    available_bound_fields=available(allowed),**metadata);continue
            if ref['row']==masters[0]:master.append(ref)
            elif ref['row'] in source_ids or ref['row'] is None and ref['document'] in source_docs:own.append(ref)
            else:problem(f'.{key}[{i}]','identity_evidence_outside_cargo_or_selected_master_scope',reference=copy.deepcopy(ref),allowed_scope=scope)
        if not master or not own:problem('.'+key,'both_cargo_and_master_evidence_required',allowed_scope=scope)
        if key=='factory_evidence':
            left={norm(relation_fact(documents,r)['value']) for r in own if r['field']=='factory_id'}
            right={norm(relation_fact(documents,r)['value']) for r in master if r['field']=='factory_id'}
            if left and right and left!=right:problem('.'+key,'explicit_factory_id_conflict')
        if key=='product_evidence' and link.get('match_scope')=='factory_category':
            if not any(r['field'] in {'product_name','keywords'} for r in master):problem('.'+key,'master_category_evidence_required')
            if not any(r['field'] in {'model','customs_model','description','specification','product_name'} for r in own):problem('.'+key,'cargo_category_or_specification_evidence_required')
            if master_row['fields'].get('model_rule') and not any(r['field']=='model_rule' for r in master):problem('.'+key,'explicit_master_model_rule_must_be_reviewed')
    for row in (r for d in documents for r in d['rows'] if r['id'] in source_ids):
        f=row['fields'];kind=f.get('product_id_kind',{})
        if kind.get('value')=='master_id' and kind.get('provenance')=='model_interpretation' and kind.get('evidence'):
            if f.get('product_id') and master_row['fields'].get('product_id') and norm(f['product_id']['value'])!=norm(master_row['fields']['product_id']['value']):problem('.identifier_relation','explicit_same_system_identifier_conflict')
    return errors


def product_identity_evidence(link,documents,relations):
    return not product_identity_diagnostics(link,documents,relations)


def issue_review_fact(documents,reference):
    """Existing bound source interpretations are evidence, never new values.

    Product identity deliberately continues using literal relation_fact only.
    """
    fact=relation_fact(documents,reference)
    if fact is not None:return fact
    if not isinstance(reference,dict) or set(reference)!={'document','row','field'}:return None
    doc=next((d for d in documents if d['id']==reference['document']),None)
    target=doc if reference['row'] is None else next((r for r in (doc or {}).get('rows',[]) if r['id']==reference['row']),None)
    if target is None or not isinstance(reference['field'],str):return None
    fact=target['fields'].get(reference['field'],{})
    if fact.get('provenance')=='model_interpretation' and fact.get('value') not in (None,'') and fact.get('reason') and fact.get('evidence') \
            and all(e.get('provenance') in {'source','visual_source','recalculated_formula'} and e.get('location') and e.get('raw_sha256')==doc.get('raw_sha256') for e in fact['evidence']):
        return fact
    if fact.get('provenance')=='model_inference' and fact.get('value') not in (None,'') and fact.get('reason') and (fact.get('pl_text') or fact.get('evidence') or fact.get('source_evidence')):
        return fact
    if reference['field']=='package_group':
        group=(target or {}).get('package_group',{})
        if group.get('provenance')=='model_interpretation' and group.get('evidence') and group.get('identity'):
            count=measurement_count(doc,target,'pallets',{'scope':'package','coverage_anchors':group.get('coverage_anchors',[])})
            if count['value'] is not None:return {'value':str(count['value']),'provenance':'derived','source_evidence':copy.deepcopy(count['evidence']),'location':json.dumps(group['identity'],ensure_ascii=False)}
    return None


def contract_shape(item,required,optional=()):
    """Safe shape only: do not echo rejected key names or their values."""
    allowed=set(required)|set(optional)
    return {'item_type':type(item).__name__,'required_fields':sorted(required),'allowed_fields':sorted(allowed),
        **({'missing_fields':sorted(set(required)-set(item)),
            'present_field_types':{k:type(item[k]).__name__ for k in sorted(set(item)&allowed)},
            'unexpected_key_count':len(set(item)-allowed)} if isinstance(item,dict) else {})}


_RELATION_ID_KEYS=frozenset({
    'invoice_row','packing_rows','packing_row','goods_row','master_rows','document',
    'target_documents','purchase_row','goods_rows','company_row','notice_document',
    'correction_row','target_rows','row',
})


def _is_exchange_doc(document):
    return isinstance(document,dict) and str(document.get('id','')).startswith('exchange:')


def compact_documents_for_prompt(documents):
    """Strip crop copies on extracted docs and render exchange sheets as compact tables."""
    exchange_count=sum(1 for d in documents if _is_exchange_doc(d))
    result=[]
    for d in documents:
        if not _is_exchange_doc(d):
            result.append({**d,'rows':[{k:v for k,v in r.items() if k not in {'source_cells','source_cells_complete'}} for r in d['rows']]})
            continue
        compact_fields={}
        for k,v in (d.get('fields') or {}).items():
            if isinstance(v,dict) and v.get('value') not in (None,''):
                compact_fields[k]={'value':v['value']}
        rows=d.get('rows') or []
        field_keys=[]
        seen_keys=set()
        has_non_goods=any(r.get('kind','goods')!='goods' for r in rows)
        has_pricing=any(r.get('pricing_group') for r in rows)
        for r in rows:
            for k,v in (r.get('fields') or {}).items():
                if k not in seen_keys and isinstance(v,dict) and v.get('value') not in (None,''):
                    seen_keys.add(k);field_keys.append(k)
        columns=['id','at']
        if has_non_goods:columns.append('kind')
        if has_pricing:columns.append('pricing_group')
        columns.extend(field_keys)
        table_rows=[]
        for r in rows:
            rid=str(r.get('id') or '')
            if exchange_count==1 and rid.startswith(str(d['id'])+':'):
                rid=rid.rsplit(':',1)[-1]
            anchor=r.get('anchor') if isinstance(r.get('anchor'),dict) else {}
            at=f"{anchor.get('sheet') or ''}!"+str(anchor.get('row') if anchor.get('row') is not None else '')
            entry=[rid,at]
            if has_non_goods:entry.append(r.get('kind','goods'))
            if has_pricing:entry.append(r.get('pricing_group') or '')
            rfields=r.get('fields') or {}
            for k in field_keys:
                val=rfields.get(k)
                entry.append(val.get('value','') if isinstance(val,dict) else '')
            table_rows.append(entry)
        # Separate the two PL header selections on this document. Keep their
        # literal source texts and let the model decide scope, SO and meaning.
        questions={}
        origin=compact_fields.get('origin_port')
        if origin:
            questions['origin_port_display']={'source_field':'origin_port','origin_text':origin['value']}
        for key in ('final_destination','discharge_port'):
            if destination:=compact_fields.get(key):
                questions['country']={'source_field':key,'pl_text':destination['value']}
                break
        result.append({
            'id':d['id'],'role':d['role'],'source':d.get('source'),
            **({'material_id':d['material_id']} if d.get('material_id') else {}),
            'exchange_compact_table':True,'fields':compact_fields,
            **({'pl_header_questions':questions} if questions else {}),
            'columns':columns,'rows':table_rows,
        })
    return result


def serialize_documents_for_prompt(documents):
    if not documents:return '[]'
    return json.dumps(evidence_context(compact_documents_for_prompt(documents)),ensure_ascii=False,separators=(',',':'))


def resolve_prompt_ids(node, documents, mapping=None, *, key=None):
    all_row_ids={r['id'] for d in documents for r in d.get('rows',[]) if r.get('id')}
    all_doc_ids={d['id'] for d in documents if d.get('id')}
    exchange_aliases={}
    for d in documents:
        did=str(d.get('id') or '')
        if not did:continue
        is_ex=_is_exchange_doc(d)
        for r in d.get('rows',[]):
            rid=str(r.get('id') or '')
            if not rid:continue
            short=rid.rsplit(':',1)[-1]
            anchor=r.get('anchor') if isinstance(r.get('anchor'),dict) else {}
            anchor_str=f"{anchor.get('sheet')}!{anchor.get('row')}"
            aliases=[rid,f'{did}/{rid}',f'{did}/{anchor_str}']
            if is_ex:aliases.extend((f'{did}/{short}',f'{did}:{short}',short))
            for alias in aliases:
                exchange_aliases.setdefault(alias,set()).add(rid)
    def walk(cur, cur_key):
        if isinstance(cur,dict):return {k:walk(v,k) for k,v in cur.items()}
        if isinstance(cur,list):return [walk(v,cur_key) for v in cur]
        if isinstance(cur,str) and cur_key in _RELATION_ID_KEYS:
            if cur in all_row_ids or cur in all_doc_ids:return cur
            hits=exchange_aliases.get(cur)
            if hits and len(hits)==1:return next(iter(hits))
            if mapping:
                if cur in mapping:return mapping[cur]
                head,sep,tail=cur.partition('/')
                if sep and head in mapping:return mapping[head]+':'+tail
        return cur
    return walk(node,key)


_RELATION_CODE_LABELS={
    'RELATION_APPLICABILITY_UNRESOLVED':'适用范围或报关抬头归属未确定',
    'SUPPLEMENT_SCOPE_UNRESOLVED':'补充信息适用范围未确定',
    'RELATION_AMOUNT_UNRESOLVED':'跨单据金额未能核实闭合',
    'RELATION_QUANTITY_UNIT_UNRESOLVED':'数量或计量单位未对齐',
    'DESCRIPTION_NOT_CARRIED':'共有商品描述未带入部分明细行',
    'INVOICE_RELATION_MISSING':'发票货物与装箱行未建立对应',
    'PACKING_OWNERSHIP_UNRESOLVED':'装箱行归属关系不唯一',
    'INVOICE_CUSTOMER_SOURCE_CONFLICT':'客户开票资料来源存在冲突',
    'PRODUCT_RELATION_MISSING':'未在报关品名信息表中匹配到对应记录',
    'PRODUCT_IDENTITY_EVIDENCE_REQUIRED':'报关品名与工厂身份对应证据待确认',
}


def describe_relation_codes(diagnostics):
    labels=[]
    for d in diagnostics or []:
        code=str(d.get('code') or '').strip() if isinstance(d,dict) else ''
        if not code:continue
        label=_RELATION_CODE_LABELS.get(code,'跨资料关联语义待复核')
        if label not in labels:labels.append(label)
    return '、'.join(labels) or '跨资料关联语义待复核'


def no_master_candidate(item):
    return item.get('identity_status')=='uncertain' and item.get('master_rows')==[]


class RelationRequest:
    collections=('packing_links','product_candidates','document_links','purchase_links','exporter_assignments','supplement_links','applicability_reviews')
    def __init__(self,documents,descriptor,issues=(),notice_sources=()):
        self.documents=documents
        self.descriptor=descriptor
        self.diagnostics={'logical_requests':0,'structure_repairs':0};self.retry_reason=None
        # Crop cells are for the deterministic 1039 writer, not another copy of
        # semantic evidence. Exchange sheets travel as compact tables whose full
        # source bindings remain in memory keyed by row ID.
        self.content=serialize_documents_for_prompt(documents)
        self.diagnostics['fact_characters']=len(self.content)
        self.notice_content=json.dumps(list(notice_sources),ensure_ascii=False,separators=(',',':')) if notice_sources else ''
        self.diagnostics['notice_source_characters']=len(self.notice_content)
        self.partial_result=None;self.structure_diagnostics=[];self.result_positions={};self.source_payload=None
    def build_ai_request(self,materials):
        prompt=Path(__file__).with_name('relations_prompt.txt').read_text(encoding='utf-8')
        prompt+='\n返回一个严格JSON对象，顶层直接是关系数组和issues，不外包relations：{"packing_links":[],"product_candidates":[],"document_links":[],"purchase_links":[],"pl_destination_countries":[],...,"issues":[]}。'
        if self.retry_reason:prompt+='\n上次回答不是可解析的完整JSON（'+self.retry_reason+'），请完整重答。'
        request=prompt+'\n已独立校验来源的事实：\n'+self.content
        if self.notice_content:
            request+='\n本批通知原文（document_ids对应上述已绑定通知；请自行理解主体及分组指示，关系沿用上述ID，原数值仍取已绑定事实）：\n'+self.notice_content
        self.diagnostics.setdefault('request_characters',[]).append(len(request))
        effort,thinking,cap=apply_call_mode('low','disabled',len(self.content)+len(self.notice_content))
        return AITextRequest(request,reasoning_effort=effort,thinking_policy=thinking,attempt_timeout_seconds=cap)


    def parse_ai_response(self,response):
        self.partial_result=None;self.structure_diagnostics=[];self.result_positions={}
        result=strict_json(response)
        if set(result)<={'relations','issues'} and isinstance(result.get('relations'),dict):
            # The same rules are nested under "relations" in the joint answer.
            result={**result['relations'],**({'issues':result['issues']} if 'issues' in result else {})}
        result=resolve_prompt_ids(result,self.documents)
        self.source_payload=copy.deepcopy(result)
        def invalid(path,reason,item=None,**metadata):
            self.structure_diagnostics.append({'code':'INVALID_STRUCTURE','path':path,'reason':reason,'item_type':type(item).__name__,**metadata})
        docs={d['id']:d for d in self.documents}
        rows={r['id']:(d,r) for d in self.documents for r in d['rows']}
        def row_ref(value,path,roles,kinds=('goods',)):
            if not isinstance(value,str) or value not in rows:invalid(path,'unknown_or_non_string_row_id',value);return
            d,r=rows[value]
            if not any(document_has_role(d,role) for role in roles):invalid(path,'row_role_mismatch',value,allowed_roles=sorted(roles))
            if r['kind'] not in kinds:invalid(path,'row_kind_mismatch',value,allowed_kinds=list(kinds))
        def doc_ref(value,path,roles):
            if not isinstance(value,str) or value not in docs:invalid(path,'unknown_or_non_string_document_id',value);return
            if not any(document_has_role(docs[value],role) for role in roles):invalid(path,'document_role_mismatch',value,allowed_roles=sorted(roles))
        def many(item,key,path,check):
            values=item.get(key)
            if not isinstance(values,list) or not values:invalid(path+'.'+key,'nonempty_member_array_required',values);return
            seen=set()
            for n,v in enumerate(values):
                p=path+f'.{key}[{n}]';check(v,p)
                if isinstance(v,str):
                    if v in seen:invalid(p,'duplicate_member',v)
                    seen.add(v)
        def enum(item,key,path,allowed,default=None):
            value=item.get(key,default)
            if not isinstance(value,str) or value not in allowed:invalid(path+'.'+key,'enum_value_required',value,allowed_values=sorted(allowed))
        goods=lambda v,p:row_ref(v,p,{'invoice','packing','direct_supply'})
        partial={};member_notices=[]
        for key in self.collections:
            required=key in {'packing_links','product_candidates','document_links'}
            if key not in result and not required:continue
            links=result.get(key);partial[key]=[];self.result_positions[key]=[]
            if not isinstance(links,list):invalid('$.'+key,'relation_array_required',links);continue
            for position,item in enumerate(links):
                path=f'$.{key}[{position}]'
                before=len(self.structure_diagnostics)
                if not isinstance(item,dict):invalid(path,'relation_object_required',item);continue
                if not isinstance(item.get('basis'),str) or not item['basis'].strip():invalid(path+'.basis','nonempty_basis_required',item.get('basis'))
                if key=='packing_links':
                    row_ref(item.get('invoice_row'),path+'.invoice_row',{'invoice'})
                    many(item,'packing_rows',path,lambda v,p:row_ref(v,p,{'packing'}))
                    enum(item,'relationship',path,{'homogeneous','components'},'homogeneous')
                    enum(item,'identity_status',path,{'confirmed','conflict','uncertain'})
                elif key=='product_candidates':
                    goods(item.get('goods_row'),path+'.goods_row')
                    if not no_master_candidate(item):
                        many(item,'master_rows',path,lambda v,p:row_ref(v,p,{'product_master'},('mapping',)))
                    enum(item,'identity_status',path,{'confirmed','conflict','uncertain'})
                    if 'identifier_relation' in item:enum(item,'identifier_relation',path,{'same_system','different_systems','not_stated'})
                    if 'match_scope' in item:enum(item,'match_scope',path,{'factory_category','model'})
                elif key=='purchase_links':
                    row_ref(item.get('purchase_row'),path+'.purchase_row',{'purchase_order'});many(item,'goods_rows',path,goods)
                elif key=='supplement_links':
                    row_ref(item.get('correction_row'),path+'.correction_row',{'supplement'},('correction',));many(item,'target_rows',path,goods)
                elif key=='document_links':
                    doc_ref(item.get('document'),path+'.document',{'notice','shipping_order','supplement'})
                    many(item,'target_documents',path,lambda v,p:doc_ref(v,p,{'invoice','packing','direct_supply'}))
                elif key=='applicability_reviews':
                    many(item,'goods_rows',path,goods)
                    enum(item,'kind',path,{'notice','shipping_order','exporter'})
                    enum(item,'resolution',path,{'not_applicable','unresolved'})
                    if len(self.structure_diagnostics)==before:
                        try:self.validate_applicability_review(item,path)
                        except (ValueError,KeyError,TypeError) as exc:
                            diagnostic=failure_diagnostic(exc)
                            self.structure_diagnostics.append({**diagnostic,'path':diagnostic.get('path',path)})
                else:
                    # §17A.1: only explicit note members may be rejected individually.
                    # Unknown IDs, wrong source roles and every other group check remain atomic.
                    kept=[];rejected=[]
                    def assignment_member(value,member_path):
                        pair=rows.get(value) if isinstance(value,str) else None
                        if pair and pair[1]['kind']=='note' and any(document_has_role(pair[0],role) for role in ('invoice','packing','direct_supply')):
                            rejected.append(pair[1]);return
                        goods(value,member_path);kept.append(value)
                    many(item,'goods_rows',path,assignment_member)
                    if rejected:
                        item={**item,'goods_rows':kept}
                        if not kept:invalid(path+'.goods_rows','nonempty_member_array_required',kept)
                        for note in rejected:
                            member_notices.append({'kind':'uncertain','field':'出口主体分配','source':note.get('location') or note['id'],
                                'reason':'模型分配中的该成员已确认为说明行，未作为货物采用；其余成员仍按来源、主体及冲突规则校验',
                                'action':'核对原材料中的该行及出口主体分配','important':False,'notice_level':'general'})
                    own={rows[v][0]['id'] for v in item.get('goods_rows') or () if isinstance(v,str) and v in rows}
                    if assignment_uses_1039(item) and len(own)==1 and docs[min(own)]['role']=='direct_supply' and item.get('notice_document') in (None,*own):
                        # 工厂直供没有出货通知，1039去向写在直供装箱单自己的表头，以该装箱单作为依据。
                        item={**item,'notice_document':min(own)}
                    else:doc_ref(item.get('notice_document'),path+'.notice_document',{'notice'})
                    enum(item,'mode',path,{'sales','purchase_tax_conversion','1039'})
                    if 'output_mode' in item:enum(item,'output_mode',path,{'four_sheets','1039'})
                    if not assignment_uses_1039(item):row_ref(item.get('company_row'),path+'.company_row',{'company_master'},('mapping',))
                for evidence_key in ('factory_evidence','product_evidence'):
                    if evidence_key not in item:continue
                    evidence=item[evidence_key]
                    if not isinstance(evidence,list) or not evidence:invalid(path+'.'+evidence_key,'nonempty_fact_reference_array_required',evidence);continue
                    for n,ref in enumerate(evidence):
                        if relation_fact(self.documents,ref) is None:invalid(path+f'.{evidence_key}[{n}]','unbound_fact_reference',ref)
                if len(self.structure_diagnostics)==before:
                    partial[key].append(copy.deepcopy(item));self.result_positions[key].append(position)
        if 'pl_destination_countries' in result:
            items=result.get('pl_destination_countries')
            partial['pl_destination_countries']=[];self.result_positions['pl_destination_countries']=[]
            if not isinstance(items,list):invalid('$.pl_destination_countries','relation_array_required',items)
            else:
                for position,item in enumerate(items):
                    path=f'$.pl_destination_countries[{position}]'
                    before=len(self.structure_diagnostics)
                    if not isinstance(item,dict):invalid(path,'relation_object_required',item);continue
                    if not isinstance(item.get('basis'),str) or not item['basis'].strip():invalid(path+'.basis','nonempty_basis_required',item.get('basis'))
                    doc_ref(item.get('document'),path+'.document',{'packing','direct_supply'})
                    if len(self.structure_diagnostics)!=before:continue
                    doc=docs[item['document']]
                    fields=doc.get('fields',{})
                    selected={'document':item['document'],'basis':item['basis']}
                    has_origin='origin_port_display' in item or 'origin_text' in item
                    if 'country' in item or 'pl_text' in item or not has_origin:
                        field_start=len(self.structure_diagnostics)
                        country=item.get('country')
                        if not isinstance(country,str) or not country.strip() or not all(ord(ch)<128 for ch in country.strip()):
                            invalid(path+'.country','english_country_name_required',country)
                        pl_text=item.get('pl_text')
                        if not isinstance(pl_text,str) or not pl_text.strip():
                            invalid(path+'.pl_text','nonempty_pl_destination_text_required',pl_text)
                        else:
                            dests=[fields[k]['value'] for k in ('final_destination','discharge_port','final_destination_country','destination_country') if fields.get(k,{}).get('value')]
                            nt=norm(pl_text)
                            if not any(nt and (nt in norm(v) or norm(v) in nt) for v in dests):
                                invalid(path+'.pl_text','pl_destination_text_not_bound_in_document',pl_text)
                        if len(self.structure_diagnostics)==field_start:
                            selected.update(country=country,pl_text=pl_text)
                    if has_origin:
                        from .business import _english
                        origin_text=item.get('origin_text')
                        origin_display=item.get('origin_port_display')
                        original=fields.get('origin_port',{}).get('value')
                        if (not isinstance(origin_text,str) or not norm(origin_text)
                                or norm(origin_text)!=norm(original)):
                            invalid(path+'.origin_text','pl_origin_text_not_bound_in_header',origin_text)
                        elif (not isinstance(origin_display,str) or not _english(origin_display)
                                or (_english(original) and norm(origin_display) not in norm(original))):
                            invalid(path+'.origin_port_display','english_port_name_not_bound_in_header',origin_display)
                        else:
                            selected.update(origin_port_display=origin_display,origin_text=origin_text)
                    if 'country' in selected or 'origin_port_display' in selected:
                        partial['pl_destination_countries'].append(selected)
                        self.result_positions['pl_destination_countries'].append(position)
        if 'issues' in result:
            partial['issues']=[];self.result_positions['issues']=[]
            if not isinstance(result['issues'],list):invalid('$.issues','array_required',result['issues'])
            else:
                for i,item in enumerate(result['issues']):
                    try:
                        normalized=source_issues([item],'来源关系')[0]
                    except (ValueError,KeyError,TypeError):invalid(f'$.issues[{i}]','issue_shape_required',item,
                        required_fields=['kind','field','reason'],allowed_kinds=['info','missing','conflict','uncertain'])
                    else:
                        normalized['scope']='batch';normalized['relation_issue_index']=i
                        if isinstance(item,dict) and 'evidence' in item:normalized['evidence']=copy.deepcopy(item['evidence'])
                        partial['issues'].append(normalized);self.result_positions['issues'].append(i)
        if member_notices:partial.setdefault('issues',[]).extend(member_notices)
        self.partial_result=partial
        if self.structure_diagnostics:
            first=self.structure_diagnostics[0]
            raise ValueError('关系未通过真实来源合同') from RecognitionFailure(first['code'],first['path'],**{k:v for k,v in first.items() if k not in {'code','path'}})
        return partial

    def validate_applicability_review(self,item,path):
        """Validate a model's negative/unknown scope choice, never create edges."""
        required={'kind','goods_rows','resolution','basis','evidence'}
        require_structure(set(item)==required,path,reason='applicability_review_shape',shape=contract_shape(item,required))
        rows={r['id']:(d,r) for d in self.documents for r in d['rows']}
        selected={rid:rows[rid][0] for rid in item['goods_rows']}
        materials={d.get('material_id') for d in selected.values()}
        require_structure(len(materials)==1,path+'.goods_rows',reason='one_material_scope_required')
        own={d['id'] for d in selected.values()}
        role='notice' if item['kind']=='exporter' else item['kind']
        context={d['id'] for d in self.documents if d['role']==role and any(entry_context(d,m) for m in materials)}
        companies={d['id'] for d in self.documents if d['role']=='company_master'} if item['kind']=='exporter' else set()
        evidence=item['evidence'];seen=set()
        require_structure(isinstance(evidence,list) and bool(evidence),path+'.evidence',reason='nonempty_bound_evidence_required')
        for i,ref in enumerate(evidence):
            p=path+f'.evidence[{i}]'
            require_structure(issue_review_fact(self.documents,ref) is not None,p,reason='existing_bound_review_fact_required',shape=contract_shape(ref,{'document','row','field'}))
            require_structure(ref['document'] in own|context|companies and
                (ref['document'] not in own or ref['row'] is None or ref['row'] in selected),p,
                reason='applicability_evidence_must_belong_to_selected_goods_and_candidate_context')
            seen.add(ref['document'])
        require_structure(own<=seen and bool(context&seen),path+'.evidence',
            reason='both_goods_scope_and_available_context_evidence_required')

    def applicability_diagnostics(self,result,cargo):
        """Check omitted choices using existing consumer scopes and bindings.

        Availability is not applicability. No Invoice number, party text or
        company ID is used to invent a relation. Existing explicit notice-party
        selection keeps its established exact-record consumer contract.
        """
        from .business import company_records,company_for
        docs={d['id']:d for d in self.documents};companies=company_records(self.documents)
        pending={}
        for row in cargo:
            source_ids=set(row['source_ids']);source_documents=set(row['source_document_ids'])
            material=docs[row['doc_id']].get('material_id')
            reviews=[x for x in result.get('applicability_reviews',[]) if source_ids.intersection(x['goods_rows'])]
            linked={edge['document'] for edge in result.get('document_links',[]) if edge.get('basis')
                and source_documents.intersection(edge['target_documents']) and entry_context(docs[edge['document']],material)}
            notices=[docs[did] for did in linked if docs[did]['role']=='notice']
            for kind in ('notice','shipping_order','exporter'):
                decisions=[x for x in reviews if x['kind']==kind]
                candidates=[d['id'] for d in self.documents if entry_context(d,material)
                    and d['role']==('notice' if kind=='exporter' else kind)]
                if not candidates or kind=='exporter' and not companies and not decisions:continue
                chosen=bool(set(candidates)&linked)
                if kind=='exporter':
                    assignments=[x for x in result.get('exporter_assignments',[]) if x.get('basis')
                        and source_ids.intersection(x['goods_rows']) and x['notice_document'] in candidates]
                    chosen=bool(assignments)
                    # A linked notice can already select one company by its
                    # explicit bound identity; do not demand a redundant edge.
                    if not chosen and notices:
                        parties=[{k:v for k,v in d['fields'].items() if k in {'exporter','exporter_id'}} for d in notices]
                        records=[company_for(f,companies,[],row['location']) for f in parties]
                        chosen=all(records) and len({json.dumps(x,sort_keys=True,default=str) for x in records})==1
                        chosen=chosen or all(uses_1039(d['fields']) for d in notices)
                    if not notices and not decisions and any(x['kind']=='notice' and x['resolution']=='not_applicable' for x in reviews):continue
                unresolved=any(x['resolution']=='unresolved' for x in decisions)
                contradictory=chosen and bool(decisions)
                if not unresolved and not contradictory and (chosen or decisions):continue
                state='contradictory' if contradictory else 'unresolved' if unresolved else 'omitted'
                key=(kind,tuple(sorted(candidates)),state)
                item=pending.setdefault(key,{'code':'RELATION_APPLICABILITY_UNRESOLVED',
                    'path':'$.exporter_assignments' if kind=='exporter' else '$.document_links',
                    'kind':kind,'decision_status':state,'goods_rows':[],'source_documents':[],
                    'available_documents':sorted(candidates),
                    **({'available_company_rows':[c['id'] for c in companies]} if kind=='exporter' else {}),
                    'reason':'available_context_requires_model_link_or_evidenced_applicability_decision',
                    'required_action':'same repair: explicit existing relation, or applicability_reviews with both goods and candidate source evidence; unresolved stays pending review; no automatic join'})
                item['goods_rows'].append(row['id'])
                item['source_documents']=sorted(set(item['source_documents'])|source_documents)
        yield from pending.values()

    def semantic_reviews(self,result):
        from .business import unit,apply_supplements,prepare_rows
        effective=copy.deepcopy(self.documents);apply_supplements(effective,result,[])
        rows={r['id']:(d,r) for d in effective for r in d['rows']}
        fields=lambda rid:{**rows[rid][0]['fields'],**rows[rid][1]['fields']}
        val=lambda f,k:f.get(k,{}).get('value')
        def path(key,i):
            positions=self.result_positions.get(key,[])
            return f'$.{key}[{positions[i] if i<len(positions) else i}]'
        packing={rid for rid,(d,r) in rows.items() if document_has_role(d,'packing') and r['kind']=='goods'}
        invoices=invoice_source_ids(effective,result)
        for doc in self.documents:
            if doc['role']!='supplement':continue
            for correction in doc['rows']:
                if correction['kind']!='correction':continue
                selected=[edge for edge in result.get('supplement_links',[]) if edge['correction_row']==correction['id']]
                if supplement_scope(result,correction['id']) is None:
                    yield {'code':'SUPPLEMENT_SCOPE_UNRESOLVED','path':'$.supplement_links',
                        'correction_row':correction['id'],'selected_relation_count':len(selected),
                        'reason':'explicit_supplement_requires_one_model_confirmed_target_scope',
                        'required_action':'select_the_exact_goods_scope_in_one_link_or_keep_unresolved; no_automatic_business_key_join'}
        edges=result.get('packing_links',[]);owners={rid:[] for rid in packing}
        linked=set()
        for i,edge in enumerate(edges):
            if edge.get('identity_status')!='confirmed':continue
            iid=edge['invoice_row'];linked.add(iid)
            for rid in edge['packing_rows']:owners[rid].append(iid)
            inf=fields(iid);pf=[fields(rid) for rid in edge['packing_rows']]
            if number(val(inf,'amount')) is None and not (number(val(inf,'quantity')) is not None and number(val(inf,'unit_price')) is not None):
                yield {'code':'RELATION_AMOUNT_UNRESOLVED','path':path('packing_links',i),
                       'reason':'no_bound_invoice_amount_or_quantity_times_price_missing_price_is_not_zero'}
            units=[unit(val(f,'unit')) for f in [inf,*pf]]
            if not all(units):
                yield {'code':'RELATION_QUANTITY_UNIT_UNRESOLVED','path':path('packing_links',i),
                       'reason':'missing_source_unit_cannot_be_fixed_by_switching_to_components'}
            for rid in edge['packing_rows']:
                carried=shared_description_left_out(rows[iid][1],rows[rid][1],rows[rid][0])
                if carried:
                    yield {'code':'DESCRIPTION_NOT_CARRIED','path':path('packing_links',i),'packing_row':rid,'invoice_row':iid,
                           'reason':'invoice_description_words_found_on_sibling_pl_rows_but_not_on_this_row','words':carried}
            if edge.get('relationship','homogeneous')=='homogeneous':
                qs=[number(val(f,'quantity')) for f in pf];iq=number(val(inf,'quantity'))
                if not all(units) or len(set(units))!=1 or iq is None or any(q is None for q in qs) or sum(qs)!=iq:
                    yield {'code':'RELATION_QUANTITY_UNIT_UNRESOLVED','path':path('packing_links',i),
                           'reason':'confirm_original_units_and_same_goods_or_explicit_components_do_not_change_values'}
        # Combined physical rows already have their intrinsic, single identity.
        for rid in packing & invoices:owners[rid].append(rid);linked.add(rid)
        for rid in sorted(invoices):
            if rid in linked:continue
            if any(rows[p][0].get('material_id')==rows[rid][0].get('material_id') for p in packing):
                yield {'code':'INVOICE_RELATION_MISSING','path':'$.packing_links','invoice_row':rid,
                       'explicit_zero_amount':number(val(fields(rid),'amount'))==0,
                       'reason':'every_real_invoice_goods_row_including_zero_priced_component_needs_its_own_scope_or_unresolved_issue'}
        for rid,owned in owners.items():
            if not owned or len(set(owned))>1:
                yield {'code':'PACKING_OWNERSHIP_UNRESOLVED','path':'$.packing_links','packing_row':rid,'owner_count':len(set(owned))}
        masters=[r for d in effective if d['role']=='product_master' for r in d['rows'] if r['kind']=='mapping'
                 and val(r['fields'],'product_name') and any(val(r['fields'],k) for k in ('factory','factory_id','factory_alias'))]
        customer_issues=[];cargo,_=prepare_rows(effective,result,customer_issues)
        yield from self.applicability_diagnostics(result,cargo)
        for issue in customer_issues:
            if issue.get('diagnostic',{}).get('code')=='INVOICE_CUSTOMER_SOURCE_CONFLICT':
                yield issue['diagnostic']
        by_doc={d['id']:d for d in effective}
        def goods_uses_1039(source_ids,row_fields,source_doc_ids=()):
            sids=set(source_ids)
            if uses_1039(row_fields) or any(assignment_uses_1039(link) and set(link.get('goods_rows',())).intersection(sids)
                                            for link in result.get('exporter_assignments',[])):
                return True
            modes={norm(val(row_fields,'mode'))} if val(row_fields,'mode') else set()
            for link in result.get('document_links',[]):
                doc=by_doc.get(link.get('document'))
                if doc and doc['role']=='notice' and set(link.get('target_documents',())).intersection(source_doc_ids) and val(doc['fields'],'mode'):
                    modes.add(norm(val(doc['fields'],'mode')))
            modes.update(link['mode'] for link in result.get('exporter_assignments',[])
                         if link.get('mode') and set(link.get('goods_rows',())).intersection(sids))
            return modes=={'1039'}
        if masters:
            # Use the consumer's actual shipment rows and confirmed Invoice/PL
            # sources. No source-name, identifier or company matching here.
            nominated={link['goods_row'] for link in result.get('product_candidates',[])}
            for row in cargo:
                if nominated.intersection(row['source_ids']):continue
                missing=[k for k in ('product_name','hs_code','material','use') if not val(row['fields'],k)]
                if not missing or not any(val(m['fields'],k) for m in masters for k in missing):continue
                if goods_uses_1039(row['source_ids'],row['fields'],row['source_document_ids']):continue
                yield {'code':'PRODUCT_RELATION_MISSING','path':'$.product_candidates','goods_row':row['id'],
                       'source_rows':row['source_ids'],'missing_fields':missing,
                       'reason':'available_master_and_missing_declaration_fields_require_LLM_candidate_or_evidenced_unresolved_issue'}
        for i,link in enumerate(result.get('product_candidates',[])):
            # An explicit no-match carries the goods scope but selects no source.
            # Required missing declaration fields still go through business notices.
            if no_master_candidate(link):continue
            matching_cargo=[c for c in cargo if link['goods_row'] in c['source_ids']]
            if matching_cargo:
                if all(goods_uses_1039(c['source_ids'],c['fields'],c['source_document_ids']) for c in matching_cargo):
                    continue
            elif goods_uses_1039([link['goods_row']],fields(link['goods_row']),[rows[link['goods_row']][0]['id']]):
                continue
            f=fields(link['goods_row']);factory=val(f,'factory_id') or val(f,'factory');pid=val(f,'product_id')
            identity_errors=product_identity_diagnostics(link,self.documents,result,path('product_candidates',i))
            proof=not identity_errors
            compatible=[]
            for mid in link['master_rows']:
                mf=fields(mid);aliases={norm(val(mf,k)) for k in ('factory','factory_id') if val(mf,k)}
                aliases.update(norm(x) for x in text(val(mf,'factory_alias')).split('|') if x)
                # Evidence lists are needed only when the goods carry no factory of their own.
                literal=bool(factory and norm(factory) in aliases)
                same_factory=literal or not factory and proof
                same_product=not pid or not val(mf,'product_id') or norm(pid)==norm(val(mf,'product_id')) or (literal or proof) and link.get('identifier_relation')=='different_systems'
                if same_factory and same_product and link.get('identity_status')=='confirmed':compatible.append(mid)
            if not compatible:
                yield from identity_errors
                yield {'code':'PRODUCT_IDENTITY_EVIDENCE_REQUIRED','path':path('product_candidates',i),
                       'reason':'LLM_must_decide_factory_category_or_model_scope_from_both_sides_not_require_SKU_enumeration_for_category_master',
                       'allowed_match_scopes':['factory_category','model'],
                       'required_decisions':['identity_status','identifier_relation','factory_evidence','product_evidence'],
                       'preserve':'true_factory_identifier_or_specification_conflicts_and_multiple_candidates'}
        # Conflict evidence, review syntax and legacy issue classification are
        # notes, not program checks (AGENTS §14 / spec 17A.2).

    def extract(self,service):
        """Cross-file relations for the grouped route: one fast pass, no repair round.

        Unparsable JSON is asked again once; invalid edges are dropped and open
        relation findings stay as scoped notices (spec 17A.3).
        """
        materials=(AITextMaterial('已绑定原件事实.json',self.content),)
        self.retry_reason=None
        for attempt in range(2):
            self.diagnostics['logical_requests']+=1
            try:
                with request_diagnostic_context(group_id='customs-relations'+('-retry' if attempt else '')):
                    result=structure_business_input(self,service,materials)
                break
            except StructuredResultError as exc:
                diagnostic=failure_diagnostic(exc)
                if diagnostic['code'] in {'INVALID_JSON'} and not attempt:
                    self.retry_reason=diagnostic['code'];self.diagnostics['structure_repairs']+=1
                    self.diagnostics['first_structure_failure']=diagnostic;continue
                if self.partial_result is None:raise
                result=self.partial_result;result['recognition_reusable']=False
                self.diagnostics['first_structure_failure']=diagnostic
                result.setdefault('issues',[]).append({'kind':'uncertain','field':'跨资料关联','source':'来源关系','important':True,
                    'reason':'部分关联未通过ID或角色校验，未采用；其他有效关联保留','action':'核对相关资料对应关系'})
                break
        for key in ('packing_links','product_candidates','document_links'):result.setdefault(key,[])
        remaining=list(self.semantic_reviews(result))
        self.diagnostics['remaining_review_diagnostics']=remaining
        if remaining:
            result['recognition_reusable']=False
            result['relation_review']={'status':'UNRESOLVED','diagnostics':remaining,'attempts':0}
            result.setdefault('issues',[]).append({'kind':'uncertain','field':'关系语义复核','source':'来源关系',
                'reason':f'部分跨资料关系未闭合（{describe_relation_codes(remaining)}）；已绑定货物与其他有效关系保留',
                'action':'按制作检查报告核对原件或明确补充','important':True})
        return result


JOINT_ENVELOPE='''
--- 整票联合识别 ---
本次一次给出本批全部资料，按FILE分隔。对每个FILE按上文规则分别识别（上文“本件、当前原件”指各FILE），并在同一回答中按下文关系规则建立本批资料之间的关系。
返回一个严格JSON对象：{"documents":[{"file":"F1","id":"F1.1","role":...,"sheet":...,"fields":{"字段名":{"value":...,"ref":{...}}},"interpretations":[],"rows":[...],"pl_columns":[...]}],"relations":{"packing_links":[],"product_candidates":[],"document_links":[],"purchase_links":[],"pl_destination_countries":[],...},"issues":[]}。
- 表头和行内的fields使用同一种结构，例如 {"invoice_number":{"value":"INV-001","ref":{"sheet":"Sheet1","cell":"B2"}}}。简表、紧凑行和只读证据的写法只供查原文，不代表fields返回格式。逐项检查有值的字段带ref，首轮无值字段省略。
- documents每项给所属FILE标签file和你取的唯一文档id（如F1.1、F1.2）；ref、anchor中的sheet、cell、page均指该FILE内的位置。
- 行ID写作“文档id/行定位”：Excel为“F1.1/实际Sheet!行号”，PDF为“F1.1/p页号:行定位”；只能引用documents中列出的行。
- 关于某个FILE本身的提示在issues中给file；跨资料的提示省略file。issues中的field用中文字段名，reason写明真实文件名和工作表/行号，不使用F1、F2.1、x39等内部代号，action写明界面可做处理办法或“无需处理”。
- 已由程序读取的资料（如有）以紧凑JSON给出（exchange_compact_table含columns和rows二维数组）；引用时直接使用行ID（如x1或文档id/x1）和文档id，不要重复拷贝整行原值。
- 先逐票选定适用SO，再完成下方第8条的结构化PL表头选择。程序已读的交换表PL也必须逐项判断，不能把它的起运地或目的地原文当作已给出英文港名或目的国。
- 联合回答同样完整：每个包装计量数字照上文第五节附measurement，商品编号、单位、工厂照上文核对，不因资料多而省略。
'''


JOINT_EXCHANGE_SCOPE='''
- 下方程序已读的交换表仍是货物事实来源。对每条交换货物，按本次完整资料判断还缺哪些申报要素（包括品牌类型）。报关品名信息表只返回为本票确实缺项的货物所需的mapping行，并给相应product_candidates；保留真实多候选、冲突和原格依据。不抄其他主档行。若该档无需用于本票，首轮仍返回其product_master文档，rows给[]，必要的范围说明只写一条info。法定单位、法定数量单独未提供不要求额外匹配；已有原文或本次确需的换算依据须保留。普通PL、公司基础信息表和其他资料照常识别。
- 出货通知的适用范围按本票各识别依据和通知分组综合判断，不因单一货描写法不同而否定。对已用出货通知为实际货物分配抬头的范围，也给出对应的document_links；同一范围不判notice不适用。已提供且确有依据关联的采购PO，照常以purchase_links返回相关行，供追溯对应表的PO行号。交换表已给足金额时不据PO另计金额；无依据则保留未确定，不猜配。
'''

FILE_ENVELOPE='''
--- 本文件识别 ---
返回一个严格JSON对象：{"documents":[{"id":"F1.1","role":...,"sheet":...,"fields":{"字段名":{"value":...,"ref":{...}}},"interpretations":[],"rows":[...],"pl_columns":[...]}],"issues":[]}。
- 表头和行内的fields使用同一种结构，例如 {"invoice_number":{"value":"INV-001","ref":{"sheet":"Sheet1","cell":"B2"}}}。简表、紧凑行和只读证据的写法只供查原文，不代表fields返回格式。逐项检查有值的字段带ref，首轮无值字段省略。
- documents每项给你取的唯一文档id（如F1.1、F1.2）；跨资料关系由后续步骤处理，本次不返回relations。
- 每个包装计量数字照上文第五节附measurement，商品编号、单位、工厂照上文核对。
'''


JOINT_REVIEW='''
=== 疑难复核（唯一一次） ===
程序已按原格回读你上次的回答并校验，下列问题仍未闭合。请对照上面的原件逐条重新判断，只返回需要修改的部分：
{"documents":[{"id":"原文档id","fields":{"需改字段":{...}},"interpretations":[需改的解释],"rows":[{"anchor":原行定位,"fields":{"需改字段":{...}},"interpretations":[...],"kind":"仅类别确实错时给","package_group":仅需改时给}]}],"relations":{"需改的关系数组名":[该数组修改后的完整内容]},"issues":[新增提示],"withdrawn_issues":[可选：要撤回的旧提示]}
- 上次回答issues中某条提示经复核已不成立或需要用新提示替代时，请在withdrawn_issues里照抄该旧条的file、kind、field、reason原文撤回它，避免同一事项重复保留；抄不准或对应不到唯一一条时该提示保持原状。
- 字段按名合并，给null表示撤回该字段；解释按field替换；行按anchor匹配，匹配不到视为新增行；新增文档须给file和新id。旧答未列出的表头和行内容仍保留，只对照原件修改待复核项。
- 关系数组一旦给出即整体替换该数组，未给出的数组保持不变；ID规则同上。
- 原件确实无法确定的保持原状，并在issues说明原因和需要用户补充什么；不猜测、不凑平，真实冲突保留。
'''


DESCRIPTION_WORD=re.compile(r'[a-z0-9]+(?:[.*/=][a-z0-9]+)*|[一-鿿]')

def description_words(*values):
    return set(DESCRIPTION_WORD.findall(' '.join(str(v) for v in values if v).casefold()))

def shared_description_left_out(invoice_row,packing_row,packing_doc):
    """Detection only: the linked Invoice description is largely absent from this PL
    row yet present on other goods rows of the same PL (a shared description cell the
    model bound to one sibling only). Returns the words for the review; decides nothing."""
    val=lambda r,k:r['fields'].get(k,{}).get('value')
    wanted=description_words(val(invoice_row,'description'),val(invoice_row,'specification'))
    mine=description_words(*(val(packing_row,k) for k in ('model','customs_model','specification','description')))
    others=set()
    for r in packing_doc['rows']:
        if r is not packing_row and r['kind']=='goods':others|=description_words(val(r,'specification'),val(r,'description'))
    carried=(wanted-mine)&others
    return sorted(carried) if wanted and len(carried)>=3 and len(carried)>=0.3*len(wanted) else []


def fold_same_anchor_rows(rows):
    """One source row answered as two objects (e.g. fields in one, interpretations in
    the other) is one row when the two do not disagree; disagreeing ones stay for review."""
    if not isinstance(rows,list):return rows
    folded=[];first={}
    def key(row):
        anchor=row.get('anchor') if isinstance(row,dict) else None
        if not isinstance(anchor,dict) or anchor.get('row') is None:return None
        return (anchor.get('sheet'),anchor.get('page'),anchor.get('row'))
    def agree(a,b):
        if a.get('kind',b.get('kind'))!=b.get('kind',a.get('kind')):return False
        fa,fb=a.get('fields') or {},b.get('fields') or {}
        if not isinstance(fa,dict) or not isinstance(fb,dict):return False
        if any(json.dumps(fa[k],sort_keys=True,ensure_ascii=False)!=json.dumps(fb[k],sort_keys=True,ensure_ascii=False) for k in set(fa)&set(fb)):return False
        ia={x.get('field'):x for x in a.get('interpretations') or [] if isinstance(x,dict)}
        ib={x.get('field'):x for x in b.get('interpretations') or [] if isinstance(x,dict)}
        if any(ia[k].get('value')!=ib[k].get('value') for k in set(ia)&set(ib)):return False
        return not (a.get('package_group') and b.get('package_group') and a['package_group']!=b['package_group'])
    for row in rows:
        k=key(row);target=first.get(k) if k else None
        if target is not None and agree(target,row):
            target.setdefault('fields',{}).update(row.get('fields') or {})
            have={x.get('field') for x in target.get('interpretations') or [] if isinstance(x,dict)}
            extra=[x for x in row.get('interpretations') or [] if isinstance(x,dict) and x.get('field') not in have]
            if extra:target['interpretations']=[*(target.get('interpretations') or []),*extra]
            for name in ('kind','package_group'):
                if name in row and name not in target:target[name]=row[name]
            continue
        if k and k not in first:first[k]=row
        folded.append(row)
    return folded


def merge_joint_patch(raw,patch):
    """Apply a review patch to the first joint answer by document id and row anchor."""
    merged=copy.deepcopy(raw)
    for doc in merged.get('documents',[]):
        if isinstance(doc,dict) and isinstance(doc.get('rows'),list):doc['rows']=fold_same_anchor_rows(doc['rows'])
    docs={d.get('id'):d for d in merged.get('documents',[]) if isinstance(d,dict)}
    def merge_fields(target,update):
        if not isinstance(update,dict):return
        fields=target.setdefault('fields',{})
        for key,value in update.items():
            if value is None:fields.pop(key,None)
            else:fields[key]=value
    def merge_interpretations(target,update):
        if not isinstance(update,list):return
        names={u.get('field') for u in update if isinstance(u,dict)}
        kept=[x for x in target.get('interpretations',[]) if not (isinstance(x,dict) and x.get('field') in names)]
        # {"field":X,"value":null} withdraws that interpretation.
        target['interpretations']=kept+[u for u in update if isinstance(u,dict) and u.get('value') is not None]
    def same_anchor(a,b):
        return isinstance(a,dict) and isinstance(b,dict) and all(a.get(k)==b.get(k) for k in ('sheet','row','page') if k in a or k in b)
    for update in patch.get('documents',[]) if isinstance(patch.get('documents'),list) else []:
        if not isinstance(update,dict):continue
        doc=docs.get(update.get('id'))
        if doc is None:
            if update.get('file'):merged['documents'].append(copy.deepcopy(update));docs[update.get('id')]=merged['documents'][-1]
            continue
        merge_fields(doc,update.get('fields'));merge_interpretations(doc,update.get('interpretations'))
        for key in ('role','sheet','pl_columns','source_columns'):
            if key in update:doc[key]=update[key]
        # Coverage declarations from a review add to the first answer's, never replace them.
        if isinstance(update.get('ignored_columns'),list):
            doc['ignored_columns']=[*(doc.get('ignored_columns') if isinstance(doc.get('ignored_columns'),list) else []),*update['ignored_columns']]
        for row in update.get('rows',[]) if isinstance(update.get('rows'),list) else []:
            if not isinstance(row,dict):continue
            target=next((r for r in doc.setdefault('rows',[]) if isinstance(r,dict) and same_anchor(r.get('anchor'),row.get('anchor'))),None)
            if target is None:doc['rows'].append(copy.deepcopy(row));continue
            merge_fields(target,row.get('fields'));merge_interpretations(target,row.get('interpretations'))
            for key in ('kind','package_group'):
                if key in row:
                    if row[key] is None:target.pop(key,None)
                    else:target[key]=row[key]
        # The review moved a document-level choice given more than once (invalid) down
        # to its rows: the stale document-level duplicates go with it.
        moved={x.get('field') for row in (update.get('rows') if isinstance(update.get('rows'),list) else []) if isinstance(row,dict)
               for x in row.get('interpretations') or [] if isinstance(x,dict)}
        counts={}
        for x in doc.get('interpretations') or []:
            if isinstance(x,dict):counts[x.get('field')]=counts.get(x.get('field'),0)+1
        stale={f for f,n in counts.items() if n>1 and f in moved}
        if stale:doc['interpretations']=[x for x in doc['interpretations'] if not (isinstance(x,dict) and x.get('field') in stale)]
    if isinstance(patch.get('relations'),dict):
        relations=merged.setdefault('relations',{})
        for key,value in patch['relations'].items():
            if isinstance(value,list):relations[key]=value
    # Optional explicit withdrawal: an earlier issue is removed only when one copied
    # identity matches exactly one of them; otherwise every earlier issue stays.
    # file is compared only when the earlier issue has one: a per-file answer's
    # issues carry no file, yet the review envelope asks the model to copy one.
    keys=('file','kind','field','reason')
    for gone in patch.get('withdrawn_issues') if isinstance(patch.get('withdrawn_issues'),list) else []:
        if not isinstance(gone,dict):continue
        earlier=merged.get('issues') if isinstance(merged.get('issues'),list) else []
        hits=[i for i,x in enumerate(earlier) if isinstance(x,dict)
              and all(x.get(k)==gone.get(k) for k in keys if k!='file' or 'file' in x)]
        if len(hits)==1:del earlier[hits[0]]
    if isinstance(patch.get('issues'),list):
        issues=merged.setdefault('issues',[])
        for item in patch['issues']:
            if item not in issues:issues.append(item)
    return merged


class _Response:
    def __init__(self,content):self.content=content


def compact_review_answer(answer,findings):
    """Strip untouched documents, rows, and relation arrays from review re-ask prompts."""
    if not isinstance(answer,dict):return answer
    findings=findings if isinstance(findings,list) else []
    touched_docs,touched_files,touched_rels,doc_level=set(),set(),set(),set()
    rows_by_doc={};header_fields={};related_docs=set();keep_all_docs=False
    def add_doc(ref):
        if isinstance(ref,str) and ref:
            did=ref.split('/',1)[0]
            touched_docs.add(did);related_docs.add(did)
    for item in findings:
        if not isinstance(item,dict):continue
        prob=str(item.get('problem') or '');did=item.get('document')
        if prob=='ACTUAL_PACKING_MISSING':keep_all_docs=True
        if isinstance(did,str) and did:touched_docs.add(did)
        elif isinstance(item.get('file'),str) and item['file']:touched_files.add(item['file'])
        for k in ('source_documents','available_documents'):
            for v in (item.get(k) or []) if isinstance(item.get(k),list) else []:add_doc(v)
        for k in ('invoice_row','packing_row','goods_row','correction_row'):add_doc(item.get(k))
        for k in ('goods_rows','source_rows'):
            for v in (item.get(k) or []) if isinstance(item.get(k),list) else []:add_doc(v)
        rel=str(item.get('relation') or '')
        if rel:touched_rels.add(rel.split('[',1)[0])
        if 'PACKING' in prob:touched_rels.add('packing_links')
        if 'PRODUCT' in prob or 'MASTER' in prob:touched_rels.add('product_candidates')
        if 'DOCUMENT' in prob or 'EXPORTER' in prob or 'SUPPLEMENT' in prob:
            touched_rels.update(('document_links','exporter_assignments'))
        if 'COUNTRY' in prob or 'DESTINATION' in prob:touched_rels.add('pl_destination_countries')
        if not isinstance(did,str) or not did:continue
        if isinstance(item.get('rows'),list) and item['rows']:
            rows_by_doc.setdefault(did,[]).extend(r for r in item['rows'] if isinstance(r,dict))
            continue
        header=re.fullmatch(r'fields\.([a-zA-Z_][a-zA-Z0-9_]*)(?:\..+)?',str(item.get('at') or ''))
        binding_error=prob=='SOURCE_BINDING_INVALID' or (prob=='INVALID_STRUCTURE' and item.get('reason')=='field_shape')
        if header and binding_error and not item.get('row'):
            header_fields.setdefault(did,set()).add(header[1])
        else:doc_level.add(did)
    def same_anchor(a,b):
        return isinstance(a,dict) and isinstance(b,dict) and all(a.get(k)==b.get(k) for k in ('sheet','row','page') if k in a or k in b)
    docs_out=[]
    for doc in answer.get('documents') or []:
        if not isinstance(doc,dict):docs_out.append(doc);continue
        did=doc.get('id');tag=doc.get('file')
        if not (keep_all_docs or did in touched_docs or tag in touched_files):
            docs_out.append({**({'file':tag} if tag else {}),'id':did,'role':doc.get('role'),
                **({'sheet':doc.get('sheet')} if doc.get('sheet') else {}),
                'rows_anchors':[r.get('anchor') for r in doc.get('rows') or [] if isinstance(r,dict)],'passed_omitted':True})
            continue
        target_rows=rows_by_doc.get(did,[])
        target_fields=header_fields.get(did)
        # A header-only binding error needs the old field and row anchors, not
        # the accepted model row bodies. The original material remains in the request.
        header_only=(target_fields and not target_rows and did not in doc_level and
                     did not in related_docs and tag not in touched_files and not keep_all_docs)
        if (target_rows and did not in doc_level) or header_only:
            kept=[];omitted=[]
            for r in doc.get('rows') or []:
                anchor=r.get('anchor') if isinstance(r,dict) else None
                if any(same_anchor(anchor,ta) for ta in target_rows):kept.append(r)
                else:omitted.append(anchor)
            entry={k:v for k,v in doc.items() if k!='rows'};entry['rows']=kept
            if header_only and isinstance(entry.get('fields'),dict):
                entry['fields']={key:value for key,value in entry['fields'].items() if key in target_fields}
            if omitted:entry['passed_rows_anchors']=omitted
            docs_out.append(entry)
        else:docs_out.append(doc)
    rels_in=answer.get('relations')
    if isinstance(rels_in,dict):
        rels_out={rk:(rv if (rk in touched_rels or keep_all_docs) else {'count':len(rv) if isinstance(rv,list) else 1,'passed_omitted':True})
                  for rk,rv in rels_in.items()}
    else:rels_out=rels_in
    out={'documents':docs_out}
    if 'relations' in answer:out['relations']=rels_out
    if 'issues' in answer:out['issues']=answer['issues']
    return out


class JointRequest:
    """One request for a whole small batch: per-file facts and their relations together.

    Each file's facts are still bound by that file's own Extractor; relations
    are mapped onto the same IDs and parsed by RelationRequest. No separate
    relation call and no re-pairing of already extracted facts (InvoicePL joint route).
    """
    id_keys=_RELATION_ID_KEYS

    def __init__(self,extractors,descriptor,read_documents=(),relations=True,controller=None):
        # relations=False: one file of the grouped route; cross-file relations come later.
        self.extractors=list(extractors);self.descriptor=descriptor;self.relations=relations
        self.read_documents=list(read_documents)
        self.tags={f'F{n}':ex for n,ex in enumerate(self.extractors,1)}
        self.diagnostics={'logical_requests':0,'structure_repairs':0,'files':len(self.extractors)}
        merged=[x.merged_view for x in self.extractors if getattr(x,'merged_view',None)]
        if merged:self.diagnostics['merged_view_records']=sum(m['records_added'] for m in merged)
        self.retry_reason=None;self.completeness_note=None;self.group=None
        # Each model answer as returned, kept for replay; the caller moves them out of metrics.
        self.answers=[]
        # One controller per run: review timeouts are counted across all files (route v1.1 §6.9).
        self.controller=controller if controller is not None else DegradationController(review_wait_policy())

    def build_ai_request(self,materials):
        prompt=Path(__file__).with_name('prompt.txt').read_text(encoding='utf-8')+recognition_notes(self.extractors)
        if self.relations:prompt+='\n'+JOINT_ENVELOPE+'\n--- 关系规则 ---\n'+Path(__file__).with_name('relations_prompt.txt').read_text(encoding='utf-8')
        else:prompt+='\n'+FILE_ENVELOPE
        if self.read_documents:prompt+=JOINT_EXCHANGE_SCOPE
        if self.retry_reason:prompt+='\n上次回答不是可解析的完整JSON（'+self.retry_reason+'），请完整重答。'
        if self.completeness_note:
            prompt+=('\n上次回答不完整：'+'；'.join(self.completeness_note)
                +'。请对照原件完整重答本次全部资料，不要只补缺的部分。')
        parts=[prompt]
        if self.read_documents:
            parts.append('\n=== 已由程序读取的资料 ===\n'+serialize_documents_for_prompt(self.read_documents))
        images=[]
        for tag,ex in self.tags.items():
            images.extend(ex.material.images)
            parts.append(f'\n=== FILE {tag} 材料入口：{ex.snapshot.material_id} 名称：{ex.snapshot.source_name} 视觉证据：'
                +json.dumps([{'sheet':p.worksheet_name,'page':p.page_number} for p in ex.material.images],ensure_ascii=False)+' ===\n'+ex.material.content)
        review=getattr(self,'review',None)
        if review:
            compact_prev=compact_review_answer(review[0],review[1])
            parts.append(JOINT_REVIEW+'\n你上次的回答：'+json.dumps(compact_prev,ensure_ascii=False,separators=(',',':'))
                +'\n程序回读与校验后仍未闭合的问题：'+json.dumps(review[1],ensure_ascii=False,separators=(',',':')))
            if review[2]:
                parts.append('\n本次复核同时核对已关联的这些采购行的业务行号。只补原行号或带原件证据的未载/不确定结论，不改关联和已绑定项：'
                    +json.dumps(review[2],ensure_ascii=False,separators=(',',':')))
            if review[3]:
                parts.append('\n本次复核同时核对下列已选公司行的现有中文地址候选。仅在对应原公司行的interpretations给company_address_status，'
                    '以所列候选的同一原件位置引用原文为evidence。判定为usable、placeholder或uncertain；没有可用地址不另外取其他公司的值。'
                    '实际值原样保留。不要重写公司代码或关联：'+json.dumps(review[3],ensure_ascii=False,separators=(',',':')))
        content=''.join(parts)
        self.diagnostics.setdefault('request_characters',[]).append(len(content))
        effort,thinking=(REVIEW_EFFORT,None) if review else ('low','disabled')
        # The wait follows what this request sends beyond the fixed instructions: the
        # material (first pass and re-asks), plus the previous answer and findings (reviews).
        effort,thinking,cap=apply_call_mode(effort,thinking,len(content)-len(prompt))
        return AITextRequest(content,images=tuple(images),reasoning_effort=effort,thinking_policy=thinking,attempt_timeout_seconds=cap)

    def parse_ai_response(self,response):
        self.diagnostics.setdefault('response_characters',[]).append(len(response.content))
        self.answers.append({'group':self.group,'text':response.content})
        value=strict_json(response)
        require_structure(isinstance(value.get('documents'),list),'$.documents')
        require_structure(isinstance(value.get('relations',{}),dict),'$.relations')
        require_structure(isinstance(value.get('issues',[]),list),'$.issues')
        return value

    def map_ids(self,node,mapping,key=None):
        return resolve_prompt_ids(node,self.read_documents,mapping,key=key)

    def request(self,service,group):
        materials=tuple(ex.material for ex in self.extractors)
        self.retry_reason=None
        for attempt in range(2):
            self.diagnostics['logical_requests']+=1
            self.group=group+('-retry' if attempt else '')
            try:
                with request_diagnostic_context(group_id=self.group):
                    return structure_business_input(self,service,materials)
            except StructuredResultError as exc:
                diagnostic=failure_diagnostic(exc)
                if attempt or diagnostic['code'] not in {'INVALID_JSON','INVALID_STRUCTURE'}:raise
                self.retry_reason=diagnostic['code'];self.diagnostics['structure_repairs']+=1
                self.diagnostics.setdefault('first_structure_failure',diagnostic)

    def extract(self,service):
        try:
            with call_mode_context(self.controller.mode(KIND_FIRST_PASS)):
                raw=self.request(service,'customs-joint')
            result=self.bind(raw)
            raw,result=self.complete(service,raw,result)
            first_hits=scoped_review_notices(result[0])
            items=self.hard_items(raw,result[0])
            # High-reasoning review only for findings of the four checks (and the cell-level
            # completeness guard) that the fast first pass left open; it returns a patch only.
            # A second review runs only when the first patch introduced new kinds of problems.
            # Common mechanism: route v1.1 §6.3/§6.9 (at most 2, timeouts count, degradation).
            seen={(i.get('problem'),i.get('reason')) for i in items};state={'result':result,'patched':False}
            def ask(value,findings,mode,attempt):
                self.review=(value,list(findings),self.purchase_line_review_context(*state['result']),
                             self.company_address_review_context(*state['result']))
                self.diagnostics['second_review_items' if attempt>1 else 'review_items']=len(findings)
                tick=time.monotonic()
                try:return self.request(service,'customs-joint-review'+('-2' if attempt>1 else ''))
                finally:
                    self.review=None
                    self.diagnostics['review_elapsed_ms']=self.diagnostics.get('review_elapsed_ms',0)+round((time.monotonic()-tick)*1000)
            def merge(value,patch):
                if not state['patched']:
                    self.diagnostics['first_pass']={'source_stages':self.diagnostics.get('source_stages'),
                        'relation_remaining':[d.get('code') for d in self.diagnostics.get('relation_remaining_review_diagnostics',[])]}
                state['patched']=True
                for key in ('relation_remaining_review_diagnostics','relation_first_structure_failure','relation_invalid_paths','description_review_diagnostics'):
                    self.diagnostics.pop(key,None)
                self.relation_invalid=[]
                return merge_joint_patch(value,patch)
            def validate(candidate):
                state['result']=self.bind(candidate)
                return self.hard_items(candidate,state['result'][0])
            def progress(previous,current,attempt):
                signature={(i.get('problem'),i.get('reason')) for i in current}
                if signature<=seen:return False
                seen.update(signature);return True
            def failure(exc):
                self.diagnostics['review_failure']=failure_diagnostic(exc);return self.diagnostics['review_failure']['code']
            outcome=run_targeted_reask(value=raw,findings=items,ask=ask,merge=merge,validate=validate,
                controller=self.controller,kind=KIND_REVIEW,progress=progress,failure=failure)
            raw,result=outcome.value,state['result']
            # The review may withdraw only the model's own notices: the completeness gaps were
            # not re-checked by it, so the program's notices about them stay.
            kept=raw.get('issues') if isinstance(raw.get('issues'),list) else []
            lost=[n for n in getattr(self,'completeness_issues',[]) if n not in kept]
            if lost:
                raw={**raw,'issues':[*kept,*lost]};result=self.bind(raw)
            if outcome.attempts:self.diagnostics['review_reask']=outcome.to_dict()
            unreviewed=[a for a in outcome.attempts if a.outcome in {'timeout','skipped'}]
            if unreviewed and outcome.findings:
                # Degradation (route v1.1 §6.9): the draft is still produced; what the review
                # could not settle stays as its scoped notices, and this says why it was not reviewed.
                timed_out=sum(a.outcome=='timeout' for a in unreviewed)
                why=f'等待模型超时{timed_out}次' if timed_out else '本次运行复核已因多次超时停止'
                codes='、'.join(sorted({str(i.get('problem')) for i in outcome.findings}))
                raw={**raw,'issues':[*(raw.get('issues') if isinstance(raw.get('issues'),list) else []),
                    {**({} if self.relations else {'file':'F1'}),'kind':'uncertain','field':'疑难复核',
                     'reason':f'疑难复核未完成（{why}），以下问题未经复核：{codes}；相关字段按待复核处理，文件照常生成',
                     'action':'按制作检查报告逐项核对原件；网络或模型恢复后可重跑'}]}
                result=self.bind(raw)
            # Guard and check hits of the first pass, with whether the review closed them, so
            # field states keep the trail even where a review settled the finding.
            if first_hits:self.diagnostics['guard_hits']=guard_hit_records(first_hits,scoped_review_notices(result[0]))
            return result
        finally:
            for ex in self.extractors:
                if ex.book is not None:ex.book.close()

    def completeness_gaps(self,raw,payloads):
        """Structural omissions only: a file with no document, an Invoice with no goods row,
        or goods-bearing documents whose goods rows all failed to bind. Never business meaning."""
        gaps=[]
        for position,tag,doc_id in self.rejected:
            name=self.tags[tag].snapshot.source_name if tag in self.tags else '本批资料'
            gaps.append((tag if tag in self.tags else None,
                f'第{position+1}个文档（file={tag}，id={doc_id}）缺少有效file标签或id与其他文档重复，未采用；'
                '同一份资料只给一个文档对象，它的行都放在该文档的rows里',f'{name} 有部分资料因结构问题未能采用'))
        for tag,ex in self.tags.items():
            if not self.by_file.get(tag):
                gaps.append((tag,f'FILE {tag} 没有给出任何资料（与本批无关的文件也要给一份role=irrelevant的资料）',
                    f'{ex.snapshot.source_name} 未识别出任何资料'))
        goods_roles=GOODS_ROLES
        answered=[d for d in raw.get('documents',[]) if isinstance(d,dict)]
        for doc in answered:
            if doc.get('role') not in {'invoice','invoice_packing'}:continue
            rows=doc.get('rows') if isinstance(doc.get('rows'),list) else []
            if any(isinstance(r,dict) and r.get('kind','goods')=='goods' for r in rows):continue
            tag=doc.get('file') if self.relations else 'F1'
            name=self.tags[tag].snapshot.source_name if tag in self.tags else '本批资料'
            gaps.append((tag if tag in self.tags else None,f'资料{doc.get("id")}（role={doc.get("role")}）没有任何货物行',
                f'{name} 中的发票未识别出货物行'))
        if not gaps and any(d.get('role') in goods_roles for d in answered):
            documents=[d for p in (payloads or {}).values() if isinstance(p,dict) for d in p['documents']]+self.read_documents
            if not any(r['kind']=='goods' for d in documents if d['role'] in goods_roles for r in d['rows']):
                gaps.append((None,'回答中的货物行都没能回读到原件对应单元格','货物行未能对应到原件单元格'))
        return gaps

    def goods_bound(self,payloads):
        return sum(1 for p in (payloads or {}).values() if isinstance(p,dict) for d in p['documents']
                   if d['role'] in GOODS_ROLES for r in d['rows'] if r['kind']=='goods')

    def complete(self,service,raw,result):
        """Completeness guard: at most two full low-effort re-answers while an answer leaves
        something out. The most complete answer is kept (fewest gaps, then most bound goods
        rows); what is still missing becomes a notice."""
        self.completeness_issues=[]
        gaps=self.completeness_gaps(raw,result[0])
        if not gaps:return raw,result
        self.diagnostics['completeness_gaps']=[g[1] for g in gaps]
        # Row-level guard through the common re-ask loop (route v1.1 §6.2/§6.3): full
        # low-effort re-answers, at most 2, timeouts counted; the most complete answer is kept.
        rounds=[];goods={id(raw):self.goods_bound(result[0])};labels={id(raw):'first'}
        def ask(value,findings,mode,attempt):
            self.completeness_note=[g[1] for g in findings]
            try:return self.request(service,'customs-joint-complete'+('-2' if attempt>1 else ''))
            finally:self.completeness_note=None
        def validate(candidate):
            payloads=self.bind(candidate)[0]
            remaining=self.completeness_gaps(candidate,payloads);goods[id(candidate)]=self.goods_bound(payloads)
            labels[id(candidate)]=f'reanswer{len(rounds)+1}'
            rounds.append({'gaps':[g[1] for g in remaining],'goods_rows':goods[id(candidate)]})
            return remaining
        def keep(current,current_gaps,candidate,candidate_gaps):
            return (len(candidate_gaps),-goods[id(candidate)])<(len(current_gaps),-goods[id(current)])
        def failure(exc):
            self.diagnostics['completeness_failure']=failure_diagnostic(exc);return self.diagnostics['completeness_failure']['code']
        outcome=run_targeted_reask(value=raw,findings=gaps,ask=ask,merge=lambda current,again:again,validate=validate,
            controller=self.controller,kind=KIND_REASK,keep=keep,failure=failure)
        self.diagnostics['completeness_rounds']=rounds
        if any(a.outcome in {'timeout','skipped'} for a in outcome.attempts):self.diagnostics['completeness_reask']=outcome.to_dict()
        raw,gaps=outcome.value,outcome.findings;self.diagnostics['completeness_adopted']=labels[id(raw)]
        if gaps:
            self.diagnostics['completeness_remaining']=[g[1] for g in gaps]
            # Program-made notices; extract() restores any that a later review patch dropped.
            self.completeness_issues=[{**({'file':tag} if tag else {}),'kind':'uncertain','field':'识别完整性',
                   'reason':'重新识别后仍不完整：'+user_text,'action':'核对原件后重跑'} for tag,_,user_text in gaps]
            raw={**raw,'issues':[*(raw.get('issues') if isinstance(raw.get('issues'),list) else []),*self.completeness_issues]}
        # Re-bind the kept answer so every file's state matches it.
        return raw,self.bind(raw)

    def purchase_line_review_context(self,payloads,relations):
        # Only the already requested review may reconsider these source rows.
        linked={link['purchase_row'] for link in (relations or {}).get('purchase_links',[]) if link.get('basis')}
        if not linked:
            return []
        model_docs={program:model for model,program in self.mapping.items()}
        targets=[]
        for payload in payloads.values():
            if not isinstance(payload,dict):
                continue
            for doc in payload['documents']:
                if doc['role']!='purchase_order' or doc['id'] not in model_docs:
                    continue
                for row in doc['rows']:
                    if row['id'] not in linked or row['kind']!='goods':
                        continue
                    fields=row['fields']
                    status=fields.get('po_line_status',{})
                    if norm(fields.get('po_line',{}).get('value')) or (status.get('value')=='not_stated'
                            and status.get('provenance')=='model_interpretation' and status.get('evidence')):
                        continue
                    targets.append({'document':model_docs[doc['id']],'row':row['anchor']})
        return targets

    def company_address_review_context(self,payloads,relations):
        selected={edge['company_row'] for edge in (relations or {}).get('exporter_assignments',[])
                  if edge.get('company_row') and edge.get('basis') and edge.get('output_mode')!='1039'}
        if not selected:
            return []
        model_ids={document:model for model,document in self.mapping.items()}
        targets=[]
        for extractor in self.tags.values():
            payload=payloads.get(extractor.snapshot.sha256)
            if not isinstance(payload,dict):
                continue
            for doc in payload['documents']:
                if doc['role']!='company_master' or doc['id'] not in model_ids:
                    continue
                model_id=model_ids[doc['id']]
                for row in doc['rows']:
                    if row['kind']!='mapping' or row['id'] not in selected:
                        continue
                    address=row['fields'].get('address')
                    status=row.get('company_address_status')
                    sheet=row['anchor'].get('sheet')
                    if address and not extractor.company_address_evidence_matches(address,status,sheet):
                        targets.append({'document':model_id,'row':row['anchor'],'current_address':{
                            'value':address['value'],'ref':address['ref']}})
        return targets

    def hard_items(self,raw,payloads=None):
        """Open findings of the four checks, located by the model's own IDs."""
        reverse={v:k for k,v in self.mapping.items()}
        def model_id(value):
            if not isinstance(value,str):return value
            if value in reverse:return reverse[value]
            for program,mine in reverse.items():
                if value.startswith(program+':'):return mine+'/'+value[len(program)+1:]
            return value
        items=[];grouped={}
        for stage in self.diagnostics.get('source_stages',[]):
            tag=stage['joint_file']
            for d in stage.get('remaining_review_diagnostics',[]):
                if d.get('code')=='BUYER_ADDRESS_SOURCE_REVIEW':continue
                item={'file':tag,'problem':d.get('code'),'reason':d.get('reason')}
                found=re.match(r'^\$\.documents\[(\d+)\](?:\.rows\[(\d+)\])?(.*)$',d.get('path',''))
                if found and int(found.group(1))<len(self.doc_ids[tag]):
                    i=int(found.group(1));item['document']=self.doc_ids[tag][i]
                    rows=self.by_file[tag][i].get('rows',[])
                    if found.group(2) is not None and int(found.group(2))<len(rows) and isinstance(rows[int(found.group(2))],dict):
                        item['row']=rows[int(found.group(2))].get('anchor')
                    item['at']=found.group(3).lstrip('.') or None
                else:item['at']=d.get('path')
                for key in ('fields','metric','selected_header','verified_row_sum','missing_dependencies','per_unit_fact','instruction'):
                    if key in d:item[key]=d[key]
                if d.get('code')=='FACTORY_IDENTITY_UNRESOLVED':
                    item['instruction']=('只核对这条原件货物的实际生产工厂及已关联范围。若独立发票本身没写工厂但同范围实际PL原件已有，'
                        '不再布置补工厂的待办。仍不能确认实际生产工厂时，issues用标准field=factory、对应file及scope=source，'
                        '报告具体原件或待确认原格。无明确资料和字段作用范围的附带说明写info，不扩大到其他货物。')
                if d.get('code')==CELL_GUARD_CODE:
                    item.update({'sheet':d.get('sheet'),'column':d.get('column'),'source_rows':d.get('source_rows'),
                        'samples':d.get('samples'),'header':d.get('header')})
                    item['instruction']=('这条文档的这些货物行里，该列有非空原格（含合并区域继承的格），既没有被任何字段或解释证据引用，'
                        '也没有声明与本次报关输出无关。逐行对照原件判断：属于规格、型号、料厚、表面处理、柜号等报关需要的内容，'
                        '就写进对应货物行的字段（ref引用该行原格，合并区域引用锚格；规格可用ref.cells连同本行其他规格格一起引用）；'
                        '整列确与本次报关输出无关时，在该文档修改中给"ignored_columns":[{"sheet":表名,"columns":[列字母],"reason":理由}]。'
                        '不为凑覆盖而乱填字段，也不要删除已正确的字段')
                if 'pallets' in (item.get('at') or '') or d.get('code')=='PALLET_BASIS_MISSING':
                    item['pallet_instruction']=('托号或托号范围（如1-3、14-14）不是托数，不写进fields.pallets；原件有实际托数格才绑定pallets。'
                        '按托号分组时给package_group（ref为托号格或其合并区域左上格，coverage_anchors为全部成员行）并附pallet_range:[首托号,末托号]')
                if d.get('reason')=='document_metric_requires_explicit_total_scope_and_evidence':
                    item['instruction']=('若该表头数是全票合计，给出完整字段（ref与measurement），measurement为'
                        '{"scope":"document","basis":"total","evidence_refs":[合计标签或依据格]}；若不是全票合计，给null撤回该表头字段，逐行数值保留')
                if d.get('reason')=='goods_row_without_quantity_and_zero_amount_confirm_shipped_goods':
                    item['instruction']=('该货物行没有数量、金额为零。对照原件（含同行备注、说明列）判断它是否本次实际出货的货物：'
                        '只是说明、未出货型号、模板或备注行时，把该行kind改为note；确是本次出货（如免费样品）时保留为goods，'
                        '并绑定原件数量；不要为凑数填数量')
                if d.get('code')=='MARK_LABELS_NOT_COPIED':
                    item['labels']=d.get('labels')
                    item['instruction']=('唛头绑定格下方紧接着还有这些栏目标签，原值里没有。它们与唛头一起印在箱上：属于同一唛头区就照抄进shipping_mark'
                        '（ref用cells列出全部唛头格），不留空也不删除；确属其他内容时保留原值并在reason说明')
                if d.get('code')=='MASTER_BRAND_TYPE_NOT_BOUND':
                    item['instruction']=('这条主档行给了brand_status却没有brand_type。若原档确有法定品牌类型列，在source_columns给该列原表头和适用行；'
                        '只有旧有无牌状态时不补品牌类型。以{"field":"brand_status","value":null}撤回误放的申报类型解释。')
                if d.get('code')=='CUSTOMS_COUNT_EXCEPTION_REVIEW':
                    if d.get('count_choice') is not None:
                        item.update(count_choice=d['count_choice'],applicable_scope=d['applicable_scope'])
                    item['instruction']=('你选了非纸箱的报关件数口径，并称原件有明确规定。只有原件明确写给报关或申报的件数要求才算'
                        'explicit_customs_instruction；TOTAL PACKAGES、Crate、托数/尺寸或一般包装描述都不算。原件没有这样的要求时，'
                        '在该文档interpretations给{"field":"customs_count_basis","value":null}撤回；确有要求时重新核对所选口径与该要求是否相符，'
                        '不因出现报关字样就保留与原文不同的口径；按原文重判该选择，并在reason引用要求及适用范围')
                if d.get('reason')=='carton_classification_required_even_without_selected_pallet_count':
                    item['instruction']=('按原件判断这些行的箱是托内箱还是散箱：全票一致时只在document.interpretations给一条carton_kind（pallet/loose）及原件依据，'
                        '不必逐行重复；不一致时逐行给')
                # The same finding on many rows is one decision: list it once with its rows.
                key=json.dumps({k:v for k,v in item.items() if k!='row'},ensure_ascii=False,sort_keys=True,default=str)
                same=grouped.get(key)
                if same is not None:
                    if 'row' in item and item['row'] not in same.setdefault('rows',[]):same['rows'].append(item['row'])
                    continue
                if 'row' in item:item['rows']=[item.pop('row')]
                grouped[key]=item
                if item not in items:items.append(item)
        # Completeness (check 3): Invoice goods with no actual packing scope anywhere in the batch.
        documents=[d for p in (payloads or {}).values() if isinstance(p,dict) for d in p['documents']]+self.read_documents
        if self.relations and not any(document_has_role(d,'packing') or d['role']=='direct_supply' for d in documents):
            for d in documents:
                if d['role']=='invoice' and any(r['kind']=='goods' for r in d['rows']):
                    items.append({'problem':'ACTUAL_PACKING_MISSING','document':model_id(d['id']),
                        'reason':'本批没有任何实际装箱资料覆盖这些Invoice货物。请重新判断：若该文件本身同时是实际装箱资料，在本文档的修改中给"role":"invoice_packing"并在interpretations给packing_role=actual_shipment及原件依据，同一货物行只列一次，不另建PL文档；若确实只是Invoice，保持原状并在issues说明缺PL'})
        relations=raw.get('relations',{}) if isinstance(raw.get('relations'),dict) else {}
        for d in [*getattr(self,'relation_invalid',[]),*self.diagnostics.get('relation_remaining_review_diagnostics',[]),*self.diagnostics.get('description_review_diagnostics',[])]:
            item={'problem':d.get('code'),'reason':d.get('reason')}
            found=re.match(r'^\$\.([a-z_]+)\[(\d+)\]',d.get('path',''))
            if found:
                collection,position=found.group(1),int(found.group(2))
                item['relation']=f'{collection}[{position}]'
                if isinstance(relations.get(collection),list) and position<len(relations[collection]):item['current']=relations[collection][position]
            for key in ('invoice_row','packing_row','goods_row','goods_rows','source_rows','missing_fields','correction_row',
                        'source_documents','available_documents','available_company_rows'):
                if key in d:item[key]=[model_id(x) for x in d[key]] if isinstance(d[key],list) else model_id(d[key])
            for key in ('kind','decision_status','required_action'):
                if key in d:item[key]=d[key]
            if d.get('code')=='DESCRIPTION_NOT_CARRIED':
                item['words']=d.get('words')
                item['instruction']=('对应Invoice行写明的描述/规格，这条PL货物行没有，但同一PL的其他货物行有（常见为一格共有描述或组标题管着下面几行，只绑给了第一行）。'
                    '若该共有格适用于本行，在本行description或specification用ref.cells同时引用共有格和本行原格，value按原文连接；'
                    '确实不适用时保持原样并在reason说明。只改documents里这一行，不改关联')
            if item not in items:items.append(item)
        return items

    def bind(self,raw):
        payloads={};mapping={};notices=[];self.doc_ids={tag:[] for tag in self.tags};self.rejected=[]
        by_file={tag:[] for tag in self.tags}
        for i,doc in enumerate(raw['documents']):
            if not self.relations and isinstance(doc,dict):
                # One file: its tag is implied and a missing id is numbered in order.
                doc.setdefault('file','F1');doc.setdefault('id',f'F1.{i+1}')
            tag=doc.get('file') if isinstance(doc,dict) else None
            if tag not in by_file or not isinstance(doc.get('id'),str) or doc['id'] in mapping:
                self.rejected.append((i,tag,doc.get('id') if isinstance(doc,dict) else None))
                notices.append({'source':'整票识别','field':'来源结构','kind':'uncertain','important':True,
                    'reason':f'第{i+1}个识别文档缺少有效FILE标签或唯一id，未采用','action':'核对原件后重跑'})
                continue
            ex=self.tags[tag];mapping[doc['id']]=f'{ex.snapshot.sha256[:16]}:{len(by_file[tag])}';self.doc_ids[tag].append(doc['id'])
            entry={k:v for k,v in doc.items() if k not in {'file','id'}}
            if isinstance(entry.get('rows'),list):entry['rows']=fold_same_anchor_rows(copy.deepcopy(entry['rows']))
            by_file[tag].append(entry)
        file_issues={tag:[] for tag in self.tags};batch_issues=[]
        for item in raw.get('issues',[]):
            tag=item.get('file') if isinstance(item,dict) else None
            if not self.relations:tag='F1'
            if tag in file_issues:file_issues[tag].append({k:v for k,v in item.items() if k!='file'})
            else:batch_issues.append({k:v for k,v in item.items() if k!='file'} if isinstance(item,dict) else item)
        stages=[]
        for tag,ex in self.tags.items():
            stage={'source':ex.snapshot.source_name,'sha256':ex.snapshot.sha256,'joint_file':tag,'documents':len(by_file[tag])}
            try:
                try:payload=ex.parse_ai_response(_Response(json.dumps({'documents':by_file[tag],'issues':file_issues[tag]},ensure_ascii=False)))
                except (ValueError,KeyError,TypeError) as exc:
                    if ex.partial_result is None:raise
                    payload=ex.partial_result;stage['first_structure_failure']=failure_diagnostic(exc)
                remaining=list(ex.semantic_review_diagnostics(payload))
                if remaining:
                    # No repair round: unresolved findings stay as scoped notices.
                    payload.setdefault('issues',[]).extend(list(ex.unresolved_review_notices(payload,remaining)))
                    payload['recognition_reusable']=False
                    stage['remaining_review_diagnostics']=remaining
                payloads[ex.snapshot.sha256]=payload
            except Exception as exc:
                if 'cancel' in (type(exc).__name__+' '+str(exc)).lower():raise
                payloads[ex.snapshot.sha256]=exc
            stages.append(stage)
        self.diagnostics['source_stages']=stages
        self.mapping=mapping;self.by_file=by_file
        if not self.relations:
            payload=next(iter(payloads.values()))
            if isinstance(payload,dict) and notices:payload.setdefault('issues',[]).extend(notices)
            return payloads,None
        documents=[d for p in payloads.values() if isinstance(p,dict) for d in p['documents']]+self.read_documents
        relation_part=raw.get('relations',{})
        relation_raw={'packing_links':[],'product_candidates':[],'document_links':[],**relation_part,
            'issues':[*(relation_part.get('issues') if isinstance(relation_part.get('issues'),list) else []),*batch_issues]}
        relation_raw=self.map_ids(relation_raw,mapping)
        relation=RelationRequest(documents,self.descriptor)
        try:relations=relation.parse_ai_response(_Response(json.dumps(relation_raw,ensure_ascii=False)))
        except (ValueError,KeyError,TypeError) as exc:
            relations=relation.partial_result or {'packing_links':[],'product_candidates':[],'document_links':[]}
            relations['recognition_reusable']=False
            self.diagnostics['relation_first_structure_failure']=failure_diagnostic(exc.__cause__ or exc)
            self.diagnostics['relation_invalid_paths']=[d['path'] for d in relation.structure_diagnostics]
            self.relation_invalid=list(relation.structure_diagnostics)
            relations.setdefault('issues',[]).append({'kind':'uncertain','field':'跨资料关联','source':'来源关系','important':True,
                'reason':'部分关联未通过ID或角色校验，未采用；其他有效关联保留','action':'核对相关资料对应关系'})
        remaining=list(relation.semantic_reviews(relations))
        # A description left off one PL row is a located notice on that row, not a
        # failed relation: the link and every bound value stay as they are.
        located=[d for d in remaining if d.get('code')=='DESCRIPTION_NOT_CARRIED']
        remaining=[d for d in remaining if d not in located]
        where={r['id']:r.get('location') for d in documents for r in d['rows']}
        for d in located:
            relations.setdefault('issues',[]).append({'kind':'uncertain','field':'规格','source':where.get(d['packing_row']) or '来源关系',
                'reason':'该行可能漏了同组共有的描述或规格（对应Invoice行写有：'+' '.join(d.get('words',[])[:12])+'）；请对照原件核对',
                'action':'核对原件后补充或修改','important':True,'notice_level':'important'})
        if located:self.diagnostics['description_review_diagnostics']=located
        if remaining:
            relations['recognition_reusable']=False
            relations['relation_review']={'status':'UNRESOLVED','diagnostics':remaining,'attempts':0}
            relations.setdefault('issues',[]).append({'kind':'uncertain','field':'关系语义复核','source':'来源关系',
                'reason':'部分跨资料关系未闭合（'+'、'.join(sorted({d['code'] for d in remaining}))+'）；已绑定货物与其他有效关系保留',
                'action':'按制作检查报告核对原件或明确补充','important':True})
            self.diagnostics['relation_remaining_review_diagnostics']=remaining
        if notices:relations.setdefault('issues',[]).extend(notices)
        self.mapping=mapping;self.by_file=by_file
        return payloads,relations

class PackingColumnsRequest:
    """Classify only selected 1039 source columns; never return business facts."""
    def __init__(self,scopes,descriptor):
        self.scopes=scopes;self.descriptor=descriptor;self.answers=[]
        tables=[]
        for i,scope in enumerate(scopes,1):
            reader,doc,rows=scope['reader'],scope['document'],scope['rows']
            sheet=rows[0]['anchor']['sheet'];ws=reader.book[sheet]
            anchors=merged_anchor_map(ws)
            def cells_at(n,columns):
                result=[]
                for col in columns:
                    at=anchors.get((n,col),(n,col));cell=ws.cell(*at)
                    if cell.value is not None:
                        result.append({'column':col,'cell':cell.coordinate,'value':text(cell.value)})
                return result
            def source_rows(items):
                return [{'row':r['anchor']['row'],'cells':cells_at(r['anchor']['row'],range(1,ws.max_column+1))} for r in items]
            selected=source_rows(rows)
            context=source_rows(scope.get('context_rows',[]))
            columns=sorted({c['column'] for r in selected+context for c in r['cells']})
            first=min(r['anchor']['row'] for r in doc['rows'] if r['kind']=='goods' and r['anchor'].get('sheet')==sheet)
            headers=[c for n in range(1,first) for c in cells_at(n,columns)]
            scope.update(key='T'+str(i),columns=set(columns),header_cells={c['cell'] for c in headers},sheet=sheet)
            tables.append({'id':scope['key'],'source':doc['source'],'sheet':sheet,'columns':columns,
                           'headers':headers,'selected_goods_rows':selected,'context_goods_rows':context})
        self.content=json.dumps({'tables':tables},ensure_ascii=False,separators=(',',':'))
        self.diagnostics={'logical_requests':0,'input_characters':len(self.content)}
    def build_ai_request(self,materials):
        prompt="""只完成1039原行列分类，列保留决策与表头注释分开返回。货物行已由本票关系确定，严禁增删行、重新识别数量/金额/品牌/包装组或返回fields。
selected_goods_rows是本次待补行；context_goods_rows仅是模型已确认的同一1039组、同源同表其他货物行，供理解列语义。不得修改上下文行或将其他报关组纳入。
下面是这些货物行全部非空有效列（含隐藏列、打印区外列及合并格锚值）与必要表头；只判断各列为goods（货物/出货资料）或contact（客户地址、联系人、电话、传真、邮箱等联系方式）。
保留客户公司名称、唛头、每箱数量、箱规/托规、采购引用以及报关扩展列。联系方式不得进入goods。若同列或同格混合两种语义，不能整列goods放行，未能安全确认的列省略并说明issues，输出将保留待复核提示。
返回JSON：{"tables":[{"id":"T1","pl_columns":[{"column":1,"role":"goods"},{"column":2,"role":"goods","label":{"ref":{"cell":"B10"}}},{"column":3,"role":"contact"}],"issues":[]}],"issues":[]}。
先独立完成column及goods/contact角色。第一种无label的goods结构就是完整合法的列决策；每个表返回全部已确认列。
label仅是已有可靠表头时可附带的注释，只能引用本表提供的真实表头格；没有表头则省略label，不能因此省略已确认的货物列。不寻找或编造标签来满足格式，也不改写原格。仍无法确认货物/联系方式的列省略并在对应表issues说明。"""
        request=prompt+'\n'+self.content
        self.diagnostics['request_characters']=len(request)
        effort,thinking,cap=apply_call_mode('low','disabled',len(self.content))
        return AITextRequest(request,reasoning_effort=effort,thinking_policy=thinking,attempt_timeout_seconds=cap)
    def parse_ai_response(self,response):
        self.answers.append({'group':'customs-1039-columns','text':response.content})
        result=strict_json(response)
        require_structure(isinstance(result.get('tables'),list),'$.tables')
        known={s['key']:s for s in self.scopes};selected={};notices=[]
        def keep_issues(items,source,scope=None):
            # 仅传递说明；不解析文字、猜列号或据此改变角色。
            for item in items if isinstance(items,list) else []:
                reason=item if isinstance(item,str) else item.get('reason') if isinstance(item,dict) else None
                if not isinstance(reason,str) or not reason.strip():continue
                notice=source_issues([{'kind':'uncertain','field':'1039源行','reason':reason,
                    'action':'按所列原因核对原材料或明确补充后重新生成'}],source)[0]
                notice.update(important=False,notice_level='general')
                if scope is not None:notice['source_review_scope']={'documents':[scope['document']['id']],'rows':[r['id'] for r in scope['rows']]}
                notices.append(notice)
        keep_issues(result.get('issues',[]),'1039原行列分类')
        for table in result['tables']:
            require_structure(isinstance(table,dict) and table.get('id') in known,'$.tables.id')
            key=table['id'];require_structure(key not in selected,'$.tables.id')
            scope=known[key];columns=copy.deepcopy(table.get('pl_columns',[]))
            require_structure(isinstance(columns,list),'$.tables.pl_columns')
            keep_issues(table.get('issues',[]),scope['document']['source']+' / '+scope['sheet'],scope)
            for column in columns:
                require_structure(isinstance(column,dict) and column.get('column') in scope['columns'],'$.tables.pl_columns.column')
                if column.get('label'):
                    ref=column['label'].get('ref',{})
                    coordinates=scope['reader'].source_coordinates(ref,scope['sheet'])
                    require_structure(ref.get('sheet',scope['sheet'])==scope['sheet'] and
                        set(coordinates)<=scope['header_cells'],'$.tables.pl_columns.label')
            # packing_cells validates roles, binds labels, and rereads original values.
            rows=copy.deepcopy(scope['rows'])
            scope['reader'].packing_cells({**scope['document'],'pl_columns':columns},rows,scope['sheet'])
            selected[key]=rows
        return {'rows':selected,'issues':notices}
    def extract(self,service):
        self.diagnostics['logical_requests']+=1
        with request_diagnostic_context(group_id='customs-1039-columns'):
            return structure_business_input(self,service,(AITextMaterial('1039原行限定范围.json',self.content),))


def complete_1039_source_rows(model,documents,snapshots,service,descriptor,controller):
    """Attach crop-only source cells to existing rows; bound fields stay untouched."""
    groups=[]
    for ticket in model['tickets']:
        if ticket['kind']!='1039':continue
        originals=[original for row in ticket['source_goods'] for original in (row.get('packing_rows') or [row])]
        pending={row['id'] for row in originals if not row.get('source_cells_complete')}
        if pending:groups.append(({row['id'] for row in originals},pending))
    readers={};scopes=[];request=None;tick=time.monotonic()
    stats={'logical_requests':0,'input_characters':0};answers=[];notices=[]
    by_sha={s.sha256:s for s in snapshots}
    try:
        for doc in documents:
            doc_ids={row['id'] for row in doc['rows']}
            if not any(doc_ids & pending for _,pending in groups):continue
            snapshot=by_sha.get(doc.get('raw_sha256'))
            if snapshot is None:continue
            # A reused recognition snapshot deliberately has no materialized view.
            # The original XLSX is still available; rebuild only its local read view.
            if (snapshot.media_type=='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
                and not snapshot.content_view.parts and not snapshot.content_view.error_code):
                from dataclasses import replace
                from local_doc_output.phase_b.materials import build_content_view
                snapshot=replace(snapshot,content_view=build_content_view(snapshot.snapshot_path,snapshot.media_type,source_name=snapshot.source_name))
            if snapshot.sha256 not in readers:readers[snapshot.sha256]=Extractor(snapshot,descriptor)
            reader=readers[snapshot.sha256]
            if reader.book is None:continue
            for context_ids,pending_ids in groups:
                sheets=defaultdict(list)
                for row in doc['rows']:
                    if row['id'] in pending_ids and not row['anchor'].get('visual'):
                        sheets[row['anchor']['sheet']].append(row)
                for sheet,rows in sheets.items():
                    context=[row for row in doc['rows'] if row['id'] in context_ids-pending_ids
                        and not row['anchor'].get('visual') and row['anchor'].get('sheet')==sheet]
                    scopes.append({'reader':reader,'document':doc,'rows':rows,'context_rows':context})
        if not scopes:return False,stats,answers,notices
        request=PackingColumnsRequest(scopes,descriptor)
        with call_mode_context(controller.mode(KIND_FIRST_PASS)):
            result=request.extract(service)
        notices.extend(result['issues'])
        for scope in scopes:
            updates={r['id']:r for r in result['rows'].get(scope['key'],[])}
            for row in scope['rows']:
                if row['id'] not in updates:continue
                update=updates[row['id']]
                row['source_cells']=update['source_cells']
                row['source_cells_complete']=update['source_cells_complete']
                # Exchange facts may contain more than the visible extension columns.
                if scope['document']['id'].startswith('exchange:'):
                    row['source_cells_extensions']=list(dict.fromkeys([*scope['document']['fields'],*row['fields']]))
        return True,stats,answers,notices
    except Exception as exc:
        if 'cancel' in (type(exc).__name__+' '+str(exc)).lower():raise
        stats['failure']=failure_diagnostic(exc)
        # Existing 1039-source-row notice keeps an incomplete crop visible for review.
        return False,stats,answers,notices
    finally:
        if request is not None:
            stats.update(request.diagnostics);answers.extend(request.answers)
        stats['elapsed_ms']=round((time.monotonic()-tick)*1000)
        for reader in readers.values():
            if reader.book is not None:reader.book.close()
