"""报关文件输出正式版执行器（单次输出型 generate_once）。"""
from __future__ import annotations
import copy
import datetime as dt
import hashlib
import json
import os
import time
from concurrent.futures import ThreadPoolExecutor
from contextvars import copy_context
from pathlib import Path
from local_doc_output.ai_structuring import structure_business_input
from local_doc_output.source_materials import AITextMaterial,FORMULA_RESULTS_POLICY
from local_doc_output.phase_b.runtime import CandidateArtifact,PackageExecutionResult
from local_doc_output.phase_b.workspaces import ensure_regular_file,read_stable_json
from local_doc_output.phase_b.packages import validate_package_relative_path
from .exchange import ExchangeFormatError,has_exchange,read_exchange
from .recognition import Extractor,JointRequest,RelationRequest,SCHEMA,failure_diagnostic,source_issues,buyer_address_policy,review_wait_policy,complete_1039_source_rows,document_has_role,compact_source_content,serialize_documents_for_prompt,relation_fact
from .field_states import build_field_states,unverifiable_key_notices,verified_written_buyer_address_locations
from local_doc_output.extraction.reask import DegradationController,call_mode_context
from local_doc_output.extraction.replay import RecordingAIService,ReplayLog,merge_provider_attempts
from .business import HEADERS,build_model,digest,is_exchange,stable
from .workbooks import write_ticket,write_1039,write_mapping,write_report,validate_ticket,output_filename,result_line
from .notice_adapter import build_notices,display_field_name
from .notice_text import render_issues

STATE='customs-history:v1'
PRODUCT_MASTER_SOURCE_FIELDS=('product_name','unit','hs_code','material','use','supply_place')  # human_spec §3.3, §3.5.2
# Same adaptive boundary as InvoicePL recognition_policy.joint_input_chars: a
# small batch is read in one joint request (facts and relations together);
# larger batches use concurrent per-file requests plus one relation request.
JOINT_INPUT_CHARS=50000  # LDOS_CUSTOMS_JOINT_INPUT_CHARS overrides it (0 forces the grouped route)
JOINT_MAX_IMAGES=16

def source_issue_affects_ticket(issue,ticket):
    scope=issue.get('source_review_scope')
    if scope is None:
        return any(source.startswith(str(issue.get('source',''))+' / ') for line in ticket['lines'] for source in line['sources'])
    # Prepared goods already carry the confirmed PL/Invoice/PO source IDs.
    # A row finding must not become a file-wide finding when groups diverge.
    rows={rid for goods in ticket['source_goods'] for rid in [goods['id'],*goods.get('source_ids',[])]}
    documents={did for goods in ticket['source_goods'] for did in goods.get('source_document_ids',[])}
    return bool(rows.intersection(scope['rows']) or documents.intersection(scope['documents']))

def optional_product_master_notice(raw,issue,documents,tickets):
    if (raw.get('field')!='product_master' or issue.get('kind')!='missing'
            or raw.get('diagnostic') or type(raw.get('relation_issue_index')) is not int):
        return None
    evidence=raw.get('evidence')
    if not isinstance(evidence,list) or not evidence:
        return None
    source_documents={doc['id']:doc for doc in documents if is_exchange(doc)}
    rows={row['id']:doc for doc in source_documents.values() for row in doc['rows'] if row['kind']=='goods'}
    locations=[]
    for reference in evidence:
        if not isinstance(reference,dict) or not isinstance(reference.get('row'),str):
            return None
        rid=reference['row']
        doc=rows.get(rid)
        if not doc or reference.get('document')!=doc['id'] or not relation_fact(documents,reference):
            return None
        members=[(ticket,goods) for ticket in tickets for goods in ticket['source_goods'] if goods['id']==rid]
        if len(members)!=1 or members[0][0]['kind']!='1039':
            return None
        _,goods=members[0]
        for key in PRODUCT_MASTER_SOURCE_FIELDS:
            fact=relation_fact(documents,{'document':doc['id'],'row':rid,'field':key})
            if not fact or goods['fields'].get(key,{}).get('value')!=fact['value']:
                return None
        if goods['location'] not in locations:
            locations.append(goods['location'])
    return {**issue,'kind':'info','notice_level':'explanation','important':False,
            'source':' → '.join(locations),'reason':'涉及的1039货物已由交换表提供所需报关字段',
            'action':'无需补充报关品名信息表'}


def is_unscoped_model_missing(raw,issue):
    return (issue.get('kind')=='missing' and type(raw.get('relation_issue_index')) is int
            and raw.get('scope')=='batch' and raw.get('source')=='来源关系'
            and not any(raw.get(k) for k in ('diagnostic','evidence','source_sha256')))


def exchange_goods_documents(documents):
    return {row['id']:doc for doc in documents if is_exchange(doc)
            for row in doc['rows'] if row['kind']=='goods'}


def original_matches(documents,goods,doc,row,key):
    selected=goods['fields'].get(key)
    if not doc or not selected or key in goods.get('conflicted_fields',[]):
        return False
    original=relation_fact(documents,{'document':doc['id'],'row':row,'field':key})
    return bool(original and original.get('provenance') in {'source','recalculated_formula'} and selected==original)


def complete_batch_product_master_notice(raw,issue,documents,tickets):
    if (raw.get('field') not in {'product_master',display_field_name('product_master')}
            or not is_unscoped_model_missing(raw,issue) or not tickets):
        return None
    goods_docs=exchange_goods_documents(documents)
    master_docs={row['id']:doc for doc in documents if doc['role']=='product_master'
                 for row in doc['rows'] if row['kind']=='mapping'}
    checked=set()
    for ticket in tickets:
        if ticket['kind'] not in {'1039','four_sheets'} or not ticket['source_goods']:
            return None
        for goods in ticket['source_goods']:
            rid=goods['id']
            if rid in checked or not all(original_matches(documents,goods,goods_docs.get(rid),rid,key)
                                       for key in PRODUCT_MASTER_SOURCE_FIELDS):
                return None
            checked.add(rid)
            master=goods.get('product_key')
            if ticket['kind']=='four_sheets' and not (
                    original_matches(documents,goods,goods_docs.get(rid),rid,'brand_type')
                    or (goods['fields'].get('brand_type',{}).get('role_evidence',{}).get('role') in {'brand_type','declaration_brand_type'}
                        and original_matches(documents,goods,master_docs.get(master),master,'brand_type'))):
                return None
    if checked!=goods_docs.keys():
        return None
    return {**issue,'kind':'info','notice_level':'explanation','important':False,
            'reason':'本次全部报关组已按原件取得适用的申报字段','action':'无需补充报关品名信息表'}


def exchange_output_inventory_complete(documents,tickets):
    expected=exchange_goods_documents(documents)
    written=[goods['id'] for ticket in tickets for goods in ticket['source_goods']]
    return bool(expected and len(written)==len(set(written)) and set(written)==expected.keys())


def unscoped_exchange_model_explanation(raw,issue,complete):
    if (not complete or issue.get('kind') not in {'missing','conflict','uncertain'}
            or type(raw.get('relation_issue_index')) is not int or raw.get('scope')!='batch'
            or raw.get('source')!='来源关系'
            or any(raw.get(k) for k in ('diagnostic','evidence','source_sha256','review','source_review_scope'))):
        return None
    return {**issue,'kind':'info','notice_level':'explanation','important':False,
            'reason':'未定位到本次输出的具体资料范围。模型识别说明：'+issue['reason'],
            'action':'本项暂无可定位的操作'}


def optional_sales_purchase_notice(raw,issue,documents,tickets):
    if (raw.get('field') not in {'po_number',display_field_name('po_number'),HEADERS[3]}
            or not is_unscoped_model_missing(raw,issue) or not tickets):
        return None
    goods_docs=exchange_goods_documents(documents)
    checked=set()
    for ticket in tickets:
        if (ticket['kind'] not in {'1039','four_sheets'} or not ticket['source_goods']
                or ticket['fields'].get('mode',{}).get('value')!='sales'):
            return None
        for goods in ticket['source_goods']:
            rid=goods['id']
            if rid in checked or not original_matches(documents,goods,goods_docs.get(rid),rid,'po_number'):
                return None
            checked.add(rid)
    if checked!=goods_docs.keys():
        return None
    return {**issue,'kind':'info','notice_level':'explanation','important':False,
            'reason':'本次各组按销售金额处理，已保留交换表的采购订单号',
            'action':'无需为本次补充独立采购订单'}


def proven_invoice_factory_notice(issue,documents,relations,tickets):
    if issue.get('kind') not in {'missing','uncertain'}:
        return None
    if issue.get('source_review_code')=='FACTORY_IDENTITY_UNRESOLVED':
        scope=issue.get('source_review_scope') or {}
        invoice_goods=set(scope.get('rows',()))
        own=[d for d in documents if d['role']=='invoice'
             and any(r['id'] in invoice_goods for r in d['rows'] if r['kind']=='goods')]
        owned={r['id'] for d in own for r in d['rows'] if r['kind']=='goods'}
        if not invoice_goods or not invoice_goods<=owned or not set(scope.get('documents',()))<={d['id'] for d in own}:
            return None
    else:
        if (issue.get('field') not in {'factory',display_field_name('factory')} or issue.get('scope')!='source'
                or type(issue.get('source_issue_index')) is not int or issue.get('diagnostic')
                or not issue.get('source_sha256')):
            return None
        own=[d for d in documents if d.get('raw_sha256')==issue['source_sha256']]
        if not own or any(d['role']!='invoice' for d in own):
            return None
        invoice_goods={r['id'] for d in own for r in d['rows'] if r['kind']=='goods'}
    scoped_owners=[obj for d in own for obj in [d,*(r for r in d['rows'] if r['id'] in invoice_goods)]]
    if not invoice_goods or any(obj['fields'].get(key) for obj in scoped_owners for key in ('factory','factory_id')):
        return None
    links={rid:set() for rid in invoice_goods}
    for edge in relations.get('packing_links',[]):
        if edge.get('invoice_row') in links and edge.get('identity_status')=='confirmed' and edge.get('basis'):
            links[edge['invoice_row']].update(edge['packing_rows'])
    if not all(links.values()):
        return None
    covered=set().union(*links.values())
    owners={row:{source for source,targets in links.items() if row in targets} for row in covered}
    source_docs=exchange_goods_documents(documents)
    written={}
    for t in tickets:
        for goods in t['source_goods']:
            rid=goods['id']
            if rid in covered:
                if rid in written or len(owners[rid])!=1 or not owners[rid].issubset(goods.get('source_ids',[])):
                    return None
                matched=next((goods['fields'][key] for key in ('factory','factory_id')
                    if original_matches(documents,goods,source_docs.get(rid),rid,key)),None)
                if matched is None:
                    return None
                written[rid]=matched['location']
    if written.keys()!=covered:
        return None
    return {**issue,'kind':'info','notice_level':'explanation','important':False,
            'source':' → '.join(dict.fromkeys(written.values())),
            'reason':'独立发票未列生产工厂，本次关联货物的工厂已从交换表原件取得',
            'action':'无需补充本次生产工厂'}


def sha(path): return hashlib.sha256(path.read_bytes()).hexdigest()
def empty_state(): return {'schema_version':STATE,'recognition':{},'results':{},'artifacts':[]}
def package_identity():
    directory=Path(__file__).parent
    return digest([(p.name,sha(p)) for p in sorted(directory.iterdir()) if p.is_file() and p.suffix in {'.py','.txt','.json','.md'} and p.name!='package_files.sha256.json'])
def extraction_identity():
    return digest([SCHEMA,sha(Path(__file__).with_name('recognition.py')),sha(Path(__file__).with_name('prompt.txt')),FORMULA_RESULTS_POLICY])
def relation_identity(snapshots):
    # Human file aliases are not new business facts. Both recognition stages use
    # exact bytes and entry identities; relation rules have their own identity.
    return digest({'recognition':extraction_identity(),'prompt':sha(Path(__file__).with_name('relations_prompt.txt')),
        'sources':sorted({(s.material_id,s.sha256) for s in snapshots})})

def verify_artifacts(state,workspace):
    seen=set()
    for entry in state['artifacts']:
        name=validate_package_relative_path(entry['filename'])
        if name.casefold() in seen: raise ValueError('历史输出路径重复')
        seen.add(name.casefold())
        path=ensure_regular_file(workspace.formal_output_current,workspace.formal_output_current/name,must_exist=True)
        if sha(path)!=entry['sha256'] or path.stat().st_size!=entry['size_bytes']: raise ValueError('历史结果字节已变化，不能自动认定为相同有效结果')
        if entry['deliverable_id']=='customs_workbooks': validate_ticket(path)
    for result in state['results'].values():
        if result.get('complete') is not True or not set(result['files'])<=seen: raise ValueError('历史有效结果集合不完整')

def prepare_state(state_bytes,workspace):
    if state_bytes is None: return empty_state()
    state=json.loads(state_bytes)
    if not isinstance(state,dict) or state.get('schema_version')!=STATE or not isinstance(state.get('recognition'),dict) or not isinstance(state.get('results'),dict) or not isinstance(state.get('artifacts'),list):
        raise ValueError('报关运行登记损坏，不能以失效历史跳过材料')
    state_hash=hashlib.sha256(state_bytes).hexdigest()
    committed=False
    for history in workspace.history.glob('*.json'):
        entry=read_stable_json(history,root=workspace.root)
        if entry.get('disposition')=='COMMITTED' and (entry.get('formal_identity_after',{}).get('state') or {}).get('sha256')==state_hash: committed=True
    if not committed: raise ValueError('报关历史没有对应已成功提交记录，不用于跳过材料')
    verify_artifacts(state,workspace)
    return state

def plans(snapshots,state):
    signature=extraction_identity()
    entries={}
    for s in snapshots: entries.setdefault(s.sha256,set()).add(s.material_id)
    seen=set(); result=[]
    for s in snapshots:
        # 入口影响识别prompt及业务角色，是识别身份的一部分。旧无入口缓存不迁猜。
        key=signature+':entry='+s.material_id+':'+s.sha256
        cached=state['recognition'].get(key)
        if cached is not None and (cached.get('schema_version')!=SCHEMA or cached.get('input_entry')!=s.material_id or not isinstance(cached.get('documents'),list)): cached=None
        alias=s.sha256 in seen
        seen.add(s.sha256)
        conflict=len(entries[s.sha256])>1
        result.append((s,key,cached,alias,conflict))
    return result


def process_record(model,rendered,dispositions):
    """程序记录：识别说明、合同固定条款、每行来源和材料处理，只供追溯，不进《制作检查报告》。"""
    names={t['id']:Path(t.get('output_file') or '').name or '没有生成的货物' for t in model['tickets']}
    parts=[('识别说明',[f"{p['title']}：{p['message']}" for p in rendered if p['level']=='explanation']),
           ('合同固定条款',[f"{names.get(p.get('ticket'),p.get('source') or '')}：{display_field_name(p.get('field'))} {p.get('value')}" for p in model['defaults']]),
           ('每行货物来源',[f"{names[t['id']]} 第 {line['line']} 行：{'；'.join(line['sources'])}" for t in model['tickets'] for line in t['lines']]),
           ('材料处理',[f"{d['source']}：{d['disposition']}" for d in dispositions])]
    return ''.join(f'\n## {title}\n'+'\n'.join('- '+line for line in lines)+'\n' for title,lines in parts if lines)


def relation_notice_sources(documents,snapshots):
    """把已识别为通知的本批原文带进同一次关系请求，避免抽取遗漏说明。"""
    sources=[];seen=set()
    for snapshot in snapshots:
        identity=(snapshot.sha256,snapshot.material_id)
        notices=[d for d in documents if d.get('raw_sha256')==snapshot.sha256
            and d.get('material_id')==snapshot.material_id and document_has_role(d,'notice')]
        if not notices or identity in seen:continue
        seen.add(identity)
        content=compact_source_content('\n\n'.join(p.text for p in snapshot.content_view.parts if p.text is not None))
        if content:sources.append({'source':snapshot.source_name,'raw_sha256':snapshot.sha256,'material_id':snapshot.material_id,
            'document_ids':[d['id'] for d in notices],'content':content})
    return sources


class CustomsPackage:
    def __init__(self,descriptor): self.descriptor=descriptor
    def required_material_content(self,*,material_snapshots,state_bytes,workspace):
        state=prepare_state(None,workspace)
        return frozenset((s.material_id,s.source_name) for s,key,cached,alias,conflict in plans(material_snapshots,state) if not alias and not conflict and (cached is None or any(document_has_role(d,'notice') for d in cached['documents'])))
    def describe_failure(self,error):
        if isinstance(error,ExchangeFormatError) or '交换表格式不符' in str(error):
            return f'未生成，需处理输入：{error}。已保存版本保持不变。'
        return '未生成，需处理输入。已保存版本保持不变；请查看具体文件/字段问题。'

    def execute(self,context):
        started=time.monotonic()
        raw_state=None if hasattr(context.workspace,'state_current') else context.current_state
        state=copy.deepcopy(raw_state or empty_state())
        fingerprint=digest({'package':package_identity(),'inputs':sorted({(s.sha256,s.material_id,s.role) for s in context.material_snapshots}),
            'config':context.authorization.config_identity})
        artifacts=[]
        service=context.services.services.get('ai.text.generate')
        # P1 common mechanisms (route v1.1 §6.6/§6.9): every model call is timed and kept for
        # replay; one degradation controller counts review timeouts across the whole run.
        replay=ReplayLog(prompt_version=extraction_identity()[:16])
        inner_service=service
        if service is not None:service=RecordingAIService(service,replay)
        controller=DegradationController(review_wait_policy())
        extracted={}; next_cache=copy.deepcopy(state['recognition']); dispositions=[]; failures=[]
        planned=plans(context.material_snapshots,state)
        changed=[(i,s) for i,(s,key,cached,alias,conflict) in enumerate(planned) if cached is None and not alias and not conflict]
        concurrency=max(1,min(int(context.services.services.get('run.model_concurrency',1)),len(changed) or 1))
        metrics={'source_snapshots':len(planned),'new_source_recognitions':len(changed),
            'source_cache_hits':sum(cached is not None and not alias and not conflict for s,key,cached,alias,conflict in planned),
            'duplicates_skipped':sum(alias and not conflict for s,key,cached,alias,conflict in planned),
            'entry_conflicts':sum(conflict and not alias for s,key,cached,alias,conflict in planned),
            'effective_concurrency':concurrency,'logical_requests':0,'visual_service_calls':0,'visual_images':0,'structure_repairs':0,
            'relation_requests':0,'relation_cache_hits':0,'source_stages':[]}
        is_exchange=lambda s:s.media_type=='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' and has_exchange(s.snapshot_path)
        prepared={};answers=[]  # each model answer as returned, kept with this run's diagnostics for replay
        def recognize(index,snapshot):
            tick=time.monotonic();extractor=None
            try:
                if is_exchange(snapshot):
                    # Versioned scenario-4 exchange sheets are read without a model call.
                    payload=read_exchange(snapshot)
                    for doc in payload['documents']:doc['material_id']=snapshot.material_id
                    return index,payload,None,{'source':snapshot.source_name,'sha256':snapshot.sha256,
                        'elapsed_ms':round((time.monotonic()-tick)*1000),'exchange':payload['exchange_version'],'logical_requests':0}
                extractor=prepared.pop(index,None) or Extractor(snapshot,self.descriptor)
                # Grouped route: each file gets the same fast pass and hard-case review
                # as the joint route; cross-file relations follow in one request.
                single=JointRequest([extractor],self.descriptor,relations=False,controller=controller)
                try:
                    payload=single.extract(service)[0][snapshot.sha256]
                finally:
                    extractor.diagnostics.update({k:v for k,v in single.diagnostics.items() if k!='files'})
                    answers.extend({'source':snapshot.source_name,**a} for a in single.answers)
                if isinstance(payload,Exception):raise payload
                error=None
            except Exception as exc:
                if isinstance(exc,ExchangeFormatError) or 'cancel' in (type(exc).__name__+' '+str(exc)).lower(): raise
                payload=None;error=exc
            evidence={'source':snapshot.source_name,'sha256':snapshot.sha256,
                'elapsed_ms':round((time.monotonic()-tick)*1000),**(extractor.diagnostics if extractor is not None else {})}
            return index,payload,error,evidence
        extraction_started=time.monotonic()
        joint_relations=None;metrics['route']='grouped';early=[];recognized=None
        exchange_results=[recognize(i,s) for i,s in changed if is_exchange(s)]
        exchange_indexes={res[0] for res in exchange_results}
        read_documents=[d for _,payload,error,_ in exchange_results if error is None for d in payload['documents']]
        exchange_chars=len(serialize_documents_for_prompt(read_documents)) if read_documents else 0
        metrics['joint_exchange_characters']=exchange_chars
        model_files=[(i,s) for i,s in changed if not is_exchange(s)]
        tag_files={}
        if model_files and len(changed)==sum(not alias and not conflict for s,key,cached,alias,conflict in planned):
            # Route decision needs every file's compact content; cached facts force the grouped route.
            for i,s in model_files:
                try:prepared[i]=Extractor(s,self.descriptor)
                except Exception as exc:
                    if 'cancel' in (type(exc).__name__+' '+str(exc)).lower(): raise
                    early.append((i,None,exc,{'source':s.source_name,'sha256':s.sha256,'elapsed_ms':0}))
            # With exchange input, route on exactly the material text that would be sent.
            # Keep the pre-expansion policy for the route without exchange input.
            sent_size=sum(len(x.material.content) for x in prepared.values())+exchange_chars
            size=sent_size if read_documents else sum(getattr(x,'base_content_chars',len(x.material.content)) for x in prepared.values())
            images=sum(len(x.material.images) for x in prepared.values())
            metrics['joint_input_characters']=size
            metrics['joint_input_characters_sent']=sent_size
            limit=int(os.environ.get('LDOS_CUSTOMS_JOINT_INPUT_CHARS',JOINT_INPUT_CHARS))
            if prepared and size<=limit and images<=JOINT_MAX_IMAGES:
                metrics['route']='joint'
                joint=JointRequest([prepared[i] for i,s in model_files if i in prepared],self.descriptor,read_documents,controller=controller)
                tag_files={tag:ex.snapshot.source_name for tag,ex in joint.tags.items()}
                tick=time.monotonic()
                try:
                    payloads,joint_relations=joint.extract(service)
                    joint_error=None
                except Exception as exc:
                    if 'cancel' in (type(exc).__name__+' '+str(exc)).lower(): raise
                    payloads={};joint_error=exc
                    for x in prepared.values():
                        if x.book is not None:x.book.close()
                elapsed=round((time.monotonic()-tick)*1000);answers.extend(joint.answers)
                metrics['joint']={k:v for k,v in joint.diagnostics.items() if k!='source_stages'};metrics['joint']['elapsed_ms']=elapsed
                metrics['logical_requests']+=joint.diagnostics['logical_requests']
                metrics['structure_repairs']+=joint.diagnostics['structure_repairs']
                prepared.clear()
                if joint_error is None:
                    stages={x['sha256']:x for x in joint.diagnostics.get('source_stages',[])}
                    recognized=exchange_results+early
                    for i,s in model_files:
                        result=payloads.get(s.sha256)
                        if result is None:continue  # its Extractor failed before the request; already in early
                        error=result if isinstance(result,Exception) else None
                        recognized.append((i,None if error else result,error,{**stages.get(s.sha256,{'source':s.source_name}),'elapsed_ms':elapsed}))
                else:
                    # The whole joint request failed: fall back to the grouped route once.
                    tag_files={}
                    metrics['route']='grouped_after_joint_failure';metrics['joint_failure']=failure_diagnostic(joint_error)
                    joint_relations=None
            if recognized is None:
                changed=[(i,s) for i,s in changed if i not in {e[0] for e in early} and i not in exchange_indexes]
        elif recognized is None:
            changed=[(i,s) for i,s in changed if i not in exchange_indexes]
        if recognized is None and concurrency>1:
            with ThreadPoolExecutor(max_workers=concurrency,thread_name_prefix='customs-source') as pool:
                futures=[pool.submit(copy_context().run,recognize,i,s) for i,s in changed]
                recognized=[future.result() for future in futures]+exchange_results+early
        elif recognized is None: recognized=[recognize(i,s) for i,s in changed]+exchange_results+early
        metrics['extraction_elapsed_ms']=round((time.monotonic()-extraction_started)*1000)
        fresh={i:(payload,error) for i,payload,error,evidence in recognized}
        for i,payload,error,evidence in recognized:
            metrics['source_stages'].append(evidence)
            for key in ('logical_requests','visual_service_calls','visual_images','structure_repairs'): metrics[key]+=evidence.get(key,0)
        for index,(snapshot,key,cached,alias,conflict) in enumerate(planned):
            if conflict:
                dispositions.append({'source':snapshot.source_name,'sha256':snapshot.sha256,'disposition':'同一原件跨材料入口冲突，转换和识别前隔离'})
                if not alias: failures.append({'source':snapshot.source_name,'field':'材料入口','reason':'同一原始字节同时出现在多个入口，不能任取首个入口或重复计入货物','action':'将本原件只保留在已确认的一个材料入口；其他独立票继续'})
                continue
            if alias:
                dispositions.append({'source':snapshot.source_name,'sha256':snapshot.sha256,'disposition':'本批原始字节重复，转换和识别前排除'})
                continue
            try:
                if cached is not None: payload=copy.deepcopy(cached)
                else:
                    payload,error=fresh[index]
                    if error is not None: raise error
                # 别名改变不改变业务行ID；把人类定位中的旧文件名重绑当前原件名称。
                if cached is not None:
                    old_names={d['source'] for d in payload['documents']}
                    def rebind(x):
                        if isinstance(x,dict): return {k:rebind(v) for k,v in x.items()}
                        if isinstance(x,list): return [rebind(v) for v in x]
                        if isinstance(x,str):
                            for old in old_names:
                                if x==old: return snapshot.source_name
                                if x.startswith(old+' / '): return snapshot.source_name+x[len(old):]
                        return x
                    payload=rebind(payload)
                # Roles are semantic source facts, even in a user-selected entry.
                next_cache[key]={**copy.deepcopy(payload),'input_entry':snapshot.material_id}
                for doc in payload['documents']:
                    doc['material_id']=snapshot.material_id
                extracted[snapshot.sha256]=payload
                dispositions.append({'source':snapshot.source_name,'sha256':snapshot.sha256,'disposition':'已提交原件识别复用' if cached is not None else '新增/变化原件识别'})
            except Exception as exc:
                if 'cancel' in (type(exc).__name__+' '+str(exc)).lower(): raise
                diagnostic=failure_diagnostic(exc)
                failures.append({'source':snapshot.source_name,'field':'文件识别','reason':diagnostic['code']+' at '+diagnostic['path'],
                    'diagnostic':diagnostic,'action':'修正此文件或配置后重跑；此运行不登记为有效历史'})
        documents=[d for p in extracted.values() for d in p['documents']]
        extraction_issues=[i for p in extracted.values() for i in p.get('issues',[])]
        # Key goods values read only from an image cannot be read back: usable, but only as 待复核.
        extraction_issues.extend(unverifiable_key_notices(documents))
        goods=[r for d in documents if d['role'] in {'invoice','invoice_packing','packing','direct_supply'} for r in d['rows'] if r['kind']=='goods']
        if not goods: raise ValueError('无可识别货物。'+stable(failures))
        relation_key=relation_identity(context.material_snapshots)
        prior_relations=state.get('relation_cache',{}).get(relation_key)
        relation_started=time.monotonic()
        if joint_relations is not None:
            relations=joint_relations
        elif prior_relations is None:
            metrics['relation_requests']=1;metrics['logical_requests']+=1
            relation_request=RelationRequest(documents,self.descriptor,notice_sources=relation_notice_sources(documents,context.material_snapshots))
            try:
                with call_mode_context(controller.mode('relations')):
                    relations=relation_request.extract(service)
            except Exception as exc:
                if 'cancel' in (type(exc).__name__+' '+str(exc)).lower(): raise
                relations={'packing_links':[],'product_candidates':[],'document_links':[]}
                diagnostic=failure_diagnostic(exc)
                failures.append({'source':'来源关系','field':'跨文档关联','reason':'关系识别失败：'+diagnostic['code']+' at '+diagnostic['path']+'；仅保留可确定来源和可检查输出','diagnostic':diagnostic,'action':'重新处理关系；当前运行不登记为有效历史'})
            finally:
                metrics['relation_requests']=relation_request.diagnostics['logical_requests']
                metrics['logical_requests']+=metrics['relation_requests']-1
                metrics['relation_structure_repairs']=relation_request.diagnostics['structure_repairs']
                if relation_request.diagnostics.get('first_structure_failure'):
                    metrics['relation_first_structure_failure']=relation_request.diagnostics['first_structure_failure']
                if relation_request.diagnostics.get('remaining_review_diagnostics'):
                    metrics['relation_remaining_review_diagnostics']=relation_request.diagnostics['remaining_review_diagnostics']
                for name in ('fact_characters','request_characters'):
                    if name in relation_request.diagnostics:metrics['relation_'+name]=relation_request.diagnostics[name]
        else:
            relations=copy.deepcopy(prior_relations);metrics['relation_cache_hits']=1
        metrics['relation_elapsed_ms']=round((time.monotonic()-relation_started)*1000)
        run_date=context.services.services.get('run.document_date',dt.date.today())
        fingerprint=digest({'inputs':fingerprint,'document_date':run_date.isoformat()})
        executed_at=dt.datetime.now().astimezone().isoformat()
        model=build_model(documents,relations,run_date,execution_id=context.run_id,execution_time=executed_at)
        requirements=model['exchange_requirements'];rates={}
        if requirements:
            # The source cache contains facts, never a prior run's rate or decision.
            request=context.services.services.get('run.request-options')
            rates=request({'title':'本次报关汇率','help':'本次货物需要人民币转美元。请填写本次汇率；每次独立执行重新填写，不带入历史值。实际采用R－0.05。','options':requirements}) if callable(request) else {}
            if rates is None: raise RuntimeError('cancel: 本次汇率维护已取消')
            model=build_model(documents,relations,run_date,exchange_rates=rates,execution_id=context.run_id,execution_time=executed_at)
            fingerprint=digest({'source_fingerprint':fingerprint,'execution_id':context.run_id,'rates':rates})
        source_cells_changed,source_cells_metrics,source_cells_answers,source_cells_issues=complete_1039_source_rows(
            model,documents,context.material_snapshots,service,self.descriptor,controller)
        metrics['source_cells']=source_cells_metrics
        metrics['logical_requests']+=source_cells_metrics['logical_requests']
        answers.extend(source_cells_answers)
        extraction_issues.extend(source_cells_issues)
        if source_cells_changed:
            model=build_model(documents,relations,run_date,exchange_rates=rates,execution_id=context.run_id,execution_time=executed_at)
            for snapshot,key,cached,alias,conflict in planned:
                if not alias and not conflict and snapshot.sha256 in extracted:
                    next_cache[key]={**copy.deepcopy(extracted[snapshot.sha256]),'input_entry':snapshot.material_id}
        # Existing backup/replace/verify transaction archives the previous complete set.
        # The current batch has exactly one root mapping workbook, not every historical mapping.
        if state['artifacts']:
            state.setdefault('prior_versions',[]).append({'replaced_in_run':context.run_id,'results':state['results'],'artifacts':state['artifacts']})
        state['artifacts']=[];state['results']={}

        raw_relation_issues=relations.get('issues',[])
        relation_issues=source_issues(raw_relation_issues,'来源关系')
        policy_context=extraction_issues+relation_issues+model['issues']
        extraction_issues=buyer_address_policy(extraction_issues,documents,policy_context,relations=relations)
        relation_issues=buyer_address_policy(relation_issues,documents,policy_context,relations=relations)
        model['issues'].extend(relation_issues)
        model['issues'].extend(extraction_issues)
        model['issues'].sort(key=lambda i:not i.get('important',True))
        version=context.run_id.removeprefix('run-')[:12]
        new_artifacts=[]; good_tickets=[];reserved_names=set();output_started=time.monotonic()
        for ticket in model['tickets']:
            if ticket.get('unassigned'):
                ticket['output_file']=''
                failures.append({'source':ticket['id'],'field':'货物归属','reason':'报关抬头或适用范围未确定，受影响货物未生成四单；其他明确组继续',
                    'action':'在本次补充信息中明确报关抬头及适用货物范围后重新生成','important':True})
                continue
            folder='1039' if ticket.get('kind')=='1039' else '报关文件'
            name=output_filename(ticket);target=context.candidate_directory/folder/name
            suffix=2
            while target.as_posix().casefold() in reserved_names:
                target=context.candidate_directory/folder/(Path(name).stem+f' ({suffix})'+Path(name).suffix);suffix+=1
            reserved_names.add(target.as_posix().casefold())
            ticket['output_file']=target.relative_to(context.candidate_directory).as_posix()
            try:
                (write_1039 if ticket.get('kind')=='1039' else write_ticket)(ticket,target)
                new_artifacts.append(CandidateArtifact('customs_workbooks',target)); good_tickets.append(ticket)
            except Exception as exc:
                if 'cancel' in (type(exc).__name__+' '+str(exc)).lower(): raise
                if target.is_file(): target.unlink()
                ticket['output_file']=''
                failures.append({'source':ticket['id'],'field':'报关资料生成','reason':f'{type(exc).__name__}: {str(exc)[:300]}','action':'该组未形成完整输出，其余无关组继续；修正后重跑'})
        if not good_tickets: raise ValueError('所有报关组均未形成可用输出。'+stable(failures))
        failed_ids={t['id'] for t in model['tickets']}-{t['id'] for t in good_tickets}
        for ticket in model['tickets']:
            if ticket['id'] in failed_ids: ticket['status']='未生成，需处理输入'
        model['mapping']=[r for r in model['mapping'] if r['ticket'] not in failed_ids]
        guard_hits=[*metrics.get('joint',{}).get('guard_hits',[]),*(h for stage in metrics['source_stages'] for h in stage.get('guard_hits',[]))]
        field_states=build_field_states(documents,model,extraction_issues+relation_issues,guard_hits=guard_hits)
        # Keep the raw relation issues and reuse decision; correct only the user-facing report.
        unlocated_model_missing={id(issue) for raw,issue in zip(raw_relation_issues,relation_issues)
                                 if isinstance(raw,dict) and type(raw.get('relation_issue_index')) is int
                                 and raw.get('scope')=='batch' and raw.get('source')=='来源关系'
                                 and not raw.get('source_sha256') and issue['kind']=='missing'
                                 and issue['field'] in {'buyer_address',display_field_name('buyer_address')}}
        if unlocated_model_missing and not failed_ids:
            addresses=verified_written_buyer_address_locations(documents,good_tickets,field_states)
            if addresses:
                model['issues']=[{**issue,'kind':'info','notice_level':'explanation','important':False,
                                  'source':' → '.join(addresses),'reason':'本次买方地址已按原件取得并写入四单',
                                  'action':'无需补充'} if id(issue) in unlocated_model_missing else issue
                                 for issue in model['issues']]
        if not failed_ids:
            complete_exchange_scope=exchange_output_inventory_complete(documents,good_tickets)
            folded={id(issue):(optional_product_master_notice(raw,issue,documents,good_tickets)
                               or complete_batch_product_master_notice(raw,issue,documents,good_tickets)
                               or optional_sales_purchase_notice(raw,issue,documents,good_tickets)
                               or unscoped_exchange_model_explanation(raw,issue,complete_exchange_scope))
                    for raw,issue in zip(raw_relation_issues,relation_issues) if isinstance(raw,dict)}
            folded.update((id(issue),proven_invoice_factory_notice(issue,documents,relations,good_tickets))
                          for issue in extraction_issues)
            model['issues']=[folded.get(id(issue)) or issue for issue in model['issues']]
        mapping=context.candidate_directory/'出口公司对应表.xlsx'
        report=context.candidate_directory/'制作检查报告.xlsx'
        write_mapping(model,mapping); write_report(model,report,failures,documents=documents,tag_files=tag_files,relations=relations)
        new_artifacts += [CandidateArtifact('exporter_mapping',mapping),CandidateArtifact('check_report',report)]
        artifacts+=new_artifacts
        for artifact in new_artifacts:
            state['artifacts'].append({'filename':artifact.path.relative_to(context.candidate_directory).as_posix(),'sha256':sha(artifact.path),
                'size_bytes':artifact.path.stat().st_size,'deliverable_id':artifact.deliverable_id})
        facts_reusable=not failures and relations.get('recognition_reusable',True) and all(p.get('recognition_reusable',True) for p in extracted.values())
        # Source reuse and business conflicts have separate cache semantics.
        # Use the producer's typed conflict decision, never a field-name list.
        business_conflict=any(i.get('kind')=='conflict' for i in model['issues'])
        complete=facts_reusable and not business_conflict and not any(i.get('kind')!='info' and i.get('draft_policy',{}).get('rule')!='ordinary_buyer_address' for i in extraction_issues+relation_issues)
        # A partial 1039 crop may be inspected, but must not bypass classification on retry.
        complete=complete and not any(i['field']=='1039源行' for i in model['issues'])
        if facts_reusable:
            state['recognition']=next_cache
            state.setdefault('relation_cache',{})[relation_key]=relations
        if complete:
            state['results'][fingerprint]={'complete':True,'files':[a.path.relative_to(context.candidate_directory).as_posix().casefold() for a in new_artifacts],
                'source_run':context.run_id,'version':version}
        rendered=render_issues(model,failures,documents=documents,tag_files=tag_files,relations=relations)
        shown=[p for p in rendered if p['level']!='explanation']
        waiting=[p for p in shown if p['action']!='无需处理']
        summary=result_line(model,waiting)+'合同号请在保存后手填一次。'
        lines=[f"- {'重要' if p['level']=='important' else '一般'}｜{p['title']}：{p['message']}处理：{p['action']}" for p in shown]
        review_detail=(f"- 识别文件：{len(extracted)}\n- 未识别文件：{sum(f.get('field')=='文件识别' for f in failures)}\n- 未解决项：{len(waiting)}\n"
                       "\n## 需要复核的事项\n"+'\n'.join([f'- {summary}',*lines])+'\n')
        user_notices=build_notices(model,failures,summary,[s.source_name for s in context.material_snapshots],documents=documents,tag_files=tag_files,relations=relations)
        if complete:
            state['results'][fingerprint]['review_detail']=review_detail
            state['results'][fingerprint]['user_notices']=user_notices
        detail=(summary+'\n请先核对本次结果。保存后，在同一套单据的合同中填写一次合同号。\n确认保存后会一起保存本批文件。原来已保存的文件在开始处理前已备份。\n'
                +review_detail+process_record(model,rendered,dispositions))
        metrics['output_elapsed_ms']=round((time.monotonic()-output_started)*1000)
        metrics['execution_elapsed_ms']=round((time.monotonic()-started)*1000)
        metrics['timing']=replay.summary();metrics['degradation']=controller.to_dict()
        replay_log=merge_provider_attempts(replay.to_dict(),getattr(inner_service,'operational_snapshot',lambda:None)() if inner_service is not None and callable(getattr(inner_service,'operational_snapshot',None)) else None)
        return PackageExecutionResult(tuple(artifacts),None,summary,detail,{'model':json.loads(stable(model)),'failures':failures,'performance':metrics,'semantic_relations':relations,
            'source_dispositions':dispositions,'complete_result':complete,'fingerprint':fingerprint,'user_notices':user_notices,
            'model_answers':answers,'replay_log':replay_log,'field_states':field_states.to_dict(limit=600)})
