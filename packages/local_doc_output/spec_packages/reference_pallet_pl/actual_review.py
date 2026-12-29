"""Trial-local source topology and review dependency repair; no formal package mutation."""
from copy import deepcopy
from decimal import Decimal, InvalidOperation
import json,re
from local_doc_output.source_materials import workbook_cell_facts,validate_cell_coordinate
from .baseline import local_review, multi_pi, parallel_structuring, routing, source_consistency
from .baseline.semantic_data import identity

GROUP_FIELDS=('pallet_group_id','is_pallet_group_anchor','pallet_no','crate_pallets','pallet_size_cm','volume_basis','group_cbm','pallet_tare_weight','pallet_tare_included')
_BASE_PATHS=local_review._paths_for_problem
_BASE_REVIEW=local_review.review
_BASE_QUANTITY_EXPLANATIONS=source_consistency.normalize_split_quantity_explanations


def paths_for_problem(value,path):
    selected=_BASE_PATHS(value,path);source=None
    parts=path.strip('/').split('/')
    try:
        if len(parts)==3 and parts[:2]==['packing_list','source_summaries']:
            source=value['packing_list']['source_summaries'][int(parts[2])].get('source_name')
        elif len(parts)==4 and parts[:2]==['packing_list','lines'] and parts[3] in GROUP_FIELDS:
            source=local_review._owner(value['packing_list']['lines'][int(parts[2])])
    except (KeyError,ValueError,IndexError,TypeError):return selected
    if source:
        for i,row in enumerate(value.get('packing_list',{}).get('lines',[])):
            if local_review._owner(row)==source:
                selected.update(f'/packing_list/lines/{i}/{field}' for field in GROUP_FIELDS)
        selected.update(f'/packing_list/source_summaries/{i}' for i,s in enumerate(value.get('packing_list',{}).get('source_summaries',[])) if s.get('source_name')==source)
    return selected


def merged_spans(material):
    sheet=None;inside=False
    for line in material.content.splitlines():
        if line.startswith('WORKSHEET_NAME '):sheet=json.loads(line[len('WORKSHEET_NAME '):])
        elif line=='MERGED_RANGES_BEGIN':inside=True
        elif line=='MERGED_RANGES_END':inside=False
        elif inside and ':' in line:
            first,last=line.split(':',1)
            try:a,_=validate_cell_coordinate(first);b,_=validate_cell_coordinate(last)
            except ValueError:continue
            if a<b:yield sheet,first,a,b,line


def literal(fact):
    return json.loads(fact.value_text) if fact.value_type=='STRING' else fact.value_text


def physical_conflicts(value,materials):
    """Require both shared number and outer-size merges; only request review, never auto-group."""
    found=[]
    for material in materials:
        cells=workbook_cell_facts(material,allow_empty=True)
        candidates=[]
        for i,row in enumerate(value.get('packing_list',{}).get('lines',[])):
            ref=identity(row.get('source_pl_ref'))
            if ref and ref.source_name==material.source_name:candidates.append((i,row,ref))
        spans=list(merged_spans(material))
        for sheet,anchor,start,end,label in spans:
            fact=cells.get((sheet,anchor))
            if fact is None:continue
            raw=str(literal(fact)).strip()
            members=[(i,row,ref) for i,row,ref in candidates if ref.worksheet_name==sheet and start<=ref.physical_row<=end]
            if len(members)<2 or len({row.get('pallet_group_id') for _,row,_ in members})<2:continue
            if not all(str(row.get('pallet_no','')).strip()==raw for _,row,_ in members):continue
            size_labels=[]
            for other_sheet,other_anchor,a,b,other_label in spans:
                if other_sheet!=sheet or (a,b)!=(start,end) or other_anchor==anchor:continue
                f=cells.get((sheet,other_anchor))
                if f is None:continue
                try:dimensions=tuple(Decimal(x.strip()) for x in re.split(r'[*×xX]',str(literal(f))))
                except InvalidOperation:continue
                if len(dimensions)!=3:continue
                for _,row,_ in members:
                    size=row.get('pallet_size_cm')
                    try:given=tuple(Decimal(str(size[k])) for k in ('length','width','height')) if isinstance(size,dict) else tuple(Decimal(str(x)) for x in size) if size else ()
                    except (InvalidOperation,KeyError,TypeError):continue
                    if given==dimensions:size_labels.append(other_label);break
            if size_labels:found.append({'source':material.source_name,'sheet':sheet,'rows':[i for i,_,_ in members],'ranges':[label,*size_labels]})
    return found


def review(package,service,result,materials,shipping_source_name,deadline,**kwargs):
    if getattr(package,'_mode',None)!='actual':return _BASE_REVIEW(package,service,result,materials,shipping_source_name,deadline,**kwargs)
    value=local_review.normalize_references(package,result)
    conflicts=physical_conflicts(value,materials)
    # Equality is a review trigger, never proof of either role: supplier labels
    # can occupy the first column of a carton-only factory packing list.
    ambiguous={}
    for i,row in enumerate(value.get('packing_list',{}).get('lines',[])):
        factory=str(row.get('factory_code') or '').strip().casefold()
        pallet=str(row.get('pallet_no') or '').strip().casefold()
        if factory and factory==pallet:
            ambiguous.setdefault(local_review._owner(row),[]).append(i)
    for source,indices in ambiguous.items():
        value.setdefault('review_requests',[]).append({'source_name':source,
            'paths':[f'/packing_list/lines/{i}/{field}' for i in indices for field in ('pallet_no','crate_pallets')],
            'reason':'同一标签同时识别成工厂和托号，存在角色冲突。请结合原件表头、汇总区及对应明细独立确认：若是工厂标记，保留工厂身份，托号与托数只取原件明确证据；没有证据则留空，不能按一行一托、默认一托或工厂数推定。纸箱数量、重量、尺寸和按箱计算的材积保持各自依据。同步撤销任何暂按单托处理的说明，给出准确的原件位置及采用结论。'})
    sources={c['source'] for c in conflicts}
    volume_sources={local_review._owner(row) for row in value.get('packing_list',{}).get('lines',[])
                    if row.get('volume_basis')=='cartons' and row.get('pallet_size_cm') is not None and row.get('crate_pallets')}
    available={m.source_name for m in materials}-{shipping_source_name}
    sources.intersection_update(available);volume_sources.intersection_update(available)
    for source in sources|volume_sources:
        requested_fields=GROUP_FIELDS if source in sources else ('volume_basis',)
        fields=[f'/packing_list/lines/{i}/{field}' for i,row in enumerate(value.get('packing_list',{}).get('lines',[])) if local_review._owner(row)==source for field in requested_fields]
        topology=[c for c in conflicts if c['source']==source]
        reason=('请联动复核该来源的实际托组和材积依据，逐个确认允许字段；来源汇总口径与输出口径分别判断，不能只修汇总说明。'
                'PI/PO关系不能切断同一物理托。源合并范围是包装归属证据，按真实托组保留所有产品，托数/外廓/材积只计一次。'
                '实际包装数据有据即修订，无从确认的字段留空；不得改数量或货物净毛重，也不能按总材积倒推。'
                + (' 检出的共享托号和外廓合并范围：'+json.dumps(topology,ensure_ascii=False) if topology else ''))
        value.setdefault('review_requests',[]).append({'source_name':source,'paths':fields,'reason':reason})
    reviewed,events=_BASE_REVIEW(package,service,value,materials,shipping_source_name,deadline,**kwargs)
    unresolved=set()
    for conflict in physical_conflicts(reviewed,materials):unresolved.update(conflict['rows'])
    confirmed=getattr(package,'_review_confirmed_paths',set())
    for i,row in enumerate(reviewed.get('packing_list',{}).get('lines',[])):
        if local_review._owner(row) in sources|volume_sources and f'/packing_list/lines/{i}/volume_basis' not in confirmed:
            row['volume_basis']='unknown'
        if i in unresolved:
            for field in GROUP_FIELDS:row[field]=None
            row['volume_basis']='unknown'
            reviewed.setdefault('notices',[]).append({'source_name':local_review._owner(row),'paths':[f'/packing_list/lines/{i}/pallet_group_id',f'/packing_list/lines/{i}/volume_basis'],'status':'uncertain','level':'important','category':'packaging','reason':'原件共享托号与外廓的合并范围仍与识别托组冲突；相关托数和材积留空，货物明细保留。'})
    return reviewed,events


def normalize_quantity_explanations(raw,data):
    candidates=[]
    for notice in raw.get('notices',[]):
        if notice.get('status')=='difference' and notice.get('kind') in ('normalization','info'):
            candidates.append((notice,notice.get('kind'),notice.get('level')))
            notice.update(kind='info',level='explanation')
    _BASE_QUANTITY_EXPLANATIONS(raw,data)
    for notice,kind,level in candidates:
        if notice.get('status')=='info':
            notice.update(reason='箱单按托分行；已按对应 PI 明细汇总核对，数量一致。单托数量小于整项出货数量属于正常分托。',suggestion='按托查看包装，按产品汇总核对出货数量。',title='分托数量核对一致')
        else:
            notice.update(kind=kind,level=level)
    if raw.get('_incomplete_sources') or raw.get('_incomplete_pi_sources'):return
    invoice={r['line_id']:r for r in data['invoice']['lines']}
    raw_lines=raw.get('packing_list',{}).get('lines',[]);packing=data['packing_list']['lines']
    for notice in raw.get('notices',[]):
        if notice.get('status')!='difference' or notice.get('category')!='quantity':continue
        ids=set();valid=bool(notice.get('paths'))
        for path in notice.get('paths',[]):
            match=re.fullmatch(r'/packing_list/lines/(\d+)/(?:quantity|matched_invoice_line_id)',path)
            if not match or int(match[1])>=len(raw_lines):valid=False;break
            associated=raw_lines[int(match[1])].get('matched_invoice_line_id')
            if associated not in invoice:valid=False;break
            ids.add(associated)
        if not valid:continue
        details=[];locations=[]
        for associated in sorted(ids):
            linked=[r for r in packing if r.get('matched_invoice_line_id')==associated]
            before=local_review.number(invoice[associated].get('quantity'))
            values=[local_review.number(r.get('quantity')) for r in linked]
            if before is None or not values or None in values:valid=False;break
            sources={local_review._owner(r) for r in linked}
            if any(not r.get('matched_invoice_line_id') and local_review._owner(r) in sources for r in packing):valid=False;break
            after=sum(values)
            if before==after:continue
            details.append(f"{invoice[associated].get('item_no') or associated}：PI 数量 {before}，箱单明细合计 {after}，差额 {after-before}。")
            for row in [invoice[associated],*linked]:
                ref=identity(row.get('source_pl_ref') or row.get('source_ref'))
                if ref:
                    location={'source_name':ref.source_name,'worksheet_name':ref.worksheet_name,'physical_row':ref.physical_row,'relation':'detail'}
                    if location not in locations:locations.append(location)
        if valid and details:
            notice.update(reason=' '.join(details)+' Invoice 与 PL 分别按各自来源取值。',suggestion='请核对本批实际出货数量。',level='important',kind='difference',locations=locations,title='PI 与箱单数量差异')


def install():
    # The baseline modules live inside this installed trial package's unique namespace.
    local_review._paths_for_problem=paths_for_problem
    source_consistency.normalize_split_quantity_explanations=normalize_quantity_explanations
    for module in (local_review,multi_pi,parallel_structuring,routing):
        if getattr(module,'review',None) is _BASE_REVIEW:module.review=review
