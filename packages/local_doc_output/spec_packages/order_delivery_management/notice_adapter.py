"""Presentation-only notices; business facts and acceptance remain unchanged."""
import json
from copy import deepcopy
import re
from local_doc_output.phase_b.user_notices import notice, report, source_location, LEVELS, CATEGORIES
from local_doc_output.source_materials import (parse_canonical_source_row_token, validate_cell_coordinate,
                                             workbook_cell_facts, workbook_worksheet_names, workbook_declared_extent)
from .business import FIELDS, HEADERS, row_key

_ADDRESS = re.compile(r"[A-Z]{1,3}[1-9][0-9]*(?::[A-Z]{1,3}[1-9][0-9]*)?")

def locations(source_name, refs):
    """Only carry explicit source references; absent coordinates stay unknown."""
    result=[]
    if not isinstance(refs, (list, tuple)):
        refs=[]
    for ref in refs:
        if isinstance(ref,str):
            try:
                bound=parse_canonical_source_row_token(ref)
            except (ValueError,TypeError):
                # Retain old unstructured evidence in the full report, without guessing coordinates.
                continue
            if bound.source_name==source_name:
                item=source_location(source_name,sheet=bound.worksheet_name,row=bound.physical_row)
                if item not in result: result.append(item)
            continue
        if not isinstance(ref,dict): continue
        bound_source=ref.get('source_name',ref.get('file'))
        if bound_source is not None and bound_source!=source_name: continue
        sheet=ref.get('worksheet_name',ref.get('sheet'))
        sheet=sheet if isinstance(sheet,str) and sheet else None
        addresses=ref.get('cells') or [ref.get('cell_range',ref.get('cell'))]
        addresses=[a for a in addresses if isinstance(a,str) and _ADDRESS.fullmatch(a)] if isinstance(addresses,list) else []
        row=ref.get('physical_row',ref.get('row'))
        row=row if type(row) is int and row>0 else None
        page=ref.get('page_number',ref.get('page'))
        page=page if type(page) is int and page>0 else None
        region=ref.get('region')
        region=region if isinstance(region,str) and region else None
        for address in addresses or [None]:
            item=source_location(source_name,sheet=sheet,cell_range=address,row=row,page=page,region=region,
                                 relation=ref.get('relation','evidence'))
            if item not in result: result.append(item)
    return result or [source_location(source_name)]


def bind_source_locations(payload, material):
    """Verify only coordinates against neutral material; do not change business facts.

    Only these checked references are retained for same-content cache reuse.
    Missing or malformed evidence downgrades location, never rejects the PO.
    """
    value=deepcopy(payload)
    grids={}; extents={}; pages={(image.worksheet_name,image.page_number) for image in material.images}
    try:
        facts=workbook_cell_facts(material,allow_empty=True)
        names=workbook_worksheet_names(material)
        for sheet in names:
            grids[sheet]=[validate_cell_coordinate(cell) for sh,cell in facts if sh==sheet]
            extents[sheet]=workbook_declared_extent(material,sheet,facts)
    except (ValueError,TypeError,KeyError,AttributeError):
        pass
    def checked(refs):
        output=[]
        for loc in locations(material.source_name,refs):
            sheet=loc.get('sheet'); cells=grids.get(sheet,[])
            address=loc.get('cell_range'); row=loc.get('row'); page=loc.get('page')
            valid=False
            if address and cells:
                try:
                    parts=address.split(':'); start=validate_cell_coordinate(parts[0]); end=validate_cell_coordinate(parts[-1])
                    valid=(start[0]<=end[0] and start[1]<=end[1]
                           and end[0]<=extents[sheet][0] and end[1]<=extents[sheet][1]
                           and (loc.get('relation')=='context' or
                                any(start[0]<=r<=end[0] and start[1]<=c<=end[1] for r,c in cells)))
                except (ValueError,TypeError): pass
            elif row and cells:
                valid=any(r==row for r,c in cells)
            elif page:
                valid=(sheet,page) in pages
            if valid:
                # Keep only the coordinate form verified above; ignore any contradictory alternates.
                verified={'relation':loc.get('relation','evidence')}
                if sheet: verified['sheet']=sheet
                if address: verified['cell_range']=address
                elif row: verified['row']=row
                else:
                    verified['page']=page
                    if loc.get('region'): verified['region']=loc['region']
                output.append(verified)
        return output
    for order in value.get('orders',[]):
        order['source_refs']=checked(order.get('source_refs',[]))
        field_refs=order.get('field_source_refs',{})
        order['field_source_refs']={name:checked(refs) for name,refs in field_refs.items()} if isinstance(field_refs,dict) else {}
    for entry in value.get('issues',[]):
        if isinstance(entry,dict):
            entry['locations']=checked(entry.get('locations',entry.get('source_refs',[])))
    # The normalizer never copies this flag from model JSON; this adapter alone adds it.
    value['_notice_locations_verified']=True
    return value


IMPORTANT_WARNING_FIELDS = frozenset({
    'supplier_name',            # OD-5a: 供应商名称缺失或未知
    'quantity',                 # OD-5a: 采购数量缺失、冲突或未知
    'amount',                   # OD-5a: 采购金额缺失、冲突或未知
    'tax_included',             # OD-5a: 含税/是否缺失或未知
    'requested_delivery_date',  # OD-6:  客户要求交期多值、相对条款、冲突或缺失
})


def build_notices(warnings, source_issues, active_payloads, records, overview, *, extra_notices=()):
    by_key={}
    for key,payload in active_payloads.items():
        name=records[key]['source_name']
        for order in payload.get('orders',[]):
            by_key.setdefault(row_key(order),[]).append((name,order,payload.get('_notice_locations_verified') is True))
    def issue_refs(name, raw):
        # Reuse checked field evidence when an issue omitted its own location.
        # Explicit schema identifiers in model metadata are references, not a
        # reason to infer business meaning from Chinese prose or cell contents.
        refs=raw.get('locations',raw.get('source_refs',[]))
        if refs:
            return refs
        field=raw.get('field')
        fields=[field] if isinstance(field,str) and field in FIELDS else []
        if not fields:
            effect=raw.get('effect','')
            if isinstance(effect,str):
                fields=[key for key in FIELDS if re.search(r'(?<![A-Za-z0-9_])'+re.escape(key)+r'(?![A-Za-z0-9_])',effect)]
        resolved=[]
        for key,payload in active_payloads.items():
            if records[key]['source_name']!=name or payload.get('_notice_locations_verified') is not True:
                continue
            for order in payload.get('orders',[]):
                if any(raw.get(identity) and raw[identity]!=order.get(identity)
                       for identity in ('sales_order_no','purchase_order_no')):
                    continue
                for field in fields:
                    for ref in order.get('field_source_refs',{}).get(field,[]):
                        loc={**ref,'relation':'context'}
                        if loc not in resolved:
                            resolved.append(loc)
        return resolved
    items=[deepcopy(item) for item in extra_notices if item.get('level')=='important']
    for warning in warnings:
        field=warning['field']; label=HEADERS[FIELDS.index(field)]
        category={'quantity':'quantity','amount':'amount'}.get(field,'supplement')
        level='important' if field in IMPORTANT_WARNING_FIELDS else 'general'
        sources=[]
        for name,order,verified in by_key.get(warning['key'],[]):
            refs=(order.get('field_source_refs',{}).get(field) or order.get('source_refs',[])) if verified else []
            for loc in locations(name,refs):
                if loc not in sources: sources.append(loc)
        if not sources:
            sources=[source_location(name) for name in warning.get('sources',[])]
        sales,purchase=json.loads(warning['key'])
        items.append(notice(level=level,category=category,kind='uncertain',field=field,
            title=label+'需要核对',message=f'销售订单 {sales}；采购订单 {purchase}。'+warning['reason'],
            effect=warning['action'],sources=sources,group_key=warning.get('group_key')))
    items.extend(deepcopy(item) for item in extra_notices if item.get('level')!='important')
    for entry in source_issues:
        raw=entry['issue']; name=entry['source_name']
        if isinstance(raw,dict):
            level=raw.get('level','explanation'); level=level if isinstance(level,str) and level in LEVELS else 'explanation'
            category=raw.get('category','recognition'); category=category if isinstance(category,str) and category in CATEGORIES else 'recognition'
            kind=str(raw.get('kind') or 'info')
            # The model's explicit explanatory kind is distinct from a missing
            # value or unresolved conflict. Keep any important escalation.
            explicit_kind=raw.get('kind')
            no_action=(raw.get('action_required') is False or
                       raw.get('action_required') is not True
                       and str(raw.get('action') or '').strip() in {'','无需操作','无需处理'})
            explanatory=(isinstance(explicit_kind,str)
                         and explicit_kind in {'normalization','location','info'} and no_action)
            identity_review=(raw.get('field') in {'sales_order_no','purchase_order_no'}
                             and kind in {'normalization','uncertain','conflict','difference'})
            if identity_review:
                # Identity changes affect the cumulative row key. A model's
                # no-action flag cannot hide an unresolved identity alteration.
                level='important'; category='identity'
            elif level!='important' and explanatory:
                level='explanation'
            message=str(raw.get('reason') or raw.get('message') or '')
            items.append(notice(level=level,category=category,kind=kind,
                field=str(raw.get('field') or ''),title=str(raw.get('title') or '来源识别说明'),message=message,
                effect=str(raw.get('effect') or ''),action=str(raw.get('action') or ''),
                sources=locations(name,issue_refs(name,raw) if entry.get('locations_verified') is True else [])))
        else:
            items.append(notice(level='explanation',category='recognition',kind='info',
                title='来源识别说明',message=str(raw),sources=[source_location(name)]))
    return report(items,overview=overview)
