"""报关字段状态与来源三态、证据合同的接入点（识别抽取路线 v1.1 P1 试点）。

把已绑定的报关事实投影到公共合同：
- 证据：Excel 为表＋格，PDF 为页＋区域，看图取得的值为图片页＋区域；
- 回读：报关绑定器已按原格或页文字回读核对（provenance=source），看图取得的值
  （visual_source）无法回读；
- 来源：原件资料为原件抽取，主档为主数据补充，申报行数量与金额为程序计算；
- 状态：按公共规则判定。无法回读的关键字段只能待复核，并给出提示（治理 v0.7 第 15 节）。

本模块只汇总与提示，不改任何取值或业务输出。
"""
from __future__ import annotations

import re

from local_doc_output.extraction.evidence import (Evidence, ExcelCellLocation, InputFormat, PageRegionLocation,
                                                  ReadbackResult, ReadbackStatus)
from local_doc_output.extraction.field_state import FieldState, FieldStateBook, FieldStatus, SourceKind, decide_status

KEY_FIELDS = frozenset({'quantity', 'amount', 'unit_price', 'net_weight', 'gross_weight', 'cartons', 'volume', 'pallets',
                        'model', 'customs_model', 'specification', 'description', 'product_name', 'hs_code', 'unit',
                        'factory', 'container'})
ENRICHED_ROLES = frozenset({'product_master', 'company_master'})
GOODS_ROLES = frozenset({'invoice', 'invoice_packing', 'packing', 'direct_supply'})
_CELL = re.compile(r'\$?[A-Z]{1,3}\$?[1-9][0-9]*')
FIELD_LABELS = {'quantity': '数量', 'amount': '金额', 'unit_price': '单价', 'net_weight': '净重', 'gross_weight': '毛重',
                'cartons': '箱数', 'volume': '体积', 'pallets': '托数', 'model': '型号', 'customs_model': '报关型号',
                'specification': '规格', 'description': '描述', 'product_name': '品名', 'hs_code': '商品编码',
                'unit': '单位', 'factory': '工厂', 'container': '柜号'}


def _evidence(item, source_name, default_sheet):
    """一条已绑定事实的证据（构造失败时只返回 None，不影响回读结论）。"""
    ref = item.get('ref') if isinstance(item, dict) else None
    if not isinstance(ref, dict):
        return None
    text = ('\n'.join(e['formula'] for e in item['formula_evidence'])
            if item.get('provenance')=='recalculated_formula' else str(item.get('value') or ''))
    try:
        if 'cell' in ref or 'cells' in ref:
            raw = ref.get('cells') if 'cells' in ref else [ref.get('cell')]
            cells = tuple(c.get('cell') if isinstance(c, dict) else c for c in raw if c)
            if not cells or not all(isinstance(c, str) and _CELL.fullmatch(c) for c in cells):
                return None
            return Evidence(source_name, InputFormat.EXCEL, ExcelCellLocation(str(ref.get('sheet', default_sheet)), cells),
                            text, item.get('raw_sha256'))
        if type(ref.get('page')) is int:
            visual = item.get('provenance') == 'visual_source'
            return Evidence(source_name, InputFormat.IMAGE if visual else InputFormat.PDF,
                            PageRegionLocation(ref['page'], str(ref.get('region') or '') or None), text, item.get('raw_sha256'))
    except (ValueError, TypeError):
        return None
    return None


def _readback(item):
    provenance = item.get('provenance')
    if provenance in {'source', 'confirmed_supplement'}:
        return ReadbackResult(ReadbackStatus.VERIFIED, 'bound_by_package_binder')
    if provenance == 'recalculated_formula':
        return ReadbackResult(ReadbackStatus.VERIFIED, 'isolated_formula_result_bound_to_original_formula')
    if provenance == 'model_interpretation':
        evidence = item.get('evidence') or []
        if evidence and all(e.get('provenance') in {'source','recalculated_formula'} for e in evidence if isinstance(e, dict)):
            return ReadbackResult(ReadbackStatus.VERIFIED, 'interpretation_evidence_bound')
        return ReadbackResult(ReadbackStatus.UNVERIFIABLE, 'interpretation_evidence_not_readable')
    if provenance == 'model_inference':
        return ReadbackResult(ReadbackStatus.UNVERIFIABLE, 'model_inference_no_readback')
    return ReadbackResult(ReadbackStatus.UNVERIFIABLE, 'visual_only' if provenance == 'visual_source' else 'no_readback')


def verified_written_buyer_address_locations(documents, tickets, state_book):
    '''Use only address facts consumed by every successfully written four-sheet ticket.'''
    verified={state.path for state in state_book.states if state.status is FieldStatus.PASSED
              and any(check.status is ReadbackStatus.VERIFIED for check in state.readback)}
    matches=[]
    for ticket in tickets:
        selected=ticket['fields'].get('buyer_address') or {}
        if (ticket['kind']!='four_sheets' or not selected.get('value') or not selected.get('location')
                or 'buyer_address' in ticket.get('conflicted_fields',[])):
            return []
        members=ticket.get('source_goods',[])
        doc_ids={did for row in members for did in row['source_document_ids']}
        row_ids={rid for row in members for rid in row['source_ids']}
        source_locations=[]
        for doc in documents:
            if doc['id'] not in doc_ids or doc['role'] not in {'invoice','invoice_packing'}:continue
            fields=[(f"{doc['id']}.fields",doc.get('fields',{}))]
            fields.extend((row['id'],row.get('fields',{})) for row in doc.get('rows',[]) if row['id'] in row_ids)
            for path,items in fields:
                if (f'{path}.buyer_address' in verified and items.get('buyer_address')==selected):
                    source_locations.append(selected['location'])
        if not source_locations:return []
        matches.extend(source_locations)
    return list(dict.fromkeys(matches))


PACKAGING_METRICS = ('cartons', 'pallets', 'net_weight', 'gross_weight', 'volume')
# Ticket-level notices name a packaging metric by key or label; packaging-scope notices name them all.
METRIC_LABELS = {'cartons': {'cartons', '箱数'}, 'pallets': {'pallets', '托数'}, 'net_weight': {'net_weight', '净重', '重量'},
                 'gross_weight': {'gross_weight', '毛重', '重量'}, 'volume': {'volume', '体积'}}
PACKAGING_SCOPE_LABELS = frozenset({'包装范围', '托数及包装范围', '托盘自重'})
# Business-layer row notices that name a row field by label (others name it by its key).
BUSINESS_FIELD_LABELS = {'数量': ('quantity',), '销售金额': ('amount',), '商品编码': ('hs_code',),
                         '申报品牌': ('brand', 'customs_brand', 'sub_logo'), '法定单位': ('legal_unit',), '原产国': ('origin',)}


def _open_findings(issues, locations=None, field_findings=None):
    """行 ID → 重要或需用户核对的问题码。

    来源两种：带 source_review_scope 的已定位复核提示；业务层按行位置给出的提示
    （source 为该行定位，如“申报品牌”“卸货港”）。只说明、不影响结果的 explanation 级提示不算。
    传入 field_findings 时（业务层提示），只按字段落：提示的字段名是字段键（如 volume、material）
    或 ``BUSINESS_FIELD_LABELS`` 里的标签时落到该行这些字段；其余业务层提示（报关抬头、出货日期等
    表头事项，定位到来源行只因表头取自该行）不落到行字段。"""
    rows, documents = {}, {}
    by_location = {}
    for rid, location in (locations or {}).items():
        by_location.setdefault(location, []).append(rid)
    for issue in issues:
        if not isinstance(issue, dict):
            continue
        source = str(issue.get('source') or '')
        if (not issue.get('source_review_scope') and issue.get('notice_level') != 'explanation'
                and (issue.get('important', True) or issue.get('notice_level') == 'important')):
            field = str(issue.get('field') or 'review')
            for location, ids in by_location.items():
                if location and (source == location or source.startswith(location + ' ') or (' → ' in source and location in source.split(' → '))):
                    for rid in ids:
                        if field_findings is None:
                            rows.setdefault(rid, set()).add('issue:' + field)
                            continue
                        for key in BUSINESS_FIELD_LABELS.get(field, (field,)):
                            field_findings.setdefault((rid, key), set()).add('issue:' + field)
        scope = issue.get('source_review_scope') if isinstance(issue, dict) else None
        if not scope or not issue.get('important', True):
            continue
        code = issue.get('source_review_code') or (issue.get('diagnostic') or {}).get('code') or 'review'
        for rid in scope.get('rows', []):
            rows.setdefault(rid, set()).add(code)
        for did in scope.get('documents', []):
            documents.setdefault(did, set()).add(code)
    return rows, documents


def unverifiable_key_notices(documents):
    """看图取得、无法回读的关键货物字段：每份资料每个字段一条待复核提示。"""
    grouped = {}
    for doc in documents:
        if doc.get('role') not in GOODS_ROLES:
            continue
        for row in doc.get('rows', []):
            if row.get('kind') != 'goods':
                continue
            for key, item in row.get('fields', {}).items():
                if key in KEY_FIELDS and isinstance(item, dict) and item.get('provenance') == 'visual_source':
                    grouped.setdefault((doc.get('source'), key), []).append(item.get('location') or row.get('location'))
    return [{'source': ' → '.join(dict.fromkeys(x for x in locations if x))[:300] or source,
             'field': FIELD_LABELS.get(key, key),
             'reason': f'{len(locations)}处{FIELD_LABELS.get(key, key)}取自原件图像，请对照原件复核',
             'action': '核对原件该处内容', 'kind': 'uncertain', 'important': True, 'notice_level': 'important'}
            for (source, key), locations in sorted(grouped.items(), key=lambda item: (str(item[0][0]), item[0][1]))]


def _guard_notes(guard_hits):
    """行 ID / 资料 ID → 守卫与校验命中的过程记录（guard:<码>:resolved|open）。"""
    rows, documents = {}, {}
    for hit in guard_hits or ():
        if not isinstance(hit, dict):
            continue
        note = f"guard:{hit.get('code')}:{'resolved' if hit.get('resolved') else 'open'}"
        for rid in hit.get('rows') or ():
            rows.setdefault(rid, set()).add(note)
        for did in hit.get('documents') or ():
            documents.setdefault(did, set()).add(note)
    return rows, documents


def _requires_metric(row, metric):
    """该来源行原件有这一计量（或托组给了托数），申报行就应得出它。"""
    if row is None:
        return False
    if isinstance(row.get('fields', {}).get(metric), dict):
        return True
    return metric == 'pallets' and bool((row.get('package_group') or {}).get('pallet_count'))


def _positive(value):
    try:
        return value is not None and float(str(value)) > 0
    except ValueError:
        return False


def build_field_states(documents, model, issues, *, guard_hits=()):
    book = FieldStateBook()
    model = model or {}
    locations = {row['id']: row.get('location') for doc in documents for row in doc.get('rows', []) if row.get('id')}
    rows_by_id = {row['id']: row for doc in documents for row in doc.get('rows', []) if row.get('id')}
    row_findings, doc_findings = _open_findings(issues, locations)
    # Business-layer notices (model issues) located on a source row: per field where they name one.
    field_findings = {}
    _open_findings(model.get('issues', []), locations, field_findings)
    row_notes, doc_notes = _guard_notes(guard_hits)
    row_status = {}
    for doc in documents:
        source = SourceKind.ENRICHED if doc.get('role') in ENRICHED_ROLES else SourceKind.EXTRACTED
        targets = [(f"{doc['id']}.fields", doc.get('fields', {}), doc_findings.get(doc['id'], set()), None, None,
                    doc_notes.get(doc['id'], set()))]
        targets += [(row['id'], row.get('fields', {}), row_findings.get(row['id'], set()), row, row.get('anchor', {}).get('sheet'),
                     row_notes.get(row['id'], set()))
                    for row in doc.get('rows', []) if row.get('kind') == 'goods' and row.get('id')]
        for base, fields, findings, row, sheet, notes in targets:
            for key, item in sorted(fields.items()):
                if not isinstance(item, dict):
                    continue
                readback = _readback(item)
                evidence = _evidence(item, doc.get('source') or '', sheet)
                inferred = item.get('provenance') == 'model_inference'
                key_field = (key in KEY_FIELDS and row is not None) or inferred
                own = findings | (field_findings.get((row['id'], key), set()) if row is not None else set())
                if inferred:
                    own = own | {'model_inference'}
                field_source=SourceKind.CALCULATED if item.get('provenance')=='recalculated_formula' else source
                status, reasons = decide_status(source=field_source, value_present=item.get('value') not in (None, ''),
                                                key=key_field, readback=(readback,), open_findings=sorted(own))
                state = book.add(FieldState(f'{base}.{key}', status, field_source, key_field, str(item.get('value')),
                                            (evidence,) if evidence else (), (readback,), reasons, tuple(sorted(notes))))
                if row is not None:
                    row_status[(row['id'], key)] = state.status
    ticket_issues = {}
    for issue in model.get('issues', []):
        if isinstance(issue, dict) and issue.get('important', True) and issue.get('notice_level') != 'explanation':
            ticket_issues.setdefault(str(issue.get('source')), []).append(str(issue.get('field') or ''))
    for ticket in model.get('tickets', []):
        named = ticket_issues.get(str(ticket['id']), [])
        tf = ticket.get('fields') or {}
        for tkey in ('destination_country', 'final_country', 'final_destination_country', 'loading_port_display'):
            titem = tf.get(tkey)
            if isinstance(titem, dict) and titem.get('provenance') == 'model_inference' and titem.get('value') not in (None, ''):
                trb = _readback(titem)
                tstatus, treasons = decide_status(source=SourceKind.EXTRACTED, value_present=True, key=True,
                                                  readback=(trb,), open_findings=('model_inference',))
                book.add(FieldState(f"{ticket['id']}.{tkey}", tstatus, SourceKind.EXTRACTED, True,
                                    str(titem.get('value')), (), (trb,), treasons))
        def metric_findings(metric):
            return sorted({f'issue:{f}' for f in named if f in METRIC_LABELS[metric] or f in PACKAGING_SCOPE_LABELS})
        ticket_rows = set()
        for line in ticket.get('lines', []):
            sources = line.get('source_ids', [])
            ticket_rows.update(sources)
            notes = tuple(sorted({n for rid in sources for n in row_notes.get(rid, ())}))
            for key in ('quantity', 'amount'):
                value = line.get(key)
                inputs = [row_status[(rid, key)] for rid in sources if (rid, key) in row_status]
                label = f"第{line.get('line')}行"
                findings = [f for f in named if f.startswith(label)]
                status, reasons = decide_status(source=SourceKind.CALCULATED, value_present=value is not None, required=True,
                                                input_statuses=inputs or [FieldStatus.REVIEW], open_findings=findings)
                book.add(FieldState(f"{ticket['id']}.line{line.get('line')}.{key}", status, SourceKind.CALCULATED, True,
                                    None if value is None else str(value), (), (), reasons, notes))
            # Packaging measurements of the line (P1 leftovers): a ticket-level conflict or a
            # line-level finding makes them待复核; a value withheld because of one is not 缺失.
            packaging = line.get('packaging') or {}
            line_review = set(line.get('packaging_review') or ())
            for metric in PACKAGING_METRICS:
                value = packaging.get(metric)
                # A line owes its share of a measurement its sources state, or that the ticket
                # totals (108: ticket volume 0.92, a line left empty); pallets only for its pallet cartons.
                required = (any(_requires_metric(rows_by_id.get(rid), metric) for rid in sources)
                            or (metric != 'pallets' and (ticket.get('packaging') or {}).get(metric) is not None)
                            or (metric == 'pallets' and _positive(packaging.get('pallet_cartons'))))
                if value is None and not required:
                    continue
                findings = metric_findings(metric) + sorted(f'line:{f}' for f in line_review
                                                            if f in METRIC_LABELS[metric] or f in PACKAGING_SCOPE_LABELS)
                findings += sorted({c for rid in sources for c in field_findings.get((rid, metric), ())})
                inputs = [row_status[(rid, metric)] for rid in sources if (rid, metric) in row_status]
                status, reasons = decide_status(source=SourceKind.CALCULATED, value_present=value is not None, required=True,
                                                input_statuses=inputs, open_findings=findings, withheld=True)
                book.add(FieldState(f"{ticket['id']}.line{line.get('line')}.{metric}", status, SourceKind.CALCULATED,
                                    metric in KEY_FIELDS, None if value is None else str(value), (), (), reasons, notes))
        physical = ticket.get('packaging') or {}
        for metric in PACKAGING_METRICS:
            value = physical.get(metric)
            required = any(_requires_metric(rows_by_id.get(rid), metric) for rid in ticket_rows)
            if value is None and not required:
                continue
            inputs = [row_status[(rid, metric)] for rid in ticket_rows if (rid, metric) in row_status]
            status, reasons = decide_status(source=SourceKind.CALCULATED, value_present=value is not None, required=True,
                                            input_statuses=inputs, open_findings=metric_findings(metric), withheld=True)
            book.add(FieldState(f"{ticket['id']}.total.{metric}", status, SourceKind.CALCULATED, metric in KEY_FIELDS,
                                None if value is None else str(value), (), (), reasons))
    book.states.sort(key=lambda s: s.status is FieldStatus.PASSED)
    return book
