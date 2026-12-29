"""Source-prioritized audits; uncertain aggregates never authorize a patch.

The model owns roles, cargo meaning, units and relationships. This module only
resolves its source references, preserves priority and performs Decimal maths.
"""
from collections import Counter, defaultdict
from itertools import combinations
import re

from .evidence import comparable, json_text, text, unit_factor
from .findings import _freight
from .business import (
    AUDITED_FIELDS, DESTINATION_KEYS, FIELD_LABELS, UNDECIDED, _select_measurement, _sum_values,
    _display_measurement_unit, _quantity_display, _quantity_original, compare_numbers, one_set,
)

METRICS = {'gross_weight': '毛重', 'volume': '体积', 'quantity': '数量'}
UNCERTAIN_SCOPE = (
    '仅按本次输入的可读数值汇总比较，未证实逐票对应、完整覆盖或互不重叠；'
    '即使合计相同也不能证明逐票关系。差异可能与拼货、多抬头、范围不同或重复有关，'
    '这些只是可能性，不认定实际原因；不比例摊分，不据此补写不明确单票。'
)


def _documents(review, ids, roles=None):
    return [review.documents[i] for i in dict.fromkeys(i for i in ids if isinstance(i, str))
            if i in review.documents and (roles is None or review.documents[i].get('role') in roles)]


def _context_docs(review, group):
    primary = _documents(review, group.get('invoice_ids', []) + group.get('pl_ids', []), {'invoice', 'pl'})
    notices = _documents(review, group.get('shipping_notice_ids', []), {'shipping_notice'})
    return primary, notices


def attach_notices(review, group):
    """Use model-declared correspondence, never customer-code table matches."""
    candidates = list(group.get('shipping_notice_ids') or [])
    ids = set(group.get('invoice_ids', []) + group.get('pl_ids', []) + group.get('bl_ids', []))
    for match in review.relations.get('notice_matches', []) or []:
        if (isinstance(match, dict)
                and ids.intersection(match.get('document_ids') or [])):
            candidates.extend(match.get('shipping_notice_ids') or [])
    group['shipping_notice_ids'] = [d['id'] for d in _documents(review, candidates, {'shipping_notice'})]
    if candidates and not group['shipping_notice_ids']:
        review.detail('出货通知对应', '无法核对', '声明的出货通知来源不存在或角色不同。', group=group)


def _declared_field(doc, key):
    item = doc.get('fields', {}).get(key)
    return (isinstance(item, dict) and item.get('confirmed') is not False and bool(text(item.get('value')).strip())
            and (key != 'notify_name' or item.get('same_as') != 'consignee'))


def _notify_relation_bound(review, doc):
    return (_declared_field(doc, 'notify_relation')
            and doc['fields']['notify_relation'].get('same_as') == 'consignee'
            and bool(review.safe_field(doc, 'notify_relation')[0]))


def _field_candidates(review, docs, key):
    # Explicitly identifying a relationship is distinct from supplying a
    # comparison value. A missing value is not an unreadable declaration.
    candidates = []
    for doc in docs:
        explicit = _declared_field(doc, key)
        if key in {'notify_name', 'notify_address', 'notify_contact'} and _notify_relation_bound(review, doc):
            fields = doc['fields']
            relation = fields['notify_relation']
            item = fields.get(key)
            if explicit and item.get('ref') == relation.get('ref') and comparable(item['value']) == comparable(relation['value']):
                explicit = False
            explicit = explicit or _declared_field(doc, key.replace('notify_', 'consignee_', 1))
        if explicit:
            candidates.append((doc, review.safe_field(doc, key)))
    return candidates


def _header_comparable(value):
    # Audit presentation only: never relax document pairing or write authority.
    return re.sub(r'\s*([,.;:])\s*', r'\1', comparable(value))


def _semantic_header_check(review, bl_doc, key, valid, *, same_source_views=False):
    evidence = defaultdict(set)
    for doc, value, location in valid:
        evidence[doc['id']].add((doc['source_id'], value, location) if same_source_views else doc['id'])
    expected = set().union(*evidence.values())
    matches = []
    for check in review.relations.get('header_checks', []) or []:
        if not isinstance(check, dict):
            continue
        refs = check.get('reference_ids')
        if (check.get('bl_id') == bl_doc['id'] and check.get('field') == key
                and isinstance(refs, list) and all(isinstance(i, str) for i in refs)
                and all(ident in evidence for ident in refs)
                and set().union(*(evidence[ident] for ident in refs)) == expected and expected
                and check.get('status') in {'一致', '差异', '提示', '无法核对'}):
            matches.append(check)
    if len(matches) == 1:
        return matches[0]['status'], text(matches[0].get('reason'))
    return None


_HEADER_ALIASES = {
    'shipping_marks': ('marks', 'marks_and_numbers', 'shipping_mark'),
    'marks': ('shipping_marks', 'marks_and_numbers', 'shipping_mark'),
    'marks_and_numbers': ('shipping_marks', 'marks', 'shipping_mark'),
    'shipping_mark': ('shipping_marks', 'marks', 'marks_and_numbers'),
    'forwarding_agent': ('forwarding_agent_name', 'forwarder_name'),
    'forwarding_agent_name': ('forwarding_agent', 'forwarder_name'),
    'forwarder_name': ('forwarding_agent', 'forwarding_agent_name'),
    'shipper_name': ('seller_name',),  # Invoice、箱单没有单独的发货人栏时，抬头公司就是发货人
}


_MARKS = frozenset({'shipping_marks', 'marks', 'marks_and_numbers', 'shipping_mark'})


# 唛头里写的是客户 PO 号。Invoice、箱单没有单独的唛头时，拿它们写的客户 PO 号对照。
_CUSTOMER_PO = ('customer_po_no',)


def _numbers(value):
    return {n for n in re.findall(r'[A-Z0-9][A-Z0-9-]*', comparable(value).upper()) if any(c.isdigit() for c in n)}


def _same_numbers(left, right):
    """“712301,2302”里的 2302 是 712302 的简写；一个对一个全部对上才算相同。"""
    left, right = _numbers(left), _numbers(right)
    if not left or len(left) != len(right):
        return False
    short = {n: [full for full in left if full == n or len(n) >= 4 and full.endswith(n)] for n in right}
    return all(len(found) == 1 for found in short.values()) and len({found[0] for found in short.values()}) == len(left)


def _marks_candidates(review, docs, keys, *, blank_form=False):
    """blank_form：提单唛头写了 PO 号时，只印了“PO No:”、没有填号的空唛头栏不算对照。"""
    candidates = []
    for doc in docs:
        values = [review.safe_field(doc, key) for key in keys if _declared_field(doc, key)]
        item = doc.get('c1_header', {}).get('bottom_marks') if doc.get('role') in {'invoice', 'pl'} else None
        if isinstance(item, dict) and item.get('confirmed') is not False and text(item.get('value')).strip():
            try:
                values.append(review.sources[doc['source_id']].field_value(item, sheet=doc.get('sheet'), label='唛头'))
            except (ValueError, KeyError, TypeError):
                if _numbers(item.get('value')):
                    values.append(('', ''))  # 有号码却不能回查，不允许换用客户 PO 号覆盖。
        candidates.extend((doc, fact) for fact in dict.fromkeys(values) if not fact[0] or _numbers(fact[0]) or not blank_form)
    return candidates


def _norm_container(value):
    kind = re.sub(r"[\s'\"’′]+", '', comparable(value))
    # 通知是打勾的表：“(✅)*40HQ”“(1)*40HQ”“*40HQ”。空括号是没选，照原样留着。
    return re.sub(r'^\((?:(\d+)|[^()0-9a-z]+)\)', r'\1', kind).lstrip('*')


def _same_container_type(left, right):
    """“40HQ”和“1*40'HQ”是同一柜型；只有一边写了柜数的不算不同。"""
    parsed = [re.fullmatch(r'(?:(\d+)[*x×])?(\d{2}[a-z]{2,3})(?:[*x×](\d+))?', _norm_container(v)) for v in (left, right)]
    if not all(parsed) or parsed[0][2] != parsed[1][2]:
        return False
    counts = {m[1] or m[3] for m in parsed} - {None}
    return len(counts) <= 1


def _audit_notice_conflicts(review, group, primary, notices, bls):
    if not notices:
        return
    def facts(documents):
        result = []
        for doc in documents:
            if _declared_field(doc, 'container_type'):
                value, location = review.safe_field(doc, 'container_type')
                if value:
                    result.append((doc, value, location or doc['source_name']))
        return result

    notice_vals, primary_vals, bl_vals = facts(notices), facts(primary), facts(bls)
    ref_vals = bl_vals + primary_vals
    if not notice_vals or not ref_vals:
        return
    if {_norm_container(v) for _, v, _ in notice_vals} == {_norm_container(v) for _, v, _ in ref_vals} or all(
            _same_container_type(a, b) for _, a, _ in notice_vals for _, b, _ in ref_vals):
        return
    # A comparison covering every independent original can distinguish literal
    # marks beside a type from the type itself. Same physical views are aliases.
    checks = [_semantic_header_check(review, doc, 'container_type', primary_vals + notice_vals,
                                     same_source_views=True) for doc, _, _ in bl_vals]
    if checks and all(check and check[0] == '一致' for check in checks):
        return
    review.detail(
        '出货通知柜型', '差异',
        '出货通知所填柜型与提单/装箱单不一致，请核对最终订舱柜型。',
        group=group,
        bl=' / '.join(dict.fromkeys(v for _, v, _ in ref_vals)),
        reference=' / '.join(dict.fromkeys(v for _, v, _ in notice_vals)),
        bl_number=text(bls[0].get('identity')) if bls else '',
        at=(ref_vals[0][0]['id'], ref_vals[0][1], ref_vals[0][2]),
        refs=[(d['id'], v, loc) for d, v, loc in notice_vals],
        sources='提单/原单据：' + '；'.join(dict.fromkeys(loc for _, _, loc in ref_vals))
                + '\n出货通知：' + '；'.join(dict.fromkeys(loc for _, _, loc in notice_vals)),
    )


def _audit_destination(review, group, primary, notices, bl):
    """提单的交货地才是目的地；卸货港可以是中转港，只作说明（规格 4.2）。返回已合并核对的字段。"""
    main = next((key for key in ('place_of_delivery', 'final_destination') if _declared_field(bl, key)
                 and review.safe_field(bl, key)[0]), '')
    if not main:
        return ()
    value, location = review.safe_field(bl, main)
    port, port_location = review.safe_field(bl, 'port_of_discharge')
    valid = []
    for docs in (primary, notices):
        for doc in docs:
            # 原单据只写了一个地点时，不管识别成哪一种，都是目的地。
            key = next((k for k in DESTINATION_KEYS if _declared_field(doc, k)), '')
            found = review.safe_field(doc, key) if key else ('', '')
            if found[0]:
                valid.append((doc, *found))
        if valid:
            break
    # 原单据另写了一个和目的地不同的卸货港时，才单独核对卸货港。
    separate = any(_declared_field(doc, 'port_of_discharge') and any(
        _declared_field(doc, k) and _header_comparable(doc['fields'][k]['value']) != _header_comparable(doc['fields']['port_of_discharge']['value'])
        for k in DESTINATION_KEYS[:2]) for doc in primary)
    texts = {_header_comparable(v) for _, v, _ in valid}
    check = next((c for key in ('destination', main) if valid and (c := _semantic_header_check(review, bl, key, valid))), None)
    if check:
        status, reason = check
    elif len(texts) == 1:
        same = texts == {_header_comparable(value)}
        status, reason = ('一致', '') if same else ('提示', '')
    else:
        status, reason = '无法核对', ''
    note = UNDECIDED if status == '提示' and not reason else reason or '提单交货地与原单据目的地对照。'
    shown = value if not port or separate or comparable(port) == comparable(value) else f'{value}\n（卸货港 {port}）'
    review.detail('destination', status, note, group=group, bl=shown, reference='\n'.join(dict.fromkeys(v for _, v, _ in valid)),
        bl_number=text(bl.get('identity')), sources=f"BL：{location}\n" + '\n'.join(loc for _, _, loc in valid),
        at=(bl['id'], shown, location), refs=[(d['id'], v, loc) for d, v, loc in valid], reason=reason)
    return ('place_of_delivery', 'final_destination', *(() if separate else ('port_of_discharge',)))


def _audit_vessel(review, group, primary, notices, bl):
    """船名和航次写在一起核对；原单据没写航次时只核船名。"""
    value, location = review.safe_field(bl, 'vessel_voyage')
    if not value:
        return ()
    valid = []
    for docs in (primary, notices):
        for doc in docs:
            found = review.safe_field(doc, 'vessel_voyage')
            if found[0]:
                valid.append((doc, *found))
        if valid:
            break
    def plain(raw):
        return _header_comparable(raw.replace('/', ' '))
    vessel = plain(review.safe_field(bl, 'vessel')[0]) if _declared_field(bl, 'vessel') else ''
    status, reason = '无法核对', ''
    if valid:
        texts = {plain(v) for _, v, _ in valid}
        check = _semantic_header_check(review, bl, 'vessel_voyage', valid)
        if texts <= {plain(value), vessel} - {''}:
            status = '一致'
        elif check:
            status, reason = check
        else:
            parts = [_semantic_header_check(review, bl, key, valid) for key in ('vessel', 'voyage')]
            if all(parts):
                status = next((s for s in ('差异', '无法核对', '提示') if s in {p[0] for p in parts}), '一致')
                reason = '；'.join(p[1] for p in parts if p[0] != '一致')
            elif len(texts) == 1:
                status = '提示'
    review.detail('vessel_voyage', status, reason or (UNDECIDED if status == '提示' else '船名和航次对照。'), group=group,
        bl=value, reference='\n'.join(dict.fromkeys(v for _, v, _ in valid)), bl_number=text(bl.get('identity')),
        sources='\n'.join([f'BL：{location}', *(loc for _, _, loc in valid)]), at=(bl['id'], value, location),
        refs=[(d['id'], v, loc) for d, v, loc in valid], reason=reason)
    return ('vessel', 'voyage', 'vessel_voyage')


def _says_consignee(value):
    return bool(re.search(r'same\s+as\s+(?:the\s+)?(?:consignee|above)|[同与]收货人', comparable(value)))


def _audit_same_notify(review, group, docs, bl):
    """提单的通知方就是收货人，对照资料也没有写别的通知方时，并成一项。"""
    consignee = _header_comparable(review.safe_field(bl, 'consignee_name')[0])
    own, _ = review.safe_field(bl, 'notify_name') if _declared_field(bl, 'notify_name') else ('', '')
    named = own and (_says_consignee(own) or _header_comparable(own) == consignee)
    if own and not named:
        return ()  # 提单另写了通知方名称，逐项核对。
    shown = 'notify_relation' if _notify_relation_bound(review, bl) else 'notify_name' if named else ''
    if not shown or not consignee:
        return ()
    stated = []
    for doc in docs:
        if _notify_relation_bound(review, doc):
            stated.append((doc, *review.safe_field(doc, 'notify_relation')))
        elif _declared_field(doc, 'notify_name'):
            name, place = review.safe_field(doc, 'notify_name')
            if name and not _says_consignee(name) and _header_comparable(name) != consignee:
                return ()
            stated.append((doc, name, place))
    value, location = review.safe_field(bl, shown)
    review.detail('notify', '一致', '提单写明与收货人相同', group=group, bl=value,
        reference='\n'.join(dict.fromkeys(v for _, v, _ in stated)), bl_number=text(bl.get('identity')),
        sources='\n'.join([f'BL：{location}', *(loc for _, _, loc in stated)]), at=(bl['id'], value, location),
        refs=[(d['id'], v, loc) for d, v, loc in stated], reason='提单写明与收货人相同')
    return ('notify_name', 'notify_address', 'notify_contact', 'notify_relation')


def audit_headers(review, group):
    primary, notices = _context_docs(review, group)
    bls = _documents(review, group.get('bl_ids', []), {'bl'})
    keys = list(AUDITED_FIELDS)
    for doc in [view for bl in bls for view in review.bl_views(bl)]:
        for key in doc.get('fields', {}):
            if key not in keys:
                keys.append(key)
    merged = {bl['id']: {*_audit_same_notify(review, group, primary + notices, bl),
                         *_audit_destination(review, group, primary, notices, bl),
                         *_audit_vessel(review, group, primary, notices, bl)} for bl in bls}
    for key in keys:
        if key in {'customs_declarant_note', 'customs_amount_basis'}:
            continue  # Customs pricing evidence does not describe a BL comparison field.
        bl_facts = [(bl, value, loc) for bl in bls if key not in merged[bl['id']]
                    and (value_loc := review.safe_field(bl, key))[0]
                    for value, loc in (value_loc,)]
        if not bl_facts:
            continue  # BL does not state this field; do not create an audit row for a source-only failure.
        lookup_keys = (key, *_HEADER_ALIASES.get(key, ()))
        chosen, source_label = [], '补写前Invoice/PL'
        if key in _MARKS:
            chosen = (_marks_candidates(review, primary, lookup_keys, blank_form=any(_numbers(value) for _, value, _ in bl_facts))
                      or _marks_candidates(review, primary, _CUSTOMER_PO, blank_form=True))
        else:
            for candidate_key in lookup_keys:
                chosen = _field_candidates(review, primary, candidate_key)
                if chosen:
                    break
        if not chosen:
            for candidate_key in lookup_keys:
                chosen = _field_candidates(review, notices, candidate_key)
                if chosen:
                    source_label = '出货通知（Invoice/PL缺少本字段）'
                    break
        valid = [(doc, value, location) for doc, (value, location) in chosen if value]
        references = {_header_comparable(value) for _, value, _ in valid}
        # 未写柜数的值能分别匹配一柜、两柜，不能让它掩盖另外两份原件的柜数冲突。
        conflict = len(references) > 1 and not (key == 'container_type' and all(
            _same_container_type(a, b) for a, b in combinations(references, 2)))
        reference = valid[0][1] if valid and not conflict else '\n'.join(
            f"{doc['source_name']}：{value}" for doc, value, _ in valid)
        locations = '\n'.join(location for _, _, location in valid)
        for bl_doc, value, location in bl_facts:
            semantic = (_semantic_header_check(review, bl_doc, key, valid)
                        if value and valid and len(valid) == len(chosen) else None)
            reason = ''
            if semantic is not None:
                status, reason = semantic
                note = f'逐字段采用{source_label}，审核使用补写前原件；语义核对：{reason}'
            elif key == 'freight_term' and valid and all(doc['role'] == 'shipping_notice' for doc, _, _ in valid):
                # 只核对已关联的通知，不拿尚未明确对应的剩余资料作判断（规格 4.2）。
                billed = _freight(value)
                terms = {_freight(other) for _, other, _ in valid}
                if group in review.groups and len(valid) == len(chosen) and billed and len(terms) == 1 and '' not in terms:
                    status = '一致' if billed in terms else '差异'
                    note = f'逐字段采用{source_label}，审核使用补写前原件。'
                else:
                    status, note = '提示', UNDECIDED
            elif len(valid) != len(chosen) or conflict:
                status, note = '无法核对', '优先对照来源自身冲突或无法回查，保留各原值；不改用通知覆盖。'
            elif not value or not reference:
                status, note = '无法核对', '缺少可回查的BL值或独立对照；不以空白、未选项或填表提示补值。'
                if value and key in {'notify_name', 'notify_address', 'notify_contact'} and any(
                        _notify_relation_bound(review, doc) for doc in (*primary, *notices)):
                    label = FIELD_LABELS[key].removeprefix('Notify')
                    note = f'对照资料明确通知方与收货人相同，但未载可独立核对的{label}；请按实际收货人资料核对。'
            else:
                if key == 'container_type':
                    same = all(_header_comparable(value) == other or _same_container_type(value, other)
                               for other in references)
                else:
                    same = (_header_comparable(value) == _header_comparable(reference)
                            or key in _MARKS and _same_numbers(value, reference))
                status = '一致' if same else '提示'
                note = (f'逐字段采用{source_label}，审核使用补写前原件。' if same else
                        UNDECIDED)
            review.detail(key, status, note, group=group, bl=value, reference=reference,
                bl_number=text(bl_doc.get('identity')), reason=reason,
                at=(bl_doc['id'], value, location), refs=[(d['id'], v, loc) for d, v, loc in valid],
                sources=f"BL：{location or bl_doc['source_name']}\n{source_label}：{locations}")
    _audit_notice_conflicts(review, group, primary, notices, bls)


def _metric_unit(metric):
    return unit_factor(text(metric.get('unit')), metric.get('kind'), text(metric.get('unit_basis')))[0]


def _metrics(doc, kind, unit=None):
    rows = [m for m in doc.get('metrics', []) if isinstance(m, dict)
            and m.get('kind') == kind and m.get('confirmed') is not False]
    if unit is not None:
        rows = [m for m in rows if _metric_unit(m) == unit]
    return rows


def _channels(docs):
    channels = []
    for kind in ('gross_weight', 'volume'):
        if any(_metrics(doc, kind) for doc in docs):
            channels.append((kind, None))
    units = []
    for doc in docs:
        for metric in _metrics(doc, 'quantity'):
            unit = _metric_unit(metric)
            if unit not in units:
                units.append(unit)
    channels.extend(('quantity', unit) for unit in units)
    return channels


def _whole_scopes(doc, kind, unit=None):
    rows = _metrics(doc, kind, unit)
    scopes = {m.get('scope') for m in rows if m.get('whole_document') is True}
    declared = doc.get('total_scope')
    if isinstance(declared, dict):
        declared = declared.get(kind)
    declared = declared if isinstance(declared, list) else [declared]
    available = {m.get('scope') for m in rows}
    scopes.update(value for value in declared if isinstance(value, str) and value in available)
    return scopes


def _remaining_scope_plan(doc, kind, unit, consumed):
    """A checked subscope does not consume all other facts in its document."""
    scopes = list(dict.fromkeys(m.get('scope') for m in _metrics(doc, kind, unit) if m.get('scope')))
    whole = _whole_scopes(doc, kind, unit)
    if whole.intersection(consumed) or set(scopes) <= consumed:
        return None
    remaining = [scope for scope in scopes if scope not in consumed and scope not in whole]
    return dict(scopes=remaining, disjoint=doc.get('metric_scopes_disjoint') is True,
                excluded=list(consumed))


def _document_total(review, doc, kind, unit=None, remainder=None):
    if remainder is not None:
        if not remainder['scopes'] or not remainder['disjoint']:
            raise ValueError('本文件仅部分范围已核对；其余范围与已核范围/整票合计尚未证明互不重叠，'
                             '不重复计整票、不造剩余值；待核范围：' + '、'.join(remainder['scopes']))
        return _sum_values([_select_measurement(review, doc, s, kind, unit) for s in remainder['scopes']])
    rows = _metrics(doc, kind, unit)
    scopes = list(dict.fromkeys(m.get('scope') for m in rows if m.get('scope')))
    whole = sorted(_whole_scopes(doc, kind, unit))
    if whole:
        parts = [_select_measurement(review, doc, scope, kind, unit) for scope in whole]
        if len({(part['unit'], part['value']) for part in parts}) != 1:
            raise ValueError('同文件声明的多个整票视图原值冲突；不相加或任取一项')
        chosen = dict(parts[0]); chosen['location'] = '；'.join(part['location'] for part in parts)
        return chosen
    if len(scopes) == 1:
        scope = scopes[0]
    elif scopes and doc.get('metric_scopes_disjoint') is True:
        return _sum_values([_select_measurement(review, doc, s, kind, unit) for s in scopes])
    else:
        raise ValueError('缺少该计量口径，或同文件多个范围未指出整票合计/互不重叠依据；不能造值')
    return _select_measurement(review, doc, scope, kind, unit)


def _read_bucket(review, docs, kind, unit=None, remainders=None):
    """A declared same-cargo set contributes once, with per-metric priority."""
    primary = [d for d in docs if d.get('role') in {'invoice', 'pl'} and _metrics(d, kind, unit)]
    chosen = primary or [d for d in docs if d.get('role') == 'shipping_notice' and _metrics(d, kind, unit)]
    if not chosen:
        raise ValueError('Invoice/PL及对应出货通知均无该项明确数值/单位')
    values = [_document_total(review, d, kind, unit, (remainders or {}).get(d['id'])) for d in chosen]
    if len({(v['unit'], v['value']) for v in values}) != 1:
        raise ValueError('同票Invoice/PL或同单视图的原值冲突；不任取其一、不重复相加、不由通知替换')
    value = dict(values[0])
    value['location'] = '；'.join(v['location'] for v in values)
    value['source_values'] = '\n'.join(f"{d['source_name']}：{_quantity_original(v)}（{v['location']}）"
                                        for d, v in zip(chosen, values))
    value['source_ids'] = {d['id'] for d in chosen}
    return value


def _logical_bl_total(review, doc, kind, unit=None, remainder=None):
    representative = review.bl_representatives.get(doc['id'], doc['id'])
    views = [d for d in review.documents.values() if d.get('role') == 'bl'
             and review.bl_representatives.get(d['id'], d['id']) == representative
             and _metrics(d, kind, unit)]
    if remainder is not None:
        # Scope names remain bound to each original. A differently described
        # alias must not reintroduce its whole-bill value after a partial check.
        views = [view for view in views if set(remainder['scopes']) <= {
            m.get('scope') for m in _metrics(view, kind, unit)}]
    values = [_document_total(review, view, kind, unit, remainder) for view in views]
    if not values:
        return _document_total(review, doc, kind, unit, remainder)
    if len({(v['unit'], v['value']) for v in values}) != 1:
        raise ValueError('同BL等价视图本指标不一致，不取第一份')
    result = dict(values[0])
    result['location'] = '；'.join(v['location'] for v in values)
    return result


def _reference_plans(review, group, kind, unit):
    """Unknown Invoice/PL pairing yields separate views, never their sum."""
    primary, notices = _context_docs(review, group)
    available = {d['id']: d for d in primary + notices}
    sets = [s for s in review.relations.get('reference_sets', []) or [] if isinstance(s, dict)]
    memberships = Counter(i for s in sets for i in set(s.get('document_ids') or []) if isinstance(i, str))
    common, consumed = [], set()
    for item in sets:
        ids = list(dict.fromkeys(item.get('document_ids') or []))
        if (not ids or any(i not in available or memberships[i] > 1 for i in ids)
                or any(available[i].get('role') not in {'invoice', 'pl'} for i in ids)):
            continue
        ids += [i for i in item.get('shipping_notice_ids', []) or []
                if i in available and available[i].get('role') == 'shipping_notice']
        common.append([available[i] for i in ids])
        consumed.update(ids)
    remaining = [d for d in primary if d['id'] not in consumed]
    roles = [role for role in ('invoice', 'pl') if any(d.get('role') == role and _metrics(d, kind, unit) for d in remaining)]
    plans = []
    for role in roles:
        # Include missing members of the selected role so a partial sum is
        # identified as partial, instead of silently treating missing as zero.
        buckets = common + [[d] for d in remaining if d.get('role') == role]
        label = 'Invoice输入口径' if role == 'invoice' else 'PL输入口径'
        note = 'Invoice与PL未证明为同票视图，分别列示各自口径，不相加。' if len(roles) > 1 else ''
        plans.append((label, buckets, note))
    if not plans and common:
        plans.append(('Invoice/PL同票去重口径', common, '同票指标取一次；字段缺失才取对应出货通知。'))
    if not plans:
        notice_buckets = [[d] for d in notices]
        plans.append(('出货通知补充口径', notice_buckets,
                      'Invoice/PL缺少该项；通知仅补充对照，通知之间范围也可能重叠。'))
    return plans


def _sum_buckets(review, buckets, kind, unit, remainders=None):
    values, errors, evidence, consumed_sources = [], [], [], set()
    for bucket in buckets:
        try:
            value = _read_bucket(review, bucket, kind, unit, remainders)
            if consumed_sources.intersection(value['source_ids']):
                evidence.append('同一原件本指标/范围已计一次，以下重复引用未再相加；不据此确认逐票归属：'
                                + value['source_values'])
                consumed_sources.update(value['source_ids'])
                continue
            values.append(value)
            consumed_sources.update(value['source_ids'])
            evidence.append(value.get('source_values', value['location']))
        except (ValueError, KeyError, TypeError, ArithmeticError) as error:
            names = '、'.join(d['source_name'] for d in bucket)
            errors.append(f'{names}：{error}')
    try:
        total = _sum_values(values) if values else None
    except (ValueError, ArithmeticError) as error:
        errors.append(str(error)); total = None
    return total, errors, evidence


def audit_forced_aggregate(review, group, channels=None):
    primary, notices = _context_docs(review, group)
    bl_ids = list(dict.fromkeys(review.bl_representatives.get(i, i) for i in group.get('bl_ids', [])))
    bls = _documents(review, bl_ids, {'bl'})
    if not bls:
        return
    context = {**group, 'bl_ids': bl_ids, 'scope': text(group.get('scope')) + '／关系未明输入口径汇总'}
    remainders = group.get('_remaining_scopes', {})
    review.note('汇总说明', review.bl_names(group), '关系未明口径说明', UNCERTAIN_SCOPE)
    if set(bl_ids).intersection(review.bl_conflicts):
        review.detail('同号来源汇总', '提示', '同号来源未证实等价，输入合计可能重复；不据此选择版本。', group=context)
    for kind, unit in channels or _channels(bls):
        label = METRICS[kind]
        values, bl_errors, bl_evidence = [], [], []
        for doc in bls:
            try:
                value = _logical_bl_total(review, doc, kind, unit, remainders.get(doc['id']))
                values.append(value)
                evidence = f"{doc.get('identity') or doc['source_name']}：{_quantity_original(value)}（{value['location']}）"
                bl_evidence.append(evidence)
                review.detail(label + '（逐BL）', '提示', '输入原值；该行不证明与Invoice/PL逐票对应。',
                    group=context, bl=_quantity_display(value), unit=_display_measurement_unit(value['unit'], value),
                    bl_number=text(doc.get('identity')), sources=value['location'])
            except (ValueError, KeyError, TypeError, ArithmeticError) as error:
                reason = f"{doc['source_name']}：{error}"
                bl_errors.append(reason)
                review.detail(label + '（逐BL）', '无法核对', reason, group=context,
                    bl_number=text(doc.get('identity')), sources=doc['source_name'])
        try:
            bl_total = _sum_values(values) if values else None
        except (ValueError, ArithmeticError) as error:
            bl_errors.append(str(error)); bl_total = None
        for plan_label, buckets, plan_note in _reference_plans(review, group, kind, unit):
            reference, errors, ref_evidence = _sum_buckets(review, buckets, kind, unit, remainders)
            delta, status, rounding = '', '无法核对', ''
            issues = bl_errors + errors
            if bl_total is not None and reference is not None:
                if bl_total['unit'] != reference['unit']:
                    issues.append('单位不兼容，不能将件/箱/托混加或假定包装换算。')
                else:
                    # 只差显示位数的不算差异（规格 4.2）；合计看不出显示位数的，照旧有差就列出。
                    verdict, delta, note = compare_numbers(bl_total, reference)
                    status = '差异' if delta and verdict != '一致' else '提示'
                    rounding = note if delta and verdict == '一致' else ''
            partial = '存在缺数/不可读项，以下仅为已知项部分合计，不能当全批：' + '；'.join(issues) if issues else ''
            reason = '；'.join(s for s in (plan_label, plan_note, partial, UNCERTAIN_SCOPE) if s)
            review.detail(label + '（关系未明汇总）', status, reason, group=context,
                bl=(_quantity_display(bl_total) if kind == 'quantity' else
                    f"{bl_total['value']} {bl_total['unit']}") if bl_total is not None else '',
                reference=(_quantity_display(reference) if kind == 'quantity' else
                           f"{reference['value']} {reference['unit']}") if reference is not None else '',
                unit=_display_measurement_unit(bl_total['unit'] if bl_total else unit or '', bl_total), difference=str(delta),
                sources='BL逐票原值：\n' + '\n'.join(bl_evidence + bl_errors)
                    + '\n' + plan_label + '：\n' + '\n'.join(ref_evidence + errors),
                precision='；'.join(filter(None, (rounding, '原件Decimal合计与差额；无业务容差；总量相同不确认对应关系'))))


def _explicit_side(review, group, selections, kind, unit, *, bl=False):
    allowed = set(group.get('bl_view_ids', []) + group.get('bl_ids', []) if bl else
                  group.get('invoice_ids', []) + group.get('pl_ids', []) + group.get('shipping_notice_ids', []))
    buckets, seen = defaultdict(list), set()
    for selector in selections or []:
        ident, scope, cargo = selector.get('document_id'), selector.get('scope'), selector.get('cargo_key')
        representative = review.bl_representatives.get(ident, ident) if bl else ident
        token = (representative, scope)
        if token in seen:
            continue  # An explicitly equivalent view cannot create more cargo.
        if ident not in allowed or not scope or not cargo:
            raise ValueError('比较范围不属于本组或缺少来源范围/货物标识')
        seen.add(token)
        buckets[cargo].append((review.documents[ident], scope))
    if not buckets:
        raise ValueError('缺少该侧明确货物范围')
    values, evidence = [], []
    for members in buckets.values():
        selected = members
        if bl:
            for doc, scope in members:
                if not any(isinstance(m, dict) and m.get('scope') == scope for m in doc.get('metrics', [])):
                    raise ValueError('提单范围声明引用了不存在的原始计量范围')
            selected = [(d, scope) for d, scope in members
                        if any(m.get('scope') == scope for m in _metrics(d, kind, unit))]
        else:
            preferred = [(d, s) for d, s in members if d.get('role') in {'invoice', 'pl'}
                         and any(m.get('scope') == s for m in _metrics(d, kind, unit))]
            if not preferred and any(d.get('role') == 'shipping_notice' for d, _ in members):
                # A different ticket in this group cannot block this cargo's fallback.
                primaries = [(d, scope) for d, scope in members if d.get('role') in {'invoice', 'pl'}]
                has_primary = any(m.get('scope') == scope for d, scope in primaries
                                  for m in _metrics(d, kind, unit))
                notice_ids = {d['id'] for d, _ in members if d.get('role') == 'shipping_notice'}
                related = {ident for item in review.relations.get('reference_sets', [])
                           if isinstance(item, dict)
                           and notice_ids.intersection(item.get('shipping_notice_ids', []))
                           for ident in item.get('document_ids', [])}
                primary, _ = _context_docs(review, group)
                # A selected but empty Invoice must not hide a same-ticket PL.
                has_primary = has_primary or any(_metrics(d, kind, unit) for d in primary
                    if d['id'] in related or (not related and not primaries))
                if has_primary:
                    raise ValueError('对应Invoice/PL已有该指标，不能仅选出货通知绕过来源优先；按原单口径继续汇总，子范围待确认')
            selected = preferred or [(d, s) for d, s in members if d.get('role') == 'shipping_notice' and _metrics(d, kind, unit)]
        if not selected:
            raise ValueError('该货物范围缺少本项数值；不把缺数当零')
        parts = [_select_measurement(review, d, s, kind, unit) for d, s in selected]
        if len({(p['unit'], p['value']) for p in parts}) != 1:
            raise ValueError('同货物Invoice/PL或重复视图原值冲突；不任取一项')
        chosen = dict(parts[0]); chosen['location'] = '；'.join(p['location'] for p in parts)
        values.append(chosen)
        evidence.extend(f"{d.get('identity') or d['source_name']}：{_quantity_original(p)}（{p['location']}）"
                        for (d, _), p in zip(selected, parts))
    total = _sum_values(values); total['source_values'] = '\n'.join(evidence)
    return total


def _declared_whole_set(review, group, kind, unit):
    # The already accepted single-set relationship joins explicit whole-document facts.
    # Without both declarations an unresolved aggregate is still the only comparison.
    if group.get('basis') != 'single_set' or any(
            len(group.get(key, ())) != 1 for key in ('invoice_ids', 'pl_ids', 'bl_ids')):
        return None
    bl_id, = group['bl_ids']
    reference_docs = _documents(review, group['invoice_ids'] + group['pl_ids'], {'invoice', 'pl'})
    sides = ([review.documents[bl_id]], [d for d in reference_docs if _metrics(d, kind, unit)])
    selectors = []
    for docs in sides:
        positions = []
        for doc in docs:
            scopes = _whole_scopes(doc, kind, unit)
            if len(scopes) != 1:
                return None
            scope, = scopes
            if not scope:
                return None
            positions.append(dict(document_id=doc['id'], scope=scope, cargo_key=bl_id))
        if not positions:
            return None
        selectors.append(positions)
    return dict(bl=selectors[0], reference=selectors[1], scope=group.get('scope'),
                evidence='已核对为同套单据，并采用双方原件确认整票的计量范围。', complete=True, disjoint=True)


def _whole_set_channel(review, group, kind, unit):
    """只有一套单据时，直接拿各份单据的整票数核对：箱单优先，其次 Invoice，都没有才用出货通知。

    任何一侧拿不出整票数的，交回按范围核对的原有办法。
    """
    if not one_set(review) or len(group.get('bl_ids', [])) != 1:
        return False
    bl = review.documents[group['bl_ids'][0]]
    primary, notices = _context_docs(review, group)
    found = []
    for doc in sorted(primary, key=lambda d: d.get('role') != 'pl') + notices:
        if _metrics(doc, kind, unit):
            try:
                found.append((doc, _document_total(review, doc, kind, unit)))
            except (ValueError, KeyError, TypeError, ArithmeticError) as error:
                review.note('审核范围', doc['source_name'], METRICS[kind], f'这份单据的数没有采用：{error}')
    own = [item for item in found if item[0].get('role') != 'shipping_notice']
    used = own or found
    if not used and any(_metrics(doc, kind, unit) for doc in primary + notices):
        return False
    try:
        left = _logical_bl_total(review, bl, kind, unit)
        if not used:
            review.detail(METRICS[kind], '无法核对', '其他单据没有同一种单位的总数。', group=group, bl=_quantity_display(left),
                          unit=_display_measurement_unit(left['unit'], left), sources=left['location'],
                          at=(bl['id'], left, left['location']))
            return True
        status, delta, note = compare_numbers(left, used[0][1])
        clash = len({(v['unit'], v['value']) for _, v in own}) > 1 and compare_numbers(own[0][1], own[-1][1])[0] != '一致'
    except (ValueError, KeyError, TypeError, ArithmeticError):
        return False
    if status == '无法核对':
        status, note = '差异', '双方原数不同；原件没有给出统一的显示位数。'
    if clash and status == '一致':
        status, note = '差异', '箱单和 Invoice 写的数不一样。'
    shown = used if clash or status != '一致' else used[:1]
    # 有差异时把出货通知的数也列出来，帮使用者判断是哪一份写错。
    shown = shown + [item for item in found if status == '差异' and item not in shown]
    review.detail(METRICS[kind], status, note, group=group, bl=_quantity_display(left),
        reference='\n'.join(dict.fromkeys(_quantity_display(v) for _, v in shown)),
        unit=_display_measurement_unit(left['unit'], left), difference=str(delta), precision=note,
        sources='\n'.join([left['location'], *(v['location'] for _, v in shown)]),
        at=(bl['id'], left, left['location']), refs=[(d['id'], v, v['location']) for d, v in shown])
    return True


def audit_group_quantities(review, group):
    bls = _documents(review, group.get('bl_ids', []), {'bl'})
    checks = [c for c in group.get('measurements', []) if isinstance(c, dict)]
    for kind, unit in _channels(bls):
        if _whole_set_channel(review, group, kind, unit):
            continue
        eligible_checks = checks
        if not eligible_checks and group.get('measurements') == []:
            whole_set = _declared_whole_set(review, group, kind, unit)
            if whole_set is not None:
                eligible_checks = [whole_set]
        consumed_bl, consumed_ref, consumed_bl_scopes, consumed_ref_scopes, seen = set(), set(), set(), set(), set()
        for check in eligible_checks:
            if not (check.get('complete') is True and check.get('disjoint') is True):
                continue
            references = check.get('reference', check.get('pl', []))
            identity = json_text([check.get('bl'), references])
            if identity in seen:
                continue
            seen.add(identity)
            selected_bl = {review.bl_representatives.get(s.get('document_id'), s.get('document_id')) for s in check.get('bl', [])}
            selected_refs = {s.get('document_id') for s in references}
            bl_scopes = {(review.bl_representatives.get(s.get('document_id'), s.get('document_id')), s.get('scope'))
                         for s in check.get('bl', [])}
            ref_scopes = {(s.get('document_id'), s.get('scope')) for s in references}
            # Distinct declared subscopes of one workbook remain auditable.
            if consumed_bl_scopes.intersection(bl_scopes) or consumed_ref_scopes.intersection(ref_scopes):
                review.note('审核范围', review.bl_names(group), '重复范围',
                            '本来源已在前一明确比较中计入；不重复加总。')
                continue
            try:
                bl = _explicit_side(review, group, check.get('bl'), kind, unit, bl=True)
                reference = _explicit_side(review, group, references, kind, unit)
                status, delta, note = compare_numbers(bl, reference)
                if status == '无法核对' and bl['unit'] == reference['unit']:
                    status = '差异'
                    note = '原件Decimal合计有差异；未给统一显示精度，不据此宣称舍入一致。'
                if check.get('aggregate_only') is True:
                    note += '；仅核明确完整全票合计，未完成分BL明细核对'
                review.detail(METRICS[kind], status, note, group={**group, 'scope': text(check.get('scope'))},
                    bl=_quantity_display(bl), reference=_quantity_display(reference), unit=_display_measurement_unit(bl['unit'], bl),
                    difference=str(delta), at=(group['bl_ids'][0], bl, bl['location']),
                    refs=[(_first_document(references), reference, reference['location'])], sources=f"BL逐票原值：{bl['source_values']}\n原Invoice/PL优先对照：{reference['source_values']}\n范围依据：{text(check.get('evidence'))}",
                    precision=note)
                consumed_bl.update(selected_bl); consumed_ref.update(selected_refs)
                consumed_bl_scopes.update(bl_scopes); consumed_ref_scopes.update(ref_scopes)
            except (ValueError, KeyError, TypeError, ArithmeticError) as error:
                # Other declarations can still cover this metric. Only the
                # remaining scopes below contribute unresolved audit results.
                review.note('审核范围', text(check.get('evidence')), METRICS[kind],
                            str(error) + '；以实际对照或剩余范围的汇总为准。')
        remainders = {}
        for ids, consumed, scoped in ((group.get('bl_ids', []), consumed_bl, consumed_bl_scopes),
                (group.get('invoice_ids', []) + group.get('pl_ids', []) + group.get('shipping_notice_ids', []),
                 consumed_ref, consumed_ref_scopes)):
            for ident in ids:
                if ident in consumed:
                    plan = _remaining_scope_plan(review.documents[ident], kind, unit,
                                                  {scope for source_id, scope in scoped if source_id == ident})
                    if plan is not None:
                        remainders[ident] = plan
        remaining_bl = [i for i in group.get('bl_ids', []) if i not in consumed_bl or i in remainders]
        if remaining_bl:
            # A consumed same-ticket counterpart must not reappear as another
            # residual source merely because the precise check selected PL.
            counterpart_ids = set(consumed_ref)
            for item in review.relations.get('reference_sets', []) or []:
                ids = set((item.get('document_ids') or []) + (item.get('shipping_notice_ids') or [])) if isinstance(item, dict) else set()
                if ids.intersection(consumed_ref):
                    counterpart_ids.update(ids)
            residual = {**group, 'bl_ids': remaining_bl, '_remaining_scopes': remainders,
                'invoice_ids': [i for i in group.get('invoice_ids', []) if i not in counterpart_ids or i in remainders],
                'pl_ids': [i for i in group.get('pl_ids', []) if i not in counterpart_ids or i in remainders],
                'shipping_notice_ids': [i for i in group.get('shipping_notice_ids', []) if i not in counterpart_ids or i in remainders]}
            audit_forced_aggregate(review, residual, [(kind, unit)])


def _first_document(selectors):
    return next((s.get('document_id') for s in selectors if isinstance(s, dict)), '')


def _cargo_facts(review, docs):
    values, locations, errors = [], [], []
    for doc in docs:
        before = len(values)
        for item in doc.get('cargo', []) or []:
            try:
                value, location = review.sources[doc['source_id']].field_value(item, sheet=doc.get('sheet'), label='货物内容')
                if value:
                    values.append(value); locations.append(location)
            except (ValueError, KeyError, TypeError) as error:
                errors.append(f"{doc['source_name']}：{error}")
        if len(values) == before:
            errors.append(f"{doc['source_name']}：缺少可回查的货物内容")
    return values, locations, errors


def _cargo_aliases(primary):
    invoices = {d['id']: d for d in primary if d.get('role') == 'invoice'}
    aliases = {}
    for doc in primary:
        invoice = invoices.get(doc.get('_cargo_alias_of'))
        if doc.get('role') != 'pl' or doc.get('cargo') or not invoice:
            continue
        if (doc.get('source_id'), doc.get('sheet')) != (invoice.get('source_id'), invoice.get('sheet')):
            continue
        pl_rows = {(r['anchor']['sheet'], r['anchor']['row']) for r in doc.get('customs_rows', ())}
        inv_rows = {(r['anchor']['sheet'], r['anchor']['row']) for r in invoice.get('customs_rows', ())}
        if inv_rows and pl_rows == inv_rows:
            aliases[doc['id']] = invoice['id']
    return aliases


def audit_cargo(review, group):
    primary, notices = _context_docs(review, group)
    reference = [d for d in primary if any(isinstance(c, dict) and c.get('confirmed') is not False and c.get('value') for c in d.get('cargo', []))]
    if not reference:
        reference = [d for d in notices if d.get('cargo')]
    bls = _documents(review, group.get('bl_ids', []), {'bl'})
    if not bls:
        return
    allowed_bl, allowed_ref = {d['id'] for d in bls}, {d['id'] for d in reference}
    primary_ids = {d['id'] for d in primary}
    aliases = _cargo_aliases(primary)
    covered, covered_reference = set(), set()
    for check in review.relations.get('cargo_checks', []) or []:
        if not isinstance(check, dict):
            continue
        bl_ids, ref_ids = set(check.get('bl_ids') or []), set(check.get('reference_ids') or [])
        if primary_ids.intersection(ref_ids):
            ref_ids -= {d['id'] for d in notices}  # Invoice／箱单有货物时，通知只是旁证。
        if one_set(review):
            ref_ids &= allowed_ref or ref_ids  # 同一票只要有一份列明货物就能核对。
        aliases_in_this_check = {i for i in ref_ids if aliases.get(i) in ref_ids}
        ref_ids -= aliases_in_this_check
        if not bl_ids or not bl_ids <= allowed_bl or not ref_ids or not ref_ids <= allowed_ref:
            continue
        left, left_locs, left_errors = _cargo_facts(review, [d for d in bls if d['id'] in bl_ids])
        right, right_locs, right_errors = _cargo_facts(review, [d for d in reference if d['id'] in ref_ids])
        status, reason = check.get('status'), text(check.get('reason'))
        if status not in {'一致', '差异', '提示', '无法核对'}:
            continue
        if not left or not right or left_errors or right_errors:
            # 位置没有读准，不是识别服务判断不了；它给的理由说的是另一回事。
            status, reason = '无法核对', reason if status == '无法核对' else '有几行货没有读准'
        review.detail('货物内容', status, text(check.get('reason')) + '；货物含义由模型核对，数字另行原件回查。'
                      + '；'.join(left_errors + right_errors), group=group, reason=reason,
            at=(group['bl_ids'][0], '\n'.join(left), '\n'.join(left_locs)),
            refs=[(i, '\n'.join(right), '\n'.join(right_locs)) for i in sorted(ref_ids)],
            bl='\n'.join(left), reference='\n'.join(right), sources='\n'.join(left_locs + right_locs))
        covered.update(bl_ids)
        covered_reference.update(ref_ids)
    if covered != allowed_bl:
        left, left_locs, errors = _cargo_facts(review, bls)
        right, right_locs, more_errors = _cargo_facts(review, reference)
        review.detail('货物内容', '无法核对',
            '未取得覆盖其余BL的有来源语义核对；不能将抄出货物描述当作已核对。' + '；'.join(errors + more_errors),
            group=group, bl='\n'.join(left), reference='\n'.join(right), sources='\n'.join(left_locs + right_locs),
            at=(group['bl_ids'][0], '\n'.join(left), '\n'.join(left_locs)))
    # 同一票的 Invoice 和箱单写的是同一批货，核对过其中一份就够了。
    missing_reference = [] if one_set(review) else [d for d in reference if d['id'] not in covered_reference]
    if missing_reference:
        values, locations, errors = _cargo_facts(review, missing_reference)
        review.detail('货物内容覆盖', '无法核对', '以下优先对照货物尚未纳入语义比较；不声称整批货物均已相符。'
                      + '；'.join(errors), group=group, reference='\n'.join(values), sources='\n'.join(locations))


def audit_unassigned(review, associated):
    roles = {'invoice': [], 'pl': [], 'bl': [], 'shipping_notice': []}
    for doc in review.documents.values():
        if doc['id'] not in associated and doc.get('role') in roles:
            roles[doc['role']].append(doc['id'])
    group = {role + '_ids': ids for role, ids in roles.items()}
    group['bl_ids'] = list(dict.fromkeys(review.bl_representatives.get(i, i) for i in roles['bl']))
    group['scope'] = '尚未明确对应的剩余材料（已明确组全部排除）'
    if group['bl_ids']:
        audit_headers(review, group)
        audit_forced_aggregate(review, group)
        audit_cargo(review, group)
    for role in ('invoice', 'pl', 'bl'):
        for doc in _documents(review, roles[role]):
            review.issue('本单据尚未明确对应，已纳入适用的输入口径比较；不实施不可靠补写。',
                         source=doc['source_name'], status='提示')
