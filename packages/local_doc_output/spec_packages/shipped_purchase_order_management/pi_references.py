"""§3.1、§5.3：对模型指定的原件格、出货行和采购行核对来源引用。"""
from collections import defaultdict
from decimal import Decimal, InvalidOperation
from pathlib import Path

from local_doc_output.source_materials import canonical_source_row_token, parse_canonical_source_row_token
from . import order_identity as orders


def zero(block):
    value = block.get('quantity')
    return value is not None and Decimal(str(value)) == 0


def shipped(raw):
    """识别记录保留清零行；关系、计价、占位和缺项只看实出。"""
    omitted = {b['block_id'] for s in raw['shipments'] for b in s['blocks'] if zero(b)}
    if not omitted:
        return raw
    rows = {r for s in raw['shipments'] for b in s['blocks'] if zero(b) for r in b['source_refs']}
    rows.difference_update(r for s in raw['shipments'] for b in s['blocks'] if not zero(b) for r in b['source_refs'])
    return {**raw, 'shipments': [dict(s, blocks=blocks) for s in raw['shipments']
                                 if (blocks := [b for b in s['blocks'] if not zero(b)])],
            'matches': [m for m in raw['matches'] if m['shipment_block_id'] not in omitted],
            'unresolved': [u for u in raw.get('unresolved', ()) if u['source_ref'] not in omitted | rows]}


def keys(item):
    return frozenset(ref for ref in item.get('pi_refs') or () if not ref.endswith('（编号重复）'))


def _at(item):
    places = []
    for ref in item['source_refs']:
        try:
            row = parse_canonical_source_row_token(ref)
        except ValueError:
            continue
        places.append(f'《{row.source_name}》{row.worksheet_name} 第{row.physical_row}行')
    return '、'.join(places)


def bind(raw, evidence, materials, loose):
    """引用按模型标定的列与明细原行相交取值；不从 Rec、备注或整行数字补。"""
    from . import implementation as core
    from .semantic_regions import _sheets, _cell_value

    cells = {ref: cell for entry in evidence for ref, cell in entry['pi_cells'].items()}
    needed = {r for s in raw['shipments'] for b in s['blocks'] if b.get('quantity_cell') and zero(b)
              for r in b['source_refs']}
    if cells:
        needed.update(r for doc in [*raw['shipments'], *raw['purchase_orders']] for r in doc['source_refs'])
        needed.update(r for doc in [*raw['shipments'], *raw['purchase_orders']]
                      for item in doc.get('blocks', doc.get('lines', ())) for r in item['source_refs'])
    values = {}
    if needed:
        for material in materials:
            for sheet in _sheets(material):
                for row, entries in sheet['rows'].items():
                    ref = canonical_source_row_token(material.source_name, sheet['name'], row)
                    if ref in needed:
                        values[ref] = {c[2]: str(_cell_value(c)) for c in entries}
    for doc in [*raw['shipments'], *raw['purchase_orders']]:
        for item in doc.get('blocks', doc.get('lines', ())):
            if 'block_id' in item and (addr := item.pop('quantity_cell', None)) and zero(item):
                try:
                    verified = any(Decimal(values[r][addr]) == 0 for r in item['source_refs'] if addr in values.get(r, {}))
                except InvalidOperation:
                    verified = False
                if not verified:
                    item['quantity'] = None
            claimed = item.pop('pi_refs', None) or []
            if item.get('line_id') in loose:
                continue
            refs = []
            for r in item['source_refs']:
                if r not in cells:
                    continue
                for text in cells[r]['text'].splitlines():
                    text = text.strip()
                    marker = '（编号重复）'
                    pi, slash, n = text.removesuffix(marker).rpartition('/')
                    if not n.isdecimal() or int(n) < 1:
                        continue
                    if not slash:
                        pi = item.get('sales_order_no') or doc.get('sales_order_no')
                        if not pi or not any(core._contains_literal(v, pi) for token in [*item['source_refs'], *doc['source_refs']]
                                             for v in values.get(token, {}).values()):
                            continue
                    if not pi.strip():
                        continue
                    ref = f'{pi.strip()}/{int(n)}'
                    if item.get('quantity_partition') and claimed and ref not in claimed:
                        continue
                    if text.endswith(marker) or ref + marker in claimed:
                        ref += marker
                    refs.append(ref)
            if refs:
                item['pi_refs'] = sorted(set(refs))
                pis = {ref.rsplit('/', 1)[0] for ref in refs}
                if len(pis) == 1:
                    pi = pis.pop()
                    if pi != item.get('sales_order_no', doc.get('sales_order_no')):
                        item['sales_order_no'] = pi
                        item.pop('sales_order_base', None)


def targets(block, purchase_orders):
    """明示采购单先限范围。同一项拆给几张单时保留所有选项。"""
    refs = keys(block)
    written = block.get('purchase_order_no')
    return [(order, line) for order in purchase_orders
            if not written or orders.names_purchase_order(written, order)
            for line in order['lines'] if refs & keys(line)]


def affected(raw, changed_pos):
    changed = [o for o in raw['purchase_orders'] if o['purchase_order_no'] in changed_pos]
    return {s['invoice_no'] for s in raw['shipments'] if any(keys(b) and targets(b, changed) for b in s['blocks'])}


def _different(block, line):
    # 货号不一致要交模型核货，不在程序里猜中英文描述和规格。
    a, b = block.get('item_no'), line.get('item_no')
    return a and b and a.casefold() != b.casefold()


def review(service, raw, is_new, workflow):
    """只复判选错唯一引用的行，不重跑整票或改取值。"""
    from . import runtime_contracts as contracts
    different_goods = {}
    for attempt in range(2):
        reviewed = workflow.get('relation_stage', {}).get('called') or attempt > 0
        review_ids = set()
        ask_goods = False
        for shipment in raw['shipments']:
            for block in shipment['blocks']:
                if not keys(block):
                    continue
                options = targets(block, raw['purchase_orders'])
                if len(options) != 1:
                    continue
                order, line = options[0]
                for m in raw['matches']:
                    if m['shipment_block_id'] != block['block_id'] or m['confidence'] != 'high' or not is_new(m):
                        continue
                    # 关系判断已同时看到两边的货号、规格和引用；写法不同本身不否定同货。
                    wrong_order = m['purchase_order_no'] != order['purchase_order_no']
                    other_line = m['purchase_order_line_id'] != line['line_id']
                    # 指定单内换行须由模型明确排除同引用行；同货号选错行始终退回。
                    can_exclude = block.get('purchase_order_no') and _different(block, line)
                    if (wrong_order or (other_line and not (attempt and can_exclude))
                            or (not reviewed and _different(block, line))):
                        review_ids.add(block['block_id'])
                        if can_exclude:
                            ask_goods = True
        if not review_ids:
            break
        view = contracts._compact_relation_view({**raw,
            'shipments': [dict(s, blocks=blocks) for s in raw['shipments']
                          if (blocks := [b for b in s['blocks'] if b['block_id'] in review_ids])],
            'matches': [m for m in raw['matches'] if m['shipment_block_id'] in review_ids]})
        prompt = Path(__file__).with_name('relation_prompt.txt').read_text(encoding='utf-8')
        prompt += '\n仅重判这些明细：前次选行与唯一相同的来源引用不一致，或引用相同但货号不同。核对货品、规格和采购单行，不能确认的待核。'
        if ask_goods:
            prompt += ('\n指定采购单内，客户和工厂货号不同不代表不同货。只有明确确认同引用行不是同一种货，'
                       '且另有唯一相符行时，才可选另一行；此时在该 match 额外给 different_goods_line_id，'
                       '值为明确排除的同引用行的 line_id。否则对应同引用行或待核。')
        for bid in review_ids:
            different_goods.pop(bid, None)
        matches, detail = contracts._request_relation_matches(
            service, prompt, view, different_goods=different_goods if ask_goods else None)
        workflow['logical_generation_calls'] += 1
        workflow.setdefault('reference_reviews', []).append(detail)
        raw['matches'] = [m for m in raw['matches'] if m['shipment_block_id'] not in review_ids] + matches
    return different_goods


def check(raw, is_new, changed_pos, prior, notes, different_goods):
    """§5.3 在备注分量、单行价和原有关系门禁之前核定可用的行。"""
    by_order = {o['purchase_order_no']: o for o in raw['purchase_orders']}
    notices = defaultdict(list)
    supplements = []
    by_block = defaultdict(list)
    for match in raw['matches']:
        by_block[match['shipment_block_id']].append(match)
    for shipment in raw['shipments']:
        for block in shipment['blocks']:
            bid = block['block_id']
            refs = keys(block)
            matches = by_block[bid]
            if not (refs or block.get('pi_refs') or any(line.get('pi_refs') for m in matches
                    for line in by_order[m['purchase_order_no']]['lines'])):
                continue
            options = targets(block, raw['purchase_orders']) if refs else []
            if not any(is_new(m) for m in matches) and not any(is_new({'invoice_no': shipment['invoice_no'],
                    'purchase_order_no': o['purchase_order_no']}) for o, _ in options):
                continue
            named = block.get('purchase_order_no')
            high = [m for m in matches if m['confidence'] == 'high']
            reason = ''
            if set(block.get('pi_refs', ())) - refs:
                notices['来源编号重复'].append((block, '、'.join(block['pi_refs']) + '，仅按订单和货品核对'))
            if len(refs) > 1:
                reason = '有多个来源，未能分清各自数量'
            elif len(options) > 1 and not any(orders.noted(m, line, block, notes) for m in high
                    for order, line in options if m['purchase_order_line_id'] == line['line_id']):
                reason = '几张采购明细都有同一来源，未能分清各自数量'
            for m in high:
                order = by_order[m['purchase_order_no']]
                line = next((l for l in order['lines'] if l['line_id'] == m['purchase_order_line_id']), None)
                if not line and len(order['lines']) == 1:
                    line = order['lines'][0]
                if line and set(line.get('pi_refs', ())) - keys(line):
                    notices['来源编号重复'].append((block, f'{_at(line)} {"、".join(line["pi_refs"])}，仅按订单和货品核对'))
                if named and not orders.names_purchase_order(named, order):
                    reason = f'本行写明采购单 {named}，不能计入其他单'
                elif refs and options and (order, line) not in options:
                    if not (named and len(options) == 1 and line and len(high) == 1
                            and order is options[0][0] and _different(block, options[0][1])
                            and different_goods.get(bid) == options[0][1]['line_id']):
                        reason = '所选采购明细与来源引用不一致'
                elif refs and not options and any(keys(l) for l in order['lines']) and (not line or keys(line)):
                    if not (named and line and len(high) == 1):
                        reason = '采购明细的来源引用不同'
                if reason:
                    break
                if line and refs and (keys(line) or options) and not refs & keys(line):
                    actual = '写的是 ' + '、'.join(keys(line)) if keys(line) else '没有标明来源编号'
                    notices['来源编号不符，已按指定采购单的货品计入'].append((block,
                        f'{"、".join(refs)}，采购单 {named} 的 {_at(line)} {actual}'))
                elif line and bool(block.get('pi_refs')) != bool(line.get('pi_refs')):
                    source = block if refs else line
                    if len(keys(source)) == 1:
                        supplements.append((block, line, m, source))
            if options and not high and not reason:
                reason = '来源引用相同，但未能确认货品及归属'
            if not reason:
                continue
            compared = options or [(by_order[m['purchase_order_no']], l) for m in matches
                                    for l in by_order[m['purchase_order_no']]['lines'] if l['line_id'] == m['purchase_order_line_id']]
            details = [f'{orders.printed_no(o["purchase_order_no"])}（{_at(l)}，{"、".join(l.get("pi_refs", ()))} {l.get("item_no") or l.get("description")}）'
                       for o, l in compared]
            later = [orders.printed_no(o['purchase_order_no']) for o, _ in options
                     if prior and o['purchase_order_no'] in changed_pos and bid in prior]
            reason = (f'{"、".join(sorted(refs))} {block.get("item_no") or block.get("description")} {block.get("quantity")}，'
                      + (f'新导入采购单 {"、".join(later)} 后，' if later else '') + reason
                      + ('：' + '、'.join(details) if details else '') + '，暂未计入')
            raw['matches'] = [m for m in raw['matches'] if m['shipment_block_id'] != bid]
            possible = [o for o, _ in options] or [by_order[m['purchase_order_no']] for m in matches]
            for order in possible:
                if not named or orders.names_purchase_order(named, order):
                    orders._suggest(raw, block, shipment, order['purchase_order_no'], reason)
            notices['来源引用和采购归属待核对'].append((block, reason))
    return notices, supplements


def report(notices, supplements, normalized, data, prior_state, affected):
    accepted = {(m['shipment_block_id'], m['purchase_order_line_id']) for m in normalized['matches'] if m['confidence'] == 'high'}
    retained = {bid: entry for bid, entry in (prior_state or {}).get('supplemented_pi_refs', {}).items()
                if (bid, entry['line_id']) in accepted and entry['invoice_no'] not in affected}
    if retained:
        data['state']['supplemented_pi_refs'] = retained
    for block, line, match, source in supplements:
        if (block['block_id'], line['line_id']) not in accepted:
            continue
        ref = next(iter(keys(source)))
        data['state'].setdefault('supplemented_pi_refs', {})[block['block_id']] = {
            'reference': ref, 'source_refs': source['source_refs'], 'purchase_order_no': match['purchase_order_no'],
            'invoice_no': match['invoice_no'], 'line_id': line['line_id']}
        notices['已补充来源编号'].append((block, f'与{_at(line)}对应，{ref} 补自{_at(source)}'))
    for title, entries in notices.items():
        ids = [b['block_id'] for b, _ in entries]
        general = title == '已补充来源编号'
        if title == '来源引用和采购归属待核对':
            data['unresolved'] = [u for u in data['unresolved'] if not (u['source_ref'] in ids and u.get('scope') == 'block'
                                  and u['reason'] in {text for _, text in entries})]
        action = ('仅补入本次对应记录，原件未改动。' if general else
                  orders.SHARE_ACTION if any('分清各自数量' in text for _, text in entries) else
                  '请核对出货单据和采购单上的来源编号及货品，更正后重新处理。')
        data['unresolved'].append(dict(scope='block', source_ref=ids[0], related_blocks=ids,
            notice_level='general' if general else 'important', notice_category='identity', notice_title=title,
            reason='；'.join(f'{_at(b)}：{text}' for b, text in entries), suggested_action=action))
