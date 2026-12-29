"""Bounded reuse of complete historical units. No geometric packing search.

All identifiers/associations are source-owned semantic facts. This module only
uses exact quantities, never reads a source file, and never invokes a model.
"""
from collections import Counter, defaultdict
from copy import deepcopy
from decimal import Decimal, InvalidOperation, localcontext
import hashlib
import json
import random

CANDIDATE_BUDGET = 128
VARIANT_BUDGET = 16


class ReferenceFailure(ValueError):
    def __init__(self, code, issues):
        self.code, self.issues = code, list(issues)
        super().__init__(code)


def fail(reason, target=None, code='REFERENCE_DATA_INSUFFICIENT'):
    raise ReferenceFailure(code, [{**(target or {}), 'reason': reason}])


def dec(value, *, positive=False):
    if value is None or isinstance(value, bool):
        raise ValueError('missing finite number')
    try:
        result = Decimal(str(value))
    except (InvalidOperation, TypeError, ValueError):
        raise ValueError('invalid decimal') from None
    if not result.is_finite() or abs(result.adjusted()) > 100 or len(result.as_tuple().digits) > 100:
        raise ValueError('number outside supported precision')
    if positive and result <= 0:
        raise ValueError('positive number required')
    return result


def integer(value, *, positive=False):
    result = dec(value, positive=positive)
    if result != result.to_integral_value():
        raise ValueError('integer required')
    return int(result)


def optional(value, *, positive=False):
    try:
        result = dec(value, positive=positive)
        return result if result >= 0 else None
    except ValueError:
        return None


def dimensions(values):
    if not isinstance(values, (list, tuple)) or len(values) != 3:
        return None
    result = [optional(v, positive=True) for v in values]
    return result if all(v is not None for v in result) else None


def complete_sum(values):
    values = list(values)
    return None if any(v is None for v in values) else sum(values, Decimal(0))


def mul(a, b):
    return None if a is None or b is None else a * b


def signature(value):
    def numeric(v):
        if isinstance(v, Decimal):
            return format(v.normalize(), 'f') if v else '0'
        raise TypeError(type(v).__name__)
    return json.dumps(value, sort_keys=True, ensure_ascii=False, separators=(',', ':'), default=numeric)


def _business_key(value, *, include_description=True):
    business = {k: value.get(k) for k in (
        'customer', 'factory', 'item', 'description', 'specification', 'packaging',
        'unit', 'pcs', 'size', 'net', 'gross', 'cbm', 'is_tail')}
    if not include_description:
        business.pop('description')
    return signature(business)


def _joined_refs(left, right):
    result = deepcopy(list(left or []))
    for ref in right or []:
        if ref not in result:
            result.append(deepcopy(ref))
    return result


def _merge_sources(kept, other):
    kept['refs'] = _joined_refs(kept.get('refs'), other.get('refs'))
    kept['origins'] = _joined_refs(kept.get('origins'), other.get('origins'))
    kept['updated_on'] = max(kept.get('updated_on', ''), other.get('updated_on', ''))


def normalize_observations(observations, historical_pallets=(), rules=None, *, targets=(), cross=False):
    packs, keys, aliases = [], {}, {}
    applicable = defaultdict(list)
    for target in targets:
        for pid in (*target.get('observation_ids', ()), target.get('tail_observation_id')):
            if pid:
                applicable[pid].append(target['line_id'])
    for original in observations:
        record = deepcopy(original)
        for field in ('pcs', 'net', 'gross', 'cbm'):
            record[field] = optional(record.get(field), positive=field == 'pcs')
        record['size'] = dimensions(record.get('size'))
        # 仅合并模型确认适用于同一批 PI 行的来源，未选观察不能改变日期。
        lines = tuple(applicable[record['id']])
        identity = record
        if cross and lines:
            identity = dict(record, customer=None, item=None, description=None)
        key = lines, _business_key(identity)
        if key in keys:
            kept = keys[key]
            _merge_sources(kept, record)
            aliases[record['id']] = kept['id']
        else:
            keys[key] = record
            packs.append(record)
            aliases[record['id']] = record['id']
    histories = deepcopy([h for h in historical_pallets if not targets or all(
        part.get('pack') in applicable for part in h.get('parts', []))])
    for history in histories:
        for part in history.get('parts', []):
            part['pack'] = aliases.get(part.get('pack'), part.get('pack'))
    return packs, histories, deepcopy(rules or {}), aliases


def input_mode(material_ids):
    ids = set(material_ids)
    selected = ids & {'historical_packing_lists', 'customer_packing_master'}
    if 'shipping_pi' not in ids or len(selected) != 1 or 'factory_packing_lists' in ids:
        fail('本次只接受出货 PI 与一种已选历史包装依据。', code='REFERENCE_INPUT_COMBINATION')
    return 'master' if 'customer_packing_master' in selected else 'history'


def _volume(record, count, warnings):
    size = dimensions(record.get('size'))
    direct = optional(record.get('cbm'))
    calculated = size[0] * size[1] * size[2] * count / Decimal(1000000) if size else None
    if calculated is not None and direct is not None and calculated != direct:
        scope = '原完整历史组' if 'pallet_count' in record else '单箱'
        warnings.append({'reason': (f'{scope}：来源直接材积 {direct:f} m³，尺寸计算材积 {calculated:f} m³，'
                                   f'差额（来源－尺寸）{direct-calculated:f} m³；本次采用有据尺寸计算值。'),
                         'record_id': record.get('id'), 'source_cbm': direct,
                         'calculated_cbm': calculated, 'refs': record.get('refs', [])})
    return calculated if calculated is not None else direct


def _patterns(histories, packs, warnings, cross=False):
    result, equivalent = [], {}
    for h in histories:
        try:
            if h.get('complete') is not True:
                raise ValueError('历史组合完整性未确认')
            count = integer(h.get('pallet_count'), positive=True)
            parts = Counter()
            for part in h.get('parts', []):
                pid = part.get('pack')
                if pid not in packs or packs[pid].get('pcs') is None:
                    raise ValueError('历史成员缺少可信单箱装量')
                if packs[pid].get('is_tail'):
                    raise ValueError('尾箱观察不能当作标准整箱成员')
                parts[pid] += integer(part.get('cartons'), positive=True)
            if not parts:
                raise ValueError('历史组没有完整成员')
            factories = {packs[p].get('factory') for p in parts}
            customers = {packs[p].get('customer') for p in parts if packs[p].get('customer')}
            if None in factories or '' in factories or len(factories) != 1:
                raise ValueError('成员同厂关系未明确，不引用此托组')
            if not cross and len(customers) > 1:
                raise ValueError('同一托内货物对应的客户不一致，本次未采用该托')
            record = {**deepcopy(h), 'parts': dict(parts), 'pallet_count': count,
                      'size': dimensions(h.get('size')),
                      'net': optional(h.get('net')), 'gross': optional(h.get('gross')),
                      'tare': optional(h.get('tare')), 'cbm': optional(h.get('cbm'))}
            record['cbm'] = _volume(record, count, warnings)
            # Distinct model/specification members, not prose grouping or source IDs.
            products = {(packs[p].get('item'), packs[p].get('specification'), packs[p].get('description')) for p in parts}
            record['single_model'] = len(products) == 1 and all(item for item, _, _ in products)
            business = {k: record.get(k) for k in ('pallet_count', 'size', 'net', 'gross', 'tare', 'cbm', 'gross_includes_pallet')}
            business['parts'] = sorted((_business_key(packs[p]), n) for p, n in parts.items())
            record['signature'] = signature(business)
            if record['signature'] in equivalent:
                old = equivalent[record['signature']]
                _merge_sources(old, record)
                old['source_ids'] = list(dict.fromkeys(old['source_ids'] + [h.get('id')]))
            else:
                record['source_ids'] = [h.get('id')]
                equivalent[record['signature']] = record
                result.append(record)
        except (ValueError, TypeError, KeyError) as exc:
            warnings.append({'type': 'inapplicable_pallet', 'reason': str(exc), 'record_id': h.get('id'), 'refs': h.get('refs', [])})
    return sorted(result, key=lambda r: r['signature'])


def _line(target, pack, cartons, quantity, *, state, group_id=None):
    result = {k: deepcopy(target.get(k)) for k in (
        'line_id', 'pi_no', 'po_no', 'source_pi_line_no', 'source_ref', 'source_name',
        'item', 'description_group', 'description', 'specification', 'unit', 'factory', 'factory_short_name')}
    result.update(state=state, group_id=group_id, quantity=quantity, cartons=cartons,
                  pack_id=pack.get('id') if pack else None, carton_size=pack.get('size') if pack else None,
                  pcs_per_carton=pack.get('pcs') if pack else None,
                  net=mul(pack.get('net'), cartons) if pack else None,
                  gross=mul(pack.get('gross'), cartons) if pack else None,
                  refs=deepcopy(pack.get('refs', [])) if pack else [],
                  origins=pack.get('origins', []) if pack else [], updated_on=pack.get('updated_on', '') if pack else '')
    if pack:
        result['factory'] = target.get('factory') or pack.get('factory')
        result['factory_short_name'] = target.get('factory_short_name') or pack.get('factory_short_name')
    return result


def _allocation_key(row, packs):
    pack = packs.get(row['pack_id'])
    return signature({'line_id':row['line_id'], 'quantity':row['quantity'],
                      'cartons':row['cartons'], 'state':row['state'],
                      'packing':_business_key(pack,include_description=False) if pack else None})


def _group_key(group, packs):
    value = {k:group.get(k) for k in ('pallet_count','repeats','count','size','net','gross',
                                     'source_gross','gross_includes_pallet','cargo_gross','tare','cbm')}
    value['allocation'] = sorted(_allocation_key(row,packs) for row in group['lines'])
    return signature(value)


def _merge_candidate_sources(kept, other, packs):
    references = {}
    for row in other['lines']:
        key = _allocation_key(row,packs)
        references[key] = _joined_refs(references.get(key),row.get('refs'))
    for row in kept['lines']:
        row['refs'] = _joined_refs(row.get('refs'),references[_allocation_key(row,packs)])
    groups = {_group_key(group,packs):group for group in kept['groups']}
    for group in other['groups']:
        match = groups[_group_key(group,packs)]
        match['refs'] = _joined_refs(match.get('refs'),group.get('refs'))
        match['source_ids'] = list(dict.fromkeys(match['source_ids']+group['source_ids']))


def _candidate(targets, assigned, packs, patterns, cross=False):
    slots, pool, warnings = [], Counter(), []
    for target, pid in zip(targets, assigned):
        pack = packs.get(pid)
        quantity = optional(target.get('quantity'))
        pcs = pack.get('pcs') if pack else None
        boxes = int(quantity // pcs) if quantity is not None and pcs else 0
        tail = quantity - boxes * pcs if quantity is not None and pcs else quantity
        slots.append({'target': target, 'pack': pack, 'left': boxes, 'tail': tail, 'quantity': quantity})
        if pack:
            pool[pid] += boxes
    groups, lines = [], []
    number = 1
    for pattern in patterns:
        repeats = min((pool[p] // n for p, n in pattern['parts'].items()), default=0)
        if not repeats:
            continue
        count = pattern['pallet_count'] * repeats
        gid = 'group-' + str(len(groups) + 1)
        group_lines = []
        for pid, n in pattern['parts'].items():
            need = n * repeats
            pool[pid] -= need
            for slot in slots:
                if not need:
                    break
                if not slot['pack'] or slot['pack']['id'] != pid or not slot['left']:
                    continue
                take = min(need, slot['left'])
                slot['left'] -= take
                need -= take
                group_lines.append(_line(slot['target'], slot['pack'], take,
                    take * slot['pack']['pcs'], state='historical_pallet', group_id=gid))
            if need:
                raise ValueError('historical allocation exceeded source inventory')
        cargo = complete_sum(row['gross'] for row in group_lines)
        independent_net = complete_sum(row['net'] for row in group_lines)
        weight_refs = _joined_refs(pattern.get('refs'),[ref for row in group_lines for ref in row.get('refs',[])])
        net = mul(pattern.get('net'), repeats)
        if net is None:
            net = independent_net
        elif independent_net is not None and independent_net != net:
            warnings.append({'record_id':pattern.get('id'), 'source_net':net, 'carton_net':independent_net,
                             'refs':weight_refs,
                             'reason':(f'本方案复用 {repeats} 次：来源整组净重 {net:f} kg，独立纸箱净重计算值 {independent_net:f} kg，'
                                       f'差额（来源－计算）{net-independent_net:f} kg；方案合计采用来源整组净重，分项保留。')})
        source_gross = mul(pattern.get('gross'), repeats)
        tare = mul(pattern.get('tare'), repeats)
        basis = pattern.get('gross_includes_pallet')
        check_gross = cargo + tare if basis is True and cargo is not None and tare is not None else cargo if basis is False else None
        if source_gross is not None and check_gross is not None and source_gross != check_gross:
            warnings.append({'record_id':pattern.get('id'), 'source_gross':source_gross, 'carton_gross_on_same_basis':check_gross,
                             'refs':weight_refs,
                             'reason':(f'本方案复用 {repeats} 次：来源整组毛重 {source_gross:f} kg，按同一计算方式取得的纸箱毛重 {check_gross:f} kg，'
                                       f'差额（来源－计算）{source_gross-check_gross:f} kg；采用来源整组毛重，不均摊差额；'
                                       +('原值已含托，不再加托重。' if basis is True else '原值未含托，含托合计仍须另有可信托自重。'))})
        if basis is True and source_gross is not None:
            gross = source_gross
        else:
            if basis is False and source_gross is not None:
                cargo = source_gross
            gross = cargo + tare if cargo is not None and tare is not None else None
            if basis is None and gross is not None and source_gross is not None:
                warnings.append({'type':'unknown_gross_basis','record_id':pattern.get('id'),'refs':weight_refs,
                                 'reason':(f'本方案复用 {repeats} 次：含托毛重采用独立纸箱毛重 {cargo:f} kg 加明确托自重 {tare:f} kg，'
                                           f'计算值 {gross:f} kg；来源整组毛重 {source_gross:f} kg 是否含托盘重量待核，未采用。')})
        group = {**deepcopy(pattern), 'group_id': gid, 'repeats': repeats,
                 'count': count, 'pallet_no': str(number) if count == 1 else f'{number}-{number + count - 1}',
                 'cbm': mul(pattern['cbm'], repeats), 'net': net, 'source_gross': source_gross,
                 'gross': gross, 'cargo_gross': cargo, 'tare': tare,
                 'gross_basis': 'including_pallet' if gross is not None else 'unknown',
                 'lines': group_lines}
        number += count
        groups.append(group)
        lines.extend(group_lines)
    loose, remaining_by_line = [], {}
    for slot in slots:
        target, pack, left, tail = slot['target'], slot['pack'], slot['left'], slot['tail']
        line_id = target['line_id']
        remaining_by_line[line_id] = Decimal(left) if pack and pack.get('pcs') else None
        if left:
            row = _line(target, pack, left, left * pack['pcs'], state='cartons')
            row['cbm'] = mul(_volume(pack, 1, warnings), left)
            loose.append(row)
        if tail or slot['quantity'] is None or not pack or not pack.get('pcs'):
            tail_pack = packs.get(target.get('tail_observation_id'))
            valid_tail = (pack and tail is not None and tail_pack and tail_pack.get('is_tail') is True
                          and tail_pack.get('pcs') == tail and (cross or tail_pack.get('customer') == pack.get('customer'))
                          and tail_pack.get('factory') == pack.get('factory')
                          and (target.get('tail_identity_confirmed') is True or all(tail_pack.get(field) == pack.get(field)
                              for field in ('item','description','specification','packaging','unit'))))
            if valid_tail:
                row = _line(target, tail_pack, 1, tail, state='documented_tail_carton')
                row['cbm'] = _volume(tail_pack, 1, warnings)
                remaining_by_line[line_id] = Decimal(left) + 1
            else:
                row = _line(target, None, None, tail, state='unknown_carton')
                row['cbm'] = None
                remaining_by_line[line_id] = None
                warnings.append({'type': 'unknown_carton', 'line_id': line_id,
                                 'reason': '本行包装或尾箱依据不足；产品数量保留，未知包装值和受影响完整合计留空。'})
            loose.append(row)
    lines.extend(loose)
    cbms = [g['cbm'] for g in groups] + [r['cbm'] for r in loose]
    nets = [g['net'] for g in groups] + [r['net'] for r in loose]
    grosses = [g['gross'] for g in groups] + [r['gross'] for r in loose]
    totals = {key: complete_sum(values) for key, values in (
        ('cbm', cbms), ('net', nets), ('gross', grosses), ('cartons', [r['cartons'] for r in lines]))}
    totals.update(pallets=sum(g['count'] for g in groups),
                  known_cbm=sum((v for v in cbms if v is not None), Decimal(0)),
                  known_net=sum((v for v in nets if v is not None), Decimal(0)),
                  known_gross=sum((v for v in grosses if v is not None), Decimal(0)))
    candidate = {'groups': groups, 'lines': lines, 'loose': loose, 'totals': totals,
                 'remaining_by_line': remaining_by_line,
                 'remaining_cartons': complete_sum(remaining_by_line.values()), 'warnings': warnings}
    # Arrangement/labels/equivalent historical references do not create a new plan.
    candidate['signature'] = signature({
        'groups': sorted(_group_key(group,packs) for group in groups),
        'loose': sorted(_allocation_key(row,packs) for row in loose)})
    verify(candidate, targets)
    return candidate


def verify(candidate, targets=None):
    if targets is None:
        targets = candidate.get('targets', [])
    got = defaultdict(lambda: Decimal(0))
    unknown = Counter()
    ids = {t['line_id'] for t in targets}
    for row in candidate['lines']:
        if row['line_id'] not in ids:
            raise ValueError('output contains a non-PI line')
        if row['quantity'] is None:
            unknown[row['line_id']] += 1
        elif row['quantity'] < 0:
            raise ValueError('negative output quantity')
        else:
            got[row['line_id']] += row['quantity']
        if row['cartons'] is not None and row['pcs_per_carton'] is not None:
            if row['cartons'] < 0 or row['quantity'] != row['cartons'] * row['pcs_per_carton']:
                raise ValueError('source carton quantity conservation failed')
    for target in targets:
        q = optional(target.get('quantity'))
        if q is None:
            if unknown[target['line_id']] != 1 or got[target['line_id']] != 0:
                raise ValueError('unknown source quantity was altered')
        elif unknown[target['line_id']] or got[target['line_id']] != q:
            raise ValueError('per-source PI quantity conservation failed')
    for group in candidate['groups']:
        if any(r['group_id'] != group['group_id'] for r in group['lines']):
            raise ValueError('shared historical group was split')
        actual = Counter()
        for row in group['lines']:
            actual[row['pack_id']] += row['cartons']
        if dict(actual) != {pid: boxes * group['repeats'] for pid, boxes in group['parts'].items()}:
            raise ValueError('historical group composition changed')
        if group['count'] != group['pallet_count'] * group['repeats']:
            raise ValueError('historical original pallet count changed')
    return True


def _assignments(choices, budget, rng):
    assignments = [tuple(c[0] for c in choices)]
    # Uniform rotations keep coherent alternate packages across many PI rows.
    for offset in range(1, min(budget, max(map(len, choices)))):
        candidate = tuple(c[offset % len(c)] for c in choices)
        if candidate not in assignments:
            assignments.append(candidate)
    for _ in range(budget * 4):
        if len(assignments) >= budget:
            break
        candidate = tuple(rng.choice(c) for c in choices)
        if candidate not in assignments:
            assignments.append(candidate)
    return assignments


def plan_many(targets, observations, historical_pallets=(), rules=None, *, seed=0, packing_scope='same_customer',
              candidate_budget=CANDIDATE_BUDGET, variant_budget=VARIANT_BUDGET):
    """Finite maximal greedy portfolios, with an independently single-model fallback."""
    if type(candidate_budget) is not int or not 4 <= candidate_budget <= 1024:
        raise ValueError('candidate budget must be in 4..1024')
    if type(variant_budget) is not int or not 1 <= variant_budget <= candidate_budget // 2:
        raise ValueError('variant budget must fit candidate budget')
    with localcontext() as context:
        context.prec = 1000
        cross = packing_scope == 'same_factory'
        targets = deepcopy([t for t in targets if optional(t.get('quantity')) != 0])
        if not targets or len({t.get('line_id') for t in targets}) != len(targets) or any(not t.get('line_id') for t in targets):
            fail('出货 PI 明细标识缺失或重复。', code='REFERENCE_FACT_EXTRACTION_FAILED')
        packs, histories, _, aliases = normalize_observations(observations, historical_pallets, rules, targets=targets, cross=cross)
        by_id = {p['id']: p for p in packs}
        choices = []
        for t in targets:
            selected = sorted({aliases.get(i, i) for i in t.get('observation_ids', [])
                               if aliases.get(i, i) in by_id and not by_id[aliases.get(i, i)].get('is_tail')},
                              key=lambda i: _business_key(by_id[i]))
            choices.append(selected or [None])
            t['tail_observation_id'] = aliases.get(t.get('tail_observation_id'), t.get('tail_observation_id'))
        rng = random.Random(seed)
        def day(record):
            return record.get('updated_on', '')
        latest = []
        undated = False
        for ids in choices:
            newest = max(day(by_id.get(i, {})) for i in ids)
            latest.append([i for i in ids if day(by_id.get(i, {})) == newest])
            undated |= len(ids) > 1 and not newest
        warnings = []
        patterns = _patterns(histories, by_id, warnings, cross)
        dates_by_pack = defaultdict(list)
        for pattern in patterns:
            for pid in pattern['parts']:
                dates_by_pack[pid].append(day(pattern))
        undated |= any(len(days) > 1 and not any(days) for days in dates_by_pack.values())
        dated_orders = any(len(set(days)) > 1 for days in dates_by_pack.values())
        assignments = _assignments(choices, variant_budget, rng)
        if latest != choices:
            priority = _assignments(latest, max(1, variant_budget // 2), rng)
            assignments = list(dict.fromkeys(priority + assignments))[:variant_budget]
        candidates, preferred_keys, fallbacks = {}, set(), set()
        attempted = 0
        rounds = max(2, candidate_budget // len(assignments))
        for assigned in assignments:
            single = [p for p in patterns if p['single_model']]
            orders = [sorted(single, key=lambda p: (-sum(p['parts'].values()), p['signature'])),
                      sorted(patterns, key=lambda p: (-sum(p['parts'].values()), p['signature']))]
            if rounds > 2:
                orders.append(sorted(single, key=lambda p: (sum(p['parts'].values()), p['signature'])))
            if rounds > 3:
                orders.append(sorted(patterns, key=lambda p: (sum(p['parts'].values()), p['signature'])))
            for _ in range(rounds - len(orders)):
                order = list(patterns)
                rng.shuffle(order)
                orders.append(order)
            eligible = all(pid in ids for pid, ids in zip(assigned, latest))
            if eligible and dated_orders:
                # 先为保底、优先各保留一路，稳定排序保留同日原顺序；余下预算仍试旧排法。
                dated = [sorted(order, key=day, reverse=True) for order in orders]
                orders = (dated[:2] + orders[:2] + [o for pair in zip(dated[2:], orders[2:]) for o in pair])[:rounds]
            seen_orders = set()
            for order in orders:
                key = tuple(p['signature'] for p in order)
                if key in seen_orders:
                    continue
                seen_orders.add(key)
                if attempted >= candidate_budget:
                    break
                value = _candidate(targets, assigned, by_id, order, cross)
                attempted += 1
                if value['signature'] in candidates:
                    _merge_candidate_sources(candidates[value['signature']],value,by_id)
                else:
                    candidates[value['signature']] = value
                if eligible and (not dated_orders or order == sorted(order, key=day, reverse=True)):
                    preferred_keys.add(value['signature'])
                    if all(p['single_model'] for p in order):
                        fallbacks.add(value['signature'])
        values = list(candidates.values())
        comparable = set.intersection(*({k for k, v in p['remaining_by_line'].items() if v is not None} for p in values))
        unknown = sorted({t['line_id'] for t in targets} - comparable)
        def rank(p):
            return (sum((p['remaining_by_line'][i] for i in comparable), Decimal(0)),
                    sum(v is None for v in p['remaining_by_line'].values()), p['signature'])
        preferred = min((candidates[key] for key in preferred_keys), key=rank)
        fallback = min((candidates[key] for key in fallbacks), key=rank)
        selected = [preferred]
        preferred['roles'] = ['preferred']
        if fallback['signature'] == preferred['signature']:
            preferred['roles'].append('fallback')
        else:
            fallback['roles'] = ['fallback']
            selected.append(fallback)
        remaining = sorted((p for p in values if p['signature'] not in {v['signature'] for v in selected}), key=lambda p: p['signature'])
        rng.shuffle(remaining)
        if remaining:
            fewest = min(remaining, key=rank)
            if rank(fewest)[0] < rank(preferred)[0]:
                remaining.remove(fewest)
                remaining.insert(0, fewest)
        for value in remaining[:3-len(selected)]:
            value['roles'] = ['alternative']
            selected.append(value)
        diagnostics = {'algorithm': 'complete-history-bounded-reuse:v1', 'seed': str(seed),
                       'undated_variants': undated, 'packing_scope': packing_scope,
                       'candidate_budget': candidate_budget, 'variant_budget': variant_budget,
                       'attempted_candidates': attempted, 'distinct_candidates': len(values),
                       'variant_assignments': len(assignments),
                       'tie_rule': 'common-known-remaining-cartons; fewer-unknown-lines; canonical-business-signature',
                       'comparison_line_ids': sorted(comparable), 'noncomparable_line_ids': unknown,
                       'scope': 'finite comparable candidates; not a global optimum',
                       'warnings': warnings}
        for value in selected:
            value['comparison_cartons'] = rank(value)[0] if comparable else None
            value['targets'] = deepcopy(targets)
            value['warnings'] = deepcopy(warnings) + value['warnings']
            if unknown:
                value['warnings'].append({'reason': '部分来源的余箱数不能确定；优先比较仅覆盖共同已知范围，不代表全批绝对最少。', 'line_ids': unknown})
        return {'plans': selected, 'diagnostics': diagnostics, 'observations': packs}


def plan(targets, observations, historical_pallets=(), rules=None):
    """Compatibility helper for callers requiring the preferred complete plan."""
    return plan_many(targets, observations, historical_pallets, rules)['plans'][0]
