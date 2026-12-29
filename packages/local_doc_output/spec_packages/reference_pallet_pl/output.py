"""把合并 PI 和各包装方案投到同一套版式；不重新计价、聚行或分配。"""
import re

from openpyxl.utils.cell import coordinate_from_string

from . import notice_adapter
from .baseline.semantic_data import decimal_text, identity, total
from .layouts import customer_workbooks as customer
from .layouts.invoice_workbook import write_invoice_workbook
from .layouts.packing_list_workbook import write_packing_list_workbook

ROLE_NAMES = {'preferred': '优先方案', 'fallback': '保底方案', 'alternative': '备选方案'}
LAYOUTS = {
    'standard': (write_invoice_workbook, write_packing_list_workbook),
    'B901': (customer.b901_invoice, customer.b901_packing),
    'E901': (customer.e901_invoice, customer.e901_packing),
}


def _description(*values):
    return '\n'.join(dict.fromkeys(str(v) for v in values if v not in (None, ''))) or None


def _product_description(description, specification, packaging=None, *, unit=None):
    for part in (specification, packaging):
        compact = ''.join((part or '').split())
        if not compact:
            continue
        # 忽略片段内部的空白，但保留原文两侧的字母、数字边界，避免 C=1 命中 C=15。
        pattern = r'\s*'.join(map(re.escape, compact))
        if not re.search(r'(?<![^\W_])' + pattern + r'(?![^\W_])', description or '', re.IGNORECASE):
            description = _description(description, part)
    return _description(description, unit)


def source_aliases(identities, scope):
    if scope != 'same_factory':
        return {}
    names = [i['source_name'] for i in identities if i['material_id'] != 'shipping_pi']
    return {name: f'参考资料{index}' for index, name in enumerate(names, 1)}


def scope_notes(aliases):
    scope = '跨客户，只按同工厂' if aliases else '同客户、同工厂'
    return [f'查找范围：{scope}。历史 PL 未写客户时按本批客户使用。',
            *(f'{alias}：{source}' for source, alias in aliases.items())]


def adoption_notes(plan, prefix=''):
    aliases = plan.get('source_aliases', {})
    used = {}
    for kind, records in [('箱', plan['lines']), ('托', plan['groups'])]:
        for record in records:
            for origin in record.get('origins', ()):
                if origin['date'] != record['updated_on']:
                    continue
                name = aliases.get(origin['source'], origin['source'])
                customer = origin['customer'] or '未注明客户'
                key = f"{kind}采用 {name} / {origin['sheet']}，{origin['date'] or '无日期'}，{customer}"
                rows = used.setdefault(key, {})
                if aliases:
                    for line in record.get('lines', [record]):
                        ref = identity(line.get('source_ref'))
                        location = f'{ref.worksheet_name} 第{ref.physical_row}行' if ref else line.get('item')
                        rows[f"{line.get('pi_no') or ''} {location}"] = None
    return [prefix + key + ('：' + '、'.join(rows) if aliases else '') for key, rows in used.items()]


def _locations(refs, aliases=None):
    rows = {}
    for ref in refs:
        key = (aliases[ref['source']], '') if aliases else (ref['source'], ref['sheet'])
        rows.setdefault(key, set()).add(coordinate_from_string(ref['cell'])[1])
    return _description(*(f"{name}{' / ' + sheet if sheet else ''} / 第 {', '.join(map(str, sorted(indices)))} 行"
                          for (name, sheet), indices in rows.items()))


def _source(item, original, aliases=None):
    refs = original.get('_pi_refs') or [(item.get('pi_no'), item.get('source_pi_line_no'))]
    duplicates = original.get('_duplicate_refs') or ()
    left = _description(*(f'{pi}/{serial}' + ('（编号重复）' if (pi, serial) in duplicates else '')
                          if pi and serial else pi for pi, serial in refs))

    def factory(label, field, packed):
        if original.get(field):
            return label, original[field]
        return label + '（取自历史包装）', item.get(packed)

    right = _description(*(f'{label}：{value}' for label, value in (
        ('客户PO', original.get('customer_po_no')), ('采购PO', original.get('po_no')),
        factory('工厂代码', 'factory_code', 'factory'), factory('工厂简称', 'factory_short_name', 'factory_short_name'),
        ('来源箱单行', _locations(item.get('refs', ()), aliases)),
    ) if value))
    return dict(pi_trace=left, po_trace=right)


def _common(invoice):
    return dict(invoice, invoice_no=None, notes=['公共信息整体采用 ' + invoice['header_source']],
                main_mark_lines=(invoice.get('main_mark') or '').splitlines(),
                side_mark_lines=(invoice.get('side_mark') or '').splitlines())


def write_pi(path, invoice, images, warnings, day, render, notes=()):
    data = _common(invoice)
    data['notes'].extend(notes)
    data['notes'].extend(notice_adapter.pi_file_notes(warnings))
    data['lines'] = []
    for line in invoice['lines']:
        item = dict(line, **_source(line, line), image=images.get(line['line_id']))
        item['description'] = _product_description(
            line.get('description'), line.get('specification'), line.get('packaging_method'),
            unit=line.get('quantity_unit') if len(invoice['quantity_totals']) > 1 else None)
        if not line.get('pricing_anchor', True):
            item['amount'] = None
            if line.get('shared_unit_price', True):
                item['unit_price'] = None
        data['lines'].append(item)
    render(data, path, day)


def _size(values):
    if values:
        return dict(zip(('length', 'width', 'height'), map(decimal_text, values), strict=True))


def _plan_notes(plan, mode, identities):
    notes = ['包装依据：' + ('客户产品包装基础表' if mode == 'master' else '本批历史 PL'),
             '包装参考文件：' + '、'.join(i['source_name'] for i in identities if i.get('material_id') != 'shipping_pi'),
             '本方案合计：占用材积=历史托组外廓＋未打托纸箱；托内箱材积不重复累计。',
             '各行保留纸箱重量；仅有整托重量时合并写一次，已含托的毛重不再加托重。']
    notes.extend(scope_notes(plan.get('source_aliases', {})))
    notes.extend(adoption_notes(plan))
    totals = plan['totals']
    for label, key in (('总箱数', 'cartons'), ('完整净重 kg', 'net'), ('完整含托毛重 kg', 'gross'), ('完整占用材积 m³', 'cbm')):
        if totals[key] is None:
            known = totals.get('known_' + key)
            subtotal = decimal_text(known, 3 if key == 'cbm' else 2)
            notes.append(label + '：存在未知项，完整合计留空' + (f'；已知部分小计（非整批总值）{subtotal}' if subtotal is not None else ''))
    if totals['pallets'] == 0:
        notes.append('本方案仅按纸箱预估，材积和重量未包含托盘。')
    notes.extend(['未打托表示本次预估计量状态，不保证实际出货一定不打托。各方案互为替代，不能相加。',
                  '共同可比较范围内余箱：' + ('尚无可比较范围' if plan['comparison_cartons'] is None else str(plan['comparison_cartons']))
                  + '；本方案完整余箱：' + ('未知' if plan['remaining_cartons'] is None else str(plan['remaining_cartons'])),
                  '优先方案先用最新包装和托组合，日期相同或都无日期时在本次比较范围内选余箱最少的排法。'])
    for group in plan['groups']:
        notes.append('历史组合 ' + ', '.join(map(str, group['source_ids'])) + f"；原 {group['pallet_count']} 托，原样复用 {group['repeats']} 次。")
        if group['source_gross'] is not None:
            basis = {True: '已含托', False: '未含托', None: '是否含托待核'}[group['gross_includes_pallet']]
            notes.append(f"原托毛重及是否含托：{group['source_gross']:f} / {basis}")
        if group.get('refs'):
            notes.append(_locations(group['refs']))
    notes.extend(notice_adapter.plan_file_notes(plan))
    return notes


def write_pl(path, invoice, plan, mode, identities, day, render, raw_invoice, images, label):
    data = _common(invoice)
    data['notes'].extend(_plan_notes(plan, mode, identities))
    data['subtitle'] = '预估，供客户确认 — ' + label
    originals = {line['line_id']: line for line in raw_invoice['lines']}
    groups = {g['group_id']: g for g in plan['groups']}
    units = {line.get('unit') for line in plan['lines']}
    data['unit'] = next(iter(units)) if len(units) == 1 else None
    data['lines'], data['pallet_groups'] = [], []
    tares = []
    for index, line in enumerate(plan['lines']):
        group = groups.get(line['group_id'])
        group_id = line['group_id'] if group else f'loose-{index}'
        original = originals[line['line_id']]
        description = _product_description(line.get('description'), line.get('specification'),
                                           unit=line.get('unit') if len(units) > 1 else None)
        data['lines'].append(dict(line, **_source(line, original, plan.get('source_aliases')), pallet_group_id=group_id,
                                  item_no=line['item'], description=description, customer_po_no=original.get('customer_po_no'),
                                  image=images.get(line['line_id']), carton_size_cm=_size(line['carton_size']),
                                  net_weight=line['net'], gross_weight=line['gross']))
        if group and index and plan['lines'][index - 1]['group_id'] == group_id:
            continue
        block = dict(pallet_group_id=group_id, pallet_no=None, crate_pallets=None, pallet_size_cm=None,
                     cbm_basis='carton_dimensions', cbm_unrounded=line.get('cbm'))
        if group:
            block.update(pallet_no=group['pallet_no'], crate_pallets=group['count'], pallet_size_cm=_size(group['size']),
                         cbm_basis='pallet_dimensions', cbm_unrounded=group['cbm'])
            for key in ('net', 'gross'):
                if group[key] is not None and all(member[key] is None for member in group['lines']):
                    block[key] = group[key]
            if 'gross' not in block:
                tares.append(group['tare'])
        data['pallet_groups'].append(block)
    totals = plan['totals']
    data.update(pallet_tare_weight=total(tares) if tares else None, has_tare=bool(tares),
                total_cartons=totals['cartons'], total_pallets=totals['pallets'], total_cbm=totals['cbm'],
                total_quantity=total(line['quantity'] for line in plan['lines']) if data['unit'] else None,
                total_net_weight=totals['net'], total_gross_weight=totals['gross'])
    render(data, path, day)
