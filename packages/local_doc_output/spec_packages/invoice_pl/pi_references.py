"""规格 §4.1、§4.2：核对模型指出的来源列，区分商品编号和原件位置。"""
from collections import defaultdict
import json
import re

from .semantic_data import _cells_on_row, identity, issue, number, rows, text


REPEATED = "（编号重复）"


def _value(fact):
    if not fact:
        return None
    if fact.value_type == "STRING":
        return json.loads(fact.value_text).strip()
    try:
        return format(fact.numeric_value(), 'f')
    except ValueError:
        return None


def _read(cell, owner):
    """只读经模型指认并已核实表头的本行格；旧位置写法不是编号。"""
    result = []
    for part in (cell or '').splitlines():
        part = part.strip()
        if not part:
            continue
        pi, sep, serial = part.removesuffix(REPEATED).rpartition('/')
        if not sep:
            pi = owner
        if re.fullmatch(r'[0-9]+', serial.strip()) and (n := number(serial, integer=True)) and pi and pi.strip():
            result.append((pi.strip(), n, part.endswith(REPEATED)))
        elif owner and (part == owner or re.fullmatch(re.escape(owner) + r'（原表第[0-9]+行）', part)):
            result.append((owner, None, False))
    return list(dict.fromkeys(result))


def _unique_quantity_column(lines, source_key, place, cells):
    """旧回答只有行位置时核对模型已给出的数量，不据此补数量。

    A035 第69行金额、箱数等也为0；其余54行实出数量逐行精确回读的列
    交集仅有一列。若无法唯一锁定，仍请模型指出数量格。
    """
    common = None
    for row in lines:
        if not isinstance(row, dict) or not (quantity := number(row.get('quantity'))):
            continue
        ref = identity(row.get(source_key))
        if ref and (ref.source_name, ref.worksheet_name) == place:
            matches = {coord.rstrip('0123456789') for coord, value in _cells_on_row(ref, cells) if value == quantity}
            common = matches if common is None else common & matches
            if not common:
                return None
    return next(iter(common)) if common and len(common) == 1 else None


def _reference_columns(value, sections, cells):
    """§4.1：先核对模型指出的表头，漏报或错指的行只用同文件同表唯一确认的列。"""
    confirmed = defaultdict(dict)
    for section, source_key in sections:
        part = value.get(section)
        if not isinstance(part, dict):
            continue
        for row in rows(part.get('lines')):
            if not isinstance(row, dict) or not (ref := identity(row.get(source_key))):
                continue
            header = text(row.get('ref_header'))
            reported = row.get('source_pi_line_no')
            if header and (match := re.fullmatch(r'([A-Z]+)[1-9][0-9]*', header)):
                fact = cells.get(ref.source_name, {}).get((ref.worksheet_name, header))
                title = _value(fact) or ''
                if re.sub(r'[.\s]', '', title).casefold() == 'refno':
                    confirmed[ref.source_name, ref.worksheet_name][header] = match[1]
                elif title:
                    # 旧表头下的斜杠数字仅是位置。错指其他列也不据此新增复核。
                    if title in {'PI单号', 'PI单号_来源出货PI行号', 'PI号及来源PI行号', 'PI号及来源备注'}:
                        reported = None
                    row.pop('source_pi_line_no', None)
            if reported:
                row['_pi_number_reported'] = True
    return confirmed


def bind(value, cells):
    """联合和分读均从原件回读，不把模型内部行号或 Excel 行号当编号。"""
    bound = []
    owners = defaultdict(set)
    sections = (('invoice', 'source_ref'), ('packing_list', 'source_pl_ref'))
    reference_columns = _reference_columns(value, sections, cells)
    for section, source_key in sections:
        part = value.get(section)
        if not isinstance(part, dict):
            continue
        columns = {}
        lines = rows(part.get('lines'))
        for row in lines:
            if not isinstance(row, dict):
                continue
            row.pop('_pi_refs', None)
            ref = identity(row.get(source_key))
            if not ref:
                if number(row.get('quantity')) == 0:
                    row['quantity'] = None
                continue
            sheet = ref.worksheet_name
            facts = cells.get(ref.source_name, {})
            if number(row.get('quantity')) == 0 or (row.get('_zero_needs_cell') and row.get('quantity') is None):
                sources = row.get('numeric_sources')
                coord = text(row.get('quantity_cell')) or (text(sources.get('quantity')) if isinstance(sources, dict) else None)
                if not coord:
                    place = (ref.source_name, sheet)
                    if place not in columns:
                        columns[place] = _unique_quantity_column(lines, source_key, place, cells)
                    if columns[place]:
                        coord = columns[place] + str(ref.physical_row)
                fact = facts.get((sheet, coord))
                try:
                    confirmed = fact and re.fullmatch(f'[A-Z]+{ref.physical_row}', coord) and fact.numeric_value() == 0
                except ValueError:
                    confirmed = False
                if confirmed:
                    row.pop('_zero_needs_cell', None)
                    row['quantity'] = 0
                else:
                    row['_zero_needs_cell'] = True
                    row['quantity'] = None
            headers = reference_columns[ref.source_name, sheet]
            column = headers.get(text(row.get('ref_header')))
            if not column:
                choices = set(headers.values())
                if len(choices) != 1:
                    continue
                column, = choices
            cell = _value(facts.get((sheet, column + str(ref.physical_row))))
            owner = text(row.get('pi_no'))
            if not owner and section == 'invoice' and len(rows(part.get('pi_numbers'))) == 1:
                owner = text(part['pi_numbers'][0])
            if not owner and section == 'invoice' and ',' not in str(part.get('pi_no')):
                owner = text(part.get('pi_no'))
            refs = _read(cell, owner)
            if refs:
                row['_pi_refs'] = refs
                bound.append(row)
                if section == 'invoice':
                    for pi, serial, _ in refs:
                        if serial:
                            owners[pi, serial].add(row['source_ref'])
                if len(refs) == 1:
                    row['pi_no'] = refs[0][0]
                    row['source_pi_line_no'] = refs[0][1]
    # 复核和变体题也不能用重号定行，同一原件行展开成多个组件只计一次。
    duplicate = {key for key, places in owners.items() if len(places) > 1}
    if duplicate:
        for item in bound:
            item['_pi_refs'] = [(pi, n, marked or (pi, n) in duplicate) for pi, n, marked in item['_pi_refs']]


def fixed_key(row):
    refs = row.get('_pi_refs') or []
    if len(refs) == 1 and refs[0][1] and not refs[0][2]:
        return tuple(refs[0][:2])
    return None


def _where(row):
    ref = identity(row.get('source_ref') or row.get('source_pl_ref'))
    return f'{ref.source_name}·{ref.worksheet_name}第{ref.physical_row}行' if ref else '原件位置未确定'


def _label(ref):
    pi, serial, repeated = ref
    return f'{pi}/{serial}' + (REPEATED if repeated else '') if serial else pi


def pi_label(row):
    """只格式化左列；右侧采购单号后的数字仍是箱单位置。"""
    refs = row.get('_pi_refs')
    if refs and (len(refs) > 1 or refs[0][1]):
        return '\n'.join(_label(r) for r in refs)
    pi = row.get('pi_no')
    if not pi:
        return None
    positions = row.get('source_pi_refs') or [row.get('source_ref') or row.get('source_pi_ref')]
    labels = dict.fromkeys(f'{pi}（原表第{ref.physical_row}行）' for pos in positions if (ref := identity(pos)))
    return '\n'.join(labels) or pi


def po_label(row, location=None):
    from .semantic_data import trace
    po, customer = row.get('po_no'), row.get('customer_po_no')
    purchase = trace(location, po)
    return '\n'.join(x for x in (f'PO:{purchase}' if po else purchase,
                                 f'客户PO:{customer}' if customer else None) if x) or None


def review_issues(value):
    """规格 §4.1：只将取值无法回读及明确冲突的关联交回原有局部复核。"""
    lines = rows(value.get('invoice', {}).get('lines'))
    items = {r.get('line_id'): r for r in lines if isinstance(r, dict) and r.get('line_id')}
    for section in ('invoice', 'packing_list'):
        for i, row in enumerate(rows(value.get(section, {}).get('lines'))):
            if not isinstance(row, dict):
                continue
            path = f'/{section}/lines/{i}/'
            source = row.get('_source_name')
            if row.get('_zero_needs_cell') and row.get('quantity') is None:
                yield issue(path+'quantity', '本行识别为 0，但尚未核实本次总数量格。请复核并同时返回 quantity 和 quantity_cell 两个补丁；空白、文字横杠不能写 0。', source=source)
            if row.get('source_pi_line_no') and not row.get('_pi_refs'):
                yield issue(path+'source_pi_line_no', '编号未能在所指 Ref. No. 列回读，请核对表头地址和本行原值，旧表头下的位置不当作编号。', source=source)
            if section != 'packing_list' or row.get('invoice_scope') == 'other' or number(row.get('quantity')) == 0:
                continue
            item = items.get(row.get('matched_invoice_line_id'))
            if item and (number(item.get('quantity')) == 0 or (fixed_key(row) and fixed_key(item) and fixed_key(row) != fixed_key(item))):
                yield issue(path+'matched_invoice_line_id', '对应到清零项或不同来源编号，请按完整 PI 号、固定编号和货品重新确认；仅清零项相符时给 zero_invoice_line_id，不得转配。', source=source)


def resolve(value):
    """在最终商品复核后、采购号回填前确定对应。只在本次副本上传递编号。"""
    invoice = [r for r in rows(value['invoice'].get('lines')) if isinstance(r, dict)]
    packing = [r for r in rows(value['packing_list'].get('lines')) if isinstance(r, dict)]
    by_id = {r['line_id']: r for r in invoice if text(r.get('line_id'))}
    indexed, linked = defaultdict(list), defaultdict(list)
    warnings, repeats, conflicts, zero, filled = [], [], [], [], []
    unverified = []
    for item in invoice:
        if key := fixed_key(item):
            indexed[key].append(item)
    for item in invoice + packing:
        if (item.get('source_pi_line_no') or item.get('_pi_number_reported')) and not item.get('_pi_refs'):
            unverified.append(_where(item))
        if any(r[2] for r in item.get('_pi_refs', [])):
            repeats.append(f'{_where(item)} {pi_label(item)}')
    for packed in packing:
        if packed.get('invoice_scope') == 'other':
            continue
        link = packed.get('matched_invoice_line_id')
        item = by_id.get(link) or by_id.get(packed.get('zero_invoice_line_id'))
        key = fixed_key(packed)
        choices = indexed.get(key, [])
        if number(packed.get('quantity')) == 0:
            packed['matched_invoice_line_id'] = None
            continue
        if key and len(choices) == 1:
            item = choices[0]
        if item and number(item.get('quantity')) == 0:
            if number(packed.get('quantity')):
                zero.append(f'{_where(item)} {pi_label(item) or ""} 数量为 0，{_where(packed)} 实装 {packed["quantity"]}')
            packed['matched_invoice_line_id'] = None
            packed['_reference_problem'] = True
        elif (len(packed.get('_pi_refs', [])) > 1 or packed.get('ref_item_conflict') is True
              or (item and (key or fixed_key(item)) and (
                  (key and fixed_key(item) and key != fixed_key(item))
                  or (packed.get('pi_no') and item.get('pi_no') and item['pi_no'] != packed['pi_no'])))):
            conflicts.append(f'{_where(packed)} {pi_label(packed) or ""}' + (f' 与 {_where(item)} {pi_label(item) or ""}' if item else ''))
            packed['matched_invoice_line_id'] = None
            packed['_reference_problem'] = True
        elif item and item.get('line_id'):
            packed['matched_invoice_line_id'] = item['line_id']
            linked[item['line_id']].append(packed)
    # 同一历史引用可拆托，但不能倒填给两条不同的原始 PI 商品。
    targets = defaultdict(set)
    for line_id, members in linked.items():
        for member in members:
            if key := fixed_key(member):
                targets[key].add(by_id[line_id].get('source_ref') or line_id)
    for line_id, members in linked.items():
        item = by_id[line_id]
        known = {key for m in members if (key := fixed_key(m))}
        if not fixed_key(item) and known and not any(r[2] for r in item.get('_pi_refs', [])):
            if len(known) != 1 or any(len(targets[k]) > 1 for k in known):
                conflicts.append('、'.join(_where(m) + ' ' + (pi_label(m) or '') for m in members))
                for m in members:
                    m['matched_invoice_line_id'] = None
                    m['_reference_problem'] = True
                continue
            source = next(m for m in members if fixed_key(m))
            item['_pi_refs'] = source['_pi_refs']
            item['pi_no'], item['source_pi_line_no'] = fixed_key(source)
            filled.append(f'{_where(item)} {pi_label(item)} 补自{_where(source)}')
        for member in members:
            if not fixed_key(member) and fixed_key(item) and not any(r[2] for r in member.get('_pi_refs', [])):
                filled.append(f'{_where(member)} {pi_label(item)} 补自{_where(item)}')
            if item.get('_pi_refs') and (not member.get('_pi_refs') or fixed_key(item) and not member['_pi_refs'][0][2]):
                member['_pi_refs'] = item['_pi_refs']
    for title, cases, action in (
        ('原表的固定编号未带出', unverified, '请核对所列行的 Ref. No. 列表头和编号。'),
        ('同一张 PI 内商品编号重复', repeats, '请核对原 PI 的商品编号；重复编号未用于对应。'),
        ('来源引用或货品不一致', conflicts, '请对照两份原件核对商品和引用，未自动换行或分摊数量。'),
        ('PI 写 0，箱单有货', zero, '请核对本次出货数量。发票保留 0，箱单保留实装数。'),
        ('已补入来源 PI 编号', filled, ''),
    ):
        if cases:
            warnings.append({**issue('/packing_list/source_pi_line_no', '；'.join(dict.fromkeys(cases)), review=False),
                             'title': title, 'suggestion': action, 'level': 'important' if action else 'general',
                             'kind': 'conflict' if action else 'info', 'status': 'uncertain' if action else 'info',
                             'category': 'identity'})
    return warnings
