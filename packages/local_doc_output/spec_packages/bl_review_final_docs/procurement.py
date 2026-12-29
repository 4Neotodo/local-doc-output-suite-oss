"""场景四逐行采购引用。匹配规则承自 preship_pl/matching.py，
公开候选来源记录；本包独立安装，只复用所需判定。
"""
from collections import defaultdict
from dataclasses import dataclass
import re
from .source_refs import identity, references, shipment_quantity

from openpyxl.utils.cell import coordinate_from_string
from .exchange_sources import declared_source_rows, different_goods_rows, row_fact_cell

KEYS = ('pi_number', 'po_number', 'factory', 'factory_code', 'source_reference', 'description_block')
_BATCH_NUMBER = re.compile(r'\s*[-－–]\s*\d{1,2}\s*$')
FALLBACK_PO_NOTE = '本行没有PO引用，按型号兜底对应采购单，未经引用确认'
LABELS = dict(pi_number='PI号', po_number='采购PO号', factory='工厂简称', factory_code='工厂代号',
              source_reference='来源引用', description_block='描述组块')
LINE_SUFFIX = re.compile(r'(?<=[^/\s])\s*/\s*\d{1,4}$')


@dataclass
class BoundRow:
    id: str
    source: str
    sheet: str
    row: int
    role: str
    facts: dict
    errors: dict
    refs: object
    quantity: object
    model: str = ''

    @property
    def seek_by_ref(self):
        return bool(self.refs.fixed and self.quantity is not None and self.quantity > 0
                    and not self.facts['po_number'] and 'po_number' not in self.errors)


def _declared_references(fields):
    if 'source_reference' in fields:
        return fields['source_reference']
    references = []
    for name in ('pi_number', 'po_number'):
        identities = fields.get(name)
        for item in identities if isinstance(identities, list) else [identities]:
            if not isinstance(item, dict) or item.get('confirmed') is False:
                continue
            nested = item.get('source_reference')
            if isinstance(nested, dict):
                references.append(nested)
            elif isinstance(nested, list):
                references.extend(ref for ref in nested if isinstance(ref, dict))
    return references


def _bound_pl_purchase_reference(fields, doc, source, sheet, row, declarations):
    """Preserve a whole original cell when the model identified both roles in that cell."""
    if source.workbook is None or ('source_reference' in fields and fields['source_reference'] == []):
        return None
    purchase, line = fields.get('po_number'), fields.get('po_line')
    if not isinstance(purchase, dict) or not isinstance(line, dict):
        return None
    refs = [item.get('ref') for item in (purchase, line)]
    if any(not isinstance(ref, dict) or ref.get('sheet', sheet) != sheet or ref.get('cells')
           or ref.get('document_id', doc.get('id')) != doc.get('id') for ref in refs):
        return None
    if any(item.get('document_id', doc.get('id')) != doc.get('id') for item in (purchase, line)):
        return None
    cell = refs[0].get('cell')
    if not cell or refs[1].get('cell') != cell:
        return None
    for item in declarations:
        ref = item.get('ref') if isinstance(item, dict) else None
        if isinstance(ref, dict) and ref.get('sheet', sheet) == sheet and cell in (ref.get('cells') or [ref.get('cell')]):
            return None  # A more explicit declaration (including withdrawal) owns this position.
    try:
        if coordinate_from_string(cell)[1] != row:
            return None
        raw = source.workbook[sheet][cell].value
        if not isinstance(raw, str):
            return None
        number, location = source.field_value(purchase, sheet=sheet, label='采购PO号')
        identifier, _ = source.field_value(line, sheet=sheet, label='原PL采购引用标识')
    except (KeyError, TypeError, ValueError):
        return None
    if not number or not identifier or number == identifier:
        return None
    original = raw.strip()
    for left, right in ((number, identifier), (identifier, number)):
        if len(left) + len(right) < len(original) and original.startswith(left) and original.endswith(right):
            gap = original[len(left):-len(right)]
            if all(not char.isalnum() for char in gap):
                return raw, location
    return None


def ambiguous_purchase_reference(doc, raw, source, *, allow_unspecified=False):
    """A complete raw PO claim at the affected PL row is eligible for semantic review."""
    if source.workbook is None:
        return None
    fields = raw.get('fields', {})
    stated_po = fields.get('po_number')
    sheet, number = raw['anchor']['sheet'], raw['anchor']['row']
    cell = row_fact_cell(doc, stated_po, sheet=sheet)
    if not cell or cell[1] != sheet:
        return None
    try:
        if coordinate_from_string(cell[2])[1] != number:
            return None
        original = source.workbook[sheet][cell[2]].value
        if not isinstance(original, str) or stated_po.get('value') != original:
            return None
    except (ValueError, KeyError, TypeError):
        return None
    declared = _declared_references(fields)
    for item in declared if isinstance(declared, list) else (declared,):
        if row_fact_cell(doc, item, sheet=sheet) == cell and item.get('value') == original:
            return stated_po
    if allow_unspecified and not declared and 'source_reference' not in fields:
        return stated_po
    return None


def _apply_pl_purchase_roles(doc, raw, source, patch, linked_order):
    prior = ambiguous_purchase_reference(doc, raw, source, allow_unspecified=True)
    if prior is None or not isinstance(patch, dict):
        return raw, None
    sheet = raw['anchor']['sheet']
    place = row_fact_cell(doc, prior, sheet=sheet)
    original_refs = _declared_references(raw['fields'])
    original_refs = original_refs if isinstance(original_refs, list) else [original_refs]
    supplied = patch.get('source_reference')
    supplied = supplied if isinstance(supplied, list) else [supplied]
    validated_refs = []
    for item in supplied:
        cell = row_fact_cell(doc, item, sheet=sheet)
        if not cell or cell[1] != sheet:
            continue
        try:
            original = source.workbook[sheet][cell[2]].value
            if (coordinate_from_string(cell[2])[1] == raw['anchor']['row'] and isinstance(original, str)
                    and item.get('value') == original and source.field_value(item, sheet=sheet)[0]):
                validated_refs.append(item)
        except (TypeError, ValueError, KeyError):
            continue
    sources_by_fact = {}
    for item in original_refs + validated_refs:
        if isinstance(item, dict) and isinstance(item.get('value'), str):
            sources_by_fact.setdefault((row_fact_cell(doc, item, sheet=sheet), item['value']), item)
    if (place, prior['value']) not in sources_by_fact:
        return raw, None
    recognised = {'source_reference': list(sources_by_fact.values())}
    for key in ('po_number', 'po_line'):
        item = patch.get(key)
        if row_fact_cell(doc, item, sheet=sheet) != place:
            continue
        try:
            if source.field_value(item, sheet=sheet, label=key)[0]:
                recognised[key] = item
        except (TypeError, KeyError, ValueError):
            continue
    # Reclassify the complete original citation, keeping external order evidence
    # at its own position rather than making it a field from this PL cell.
    fields = {**raw['fields'], **recognised}
    if linked_order and 'po_number' not in recognised:
        fields.pop('po_number', None)
    else:
        linked_order = None
    return {**raw, 'fields': fields}, linked_order


def _facts(documents, sources, roles, *, pl_patches=None):
    for doc in documents:
        role = 'factory_master' if doc.get('role') == 'product_master' else doc.get('role')
        if role not in roles:
            continue
        source = sources[doc['source_id']]
        # 采购单的订单号、供应商写在单头，一份单只写一次：引用落在货物行之外的原格时，按整份采购单的事实接受。
        goods_rows = {(item['anchor']['sheet'], item['anchor']['row']) for item in doc.get('customs_rows', ())}
        for raw in doc.get('customs_rows', ()):
            linked_order = None
            if role == 'pl' and pl_patches and raw['id'] in pl_patches:
                patch, linked_fact = pl_patches[raw['id']]
                raw, linked_order = _apply_pl_purchase_roles(doc, raw, source, patch, linked_fact)
            sheet, number = raw['anchor']['sheet'], raw['anchor']['row']
            facts, errors = defaultdict(list), {}
            qty = shipment_quantity(source, raw) if role == 'pl' else None
            for key in (*KEYS, 'po_line') if role == 'purchase_order' else KEYS:
                if key == 'source_reference' and role == 'pl':
                    declarations = _declared_references(raw['fields'])
                else:
                    declarations = raw['fields'].get(key, [])
                    if key == 'pi_number' and not declarations and role == 'purchase_order':
                        declarations = doc.get('fields', {}).get(key, [])
                if not isinstance(declarations, list):
                    declarations = [declarations]
                if key == 'source_reference' and role == 'pl':
                    complete = _bound_pl_purchase_reference(raw['fields'], doc, source, sheet, number, declarations)
                else:
                    complete = None
                for item in declarations:
                    try:
                        value, location = source.field_value(item, sheet=sheet, label=key)
                        if not value:
                            if isinstance(item, dict) and item.get('value') and item.get('confirmed') is False:
                                raise ValueError('来源尚未确认')
                            continue
                        ref = item['ref']
                        if source.workbook is not None:
                            cells = ref.get('cells') or [ref['cell']]
                            ref_sheet = ref.get('sheet', sheet)
                            if ref_sheet != sheet:
                                raise ValueError('识别给出的来源格在另一张工作表，未采用')
                            for cell in cells:
                                _, actual = coordinate_from_string(cell)
                                if actual == number:
                                    continue
                                ws = source.workbook[sheet]
                                if any(cell == area.start_cell.coordinate and
                                        area.min_row <= number <= area.max_row for area in ws.merged_cells.ranges):
                                    continue
                                span = item.get('block_rows')
                                if (isinstance(span, list) and len(span) == 2
                                        and all(type(n) is int for n in span)
                                        and 1 <= span[0] <= actual <= number <= span[1] <= ws.max_row):
                                    continue
                                if (role == 'purchase_order' and key in ('pi_number', 'po_number', 'factory', 'factory_code')
                                        and (sheet, actual) not in goods_rows):
                                    continue
                                raise ValueError('识别给出的来源格不在本行，也不是覆盖本行的合并格或组块，未采用')
                        if key == 'pi_number':
                            # 兼容原有PI合写引用；采购单号及采购明细标识分别采用模型选定的原值。
                            value = LINE_SUFFIX.sub('', value.strip())
                        elif key == 'po_number':
                            value = value.strip()
                        facts[key].append((value, location))
                    except (KeyError, TypeError, ValueError) as error:
                        errors[key] = str(error)
                if complete and complete not in facts[key]:
                    facts[key].append(complete)
            if linked_order:
                facts['po_number'].append(linked_order)
            if role == 'purchase_order' and not facts['po_number'] and 'po_number' not in errors and doc.get('identity'):
                # 采购单行没有逐行给订单号时，用本单已回查过的单据编号。
                try:
                    value, location = source.field_value({'value': doc['identity'], 'ref': doc.get('identity_ref', {})},
                                                         sheet=doc.get('sheet'), label='单据编号')
                    if value:
                        facts['po_number'].append((value.strip(), location))
                except (KeyError, TypeError, ValueError):
                    pass
            refs = references(source, doc, raw, facts['pi_number']) if role in {'pl', 'purchase_order'} else None
            if refs and refs.pis:
                facts['pi_number'] = refs.pis
            if refs and refs.originals:
                locations = {loc for _, loc in refs.originals}
                facts['source_reference'] = refs.originals + [pair for pair in facts['source_reference'] if pair[1] not in locations]
            row = BoundRow(raw['id'], doc['source_id'], sheet, number, role, facts, errors, refs, qty)
            row.model = _same_row_text(source, row, raw['fields'].get('customer_model'))
            yield row


def _values(facts):
    return {identity(v): v for v, _ in facts}


def _can_lookup(row):
    return (row.quantity != 0 and not (row.errors.keys() & {'pi_number', 'po_number', 'factory', 'factory_code'})
            and not row.facts['po_number'] and len(_values(row.facts['pi_number'])) == 1
            and any(row.facts[key] for key in ('factory', 'factory_code'))
            and all(len(_values(row.facts[key])) <= 1 for key in ('factory', 'factory_code')))


def _reference_match(row, orders, sources, different=()):
    """§6.2：先限单、再核完整来源；拆托同一来源可多次引用同一条采购明细。"""
    own = _values(row.facts['po_number'])
    if not row.refs.fixed or not (own or row.seek_by_ref):
        return None, ''
    scoped = [order for order in orders if not own or _values(order.facts['po_number']).keys() == own.keys()]
    hits = [order for order in scoped if row.refs.fixed & order.refs.fixed]
    if not hits:
        if own and any(order.refs.fixed for order in scoped):
            return None, f'采购单{next(iter(own.values()))}上的来源编号与箱单不同'
        return None, ''
    places = '、'.join(f'《{sources[r.source].name}》{r.sheet}第{r.row}行' for r in hits)
    if len(hits) != 1 or row.refs.fixed != hits[0].refs.fixed:
        return None, f'来源编号涉及多项，不能确定本次供货份额：{places}'
    order = hits[0]
    if order.id in different:
        models = f'：箱单写{row.model}，{places}写{order.model}' if row.model and order.model else f'：{places}'
        return None, '同一来源编号的货品不同' + models
    if len(_values(order.facts['po_number'])) != 1 or 'po_number' in order.errors:
        return None, f'{places}的采购单号没有读准'
    return order, ''


def needs_delivery(documents, sources, *, incomplete=()):
    """先核本批已读明细；单号齐全时不访问交期资料。"""
    orders = None
    for row in _facts(documents, sources, {'pl'}):
        if not _can_lookup(row):
            continue
        if not row.seek_by_ref or row.id in incomplete:
            return True
        if orders is None:
            orders = list(_facts(documents, sources, {'purchase_order'}))
        matched, problem = _reference_match(row, orders, sources)
        if not matched and not problem:
            return True
    return False


def _same_row_text(source, row, item):
    if not isinstance(item, dict) or not isinstance(item.get('ref'), dict) or source.workbook is None:
        return ''
    ref = item['ref']
    cell = ref.get('cell')
    if not isinstance(cell, str) or ref.get('sheet', row.sheet) != row.sheet or ref.get('cells'):
        return ''
    try:
        value = source.field_value(item, sheet=row.sheet)[0]
        return value if value and coordinate_from_string(cell)[1] == row.row else ''
    except (KeyError, TypeError, ValueError):
        return ''


def missing_printed_model_links(documents, sources, relations):
    # Check completeness of an already returned row relation. Exact source facts
    # identify a candidate for review, never an authorized relationship.
    links = [link for link in relations.get('customs_links') or () if isinstance(link, dict)]
    if not links:
        return []
    by_pl = defaultdict(set)
    for link in links:
        if isinstance(link.get('pl_row'), str):
            by_pl[link['pl_row']].update(declared_source_rows(link))
    rows = {r['id']: r['fields'] for d in documents for r in d.get('customs_rows', ())}
    candidates = defaultdict(list)
    rows_needing_model = {}
    all_po_ids = set()
    for row in _facts(documents, sources, {'pl', 'purchase_order'}):
        fields = rows[row.id]
        if row.role == 'purchase_order':
            all_po_ids.add(row.id)
        po_numbers = _values(row.facts['po_number'])
        if 'po_number' in row.errors or len(po_numbers) != 1:
            continue
        source = sources[row.source]
        original_model = _same_row_text(source, row, fields.get('customer_model'))
        if not original_model:
            continue
        key = next(iter(po_numbers)), identity(original_model)
        if row.role == 'purchase_order':
            # Keep even candidates with no verified printed value in the count,
            # so their existence prevents a false claim of uniqueness.
            printed = _same_row_text(source, row, fields.get('customs_model'))
            candidates[key].append((row.id, printed))
        elif row.id in by_pl and not fields.get('customs_model'):
            rows_needing_model[row.id] = key
    feedback = []
    for pl_id, key in rows_needing_model.items():
        options = candidates.get(key, ())
        if by_pl[pl_id] & all_po_ids or len(options) != 1 or not options[0][1]:
            continue
        feedback.append(dict(customs_link={'pl_row': pl_id, 'candidate_po_row': options[0][0]},
            problem='本PL行的原采购号和原客户型号有一条同值采购行，且该行有原格印刷型号，但逐行关系未选用采购行。'
                    '请核对本票原行与印刷型号归属；确有同一货物范围时加入该采购行ID，若不对应或仍有歧义则保留未核对。'))
    return feedback


def _linked_order_fact(order, linked, purchase_owners, sources):
    matches = {}
    for row in linked:
        doc = purchase_owners[row.id]
        point = row_fact_cell(doc, order, sheet=row.sheet) if doc.get('id') else None
        if not point or point[1] != row.sheet or 'po_number' in row.errors:
            continue
        try:
            value, location = sources[doc['source_id']].field_value(order, sheet=row.sheet, label='采购PO号')
        except (KeyError, TypeError, ValueError):
            continue
        candidate = (value.strip(), location)
        if value and candidate in row.facts['po_number']:
            matches[point] = candidate
    return next(iter(matches.values())) if len(matches) == 1 else None


def resolve_procurement(documents, sources, relations, selection_notes=None, *, incomplete=()):
    """返回按 PL 行 id 索引的逻辑事实、显示值、来源和待补，不改动模型原始声明。"""
    purchase_rows = {row.id: row for row in _facts(documents, sources, {'purchase_order'})}
    purchase_owners = {row['id']: doc for doc in documents if doc.get('role') == 'purchase_order'
                       for row in doc.get('customs_rows', ())}
    patches = defaultdict(list)
    for edge in relations.get('customs_links') or ():
        if not isinstance(edge, dict) or not isinstance(edge.get('pl_row'), str):
            continue
        patch = edge.get('pl_purchase_facts')
        if not isinstance(patch, dict):
            continue
        linked = [purchase_rows[key] for key in declared_source_rows(edge) if key in purchase_rows]
        keys = {key for row in linked for key in _values(row.facts['po_number'])}
        order = patch.get('po_number')
        if isinstance(order, dict) and isinstance(order.get('value'), str) and keys == {identity(order['value'])}:
            patches[edge['pl_row']].append((patch, _linked_order_fact(order, linked, purchase_owners, sources)))
        elif patch.get('source_reference'):
            patches[edge['pl_row']].append(({'source_reference': patch['source_reference']}, None))
    goods = list(_facts(documents, sources, {'pl'}, pl_patches={key: items[0] for key, items in patches.items()
                                                                 if len(items) == 1}))
    roles = {'factory_master'}
    if any(_can_lookup(row) for row in goods):
        roles.add('delivery_table')
    refs = {**purchase_rows, **{row.id: row for row in _facts(documents, sources, roles)}}
    links = defaultdict(list)
    different = defaultdict(set)
    goods_ids = {row.id for row in goods}
    for edge in relations.get('customs_links') or ():
        if isinstance(edge, dict) and edge.get('pl_row') in goods_ids:
            different[edge['pl_row']].update(different_goods_rows(edge))
            for rid in declared_source_rows(edge):
                if rid in refs and refs[rid].role != 'delivery_table':
                    links[edge.get('pl_row')].append(refs[rid])

    orders = defaultdict(lambda: defaultdict(list))
    code_maps = {role: defaultdict(list) for role in ('delivery_table', 'factory_master')}
    for row in refs.values():
        if row.role not in {'delivery_table', 'factory_master'}:
            continue
        if (len(_values(row.facts['factory_code'])) == 1
                and not (row.errors.keys() & {'factory_code', 'factory'})):
            code_maps[row.role][identity(row.facts['factory_code'][0][0])].extend(row.facts['factory'])
        if row.role == 'delivery_table':
            pis = _values(row.facts['pi_number'])
            pos = _values(row.facts['po_number'])
            if len(pis) == len(pos) == 1 and not (row.errors.keys() & {'pi_number', 'po_number'}):
                orders[next(iter(pis))][next(iter(pos))].append(row)

    decisions = {}
    previous = None
    for row in sorted(goods, key=lambda r: (r.source, r.sheet, r.row)):
        evidence = {k: list(row.facts[k]) for k in KEYS}
        original = {k: list(_values(row.facts[k]).values()) for k in KEYS}
        if row.quantity == 0:
            decisions[row.id] = dict({key: values[0] if len(values) == 1 else '' for key, values in original.items()},
                original=original, evidence=evidence, issues=[], conflicts=[], row=row.row, sheet=row.sheet,
                show_procurement=False, usable=False, zero=True)
            continue
        issues = [f'{LABELS.get(k, k)}：{v}' for k, v in row.errors.items()]
        issues.extend((selection_notes or {}).get(row.id, ()))
        conflicts = set(row.errors)
        own_po = _values(row.facts['po_number'])
        matched, problem = _reference_match(row, purchase_rows.values(), sources, different[row.id])
        if row.seek_by_ref and row.id in incomplete:
            matched, problem = None, '相关采购订单没有读全，无法确定本次供货的采购单'
        linked = [ref for ref in links[row.id] if ref.role == 'purchase_order']
        if not matched and not problem and row.refs.fixed and any(ref.refs.fixed for ref in linked):
            problem = '所对应采购明细的来源 PI 号或固定编号与箱单不同'
        if matched or problem:
            links[row.id] = [ref for ref in links[row.id] if ref.role != 'purchase_order']
            if matched:
                links[row.id].append(matched)
                if not own_po:
                    evidence['po_number'].extend(matched.facts['po_number'])
            if problem:
                conflicts.add('po_number')
        fallback = defaultdict(list)
        for ref in links[row.id]:
            ref_po = _values(ref.facts['po_number'])
            if (ref.role == 'purchase_order' and not own_po and len(ref_po) == 1
                    and not (ref.errors.keys() & {'po_number', 'factory', 'factory_code'})):
                fallback[next(iter(ref_po))].append(ref)
            if ref.role == 'purchase_order' and own_po and ref_po and ref_po.keys() != own_po.keys():
                issues.append('原采购PO与已关联采购资料不一致')
                conflicts.add('po_number')
                evidence['po_number'].extend(ref.facts['po_number'])
                continue
            if ref.role == 'purchase_order' and ((not own_po and not matched) or not ref_po):
                continue
            if ref.role == 'factory_master' and row.facts['factory_code'] and ref.facts['factory_code']:
                if _values(row.facts['factory_code']).keys() != _values(ref.facts['factory_code']).keys():
                    issues.append('原工厂代码与已关联工厂资料不一致')
                    conflicts.add('factory_code')
            for k in ('factory', 'factory_code'):
                if ref.role == 'purchase_order' and row.facts[k]:
                    # 本行已写工厂简称／代号：采购单上的供应商全称是另一种写法，是否同一家不由程序按字面判，
                    # 不拿来与本行比对，也不替换本行的值（§6.2：缺工厂简称时才按采购资料补）。
                    continue
                evidence[k].extend(ref.facts[k])
                if k in ref.errors:
                    conflicts.add(k)
                    issues.append(f'已关联资料（{sources[ref.source].name} {ref.sheet} 第 {ref.row} 行）的{LABELS.get(k, k)}：{ref.errors[k]}')
        for code in _values(evidence['factory_code']):
            evidence['factory'].extend(code_maps['factory_master'].get(code, ()))
            if not own_po:
                evidence['factory'].extend(code_maps['delivery_table'].get(code, ()))
        for key in ('pi_number', 'po_number', 'factory', 'factory_code'):
            if len(_values(evidence[key])) > 1:
                conflicts.add(key)
                issues.append(f'{LABELS[key]}有多个不同的来源值')
        factory_names = _values(evidence['factory'])
        if not own_po and _can_lookup(row) and len(factory_names) == 1 and not conflicts.intersection(
                {'pi_number', 'po_number', 'factory', 'factory_code'}):
            (pi, own_number), = _values(row.facts['pi_number']).items()
            name = next(iter(factory_names))
            candidates = []
            found, order = orders.get(pi), ''
            if not found:  # 分批序号“-1”“-2”：按同一张订单再找一次（§6.2）
                order = _BATCH_NUMBER.sub('', own_number)
                found = orders.get(identity(order)) if order != own_number else None
            for records in (found or {}).values():
                names = {key for ref in records for key in _values(ref.facts['factory'])}
                if name in names:
                    candidates.append(records)
                    if len(names) != 1 or any('factory' in item.errors for item in records):
                        conflicts.add('factory')
                        issues.append('同一PI和采购PO对应的工厂记录冲突')
            if matched:
                if len(candidates) == 1 and _values(candidates[0][0].facts['po_number']).keys() != _values(matched.facts['po_number']).keys():
                    problem = f"按来源编号找到{matched.facts['po_number'][0][0]}，交期表写{candidates[0][0].facts['po_number'][0][0]}"
                    evidence['po_number'].extend(candidates[0][0].facts['po_number'])
                    conflicts.add('po_number')
            elif len(candidates) == 1 and 'factory' not in conflicts:
                for ref in candidates[0]:
                    evidence['po_number'].extend(ref.facts['po_number'])
                    evidence['factory'].extend(ref.facts['factory'])
                if order:
                    issues.append(f'订单交期管理表里没有 {own_number}，按同一张订单 {order} 处理')
            else:
                issues.append('本行PI与工厂没有唯一的采购PO')
                if candidates:
                    conflicts.add('po_number')
                    for records in candidates:
                        for ref in records:
                            evidence['po_number'].extend(ref.facts['po_number'])
                            evidence['factory'].extend(ref.facts['factory'])
        # 兜底：本行没有 PO 引用、交期表也没有补出，而关系识别按型号对应到的采购单行只属于一份 PO。
        if not own_po and not _values(evidence['po_number']) and 'po_number' not in conflicts and fallback:
            if len(fallback) == 1:
                for ref in next(iter(fallback.values())):
                    evidence['po_number'].extend(ref.facts['po_number'])
                    if not _values(evidence['factory']):
                        evidence['factory'].extend(ref.facts['factory'])
                issues[:] = [text for text in issues if text != '本行PI与工厂没有唯一的采购PO']
                issues.append(FALLBACK_PO_NOTE)
            else:
                issues.append('本行没有PO引用，按型号对应到多份采购单，未采用')
        values = {}
        for key in ('pi_number', 'po_number', 'factory', 'factory_code'):
            unique = _values(evidence[key])
            values[key] = next(iter(unique.values())) if len(unique) == 1 and key not in conflicts else ''
        if not values['po_number'] and 'po_number' not in conflicts and len(fallback) < 2:
            if not values['pi_number']:
                issues.append('本行缺少唯一PI，无法按销售订单对应采购PO')
            elif not factory_names:
                issues.append('本行缺少工厂简称或经材料证实的代码对应，无法补采购PO')
            else:
                issues.append('采购PO待补')
        if not values['factory'] and 'factory' not in conflicts:
            issues.append('工厂简称待补')

        if matched:
            values['verified_order_row'] = matched.id
        elif not problem and len({r.id for r in linked}) == 1 and values['po_number']:
            order = linked[0]
            if bool(row.refs.fixed) != bool(order.refs.fixed):
                origin = row if row.refs.fixed else order
                values['supplement'] = (sources[origin.source].name, origin.refs.originals)
        if problem:
            values['reference_problem'] = problem
        if row.refs.repeated:
            values['reference_problem'] = '来源 PI 中有重复编号，不能按编号认定这项货'
        # 逻辑关系全部保留。只有来源锚点相同的连续描述组可折叠显示。
        block = tuple(row.facts['description_block'])
        signature = (row.source, row.sheet, block, identity(values['pi_number']),
                     identity(values['po_number']), identity(values['factory']))
        hide = bool(block and values['po_number'] and values['factory'] and not conflicts
                    and previous == (row.row - 1, signature))
        identity_conflicts = conflicts & {'pi_number', 'po_number', 'factory', 'factory_code'}
        values.update(original=original, evidence=evidence, issues=issues,
                      conflicts=sorted(conflicts), row=row.row, sheet=row.sheet,
                      show_procurement=not hide, usable=bool(values['po_number'] and not identity_conflicts))
        if values['usable']:
            chosen_orders = {ref.id: ref for ref in links[row.id] if ref.role == 'purchase_order'
                             and set(_values(ref.facts['po_number'])) == {identity(values['po_number'])}}
            if len(chosen_orders) == 1:
                chosen_order, = chosen_orders.values()
                labels = chosen_order.facts['po_line']
                if len(labels) == 1 and 'po_line' not in chosen_order.errors:
                    values['original_purchase_line'] = labels[0]
        decisions[row.id] = values
        previous = (row.row, signature) if not conflicts else None
    return decisions
