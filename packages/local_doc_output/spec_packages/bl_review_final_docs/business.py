"""R1 policies: independent audit, explicit cargo scopes, and authorized patches."""
from __future__ import annotations

from collections import Counter, defaultdict
from copy import deepcopy
from decimal import Decimal, ROUND_HALF_UP, localcontext
import re
import unicodedata

from .evidence import MissingFormulaCache, comparable, decimal_value, json_text, text, unit_factor


FIELD_LABELS = {
    'port_of_loading': '装运港', 'port_of_discharge': '卸货港',
    'vessel': '船名', 'voyage': '航次', 'vessel_voyage': '船名/航次', 'container_seal': '柜号/封号配对',
    **{f'{role}_{part}': f'{label}{suffix}'
       for role, label in [('shipper', 'Shipper'), ('consignee', 'Consignee'), ('notify', 'Notify')]
       for part, suffix in [('name', '名称'), ('address', '地址'), ('contact', '联系方式')]},
    'notify_relation': 'Notify显式关系',
}
# 仅用于向用户展示的字段名；FIELD_LABELS 是补写协议，不在这里扩充。
DISPLAY_LABELS = {
    'customs_model': '报关型号', 'customer_model': '客户产品型号', 'english_description': '英文描述',
    'quantity': '数量', 'quantity_unit': '数量单位', 'cartons': '箱数', 'container': '柜号',
    'pi_number': 'PI号', 'po_number': '采购PO号', 'factory': '工厂简称', 'factory_code': '工厂代号',
    'invoice_no': '发票号', 'invoice_numbers': '单据列明的发票号',
    'invoice_date': '发票日期', 'pl_date': 'PL日期', 'buyer_name': '买方名称',
    'buyer_address': '买方地址', 'final_destination': '目的地', 'final_destination_country': '最终目的国',
    'trade_term': '成交方式', 'trade_place': '成交地点', 'delivery_term': '成交方式', 'incoterms': '贸易条款',
    'bottom_marks': '表底唛头', 'bottom_brand': '表底品牌',
    'product_name': '报关品名', 'customs_unit': '报关单位', 'hs_code': '海关编码', 'material': '材质',
    'use': '用途', 'supply_place': '货源地', 'packaging': '包装方式', 'customs_amount': '金额',
    'customs_declarant_note': '出货通知报关说明', 'customs_amount_basis': '报关金额口径',
    'customs_currency': '币种', 'gross_weight': '毛重', 'net_weight': '净重', 'volume': '材积',
    'container_type': '柜型', '出货通知柜型': '出货通知柜型',
    'place_of_delivery': '交货地', 'place_of_receipt': '收货地',
    'forwarding_agent': '货代', 'forwarding_agent_name': '货代名称', 'forwarder_name': '货代名称', 'forwarder_address': '货代地址', 'forwarder_contact': '货代联系方式',
    'shipping_marks': '唛头', 'shipping_mark': '唛头', 'marks': '唛头', 'marks_and_numbers': '唛头', 'freight_term': '运费条款',
    'order_no': '订单号', 'trade_country': '贸易国', 'release_mode': '放单方式',
    'customs_shipper': '报关抬头', 'exporter': '报关抬头', 'currency': '币种',
    'brand': '品牌', 'actual_packaging': '实际包装',
    'customs_quantity_unit_declared': '报关件数口径', 'customs_quantity_basis': '报关件数口径', 'customs_packing_basis': '报关件数口径',
    'notice_date': '出货通知日期', 'date': '日期', 'bl_no': '提单号', 'booking_no': '订舱号',
    'seal_no': '封号', 'container_no': '柜号',
    'destination': '目的地', 'notify': '通知方', 'invoice_number': 'Invoice 号', 'customer_po_no': '客户PO号',
}
AUDITED_FIELDS = ('port_of_loading', 'port_of_discharge') + tuple(
    key for key in FIELD_LABELS if key.startswith(('shipper_', 'consignee_', 'notify_')))


# 两边原文不同，而关系识别没有给出是否一致的判断。
UNDECIDED = '双方原文不同，未有明确语义结论；请核对所列原值和位置。'
# 原单据不用改的两种情况：写法相同，或者写法不同但意思相同（规格 5.1）。
SAME_TEXT = '原值与明确来源相同；无需改写'
SAME_MEANING = '与提单意思相同，保留原来的写法'
DESTINATION_KEYS = ('final_destination', 'place_of_delivery', 'port_of_discharge')
VESSEL_KEYS = {'vessel', 'voyage', 'vessel_voyage'}
NOT_CONCLUDED = '与提单写法不同，是不是同一个意思仍未确定，保留原值'


class Review:
    def __init__(self, documents, sources):
        self.documents = {doc['id']: doc for doc in documents}
        self.sources = sources
        self.details = []
        self.updates = []
        self.overview = []
        self.eligible_sources = set()
        self.groups = []
        self.bl_representatives = {}
        self.bl_conflicts = set()
        self.relations = {}
        self.recognition_notes = []
        self.ungrouped = []
        self.todos = []  # 只给使用者看的“没能核对”，由各处直接写成通俗话。

    def note(self, stage, source='', subject='', reason=''):
        text_reason = text(reason).strip()
        if not text_reason:
            return
        entry = dict(stage=text(stage), source=text(source), subject=text(subject), reason=text_reason)
        if entry not in self.recognition_notes:
            self.recognition_notes.append(entry)

    def detail(self, field, status, action='', *, group=None, bl='', reference='',
               unit='', difference='', sources='', invoice='', bl_number='', precision='',
               refs=(), at=None, reason=''):
        """refs、at 是双方原值的结构化来源 (document_id, 原值, 位置)；reason 是给使用者看的一句判断。"""
        group = group or {}
        self.details.append(dict(_key=field, _refs=list(refs), _at=at, _reason=text(reason),
            _group=tuple(group.get('bl_ids') or ()), invoice=invoice or self.invoice_names(group),
            bl_number=bl_number or self.bl_names(group), scope=text(group.get('scope')),
            field=FIELD_LABELS.get(field) or DISPLAY_LABELS.get(field, field), bl=text(bl), reference=text(reference), unit=unit,
            difference=text(difference), status=status, sources=sources, action=action, precision=precision))

    def issue(self, reason, *, source='', status='无法核对'):
        self.detail('材料/对应关系', status, reason, sources=source)

    def invoice_names(self, group):
        return '、'.join(text(self.documents[i].get('identity') or self.documents[i]['source_name'])
                        for i in group.get('invoice_ids', []) if i in self.documents)

    def bl_names(self, group):
        return '、'.join(text(self.documents[i].get('identity') or self.documents[i]['source_name'])
                        for i in group.get('bl_ids', []) if i in self.documents)

    def bl_views(self, doc):
        if doc.get('role') != 'bl' or doc['id'] not in self.bl_representatives:
            return [doc]
        leader = self.bl_representatives[doc['id']]
        return [d for d in self.documents.values() if d.get('role') == 'bl'
                and self.bl_representatives.get(d['id'], d['id']) == leader]

    def field(self, doc, name):
        views = self.bl_views(doc)
        if len(views) == 1:
            return self._source_field(doc, name)
        values = [self._source_field(view, name) for view in views]
        values = [(value, location) for value, location in values if value]
        if len({comparable(value) for value, _ in values}) > 1:
            raise ValueError('同BL等价视图的字段原值冲突；不选第一份')
        return (values[0][0], '；'.join(dict.fromkeys(loc for _, loc in values))) if values else ('', '')

    def _source_field(self, doc, name):
        fields = doc.get('fields', {})
        item = fields.get(name)
        if name == 'notify_name' and isinstance(item, dict) and item.get('same_as') == 'consignee':
            item = None  # A declared relationship is never an independent name.
        if (name == 'container_seal' and doc.get('role') == 'bl'
                and container_seal_contains_own_type(doc, self.sources[doc['source_id']])):
            raise ValueError('柜封值混入原件另列的柜型，未当作柜封补写；请分开核对柜号封号和柜型')
        if name == 'vessel_voyage' and not (isinstance(item, dict) and item.get('value')):
            pieces = [self.sources[doc['source_id']].field_value(fields.get(key),
                      sheet=doc.get('sheet'), label=FIELD_LABELS[key]) for key in ('vessel', 'voyage')]
            return ' / '.join(v for v, _ in pieces if v), '；'.join(loc for v, loc in pieces if v)
        relation = fields.get('notify_relation', {})
        item_has_value = isinstance(item, dict) and item.get('confirmed') is not False and bool(text(item.get('value')).strip())
        if (name in {'notify_name', 'notify_address', 'notify_contact'}
                and isinstance(relation, dict) and relation.get('confirmed') is not False
                and relation.get('same_as') == 'consignee'):
            relation_value, relation_location = self.sources[doc['source_id']].field_value(
                relation, sheet=doc.get('sheet'), label='Notify显式关系')
            use_relation = not item_has_value
            if item_has_value and relation_value:
                item_val, _ = self.sources[doc['source_id']].field_value(
                    item, sheet=doc.get('sheet'), label=FIELD_LABELS.get(name) or DISPLAY_LABELS.get(name, name))
                use_relation = comparable(item_val) == comparable(relation_value)
            if use_relation:
                if not relation_value:
                    return '', ''
                value, location = self.sources[doc['source_id']].field_value(
                    fields.get(name.replace('notify_', 'consignee_', 1)), sheet=doc.get('sheet'), label=name)
                return (value, location + '；显式关系：' + relation_location) if value else ('', '')
        return self.sources[doc['source_id']].field_value(item,
            sheet=doc.get('sheet'), label=FIELD_LABELS.get(name) or DISPLAY_LABELS.get(name, name))

    def safe_field(self, doc, name):
        try:
            return self.field(doc, name)
        except (ValueError, KeyError, TypeError) as error:
            label = {'forwarder_name': '货代名称', 'forwarder_address': '货代地址',
                     'forwarder_contact': '货代联系方式'}.get(name, FIELD_LABELS.get(name) or DISPLAY_LABELS.get(name, name))
            self.detail(label, '无法核对', str(error), sources=doc.get('source_name', '客户资料'))
            return '', ''


def _bl_conflict(left, right, review):
    # Scope names and descriptive JSON keys are model-local labels. Only
    # contradictory common facts override the explicit semantic view mapping.
    left_numbers = {comparable(n) for n in left.get('invoice_numbers', []) if n}
    right_numbers = {comparable(n) for n in right.get('invoice_numbers', []) if n}
    if left_numbers and right_numbers and left_numbers != right_numbers:
        return True
    for key in left.get('fields', {}).keys() & right.get('fields', {}).keys():
        a, _ = review.safe_field(left, key)
        b, _ = review.safe_field(right, key)
        if a and b and comparable(a) != comparable(b):
            return True
    def quantities(doc):
        # Compare the same logical quantity, not TOTAL versus its components.
        from .audits import _channels, _document_total, _metrics
        result = {}
        for kind, unit in _channels([doc]):
            if _metrics(doc, kind, unit):
                value = _document_total(review, doc, kind, unit)
                result[(kind, value['unit'])] = value['value']
        return result
    try:
        a, b = quantities(left), quantities(right)
    except (ValueError, TypeError, KeyError):
        return True
    if any(a[k] != b[k] for k in a.keys() & b.keys()):
        return True
    a, b = left.get('other_bl_facts') or {}, right.get('other_bl_facts') or {}
    return any(comparable(a[k]) != comparable(b[k]) for k in a.keys() & b.keys())


def _logical_bls(review, relations):
    bls = [d for d in review.documents.values() if d.get('role') == 'bl']
    representatives = {d['id']: d['id'] for d in bls}
    equivalent = []
    def root(ident):
        while representatives[ident] != ident:
            ident = representatives[ident]
        return ident
    for item in relations.get('equivalent_bl_views', []):
        if isinstance(item, dict):
            ids = item.get('document_ids', [])
            if isinstance(ids, list) and len(ids) > 1 and all(i in representatives for i in ids):
                docs = [review.documents[i] for i in ids]
                roots = {root(i) for i in ids}
                docs = [review.documents[i] for i in representatives if root(i) in roots]
                identities = {comparable(d.get('identity')) for d in docs if comparable(d.get('identity'))}
                if len(identities) <= 1 and not any(_bl_conflict(left, right, review)
                        for n, left in enumerate(docs) for right in docs[n + 1:]):
                    equivalent.append(set(ids))
                    leader = root(ids[0])
                    for ident in ids:
                        representatives[root(ident)] = leader
                    review.note('同提单多视图', '、'.join(d['source_name'] for d in docs),
                                '同BL等价视图确认', text(item.get('evidence')))
    representatives = {ident: root(ident) for ident in representatives}
    by_number = defaultdict(list)
    for doc in bls:
        if comparable(doc.get('identity')):
            by_number[comparable(doc['identity'])].append(doc['id'])
    conflicts = set()
    for ids in by_number.values():
        if len(ids) > 1 and len({representatives[i] for i in ids}) != 1:
            conflicts.update(ids)
            review.issue('同号不同内容或尚未证实为等价视图，待明确采用文件；不选新。关系未明输入口径汇总可能包含重复，不代表确定货量。',
                         source='、'.join(review.documents[i]['source_name'] for i in ids))
    return representatives, conflicts


def _standalone_measurements(groups, measurements, documents):
    """Place the model's existing selectors only where all belong to one group."""
    assigned = defaultdict(list)
    for check in measurements if isinstance(measurements, list) else ():
        if not isinstance(check, dict):
            continue
        sides = (check.get('bl'), check.get('reference', check.get('pl')))
        if any(not isinstance(side, list) or not side for side in sides):
            continue
        ids = []
        for side, roles in zip(sides, ({'bl'}, {'invoice', 'pl', 'shipping_notice'})):
            if any(not isinstance(s, dict) or not isinstance(s.get('document_id'), str)
                   or documents.get(s['document_id'], {}).get('role') not in roles
                   or not isinstance(s.get('scope'), str) or not s['scope']
                   or not isinstance(s.get('cargo_key'), str) or not s['cargo_key'] for s in side):
                break
            ids.append({s['document_id'] for s in side})
        if len(ids) != 2:
            continue
        owners = []
        for index, group in enumerate(groups):
            keys = ('bl_ids', 'invoice_ids', 'pl_ids', 'shipping_notice_ids')
            group_ids = {key: set(v for v in group.get(key, ()) if isinstance(v, str))
                         for key in keys if isinstance(group.get(key, ()), (list, tuple))}
            if (len(group_ids) == len(keys) and ids[0] <= group_ids['bl_ids']
                    and ids[1] <= set().union(*(group_ids[key] for key in keys[1:]))):
                owners.append(index)
        if len(owners) == 1:
            assigned[owners[0]].append(check)
    return assigned


def _container_key(value):
    key = re.sub(r'[^A-Z0-9]', '', unicodedata.normalize('NFKC', text(value)).upper())
    return key if re.search(r'[A-Z]{4}\d{7}', key) and len(key) > 11 else ''  # 柜号之外还要有封号


def one_set(review):
    """本批只有一套单据：Invoice、箱单各不超过一份，提单只有一票。"""
    ids = {role: [d['id'] for d in review.documents.values() if d.get('role') == role]
           for role in ('invoice', 'pl', 'bl')}
    return bool(ids['bl']) and bool(ids['invoice'] or ids['pl']) and len(ids['invoice']) <= 1 and len(ids['pl']) <= 1 \
        and len({review.bl_representatives.get(i, i) for i in ids['bl']}) == 1


def _same_container_group(review, raw_groups):
    """只有一套单据，而且几份单据写的柜号、封号都相同，就是同一票（规格 4.3）。"""
    if not one_set(review):
        return None
    docs = {role: [d for d in review.documents.values() if d.get('role') == role] for role in ('invoice', 'pl', 'bl')}
    keys = set()
    for doc in (*docs['invoice'], *docs['pl'], docs['bl'][0]):
        try:
            keys.add(_container_key(review.field(doc, 'container_seal')[0]))
        except (ValueError, KeyError, TypeError):
            return None
    if len(keys) != 1 or not all(keys):
        return None
    ids = {role + '_ids': [d['id'] for d in found] for role, found in docs.items()}
    base = next((g for g in raw_groups if any(
        isinstance(g.get(key), list) and set(ids[key]).intersection(i for i in g[key] if isinstance(i, str))
        for key in ids)), {})
    return {**base, **ids, 'basis': 'same_container',
            'evidence': '本批只有一套单据，提单、Invoice、箱单的柜号和封号相同'}


def _invoice_number_place(review, doc, number):
    """单据上写这个 Invoice 号的那一格。"""
    source = review.sources[doc['source_id']]
    ref = doc.get('identity_ref')
    if isinstance(ref, dict) and comparable(doc.get('identity')) == comparable(number):
        try:
            return source.location(ref, sheet=doc.get('sheet'), label='Invoice 号')
        except (ValueError, KeyError, TypeError):
            pass
    if source.workbook is not None and doc.get('sheet') in source.workbook.sheetnames:
        whole = re.compile(r'(?<![A-Za-z0-9])' + re.escape(text(number).strip()) + r'(?![A-Za-z0-9])', re.I)
        for row in source.workbook[doc['sheet']].iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and whole.search(cell.value):
                    return source.location({'cell': cell.coordinate}, sheet=doc['sheet'])
    return source.name


def _invoice_number_details(review, group):
    """已经确定是同一票，Invoice 号却写得不一样：列为需要改正的问题，不再拆开单据。"""
    invoices = [review.documents[i] for i in group['invoice_ids']]
    known = {comparable(d.get('identity')): text(d.get('identity')) for d in invoices if comparable(d.get('identity'))}
    for ident in (group['pl_ids'] + group['bl_ids']) if known else ():
        doc = review.documents[ident]
        for number in dict.fromkeys(doc.get('invoice_numbers', [])):
            if comparable(number) and comparable(number) not in known:
                invoice = invoices[0]
                place = _invoice_number_place(review, doc, number)
                review.detail('invoice_number', '差异', '同一票的单据写了不同的 Invoice 号。', group=group,
                              bl=text(invoice.get('identity')), reference=text(number), sources=place,
                              at=(invoice['id'], text(invoice.get('identity')),
                                  _invoice_number_place(review, invoice, invoice.get('identity'))),
                              refs=[(doc['id'], text(number), place)])


def accepted_groups(review, relations, *, feedback=None):
    representatives, conflicts = _logical_bls(review, relations)
    review.bl_representatives, review.bl_conflicts = representatives, conflicts
    raw_groups = [g for g in relations.get('groups', []) if isinstance(g, dict)]
    same = _same_container_group(review, raw_groups)
    if same is not None:
        raw_groups = [same]
    memberships = Counter(i for g in raw_groups for key in ('invoice_ids', 'pl_ids', 'bl_ids')
                          if isinstance(g.get(key), list)
                          for i in {representatives.get(v, v) if key == 'bl_ids' else v
                                    for v in g[key] if isinstance(v, str)})
    assigned = _standalone_measurements(raw_groups, relations.get('measurements'), review.documents)
    accepted = []
    for index, raw in enumerate(raw_groups):
        group = dict(raw)
        try:
            for key, role in [('invoice_ids', 'invoice'), ('pl_ids', 'pl'), ('bl_ids', 'bl')]:
                ids = group.get(key, [])
                if not isinstance(ids, list) or any(not isinstance(i, str) or i not in review.documents or review.documents[i].get('role') != role for i in ids):
                    raise ValueError('对应组含未知文档或角色不符')
                group[key] = list(dict.fromkeys(ids))
            all_ids = group['invoice_ids'] + group['pl_ids'] + group['bl_ids']
            certain = raw is same
            if not certain and any(memberships[representatives.get(i, i)] > 1 for i in all_ids):
                raise ValueError('文档出现在重叠对应组中；不能先取一组覆盖，需明确合用范围')
            if not certain and (not group['invoice_ids'] or not group['bl_ids']):
                raise ValueError('缺少明确Invoice/BL对应及其来源依据')
            if conflicts.intersection(group['bl_ids']):
                raise ValueError('本组涉及同号BL内容/视图待确认')
            group['bl_view_ids'] = list(group['bl_ids'])
            group['bl_ids'] = list(dict.fromkeys(representatives[i] for i in group['bl_ids']))
            inv_numbers = {comparable(review.documents[i].get('identity')) for i in group['invoice_ids']}
            inv_numbers.discard('')
            for pl_id in group['pl_ids']:
                numbers = {comparable(v) for v in review.documents[pl_id].get('invoice_numbers', [])}
                if not certain and numbers and not numbers <= inv_numbers:
                    raise ValueError('PL载明Invoice号与所配发票存在显式矛盾')
            explicit_numbers = set()
            for bl_id in group['bl_ids']:
                numbers = {comparable(v) for v in review.documents[bl_id].get('invoice_numbers', [])}
                if not certain and numbers and not numbers <= inv_numbers:
                    raise ValueError('BL载明Invoice号不属于本组，不能硬凑')
                explicit_numbers |= numbers
            basis = group.get('basis')
            matched_numbers = bool(inv_numbers and explicit_numbers == inv_numbers and all(
                review.documents[i].get('invoice_numbers') for i in group['bl_ids']))
            if basis == 'explicit_invoice' and not matched_numbers:
                raise ValueError('尚未由BL明确Invoice号覆盖全部拟对应单据')
            scoped_note = any(d.get('scope_notes') and ((d.get('role') == 'grouping' and basis == 'user_group') or
                (d.get('role') == 'shipping_notice' and d['id'] in (group.get('shipping_notice_ids') or [])))
                for d in review.documents.values())
            if certain:
                _invoice_number_details(review, group)
            elif not matched_numbers and not scoped_note:
                if basis == 'user_group':
                    raise ValueError('未取得所称用户对应说明的来源文档')
                roles = Counter(d.get('role') for d in review.documents.values())
                if (roles['invoice'] != 1 or roles['pl'] != 1 or len(set(representatives.values())) != 1
                        or len(group['pl_ids']) != 1):
                    raise ValueError('单套例外不能扩展到多个候选')
                invoice, pl, bl = (review.documents[group[k][0]] for k in ('invoice_ids', 'pl_ids', 'bl_ids'))
                from .audits import _cargo_aliases
                same_physical_view = _cargo_aliases((invoice, pl)).get(pl['id']) == invoice['id']
                if not inv_numbers or not (same_physical_view
                        or ({comparable(n) for n in pl.get('invoice_numbers', [])} & inv_numbers) or pl.get('scope_notes')):
                    raise ValueError('单套例外仍需先证明Invoice与PL对应，不能仅按文件数关联')
                old_name, _ = review.safe_field(invoice, 'consignee_name')
                bl_name, _ = review.safe_field(bl, 'consignee_name')
                if old_name and bl_name and comparable(old_name) != comparable(bl_name):
                    raise ValueError('单套候选存在明确不同收货主体，缺少独立关联依据')
                review.note('对应方式', review.bl_names(group), '按唯一一套单据对应',
                            '按唯一一套 Invoice/PL 与 BL 对应（提单未单独载明发票号）；已写入核对基准。')
            group.setdefault('measurements', [])
            if (index in assigned and isinstance(group['measurements'], list)
                    and not any(isinstance(c, dict) for c in group['measurements'])):
                group['measurements'] = assigned[index]
            for check in group['measurements']:
                if isinstance(check, dict):
                    # Equivalent BL views share a single logical source. Keep
                    # separate cargo scopes, but never count aliases twice.
                    selectors, seen = [], set()
                    for selector in check.get('bl', []):
                        item = dict(selector)
                        token = (representatives.get(item.get('document_id'), item.get('document_id')), item.get('scope'), item.get('cargo_key'))
                        if token not in seen:
                            seen.add(token)
                            selectors.append(item)
                    check['bl'] = selectors
            accepted.append(group)
        except (ValueError, TypeError, KeyError) as error:
            review.issue(str(error), source=text(raw.get('evidence')))
            review.ungrouped.append(str(error))
            if feedback is not None:
                feedback.append(dict(group=deepcopy(raw), problem=str(error)))
    return accepted


def relation_feedback(documents, sources, relations, *, include_rows=True):
    feedback = []
    review = Review(deepcopy(documents), sources)
    review.relations = deepcopy(relations)
    accepted_groups(review, deepcopy(relations), feedback=feedback)
    if include_rows:
        feedback.extend(row_relation_feedback(documents, sources, relations))
    return feedback


def row_relation_feedback(documents, sources, relations):
    """Evaluate existing customs links against immutable source rows only."""
    from .guards import unclaimed_invoice_amounts
    from .procurement import missing_printed_model_links
    from .source_refs import shipment_quantity
    zero = {row['id'] for doc in documents if doc.get('role') == 'pl'
            for row in doc.get('customs_rows', ()) if shipment_quantity(sources.get(doc.get('source_id')), row) == 0}
    if zero:
        documents = [{**d, 'customs_rows': [r for r in d['customs_rows'] if r['id'] not in zero]}
                     if d.get('role') == 'pl' and d.get('customs_rows') else d for d in documents]
        relations = {**relations, 'customs_links': [link for link in relations.get('customs_links') or ()
                                                   if isinstance(link, dict) and link.get('pl_row') not in zero]}
    return (customs_link_feedback(documents, relations, sources=sources) + unclaimed_invoice_amounts(documents, relations, sources=sources)
            + missing_printed_model_links(documents, sources, relations))


def _row_evidence_feedback(documents, sources, relations, rows):
    from .exchange_sources import bound, declared_source_rows, rejected_product_match, row_fact_cell, selected_unit_reference
    from .procurement import ambiguous_purchase_reference, resolve_procurement

    docs = {d['id']: d for d in documents if d.get('id')}
    purchases = resolve_procurement(documents, sources, relations)
    feedback = []

    def fact(pair, key):
        owner, row = pair
        try:
            confirmed = bound(sources[owner['source_id']], row.get('fields', {}).get(key),
                              row.get('anchor', {}).get('sheet', owner.get('sheet')))
        except (KeyError, TypeError, ValueError, ArithmeticError):
            return ''
        return comparable(confirmed[0]) if confirmed else ''

    links = [link for link in relations.get('customs_links') or ()
             if isinstance(link, dict) and isinstance(link.get('pl_row'), str)]
    reused = defaultdict(set)
    for link in links:
        pl = rows.get(link['pl_row'])
        choices = [rid for rid in declared_source_rows(link) if rid in rows and rows[rid][0].get('role') == 'product_master']
        if pl and pl[0].get('role') == 'pl' and len(choices) == 1 and not rejected_product_match(link):
            doc, row = pl
            anchor = row.get('anchor') or {}
            signature = doc['source_id'], anchor.get('sheet', doc.get('sheet')), anchor.get('row')
            if description := fact(pl, 'english_description'):
                reused[choices[0]].add((signature, description))

    for link in links:
        ident = link['pl_row']
        target = rows.get(ident)
        if target is None or target[0].get('role') != 'pl':
            continue
        owner, original = target
        linked = [rows[rid] for rid in declared_source_rows(link) if rid in rows]
        master = [] if rejected_product_match(link) else [pair for pair in linked if pair[0].get('role') == 'product_master']
        conflicts = set(purchases.get(ident, {}).get('conflicts', ()))
        repair, problems = {}, []
        order_rows = list(dict.fromkeys(row['id'] for doc, row in linked if doc.get('role') == 'purchase_order'))
        expected = purchases.get(ident, {}).get('verified_order_row')
        if expected and order_rows and set(order_rows) != {expected}:
            feedback.append(dict(customs_link=deepcopy(link), problem=(
                f'完整来源 PI 和固定编号对应采购明细 {expected}，所选采购行与它不一致。'
                '请核对本行货品及采购单，纠正 source_rows 和采用采购价的 amount_row_id；货品冲突则不取该价。')))
        if 'po_number' in conflicts and order_rows:
            cited = ambiguous_purchase_reference(owner, original, sources[owner['source_id']],
                                                 allow_unspecified=len(order_rows) == 1)
            if cited is not None:
                repair['purchase_reference'] = cited['ref']
                problems.append('区分PL原格完整来源引用、纯订单号与已选采购行的身份；只用本行及所选采购原件事实。'
                                '在pl_purchase_facts给完整source_reference（原文和本行原格）、经原件证实的po_number，'
                                '以及本格确有的po_line。既有完整引用不得丢；真实多单或无法区分时不要猜。')
        competing = any(len({value for pair in master if (value := fact(pair, key))}) > 1 for key in (
            'product_name', 'customs_unit', 'hs_code', 'material', 'use', 'supply_place'))
        wrong_factory = ('factory' in conflicts and fact(target, 'factory') and any(
            fact(pair, 'factory') and fact(pair, 'factory') != fact(target, 'factory') for pair in master))
        if competing or wrong_factory:
            repair['product_master'] = [item['id'] for _, item in master]
            problems.append('已选商品主档在申报字段上互不一致，或与本行同源工厂依据冲突。'
                            '只复核本行实际商品主档，核对原行工厂、产品身份和原文；'
                            '用source_rows给正确商品主档行ID，仍无依据可撤回该主档对应。')
        if len(master) == 1 and not competing and not wrong_factory:
            selected = master[0]
            selected_doc, selected_row = selected
            shared = reused[selected_row['id']]
            own_description = fact(target, 'english_description')
            selected_description = fact(selected, 'english_description')
            if (len({place for place, _ in shared}) > 1 and len({description for _, description in shared}) > 1
                    and own_description and selected_description and own_description != selected_description):
                factory, model = fact(selected, 'factory'), fact(selected, 'customer_model')
                if factory and model and fact(target, 'factory') == factory and fact(target, 'customer_model') == model:
                    alternatives = [candidate['id'] for source_doc, candidate in rows.values()
                                    if source_doc['id'] == selected_doc['id'] and candidate['id'] != selected_row['id']
                                    and fact((source_doc, candidate), 'factory') == factory
                                    and fact((source_doc, candidate), 'customer_model') == model
                                    and fact((source_doc, candidate), 'english_description') == own_description]
                    if alternatives:
                        repair['product_master'] = [selected_row['id']]
                        repair['product_identity_candidates'] = alternatives
                        problems.append('不同实物行共用一个主档，但本行和主档的已回读完整货描不同；同厂同型号另有原记录。'
                                        '请比较两份商品实际材质、规格和饰面的原格，确认本行采用的主档行及单位。'
                                        '原文相似、申报六项相同均不足以互换来源；真正同货或同义描述可以保留原对应。')
        claim = link.get('assessment') or {}
        unit = claim.get('unit_match') if isinstance(claim, dict) and not rejected_product_match(link) else None
        if isinstance(unit, dict) and any(fact(pair, 'customs_unit') for pair in (*master, target)) and (
                not selected_unit_reference(unit, [target, *master], docs)):
            repair['unit_match'] = True
            problems.append('现有单位判断所引原格不是已选本行商品主档的报关单位。核对本行产品单位'
                            '和实际被采用的商品主档单位；保留判断时用unit_match引用正确原格。')
            master_docs = {doc['id'] for doc, _ in master}
            alternatives = [row['id'] for doc, row in rows.values() if doc['id'] in master_docs
                            and selected_unit_reference(unit, [(doc, row)], docs)]
            if alternatives:
                repair['product_master'] = [row['id'] for _, row in master]
                repair['unit_reference_other_rows'] = alternatives
                problems.append('该单位原格实际在同一主档的另一条记录。结合本行完整原文重新核对选中的主档和单位；'
                                '另一条记录只作矛盾线索，不等同已确认的对应。')
        if repair:
            only_purchase = set(repair) == {'purchase_reference'}
            pl_references = {}
            if 'purchase_reference' in repair:
                source = sources[owner['source_id']]
                sheet, physical_row = original['anchor']['sheet'], original['anchor']['row']
                for name in ('pi_number', 'po_number'):
                    declared = original.get('fields', {}).get(name)
                    point = row_fact_cell(owner, declared, sheet=sheet)
                    if point and point[1] == sheet:
                        try:
                            cell = source.workbook[sheet][point[2]]
                            value = cell.value
                            if cell.row == physical_row and isinstance(value, str) and source.field_value(declared, sheet=sheet)[0]:
                                pl_references[name] = {'original': value, 'ref': {'sheet': sheet, 'cell': point[2]}}
                        except (KeyError, TypeError, ValueError):
                            pass
            feedback.append(dict(customs_link={'pl_row': ident, 'source_rows': order_rows if only_purchase else declared_source_rows(link)},
                row_evidence=repair, problem=('核对这行的完整原引用和采购单号分别由哪个原格支持。' if only_purchase else ''.join(problems)),
                **({'pl_original_references': pl_references} if pl_references else {})))
    return feedback


def customs_link_feedback(documents, relations, *, sources=None):
    """Pricing-link gaps and contradictions one review can settle; the model still chooses rows and scope."""
    from .exchange_sources import has_declared_unit_price, merged_invoice_prices, rejected_product_match

    merged_prices = merged_invoice_prices(documents, sources, relations)
    rows = {r.get('id'): (d, r) for d in documents if isinstance(d, dict)
            for r in d.get('customs_rows', ()) if isinstance(r, dict)}

    def has_amount(pair):
        fields = pair[1].get('fields')
        return isinstance(fields, dict) and isinstance(fields.get('customs_amount'), dict)

    def has_bound_multiplication(pair, pl, claim):
        from .exchange_sources import bound, decision, pricing_method_claim

        method = pricing_method_claim(claim, pair)
        scope = claim.get('amount_scope')
        if (not sources or not pl or not isinstance(method, dict) or method.get('value') != '数量乘单价'
                or (scope.get('value') if isinstance(scope, dict) else scope) not in {'本行', '共享计价组'}):
            return False
        try:
            def cited(occurrence, key, numeric=False):
                doc, row = occurrence
                return bound(sources[doc['source_id']], row['fields'].get(key),
                             (row.get('anchor') or {}).get('sheet', doc.get('sheet')), numeric=numeric)

            price = cited(pair, 'complete_unit_price', numeric=True)
            price_unit = cited(pair, 'pricing_unit')
            shipment_qty = cited(pl, 'quantity', numeric=True)
            shipment_unit = cited(pl, 'quantity_unit')
            return bool(price and price_unit and shipment_qty and shipment_unit and price_unit[0] == shipment_unit[0]
                        and decision(method, sources, {d['id']: d for d in documents if d.get('id')},
                                     pl[0], {'数量乘单价'}))
        except (ValueError, KeyError, TypeError, ArithmeticError):
            return False

    def place(pair):
        doc, row = pair
        anchor = row.get('anchor') if isinstance(row.get('anchor'), dict) else {}
        return doc.get('source_id'), anchor.get('sheet', doc.get('sheet')), anchor.get('row')

    links = relations.get('customs_links') if isinstance(relations, dict) else None
    feedback, own_row = [], defaultdict(set)
    for link in links if isinstance(links, list) else ():
        if not isinstance(link, dict):
            continue
        claim = link.get('assessment') if isinstance(link.get('assessment'), dict) else {}
        basis = claim.get('amount_basis')
        if (basis.get('value') if isinstance(basis, dict) else basis) == '已确认目标币':
            from .exchange_sources import confirmed_target_price
            pricing_id, pl_id = claim.get('amount_row_id'), link.get('pl_row')
            pair = rows.get(pricing_id) if isinstance(pricing_id, str) else None
            pl = rows.get(pl_id) if isinstance(pl_id, str) else None
            if pl and not confirmed_target_price(claim, pair, pl[0], sources):
                feedback.append(dict(customs_link=deepcopy(link),
                    problem='所选计价原行未提供本次已确认的目标金额及币种和覆盖范围。换算目标或指示不是已确认金额。'
                            '请仅重判本行：根据既有原文确认实际计价模式；若应采用采购含税原币，指向适用的PO计价原行，'
                            '币种取其独立原据，待下游换算；销售取适用Invoice原行；无明确依据就撤回金额判断。'))
                continue
        if not isinstance(claim.get('amount_row_id'), str) or not claim['amount_row_id']:
            # Completeness: a linked row carries an amount, yet no pricing relation was declared.
            # The same physical row of a combined sheet is carried by the program itself.
            pl = rows.get(link.get('pl_row')) if isinstance(link.get('pl_row'), str) else None
            linked = link.get('source_rows') if isinstance(link.get('source_rows'), list) else []
            if pl is not None and any(isinstance(i, str) and i in rows and has_amount(rows[i])
                                      and place(rows[i]) != place(pl) for i in linked):
                feedback.append(dict(customs_link=deepcopy(link),
                    problem='本关系已连到带金额字段的计价行，但未声明amount_row_id、amount_basis与amount_scope；'
                            '请依据原件补充，确无依据则留空。'))
            continue
        if claim['amount_row_id'] in merged_prices:
            continue  # 原件合并范围已经给出共享原额，无需复核空子格或重复的本行声明。
        pair = rows.get(claim['amount_row_id'])
        pl = rows.get(link.get('pl_row')) if isinstance(link.get('pl_row'), str) else None
        method = claim.get('amount_method')
        multiplication = (method.get('value') if isinstance(method, dict) else method) == '数量乘单价'
        if pair is not None and pl is not None and multiplication:
            # §16.9 only permits the original amount when the original row has no unit price.
            if ((has_declared_unit_price(pair[1]) or not has_amount(pair))
                    and not has_bound_multiplication(pair, pl, claim)):
                feedback.append(dict(customs_link=deepcopy(link), pricing_method=True,
                    problem='指定的数量乘单价未取得可核对的完整单价、本次出货数量及其与计价单位一致的原据。'
                            '已有普通单价不表示已证实完整含税单价。只复核此PL行与已选计价行：有完整同单位的可靠原据才保留乘法；若原行金额明确覆盖本次本行，改报本次行额并引用该格。'
                            '共享金额按实际共同范围声明、只计一次；部分出货不能采用整行原额。'
                            '不能用包装单位或数量巧合替代计价单位；两种路径均无依据就撤回计价字段。'))
        elif pair is not None and not has_amount(pair):
            feedback.append(dict(customs_link=deepcopy(link),
                problem='所选计价行没有已提取的金额事实。若实际源已给出有据的完整单价及同一计价单位，'
                        '可按本次数量乘单价并带原格、金额口径和范围；否则改指确有本次原额的实际计价行。'
                        '不能以包装装量、采购单原整量或无依据的价格补写；尚不明确时留空。'))
        scope = claim.get('amount_scope')
        if (scope.get('value') if isinstance(scope, dict) else scope) == '本行' and isinstance(link.get('pl_row'), str):
            own_row[claim['amount_row_id']].add(link['pl_row'])
    for amount_row, pl_rows in own_row.items():
        if len(pl_rows) > 1:
            feedback.append(dict(customs_link={'amount_row_id': amount_row, 'pl_rows': sorted(pl_rows)},
                problem='同一计价行被多个PL行声明为本行金额；请核对这些行是否同属本批及各自单据角色，'
                        '同一原额覆盖多行时改用共享计价组，无依据则留空。'))
    # A combined sheet's own-row amount fixes scope and pricing row; the basis is a business judgement.
    def has_basis(claim):
        basis = claim.get('amount_basis') if isinstance(claim, dict) else None
        return bool(basis.get('value') if isinstance(basis, dict) else basis)

    declared = {link.get('pl_row') for link in links if isinstance(link, dict) and has_basis(link.get('assessment'))} \
        if isinstance(links, list) else set()
    priced = {place(p) for p in rows.values() if p[0].get('role') == 'invoice' and has_amount(p)}
    missing = sorted(i for i, p in rows.items() if isinstance(i, str) and p[0].get('role') == 'pl'
                     and place(p) in priced and i not in declared and not has_basis(p[1].get('customs_assessment')))
    if missing:
        feedback.append(dict(customs_link={'pl_rows': missing},
            problem='这些PL行与同一物理行的Invoice金额格同行，执行器已确定本行范围与计价行；'
                    '请依据原件业务模式在customs_links中为其声明amount_basis，确无依据则留空。'))
    masters = {rid for rid, pair in rows.items() if pair[0].get('role') == 'product_master'}
    if masters:
        assessed = set()
        for link in links if isinstance(links, list) else ():
            if not isinstance(link, dict):
                continue
            linked = link.get('source_rows')
            if rejected_product_match(link) or (isinstance(linked, list) and any(
                    isinstance(rid, str) and rid in masters for rid in linked)):
                assessed.add(link.get('pl_row'))
        required = {'product_name', 'customs_unit', 'hs_code', 'material', 'use', 'supply_place'}
        missing_master = [rid for rid, (doc, row) in rows.items() if doc.get('role') == 'pl'
                          and rid not in assessed and not required.issubset(row.get('fields') or {})]
        if missing_master:
            feedback.append(dict(customs_link={'pl_rows': missing_master},
                problem='这些PL行未关联到本次已识别的报关品名信息表行。请逐行核对工厂和完整货描，'
                        '结合采购单品名、出货通知品名判断，只有同一工厂且同一种货才关联。'
                        '该工厂只有别的货时，即使只有一条记录也不要关联，不能用别的货补齐六项字段；'
                        '保留未知并说明该工厂缺哪种货。无法确定是同一种货也不强选。'
                        '匹配时用已给行ID，不把原工作表行号当行ID。'))
    if sources and isinstance(links, list) and links:
        feedback.extend(_row_evidence_feedback(documents, sources, relations, rows))
    return feedback


def customer_standards(review, relations):
    """Compatibility entry only: legacy customer tables have no audit authority."""
    if any(d.get('role') == 'customer_table' or d.get('customers')
           for d in review.documents.values()):
        review.detail('旧客户资料', '未纳入审核',
            '旧客户表及客户代号匹配不再控制审核；请使用内部出货通知。原输入保留。')
    return {}


def _select_measurement(review, doc, scope, kind, unit=None):
    rows = [m for m in doc.get('metrics', []) if isinstance(m, dict) and m.get('confirmed') is not False
            and m.get('scope') == scope and m.get('kind') == kind]
    if unit is not None:
        rows = [m for m in rows if unit_factor(text(m.get('unit')), kind, text(m.get('unit_basis')))[0] == unit]
    totals = [m for m in rows if m.get('aggregation') == 'total']
    components = [m for m in rows if m.get('aggregation') == 'component']
    source = review.sources[doc['source_id']]
    def read(m):
        try:
            return source.measurement(m, sheet=doc.get('sheet'))
        except MissingFormulaCache:
            raise
        except (ValueError, KeyError, TypeError) as error:
            raise ValueError(f"{source.name} / {json_text(m.get('ref'))}：{error}") from error
    if totals:
        values, missing = [], []
        for metric in totals:
            try:
                values.append(read(metric))
            except MissingFormulaCache:
                missing.append(source.location(metric.get('ref'), sheet=doc.get('sheet')))
        if missing:
            if not components or not all(m.get('components_complete') is True for m in components):
                raise MissingFormulaCache('原公式没有可用数字缓存，且未取得明确完整明细')
            detail_values = [read(m) for m in components]
            if len({v['location'] for v in detail_values}) != len(detail_values):
                raise ValueError('来源明细定位重复，不能重复累加')
            derived = _sum_values(detail_values)
            if not all(_adds_up(v, derived) for v in values):
                raise ValueError('来源TOTAL与明确完整明细计算矛盾')
            derived['location'] += '；明细推导值，未重算或改写原公式缓存：' + '；'.join(missing)
            return derived
        if len({(v['unit'], v['value']) for v in values}) != 1:
            raise ValueError('同一来源/范围的多个TOTAL互相矛盾，不择近采用')
        chosen = dict(values[0])
        chosen['location'] = '；'.join(dict.fromkeys(v['location'] for v in values))
        if components and any(m.get('components_complete') is True for m in rows):
            detail_values = [read(m) for m in components]
            if len({v['location'] for v in detail_values}) != len(detail_values):
                raise ValueError('来源明细定位重复，不能重复累加')
            total = _sum_values(detail_values)
            if not _adds_up(chosen, total):
                raise ValueError('PL/BL来源TOTAL与明确完整明细计算矛盾；不选择更接近另一侧的数值')
        return chosen
    if components and all(m.get('components_complete') is True for m in components):
        values = [read(m) for m in components]
        if len({v['location'] for v in values}) != len(values):
            raise ValueError('来源明细定位重复')
        return _sum_values(values)
    raise ValueError('未取得该范围的明确TOTAL或明确完整、不重复的明细')


def _adds_up(total, detail):
    """合计和明细按合计显示的位数比；表格存小数的尾差不算不同。"""
    return total['unit'] == detail['unit'] and (
        abs(total['value'] - detail['value']) <= Decimal('0.000001') or compare_numbers(total, detail)[0] == '一致')


def _sum_values(values):
    if not values:
        raise ValueError('本比较范围没有可用数据')
    if len(values) == 1:
        return dict(values[0])
    unit = values[0]['unit']
    if any(v['unit'] != unit for v in values):
        raise ValueError('单位不兼容，件、箱、托及不同计量口径不能混加')
    factors = {v['factor'] for v in values}
    if len(factors) == 1:
        factor = values[0]['factor']
        original_unit = values[0]['original_unit'] if len({v['original_unit'] for v in values}) == 1 else unit
        explicit_places = [v.get('places') for v in values]
        if all(p is not None for p in explicit_places):
            places = min(explicit_places)
            exact_general = False
        elif all(v.get('places') is not None or v.get('exact_general') for v in values):
            known = [v['places'] for v in values if v.get('places') is not None]
            places = min(known) if known else None
            exact_general = not known
        else:
            places = None
            exact_general = False
    else:
        places, factor, original_unit, exact_general = None, Decimal(1), '逐项见原值', False
    with localcontext() as ctx:
        ctx.prec = 80
        total = sum((v['value'] for v in values), Decimal(0))
    return dict(value=total,
                original=' + '.join(f"{v['original']} {v['original_unit']}" for v in values),
                original_unit=original_unit, unit=unit, factor=factor, places=places,
                exact_general=exact_general,
                location='；'.join(v['location'] for v in values), components=values)


def _side_measurement(review, group, selections, role, kind):
    if not isinstance(selections, list) or not selections:
        raise ValueError('缺少对应货物范围数据')
    by_cargo, seen = defaultdict(list), set()
    source_values = []
    for selector in selections:
        doc_id, scope, cargo = selector.get('document_id'), selector.get('scope'), selector.get('cargo_key')
        key = (doc_id, scope)
        if key in seen or doc_id not in group.get('bl_view_ids' if role == 'bl' else 'pl_ids', []) or not scope or not cargo:
            raise ValueError('比较范围重复、未明确或不属于本对应组')
        seen.add(key)
        doc = review.documents[doc_id]
        selected = _select_measurement(review, doc, scope, kind)
        by_cargo[cargo].append(selected)
        source_values.append(f"{doc.get('identity') or doc['source_name']}：{_quantity_original(selected)}（{selected['location']}）")
    values = []
    for views in by_cargo.values():
        if len({v['value'] for v in views}) != 1:
            raise ValueError('同货物多视图数据不一致，不自行决定版本优先级')
        chosen = dict(views[0])
        chosen['location'] = '；'.join(v['location'] for v in views)
        values.append(chosen)
    result = _sum_values(values)
    result['source_values'] = '\n'.join(source_values)
    return result


def compare_numbers(bl, pl):
    if bl.get('unit') != pl.get('unit'):
        raise ValueError('两侧单位不兼容，不能比较或换算包装关系')
    with localcontext() as ctx:
        ctx.prec = 80
        delta = bl['value'] - pl['value']
        bl_orig = _quantity_original(bl)
        pl_orig = _quantity_original(pl)
        if not delta:
            return '一致', delta, f'双方原值精确一致（BL {bl_orig}，对照 {pl_orig}）'
        candidates = []
        for label, value in (('BL', bl), ('对照', pl)):
            p = value.get('places')
            if p is not None:
                step = value['factor'] * Decimal(1).scaleb(-p)
                candidates.append((step, label, value))
        if not candidates:
            if bl.get('exact_general') and pl.get('exact_general'):
                coarser = dict(factor=Decimal(1), places=0, original_unit=bl.get('original_unit', ''))
            else:
                return '无法核对', delta, '底层数值不同；来源未提供可明确比较的显示精度（或为多项合计），不猜显示关系'
        elif len(candidates) == 1:
            other = pl if candidates[0][1] == 'BL' else bl
            if not other.get('exact_general'):
                return '无法核对', delta, '底层数值不同；其中一方未提供可明确比较的显示精度（或为多项合计），不猜显示关系'
            _, _, coarser = candidates[0]
        else:
            _, _, coarser = max(candidates, key=lambda item: item[0])
        quantum = Decimal(1).scaleb(-coarser['places'])
        left = (bl['value'] / coarser['factor']).quantize(quantum, rounding=ROUND_HALF_UP)
        right = (pl['value'] / coarser['factor']).quantize(quantum, rounding=ROUND_HALF_UP)
        bl_p = f"小数{bl['places']}位" if bl.get('places') is not None else ('未限定小数位' if bl.get('exact_general') else '未知')
        pl_p = f"小数{pl['places']}位" if pl.get('places') is not None else ('未限定小数位' if pl.get('exact_general') else '未知')
        coarser_desc = f"{coarser['original_unit']}小数{coarser['places']}位"
        if left == right:
            return '一致', delta, (f'按较粗显示精度（{coarser_desc}）四舍五入后一致；'
                                  f'BL原值 {bl_orig}（{bl_p}），对照原值 {pl_orig}（{pl_p}），底层差额 {delta}')
        return '差异', delta, (f'按较粗显示精度（{coarser_desc}）比较后仍有差异；'
                              f'BL原值 {bl_orig}（{bl_p}），对照原值 {pl_orig}（{pl_p}），底层差额 {delta}')


def _quantity_original(value):
    if value.get('components'):
        return ' + '.join(_quantity_original(part) for part in value['components'])
    raw, unit = text(value.get('original', value.get('value'))), text(value.get('original_unit'))
    return raw if not unit or comparable(raw).endswith(comparable(unit)) else f'{raw} {unit}'


def _display_measurement_unit(unit, measurement=None):
    if not unit.startswith('quantity:'):
        return unit
    measurement = measurement or {}
    originals = {text(item.get('original_unit')) for item in measurement.get('components') or (measurement,)}
    originals.discard('')
    if len(originals) == 1:
        return next(iter(originals))
    basis = unit.removeprefix('quantity:')
    return {'piece': '件', 'carton': '纸箱', 'pallet': '托盘', 'set': '套'}.get(basis, '')


def _quantity_display(value):
    if value.get('components'):
        total = f"{value['value']} {_display_measurement_unit(value['unit'], value)}".rstrip()
        return f"{total}（{len(value['components'])}项合计；原值位置见来源）"
    return _quantity_original(value)


def audit_quantities(review, group):
    from .audits import audit_group_quantities
    audit_group_quantities(review, group)


def audit_headers(review, group, standards=None):
    from .audits import audit_headers as current_audit_headers
    current_audit_headers(review, group)


def _header_verdicts(review, bl, draft, names):
    views = {bl['id'], *(view['id'] for view in review.bl_views(bl))}
    return {check.get('status') for check in review.relations.get('header_checks', []) or []
            if isinstance(check, dict) and check.get('bl_id') in views and check.get('field') in names
            and draft['id'] in (check.get('reference_ids') or [])}


def same_meaning(review, bl, draft, key):
    """这一项两边写法不同，但已核对意思相同。"""
    from .audits import _HEADER_ALIASES
    # 原表的“船名”栏可以连航次一起写；只说船名相同，不足以保留缺航次的原文。
    names = {'vessel_voyage'} if key == 'vessel' else {key, *_HEADER_ALIASES.get(key, ())}
    return (_destination_verdicts(review, bl, draft, key) or _header_verdicts(review, bl, draft, names)) == {'一致'}


def _apart_from_destination(review, draft, key):
    """原单据另写了目的地，这一栏确实是卸货港。"""
    values = [comparable(review.safe_field(draft, name)[0]) for name in (key, *DESTINATION_KEYS[:2])]
    return key == 'port_of_discharge' and any(value and value != values[0] for value in values[1:])


def _destination_verdicts(review, bl, draft, key):
    if key not in DESTINATION_KEYS or _apart_from_destination(review, draft, key):
        return set()
    return _header_verdicts(review, bl, draft, {'destination'})


def _header_change(review, bl, draft, key, value, old):
    """提单的值要不要写进原单据：write 写；same 意思相同，留原文；unknown 没有核对结论，留原文并由审核报告列出。"""
    if not old.strip():
        return 'write'
    plain = (lambda v: comparable(v.replace('/', ' '))) if key in VESSEL_KEYS else comparable
    if plain(value) == plain(old) or same_meaning(review, bl, draft, key):
        return 'same'
    if key in VESSEL_KEYS and plain(value).startswith(plain(old)):
        return 'write'  # 原单据只写了船名，补上航次。
    role = key.split('_')[0]
    names = (VESSEL_KEYS if key in VESSEL_KEYS else
             {key, role + '_name'} if role in {'shipper', 'consignee', 'notify'} else {key})
    found = _destination_verdicts(review, bl, draft, key) or _header_verdicts(review, bl, draft, names)
    return 'write' if '差异' in found else 'unknown'


def _source_key(review, bl, draft, key, old):
    """原单据上的目的地可能被识别成卸货港：和提单的卸货港不同时，用提单的交货地，不用中转港（规格 4.2）。"""
    if key not in DESTINATION_KEYS or not old.strip():
        return key
    def value(doc, name):
        return comparable(review.safe_field(doc, name)[0])
    if key == 'port_of_discharge' and value(bl, key) == comparable(old) or _apart_from_destination(review, draft, key):
        return key
    return next((name for name in ('place_of_delivery', 'final_destination') if value(bl, name)), key)


def _blocked_roles(review, draft, bls):
    blocked = {}
    for role in ('shipper', 'consignee', 'notify'):
        old_name, _ = review.safe_field(draft, f'{role}_name')
        old_address, _ = review.safe_field(draft, f'{role}_address')
        old_contact, _ = review.safe_field(draft, f'{role}_contact')
        for key, item in draft.get('fields', {}).items():
            if key.startswith(role + '_') and isinstance(item, dict):
                refs = item.get('ref') or {}
                targets = [t for t in draft.get('targets', []) if isinstance(t, dict) and key in (t.get('fields') or [])]
                # Preserve the whole party when the original field spans cells;
                # arbitrary reflow across cells could leave old address tails.
                if len(refs.get('cells') or []) > 1 or len(targets) > 1:
                    blocked[role] = '主体字段跨多格，当前不能保证完整重排；保留整个主体块，完整新值见补写记录'
        for bl in bls:
            new_name, _ = review.safe_field(bl, f'{role}_name')
            new_address, _ = review.safe_field(bl, f'{role}_address')
            new_contact, _ = review.safe_field(bl, f'{role}_contact')
            if new_name and comparable(new_name) != comparable(old_name) and not same_meaning(review, bl, draft, f'{role}_name'):
                if not new_address and (old_name or old_address):
                    blocked[role] = '新主体缺少地址，保留原信息块；不能拼接旧公司地址'
                elif old_contact and not new_contact:
                    blocked[role] = '主体改变但未取得新联系方式，保留原块；不能拼接旧主体联系方式'
            elif not new_name and (new_address or new_contact) and old_name:
                blocked[role] = '缺少BL主体身份，不能证明新地址/联系方式与原主体相同'
    return blocked


def container_seal_contains_own_type(doc, source, *, only_type=False):
    from re import escape, search

    fields = doc.get('fields') or {}
    seal, cabinet_type = fields.get('container_seal'), fields.get('container_type')
    if not isinstance(seal, dict) or not isinstance(cabinet_type, dict):
        return False
    seal_ref, type_ref = seal.get('ref'), cabinet_type.get('ref')
    if not isinstance(seal_ref, dict) or not isinstance(type_ref, dict):
        return False
    if only_type and any(item.get('document_id', doc.get('id')) != doc.get('id')
                         for item in (seal, cabinet_type, seal_ref, type_ref)):
        return False
    if source.workbook is None:
        same_location = seal_ref.get('page') is not None and seal_ref.get('page') == type_ref.get('page')
    else:
        same_location = (seal_ref.get('sheet', doc.get('sheet')) == type_ref.get('sheet', doc.get('sheet'))
                         and seal_ref.get('cell') is not None and seal_ref.get('cell') == type_ref.get('cell'))
    if not same_location:
        return False
    try:
        pair, _ = source.field_value(seal, sheet=doc.get('sheet'))
        stated_type, _ = source.field_value(cabinet_type, sheet=doc.get('sheet'))
    except (ValueError, KeyError, TypeError):
        return False
    if only_type:
        return bool(stated_type and comparable(pair) == comparable(stated_type))
    return bool(stated_type and search(r'(?<!\w)' + escape(stated_type.strip()) + r'\s*$', pair))


def unprotected_container_spacing(draft, source, target, before, prefix, suffix):
    if (target.get('fields') != ['container_seal'] or not prefix or not suffix
            or not before.startswith(prefix) or not before.endswith(suffix)
            or len(prefix) + len(suffix) >= len(before)):
        return False
    gap = before[len(prefix):-len(suffix)]
    if not gap.isspace() or (prefix[-1].isspace() and suffix[0].isspace()):
        return False
    return _retains_cabinet_type(draft, source, target, suffix) and text(
        source.workbook[target.get('sheet', draft.get('sheet'))][target['cell']].value) == before


def _retains_cabinet_type(draft, source, target, suffix):
    claim = draft.get('fields', {}).get('container_type')
    ref = claim.get('ref') if isinstance(claim, dict) else None
    sheet = target.get('sheet', draft.get('sheet'))
    if (not isinstance(ref, dict) or ref.get('cells') or ref.get('cell') != target.get('cell')
            or ref.get('sheet', draft.get('sheet')) != sheet):
        return False
    try:
        retained_type, _ = source.field_value(claim, sheet=sheet)
    except (ValueError, KeyError, TypeError):
        return False
    return bool(retained_type and retained_type in suffix)


def _empty_container_prefix(draft, source, target, before, prefix, suffix, *, single_bl=True):
    # For a pure insertion one overlapping space belongs to the retained suffix.
    overlap = len(prefix) + len(suffix) - len(before)
    if (overlap <= 0 or not single_bl or target.get('fields') != ['container_seal']
            or not prefix or not suffix or not before.startswith(prefix) or not before.endswith(suffix)):
        return prefix
    sheet = target.get('sheet', draft.get('sheet'))
    cell = target.get('cell')
    fields = draft.get('fields', {})
    if 'container_seal' in fields:
        claim = fields['container_seal']
        if (not isinstance(claim, dict) or claim.get('value') != ''
                or ('confirmed' in claim and claim['confirmed'] is not True)):
            return prefix
        ref = claim.get('ref')
        if (not isinstance(ref, dict) or ref.get('cells') or ref.get('cell') != cell
                or ref.get('sheet', draft.get('sheet')) != sheet):
            return prefix
    elif overlap != 1 or not _retains_cabinet_type(draft, source, target, suffix):
        return prefix
    if sum(isinstance(item, dict) and item.get('sheet', draft.get('sheet')) == sheet and item.get('cell') == cell
           for item in draft.get('targets', ())) != 1:
        return prefix

    shared = prefix[-overlap:]
    corrected = prefix[:-overlap]
    if shared.strip(' ') or corrected + suffix != before or text(source.workbook[sheet][cell].value) != before:
        return prefix
    return corrected


def _keeps_wording(review, bl, draft, key):
    new, old = (review.safe_field(doc, 'vessel_voyage' if key == 'vessel' and doc is bl else key)[0] for doc in (bl, draft))
    return not new or comparable(new) == comparable(old) or same_meaning(review, bl, draft, key)


def plan_updates(review, group):
    bls = [review.documents[i] for i in group['bl_ids']]
    for doc_id in group['invoice_ids'] + group['pl_ids']:
        draft = review.documents[doc_id]
        source = review.sources[draft['source_id']]
        if source.workbook is None:
            review.issue('原Invoice/PL不是可编辑Excel，未重建模板', source=source.name)
            continue
        review.eligible_sources.add(source.source_id)
        blocked = _blocked_roles(review, draft, bls)
        mapped = set()
        for target in draft.get('targets', []):
            if not isinstance(target, dict):
                review.issue('单个字段落点不可读取，保留其余明确字段', source=source.name)
                continue
            fields = target.get('fields', [])
            if not isinstance(fields, list) or any(not isinstance(key, str) for key in fields):
                fields = []
            row = dict(target_file=source.name, sheet=text(target.get('sheet', draft.get('sheet'))),
                       cell=text(target.get('cell')), field=' / '.join(FIELD_LABELS.get(k, k) for k in fields),
                       old=text(target.get('before')), new='', sources='', status='保留', reason='',
                       source_id=source.source_id, document_id=doc_id, _fields=fields)
            review.updates.append(row)
            try:
                if not fields or any(k not in FIELD_LABELS for k in fields):
                    raise ValueError('非授权补写字段或含义不明确，保留原值')
                mapped.update(fields)
                block = next((blocked[role] for role in blocked if any(k.startswith(role + '_') for k in fields)), None)
                old = text(target.get('before'))
                prefix, suffix = text(target.get('prefix')), text(target.get('suffix'))
                empty_overlap = len(prefix) + len(suffix) > len(old)
                if empty_overlap:
                    prefix = _empty_container_prefix(draft, source, target, old, prefix, suffix, single_bl=len(bls) == 1)
                if not old.startswith(prefix) or not old.endswith(suffix) or len(prefix) + len(suffix) > len(old):
                    raise ValueError('同格标签/其他字段的原文定位不匹配')
                if unprotected_container_spacing(draft, source, target, old, prefix, suffix):
                    raise ValueError('空柜封落点吞掉原标签和柜型的间隔；未改原格，请核对并保留原分隔')
                span = old[len(prefix):len(old) - len(suffix) if suffix else len(old)]
                # Insert within the original blank between a seal label and a
                # protected slash separator, preserving both original spaces.
                if (not span and fields == ['container_seal'] and len(bls) == 1
                        and prefix.endswith('  ') and suffix.startswith('/ ')
                        and _retains_cabinet_type(draft, source, target, suffix)):
                    prefix, suffix = prefix[:-1], prefix[-1:] + suffix
                separator = text(target.get('separator', '\n'))
                original_parts = [review.safe_field(draft, key)[0] for key in fields]
                if span and comparable(separator.join(original_parts)) != comparable(span):
                    raise ValueError('更新区段含未被明确分离的原内容，不覆盖标签、联系方式或其他字段')
                values, locations, source_keys, decided = [], [], set(), set()
                for bl in bls:
                    parts = []
                    provided = False
                    for key in fields:
                        # R1 explicitly permits vessel/voyage in the existing
                        # vessel/shipped-per field. This is a business mapping,
                        # not a filename, template label or coordinate rule.
                        source_key = ('vessel_voyage' if fields == ['vessel'] else
                                      _source_key(review, bl, draft, key, review.safe_field(draft, key)[0]))
                        source_keys.add(source_key)
                        value, locator = review.safe_field(bl, source_key)
                        if value and source_key == 'vessel_voyage':
                            mapped.update({'vessel', 'voyage', 'vessel_voyage'})
                            row['field'] = FIELD_LABELS[source_key]
                        if value:
                            provided = True
                            old_part = review.safe_field(draft, key)[0]
                            change = _header_change(review, bl, draft, key, value, old_part)
                            decided.add(change)
                            parts.append(value if change == 'write' else old_part)
                            locations.append(locator)
                        else:
                            old_part, old_loc = review.safe_field(draft, key)
                            if len(fields) == 1 or not old_part:
                                raise ValueError(f"BL缺少{FIELD_LABELS[key]}，原值/空白保留")
                            role = key.split('_')[0]
                            if role in {'shipper', 'consignee', 'notify'}:
                                old_name, _ = review.safe_field(draft, role + '_name')
                                new_name, _ = review.safe_field(bl, role + '_name')
                                if not old_name or comparable(old_name) != comparable(new_name):
                                    raise ValueError('缺失字段不能从未经确认同一主体的原块拼入')
                            parts.append(old_part)
                            locations.append(f'保留原值（非BL）：{old_loc}')
                    if not provided:
                        raise ValueError('未取得可补写的BL值')
                    values.append((bl, separator.join(parts)))
                row['new'] = '\n'.join(f"{b.get('identity') or b['source_name']}：{v}" for b, v in values)
                row['sources'] = '；'.join(dict.fromkeys(locations))
                if 'unknown' in decided and 'write' not in decided:
                    raise ValueError(NOT_CONCLUDED)
                if block:
                    raise ValueError(block)
                # A source-bound unresolved field must stay unresolved even if
                # its text is technically writable. Do not interpret reason prose.
                if original_parts and any(original_parts) and any(
                    isinstance(check, dict) and check.get('status') == '无法核对'
                    and check.get('bl_id') in {bl['id'] for bl in bls}
                    and doc_id in (check.get('reference_ids') or [])
                    and check.get('field') in set(fields) | source_keys
                    for check in review.relations.get('header_checks', []) or []
                ):
                    raise ValueError('该原字段与BL的语义对应仍未确定，保留原值')
                if empty_overlap and (len(values) != 1 or len(values[0][1].splitlines()) != 1):
                    raise ValueError('空柜封同格补写只有一个明确柜封来源时才能保留原边界')
                unique = {comparable(v) for _, v in values}
                if len(unique) == 1:
                    replacement = values[0][1]
                elif target.get('can_list_multiple') is True:
                    replacement = row['new']
                else:
                    raise ValueError('多个BL值不同，原栏位不能清楚承载多值关系，不取第一份覆盖')
                # 船名和航次之间的斜杠只是分隔；内容没变就保留客户单据原来的写法。
                spaced = (lambda v: v.replace('/', ' ')) if source_keys == {'vessel_voyage'} else (lambda v: v)
                kept = ''
                if comparable(spaced(replacement)) == comparable(spaced(span)):
                    replacement = span
                elif span.strip() and all(_keeps_wording(review, bl, draft, key) for bl in bls for key in fields):
                    replacement, kept = span, SAME_MEANING
                elif any(original_parts):
                    # Preserve the boundary of an existing value, not whitespace
                    # belonging to a connector around an empty component.
                    leading = span[:len(span) - len(span.lstrip())] if original_parts[0] else ''
                    trailing = span[len(span.rstrip()):] if original_parts[-1] else ''
                    replacement = leading + replacement.strip() + trailing
                row['new'] = prefix + replacement + suffix
                if row['new'] == old:
                    row['reason'] = kept or SAME_TEXT
                else:
                    row['status'] = '待写入'
                    row['_patch'] = dict(sheet=row['sheet'], cell=row['cell'], before=old,
                        prefix=prefix, suffix=suffix, replacement=replacement,
                        protected_ranges=draft.get('protected_ranges', []), protected_sheet=draft.get('sheet'),
                        party_blocks=[doc_id + ':' + role for role in ('shipper', 'consignee', 'notify')
                                      if any(k.startswith(role + '_') for k in fields)])
            except (ValueError, KeyError, TypeError) as error:
                row['reason'] = str(error)
                if not row['new']:
                    row['new'] = '；'.join(text(bl.get('fields', {}).get(key, {}).get('value'))
                                          for bl in bls for key in fields if isinstance(bl.get('fields', {}).get(key), dict))
        document_rows = [r for r in review.updates if r.get('document_id') == doc_id]
        for role in ('shipper', 'consignee', 'notify'):
            role_fields = {k for k in FIELD_LABELS if k.startswith(role + '_')}
            new_name, _ = review.safe_field(bls[0], role + '_name')
            old_name, _ = review.safe_field(draft, role + '_name')
            same_party = bool(new_name and old_name and (comparable(new_name) == comparable(old_name)
                                                         or same_meaning(review, bls[0], draft, role + '_name')))
            failed = any(r['status'] == '保留' and r['reason'] and r['reason'] not in (SAME_TEXT, SAME_MEANING)
                         and not (same_party and r['reason'].startswith('BL缺少'))
                         for r in document_rows if role_fields.intersection(r.get('_fields', [])))
            if new_name and not same_party:
                # Missing destinations only threaten atomicity when old content
                # would survive beside a changed identity. BL-only extra fields
                # remain reported as no destination; they do not invent a slot.
                failed |= any(k not in mapped and (review.safe_field(draft, k)[0]
                    or (isinstance(draft.get('fields', {}).get(k), dict)
                        and draft['fields'][k].get('value'))) for k in role_fields)
            if failed:
                for row in document_rows:
                    if doc_id + ':' + role in row.get('_patch', {}).get('party_blocks', []):
                        row.pop('_patch', None)
                        row['status'], row['reason'] = '保留', '主体块另有字段未能安全补写，整体保留，避免新旧信息拼接'
        for key in FIELD_LABELS:
            values = [review.safe_field(bl, key) for bl in bls]
            present = [(v, loc) for v, loc in values if v]
            if present and key not in mapped:
                review.updates.append(dict(target_file=source.name, sheet=text(draft.get('sheet')), cell='',
                    field=FIELD_LABELS[key], old='', new='；'.join(v for v, _ in present),
                    sources='；'.join(loc for _, loc in present), status='无落点',
                    reason='本次未形成已确认的原表补写位置，原值保留；不新增字段或改造模板', source_id=source.source_id))
        # Explicitly show the two alternatives instead of treating a generic
        # destination as the port of discharge.
        for bl in bls:
            delivery, location = review.safe_field(bl, 'place_of_delivery')
            if delivery:
                review.note('表头说明', location or bl.get('source_name', ''), '交货地说明',
                            f'提单交货地为 {delivery}，不直接代替卸货港。')


CUSTOMS_COLUMNS=(('po_number','PO单号'),('factory','工厂简称'),('product_name','报关品名'),('customs_unit','报关单位'),
    ('customs_amount','报关金额'),('customs_currency','币种'),('supply_place','货源地'),('hs_code','海关编码'),('material','材质'),
    ('use','用途'),('brand_status','品牌'),('brand','品牌名称'),('packaging','包装方式'),('customs_model','规格型号'),
    ('amount_basis','金额口径'),('amount_source','金额来源'),('customs_amount_confirmed','金额是否已确认'),
    ('pi_number','PI号'),('invoice_line','来源Invoice业务行号'),('po_line','来源PO业务行号'),('pl_source_row','来源箱单位置'))


def plan_customs_extensions(review,relations,procurement=None, *, existing_purchase_only=False):
    from openpyxl.utils.cell import range_boundaries,get_column_letter
    rows={row['id']:(doc,row) for doc in review.documents.values() for row in doc.get('customs_rows',[])}
    links=defaultdict(list)
    for link in relations.get('customs_links',[]) or []:
        if isinstance(link,dict) and link.get('pl_row') in rows:
            for rid in link.get('source_rows',[]):
                if rid in rows: links[link['pl_row']].append(rows[rid])
    def bound(doc,row,key):
        item=row.get('fields',{}).get(key)
        if not item: return '', ''
        source=review.sources[doc['source_id']]
        if key=='customs_amount' and source.workbook is not None:
            ref=item.get('ref',{});sheet=ref.get('sheet',doc.get('sheet'));cell=ref.get('cell')
            fact=source.facts.get((sheet,cell))
            if fact is None: raise ValueError('报关金额没有可核验单元格')
            try: return str(fact.numeric_value()),source.location(ref,sheet=sheet)
            except ValueError:
                if fact.is_formula: raise ValueError('报关金额公式没有可用缓存')
        return source.field_value(item,sheet=row['anchor'].get('sheet'),label=key)
    for doc in review.documents.values():
        if doc.get('role')!='pl' or not doc.get('customs_rows'): continue
        source=review.sources[doc['source_id']]
        if source.workbook is None: continue
        by_sheet=defaultdict(list)
        for row in doc['customs_rows']: by_sheet[row['anchor']['sheet']].append(row)
        for sheet,goods in by_sheet.items():
            ws=source.workbook[sheet];original_last=ws.max_column;header=doc.get('customs_header_row')
            if type(header) is not int or header<1 or header>ws.max_row or any(r['anchor']['row']==header for r in goods):
                review.issue('报关扩展缺少明确原表头行，未猜测位置',source=source.name);continue
            printed=ws.max_column
            if ws.print_area:
                try: printed=max(range_boundaries(part.split('!')[-1])[2] for part in str(ws.print_area).split(','))
                except ValueError: review.issue('原打印范围无法安全解释，未追加报关扩展',source=source.name);continue
            columns={};next_col=max(printed,ws.max_column)+1
            inherited_columns = set()
            for key,label in CUSTOMS_COLUMNS:
                existing=(doc.get('customs_columns') or {}).get(key)
                if existing_purchase_only and (key not in ('po_number', 'factory') or
                                              type(existing) is not int or not 1 <= existing <= original_last):
                    continue
                if (procurement is not None and key in {'po_number', 'factory'}
                        and type(existing) is int and 1 <= existing <= printed and existing <= original_last):
                    columns[key] = existing
                    inherited_columns.add(key)
                elif type(existing) is int and existing>printed and existing<=ws.max_column: columns[key]=existing
                else: columns[key]=next_col;next_col+=1
            def patch(row_no,key,new,where):
                coordinate=f'{get_column_letter(columns[key])}{row_no}'
                old=text(ws[coordinate].value) if columns[key]<=original_last else ''
                if old==new: return
                review.updates.append(dict(target_file=source.name,sheet=sheet,cell=coordinate,field=dict(CUSTOMS_COLUMNS)[key],
                    old=old,new=new,sources=where,status='待写入',reason='PL打印区外逐行报关扩展',_customs=True,source_id=source.source_id,document_id=doc['id'],
                    _patch=dict(sheet=sheet,cell=coordinate,before=old,prefix='',suffix='',replacement=new,
                        protected_ranges=[],party_blocks=[],customs_only=True,customs_extension=key not in inherited_columns,
                        original_max_column=original_last,print_boundary=printed)))
            for key, label in CUSTOMS_COLUMNS:
                if key not in columns or key in inherited_columns or columns[key] <= original_last and ws.cell(header, columns[key]).value not in (None, ''):
                    continue
                patch(header, key, label, '报关v1字段合同')
            for row in goods:
                purchase = (procurement or {}).get(row['id'])
                if purchase and purchase.get('zero'):
                    continue
                if purchase:
                    for issue in purchase['issues']:
                        review.note('报关采购关联', source.name, f"{sheet} 第 {row['anchor']['row']} 行", issue)
                for key,_ in CUSTOMS_COLUMNS:
                    if key not in columns:
                        continue
                    if purchase and key in {'po_number', 'factory', 'pi_number'}:
                        value = purchase[key]
                        if not value or key != 'pi_number' and not purchase['show_procurement']:
                            continue
                        existing = (ws.cell(row['anchor']['row'], columns[key]).value
                                    if columns[key] <= original_last else None)
                        if existing is not None and str(existing).strip():
                            if value in str(existing) or key != 'po_number' or purchase['original'][key]:
                                continue
                            if key in inherited_columns and str(existing) not in purchase['original'].get('source_reference', []):
                                review.note('报关采购关联', source.name, f"{sheet} 第 {row['anchor']['row']} 行",
                                            '原采购栏内容未证实为本行引用，保留原备注。')
                                continue
                            value = f"{existing} / {value}"
                        locations = '；'.join(dict.fromkeys(loc for _, loc in purchase['evidence'][key]))
                        patch(row['anchor']['row'], key, value, locations)
                        continue
                    if key=='pl_source_row':
                        patch(row['anchor']['row'],key,f"{source.name} / {sheet}!{row['anchor']['row']}",'原箱单物理位置，仅用于追溯');continue
                    candidates=[]
                    # Local PL wins; linked source facts fill only genuinely missing fields.
                    for other,goods_row in [(doc,row)]+links[row['id']]:
                        try:
                            v,loc=bound(other,goods_row,key)
                            if v: candidates.append((v,loc))
                        except (ValueError,KeyError,TypeError) as exc:
                            review.note('报关字段绑定', other.get('source_name', source.name), f"{sheet} 第 {row['anchor']['row']} 行", str(exc))
                    if not candidates: continue
                    if len({v for v,_ in candidates})>1:
                        review.note('报关字段冲突', source.name, f"{sheet} 第 {row['anchor']['row']} 行",
                                    f'报关扩展{DISPLAY_LABELS.get(key, key)}来源冲突，原字段保留，未强行覆盖')
                        continue
                    v=candidates[0][0]
                    patch(row['anchor']['row'],key,v,'；'.join(loc for _,loc in candidates))
                    if key=='customs_amount' and not any(goods_row.get('fields',{}).get('amount_source') for _,goods_row in [(doc,row)]+links[row['id']]):
                        patch(row['anchor']['row'],'amount_source','；'.join(loc for _,loc in candidates),'报关金额原值来源')
            review.eligible_sources.add(source.source_id)


def review_documents(documents, sources, relations, *, audit=True, headers=True, customs=True, procurement=None, existing_purchase_only=False):
    from .audits import audit_cargo, audit_unassigned, attach_notices
    review = Review(documents, sources)
    review.relations = relations
    for issue in relations.get('issues', []):
        review.note('关系对应', '跨文件对应', '模型补充说明', text(issue))
    review.groups = accepted_groups(review, relations)
    customer_standards(review, relations)
    associated = set()
    for group in review.groups:
        attach_notices(review, group)
        associated.update(group['invoice_ids'] + group['pl_ids'] + group['bl_ids']
                          + group.get('bl_view_ids', []) + group.get('shipping_notice_ids', []))
        # All aliases of a consumed logical BL are consumed, even when the
        # relation listed only one of its views.
        associated.update(i for i, representative in review.bl_representatives.items()
                          if representative in group['bl_ids'])
        review.overview.append(('对应范围', review.invoice_names(group), review.bl_names(group),
                                text(group.get('scope')), text(group.get('evidence'))))
        if audit:
            audit_headers(review, group)
            audit_quantities(review, group)
            audit_cargo(review, group)
        if headers:
            plan_updates(review, group)
        limitations = group.get('limitations')
        if isinstance(limitations, str):
            limitations = [limitations]
        for limitation in limitations if isinstance(limitations, list) else ():
            if not isinstance(limitation, str):
                continue
            review.note('对应范围', review.bl_names(group) or '整批', '未完成范围', text(limitation))
    if audit:
        audit_unassigned(review, associated)
    roles = {doc.get('role') for doc in documents}
    for role, label in [('invoice', 'Invoice'), ('pl', 'PL'), ('bl', 'BL')]:
        if role not in roles:
            review.issue(f'缺少可识别的{label}，本次不是完整单套完成')
    if customs:
        plan_customs_extensions(review, relations, procurement, existing_purchase_only=existing_purchase_only)
    if 'shipping_notice' not in roles:
        review.note('材料提示', '出货通知及对应说明', '未提供出货通知',
                    '未提供可识别出货通知；已有Invoice/PL对照继续，缺失字段不编造。')
    review.note('审核边界', '整批审核', '审核范围边界',
                '核对原件中的货物语义、分单位数量、毛重、体积及明确字段；仅确认的选项才可对照。'
                '不推定法律效力、签章或放行。关系未明汇总仅提醒，拼货/多抬头/重复或范围不同只列可能性，不认定原因。')
    return review
