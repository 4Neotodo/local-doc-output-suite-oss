"""把逐项核对记录整理成使用者要看的结果：结论、问题、没能核对的、改了什么、一致的（规格 4.4）。

审核报告和工作页都从这里取，说法和项数保持一致。程序怎么核对的过程只留在处理记录里。
"""
from __future__ import annotations

from collections import OrderedDict
from decimal import Decimal, InvalidOperation
import re

from .business import DESTINATION_KEYS, SAME_MEANING, SAME_TEXT, UNDECIDED, _keeps_wording, _quantity_original
from .evidence import comparable, text

ROLE_NAMES = {'bl': '提单', 'invoice': 'Invoice', 'pl': '箱单', 'shipping_notice': '出货通知'}
_ITEMS = OrderedDict((
    ('invoice_number', 'Invoice 号'), ('shipper', '发货人'), ('consignee', '收货人'), ('notify', '通知方'),
    ('port_of_loading', '装运港'), ('destination', '目的地'), ('port_of_discharge', '卸货港'),
    ('place_of_receipt', '收货地'), ('vessel_voyage', '船名航次'), ('container_seal', '柜号／封号'),
    ('container_type', '柜型'), ('数量', '数量'), ('毛重', '毛重'), ('体积', '体积'), ('cargo', '货名'),
    ('marks', '唛头'), ('freight_term', '运费条款'), ('forwarder', '货代'),
))
_KEYS = {
    'marks_and_numbers': 'marks', 'shipping_marks': 'marks', 'shipping_mark': 'marks', 'marks': 'marks',
    'place_of_delivery': 'destination', 'final_destination': 'destination', '货物内容': 'cargo', '货物内容覆盖': 'cargo',
    '出货通知柜型': 'container_type', 'notify_relation': 'notify',
    **{key: 'forwarder' for key in ('forwarding_agent', 'forwarding_agent_name', 'forwarder_name',
                                    'forwarder_address', 'forwarder_contact')},
}
_PARTS = {'name': '', 'address': '地址', 'contact': '联系方式'}
# 没有对照资料也要告诉使用者的项目；其他项目没有对照就不列。
_ALWAYS = {'shipper', 'consignee', 'notify', 'port_of_loading', 'destination', 'port_of_discharge', 'vessel_voyage',
           'container_seal', 'container_type', '数量', '毛重', '体积', 'cargo', 'marks', 'freight_term'}
_UNITS = {'quantity:package': '件数', 'quantity:carton': '箱数', 'quantity:pallet': '托数'}
_BLOCKED = (('富文本', '这一格有多种字体，程序不能改。需要一致时请手工改。'),
            ('无法可靠容纳', '这一格放不下新的内容。需要一致时请手工改。'),
            ('多个BL值不同', '几份提单写的不一样，这一格只能写一个。请手工改。'),
            ('缺少地址', '提单只有新的名称、没有地址，整块没有改，避免新名称配旧地址。请手工改。'),
            ('联系方式', '提单没有写新的联系方式，整块没有改。请手工改。'),
            ('跨多格', '这一块分在几个格子里，程序不能保证改完整。请手工改。'),
            ('避免新旧信息拼接', '同一块里有一项改不了，整块没有改。请手工改。'))


def _short(value, limit=150):
    value = re.sub(r'\s*\n\s*', '\n', text(value)).strip()
    return value if len(value) <= limit else value[:limit - 1] + '…'


def _number(raw):
    """表格里存的 33.07620299999999、332.0 按看得懂的写法显示，提单原文不改。"""
    try:
        value = Decimal(raw)
    except InvalidOperation:
        return raw
    if value == value.to_integral_value() and re.search(r'\.0$', raw):
        return format(value.quantize(Decimal(1)), 'f')
    if -value.as_tuple().exponent > 3:
        return format(value.quantize(Decimal('0.001')).normalize(), 'f')
    return raw


def show(value):
    if not isinstance(value, dict):
        return _short(value)
    if value.get('components'):
        unit = text(value['components'][0].get('original_unit'))
        return f"{_number(text(value['value']))} {unit}（{len(value['components'])} 项合计）".replace('  ', ' ')
    return _quantity_original({**value, 'original': _number(text(value.get('original', value.get('value'))))})


def _cells(found):
    points = [re.fullmatch(r'([A-Z]{1,3})(\d+)', cell.strip()).groups() for cell in found.split(',')]
    columns = {column for column, _ in points}
    rows = sorted(int(row) for _, row in points)
    if len(columns) == 1:
        span = f'{rows[0]}–{rows[-1]}' if len(rows) > 1 else rows[0]
        return f'第 {span} 行 {points[0][0]} 列'
    return '、'.join(f'第 {row} 行 {column} 列' for column, row in points[:3]) + ('等' if len(points) > 3 else '')


class _Names:
    def __init__(self, review):
        self.review = review
        self.docs = review.documents
        self.count = {}
        for doc in self.docs.values():
            leader = review.bl_representatives.get(doc['id'], doc['id'])
            self.count.setdefault(doc.get('role'), set()).add(leader)

    def doc(self, ident):
        doc = self.docs.get(ident) or {}
        name = ROLE_NAMES.get(doc.get('role'), '资料')
        if len(self.count.get(doc.get('role'), ())) > 1:
            name += f"（{text(doc.get('identity')).strip() or doc.get('source_name')}）"
        return name

    def place(self, ident, location):
        """“箱单“Container 1”表，第 8 行 H 列”“提单第 1 页 MEASUREMENT 栏”。"""
        doc = self.docs.get(ident) or {}
        source = self.review.sources.get(doc.get('source_id'))
        if source is None or not location:
            return ''
        found = []
        for prefix, tail in re.findall(r'(单位：)?' + re.escape(source.name) + r' / (.+?)(?=；|\n|$)', text(location)):
            sheet = re.fullmatch(r'(.*) / ([A-Z]{1,3}\d+(?:, ?[A-Z]{1,3}\d+)*)', tail)
            page = re.fullmatch(r'第(\d+)页 / (.*)', tail)
            place = (f'“{sheet[1]}”表，{_cells(sheet[2])}' if sheet else
                     f'第 {page[1]} 页 {_short(re.split("[：:]", page[2])[0], 30)}' if page else '')
            if place and not prefix and place not in found:
                found.append(place)
        return f"{self.doc(ident)}{'；'.join(found[:2])}" if found else self.doc(ident)

    def values(self, refs):
        """按原值归并：“Invoice、箱单：X”。"""
        grouped = OrderedDict()
        for ident, value, _ in refs:
            grouped.setdefault(show(value), []).append(self.doc(ident))
        return [('、'.join(dict.fromkeys(names)), value) for value, names in grouped.items()]


def _status(row):
    if row['status'] == '差异':
        return 'problem'
    if text(row['_key']).endswith('（关系未明汇总）'):
        return 'same' if row['status'] == '提示' else 'missing'  # 合计相同，只是没能分票
    if row['status'] == '一致':
        return 'same'
    refs = {comparable(show(value)) for _, value, _ in row['_refs']}
    if row['status'] == '无法核对' and len(refs) > 1 and not isinstance(row['_refs'][0][1], dict):
        return 'clash'  # Invoice 和箱单自己就写得不一样
    return 'undecided' if refs else 'missing'


def _merge(rows):
    """同一票同一项目的几条核对记录并成一条；有问题的优先，其次没能判断的。"""
    order = {'problem': 0, 'clash': 1, 'undecided': 2, 'same': 3, 'missing': 4}
    rows = sorted(rows, key=lambda pair: order[pair[0]])
    worst = rows[0][0]
    return worst, [row for status, row in rows if status == worst]


def _freight(value):
    said = comparable(value)
    prepaid = 'prepaid' in said or '预付' in said
    collect = 'collect' in said or '到付' in said
    if prepaid == collect:
        return ''  # 两种都出现（例如未读准勾选项）与两种都没读到一样，不能确定。
    return '预付' if prepaid else '到付'


def _freight_hint(review, group, value):
    for ident in (*group.get('invoice_ids', ()), *group.get('pl_ids', ())):
        term = text((review.documents[ident].get('fields', {}).get('trade_term') or {}).get('value')).strip()
        found = re.search(r'\b(EXW|FCA|FAS|FOB|CFR|CNF|CIF|CPT|CIP|DAP|DPU|DAT|DDP)\b', term.upper())
        if found and _freight(value):
            usual = '到付' if found[1] in {'EXW', 'FCA', 'FAS', 'FOB'} else '预付'
            name = ROLE_NAMES[review.documents[ident]['role']]
            if usual != _freight(value):
                return f'{name} 写的是 {_short(term, 40)}，这种条款的海运费通常是{usual}，提单印的却是{_freight(value)}，请向货代确认。'
            return ''
    return ''


def _unwritten_rows(review, ident, key):
    """箱单合计是 SUM 公式时，找出写了毛重（或体积）却没写这一项的货物行：合计里少了它们。"""
    kind, other = {'体积': ('volume', 'gross_weight'), '毛重': ('gross_weight', 'volume')}.get(key, ('', ''))
    doc = review.documents[ident]
    source = review.sources.get(doc.get('source_id'))
    if not kind or source is None or source.workbook is None:
        return ''
    found = {}
    for metric in doc.get('metrics') or ():
        ref = metric.get('ref') if isinstance(metric, dict) and metric.get('aggregation') == 'total' else None
        if isinstance(ref, dict) and metric.get('kind') in (kind, other):
            sheet, cell = ref.get('sheet', doc.get('sheet')), text(ref.get('cell'))
            value = source.workbook[sheet][cell].value if sheet in source.workbook.sheetnames and re.fullmatch(r'[A-Z]{1,3}\d+', cell) else None
            total = re.fullmatch(r'=SUM\(([A-Z]{1,3})(\d+):\1(\d+)\)', text(value).replace('$', '').upper())
            if total:
                found[metric['kind']] = (sheet, total[1], int(total[2]), int(total[3]))
    if len(found) < 2 or found[kind][0] != found[other][0]:
        return ''
    sheet, column, first, last = found[kind]
    page, beside = source.workbook[sheet], found[other][1]
    rows = [n for n in range(first, last + 1) if page[f'{column}{n}'].value is None and page[f'{beside}{n}'].value is not None
            and not any(f'{column}{n}' in area for area in page.merged_cells.ranges)]
    return '、'.join(map(str, rows[:6])) + ('等' if len(rows) > 6 else '') if rows else ''


def _difference(review, names, row, item):
    """数量、毛重、体积不同时：差多少，先看哪一份。"""
    _, left, _ = row['_at']
    delta = abs(left['value'] - row['_refs'][0][1]['value'])
    same_as_bl = [ident for ident, value, _ in row['_refs'] if value['value'] == left['value']
                  or show(value).split()[0] == show(left).split()[0]]
    own = [ident for ident, _, _ in row['_refs'] if review.documents[ident]['role'] != 'shipping_notice']
    unit = text(left.get('original_unit')) if left.get('factor') == 1 else ''
    note = f'相差 {_number(format(delta.normalize(), "f"))} {unit}'.rstrip() + '。' if delta else ''
    for ident in own:
        rows = _unwritten_rows(review, ident, _KEYS.get(text(row['_key']), text(row['_key'])))
        if rows and row['_refs'][0][1]['value'] < left['value']:
            return f'{note}{names.doc(ident)}第 {rows} 行没有写{item}，合计里没有算进去。请先补上，再和提单对一次。'
    agree = '、'.join(names.doc(i) for i in same_as_bl)
    other = '、'.join(dict.fromkeys(names.doc(i) for i in own if i not in same_as_bl))
    if agree and other:
        return f'{note}{agree}与提单相同，请先核对{other}的{item}。'
    return f'{note}请核对哪一份写对了；提单错了请让货代改提单。'


_FIX = {
    'freight_term': '请确认是预付还是到付。提单错了请让货代改提单。',
    'container_type': '请核对最终订的是哪种柜型，把写错的那份改正。',
    'marks': '请核对 PO 号有没有漏写或写错。提单错了请让货代改提单。',
    'cargo': '请核对提单货名。提单错了请让货代改提单。',
}


def _unused_total(review, names, main, key, item):
    """对照单据写了这个数、程序却没有采用时，说清为什么；真的没读到才说没读到。"""
    said = [note['reason'] for note in review.recognition_notes if note['stage'] == '审核范围' and note['subject'] == key]
    if any('明细计算矛盾' in reason for reason in said):
        return f'{main}的{item}合计和各行加起来对不上，没有拿来核对。'
    if any('多个TOTAL' in reason or '多个整票' in reason or '原值冲突' in reason for reason in said):
        return f'{main}上有几个不一样的{item}合计，不知道该用哪一个。'
    if any('未定位到具体单元格' in reason or reason.startswith('这份单据的数没有采用') for reason in said):
        return f'没有读准{main}上的{item}。'
    return f'{main}没有读到可以对照的{item}。'


def _checked_items(review, names, details):
    """(票, 项目) → 合并后的状态和原始记录。"""
    rows = OrderedDict()
    parties = OrderedDict()
    for row in details:
        key = text(row['_key'])
        if key.endswith('（逐BL）') or key in {'材料/对应关系', '旧客户资料', '同号来源汇总', '出货通知对应'}:
            continue
        ticket = row['bl_number'] if len(names.count.get('bl', ())) > 1 else ''
        party = re.fullmatch(r'(shipper|consignee|notify)_(name|address|contact)', key)
        if party:
            parties.setdefault((ticket, party[1]), {}).setdefault(party[2], []).append((_status(row), row))
            rows.setdefault((ticket, party[1], ''), [])
            continue
        total = key.removesuffix('（关系未明汇总）')
        unit = ''
        if total == '数量':
            left = row['_at'][1] if row['_at'] else {}
            unit = (_UNITS.get(left.get('unit')) if isinstance(left, dict) else None) or (f"数量（{row['unit']}）" if row.get('unit') else '件数')
        rows.setdefault((ticket, _KEYS.get(key, total), unit), []).append((_status(row), row))
    for (ticket, role), parts in parties.items():
        # 地址、联系方式没有对照的不用提；名称没有对照才算这一项没核对。
        found = [(status, {**row, '_part': _PARTS[part]}) for part in _PARTS for status, row in parts.get(part, ())
                 if status != 'missing' or part == 'name' and not any(s != 'missing' for p in parts.values() for s, _ in p)]
        rows[(ticket, role, '')].extend(found)
    order = list(_ITEMS)
    return sorted(((key, *_merge(found)) for key, found in rows.items() if found),
                  key=lambda item: (item[0][0], order.index(item[0][1]) if item[0][1] in order else len(order)))


def row_key(rows):
    return text(rows[0]['_key']).removesuffix('（关系未明汇总）')


def _pair(names, rows, side):
    lines = []
    for row in rows:
        part = f"{row['_part']}：" if row.get('_part') else ''
        if side == 'bl':
            value = show(row['_at'][1]) if row['_at'] else _short(row['bl'])
            lines.append(part + value)
        else:
            lines.extend(part + value for value in dict.fromkeys(show(v) for _, v, _ in row['_refs']))
    return '\n'.join(dict.fromkeys(line for line in lines if line))


def _goods(review, idents):
    return sum(len(review.documents[i].get('cargo') or ()) for i in idents if i in review.documents)


def _changes(review, names):
    found, problems = OrderedDict(), set()
    for row in review.updates:
        if row.get('_customs') or not row.get('cell') or row.get('document_id') not in review.documents:
            continue
        doc = review.documents[row['document_id']]
        written = row['status'] == '已写入'
        if not written:
            if (row['status'] == '无落点' or not row['new'] or row['reason'] in (SAME_TEXT, SAME_MEANING)
                    or row['reason'].startswith('BL缺少') or '仍未确定' in row['reason']):
                continue
            group = next((g for g in review.groups if doc['id'] in g['invoice_ids'] + g['pl_ids']), None)
            fields = row.get('_fields') or []
            if group is None or not fields or all(_keeps_wording(review, review.documents[i], doc, key)
                                                  for i in group['bl_ids'] for key in fields):
                continue
        fields = row.get('_fields') or []
        label = '、'.join(dict.fromkeys(_ITEMS.get(_party(key) or _KEYS.get(key, key), row['field']) for key in fields)) or row['field']
        note = '' if written else next((plain for mark, plain in _BLOCKED if mark in row['reason']),
                                       '程序不能可靠地改这一格。需要一致时请手工改。')
        where = f"{'最终 Invoice' if doc['role'] == 'invoice' else '最终箱单'}"
        if len(names.count.get(doc['role'], ())) > 1:
            where += f"（{text(doc.get('identity')).strip() or doc['source_name']}）"
        if not written:
            where += f"，“{row['sheet']}”表，{_cells(row['cell'])}"
        key = (label, _short(row['old'], 200) or '（空）', _short(row['new'], 200) if written else '（没有改成）', note)
        found.setdefault(key, []).append(where)
        if written:
            problems.update(_party(k) or _KEYS.get(k, k) for k in fields)
    return ([dict(item=k[0], old=k[1], new=k[2], where='、'.join(dict.fromkeys(files)), note=k[3]) for k, files in found.items()],
            problems)


def _party(key):
    found = re.fullmatch(r'(shipper|consignee|notify)_\w+', key)
    return 'vessel_voyage' if key in {'vessel', 'voyage'} else 'destination' if key in DESTINATION_KEYS else found and found[1]


_UNGROUPED = (('PL载明Invoice号', '箱单和 Invoice 写的 Invoice 号不同，柜号、封号也不能证明它们是同一票'),
              ('BL载明Invoice号', '提单写的 Invoice 号和本批的 Invoice 不同'),
              ('明确不同收货主体', '提单和 Invoice 的收货人不是同一家，单据上也没有别的对应依据'),
              ('多个候选', '本批有多份单据，提单上没有写 Invoice 号，分不清对应哪一份'),
              ('同号BL', '有几份提单号码相同、内容不同，不知道该用哪一份'),
              ('缺少明确Invoice', '没有找到能和提单对上的 Invoice'))


def merge_unread(unread):
    """原因和办法相同的文件并成一条：[(《A》《B》, 原因, 办法)]。"""
    merged = {}
    for item in unread:
        merged.setdefault((item['why'], item['action']), []).append(f"《{item['name']}》")
    return [(''.join(names), why, action) for (why, action), names in merged.items()]


def build_findings(review, *, unread=(), notice_folder='内部出货通知（可选）'):
    """unread：没有读成的文件 [dict(name, why, action, folder)]。"""
    names = _Names(review)
    snapshot, review.details = review.details, list(review.details)
    try:
        return _build(review, names, snapshot, list(unread), notice_folder)
    finally:
        review.details = snapshot


def _build(review, names, details, unread, notice_folder):
    roles = names.count
    has_notice = bool(roles.get('shipping_notice'))
    grouped = {i for g in review.groups for key in ('invoice_ids', 'pl_ids', 'bl_ids', 'bl_view_ids', 'shipping_notice_ids')
               for i in g.get(key) or ()}
    notice_linked = any(i in grouped for i, d in review.documents.items() if d.get('role') == 'shipping_notice')
    main = [ROLE_NAMES[role] for role in ('invoice', 'pl') if roles.get(role)]
    several = len(roles.get('bl', ())) > 1 or len(roles.get('invoice', ())) > 1 or len(roles.get('pl', ())) > 1
    changes, changed = _changes(review, names)
    problems, todo, same, absent, uncompared = [], [], [], [], []

    if roles.get('bl') and main:
        for (ticket, key, unit), status, rows in _checked_items(review, names, details):
            row = rows[0]
            loose = row['scope'].startswith('尚未明确对应')
            if loose and several and '关系未明汇总' not in text(row['_key']):
                continue  # 还分不清哪份对哪份，逐项比对没有意义；只比合计
            item = unit or _ITEMS.get(key, row['field'])
            if key == 'invoice_number':
                item = f"{names.doc(row['_refs'][0][0])}的 Invoice 号"
            if '关系未明汇总' in text(row['_key']) and several:
                item += '合计'
            title = f'{item}\n提单 {ticket}' if ticket else item
            bl = _pair(names, rows, 'bl')
            if key == 'freight_term' and _freight(bl):
                bl += f'（{_freight(bl)}）'
            refs = [ref for r in rows for ref in r['_refs']]
            places = [names.place(*r['_at'][::2]) for r in rows if r['_at']] + [names.place(i, loc) for i, _, loc in refs]
            places = '\n'.join(dict.fromkeys(p for p in places if p))
            reason = _short('；'.join(dict.fromkeys(r['_reason'] for r in rows if r['_reason'])), 80)
            if status == 'missing' and key not in _ALWAYS:
                continue
            if status in {'problem', 'clash'}:
                other = '\n'.join(f'{who}：{value}' for who, value in names.values(refs)) or f"{'、'.join(main)}合计：{_short(row['reference'])}"
                if key == 'invoice_number':
                    right, wrong = text(row['bl']).strip(), text(row['reference']).strip()
                    who = names.doc(row['_refs'][0][0])
                    lost = f'少了后 {len(right) - len(wrong)} 位。' if right.startswith(wrong) else ''
                    fix = f'{lost}请在{who}上改成 {right}，再发客户。' if who.startswith('箱单') else f'{lost}请核对哪一个对；提单错了请让货代改提单。'
                    left = f'Invoice：{right}'
                elif key == 'cargo':
                    left, other = f'提单：{_goods_text(bl)}', f'{"、".join(dict.fromkeys(names.doc(i) for i, _, _ in refs))}：{_goods(review, [refs[0][0]])} 行货物'
                    fix = f'{reason}{"" if reason.endswith("。") or not reason else "。"}{_FIX["cargo"]}'
                else:
                    left = '提单：' + bl
                    if key == 'freight_term':
                        other = '\n'.join(f'{line}（{_freight(line)}）' if _freight(line) else line for line in other.split('\n'))
                    if status == 'clash':
                        fix = f'{"、".join(dict.fromkeys(names.doc(i) for i, _, _ in refs))}自己写得不一样，请先改成一致。'
                    elif row['_at'] and isinstance(row['_at'][1], dict) and refs:
                        fix = _difference(review, names, row, unit or item)
                    else:
                        fix = _FIX.get(key, '请核对哪一份写对了。提单错了请让货代改提单。')
                        if key != 'freight_term' and reason and len(reason) <= 40:
                            fix = f'{reason.rstrip("。")}。{fix}'
                    if key in changed:
                        fix += '最终单据已按提单写。'
                problems.append(dict(item=title, left=left, right=other, where=places, action=fix, key=key))
            elif status == 'same':
                other = names.values(refs)
                shown = '\n'.join(value + ('（出货通知）' if who.startswith('出货通知') else '') for who, value in other) or _short(row['reference']) or '（单据不写这一项）'
                if '关系未明汇总' in text(row['_key']):
                    reason = '只核对了合计，没能分票核对'
                at = row['_at'][1] if row['_at'] else None
                if isinstance(at, dict) and not reason and refs and any(value['value'] != at['value'] for _, value, _ in refs):
                    reason = '四舍五入后相同'
                if key == 'cargo':
                    bl, shown, reason = _goods_text(bl), f'{_goods(review, [refs[0][0]]) if refs else 0} 行货物', '按货物大类核对'
                same.append(dict(item=title, left=bl, right=shown, note=reason, key=key))
            elif status == 'undecided':
                other = '\n'.join(f'{who}：{value}' for who, value in names.values(refs))
                todo.append(dict(item=title, left=_goods_text(bl) if key == 'cargo' else bl, key=key, missing='',
                    why=(_goods_unsure(reason) if key == 'cargo' else f'两边写法不同，程序判断不了是不是一个意思。\n{other}'),
                    action='请对照看一下；不是一个意思的，把写错的那份改正。'))
            else:
                hint = _freight_hint(review, _group_of(review, row), bl) if key == 'freight_term' else ''
                if (unit or key in {'毛重', '体积'}) and not roles.get('pl'):
                    uncompared.append(f'{item}：{bl}' + (f'（提单 {ticket}）' if ticket else ''))
                    continue
                if unit or key in {'毛重', '体积', 'cargo'}:
                    why, missing = _unused_total(review, names, '、'.join(main), row_key(rows), item) if key != 'cargo' else _goods_unsure(reason), ''
                    action = f'请打开{main[-1]}，自己和提单对一下。'
                    if key != 'cargo' and not bl:  # 提单上有这个数，只是没有读准；不能说成箱单没有
                        why, action = f'没有读准提单上的{item}。', f'请打开提单，自己和{main[-1]}对一下，或重新处理一次。'
                elif not has_notice:
                    absent.append(item)
                    why, missing = f'{"、".join(main)}不写这一项，要用出货通知核对。', '内部出货通知'
                    action = f'放入“{notice_folder}”后重新处理，或自己确认提单写得对不对。'
                else:
                    # 出货通知的勾选有时认不准，不能说成通知上没有写。
                    why = (f'没有从 {"、".join(main)}和出货通知上读到这一项。' if notice_linked else
                           f'{"、".join(main)}不写这一项；放了出货通知，但看不出它是不是这一票的。')
                    missing, action = '', '请打开出货通知看一下（有的是打勾选的），自己和提单对一下。' if notice_linked else '请自己确认提单写得对不对。'
                todo.append(dict(item=title, left=bl, why=why, missing=missing, action=hint + action, key=key))

    if uncompared:
        todo.insert(0, dict(item='、'.join(dict.fromkeys(line.split('：', 1)[0] for line in uncompared)), left='\n'.join(uncompared),
            why='这次没有读到箱单，没有数可以对照。', missing='箱单', key='pl',
            action='请看箱单有没有放、有没有读成，再重新处理；或打开箱单，自己和提单对一下。'))
    loose = [i for i, d in review.documents.items() if d.get('role') == 'bl' and i not in grouped]
    leaders = list(dict.fromkeys(review.bl_representatives.get(i, i) for i in loose))
    if leaders and main:
        why = next((plain for reason in review.ungrouped for mark, plain in _UNGROUPED if mark in reason),
                   '单据上没有找到能证明是同一票的内容')
        todo.insert(0, dict(item='单据对应', left='\n'.join(text(review.documents[i].get('identity')) or review.documents[i]['source_name'] for i in leaders),
            why=f'看不出提单和哪份 Invoice、箱单是同一票：{why}。', missing='相同的柜号和封号，或写明对应关系的出货通知',
            action='请核对几份单据的柜号、封号和 Invoice 号；改正后重新处理。', key='relation'))
    if roles.get('bl') and review.groups:
        for ident, doc in review.documents.items():
            if doc.get('role') in {'invoice', 'pl'} and ident not in grouped and not leaders:
                todo.append(dict(item='单据对应', left='', why=f"{ROLE_NAMES[doc['role']]}《{doc['source_name']}》没有对上任何一份提单。",
                                 missing='', action='不属于本批的请移走；属于本批的请核对柜号、封号和 Invoice 号。', key='relation'))
    for name, why, action in merge_unread(unread):
        todo.append(dict(item='没有读成的文件', left='', why=f'{name}{why}', missing='', action=action, key='file'))
    for entry in review.todos:
        todo.append(entry)
    return _conclude(review, names, dict(problems=problems, todo=todo, same=same, changes=changes, absent=absent),
                     roles, main, has_notice, unread)


def _goods_unsure(reason):
    return '没能判断两边是不是同一类货' + (f'：{reason.rstrip("。")}。' if reason else '。')


def _goods_text(value):
    return _short('、'.join(line.strip() for line in text(value).split('\n') if line.strip()), 200)


def _group_of(review, row):
    return next((g for g in review.groups if row['_at'] and row['_at'][0] in g['bl_ids']), {})


def _conclude(review, names, result, roles, main, has_notice, unread):
    problems, todo, same = result['problems'], result['todo'], result['same']
    p, t = len(problems), len(todo)
    folders = {item['folder'] for item in unread}
    def lost(role):
        folder = {'bl': 'draft_bl', 'shipping_notice': 'customer_and_scope'}.get(role, 'drafts_and_bl')
        # 出货通知文件夹里有没读成的文件时，它可能就是放错位置的这一份。
        return '没有读成' if folder in folders else '没有读到' if 'customer_and_scope' in folders else '没有放'
    if not roles.get('bl'):
        level, head = 'none', '无法审核：' + {'没有读成': '提单没有读成'}.get(lost('bl'), lost('bl') + '提单')
        result['todo'] = [entry for entry in todo if entry['key'] == 'file']
        line = {'没有读成': '提单放进去了，但没有读成，原因见下面。', '没有读到': '有文件没有读成，原因见下面。'}.get(
            lost('bl'), '没有提单可以核对。放入提单后重新处理。')
    elif not main:
        failed = lost('pl') != '没有放'
        level, head = 'none', '无法审核：' + ('Invoice、箱单没有读成' if failed else '没有可以对照的 Invoice 或箱单')
        line = '提单已经读到，但 Invoice、箱单没有读成，原因见下面。' if failed else '提单已经读到，但没有 Invoice 或箱单可以对照。'
    else:
        done = f'发现 {p} 个问题' if p else '没有发现问题'
        level = 'partial' if t else 'problem' if p else 'ok'
        head = f'部分完成审核：{done}，{t} 项没能核对' if t else f'审核完成：{done}'
        line = f'已核对 {p + len(same)} 项：{len(same)} 项一致' + (f'，{p} 项有问题。' if p else '。')
        if not p and not same:
            level, head, line = 'none', '无法审核：没有一项能够核对', '原因见下面。'
        if result['absent']:
            line += f'没有放出货通知，{"、".join(dict.fromkeys(result["absent"]))}没能核对。'
    def listed(role):
        found = [text(d.get('identity')).strip() or d['source_name'] for i, d in review.documents.items()
                 if d.get('role') == role and review.bl_representatives.get(i, i) == i]
        return '、'.join(dict.fromkeys(found)) if found else lost(role)
    pl, notice = len(roles.get('pl', ())), len(roles.get('shipping_notice', ()))
    documents = '　｜　'.join([f"提单 {listed('bl')}", f"Invoice {listed('invoice')}",
                              f'箱单（{pl} 份）' if pl else f"箱单：{lost('pl')}", f'出货通知（{notice} 份）' if notice else f"出货通知：{lost('shipping_notice')}"])
    return dict(result, level=level, headline=head, line=line, documents=documents)
