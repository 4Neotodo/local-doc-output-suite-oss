"""§4.4 在合并前按发票选择出货单据；文件及原文仍全部登记。"""
from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path
import re

from . import implementation as core
from .pi_references import keys, zero
from .runtime_contracts import _item_sources, _reference_source, _retained_internal_issues, remap_result_sources


@dataclass
class Selection:
    pending: set = field(default_factory=set)
    placeholders: set = field(default_factory=set)
    replaced: dict = field(default_factory=dict)
    status: dict = field(default_factory=dict)
    issues: list = field(default_factory=list)

    def report_changes(self, before, after, entries, manual):
        def quantities(rows, invoice):
            return {key: core._quantity(Decimal(str(q))) if (q := row.get('采购出货数量')) not in (None, '') else '空'
                    for key, row in rows.items() if key.split('|', 1)[0] == invoice and row.get('采购订单号')}

        for invoice, name in self.replaced.items():
            old, new = quantities(before, invoice), quantities(after, invoice)
            changes = []
            for key in sorted(old.keys() | new.keys()):
                label = '采购单 ' + key.split('|', 1)[1]
                if old.get(key) != new.get(key):
                    changes.append(f'{label} 出货数量 {old.get(key, "新增")} → {new.get(key, "已移除")}')
                if entries.get(key, {}).get('采购出货数量') is not None:
                    changes.append(f'{label} 的 {new[key]} 是手工填写的，已保留，可能和新数量重复')
            changes.extend(manual.get(invoice, []))
            if changes:
                self.notice(invoice, '出货单据已替换，请核对', f'发票 {invoice} 已改用“{name}”：' + '；'.join(changes) + '。',
                            f'请核对。不该改的话，点“放弃本次结果”，从输入里移走“{name}”再处理。')

    def notice(self, ref, title, reason, action):
        self.issues.append(dict(scope='field', source_ref=ref, notice_level='important', notice_category='identity',
                                notice_title=title, reason=reason, suggested_action=action))


def trial_prior(prior, rename_map, changed):
    """各组只对照仍可复用的旧事实；其他组要重读的旧行已不在最新原文中。"""
    if not prior:
        return None
    old = remap_result_sources(prior, rename_map)
    kept = dict(old)
    for section in ('shipments', 'purchase_orders', 'payment_rules', 'logistics_records',
                    'customs_type_rules', 'historical_rows', 'unresolved'):
        kept[section] = [item for item in old[section] if not _item_sources(item) & changed]
    kept['documents'] = [doc for doc in old['documents'] if doc['source_name'] not in changed]
    kept['unresolved'] = _retained_internal_issues(old, kept)
    blocks = {block['block_id'] for item in kept['shipments'] for block in item['blocks']}
    orders = {item['purchase_order_no'] for item in kept['purchase_orders']}
    kept['matches'] = [m for m in old['matches'] if m['shipment_block_id'] in blocks and m['purchase_order_no'] in orders]
    return kept


def unique_block_ids(raw):
    """不同文件各从 B1 编起时区分来源，无法唯一指向的配对留给关系阶段。"""
    owners = defaultdict(list)
    for index, shipment in enumerate(raw.get('shipments') or []):
        for block in shipment.get('blocks') or []:
            owners[block.get('block_id')].append((index, shipment, block))
    for key, items in owners.items():
        if not key or len(items) == 1 or len({_source(s) for _, s, _ in items}) != len(items):
            continue
        for index, _, block in items:
            block['block_id'] = f'{index + 1}-{key}'
        kept = []
        for match in raw['matches']:
            if match['shipment_block_id'] == key:
                targets = [block for _, shipment, block in items if _invoice(shipment) == _invoice(match)]
                if len(targets) != 1:
                    continue
                match['shipment_block_id'] = targets[0]['block_id']
            kept.append(match)
        raw['matches'] = kept
        raw['unresolved'] = [item for item in raw['unresolved'] if item['source_ref'] != key]


def _invoice(item):
    return core.normalize_invoice_no(item['invoice_no'])


def _source(shipment):
    return next(iter(_item_sources(shipment)), None)


def _without(result, removed, names):
    if not result or not (removed or names):
        return result
    ids = {block['block_id'] for item in removed for block in item['blocks']}
    numbers = {_invoice(item) for item in removed}
    refs = ids | names | numbers | {item['invoice_no'] for item in removed}
    return {**result, 'shipments': [item for item in result['shipments'] if item not in removed],
            'matches': [m for m in result['matches'] if m['shipment_block_id'] not in ids],
            'unresolved': [u for u in result['unresolved'] if u['source_ref'] not in refs
                           and _reference_source(u['source_ref']) not in names]}


def _stamp(name):
    path = Path(name)
    match = re.fullmatch(r'(.+)_(\d{8})_(\d+)', path.stem)
    if not match:
        return name, 0, 0
    return match[1] + path.suffix, int(match[2]), int(match[3])


def _contents(shipment, *, with_refs=True):
    return Counter((block.get('item_no'), Decimal(str(block['quantity'])) if block.get('quantity') is not None else None,
                    block.get('sales_order_no') or shipment.get('sales_order_no'), block.get('purchase_order_no'),
                    (block.get('quantity_partition') or {}).get('total_quantity'), keys(block) if with_refs else None)
                   for block in shipment['blocks'] if not zero(block))


def _choose(options, active, batches):
    if len(options) == 1:
        return next(iter(options)), ''
    packing = {name for name, (_, kind) in options.items() if kind == 'packing_list'}
    unknown = {name for name, (_, kind) in options.items() if kind not in ('invoice', 'packing_list')}
    # 已明确的装箱单比漏标文件晚，或新来的唯一文件只与旧发票竞争，种类不影响先后。
    if unknown and (not packing or max(batches[n] for n in packing) <= max(batches[n] for n in unknown)):
        if not packing and len(unknown) == 1 and batches[next(iter(unknown))] > max(
                batches[n] for n in options.keys() - unknown):
            return next(iter(unknown)), ''
        return None, '没有分清哪份是装箱单'
    names = packing or set(options)
    latest = max(batches[name] for name in names)
    last = sorted(name for name in names if batches[name] == latest)
    if len(last) > 1 and len({_stamp(name)[0] for name in last}) == 1:
        last = [max(last, key=_stamp)]
    winner = max(last, key=lambda name: sum(bool(keys(b)) for b in options[name][0]['blocks'] if not zero(b)))
    goods = {block['item_no'] for block in options[winner][0]['blocks'] if block.get('item_no') and not zero(block)}
    for other in (names & active) - {winner}:
        if not any(block.get('item_no') in goods for block in options[other][0]['blocks'] if not zero(block)):
            return None, '没有相同的货品'
    for name in last:
        if name == winner:
            continue
        other, preferred = options[name][0], options[winner][0]
        known_refs = Counter({key: count for key, count in _contents(other).items() if key[-1]})
        if _contents(other, with_refs=False) != _contents(preferred, with_refs=False) or known_refs - _contents(preferred):
            return None, '内容不同，分不出哪份是后来的'
    return winner, ''


def select(prior, delta, active, known=None):
    """known 只含内容未变的登记。试合并和正式合并均不改传入的事实。"""
    known = known or {}
    selection = Selection()
    old = {_invoice(item): item for item in (prior or {}).get('shipments', [])}
    shipping = {d['source_name'] for d in delta['documents'] if d['role'] == 'shipping_document'}
    incoming = defaultdict(dict)
    mixed = defaultdict(set)
    seen = set()
    dropped, retired = [], []
    for item in delta['shipments']:
        sources = _item_sources(item)
        if not sources or not sources <= shipping:
            continue  # 来源错误仍由原来的校验处理。
        number = _invoice(item)
        if any((number, name) in seen for name in sources):
            raise core.ShippedPOValidationError(f'shipment.invoice_no duplicates {number!r} in one file')
        seen.update((number, name) for name in sources)
        if len(sources) > 1:
            mixed[number].update(sources)
            dropped.append(item)
            continue
        name = next(iter(sources))
        if name in known and not known[name].get('pending_selection') and name != _source(old.get(number, {})):
            dropped.append(item)
            selection.status[name] = '已由其他出货单据替换，不重复计算'
            continue
        if item['blocks'] and all(zero(block) for block in item['blocks']):
            dropped.append(item)
            selection.status[name] = '这份 PL 数量全是 0，没有替换'
            selection.notice(number, '整票出货数量为零', f'发票 {number}《{name}》这份 PL 数量全是 0，没有替换。',
                             '请核对本次出货数量和文件，更正后重新处理。')
            continue
        incoming[number][name] = item
    unread = shipping - {name for _, name in seen}
    for name in sorted(unread):
        selection.pending.add(name)
        selection.status[name] = '没有读出发票和货品，没有计入'
        selection.notice(name, '出货单据没有读出', f'“{name}”没有读出发票和货品，没有计入。',
                         '请核对文件内容，补全发票号和货品后重新处理。')
    for number in sorted(incoming.keys() | mixed.keys()):
        items = incoming[number]
        previous = old.get(number)
        original = _source(previous) if previous else None
        options = {name: (item, item.get('document_kind')) for name, item in items.items()}
        if original and original not in shipping:
            options[original] = previous, previous.get('document_kind', 'packing_list')
        batches = {name: known[name].get('first_seen_batch', 0) if name in known else
                   (0 if name == original and name not in shipping else float('inf')) for name in options}
        if mixed[number]:
            winner, reason = None, '明细引用了多份出货单据，不能分清各自的数量'
        else:
            winner, reason = _choose(options, active, batches)
        if not winner:
            involved = set(items) | mixed[number]
            selection.pending.update(involved)
            selection.status.update({name: '这份暂未计入，下次重新读取' for name in involved})
            names = '、'.join(f'“{name}”' for name in sorted(set(options) | involved))
            result = f'仍按“{original}”计算' if original else '这张发票先没有计入'
            if not original:
                selection.placeholders.add(number)
            action = '请点“放弃本次结果”，在“工作 → 检查工作区”点“打开”，移走不要的那份，再重新处理。'
            if reason == '没有相同的货品':
                remove = f'“{original}”' if original else '不要的那份'
                action = f'分柜的请移走散件，合到一个工作簿再导入；要用新的，请从输入里移走{remove}，再重新处理。'
            selection.notice(number, '出货单据需要核对', f'发票 {number} 的{names}{reason}，{result}。', action)
        else:
            for name, (_, kind) in options.items():
                if name != winner:
                    selection.status[name] = (f'用的是装箱单“{winner}”，发票不重复计算'
                                              if kind == 'invoice' and options[winner][1] == 'packing_list'
                                              else f'已由“{winner}”替换')
            if previous and winner in items:
                retired.append(previous)
                if winner != original or winner not in known:
                    selection.replaced[number] = winner
        dropped.extend(item for name, item in items.items() if name != winner)
    return (_without(prior, retired, {_source(item) for item in retired}),
            _without(delta, dropped, set(selection.status)), selection)
