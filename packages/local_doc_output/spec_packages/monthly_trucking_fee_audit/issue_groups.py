"""§6.5、§7.1、§9：同一组问题供概览、请款单和应用提示使用。"""
from __future__ import annotations

import re
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal

from .notices import make, rows_text


def _value(row, key):
    return (row.get('fields', {}).get(key, {}).get('v') or
            row['shipment'].get('pi' if key == 'order' else key, {}).get('v') or '')


def _vendor(candidate, bid):
    bill = next((b for b in candidate['bills'] if b['bill_id'] == bid), {})
    return (bill.get('vendor', {}).get('short') or candidate.get('names', {}).get(bid) or
            next((f['source_name'] for f in candidate.get('files', []) if f['file_id'] == bid), '原'))


def _location(rows, candidate):
    vendor = _vendor(candidate, rows[0]['bill_id'])
    text = rows_text(r['source_row'] for r in rows if r.get('source_row'))
    if text.count('工作表“') == 1:
        text = re.sub('^工作表“.*?”', '', text)
    return vendor + '账单' + text


def _short_list(rows, candidate, *, boxes=False):
    parts = defaultdict(list)
    for row in rows:
        for key, prefix in ((('container', '柜号 '), ('invoice', '')) if boxes else
                            (('invoice', ''), ('container', '柜号 '))):
            if value := _value(row, key):
                parts[prefix].append(value)
                break
        else:
            order = _value(row, 'order')
            parts['订单号 ' if order else ''].append(order or _location([row], candidate))
    return '、'.join(prefix + '、'.join(dict.fromkeys(values)) for prefix, values in parts.items())


def where(rows, candidate):
    bills = defaultdict(list)
    for row in rows:
        bills[row['bill_id']].append(row)
    parts = []
    for bid, items in bills.items():
        vendor = _vendor(candidate, bid)
        if len(items) > 3 and len(items) == sum(r['bill_id'] == bid for r in candidate['rows']):
            parts.append(f'{vendor}账单全部 {len(items)} 行')
        elif len(items) > 3:
            parts.append(_location(items, candidate))
        else:
            parts.append((vendor + ' ' if len(bills) > 1 else '') + _short_list(items, candidate))
    return '；'.join(parts)


@dataclass
class Issue:
    kind: str
    title: str
    rows: list
    text: str
    action: str
    level: str = '重要'
    details: list = field(default_factory=list)

    def notice(self):
        refs = [r['source_row'] for r in self.rows if r.get('source_row')]
        if self.kind in ('candidate', 'order', 'payer', 'date'):
            refs.extend(m['row_ref'] for r in self.rows for m in r['shipment']['matches'])
        return make(self.level, self.title, self.text, action=self.action, refs=dict.fromkeys(refs))


def _plain(text):
    # 只整理展示文字，依据编号、原始说明仍留在完整数据中。
    text = re.sub(r'(?<![A-Za-z0-9])R\d+(?![A-Za-z0-9])', '', text)
    return text.replace('折算', '按出货记录归到').replace('构成', '分项合计').replace('候选', '可能对应').strip()


def link_groups(candidate, rows, *, for_form=False):
    def location(items):
        return _short_list(items, candidate, boxes=True) if for_form else where(items, candidate)

    conflicts, partial = defaultdict(list), []
    for row in rows:
        sh = row['shipment']
        if sh.get('payer_conflict'):
            # 去掉原件坐标后，括号里的补充说明可能还以逗号开头。
            reason = re.sub(r'([（(])\s*[，,；;]\s*', r'\1', sh['payer_conflict'])
            conflicts[reason.replace('折算', '按出货记录归到')].append(row)
        if sh.get('order_match') == '部分相同' and sh['status'] == '对应':
            partial.append(row)
    if conflicts:
        text = '；'.join(f'{location(items)}：{reason}' for reason, items in conflicts.items())
        yield Issue('payer', '付款抬头和出货记录不同', [r for r in rows if r['shipment'].get('payer_conflict')],
                    text, '已按出货记录出单。要改的，先改出货记录【报关】栏再重新执行。')
    if partial:
        lines = []
        for row in partial:
            sh = row['shipment']
            number = re.search(r'\d+$', sh['matches'][0]['row_ref'])
            source = f'第 {number[0]} 行' if number else ''
            left = row['fields'].get('order', {}).get('v') or '未填'
            right = sh.get('pi', {}).get('v') or '未填'
            lines.append(f'{location([row])}：账单是 {left}，出货记录{source}是 {right}')
        yield Issue('order', '订单号和出货记录不完全一样', partial, '；'.join(lines), '已按这一行出单，请核对哪边写错了。')


def _accounts(candidate, rows):
    pending, affected = {}, []
    for row in rows:
        for a in row.get('allocations', []):
            if not Decimal(a['amount']) or a.get('account') is not None or a['mode'] == '唯一':
                continue
            key = row['bill_id'], a['mode'], tuple(a['candidates']), a.get('payee'), a['currency']
            items = pending.setdefault(key, [[], Decimal(0)])
            if row not in items[0]:
                items[0].append(row)
            items[1] += Decimal(a['amount'])
            if row not in affected:
                affected.append(row)
    if not pending:
        return
    lines, actions = [], []
    for (bid, mode, indices, payee, currency), (items, amount) in pending.items():
        accounts = next((b.get('accounts', []) for b in candidate['bills'] if b['bill_id'] == bid), [])
        choices = [a for a in accounts if a['index'] in indices]
        money = f'{amount:,.2f} ' + ('元' if currency == 'CNY' else str(currency or ''))
        if mode == '同类多户':
            labels = []
            for a in choices:
                bank = a['bank']['v'] or a.get('payee') or a['name']['v'] or '账户'
                tail = re.sub(r'\D', '', a['number']['v'] or '')[-4:]
                labels.append(bank + (f'（尾号 {tail}）' if tail else ''))
            who = f'收款方都是{payee}，' if payee else ''
            reason = f'{money}：{who}账单列了 {len(indices)} 个账户' + ('：' + '、'.join(labels) if labels else '')
            first = labels[0] if labels else '第一个账户'
            actions.append(f'请款单先填了{first}；要付其他账户的，在请款单上改。')
        else:
            reason = (f'{payee or "收款单位"}：{money}' if mode == '指定' else f'待指定账户的金额：{money}')
            actions.append('请核对收款信息，在请款单上填好账户。')
        lines.append(where(items, candidate) + '，' + reason)
    yield Issue('account', '不知道付到哪个账户', affected, '；'.join(lines), ''.join(dict.fromkeys(actions)))


def price_difference(fee):
    expected = fee['review'].get('expected')
    if expected is not None and fee.get('amount') is not None:
        return Decimal(fee['amount']) - Decimal(str(expected))
    return None


def _money(value, currency):
    return f'{abs(value):,.2f} ' + ('元' if currency == 'CNY' else str(currency or ''))


def _units(rows):
    boxes = set()
    for row in rows:
        value = _value(row, 'container')
        if not value:
            return len(rows), '行'
        boxes.update(x.strip() for x in re.split(r'[、,，;；\n]+', value) if x.strip())
    return len(boxes), '柜'


def _missing_summary(candidate, name, entries):
    bills = defaultdict(dict)
    for row, fee in entries:
        labels = bills[row['bill_id']].setdefault(row['row_id'], (row, set()))[1]
        labels.update(fee['review'].get('missing') or [name])
    counts = []
    for bid, by_row in bills.items():
        if len(by_row) == sum(r['bill_id'] == bid for r in candidate['rows']):
            continue
        projects = defaultdict(list)
        for row, labels in by_row.values():
            for label in sorted(labels):
                projects[name if label == name + '标准' else label].append(row)
        counts.extend((bid, label, *_units(rs)) for label, rs in projects.items())
    counts.sort(key=lambda x: -x[2])
    # 只有一个项目的账单不写成“1 项各…柜”，优先直接写出名称。
    single = {bid for bid in bills if sum(key == bid for key, *_ in counts) == 1}
    counts.sort(key=lambda x: x[0] not in single)
    # 一格共用六个名额，优先列影响柜数多的项目；长项目只整项移到尾数，不截断名称。
    for limit in range(min(6, len(counts)), -1, -1):
        lines = []
        for bid, by_row in bills.items():
            vendor = _vendor(candidate, bid)
            shown = [f'{label}（{count} {unit}）'
                     for key, label, count, unit in counts[:limit] if key == bid]
            more = defaultdict(list)
            for key, _, count, unit in counts[limit:]:
                if key == bid:
                    more[unit].append(count)
            if not shown and not more:
                lines.append(f'{vendor}账单全部 {len(by_row)} 行')
                continue
            for unit, values in more.items():
                span = str(min(values)) if min(values) == max(values) else f'{min(values)}–{max(values)}'
                each = '各 ' if len(values) > 1 else ''
                shown.append(('另有 ' if shown else '') + f'{len(values)} 项{each}{span} {unit}，见明细')
            lines.append(vendor + '：' + '、'.join(shown))
        text = '；'.join(lines)
        if len(text) <= 150 or not limit:
            return text


def _missing_details(title, name, entries, candidate):
    # 多标签费用的完整意见已列在规则或资料问题中，请款单不再逐个重复其中的加收项。
    by_label = defaultdict(list)
    for row, fee in entries:
        review = fee['review']
        if set(review['tags']) - {'缺计费依据', '价格差异'}:
            continue
        for label in review.get('missing') or ['']:
            if row not in by_label[label]:
                by_label[label].append(row)
    by_rows = {}
    for label, items in by_label.items():
        labels = by_rows.setdefault(tuple(r['row_id'] for r in items), (items, []))[1]
        if label and label not in (name, name + '标准'):
            labels.append(label)
    return [title + ('（' + '、'.join(labels) + '）' if labels else '') + '：' +
            _short_list(items, candidate, boxes=True) + '。' for items, labels in by_rows.values()]


def _in_yuan(fee):
    return (fee['currency']['v'] or '').strip().upper() in ('CNY', '人民币', 'RMB', '元', '¥', '￥')


def _document_charge(fee):
    # §6.5：批注明写的单证单价×份数＝金额仅作算术比较，不认定为收费标准。
    parts = fee.get('included', [])
    if fee['col'] != '报关费' or len(parts) != 1 or fee.get('amount') is None or not _in_yuan(fee):
        return ''
    text = re.sub(r'\s+', '', parts[0]['basis_text'])
    match = re.fullmatch(r'单证报关费?[：:]?(\d+(?:\.\d+)?)元?[*×](\d+)份?=(\d+(?:\.\d+)?)元?', text)
    if not match:
        return ''
    price, count, total = map(Decimal, match.groups())
    if price * count != total:
        return ''
    amount = Decimal(fee['amount'])
    def number(x):
        return str(int(x)) if x == int(x) else f'{x:f}'

    return (f'账单 {number(amount)} 元，{count} 份单证按 {number(price)} 元一份是 {number(total)} 元，'
            f'差 {number(abs(amount - total))} 元')


_REMAINDER = re.compile(r'余\s*(\d+(?:\.\d+)?)\s*元\s*(?:无说明|原单没写是什么费用)')


def _comment_gap(fee):
    # 仅摘录预审核已明确指出的批注合计差额，不能把批注直接当报价。
    if not fee.get('included'):
        return ''
    opinion = fee['review']['opinion']
    # 模型也会把差额写成独立一句“余…元无说明”。列原批注，不把部分加费倒推成总价。
    if fee['col'] == '拖车费' and '基价' in opinion:
        return ''
    residual = _REMAINDER.search(opinion)
    if residual and fee.get('amount') is not None and _in_yuan(fee):
        listed = '、'.join(p['parts'].replace('；', '、') for p in fee['included'])
        amount = str(fee['amount']).removesuffix('.00')
        return f'账单 {amount} 元，批注列出{listed}，差 {residual[1]} 元'
    for clause in re.split('[。；]', opinion):
        if '元' not in clause or not re.search(r'批注|构成|合计', clause):
            continue
        if re.search(r'(?:相差|差|多|少)\s*\d+(?:\.\d+)?\s*元', clause):
            return _plain(clause[clause.index('账单'):] if '账单' in clause else clause)
    return ''


def unclear_opinion(point):
    return f'因无法判定{point}，该项无结论。'


def _questions(candidate, tag, entries):
    questions = defaultdict(list)
    for row, fee in entries:
        review = fee['review']
        question = _plain(review.get('point', '')).rstrip('。？；')
        if fee['col'] == '报关费' and tag == '规则未明' and '单证' in review['opinion'] and (
                '份数' in question or '按柜' in review['opinion'] and '按票' in review['opinion']):
            question = '是否按单证份数收'
        questions[question].append((row, fee))
    lines = []
    for question, pairs in questions.items():
        summary, locations = [], []
        for row, fee in pairs:
            # 05 把账单与分项金额不同的算式放在首句；不把分项合计当作已确认的报价。
            opinion = _plain(fee['review']['opinion'])
            difference = _comment_gap(fee)
            if comparison := _document_charge(fee):
                summary.append(f'{where([row], candidate)}：{comparison}')
            elif difference:
                summary.append(f'{where([row], candidate)}：{difference}')
            elif not question and tag == '规则未明' and fee['col'] == '报关费':
                summary.append(f'{where([row], candidate)}：{opinion.rstrip("。")}')
            elif row not in locations:
                locations.append(row)
        if locations:
            summary.append(where(locations, candidate))
        if tag == '规则未明' and question:
            lines.append('；'.join(summary) + '。' + unclear_opinion(question))
        else:
            lines.append((question + '：' if question else '') + '；'.join(summary))
    if tag == '规则未明':
        return '\n'.join(lines), ''
    topics = '、'.join(q for q in questions if q)
    if not topics:
        return '；'.join(lines), '请核对。'
    action = '请确认' + topics
    action += '。' if tag == '资料差异' else '，确认后补进报价文件。'
    return '；'.join(lines), action


def _fee_groups(candidate, rows):
    buckets = defaultdict(list)
    gaps = defaultdict(list)
    for row in rows:
        for fee in row.get('fees', []):
            review = fee.get('review')
            if not review or review['ok']:
                continue
            name = fee['col'] if fee['col'] != '其他费用' else fee['item']
            if not set(review['tags']).intersection(('规则未明', '资料差异', '规则冲突')):
                if gap := _comment_gap(fee):
                    gaps[gap].append(row)
            for tag in dict.fromkeys(review['tags'] or ['其他问题']):
                diff = price_difference(fee) if tag == '价格差异' else None
                if diff:
                    key = ('price', name, '多收' if diff > 0 else '少收', fee['currency']['v'])
                elif tag == '缺票据':
                    for project in review.get('missing') or [name]:
                        buckets['receipt', project, tag, None].append((row, fee))
                    continue
                elif tag == '缺计费依据':
                    key = ('missing', name, '', None)
                else:
                    key = ('other', name, tag if tag in ('规则冲突', '规则未明', '重量单位未明', '资料差异', '价格差异', '依据待复核') else '其他问题', None)
                buckets[key].append((row, fee))
    for (kind, name, tag, currency), entries in buckets.items():
        items = list({id(row): row for row, _ in entries}.values())
        parts, detail = defaultdict(list), defaultdict(list)
        action = '请核对。'
        if kind == 'price':
            title = name + '比标准' + tag
            total = Decimal(0)
            for row, fee in entries:
                diff = price_difference(fee)
                total += diff
                parts[diff].append(row)
                detail[diff, Decimal(str(fee['review']['expected']))].append(row)
            text = '；'.join(f'{tag} {_money(d, currency)}：{where(rs, candidate)}' for d, rs in parts.items())
            if tag == '多收':
                vendors = list(dict.fromkeys(_vendor(candidate, row['bill_id']) for row in items))
                action = f'请向{"、".join(vendors)}核对，共多收 {_money(total, currency)}。'
            details = [f'{title} {_money(d, currency)}（标准 {std:,.2f}）：{_short_list(rs, candidate, boxes=True)}。'
                       for (d, std), rs in detail.items()]
        elif kind == 'receipt':
            title = name + tag
            action = '请向拖车行要票据核对。'
            text = where(items, candidate)
            # 另有规则或资料疑点时，请款意见已逐笔列出核票事项，避免重复。
            separate = [row for row, fee in entries if not set(fee['review']['tags']) - {'缺票据', '价格差异'}]
            details = [f'{title}：{_short_list(separate, candidate, boxes=True)}。{action}'] if separate else []
        elif kind == 'missing':
            title = name + '没有收费标准'
            text = _missing_summary(candidate, name, entries)
            details = _missing_details(title, name, entries, candidate)
            action = ''
        else:
            title = name + tag
            text = where(items, candidate)
            for row, fee in entries:
                opinion = _plain(fee['review']['opinion'])
                if _REMAINDER.search(opinion) and _comment_gap(fee):
                    opinion = _REMAINDER.sub(r'差 \1 元，原单未说明用途', opinion)
                if name == '报关费' and '单证' in opinion:
                    opinion = re.sub('按柜还是按票|按票还是按柜', '是否按单证份数收', opinion)
                detail[opinion].append(row)
            details = [f'{_short_list(rs, candidate, boxes=True)}：{reason.rstrip("。；")}。' for reason, rs in detail.items()]
            if tag in ('规则未明', '资料差异', '规则冲突'):
                text, action = _questions(candidate, tag, entries)
        yield Issue(kind, title, items, text, action, details=details)
    if gaps:
        items = list({id(r): r for rs in gaps.values() for r in rs}.values())
        text = '；'.join(f'{where(rs, candidate)}：{gap}' for gap, rs in gaps.items())
        yield Issue('comment', '账单金额和批注合计不同', items, text, '请向拖车行核对差额。',
                    details=[f'{_short_list(rs, candidate, boxes=True)}：{gap}。' for gap, rs in gaps.items()])


def days_apart(row):
    left = row.get('fields', {}).get('load_date', {}).get('v')
    right = row['shipment'].get('load_date', {}).get('v')
    if left and right:
        try:
            return abs((date.fromisoformat(left[:10]) - date.fromisoformat(right[:10])).days)
        except ValueError:
            return None


def _possible_orders(candidate, rows):
    pairs, located, unspecified, details = [], [], [], []
    for row in rows:
        left = row.get('fields', {}).get('order', {}).get('v')
        right = row['shipment'].get('pi', {}).get('v')
        label = _short_list([row], candidate, boxes=True)
        if left and right:
            located.append(row)
            pairs.append(f'{left} → {right}')
            label += f'：账单 {left}，出货记录 {right}'
        else:
            unspecified.append(row)
        details.append(label)
    text = []
    if pairs:
        comparison = '订单号（账单 → 出货记录）：' + '；'.join(pairs)
        prefix = where(located, candidate) + '，'
        text.append(prefix + comparison if len(prefix + comparison) <= 150 else comparison)
    if unspecified:
        text.append(where(unspecified, candidate))
    return Issue('candidate', '只能大致对应出货记录', rows, '；'.join(text), '请核对订单号写法。', '一般',
                 ['只能大致对应出货记录：' + '；'.join(details) + '。请核对订单号写法。'])


def groups(candidate, rows, *, for_form=False):
    yield from _accounts(candidate, rows)
    fees = list(_fee_groups(candidate, rows))
    yield from (i for i in fees if i.kind == 'price')
    factory, missing, possible, weights = [], [], [], []
    dates, notes = defaultdict(list), defaultdict(lambda: defaultdict(list))
    for row in rows:
        sh = row['shipment']
        scopes = {s['scope_id'] for s in row.get('scopes', []) if Decimal(s['original'])}
        if sh.get('external_factory', {}).get('v') and any(
                a['scope_id'] in scopes and a['source'] == '默认' for a in row['allocations']):
            factory.append(row)
        if not _value(row, 'invoice'):
            missing.append(row)
        if sh['status'] == '候选':
            possible.append(row)
        days = days_apart(row)
        if days:
            dates[days].append(row)
        # 逐费意见另有归类；旧回答中已经在对应、订单和日期组展示的句子不再复述。
        residual = row.get('opinion', '')
        for f in row.get('fees', []):
            review = f.get('review', {})
            if not review.get('ok') and review.get('opinion'):
                reason = review['opinion']
                line = reason if reason.startswith(f['item']) else f"{f['item']}：{reason}"
                residual = residual.replace(line, '', 1)
        for line in re.split(r'[\n。]+', residual):
            line = line.strip()
            if not line:
                continue
            if line.startswith('账单货重 ') and '出货记录货重' in line:
                weights.append(row)
                continue
            if days and '装柜日期' in line and '出货记录' in line:
                continue
            if sh['status'] == '候选' and ('出货对应为候选' in line or '订单号' in line and '出货记录' in line):
                continue
            if sh.get('order_match') == '部分相同' and sh['status'] == '对应' and '订单号' in line and '出货记录' in line:
                continue
            title, _, explanation = line.partition('：')
            if not explanation or len(title) > 18:
                title = '发票备注的路线和起运港不同' if '发票备注' in line and '起运港' in line else '其他问题'
                explanation = line
            notes[_plain(title)][_plain(explanation)].append(row)
    if factory:
        default = all(not Decimal(s['difference']) for r in factory for s in r['scopes'])
        situation = '现在全部算我方承担。' if default else '未写明的部分按默认规则分摊。'
        affected = _short_list(factory, candidate, boxes=True) if for_form else where(factory, candidate)
        yield Issue('factory', '可能要和外厂分摊', factory, affected,
                    situation + '要分摊的，在原账单后附栏写上我方各抬头金额，再重新执行。')
    yield from link_groups(candidate, rows, for_form=for_form)
    if weights:
        yield Issue('weight', '货重不一致', weights, where(weights, candidate), '请核对账单和出货记录的货重。',
                    details=[_short_list([r], candidate, boxes=True) + '：' + r['row_opinion'] for r in weights])
    yield from (i for i in fees if i.kind != 'price')
    for title, reasons in notes.items():
        items = list({id(r): r for rs in reasons.values() for r in rs}.values())
        text = '；'.join(f'{where(rs, candidate)}：{line}' for line, rs in reasons.items())
        action = '请看明细里的审核意见。'
        if '发票' in title:
            if '品名' in title:
                action = '请确认发票应写哪个品名。'
            elif '路线' in title or '起运港' in title:
                action = '请确认发票应写哪条路线。'
            else:
                action = '请确认发票应填写的内容。'
        yield Issue('row', title, items, text, action,
                    details=[f'{title}（{_short_list(rs, candidate, boxes=True)}）：{line}。' for line, rs in reasons.items()])
    if dates:
        items = [r for days in sorted(dates) for r in dates[days]]
        text = '；'.join(f'相差 {days} 天：{where(dates[days], candidate)}' for days in sorted(dates))
        details = [f'装柜日期相差 {days} 天：{_short_list(dates[days], candidate, boxes=True)}。请确认是不是同一票。'
                   for days in sorted(dates)]
        yield Issue('date', '装柜日期和出货记录不同', items, text, '请确认是不是同一票。', '一般', details)
    if missing:
        yield Issue('invoice', '没填发票号', missing, where(missing, candidate) + '，出货记录里也没填',
                    '请在出货记录补填；请款单文件名先写“无Invoice”。', '一般')
    if possible:
        yield _possible_orders(candidate, possible)
