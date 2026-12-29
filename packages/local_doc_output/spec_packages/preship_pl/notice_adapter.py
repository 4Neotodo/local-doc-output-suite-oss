"""把逐行判定转为既有用户提醒合同；提醒不阻断输出，也不替用户裁决。"""
from __future__ import annotations

from local_doc_output.phase_b.user_notices import notice, report, source_location

MISSING = {'PI_MISSING', 'NO_CLUE', 'CODE_NO_BASIS', 'FACTORY_NAME_MISSING'}
CONFLICT = {'PO_FACTORY_CONFLICT', 'TABLE_CONFLICT', 'FACTORY_CELL_CONFLICT', 'CODE_CONFLICT', 'FACTORY_CLUE_CONFLICT'}
# 与是哪个PI无关的原因：不同PI的行也合并，单号列在正文里
ACROSS_PI = {'NO_CLUE': '没有采购PO和工厂信息，补不了', 'SPLIT_SHIPMENT': '分批出货的单号按同一张订单查表'}
SUPPLEMENT = {'NO_CLUE', 'CODE_NO_BASIS', 'FACTORY_NAME_MISSING'}


def _outcome(decision, issue):
    parts = []
    if decision.get('po_existing'):
        parts.append('原采购PO保留')
    if decision.get('po_action') == 'fill':
        parts.append('已补采购PO')
    if issue['code'] in {'FACTORY_NAME_MISSING', 'FACTORY_CELL_CONFLICT'}:
        parts.append('工厂简称保持原样')
    elif decision.get('factory_action') == 'fill':
        parts.append('已补工厂简称')
    if not parts:
        parts.append('本行保持原样，未补采购PO和工厂简称')
    return '；'.join(parts)


def _candidate_text(issue):
    candidates = issue.get('candidates') or []
    if not candidates:
        return ''
    labels = []
    for item in candidates:
        if isinstance(item, dict):
            rows = item.get('rows') or []
            where = '、'.join(f"{r['file']}·{r['sheet']}第{r['row']}行" for r in rows[:3])
            labels.append(f"{item.get('po')}（{where}）" if where else str(item.get('po')))
        else:
            labels.append(str(item))
    return '。可能对应的采购PO有 ' + '、'.join(labels)


def _delivery_sources(decision):
    seen, result = set(), []
    for item in decision.get('evidence', []):
        key = (item['file'], item['sheet'], item['row'])
        if key in seen:
            continue
        seen.add(key)
        result.append(source_location(item['file'], sheet=item['sheet'], row=item['row']))
    return result


def _row_ranges(numbers):
    """[6, 7, 8, 10] → '6–8、10'"""
    spans = []
    for number in sorted(numbers):
        if spans and number == spans[-1][1] + 1:
            spans[-1][1] = number
        else:
            spans.append([number, number])
    return '、'.join(str(a) if a == b else f'{a}–{b}' for a, b in spans)


def _same_cause(rows):
    """规格第6节：原因、单号和处理结果都相同的行合并成一条提示；与PI无关的原因跨PI合并。"""
    found = {}
    for decision in rows:
        codes = {issue['code'] for issue in decision['issues']}
        for issue in decision['issues']:
            if issue['code'] == 'SPLIT_SHIPMENT' and 'NO_CLUE' in codes:
                continue  # 这行没有可用来查表的信息，按哪个号查都不影响结果
            if issue['code'] in ACROSS_PI:
                found.setdefault((issue['code'], '', issue['reason'], _outcome(decision, issue)), []).append((decision, issue))
                continue
            ids = '，'.join(x for x in (f'PI {decision["pi"]}' if decision.get('pi') else '',
                                         f'PO {"、".join(decision["po_existing"])}' if decision.get('po_existing') else '') if x)
            detail = issue.get('reason', '')
            if issue.get('table'):
                detail += f'（交期管理表：{issue["table"]}）'
            if issue.get('reason_detail'):
                detail += '：' + issue['reason_detail']
            key = (issue['code'], ids, detail + _candidate_text(issue), _outcome(decision, issue))
            found.setdefault(key, []).append((decision, issue))
    return found


def build_notices(files, overview):
    """files: [{'name','sheets':[{'sheet','columns':(first,second),'rows':[decision...]}]}]"""
    items = []
    history, history_sources = [], []
    for file in files:
        for sheet in file['sheets']:
            first, second = sheet['columns']
            filled_po = sum(d['po_action'] == 'fill' for d in sheet['rows'])
            filled_name = sum(d['factory_action'] == 'fill' for d in sheet['rows'])
            count = sheet.get('product_count', len(sheet['rows']))
            by_order = {}
            for d in sheet['rows']:
                if d.get('historical_factory') and d['po_action'] == 'fill':
                    by_order.setdefault((d['evidence'][0]['supplier'], d['po_final']), []).append(d['row'])
                    history_sources.append(source_location(file['name'], sheet=sheet['sheet'], row=d['row']))
            for (supplier, order), numbers in by_order.items():
                history.append(f'《{file["name"]}》“{sheet["sheet"]}”表第{_row_ranges(numbers)}行：{supplier}，已补采购PO {order}')
            items.append(notice(
                level='explanation', category='recognition', kind='info',
                field='补写结果', title='出货前PL补写结果',
                message=f'「{file["name"]}」·「{sheet["sheet"]}」：共{count}行货物明细，补入采购PO {filled_po}行、工厂简称 {filled_name}行；'
                        f'写入列：采购PO及来源 {first or "无"}列，工厂简称 {second or "无"}列。其余原内容保持不变。',
                group_key=f'summary:{file["name"]}:{sheet["sheet"]}',
                sources=[source_location(file['name'], sheet=sheet['sheet'], relation='context')]))
            for (code, ids, detail, outcome), found in _same_cause(sheet['rows']).items():
                issue = found[0][1]
                category = 'supplement' if code in SUPPLEMENT else 'identity'
                kind = 'missing' if code in MISSING else 'conflict' if code in CONFLICT else 'uncertain'
                numbers = [decision['row'] for decision, _ in found]
                where = f'第{numbers[0]}行' if len(numbers) == 1 else f'{len(numbers)}行（第{_row_ranges(numbers)}行）'
                if code in ACROSS_PI:
                    ids = 'PI ' + '、'.join(dict.fromkeys(decision['pi'] for decision, _ in found))
                    details = dict.fromkeys(i['reason_detail'] for _, i in found if i.get('reason_detail'))
                    detail += ('：' + '；'.join(details)) if details else ''
                message = f'《{file["name"]}》“{sheet["sheet"]}”表{where}' + (f'，{ids}' if ids else '') + f'：{detail}。{outcome}。'
                sources = []
                for decision, _ in found:
                    cells = [f'{letter}{decision["row"]}' for letter in (first, second) if letter]
                    sources.append(source_location(file['name'], sheet=sheet['sheet'],
                                                   cell_range=(cells[0] if len(cells) == 1 else f'{cells[0]}:{cells[-1]}') if cells else None,
                                                   row=None if cells else decision['row']))
                for decision, _ in found:
                    sources.extend(s for s in _delivery_sources(decision) if s not in sources)
                items.append(notice(level=issue['level'], category=category, kind=kind,
                                    field='采购PO／工厂简称', title=ACROSS_PI.get(code, issue['reason']), message=message,
                                    action=issue['action'], sources=sources))
    if history:
        items.insert(0, notice(level='important', category='identity', kind='uncertain', field='工厂简称',
                               title='已按历史包装中的工厂补入采购PO', message='；'.join(history) + '。',
                               action='请核对这些行本次是否仍由该工厂供货。', sources=history_sources))
    return report(items, overview=overview)
