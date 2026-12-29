"""多行对账单：模型定位，程序读原格，模型只复查差异。"""
from __future__ import annotations

import json
import re
from collections import defaultdict
from dataclasses import replace
from decimal import Decimal

from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import coordinate_to_tuple

from local_doc_output.ai_structuring import StructuredResultError

from .business import ORDER_PREFIX, PALLET, amount, apply_stated_totals, text
from .prompts import build_mail_request

CONTRACT = '''【多行对账单的紧凑写法，优先于前面的完整付款行格式】
本次付款行来自附件工作表且在 10 行以上时，只返回下面这个对象，不写 rows：
{"decision":"request","groups":[{"name":"甲","supplier":"","payee":"","account":"","bank":"","branch":"","currency":"","payment_time":"","account_status":"","conflicting_fields":[],"other_accounts":[],"evidence":{"source_block":"","account":{"source":"","quote":""},"payee":{"source":"","quote":""}}}],"table_rows":[{"group":"甲","sheet":"表名","so":"X00126101","so_at":"O8","amount_at":["R8","R9"],"header":"","header_at":"S8","fee_type":"货款","po":"","note_at":["P8"]}],"stated_totals":[{"scope":"block","group":"甲","amount":"","currency":"","quote":"","source":""}],"issues":[]}
- groups 是收款区块，每个区块一个对象，相同内容只在这里写一次。
- table_rows 每个付款行一个对象，十个键每行都写全，没有就给空值，数组用 []，不省略。
- so 是销售订单号：去掉两字母加短横线的制单组织前缀；该格是“PI-采购号”连写时只写 PI 部分，po 写连写的原字。汇总表没有同格采购号则 po 留空。so_at 是它所在的格。
- amount_at 只给金额所在格，不抄数字，程序按格读取并相加。一单有几个金额（如另一行的托板费转含税）就列几个格，负数项同样列格。
- header_at 是本行付款公司所在格，header 留空；没有这一栏的区块 header_at 留空，header 写抬头（私账分表写私账）。
- fee_type 按本行实际内容写，只有托板的行写打托费。note_at 列出报关合同号等备注格。各区块的合计 quote 只抄含金额的一个原格。
推理只用来认定四件事：哪张表是本方汇总表、哪几列是订单号／请款金额／公司、哪些行合为一单、每个区块用哪个收款账户。认定后直接按表的顺序写结果，不在推理里预写或复述各行，不加总。'''

CHECK = '''核对任务｜只挑错，不重抄
下面是程序按格号从原表读出的付款行（从 0 起的行号｜收款区块｜销售订单号及所在格｜金额所在格=值｜抬头｜费用类型）和各收款区块的收款资料。请对照原件，只找出不符合规则的地方。
逐项看四件事：1. 每个收款区块的户名、账号、银行、支行是不是该区块自己的收款资料，按规则取第一个适用银行账户；2. 金额取的是不是请款金额那一列，同一订单的附加行（如托板费转含税）有没有都算进来；3. 抬头是不是本行自己的付款公司；4. 有没有漏掉或多出的付款行，物流月结是否逐柜逐票、按收款对象列行。金额合计由程序核对，不要加总。
只返回 JSON：{"ok":true,"problems":[]} 或 {"ok":false,"problems":[{"row":3,"group":"","field":"amount|header|sales_order|account|missing_row|extra_row|fee_type","why":"","right":"正确值或格号","at":"原件格号"}]}。没有问题就只返回 ok，不逐行说明，不在推理里复述没有问题的行。'''

ROW_KEYS = {'group', 'sheet', 'so', 'so_at', 'amount_at', 'header', 'header_at', 'fee_type', 'po', 'note_at'}


def eligible(sources):
    for cells in sources.workbook_values.values():
        rows = defaultdict(set)
        for (sheet, coord), value in cells.items():
            if text(value):
                rows[sheet].add(coord.lstrip('ABCDEFGHIJKLMNOPQRSTUVWXYZ'))
                if len(rows[sheet]) >= 20:
                    return True
    return False


class TableRequest:
    format_retry_hint = ''  # 挑错按原合同重问，不附加常规付款行格式。

    def __init__(self, package, *, check='', repair=''):
        self.package = package
        self.descriptor = package.descriptor
        self.check = check
        self.repair = repair

    def build_ai_request(self, materials):
        if self.check:
            return build_mail_request(materials, 'payment_row_rules.txt', reasoning_effort='low',
                                      context=CHECK + '\n' + self.check)
        request = self.package.build_ai_request(materials)
        return replace(request, prompt=request.prompt + '\n\n' + CONTRACT + self.repair,
                       reasoning_effort='low', thinking_policy=None if self.repair else 'disabled')

    def parse_ai_response(self, response):
        content = response.content
        raw, _ = json.JSONDecoder().raw_decode(content[content.index('{'):])
        if self.check:
            problems = raw.get('problems', [])
            if not isinstance(problems, list) or not all(isinstance(p, dict) for p in problems) or (
                    not problems and raw.get('ok') is not True):
                raise ValueError('未取得核对结论')
            return {'problems': problems}
        rows = raw.get('table_rows')
        if (not isinstance(rows, list) or len(rows) < 10 or raw.get('decision') != 'request'
                or not isinstance(raw.get('groups'), list) or not all(isinstance(g, dict) for g in raw['groups'])
                or not all(isinstance(r, dict) and ROW_KEYS <= r.keys() and isinstance(r['amount_at'], list)
                           and isinstance(r['note_at'], list) for r in rows)):
            raise ValueError('试读未取得十条完整定位行')
        return raw


def _totals(raw, rows, sources, problems):
    # 合计说明可能在相邻格。只取摘录中与声明金额相等的原始数字串，仍由 AP-11 回读并比较。
    originals = [text(v) for cells in sources.workbook_values.values() for v in cells.values()]
    for total in raw.get('stated_totals') or ():
        if not isinstance(total, dict):
            continue
        group = text(total.get('group'))
        indexes = [i for i, r in enumerate(raw['table_rows']) if text(r['group']) == group]
        if not indexes:
            problems.append(dict(field='missing_row', group=group, at=text(total.get('source')),
                                 why=f'收款区块“{group}”有合计但没有对应明细，请核对是否漏行。'))
            continue
        value = amount(total.get('amount'))
        quote = next((n for n in re.findall(r'[+-]?\d+(?:,\d{3})*(?:\.\d+)?', text(total.get('quote')))
                      if value and Decimal(amount(n)) == Decimal(value)), '')
        result = dict(rows=rows, issues=[], stated_totals=[{**total, 'quote': quote, 'rows': indexes}])
        apply_stated_totals(result, sources.subject, originals)
        for issue in result['issues']:
            problems.append(dict(field='amount', group=group, why=issue))
        differences = {rows[i]['_amount_issue'] for i in indexes if rows[i].get('_amount_issue')}
        for issue in sorted(differences):
            problems.append(dict(group=group, field='amount', why=issue))


def pallet_label(cells, sheet, so_at, amount_at, so):
    """金额所在行从订单列到金额列之间写有托板费的，取该行原字作为金额名称。"""
    if not so_at:
        return ''
    row, last = coordinate_to_tuple(amount_at)
    for col in range(coordinate_to_tuple(so_at)[1], last):
        for line in text(cells.get((sheet, f'{get_column_letter(col)}{row}'))).splitlines():
            if PALLET.search(line):
                return (line.replace(so, '') if so else line).strip(' -_:：')
    return ''


def expand(raw, sources):
    groups = {text(g.get('name')): g for g in raw['groups']}
    sheets = defaultdict(set)
    for index, cells in sources.workbook_values.items():
        for sheet, _ in cells:
            sheets[sheet].add(index)
    originals = [''.join(part.text.split()) for part in sources.parts.values() if part.text and part.kind != 'workbook']
    originals.extend(''.join(text(v).split()) for cells in sources.workbook_values.values() for v in cells.values())
    rows, problems, lines = [], [], []
    for name, group in groups.items():
        for field, label in [('account', '账号'), ('payee', '收款户名')]:
            wanted = ''.join(text(group.get(field)).split())
            pattern = re.escape(wanted)
            if field == 'account':
                pattern = r'(?<!\d)' + pattern + r'(?!\d)'
            if not wanted or not any(re.search(pattern, v) for v in originals):
                problems.append(dict(group=name, field=field, why=f'{name}的{label}未在原文找到'))

    for i, item in enumerate(raw['table_rows']):
        name, sheet = text(item['group']), text(item['sheet'])
        group = groups.get(name, {})
        index = next(iter(sheets[sheet])) if len(sheets[sheet]) == 1 else None
        cells = sources.workbook_values.get(index, {})
        evidence = dict(group['evidence']) if isinstance(group.get('evidence'), dict) else {}

        def problem(field, why):
            problems.append(dict(row=i, group=name, field=field, why=why))

        def read(address, field):
            coord = text(address).split('!')[-1].replace('$', '').upper()
            value = text(cells.get((sheet, coord)))
            if not value:
                problem(field, f'{sheet} {coord} 不能唯一定位到非空原格')
            return coord, value

        if not group or not name:
            problem('account', f'未找到对应收款区块：{name}')
        so = re.sub('^' + ORDER_PREFIX, '', text(item['so']))
        so_at, original = read(item['so_at'], 'sales_order') if item['so_at'] or so else ('', '')
        if so and not re.search(r'(?<![A-Za-z\d])' + re.escape(so) + r'(?![A-Za-z\d])', original):
            problem('sales_order', f'{sheet} {so_at} 找不到订单号 {so}')
            so = ''
        if original:
            evidence['sales_order'] = dict(source=f'{sheet} {so_at}', quote=original)
        header = text(item['header'])
        if item['header_at']:
            coord, header = read(item['header_at'], 'header')
            evidence['payment_header'] = dict(source=f'{sheet} {coord}', quote=header)
        components, amounts = [], []
        for address in item['amount_at']:
            coord, value = read(address, 'amount')
            amounts.append(f'{coord}={value}')
            if value:
                try:
                    numeric = sources.workbook_facts[index][sheet, coord].numeric_value()
                except ValueError:
                    problem('amount', f'{sheet} {coord} 不是数值或没有数值缓存')
                else:
                    components.append(dict(amount=format(numeric, 'f'), source=f'{sheet} {coord}',
                                           label=pallet_label(cells, sheet, so_at if original else '', coord, so) or coord))
        if not amounts:
            problem('amount', '没有给出本行金额所在格')
        evidence['amount'] = dict(source=sheet, quote='；'.join(amounts))
        notes = []
        for address in item['note_at']:
            coord, value = read(address, 'remarks')
            if value:
                notes.append(dict(scope='attachment', part_index=index, sheet=sheet, cell=coord, value=value, quote=value))
        row = sources.normalize(dict(group, sales_order=so, po=item['po'], fee_type=item['fee_type'],
            payment_header=header, amount='', amount_components=components if len(components) == len(amounts) else [],
            evidence=evidence, general_remarks=[], remark_references=notes))
        # 原格内多行报关合同号仍逐字回读；写备注时只把换行符改成分隔符。
        row['remarks'] = '；'.join(row['remarks'].splitlines())
        if item['header_at'] and not header:
            row['_header_unresolved'] = True
        rows.append(row)
        lines.append(f"{i}｜{name}｜{so}（{so_at}={original!r}）｜{'＋'.join(amounts)}｜抬头 {header}｜{row['fee_type']}")
    _totals(raw, rows, sources, problems)
    data = dict(decision='request', rows=rows, issues=raw.get('issues') or [], remarks_source_checked=True)
    return data, problems, json.dumps(raw['groups'], ensure_ascii=False) + '\n' + '\n'.join(lines)


def _affected(problem, raw):
    index, group = problem.get('row'), text(problem.get('group'))
    if problem.get('field') in ('account', 'payee') and group:
        return [i for i, r in enumerate(raw['table_rows']) if r['group'] == group]
    if type(index) is int and 0 <= index < len(raw['table_rows']):
        return [index]
    return [i for i, r in enumerate(raw['table_rows']) if not group or r['group'] == group]


def _unresolved(problem, before, after):
    field = problem.get('field')
    if field in ('missing_row', 'extra_row'):
        return len(before['rows']) == len(after['rows'])
    keys = {'header': ('payment_header',), 'account': ('account', 'payee', 'bank', 'branch'),
            'amount': ('_amount_components',)}.get(field, (text(field),))
    return all(i < len(after['rows']) and all(before['rows'][i].get(k) == after['rows'][i].get(k) for k in keys)
               for i in _affected(problem, before['reading']))


def mark_problems(data, problems):
    raw = data.pop('reading')
    for p in problems:
        field = {'header': 'payment_header', 'missing_row': 'amount', 'extra_row': 'amount'}.get(p.get('field'), p.get('field'))
        affected = _affected(p, raw)
        if not affected:
            data.setdefault('table_warnings', []).append(dict(level='important', title='请款识别待核对',
                message=text(p.get('why')), location=text(p.get('at')), fields=['amount']))
        for i in affected:
            row = data['rows'][i]
            if field == 'amount' and row.get('_amount_issue') == p.get('why'):
                continue  # 已有 AP-11。
            fields = [field] if field else []
            if field in ('sales_order', 'fee_type', 'remarks'):
                fields.append('amount')  # 本笔金额的归属尚未核实。
            row.setdefault('_evidence_warnings', []).append(dict(fields=fields, source=text(p.get('at')),
                reason=text(p.get('why')) or '请核对此项与原表的对应关系。'))
    return data


def review_table(package, service, materials, sources, state, save, invoke_stage):
    raw = state['reading']
    data, errors, lines = expand(raw, sources)
    data['reading'] = raw
    if 'findings' not in state:
        check = TableRequest(package, check=lines)
        state['findings'] = invoke_stage(check, service, materials)['problems']
        save()
    while (errors or state['findings']) and state['retries'] < 2:
        state['retries'] += 1
        hint = '\n上次回答及问题如下。仅修正有问题的项目，返回完整的定位对象，十个键逐行写全。\n' + json.dumps(
            {'previous': raw, 'problems': errors + state['findings']}, ensure_ascii=False)
        try:
            raw = invoke_stage(TableRequest(package, repair=hint), service, materials, format_retry=False)
        except StructuredResultError:
            save()
            continue
        revised, errors, lines = expand(raw, sources)
        revised['reading'] = raw
        state['findings'] = [p for p in state['findings'] if _unresolved(p, data, revised)]
        state['reading'] = raw
        data = revised
        save()
    return mark_problems(data, errors + state['findings'])
