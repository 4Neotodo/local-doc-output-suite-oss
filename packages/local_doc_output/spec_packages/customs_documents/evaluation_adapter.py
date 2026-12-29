"""报关评测适配：把一次运行的机器诊断投影成按字段计分用的 {字段路径: (值, 状态)}。

字段路径：
- ``T<套序>.<表头字段>``：报关组表头；
- ``T<套序>.total.<指标>``：整套合计（数量、金额、箱数、净毛重、体积），与申报行怎么归并无关；
- ``T<套序>.R<来源指纹>.<字段>``：申报行。指纹取该行全部来源行定位（文件／表!行）排序后的摘要，
  同一组源行在不同运行里得到同一路径，归并方式不同时路径不同。

状态口径对基线与候选一致：来源行被重要的已定位提示覆盖、或本套有点名该行的提示时记“待复核”（任一行有包装计量类待复核提示时，整套包装合计同为待复核；本套有点名某计量项的提示时，该项合计与各行记“冲突”）；
值为空且有点名该字段的提示时记“缺失”；
本套冲突字段记“冲突”；否则记“通过”。整套合计优先取本套自身的合计（成品写出的整票值），没有时才按各行求和。只读诊断。

点名字段的提示：
- 定位到某来源行的提示（source 为该行定位），按 ``LINE_NOTICE`` 对应该行所在申报行的字段；
- 本套“第N行…”提示（如“第2行金额”）对应该申报行的金额和单价；
- 本套点名计量项的提示（``METRIC_NOTICE``）对应该项；包装范围类提示对应全部包装计量；“报关件数”对应件数；
- 本套“申报要素”提示按其列出的要素和行号对应 ``fields.<要素>``。
"""
from __future__ import annotations

import hashlib
import re

from local_doc_output.extraction.evaluation import FieldResult

LINE_FIELDS = ('factory', 'name', 'models', 'brand', 'sub_logo', 'unit', 'container', 'quantity', 'amount', 'unit_price')
PACKAGING_FIELDS = ('cartons', 'pallets', 'net_weight', 'gross_weight', 'volume', 'package_count')
TOTALS = ('quantity', 'amount', 'cartons', 'net_weight', 'gross_weight', 'volume')
# Notices about packaging measurements: a line under such a review makes the packaging totals so too.
PACKAGING_NOTICE_FIELDS = frozenset({'托数及包装范围', '包装范围', '箱数', '净重', '毛重', '体积', 'cartons', 'net_weight',
                                     'gross_weight', 'volume', 'pallets'})
# Ticket-level notices name a metric by key or label (e.g. field "volume": source total and
# full detail sum conflict, the total is left blank). That metric is then not "passed".
METRIC_NOTICE = {'quantity': {'quantity', '数量'}, 'amount': {'amount', '金额', '货物金额'}, 'cartons': {'cartons', '箱数'},
                 'net_weight': {'net_weight', '净重'}, 'gross_weight': {'gross_weight', '毛重'}, 'volume': {'volume', '体积'},
                 'pallets': {'pallets', '托数'}, 'package_count': {'package_count', '件数'}}
KEY_FIELDS = ('quantity', 'amount', 'models', 'name', 'unit', 'factory', 'cartons', 'net_weight', 'gross_weight', 'volume')
# Row-located notices name these line fields ('fields.*': every product field of the line).
LINE_NOTICE = {'数量': ('quantity', 'unit_price'), '销售金额': ('amount', 'unit_price'), '币种': ('amount', 'unit_price'),
               '申报品牌': ('brand', 'sub_logo'), '商品匹配': ('name', 'fields.*'), '商品编码': ('fields.hs_code',),
               '法定单位': ('fields.legal_unit',), '原产国': ('fields.origin',), '货物归属': ('factory',)}
PACKAGING_SCOPE_NOTICES = frozenset({'包装范围', '托数及包装范围'})
DECLARATION_LABELS = {'材质': 'material', '用途': 'use', '原产国': 'origin', '品牌类型': 'brand_type'}
_LINE_LABEL = re.compile(r'^第(\d+)行(.*)$')
_ELEMENT = re.compile(r'([^：；（）]+)（第([0-9–、\-]+)行）')


def _value(item):
    if isinstance(item, dict):
        item = item.get('value')
    if isinstance(item, (list, tuple)):
        item = ' | '.join(str(x) for x in item if x not in (None, ''))
    return None if item in (None, '') else str(item)


def _number(value):
    try:
        return float(str(value).replace(',', ''))
    except (TypeError, ValueError):
        return None


def line_fingerprint(line):
    sources = sorted({re.sub(r'\s+', ' ', str(s)).strip() for s in line.get('sources') or []})
    return 'R' + hashlib.sha256('\n'.join(sources).encode('utf-8')).hexdigest()[:10]


def _line_numbers(text):
    """'1–3、5' → {1, 2, 3, 5}（业务层 line_ranges 的写法）。"""
    numbers = set()
    for part in str(text).split('、'):
        bounds = re.split(r'[–\-]', part.strip())
        if all(b.isdigit() for b in bounds) and 1 <= len(bounds) <= 2:
            numbers.update(range(int(bounds[0]), int(bounds[-1]) + 1))
    return numbers


def _sources_of(issue):
    source = str(issue.get('source') or '')
    return {source, *(part.strip() for part in source.split(' → '))}


def noticed_line_fields(line, ticket_notices, row_notices):
    """Line fields that a notice shown to the user names (the only empties scored as missing)."""
    names = set()
    number = line.get('line')
    for issue in row_notices:
        if _sources_of(issue) & set(line.get('sources') or []):
            names.update(LINE_NOTICE.get(str(issue.get('field') or ''), ()))
    for issue in ticket_notices:
        field = str(issue.get('field') or '')
        found = _LINE_LABEL.match(field)
        if found and int(found.group(1)) == number and '金额' in found.group(2):
            names.update(('amount', 'unit_price'))
        if field in PACKAGING_SCOPE_NOTICES:
            names.update(PACKAGING_FIELDS)
        if field == '报关件数':
            names.add('package_count')
        for metric, labels in METRIC_NOTICE.items():
            if field in labels:
                names.add(metric)
        if field == '申报要素':
            for label, numbers in _ELEMENT.findall(str(issue.get('reason') or '')):
                key = DECLARATION_LABELS.get(label.strip())
                if key and number in _line_numbers(numbers):
                    names.add(f'fields.{key}')
    if 'fields.*' in names:
        names.update(f'fields.{k}' for k in (line.get('fields') or {}))
    return names


def _ticket_total(ticket, metric):
    """The ticket's own total, as written to the output (None when it has none)."""
    if metric == 'quantity':
        return _number(_value(ticket.get('total_quantity')))
    if metric == 'amount':
        return _number(_value(ticket.get('total_amount')))
    return _number(_value((ticket.get('packaging') or {}).get(metric)))


def customs_fields(diagnostics):
    model = diagnostics.get('model') or {}
    flagged = set()
    packaging_flagged = set()
    named = {}
    shown = {}
    row_notices = []
    for issue in [*model.get('issues', []), *diagnostics.get('failures', [])]:
        if not isinstance(issue, dict):
            continue
        scope = issue.get('source_review_scope')
        if scope and issue.get('important', True):
            flagged.update(scope.get('rows', []))
            if str(issue.get('field') or '') in PACKAGING_NOTICE_FIELDS:
                packaging_flagged.update(scope.get('rows', []))
        if issue.get('important', True) and issue.get('notice_level') != 'explanation':
            named.setdefault(str(issue.get('source')), []).append(str(issue.get('field') or ''))
        if issue.get('notice_level') != 'explanation':
            # Every notice shown to the user, important or general, can name an empty field.
            shown.setdefault(str(issue.get('source')), []).append(issue)
            row_notices.append(issue)
    result = {}
    for ticket in model.get('tickets', []):
        key = f"T{ticket.get('sequence')}"
        conflicts = set(ticket.get('conflicted_fields') or [])
        for name, item in sorted((ticket.get('fields') or {}).items()):
            result[f'{key}.{name}'] = FieldResult(_value(item), 'conflict' if name in conflicts else 'passed')
        lines = ticket.get('lines', [])
        ticket_named = set(named.get(str(ticket.get('id')), []))
        ticket_notices = shown.get(str(ticket.get('id')), [])
        noticed = {metric for metric, names in METRIC_NOTICE.items() if names & ticket_named}
        line_noticed = {id(l): noticed_line_fields(l, ticket_notices, row_notices) for l in lines}
        for metric in TOTALS:
            values = [_number(_value(l.get(metric) if metric in ('quantity', 'amount') else (l.get('packaging') or {}).get(metric)))
                      for l in lines]
            known = [v for v in values if v is not None]
            total = _ticket_total(ticket, metric)
            if total is None:
                total = None if not known or len(known) != len(values) else round(sum(known), 6)
            # A packaging total depends on every line: a line under a packaging review makes it so too.
            open_line = metric in PACKAGING_FIELDS and any(packaging_flagged.intersection(l.get('source_ids', [])) for l in lines)
            # An empty total is missing only when a notice names it, or names it on a line left empty.
            empty_named = any(metric in line_noticed[id(l)] for l, v in zip(lines, values) if v is None)
            status = ('conflict' if metric in noticed else 'missing' if total is None and empty_named
                      else 'review' if open_line else 'passed')
            result[f'{key}.total.{metric}'] = FieldResult(None if total is None else f'{round(total, 6):g}', status)
        for line in lines:
            base = f"{key}.{line_fingerprint(line)}"
            mentioned = any(f.startswith(f"第{line.get('line')}行") for f in named.get(str(ticket.get('id')), []))
            status = 'review' if flagged.intersection(line.get('source_ids', [])) or mentioned else 'passed'
            names = line_noticed[id(line)]
            def put(name, raw):
                value = _value(raw)
                result[f'{base}.{name}'] = FieldResult(value, 'missing' if value is None and status == 'passed' and name in names else status)
            for name in LINE_FIELDS:
                put(name, line.get(name))
            for name, item in sorted((line.get('fields') or {}).items()):
                put(f'fields.{name}', item)
            packaging = line.get('packaging') or {}
            for name in PACKAGING_FIELDS:
                if name in packaging:
                    put(name, packaging.get(name))
                    if name in noticed and status == 'passed':
                        result[f'{base}.{name}'] = FieldResult(_value(packaging.get(name)), 'conflict')
            for name in ('quantity', 'amount'):
                if name in noticed and status == 'passed':
                    result[f'{base}.{name}'] = FieldResult(_value(line.get(name)), 'conflict')
    return result
