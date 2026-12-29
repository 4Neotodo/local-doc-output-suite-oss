"""Read customer packing master v2 (24/20 cols) and legacy v1 (23/18 cols) read-only.

Columns are mapped strictly by unique declared headers via index_table_headers;
merged cells in header or data regions are rejected without guessing expansion.
Adjacency never establishes a multi-model pallet or supplies missing values.
"""
from copy import deepcopy
from io import BytesIO
from decimal import Decimal, InvalidOperation
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from local_doc_output.phase_b.table_headers import index_table_headers

V1_HEADERS = (
    '客户代码', '客户名称', '工厂代码', '客户产品型号', '产品描述', '包装口径',
    '每箱数量', '箱长(cm)', '箱宽(cm)', '箱高(cm)', '单箱净重(kg)', '单箱毛重(kg)',
    '单品托装数量', '托长(cm)', '托宽(cm)', '托高(cm)', '单托净重(kg)', '单托毛重(kg)',
    '来源文件', '来源SHA256', '来源工作表', '来源行', '来源单据号',
)
HEADERS = V1_HEADERS[:3] + ('工厂简称',) + V1_HEADERS[3:]

V1_SUMMARY_HEADERS = (
    '客户代码', '工厂代码', '客户产品型号', '完整描述/规格', '包装口径',
    '每包装装量', '长(cm)', '宽(cm)', '高(cm)', '净重(kg)', '毛重(kg)',
    '每包装材积(m³)', '每件材积(m³)', '每件毛重(kg)',
    '观察次数', '使用提示', '观察ID', '原文每包装材积(m³)',
)
SUMMARY_HEADERS = HEADERS[:6] + V1_SUMMARY_HEADERS[4:]

NUMERIC_DETAIL_HEADERS = V1_HEADERS[6:18] + ('单箱材积(m³)', '单托材积(m³)')
BUSINESS_DETAIL_HEADERS = HEADERS[:19] + ('单箱材积(m³)', '单托材积(m³)')


class MasterRows(list):
    def __init__(self, rows=(), issues=()):
        super().__init__(rows)
        self.issues = list(issues)


def _text(value):
    return '' if value is None else str(value).strip()


def _numeric_equal(a, b):
    if a is None or b is None or isinstance(a, bool) or isinstance(b, bool):
        return False
    try:
        return Decimal(str(a)) == Decimal(str(b))
    except (InvalidOperation, ValueError):
        return False


def _merged_ranges(sheet):
    return sorted(sheet.merged_cells.ranges, key=lambda r: (r.min_row, r.min_col, r.max_row, r.max_col))


def _map_headers(sheet, required, source_name):
    raw_cells = list(sheet[1])
    for cell in raw_cells:
        val = cell.value
        if val is None or val == '':
            continue
        if not isinstance(val, str) or val != val.strip():
            return None, (), (str(val).strip() or repr(val),), ()
    stripped = [cell.value for cell in raw_cells if isinstance(cell.value, str) and cell.value]
    extra_duplicates = sorted({name for name in stripped if stripped.count(name) > 1})
    indexed = index_table_headers(
        sheet,
        header_row=1,
        required=required,
        source=source_name,
        data_rows=(2, max(2, sheet.max_row)),
    )
    missing = tuple(i.header for i in indexed.issues if i.kind == 'missing_header')
    duplicates = tuple(sorted({*(i.header for i in indexed.issues if i.kind == 'duplicate_header'), *extra_duplicates}))
    merged = tuple(i.location for i in indexed.issues if i.kind == 'merged_required_field')
    if missing or duplicates or merged:
        return None, missing, duplicates, merged
    all_columns = {cell.value: cell.column for cell in raw_cells if isinstance(cell.value, str) and cell.value}
    for key, col in indexed.columns.items():
        all_columns[key] = col
    return all_columns, (), (), ()


def _format_header_error(sheet_title, contract_label, missing, duplicates):
    parts = []
    if missing:
        parts.append('缺少必要列：' + '、'.join(missing))
    if duplicates:
        parts.append('含重名或非法表头：' + '、'.join(duplicates))
    detail = '；'.join(parts) if parts else '无法按唯一列名映射'
    return f'{sheet_title}真实表头不符合{contract_label}合同（{detail}），未按列下标猜读。'


def read_master(snapshot):
    raw = getattr(getattr(snapshot, 'content_view', None), 'editable_workbook', None)
    book = load_workbook(
        BytesIO(raw) if raw is not None else snapshot.snapshot_path,
        data_only=False,
        read_only=False,
        keep_links=False,
    )
    issues, records, active = [], [], []

    def problem(sheet, row, reason, *, kind='master_issue'):
        issues.append({'source': snapshot.source_name, 'sheet': sheet, 'row': row, 'reason': reason, 'kind': kind})

    try:
        if '产品包装明细' not in book.sheetnames:
            problem('', 1, '没有找到“产品包装明细”这张表，这份文件没有使用。')
            return MasterRows((), issues)
        sheet = book['产品包装明细']
        merged = _merged_ranges(sheet)
        if merged:
            joined = ', '.join(str(r) for r in merged)
            problem(sheet.title, merged[0].min_row,
                    f'{sheet.title}包含无明确展开规则的合并单元格（{joined}），受影响工作表未引用。',
                    kind='merged_cells')
            return MasterRows((), issues)
        present_detail = {_text(c.value) for c in sheet[1] if _text(c.value)}
        detail_version = 'v2' if '工厂简称' in present_detail else 'v1'
        detail_contract = HEADERS if detail_version == 'v2' else V1_HEADERS
        headers, missing, duplicates, _ = _map_headers(sheet, detail_contract, snapshot.source_name)
        if headers is None:
            problem(sheet.title, 1, _format_header_error(
                sheet.title, '24字段v2' if detail_version == 'v2' else '23字段v1', missing, duplicates),
                kind='header_contract')
            return MasterRows((), issues)
        excluded_rows = []
        for row, cells in enumerate(sheet.iter_rows(min_row=2), start=2):
            fields = {name: cells[col - 1].value if col <= len(cells) else None for name, col in headers.items()}
            if not any(fields.get(k) is not None for k in detail_contract):
                continue
            declared_version = _text(fields.get('格式版本'))
            if declared_version and declared_version != detail_version:
                problem(sheet.title, row,
                        f'格式版本声明 {declared_version} 与 {detail_version} 表头合同不符，受影响记录未引用。',
                        kind='version_conflict')
                continue
            if _text(fields.get('记录状态')) == '人工排除':
                excluded_rows.append(row)
                continue
            inputs = set(HEADERS) | {'单箱材积(m³)', '单托材积(m³)'}
            if any(cells[headers[k] - 1].data_type in ('f', 'e') for k in inputs & headers.keys() if headers[k] <= len(cells)):
                problem(sheet.title, row, '交换记录的输入字段含公式或错误，受影响记录未引用。', kind='formula_or_error')
                continue
            records.append({
                'sheet': sheet.title,
                'row': row,
                'fields': fields,
                'columns': dict(headers),
                'header_row': 1,
                'values': [fields.get(k) for k in detail_contract] + [fields.get('单箱材积(m³)'), fields.get('单托材积(m³)')],
                'observation_id': _text(fields.get('观察ID')),
                'status': _text(fields.get('记录状态')),
            })
        if excluded_rows:
            problem(sheet.title, excluded_rows[0],
                    f'已按记录状态跳过 {len(excluded_rows)} 条人工排除记录。',
                    kind='manual_exclusion')
        if '估算参考明细' not in book.sheetnames:
            return MasterRows(records, issues)
        summary = book['估算参考明细']
        summary_merged = _merged_ranges(summary)
        if summary_merged:
            joined = ', '.join(str(r) for r in summary_merged)
            problem(summary.title, summary_merged[0].min_row,
                    f'{summary.title}包含无明确展开规则的合并单元格（{joined}），受影响工作表未引用。',
                    kind='merged_cells')
            return MasterRows((), issues)
        present_summary = {_text(c.value) for c in summary[1] if _text(c.value)}
        if '产品描述' in present_summary and '完整描述/规格' in present_summary:
            problem(summary.title, 1,
                    '估算参考明细同时包含新旧描述列（产品描述与完整描述/规格），表头版本歧义，未引用。',
                    kind='header_contract')
            return MasterRows((), issues)
        if '完整描述/规格' in present_summary:
            if '客户名称' in present_summary or '工厂简称' in present_summary:
                problem(summary.title, 1,
                        '估算参考明细混用旧版描述列（完整描述/规格）与新版身份列，表头合同不一致，未引用。',
                        kind='header_contract')
                return MasterRows((), issues)
            summary_version = 'v1'
            summary_contract = V1_SUMMARY_HEADERS
            summary_inputs = V1_SUMMARY_HEADERS[:11]
            summary_desc_col = '完整描述/规格'
        else:
            summary_version = 'v2'
            summary_contract = SUMMARY_HEADERS
            summary_inputs = SUMMARY_HEADERS[:13]
            summary_desc_col = '产品描述'
        sh, s_missing, s_duplicates, _ = _map_headers(summary, summary_contract, snapshot.source_name)
        if sh is None:
            problem(summary.title, 1, _format_header_error(
                summary.title, '20字段v2' if summary_version == 'v2' else '18字段v1', s_missing, s_duplicates),
                kind='header_contract')
            return MasterRows((), issues)
        by_id = {}
        for record in records:
            if record['observation_id']:
                by_id.setdefault(record['observation_id'], []).append(record)
        seen = set()
        for row, cells in enumerate(summary.iter_rows(min_row=2), start=2):
            fields = {name: cells[col - 1].value if col <= len(cells) else None for name, col in sh.items()}
            if not any(fields.get(k) is not None for k in summary_inputs):
                continue
            declared_summary_version = _text(fields.get('格式版本'))
            if declared_summary_version and declared_summary_version != summary_version:
                problem(summary.title, row,
                        f'格式版本声明 {declared_summary_version} 与 {summary_version} 表头合同不符，受影响记录未引用。',
                        kind='version_conflict')
                continue
            if any(cells[sh[k] - 1].data_type in ('f', 'e')
                   for k in (*summary_inputs, '观察ID', '原文每包装材积(m³)') if sh[k] <= len(cells)):
                problem(summary.title, row, '有效参考输入含公式或错误，受影响记录未引用。', kind='formula_or_error')
                continue
            col = lambda key: get_column_letter(sh[key]) + str(row)
            vol_cell = cells[sh['每包装材积(m³)'] - 1]
            volume = fields['每包装材积(m³)']
            if vol_cell.data_type == 'f':
                source_ref = col('原文每包装材积(m³)')
                l_idx, w_idx, h_idx = sh['长(cm)'], sh['宽(cm)'], sh['高(cm)']
                l, w, h = col('长(cm)'), col('宽(cm)'), col('高(cm)')
                allowed_formulas = {f'=IF(ISNUMBER({source_ref}),{source_ref},IF(COUNT({l},{w},{h})=3,{l}*{w}*{h}/1000000,""))'}
                if l_idx + 1 == w_idx and w_idx + 1 == h_idx:
                    allowed_formulas.add(f'=IF(ISNUMBER({source_ref}),{source_ref},IF(COUNT({l}:{h})=3,{l}*{w}*{h}/1000000,""))')
                if volume not in allowed_formulas:
                    problem(summary.title, row, '参考材积公式已修改或与当前列位不符，无法确认有效值；未采用公式缓存。', kind='formula_or_error')
                    continue
                volume = fields['原文每包装材积(m³)']
            elif vol_cell.data_type == 'e':
                problem(summary.title, row, '参考材积为错误值。', kind='formula_or_error')
                continue
            qty_ref, vol_ref, gross_ref = col('每包装装量'), col('每包装材积(m³)'), col('毛重(kg)')
            derived_invalid = False
            for derived_name, expected_formula in (
                ('每件材积(m³)', f'=IF(AND(ISNUMBER({vol_ref}),ISNUMBER({qty_ref}),{qty_ref}>0),{vol_ref}/{qty_ref},"")'),
                ('每件毛重(kg)', f'=IF(AND(ISNUMBER({gross_ref}),ISNUMBER({qty_ref}),{qty_ref}>0),{gross_ref}/{qty_ref},"")'),
            ):
                d_cell = cells[sh[derived_name] - 1]
                if d_cell.data_type == 'e':
                    problem(summary.title, row, f'{derived_name}为错误值，受影响记录未引用。', kind='formula_or_error')
                    derived_invalid = True
                    break
                if d_cell.value is not None and (d_cell.data_type != 'f' or d_cell.value != expected_formula):
                    problem(summary.title, row, f'{derived_name}公式已修改或与当前列位不符，受影响记录未引用。', kind='formula_or_error')
                    derived_invalid = True
                    break
            if derived_invalid:
                continue
            ids = [v for v in _text(fields['观察ID']).splitlines() if v]
            if not ids:
                active.append({
                    'sheet': summary.title,
                    'row': row,
                    'fields': fields,
                    'columns': dict(sh),
                    'header_row': 1,
                    'summary_values': [fields.get(k) for k in summary_contract],
                    'description_header': summary_desc_col,
                    'effective_volume': volume,
                    'observation_id': '',
                    'volume_column': sh['原文每包装材积(m³)'] if vol_cell.data_type == 'f' else sh['每包装材积(m³)'],
                })
                continue
            group_records = [by_id[o][0] for o in ids if len(by_id.get(o, ())) == 1]
            for oid in ids:
                if oid in seen or len(by_id.get(oid, [])) != 1:
                    problem(summary.title, row, '观察ID缺失或重复，当前有效记录无法判明。', kind='observation_conflict')
                    active = [r for r in active if r.get('observation_id') != oid]
                    seen.add(oid)
                    continue
                seen.add(oid)
                record = by_id[oid][0]
                f = record['fields']
                pallet = f.get('包装口径') == 'single_product_pallet'
                keys = (
                    ('单品托装数量', '托长(cm)', '托宽(cm)', '托高(cm)', '单托净重(kg)', '单托毛重(kg)')
                    if pallet else
                    ('每箱数量', '箱长(cm)', '箱宽(cm)', '箱高(cm)', '单箱净重(kg)', '单箱毛重(kg)')
                )
                core_identity = ('客户代码', '工厂代码', '客户产品型号', '产品描述', '包装口径')
                summary_core = ('客户代码', '工厂代码', '客户产品型号', summary_desc_col, '包装口径')
                summary_numeric = ('每包装装量', '长(cm)', '宽(cm)', '高(cm)', '净重(kg)', '毛重(kg)')
                expected = [f.get(k) for k in (*core_identity, *keys)]
                actual = [fields.get(k) for k in (*summary_core, *summary_numeric)]
                display_mismatch = summary_version == 'v2' and any(
                    _text(fields.get(disp)) not in {_text(r['fields'].get(disp)) for r in group_records}
                    for disp in ('客户名称', '工厂简称')
                )
                detail_volume = f.get('单托材积(m³)' if pallet else '单箱材积(m³)')
                if (display_mismatch
                        or any(_text(a) != _text(b) and not _numeric_equal(a, b) for a, b in zip(expected, actual))
                        or (_text(detail_volume) != _text(volume) and not _numeric_equal(detail_volume, volume))):
                    problem(summary.title, row, '两表对应输入值不一致，受影响观察未采用；其他确定记录继续。', kind='observation_conflict')
                    continue
                active.append(record)
        return MasterRows(active, issues)
    finally:
        book.close()


def reconcile_current_rows(sources):
    """Reject conflicting declarations of one observation, not valid variants.

    An observation ID is an explicit identity in the exchange contract. Neither
    a shared product name nor a file timestamp is a version declaration. Source
    provenance columns are deliberately excluded from the business comparison.
    """
    indexed = {}
    for source, rows in sources.items():
        for record in rows:
            oid = record.get('observation_id')
            if oid:
                indexed.setdefault((record['fields'].get('客户代码'), oid), []).append((source, record))
    rejected, issues = set(), []
    numeric = set(NUMERIC_DETAIL_HEADERS)

    def business(record):
        values = {}
        for key in BUSINESS_DETAIL_HEADERS:
            value = record['fields'].get(key)
            if key in numeric and value not in (None, '') and not isinstance(value, bool):
                try:
                    value = Decimal(str(value)).normalize()
                except (InvalidOperation, ValueError):
                    pass
            values[key] = _text(value)
        return values

    for (_, oid), entries in indexed.items():
        if len(entries) < 2:
            continue
        first = business(entries[0][1])
        if all(business(record) == first for _, record in entries[1:]):
            continue
        locations = [{'source': source, 'sheet': record['sheet'], 'row': record['row']}
                     for source, record in entries]
        rejected.update((loc['source'], loc['sheet'], loc['row']) for loc in locations)
        issues.append({
            'observation_id': oid,
            'sources': locations,
            'kind': 'observation_conflict',
            'reason': '同一观察ID存在不一致的当前有效输入声明；受影响记录未采用，其他确定记录继续。',
        })
    return {
        source: MasterRows(
            [record for record in rows if (source, record['sheet'], record['row']) not in rejected],
            getattr(rows, 'issues', ()),
        )
        for source, rows in sources.items()
    }, issues


def bind_contract(value, active_rows):
    """Model owns association; explicit table fields own identity and numbers."""
    from .source_date import business_day
    result = deepcopy(value)
    records = {(source, r['sheet'], r['row']): r for source, rows in active_rows.items() for r in rows}
    histories, observations, problems = [], [], list(result.get('issues', []))
    from local_doc_output.source_materials import validate_cell_coordinate
    for observed in result.get('observations', []):
        keys = set()
        for ref in observed.get('refs', []):
            try:
                row, _ = validate_cell_coordinate(ref.get('cell'))
            except (TypeError, ValueError):
                continue
            key = (ref.get('source'), ref.get('sheet'), row)
            if key in records:
                keys.add(key)
        if len(keys) != 1:
            problems.append({'record_id': observed.get('id'), 'type': 'rejected_observation',
                             'reason': '基础表观察未关联唯一有效原行；不跨行拼接，受影响包装保留未知。'})
            continue
        source, sheet, row = next(iter(keys))
        record = records[(source, sheet, row)]
        fields, columns = record['fields'], record['columns']
        detail = 'values' in record
        desc_col = '产品描述' if detail else record.get(
            'description_header',
            '产品描述' if '产品描述' in columns else '完整描述/规格',
        )

        def ref(name, header=False):
            return {'source': source, 'sheet': sheet, 'cell': get_column_letter(columns[name]) + str(1 if header else row)}

        def expr(name, unit='count'):
            if name not in columns or fields.get(name) is None:
                return None
            out = {'op': 'cell', **ref(name), 'unit': unit}
            if unit != 'count':
                out['unit_ref'] = ref(name, True)
            return out

        observation = deepcopy(observed)
        scope = fields.get('包装口径')
        if scope not in ('carton', 'single_product_pallet'):
            problems.append({'record_id': observed.get('id'), 'type': 'rejected_observation',
                             'reason': '旧交换表未声明完整组合；不从相邻行生成混托。'})
            continue
        observation.update(
            updated_on=business_day(fields.get('最后更新日期')),
            customer=fields.get('客户代码'),
            factory=fields.get('工厂代码'),
            factory_short_name=fields.get('工厂简称'),
            item=fields.get('客户产品型号'),
            description=fields.get(desc_col),
            factory_confirmed=bool(fields.get('工厂代码')),
        )
        carton = detail or scope == 'carton'
        q, l, w, h, n, g = (
            ('每箱数量', '箱长(cm)', '箱宽(cm)', '箱高(cm)', '单箱净重(kg)', '单箱毛重(kg)')
            if detail else
            ('每包装装量', '长(cm)', '宽(cm)', '高(cm)', '净重(kg)', '毛重(kg)')
        )
        observation.update(
            pcs=expr(q) if carton else None,
            size=[expr(k, 'cm') for k in (l, w, h)] if carton and all(expr(k, 'cm') for k in (l, w, h)) else None,
            net=expr(n, 'kg') if carton else None,
            gross=expr(g, 'kg') if carton else None,
            cbm=expr('单箱材积(m³)', 'm3') if detail else None,
        )
        if not detail and carton and record.get('effective_volume') is not None:
            address = get_column_letter(record['volume_column']) + str(row)
            observation['cbm'] = {
                'op': 'cell',
                'source': source,
                'sheet': sheet,
                'cell': address,
                'unit': 'm3',
                'unit_ref': {'source': source, 'sheet': sheet, 'cell': get_column_letter(record['volume_column']) + '1'},
            }
        observation['refs'] = [
            ref(k) for k in ('客户代码', '客户名称', '工厂代码', '工厂简称', '客户产品型号', desc_col)
            if k in columns and fields.get(k) is not None
        ]
        observations.append(observation)
        if not detail or scope != 'single_product_pallet':
            continue
        try:
            pcs, quantity = Decimal(str(fields[q])), Decimal(str(fields['单品托装数量']))
            cartons = quantity / pcs
            if pcs <= 0 or quantity <= 0 or cartons != cartons.to_integral_value():
                raise ValueError()
        except (ArithmeticError, ValueError, TypeError):
            problems.append({'record_id': observed.get('id'), 'type': 'inapplicable_pallet',
                             'reason': '单品托缺少可核算的整箱装量；保留已知箱信息，不猜托箱数。'})
            continue
        basis = None
        # Neither v2 nor v1 exchange contract declares inclusion of pallet tare.
        for hst in value.get('pallets', []):
            if len(hst.get('parts', [])) == 1 and hst['parts'][0].get('pack') == observed['id']:
                proposed = hst.get('gross_includes_pallet')
                if isinstance(proposed, dict) and proposed.get('refs'):
                    try:
                        if all(r.get('source') == source and r.get('sheet') == sheet
                               and validate_cell_coordinate(r.get('cell'))[0] in (1, row)
                               for r in proposed['refs']):
                            basis = proposed
                    except (TypeError, ValueError, AttributeError):
                        problems.append({'record_id': observed.get('id'), 'field': 'gross_includes_pallet',
                                         'reason': '毛重含托口径缺少有效原行引用，保留未知。'})
        count = {'op': 'divide', 'args': [expr('单品托装数量'), expr(q)]}
        histories.append({
            'id': 'master-' + observed['id'],
            'updated_on': observation['updated_on'],
            'complete': True,
            'pallet_count': {
                'role': 'single_pallet',
                'identity': ref('包装口径'),
                'role_ref': ref('包装口径', True),
            },
            'parts': [{'pack': observed['id'], 'cartons': count}],
            'size': [expr(k, 'cm') for k in ('托长(cm)', '托宽(cm)', '托高(cm)')],
            'net': expr('单托净重(kg)', 'kg'),
            'gross': expr('单托毛重(kg)', 'kg'),
            'cbm': expr('单托材积(m³)', 'm3'),
            'tare': None,
            'gross_includes_pallet': basis,
            'refs': [ref(k) for k in ('单品托装数量', '托长(cm)', '托宽(cm)', '托高(cm)', '单托净重(kg)', '单托毛重(kg)')
                     if k in columns and fields.get(k) is not None],
        })
    result['observations'], result['pallets'], result['issues'] = observations, histories, problems
    return result
