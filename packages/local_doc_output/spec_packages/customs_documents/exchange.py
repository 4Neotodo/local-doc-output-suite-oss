"""Zero-model reader for the versioned customs exchange sheets of a final PL.

Contract: docs/02_dev_plans/project_reboot/SCENARIO4_CHAIN_PLAN_20261104.md §2.
The scenario-4 package writes these sheets; this module only maps their
declared columns to the source facts the business layer already consumes.
"""
from __future__ import annotations

import re

from openpyxl import load_workbook

DETAIL_SHEET, DETAIL_MARK = '报关明细交换', 'LDOS_CUSTOMS_DETAIL'
HEADER_SHEET, HEADER_MARK = '报关表头交换', 'LDOS_CUSTOMS_HEADER'
VERSION = 'v1'
DETAIL_COLUMNS = ('行ID,PL工作表,PL行号,PI号,采购PO,来源引用,工厂代码,工厂简称,客户产品型号,英文描述,产品数量,产品单位,箱数,'
    '包装组ID,包装组口径,包装组托数,包装组净重kg,包装组毛重kg,包装组材积m3,柜号,报关品名,报关单位,报关数量,报关金额,币种,'
    '金额口径,金额作用范围,共享计价组ID,货源地,海关编码,材质,用途,品牌状态,品牌名称,包装方式,报关型号,报关区块ID,待补与冲突,字段来源').split(',')
HEADER_COLUMNS = ['字段', '值', '来源']
HEADER_FIELDS = {'发票号': 'invoice_number', '发票日期': 'invoice_date', 'PL日期': 'pl_date', '买方名称': 'buyer',
    '买方地址': 'buyer_address', '起运港': 'origin_port', 'PL目的地': 'final_destination',
    'PL最终目的国': 'final_destination_country', '成交方式': 'trade_term_code',
    '成交地点': 'trade_place', '表底唛头原文': 'shipping_mark', '表底品牌': 'bottom_brand', '柜号封号': 'container_seal',
    'BL更新字段': 'bl_updated_fields'}
ROW_FIELDS = {'PI号': 'pi_number', '采购PO': 'po_number', '来源引用': 'source_reference', '工厂代码': 'factory_id',
    '工厂简称': 'factory', '客户产品型号': 'model', '英文描述': 'description', '柜号': 'container',
    '报关品名': 'product_name', '货源地': 'supply_place', '海关编码': 'hs_code', '材质': 'material', '用途': 'use',
    '包装方式': 'packaging', '报关型号': 'customs_model'}
AMOUNT_FIELDS = {'销售': ('amount', 'currency'), '采购含税原币': ('purchase_amount', 'purchase_currency'),
    '已确认目标币': ('customs_amount', 'customs_currency')}
GROUP_METRICS = {'包装组托数': 'pallets', '包装组净重kg': 'net_weight', '包装组毛重kg': 'gross_weight', '包装组材积m3': 'volume'}
# Spec 3.5.2: an upstream gap in one of these fields is a notice only; a gap in any other
# field is an important notice.
NOTICE_ONLY_FIELDS = frozenset({'包装方式', '报关型号', '采购PO', '采购引用', '来源引用', 'PI号', '柜号'})
ITEM_START = re.compile(r'^[^:：;；，,。\s]{1,16}[:：]')


def pending_items(raw):
    """Split the 待补与冲突 cell into its "字段:说明" items.

    The upstream writes a full-width "；" between items and the contract only says "分号分隔",
    so both "；" and ";" separate items. A piece that does not start with "字段:" is the rest
    of the previous item's sentence (which had a semicolon of its own), not a new item."""
    items = []
    for part in re.split('[;；]', str(raw or '')):
        part = part.strip()
        if not part: continue
        if items and not ITEM_START.match(part): items[-1] += '；' + part
        else: items.append(part)
    return items


class ExchangeFormatError(ValueError):
    """The sheets are marked as the exchange format but do not match it."""


def text(v):
    if v is None: return None
    s = str(v).strip()
    return s or None


def _row_ranges(numbers):
    ordered = sorted({int(n) for n in numbers})
    if not ordered:
        return ''
    ranges = []
    start = prev = ordered[0]
    for n in ordered[1:]:
        if n == prev + 1:
            prev = n
        else:
            ranges.append(f'{start}–{prev}' if start != prev else str(start))
            start = prev = n
    ranges.append(f'{start}–{prev}' if start != prev else str(start))
    return '、'.join(ranges)


def _clean_upstream_text(value):
    return (str(value)
            .replace('字段文字不在所指原单元格中', '这一项没能从原件核实，已留空')
            .replace('场景四', 'BL审核及最终单据'))


def has_exchange(path):
    try:
        book = load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return False
    try:
        return DETAIL_SHEET in book.sheetnames or HEADER_SHEET in book.sheetnames
    finally:
        book.close()


def read_exchange(snapshot):
    path = snapshot.snapshot_path
    book = load_workbook(path, data_only=True)
    try:
        for name, mark, columns in ((DETAIL_SHEET, DETAIL_MARK, DETAIL_COLUMNS), (HEADER_SHEET, HEADER_MARK, HEADER_COLUMNS)):
            if name not in book.sheetnames:
                raise ExchangeFormatError(f'交换表格式不符：缺少工作表“{name}”')
            ws = book[name]
            if ws['A1'].value != mark or text(ws['B1'].value) != VERSION:
                raise ExchangeFormatError(f'交换表格式不符：“{name}”标记或版本不是 {mark} {VERSION}')
            header = [text(c.value) for c in ws[2]]
            while header and header[-1] is None:
                header.pop()
            if header != list(columns):
                raise ExchangeFormatError(f'交换表格式不符：“{name}”表头与合同不一致')
        source = snapshot.source_name

        def fact(v, where):
            return {'value': str(v).strip(), 'location': f'{source} / {where}', 'provenance': 'source',
                    'raw_sha256': snapshot.sha256}

        doc_fields, bottom_brand = {}, None
        ws = book[HEADER_SHEET]
        for row in ws.iter_rows(min_row=3):
            key, val = text(row[0].value), text(row[1].value)
            if key not in HEADER_FIELDS or val is None: continue
            where = f'{HEADER_SHEET}!B{row[0].row}'
            if HEADER_FIELDS[key] == 'bottom_brand': bottom_brand = (val, where); continue
            doc_fields[HEADER_FIELDS[key]] = fact(val, where)
        term = ' '.join(x for x in (text(doc_fields.get('trade_term_code', {}).get('value')),
                                    text(doc_fields.get('trade_place', {}).get('value'))) if x)
        if term: doc_fields['trade_term'] = fact(term, f'{HEADER_SHEET}!成交方式＋成交地点')

        ws = book[DETAIL_SHEET]
        rows, groups, issues, pending_groups = [], {}, [], {}
        for cells in ws.iter_rows(min_row=3):
            cell = dict(zip(DETAIL_COLUMNS, cells))
            if text(cell['行ID'].value) is None: continue
            n = cells[0].row
            def at(col): return f'{DETAIL_SHEET}!{cell[col].column_letter}{n}'
            fields = {}
            for col, key in ROW_FIELDS.items():
                if text(cell[col].value) is not None: fields[key] = fact(cell[col].value, at(col))
            qty_col, unit_col = ('报关数量', '报关单位') if text(cell['报关数量'].value) is not None else ('产品数量', '产品单位')
            for col, key in ((qty_col, 'quantity'), (unit_col, 'unit')):
                if text(cell[col].value) is not None: fields[key] = fact(cell[col].value, at(col))
            if text(cell['箱数'].value) is not None:
                fields['cartons'] = {**fact(cell['箱数'].value, at('箱数')), 'measurement': {'scope': 'row', 'basis': 'total'}}
            basis = text(cell['金额口径'].value)
            sheet, number = text(cell['PL工作表'].value), text(cell['PL行号'].value)
            row_num = int(number) if number and number.isdigit() else n
            row_sheet = sheet or DETAIL_SHEET
            if basis in AMOUNT_FIELDS:
                amount_key, currency_key = AMOUNT_FIELDS[basis]
                # Shared groups may carry the amount on one member only; every
                # member's own currency and basis remain independent source facts.
                if text(cell['币种'].value): fields[currency_key] = fact(cell['币种'].value, at('币种'))
                if basis == '销售': fields['amount_basis'] = fact('sales', at('金额口径'))
                if basis == '采购含税原币':
                    fields['purchase_tax_included'] = fact('true', at('金额口径'))
                    fields['purchase_amount_scope'] = fact('current_shipment', at('金额口径'))
                if basis == '已确认目标币': fields['customs_amount_confirmed'] = fact('true', at('金额口径'))
                if text(cell['报关金额'].value) is not None:
                    fields[amount_key] = fact(cell['报关金额'].value, at('报关金额'))
            elif text(cell['报关金额'].value) is not None:
                loc_desc = (f'{source} / {DETAIL_SHEET}第{n}行（对应{row_sheet}第{row_num}行）'
                            if row_sheet != DETAIL_SHEET else f'{source} / {DETAIL_SHEET}第{n}行')
                issues.append({'source': f'{source} / {at("金额口径")}', 'field': '报关金额',
                               'reason': f'{loc_desc} 金额口径未知，金额未采用',
                               'action': '在BL审核及最终单据补明金额口径后重新生成', 'kind': 'missing', 'important': True})
            state, name = text(cell['品牌状态'].value), text(cell['品牌名称'].value)
            if state == '行有logo' and name:
                fields['brand'] = fact(name, at('品牌名称')); fields['sub_logo'] = fact(name, at('品牌名称'))
            elif state == '有唛头' and bottom_brand:
                fields['brand'] = fact(*bottom_brand); fields['sub_logo_status'] = fact('无子logo', at('品牌状态'))
            elif state == '无唛头':
                fields['brand_status'] = fact('无牌', at('品牌状态')); fields['sub_logo_status'] = fact('无子logo', at('品牌状态'))
            row = {'id': f'exchange:{snapshot.sha256[:12]}:x{len(rows) + 1}', 'kind': 'goods', 'fields': fields,
                   'anchor': {'sheet': row_sheet, 'row': row_num},
                   'location': f'{source} / {text(cell["行ID"].value)}', 'source': source}
            group = text(cell['包装组ID'].value)
            if group:
                fields['package_id'] = {**fact(group, at('包装组ID')), 'upstream_column': True}
                groups.setdefault(group, []).append((row, cell, at))
            pricing = text(cell['共享计价组ID'].value)
            if text(cell['金额作用范围'].value) == '共享计价组' and pricing:
                row['pricing_group'] = 'exchange:' + pricing
            for item in pending_items(cell['待补与冲突'].value):
                name = re.split('[:：]', item, maxsplit=1)[0].strip()
                clean_item = _clean_upstream_text(item)
                pending_groups.setdefault((name, clean_item), []).append((n, at('待补与冲突'), row_sheet, row_num))
            rows.append(row)
        if not rows:
            raise ExchangeFormatError('交换表格式不符：报关明细交换没有货物行')
        for (name, clean_item), entries in pending_groups.items():
            if len(entries) == 1:
                ex_row, col_ref, pl_sheet, pl_row = entries[0]
                loc_desc = (f'{source} / {DETAIL_SHEET}第{ex_row}行（对应{pl_sheet}第{pl_row}行）'
                            if pl_sheet != DETAIL_SHEET else f'{source} / {DETAIL_SHEET}第{ex_row}行')
                issue_source = f'{source} / {col_ref}'
            else:
                ex_span = _row_ranges(e[0] for e in entries)
                by_sheet = {}
                for _, _, pl_sheet, pl_row in entries:
                    by_sheet.setdefault(pl_sheet, []).append(pl_row)
                pl_parts = [f'{sh}第{_row_ranges(rs)}行' for sh, rs in by_sheet.items()]
                diff_pl = any(sh != DETAIL_SHEET for sh in by_sheet)
                loc_desc = (f'{source} / {DETAIL_SHEET}第{ex_span}行（对应{"、".join(pl_parts)}，共{len(entries)}行）'
                            if diff_pl else f'{source} / {DETAIL_SHEET}第{ex_span}行（共{len(entries)}行）')
                issue_source = source
            action_text = ('若不影响本批输出可无需处理；如需追溯可在BL审核及最终单据补齐后重新生成'
                           if name in {'采购引用', '来源引用'} else '在BL审核及最终单据补齐后重新生成')
            issues.append({'source': issue_source, 'field': name,
                           'reason': f'{loc_desc} 上游待补：{clean_item}',
                           'action': action_text, 'kind': 'missing',
                           'important': name not in NOTICE_ONLY_FIELDS})
        grouped = {id(r) for members in groups.values() for r, _, _ in members}
        def carton_split(row, kind, cell, at):
            # Carton counts split into in-pallet and loose by the declared package kind.
            key = {'single_product_pallet': 'pallet_cartons', 'mixed_pallet': 'pallet_cartons', 'carton': 'loose_cartons'}.get(kind)
            if key and 'cartons' in row['fields']:
                other = 'loose_cartons' if key == 'pallet_cartons' else 'pallet_cartons'
                row['fields'][key] = dict(row['fields']['cartons'])
                row['fields'][other] = {**row['fields']['cartons'], 'value': '0'}
        for row in rows:
            if id(row) not in grouped: carton_split(row, 'carton', None, None)
        for group, members in groups.items():
            anchors = [dict(r['anchor']) for r, _, _ in members]
            kind = next((text(c['包装组口径'].value) for _, c, _ in members if text(c['包装组口径'].value)), None)
            for r, c, a in members: carton_split(r, kind, c, a)
            first, cell, at = members[0]
            for col, key in GROUP_METRICS.items():
                if text(cell[col].value) is not None:
                    first['fields'][key] = {**fact(cell[col].value, at(col)),
                        'measurement': {'scope': 'package', 'basis': 'total', 'coverage_anchors': anchors}}
        document = {'id': 'exchange:' + snapshot.sha256[:12], 'role': 'invoice_packing', 'rows': rows, 'fields': doc_fields,
                    'source': source, 'raw_sha256': snapshot.sha256}
        return {'documents': [document], 'issues': issues, 'recognition_reusable': True, 'exchange_version': VERSION}
    finally:
        book.close()
