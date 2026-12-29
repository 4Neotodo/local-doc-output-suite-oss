"""识别服务偶尔把约定好的某一处写成别的格式：原件位置写成“Sheet1!A5”这样的文字、单个值写成列表、对象写成文字。
程序按约定格式取值时会出错，一处就能让整份文件、甚至整批失败。这里在读回答的入口统一整理一次，后面各处不必各自防。

只整理格式，不改内容：能一一对应的换成约定的写法，换不了的当作没有给这一项，由原有的核对和提示处理。"""
from __future__ import annotations

import re

from openpyxl.utils.cell import get_column_letter, range_boundaries

# 约定为单个值（文字、数字、是否）的键。
_SINGLE = frozenset('''role sheet cell column kind status identity value unit unit_basis aggregation scope field document document_id bl_id pl_row
    amount_row_id cargo_key page part row raw_value display_decimals basis confirmed same_as separator prefix suffix before range
    customs_header_row'''.split())
# 约定为对象的键；原件位置（ref、*_ref）另行处理。
_OBJECT = frozenset('''anchor c1_header customs_columns pl_layout master_layout customs_assessment assessment'''.split())
# 单据和货物行的这两处，每一项都约定为带原件位置的对象；只给了一段文字的没有位置可以回查，不能用。
_LOCATED = ('fields', 'c1_header')
# 约定为一组对象的键。
_OBJECTS = frozenset('''metrics cargo targets customs_rows customs_links groups measurements reference_sets notice_matches
    cargo_checks header_checks equivalent_bl_views visual_requests packing_observations customers master_layouts'''.split())
# 约定为一组单个值的键。
_VALUES = frozenset('''invoice_ids pl_ids bl_ids shipping_notice_ids document_ids reference_ids source_rows invoice_numbers
    cells'''.split())
_CELL = re.compile(r"""^\s*(?:'?(?P<sheet>[^!'"]+)'?\s*!\s*)?\$?(?P<column>[A-Za-z]{1,3})\$?(?P<row>[1-9]\d{0,6})\s*$""")
_DROP = object()
# 约定的键都是小写英文开头的一个词；识别服务有时在前面多写几个字或标点，如“So the role”“，pl_row”。
_KEY = re.compile(r'[a-z_][A-Za-z0-9_]*')
_KEY_TAIL = re.compile(r'(?<![A-Za-z0-9_])[a-z_][A-Za-z0-9_]*$')


def _is_single(value):
    return value is None or isinstance(value, (str, int, float, bool))


def _single(value):
    if isinstance(value, list) and len(value) == 1:
        value = value[0]
    if isinstance(value, dict):
        value = value.get('value', value)
    return value if _is_single(value) else _DROP


def _small_area(area):
    if not isinstance(area, str) or not re.fullmatch(r'\s*[A-Za-z]{1,2}[1-9]\d{0,6}:[A-Za-z]{1,2}[1-9]\d{0,6}\s*', area):
        return []
    left, top, right, bottom = range_boundaries(area.strip().upper())
    if (right - left + 1) * (bottom - top + 1) > 12:  # 先算大小：整张表的区域展开会卡住
        return []
    return [f'{get_column_letter(column)}{row}' for row in range(top, bottom + 1) for column in range(left, right + 1)]


def _reference(value):
    if isinstance(value, list) and len(value) == 1:
        value = value[0]
    if isinstance(value, str) and (found := _CELL.match(value)):
        cell = found['column'].upper() + found['row']
        return {'sheet': found['sheet'].strip(), 'cell': cell} if found['sheet'] else {'cell': cell}
    if not isinstance(value, dict):
        return {}
    if isinstance(value.get('cell'), list) and 'cells' not in value:
        value = {**{key: item for key, item in value.items() if key != 'cell'}, 'cells': value['cell']}
    cells = value.get('cells')
    if isinstance(cells, list) and cells and all(isinstance(item, dict) and item.get('cell') for item in cells):
        sheets = {item.get('sheet') or value.get('sheet') for item in cells}  # 每一格各自带着表名
        if len(sheets) == 1:
            value = {**value, 'sheet': sheets.pop(), 'cells': [item['cell'] for item in cells]}
    value = {key: item for key, item in tidy(value).items() if item is not None}  # 写成空的等于没写，按这份单据的表或唯一一页找
    if value.get('sheet') and not value.get('cell') and not value.get('cells'):
        # 只写了一小片区域，如勾选框所在的“B37:C38”；大片区域说的是图片，不展开。
        spans = [span for key in ('region', 'range', 'cell_range') if (span := _small_area(value.get(key)))]
        if spans:
            value['cells'] = spans[0]
    if str(value.get('page', '')).strip().isdigit():
        value['page'] = int(value['page'])
    return value


def _sides(check):
    return [check[side] for side in ('bl', 'reference', 'pl') if side in check]


def _selects(side):
    return isinstance(side, list) and all(isinstance(item, dict) and item.get('document_id') for item in side)


def _shaped(key, value):
    if key == 'ref' or key.endswith('_ref'):
        return _reference(value) if value is not None else _DROP
    if key in _SINGLE:
        return _single(value)
    if key in {'fields', 'protected_ranges'} and not isinstance(value, (dict, list)):
        return [value] if isinstance(value, str) else _DROP
    if key == 'protected_ranges' and isinstance(value, dict):
        value = [value]
    if key in _OBJECT:
        if isinstance(value, list) and len(value) == 1:
            value = value[0]
        return tidy(value) if isinstance(value, dict) else _DROP
    if key in {'documents', 'patches', 'template_plans'}:
        return [_document(item) for item in value] if isinstance(value, list) else _document(value)
    if key == 'measurements':
        # 比较范围没有写明是哪份单据的（如只写 [1]）整条舍去：只舍一边会拿不全的数去比，留着会让整组对应失败。
        items = [value] if isinstance(value, dict) else value
        return [tidy(item) for item in items if isinstance(item, dict) and all(map(_selects, _sides(item)))] if isinstance(items, list) else _DROP
    if key in _OBJECTS:
        items = [value] if isinstance(value, dict) else value
        return [tidy(item) for item in items if isinstance(item, dict)] if isinstance(items, list) else _DROP
    if key in _VALUES:
        items = value if isinstance(value, list) else [value]
        return [item for raw in items if (item := _single(raw)) is not _DROP and item is not None]
    return tidy(value)


def _located(fields):
    if not isinstance(fields, dict):
        return fields
    found = {name: item[0] if isinstance(item, list) and len(item) == 1 else item for name, item in fields.items()}
    return {name: item for name, item in found.items() if item is None or isinstance(item, dict)
            or name == 'source_reference' and isinstance(item, list)}  # 一行货可以引用几个来源


def _document(value):
    """一份单据、对它的修改，或一份模板计划。"""
    if not isinstance(value, dict):
        return value
    value = tidy(value)
    if isinstance(value.get('fields'), list):  # 出货通知的各项常写成一串，名字有时写在 field 而不是 key
        value['fields'] = [{'key': item['field'], **{key: part for key, part in item.items() if key != 'field'}}
                           if isinstance(item, dict) and item.get('field') and not item.get('key') else item for item in value['fields']]
    for row in value.get('customs_rows') or ():
        # 识别服务有时把这一行的包装数据写进了字段里；约定的位置在行上。
        if isinstance(row.get('fields'), dict) and (found := row['fields'].pop('packing_observations', None)):
            row.setdefault('packing_observations', found)
    for owner in (value, *(value.get('customs_rows') or ())):
        for key in _LOCATED:
            if key in owner:
                owner[key] = _located(owner[key])
    return value


def _named(value):
    """名字前面多写了字的，去掉多写的部分；还原不了、或和已有的重名的舍去。162 份真实回答里有 16 份这样。"""
    if all(_KEY.fullmatch(key) for key in value):
        return value
    found = {key: item for key, item in value.items() if _KEY.fullmatch(key)}
    for key, item in value.items():
        if not _KEY.fullmatch(key) and (tail := _KEY_TAIL.search(key)):
            found.setdefault(tail[0], item)
    if not found and len(value) == 1:
        # 唯一的键无法还原时，回答可能只是在字段对象外多包了一层。
        inner = next(iter(value.values()))
        if isinstance(inner, dict):
            return inner
    return found


def tidy(value):
    if isinstance(value, list):
        return [tidy(item) for item in value]
    if not isinstance(value, dict):
        return value
    return {key: item for key, raw in _named(value).items() if (item := _shaped(key, raw)) is not _DROP}
