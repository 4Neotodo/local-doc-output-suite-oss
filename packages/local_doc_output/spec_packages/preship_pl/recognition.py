"""模型只做结构与业务引用的语义识别；所有引用须回到原单元格验证，匹配判定不在此处。"""
from __future__ import annotations

import json
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl.utils import get_column_letter

from local_doc_output.ai_structuring import (
    AITextRequest, StructuredResultError, structure_business_input)
from local_doc_output.source_materials import AITextMaterial
from .common import (OpenedWorkbook, comparable, split_coordinate, text, used_cells,
                     valid_cell, valid_column)

HERE = Path(__file__).parent
VIA = {'same_row', 'merged', 'block'}


POLICY = {'policy': 'preship-pl-whole-workbook:v1', 'initial_effort': 'high', 'review_effort': 'high',
          'max_dump_cells': 12000, 'max_cell_characters': 400}


def policy():
    return dict(POLICY)


def dump_workbook(book: OpenedWorkbook, *, limits=None) -> str:
    """Neutral cell listing; no business role is inferred here."""
    limits = limits or policy()
    lines, budget = [f'工作簿：{book.name}'], limits['max_dump_cells']
    for sheet in book.sheet_names():
        ws = book.formulas[sheet]
        lines.append(f'\n工作表「{sheet}」')
        if ws.merged_cells.ranges:
            lines.append('合并区域：' + '，'.join(sorted(str(r) for r in ws.merged_cells.ranges)))
        hidden_rows = sorted(r for r, d in ws.row_dimensions.items() if d.hidden)
        if hidden_rows:
            lines.append('隐藏行：' + ','.join(map(str, hidden_rows)))
        current, parts = None, []
        for row, column, shown in used_cells(book, sheet):
            if budget <= 0:
                lines.append('（内容过多，其后单元格未提供）')
                break
            budget -= 1
            if row != current:
                if parts:
                    lines.append(f'行{current}：' + '｜'.join(parts))
                current, parts = row, []
            value = shown.replace('\r', ' ').replace('\n', '⏎')
            if len(value) > limits['max_cell_characters']:
                value = value[:limits['max_cell_characters']] + '…'
            parts.append(f'{column}{row}={value}')
        if parts:
            lines.append(f'行{current}：' + '｜'.join(parts))
    return '\n'.join(lines)


class _Step:
    """Package protocol object for one bounded structure call, with one evidence repair."""
    prompt_name = ''

    def __init__(self, descriptor, book: OpenedWorkbook, effort=None):
        self.descriptor = descriptor
        self.book = book
        self.effort = effort or policy()['initial_effort']
        self.correction = ''
        self.lenient = False
        self.last_response = ''
        self.call_count = 0
        self.evidence_notes = []
        self.repaired = False

    def build_ai_request(self, materials):
        prompt = (HERE / self.prompt_name).read_text(encoding='utf-8')
        parts = [prompt, '\n来源（不是业务身份）：' + self.book.name, materials[0].content]
        if self.correction:
            parts.extend(['\n一次有界复核：上次返回存在下列无法在原单元格验证的内容。只修正这些项，保留其余有效结果；仍无依据则给空数组或null。',
                          self.correction])
        self.call_count += 1
        return AITextRequest('\n'.join(parts), reasoning_effort=self.effort,
                             thinking_policy='disabled' if self.effort == 'low' else None)

    def parse_ai_response(self, response):
        self.last_response = response.content
        start = response.content.find('{')
        if start < 0:
            raise ValueError('缺少顶层JSON对象')
        value, _ = json.JSONDecoder(parse_float=str).raw_decode(response.content[start:])
        if not isinstance(value, dict) or not isinstance(value.get('sheets'), list):
            raise ValueError('顶层必须是含 sheets 数组的JSON对象')
        self.evidence_notes = []
        result = self.validate(value)
        if self.evidence_notes and not self.lenient:
            raise ValueError('；'.join(self.evidence_notes[:20]))
        return result

    def run(self, service):
        material = AITextMaterial(self.book.name, dump_workbook(self.book))
        try:
            return structure_business_input(self, service, (material,))
        except StructuredResultError as error:
            self.correction = json.dumps({'previous_response': self.last_response[:20000],
                                          'problems': str(error.__cause__ or error)[:4000]}, ensure_ascii=False)
            self.lenient = True
            self.repaired = True
            self.effort = policy()['review_effort']
            return structure_business_input(self, service, (material,))
        finally:
            self.last_response = self.correction = ''

    def validate(self, value):
        raise NotImplementedError


# ---------------------------------------------------------------- PL ----------------------------------------------

@dataclass
class Ref:
    value: str
    cell: str
    via: str = 'same_row'


@dataclass
class PLRow:
    row: int
    pi: list = field(default_factory=list)
    po: list = field(default_factory=list)
    factory_names: list = field(default_factory=list)
    factory_codes: list = field(default_factory=list)
    zero_quantity: bool = False


@dataclass
class PLSheet:
    sheet: str
    header_row: int | None
    product_rows: list
    ref_col: str | None
    factory_col: str | None
    rows: dict
    code_mappings: list
    issues: list


class PLStep(_Step):
    prompt_name = 'prompt_pl.txt'

    def _ref(self, item, sheet, row, label):
        """Return a verified Ref or None; rejected evidence is recorded for repair/reporting."""
        if not isinstance(item, dict):
            self.evidence_notes.append(f'{sheet}!第{row}行{label}不是对象')
            return None
        value, cell, via = text(item.get('value')).strip(), item.get('cell'), item.get('via', 'same_row')
        if not value:
            return None
        if not valid_cell(cell) or via not in VIA:
            self.evidence_notes.append(f'{sheet}!第{row}行{label}“{value}”缺少有效单元格或via')
            return None
        try:
            shown = self.book.display(sheet, cell)
        except Exception:
            self.evidence_notes.append(f'{sheet}!{cell}不是有效单元格（第{row}行{label}“{value}”）')
            return None
        if comparable(value) not in comparable(shown):
            self.evidence_notes.append(f'{sheet}!{cell}原文不含“{value}”（第{row}行{label}）')
            return None
        cell_row = split_coordinate(cell)[1]
        if cell_row != row:
            if via == 'merged':
                anchor = self.book.merged_anchor(sheet, cell)
                if not self.book.merged_covers(sheet, anchor, row):
                    self.evidence_notes.append(f'{sheet}!{cell}并未合并覆盖第{row}行（{label}“{value}”）')
                    return None
            elif via == 'block':
                if cell_row > row:
                    self.evidence_notes.append(f'{sheet}!{cell}在第{row}行下方，不能作为分组标题（{label}“{value}”）')
                    return None
            else:
                self.evidence_notes.append(f'{sheet}!{cell}不在第{row}行，却声明same_row（{label}“{value}”）')
                return None
        return {'value': value, 'cell': cell, 'via': via}

    def validate(self, payload):
        sheets, seen = [], set()
        for item in payload['sheets']:
            if not isinstance(item, dict) or not isinstance(item.get('sheet'), str):
                raise ValueError('sheets 项必须含工作表名')
            name = item['sheet']
            if name not in self.book.sheet_names():
                raise ValueError(f'工作表「{name}」不存在')
            if name in seen:
                raise ValueError(f'工作表「{name}」重复')
            seen.add(name)
            if item.get('is_pl') is not True:
                continue
            ws = self.book.formulas[name]
            product_rows = item.get('product_rows')
            if (not isinstance(product_rows, list) or not product_rows
                    or any(type(r) is not int or not 1 <= r <= ws.max_row for r in product_rows)):
                raise ValueError(f'工作表「{name}」product_rows 须为实际行号的完整数组')
            product_rows = sorted(set(product_rows))
            header_row = item.get('header_row')
            if header_row is not None and (type(header_row) is not int or not 1 <= header_row <= ws.max_row
                                           or header_row in product_rows):
                raise ValueError(f'工作表「{name}」header_row 无效')
            columns = []
            for key in ('ref_col', 'factory_col'):
                column = item.get(key)
                if column is not None and not valid_column(column):
                    raise ValueError(f'工作表「{name}」{key}须为列字母或null')
                columns.append(column)
            rows = {}
            for entry in item.get('rows') or []:
                if not isinstance(entry, dict) or entry.get('row') not in product_rows:
                    raise ValueError(f'工作表「{name}」rows 含非 product_rows 的行')
                row = entry['row']
                if row in rows:
                    raise ValueError(f'工作表「{name}」第{row}行重复')
                cell = entry.get('quantity_cell')
                if cell is not None and (not valid_cell(cell) or split_coordinate(cell)[1] != row):
                    self.evidence_notes.append(f'{name}第{row}行的本次出货数量格不在本行，请核对')
                    cell = None
                quantity = self.book.values[name][cell].value if cell else None
                parsed = {'row': row, 'zero_quantity': type(quantity) in (int, float) and quantity == 0}
                for key in ('pi', 'po', 'factory_names', 'factory_codes'):
                    refs = entry.get(key) or []
                    if not isinstance(refs, list):
                        raise ValueError(f'工作表「{name}」第{row}行{key}须为数组')
                    found = [self._ref(r, name, row, key) for r in refs]
                    parsed[key] = [r for r in found if r is not None]
                rows[row] = parsed
            mappings = []
            for mapping in item.get('code_mappings') or []:
                if not isinstance(mapping, dict):
                    continue
                code, factory, cell = text(mapping.get('code')).strip(), text(mapping.get('name')).strip(), mapping.get('cell')
                if not (code and factory and valid_cell(cell)):
                    continue
                try:
                    shown = comparable(self.book.display(name, cell))
                except Exception:
                    continue
                if comparable(code) in shown and comparable(factory) in shown:
                    mappings.append({'code': code, 'name': factory, 'cell': cell})
                else:
                    self.evidence_notes.append(f'{name}!{cell}原文未同时含代码“{code}”和简称“{factory}”')
            sheets.append({'sheet': name, 'header_row': header_row, 'product_rows': product_rows,
                           'ref_col': columns[0], 'factory_col': columns[1], 'rows': list(rows.values()),
                           'code_mappings': mappings, 'issues': [text(i) for i in item.get('issues') or []]})
        return {'sheets': sheets}

    def run(self, service):
        """Typed result; the provider-facing contract itself stays plain JSON."""
        plain = super().run(service)
        return {'sheets': [PLSheet(
            item['sheet'], item['header_row'], item['product_rows'], item['ref_col'], item['factory_col'],
            {entry['row']: PLRow(entry['row'], *(
                [Ref(r['value'], r['cell'], r['via']) for r in entry[key]]
                for key in ('pi', 'po', 'factory_names', 'factory_codes')),
                zero_quantity=entry['zero_quantity']) for entry in item['rows']},
            item['code_mappings'], item['issues']) for item in plain['sheets']]}


# ------------------------------------------------------------- delivery table ---------------------------------------

HEADER_SALES, HEADER_PO, HEADER_SUPPLIER = '销售订单号', '采购订单号', '供应商名称'
CODE_HEADERS = ('工厂代码', '供应商代码', '工厂编码')


@dataclass
class DeliveryRecord:
    sales: str
    po: str
    supplier: str
    code: str
    file: str
    sheet: str
    row: int


def deterministic_layouts(book: OpenedWorkbook):
    """Fixed field contract: the three exact header labels, each once, on one row."""
    found = []
    for sheet in book.sheet_names():
        ws = book.formulas[sheet]
        for row in range(1, min(ws.max_row, 30) + 1):
            labels = {}
            for number in range(1, ws.max_column + 1):
                column = get_column_letter(number)
                shown = book.display(sheet, f'{column}{row}')
                if shown.strip():
                    labels.setdefault(comparable(shown), []).append(column)
            wanted = [labels.get(comparable(x), []) for x in (HEADER_SALES, HEADER_PO, HEADER_SUPPLIER)]
            if all(len(w) == 1 for w in wanted):
                code = [labels[comparable(h)][0] for h in CODE_HEADERS if len(labels.get(comparable(h), [])) == 1]
                found.append({'sheet': sheet, 'header_row': row, 'sales_col': wanted[0][0], 'po_col': wanted[1][0],
                              'supplier_col': wanted[2][0], 'code_col': code[0] if len(code) == 1 else None})
                break
    return found


class DeliveryStep(_Step):
    prompt_name = 'prompt_delivery.txt'

    def validate(self, payload):
        layouts = []
        for item in payload['sheets']:
            if not isinstance(item, dict) or item.get('sheet') not in self.book.sheet_names():
                raise ValueError('sheets 项须含实际工作表名')
            header = item.get('header_row')
            ws = self.book.formulas[item['sheet']]
            if type(header) is not int or not 1 <= header <= ws.max_row:
                raise ValueError(f'「{item["sheet"]}」header_row 无效')
            layout = {'sheet': item['sheet'], 'header_row': header}
            for key in ('sales_col', 'po_col', 'supplier_col', 'code_col'):
                column = item.get(key)
                if column is None and key == 'code_col':
                    layout[key] = None
                    continue
                if not valid_column(column) or not self.book.display(item['sheet'], f'{column}{header}').strip():
                    raise ValueError(f'「{item["sheet"]}」{key}须指向表头行中有文字的列')
                layout[key] = column
            layouts.append(layout)
        return {'layouts': layouts}


def delivery_records(book: OpenedWorkbook, layouts) -> list:
    """Deterministic row reading below a verified header; merged anchor values extend downward."""
    records = []
    for layout in layouts:
        sheet, ws = layout['sheet'], book.formulas[layout['sheet']]

        def value(column, row):
            return text(book.display(sheet, book.merged_anchor(sheet, f'{column}{row}'))).strip()

        for row in range(layout['header_row'] + 1, ws.max_row + 1):
            sales, po = value(layout['sales_col'], row), value(layout['po_col'], row)
            if not sales or not po:
                continue
            code = value(layout['code_col'], row) if layout.get('code_col') else ''
            records.append(DeliveryRecord(sales, po, value(layout['supplier_col'], row), code, book.name, sheet, row))
    return records
