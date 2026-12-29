"""§16.1–2：只回读模型指出的来源 PI 列和本次总数量格。"""
from dataclasses import dataclass, field
from decimal import Decimal
import re
import unicodedata


ZERO_WIDTH = dict.fromkeys(map(ord, '\u200b\u200c\u200d\ufeff'), None)


def identity(value):
    return ''.join(unicodedata.normalize('NFKC', str(value)).translate(ZERO_WIDTH).split()).casefold()


def shipment_quantity(source, row):
    fields = row.get('fields') or {}
    item = fields.get('quantity')
    if not isinstance(item, dict) or item.get('confirmed') is False:
        return None
    anchor, ref = row.get('anchor') or {}, item.get('ref') or {}
    sheet = anchor.get('sheet')
    if not sheet or not isinstance(ref, dict) or ref.get('sheet', sheet) != sheet or not getattr(source, 'workbook', None):
        return None
    try:
        cell = source.workbook[sheet][ref['cell']]
        if cell.row != anchor['row']:
            return None
        fact = source.facts.get((sheet, cell.coordinate))
        if fact is not None:
            return fact.numeric_value()
        if type(cell.value) in (int, float, Decimal):
            return Decimal(str(cell.value))
    except (KeyError, TypeError, ValueError, AttributeError, ArithmeticError):
        return None


@dataclass
class References:
    fixed: set = field(default_factory=set)
    positions: set = field(default_factory=set)
    pis: list = field(default_factory=list)
    originals: list = field(default_factory=list)
    repeated: bool = False
    unscoped: bool = False

    @property
    def keys(self):
        return self.fixed | self.positions


def references(source, doc, row, pi_facts=()):
    """旧 PI/17 只在同套发票与箱单之间作位置；不能由右侧采购引用产生行键。"""
    result = References()
    if not getattr(source, 'workbook', None):
        return result
    anchor, fields = row['anchor'], row['fields']
    sheet = anchor.get('sheet', doc.get('sheet'))
    if sheet not in source.workbook.sheetnames:
        return result
    ws = source.workbook[sheet]
    if not pi_facts and fields.get('pi_reference'):
        item = fields.get('pi_number')
        if isinstance(item, dict):
            try:
                fact = source.field_value(item, sheet=sheet)
                ref = item['ref']
                actual = ws[ref['cell']].row
                span = item.get('block_rows', [])
                if fact[0] and ref.get('sheet', sheet) == sheet and (actual == anchor['row'] or
                        len(span) == 2 and span[0] <= actual <= anchor['row'] <= span[1]):
                    pi_facts = [fact]
            except (ValueError, KeyError, TypeError, AttributeError):
                pass
    declared = fields.get('pi_reference') or fields.get('pi_number') or []
    header = fields.get('pi_ref_header') or {}
    for item in declared if isinstance(declared, list) else [declared]:
        if not isinstance(item, dict) or item.get('confirmed') is False:
            continue
        ref = item.get('ref') or {}
        if (not isinstance(ref, dict) or ref.get('sheet', sheet) != sheet
                or ref.get('document_id', doc.get('id')) != doc.get('id')):
            continue
        try:
            cell = ws[ref['cell']]
            if cell.row != anchor['row'] or cell.value is None:
                continue
            raw = str(cell.value)
            location = source.location(ref, sheet=sheet)
            head_ref = header.get('ref') or {}
            head = ws[head_ref['cell']] if head_ref.get('cell') else None
            if head is None and type(doc.get('customs_header_row')) is int and doc['customs_header_row'] > 0:
                head = ws.cell(doc['customs_header_row'], cell.column)
            fixed_column = (head is not None and head_ref.get('sheet', sheet) == sheet
                            and header.get('confirmed') is not False and head.row < cell.row
                            and head.column == cell.column and identity(head.value).replace('.', '') == 'refno')
        except (ValueError, KeyError, TypeError, AttributeError):
            continue
        if fixed_column or fields.get('pi_reference'):
            result.originals.append((raw, location))
        for part in raw.splitlines():
            part = part.strip()
            if not part:
                continue
            number = re.fullmatch(r'(.+?)\s*[/／]\s*([0-9]+)\s*([（(]编号重复[）)])?', part)
            position = re.fullmatch(r'(.+?)\s*[（(]原表第\s*([0-9]+)\s*行[）)]', part)
            if number:
                pi, index, duplicate = number.groups()
                result.pis.append((pi.strip(), location))
                if duplicate:
                    result.repeated = True
                elif fixed_column and int(index) > 0:
                    result.fixed.add(f'{identity(pi)}/{int(index)}')
                elif not fixed_column:
                    result.positions.add(f'{identity(pi)}（原表第{int(index)}行）')
            elif position:
                pi, index = position.groups()
                result.pis.append((pi.strip(), location))
                result.positions.add(f'{identity(pi)}（原表第{int(index)}行）')
            elif re.search(r'!.+:R[0-9]+$', part, re.I):
                result.positions.add(identity(part))
            elif fields.get('pi_reference') and not part.isdigit() and any(identity(part) == identity(v) for v, _ in pi_facts):
                result.pis.append((part, location))
            elif fixed_column and re.fullmatch('[0-9]+', part) and int(part) > 0:
                # 单独的数字不能同时证明它属于哪个 PI。
                pis = {identity(value) for value, place in pi_facts if place != location}
                if len(pis) == 1:
                    result.fixed.add(f'{next(iter(pis))}/{int(part)}')
                else:
                    result.unscoped = True
    return result
