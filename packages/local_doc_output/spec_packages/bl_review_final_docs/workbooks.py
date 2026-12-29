"""Surgical OOXML completion and the separate three-sheet review workbook.

Original workbook members are copied byte-for-byte unless an authorized cell,
its necessary wrap style or local row height changes. No openpyxl save of the
source workbook: drawings, caches, print settings and unknown extensions survive.
"""
from __future__ import annotations

import copy
import hashlib
import io
import math
import posixpath
import re
import unicodedata
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape, quoteattr
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.print_settings import PrintArea
from openpyxl.utils.cell import range_boundaries, column_index_from_string, get_column_letter
from local_doc_output.source_materials import validate_cell_coordinate
from .evidence import text, protected_region


NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
TAG = '{' + NS + '}'
_Q = r'(?:[A-Za-z_][\w.-]*:)?'
_CELLS = re.compile(r'<' + _Q + r'c\b[^>]*?(?:/>|>.*?</' + _Q + r'c\s*>)', re.S)
_ROWS = re.compile(r'<' + _Q + r'row\b[^>]*?(?:/>|>.*?</' + _Q + r'row\s*>)', re.S)


def _attribute(tag, key):
    match = re.search(r'\s' + re.escape(key) + r'\s*=\s*([\'"])(.*?)\1', tag.split('>')[0], re.S)
    return None if match is None else match.group(2)


def _set_attribute(opening, key, value):
    pattern = r'\s' + re.escape(key) + r'\s*=\s*([\'"])(.*?)\1'
    opening = re.sub(pattern, '', opening, flags=re.S)
    position = opening.rfind('/>') if opening.endswith('/>') else opening.rfind('>')
    return opening[:position] + f' {key}={quoteattr(str(value))}' + opening[position:]


def _member_sheets(data):
    with ZipFile(io.BytesIO(data)) as archive:
        workbook = ET.fromstring(archive.read('xl/workbook.xml'))
        relations = {r.attrib['Id']: r.attrib['Target'] for r in ET.fromstring(archive.read('xl/_rels/workbook.xml.rels'))}
        result = {}
        for sheet in workbook.find(TAG + 'sheets'):
            target = relations[sheet.attrib['{' + REL + '}id']]
            member = posixpath.normpath(target.lstrip('/') if target.startswith('/') else posixpath.join('xl', target))
            if not member.startswith('xl/') or member not in archive.namelist():
                raise ValueError('工作表关系不是原工作簿内的有效文件')
            result[sheet.attrib['name']] = member
        return result


def _units(value):
    return sum(2 if unicodedata.east_asian_width(c) in {'W', 'F'} else 1 for c in value)


def _geometry(ws, cell, value):
    min_col = max_col = cell.column
    min_row = max_row = cell.row
    for merged in ws.merged_cells.ranges:
        if cell.coordinate in merged:
            if cell.row != merged.min_row or cell.column != merged.min_col:
                raise ValueError('落点不是原合并区域左上锚点')
            min_col, min_row, max_col, max_row = merged.bounds
            break
    def column_width(col):
        dimensions = [v for v in ws.column_dimensions.values()
                      if (v.min or column_index_from_string(v.index)) <= col <= (v.max or column_index_from_string(v.index))]
        dimension = dimensions[0] if dimensions else None
        return 0 if dimension is not None and dimension.hidden else (dimension.width if dimension is not None else ws.sheet_format.defaultColWidth or 8.43)
    if any(ws.row_dimensions[row].hidden for row in range(min_row, max_row+1)):
        raise ValueError('目标区域包含隐藏行')
    if not column_width(cell.column):
        raise ValueError('目标区域包含隐藏列，不能写入后隐藏信息')
    if (min_col == max_col and min_row == max_row and not cell.alignment.wrap_text
            and cell.alignment.horizontal in (None, 'general', 'left') and '\n' not in value):
        # Excel already lets left-aligned text flow into adjacent empty cells.
        # Preserve that existing layout without merging cells or changing widths.
        limits = [area.max_col for area in PrintArea.from_string(ws.print_area).ranges if area.min_row <= cell.row <= area.max_row and area.min_col <= cell.column <= area.max_col]
        limit = min(limits) if limits else ws.max_column
        available = column_width(cell.column)
        for col in range(cell.column+1, limit+1):
            neighbor = ws.cell(cell.row, col)
            if neighbor.value is not None or isinstance(neighbor, MergedCell) or not column_width(col):
                break
            available += column_width(col)
        if _units(value) <= max(1, available-2) * 11 / max(8, float(cell.font.sz or 11)):
            return False, min_row, None
    width = 0.0
    for col in range(min_col, max_col + 1):
        dimensions = [v for v in ws.column_dimensions.values()
                      if (v.min or column_index_from_string(v.index)) <= col <= (v.max or column_index_from_string(v.index))]
        dimension = dimensions[0] if dimensions else None
        if dimension is not None and dimension.hidden:
            raise ValueError('目标区域包含隐藏列，不能写入后隐藏信息')
        width += (dimension.width if dimension is not None else ws.sheet_format.defaultColWidth or 8.43)
    if any(ws.row_dimensions[row].hidden for row in range(min_row, max_row + 1)):
        raise ValueError('目标区域包含隐藏行')
    font_size = float(cell.font.sz or 11)
    capacity = max(1.0, (width - 2.0) * 11.0 / max(8.0, font_size))
    lines = sum(max(1, math.ceil(_units(line) / capacity)) for line in value.split('\n'))
    height = sum(ws.row_dimensions[r].height or ws.sheet_format.defaultRowHeight or 15
                 for r in range(min_row, max_row + 1))
    extra = max(0.0, lines * font_size * 1.35 + 3 - height)
    initial = ws.row_dimensions[min_row].height or ws.sheet_format.defaultRowHeight or 15
    if extra > max(24, initial) or initial + extra > 409:
        raise ValueError('原区域无法可靠容纳完整内容；保留原值，不截断、不缩小字体或重排模板')
    return bool(lines > 1), min_row, (initial + extra if extra else None)


class _Styles:
    def __init__(self, raw):
        self.raw = raw
        self.root = ET.fromstring(raw)
        self.xfs = self.root.find(TAG + 'cellXfs')
        self.extra = []
        self.cache = {}

    def wrap(self, index):
        xf = self.xfs[index]
        alignment = xf.find(TAG + 'alignment')
        if alignment is not None and alignment.get('wrapText') in {'1', 'true'}:
            return index
        if index not in self.cache:
            new = copy.deepcopy(xf)
            alignment = new.find(TAG + 'alignment')
            if alignment is None:
                alignment = ET.SubElement(new, TAG + 'alignment')
            alignment.set('wrapText', '1')
            new.set('applyAlignment', '1')
            self.cache[index] = len(self.xfs) + len(self.extra)
            self.extra.append(ET.tostring(new, encoding='unicode'))
        return self.cache[index]

    def bytes(self):
        if not self.extra:
            return self.raw
        raw = self.raw.decode('utf-8')
        pattern = re.compile(r'(<' + _Q + r'cellXfs\b[^>]*>)(.*?)(</' + _Q + r'cellXfs\s*>)', re.S)
        matches = list(pattern.finditer(raw))
        if len(matches) != 1:
            raise ValueError('无法在原样式表中局部追加换行样式')
        match = matches[0]
        new = (_set_attribute(match.group(1), 'count', len(self.xfs) + len(self.extra)) +
               match.group(2) + ''.join(self.extra) + match.group(3))
        return (raw[:match.start()] + new + raw[match.end():]).encode('utf-8')


def _expanded_dimension(reference, coordinates):
    from openpyxl.utils.cell import get_column_letter
    a,b,x,y=range_boundaries(reference)
    for coordinate in coordinates:
        row,col=validate_cell_coordinate(coordinate)
        a,b,x,y=min(a,col),min(b,row),max(x,col),max(y,row)
    return f'{get_column_letter(a)}{b}:{get_column_letter(x)}{y}'


def _rich_text_patch(original_cell, shared_raw, sheet_xml, before, segments):
    """Edit only a changed interval wholly inside one original text run."""
    shared = _attribute(original_cell, 't') == 's'
    if shared:
        index = re.search(r'<' + _Q + r'v[^>]*>([0-9]+)</', original_cell)
        items = list(re.finditer(r'<' + _Q + r'si\b[^>]*?(?:/>|>.*?</' + _Q + r'si\s*>)', shared_raw, re.S))
        if index is None or int(index[1]) >= len(items):
            raise ValueError('原共享文本无法回查，保留该格')
        fragment = items[int(index[1])].group(0)
        namespace_source = shared_raw
    else:
        match = re.search(r'<' + _Q + r'is\b[^>]*>.*?</' + _Q + r'is\s*>', original_cell, re.S)
        if match is None:
            return None
        fragment, namespace_source = match.group(0), sheet_xml
    if not re.search(r'<' + _Q + r'r(?:\s|>)', fragment):
        return None
    root_tag = re.search(r'<(?!\?)[^>]+>', namespace_source).group(0)
    namespaces = dict((m[1], m[3]) for m in re.finditer(
        r'\s(xmlns(?::[\w.-]+)?)\s*=\s*([\'"])(.*?)\2', root_tag +
        original_cell[:original_cell.index('>') + 1] + fragment[:fragment.index('>') + 1]))
    declarations = ' '.join(f'{key}={quoteattr(value)}' for key, value in namespaces.items())
    try:
        root = ET.fromstring('<wrapper ' + declarations + '>' + fragment + '</wrapper>')[0]
    except ET.ParseError as error:
        raise ValueError('富文本命名空间无法局部保真，保留该格') from error
    runs = list(root)
    if (any(run.tag != TAG + 'r' for run in runs)
            or any(len(run.findall(TAG + 't')) != 1 or any(
                child.tag not in {TAG + 'rPr', TAG + 't'} for child in run) for run in runs)):
        raise ValueError('富文本含无法局部保真的附加结构，保留该格')
    texts = [run.find(TAG + 't').text or '' for run in runs]
    if ''.join(texts) != before:
        raise ValueError('富文本原文与已绑定值不一致，保留该格')
    spans, offset = [], 0
    for value in texts:
        spans.append((offset, offset + len(value)))
        offset += len(value)
    edits = defaultdict(list)
    for start, end, replacement in segments:
        old = before[start:end]
        if old == replacement:
            continue
        left = 0
        while left < min(len(old), len(replacement)) and old[left] == replacement[left]:
            left += 1
        right = 0
        while (right < min(len(old), len(replacement)) - left
               and old[len(old) - right - 1] == replacement[len(replacement) - right - 1]):
            right += 1
        first, last = start + left, end - right
        changed = replacement[left:len(replacement) - right if right else len(replacement)]
        owners = [i for i, (a, b) in enumerate(spans)
                  if (a <= first < last <= b if first != last else a < first < b)]
        if len(owners) != 1:
            raise ValueError('富文本实际变化跨样式或位于run边界，保留原格')
        i = owners[0]
        edits[i].append((first - spans[i][0], last - spans[i][0], changed))
    raw_runs = list(re.finditer(r'<' + _Q + r'r\b[^>]*>.*?</' + _Q + r'r\s*>', fragment, re.S))
    if len(raw_runs) != len(runs):
        raise ValueError('富文本分段无法逐一保真定位，保留该格')
    for i in sorted(edits, reverse=True):
        value = texts[i]
        for start, end, replacement in sorted(edits[i], reverse=True):
            value = value[:start] + replacement + value[end:]
        raw_run = raw_runs[i].group(0)
        match = re.search(r'<' + _Q + r't\b[^>]*?(?:/>|>.*?</' + _Q + r't\s*>)', raw_run, re.S)
        if match is None:
            raise ValueError('富文本值区无法回查，保留该格')
        original = match.group(0)
        opening = original[:original.index('>') + 1]
        prefix = re.match(r'<(' + _Q + r')t\b', opening).group(1)
        opening = opening[:-2] + '>' if opening.endswith('/>') else opening
        opening = _set_attribute(opening, 'xml:space', 'preserve')
        changed = opening + escape(value).replace('\r', '&#13;') + f'</{prefix}t>'
        raw_run = raw_run[:match.start()] + changed + raw_run[match.end():]
        fragment = fragment[:raw_runs[i].start()] + raw_run + fragment[raw_runs[i].end():]
    if shared:
        # Copy this one shared string into the target cell. Other references and
        # the original sharedStrings member remain byte-for-byte unchanged.
        namespaces['xmlns'] = NS
        declarations = ' '.join(f'{key}={quoteattr(value)}' for key, value in namespaces.items())
        fragment = '<is ' + declarations + '>' + fragment[fragment.index('>') + 1:fragment.rfind('</')] + '</is>'
    return fragment


def _replace_cells(raw, values, styles, wraps, heights, *, extend_dimension=False, rich_values=None):
    xml = raw.decode('utf-8')
    found = set()
    def cell_xml(original, coordinate):
        # Preserve original cell attributes/style and surrounding worksheet XML.
        opening = original[:original.index('>') + 1] if original else f'<c r="{coordinate}">'
        prefix_match = re.match(r'<(' + _Q + r')c\b', opening)
        prefix = prefix_match.group(1) if prefix_match else ''
        rich = (rich_values or {}).get(coordinate)
        if rich is None and re.search(r'<' + _Q + r'r(?:\s|>)', original):
            raise ValueError('目标原格含富文本分段样式，不能无依据重建；保留该格')
        opening = opening[:-2] + '>' if opening.endswith('/>') else opening
        opening = _set_attribute(opening, 't', 'inlineStr')
        if coordinate in wraps:
            style = styles.wrap(int(_attribute(opening, 's') or '0'))
            opening = _set_attribute(opening, 's', style)
        if rich is not None:
            return opening + rich + f'</{prefix}c>'
        literal = escape(values[coordinate]).replace('\r', '&#13;')
        return f'{opening}<{prefix}is><{prefix}t xml:space="preserve">{literal}</{prefix}t></{prefix}is></{prefix}c>'
    def change_cell(match):
        original = match.group(0)
        coordinate = _attribute(original, 'r')
        if coordinate not in values:
            return original
        if coordinate in found:
            raise ValueError('原工作表含重复单元格')
        found.add(coordinate)
        return cell_xml(original, coordinate)
    xml = _CELLS.sub(change_cell, xml)
    missing = set(values) - found
    def change_row(match):
        original = match.group(0)
        row = int(_attribute(original, 'r') or '0')
        opening = original[:original.index('>') + 1]
        body = original[len(opening):]
        row_missing = [c for c in missing if validate_cell_coordinate(c)[0] == row]
        if row_missing:
            if opening.endswith('/>'):
                prefix = re.match(r'<(' + _Q + r')row\b', opening).group(1)
                opening, body = opening[:-2] + '>', f'</{prefix}row>'
            for coordinate in sorted(row_missing, key=lambda c: validate_cell_coordinate(c)[1]):
                row_prefix = re.match(r'<(' + _Q + r')row\b', opening).group(1)
                new_cell = cell_xml(f'<{row_prefix}c r="{coordinate}">', coordinate)
                column = validate_cell_coordinate(coordinate)[1]
                following = next((m for m in _CELLS.finditer(body)
                                  if validate_cell_coordinate(_attribute(m.group(0), 'r'))[1] > column), None)
                position = following.start() if following else body.rfind('</')
                body = body[:position] + new_cell + body[position:]
                found.add(coordinate)
        if row in heights:
            opening = _set_attribute(_set_attribute(opening, 'ht', format(heights[row], '.3f')), 'customHeight', '1')
        return opening + body
    xml = _ROWS.sub(change_row, xml)
    if set(values) != found:
        raise ValueError('原表没有对应可编辑行；未新增行或模板')
    if extend_dimension:
        def dimension(match):
            original=match.group(0)
            return _set_attribute(original,'ref',_expanded_dimension(_attribute(original,'ref'),values))
        xml=re.sub(r'<' + _Q + r'dimension\b[^>]*/>',dimension,xml,count=1)
    return xml.encode('utf-8')


def _tree_value(element):
    return element.tag, tuple(sorted(element.attrib.items())), element.text or '', tuple(_tree_value(c) for c in element)


def _verify_sheet(before, after, cells, heights, *, extend_dimension=False):
    roots = [ET.fromstring(before), ET.fromstring(after)]
    if extend_dimension:
        old,new=(root.find(TAG+'dimension') for root in roots)
        if old is not None and new is not None:
            if new.get('ref')!=_expanded_dimension(old.get('ref'),cells):
                raise ValueError('报关扩展使用区域与实际新增单元格不一致')
            new.set('ref',old.get('ref'))
    for root in roots:
        for row in root.findall(TAG + 'sheetData/' + TAG + 'row'):
            if int(row.get('r', '0')) in heights:
                row.attrib.pop('ht', None)
                row.attrib.pop('customHeight', None)
            for cell in list(row):
                if cell.tag == TAG + 'c' and cell.get('r') in cells:
                    row.remove(cell)
    if _tree_value(roots[0]) != _tree_value(roots[1]):
        raise ValueError('回读发现授权区外的工作表结构/值/公式改变，停止该文件输出')


def complete_workbook(source, rows, destination):
    """Return file evidence; an individual unsafe field is kept, not batch-fatal."""
    original = getattr(source.snapshot.content_view, 'editable_workbook', None) or source.snapshot.snapshot_path.read_bytes()
    members = _member_sheets(original)
    grouped = defaultdict(list)
    for row in rows:
        if row.get('_patch'):
            p = row['_patch']
            grouped[(p['sheet'], p['cell'])].append(row)
    changed = defaultdict(dict)
    rich_values = defaultdict(dict)
    wraps, heights = defaultdict(set), defaultdict(dict)
    accepted_rows = []
    with ZipFile(io.BytesIO(original)) as archive:
        if len(archive.namelist()) != len(set(archive.namelist())):
            raise ValueError('原工作簿含重复ZIP成员，无法保真改写')
        if any(n.startswith('_xmlsignatures/') for n in archive.namelist()) and grouped:
            raise ValueError('原工作簿含数字签名，不能在改动后声称保留其有效性')
        styles = _Styles(archive.read('xl/styles.xml'))
        shared_raw = archive.read('xl/sharedStrings.xml').decode('utf-8') if 'xl/sharedStrings.xml' in archive.namelist() else ''
        failed_blocks = set()
        for (sheet, coordinate), records in grouped.items():
            try:
                ws = source.workbook[sheet]
                r, c = validate_cell_coordinate(coordinate)
                extension=all(record['_patch'].get('customs_extension') is True for record in records)
                if extension and any(c<=record['_patch']['print_boundary'] for record in records):
                    raise ValueError('报关扩展不得进入打印区域')
                if r > ws.max_row or (c > ws.max_column and not extension):
                    raise ValueError('落点超出原表区域，未新增字段')
                cell = ws[coordinate]
                if isinstance(cell, MergedCell) or cell.data_type in {'f', 'n', 'b', 'd', 'e'} and cell.value is not None:
                    raise ValueError('落点是合并从格、公式、数字、日期或错误值，禁止覆盖')
                if cell.hyperlink:
                    raise ValueError('目标含链接，不能留下与新文字不一致的旧链接')
                value = text(cell.value)
                segments = []
                identical_seals = {}
                for record in records:
                    p = record['_patch']
                    if p['before'] != value:
                        raise ValueError('该单元格的内容与读取时不一致，未补写')
                    for protected in p['protected_ranges']:
                        protected_sheet, (a, b, x, y) = protected_region(
                            protected, p.get('protected_sheet', sheet), source.workbook.sheetnames)
                        if protected_sheet == sheet and a <= c <= x and b <= r <= y:
                            raise ValueError('落点位于已识别业务明细/编号/日期/条款等保护区')
                    segment = (len(p['prefix']), len(value) - len(p['suffix']), p['replacement'])
                    if record.get('_fields') == ['container_seal'] and segment[0] == segment[1] and record.get('document_id'):
                        views = identical_seals.setdefault(segment, set())
                        if len(views) == 1 and record['document_id'] not in views:
                            views.add(record['document_id'])
                            continue
                        views.add(record['document_id'])
                    segments.append(segment)
                segments.sort(key=lambda s: (s[0], s[1]))
                if any(a[1] > b[0] or a[:2] == b[:2] for a, b in zip(segments, segments[1:])):
                    raise ValueError('同格多个补写区段重叠，保留该格，不任取其一')
                new_value = value
                for start, end, replacement in reversed(segments):
                    new_value = new_value[:start] + replacement + new_value[end:]
                if len(new_value) > 32767 or any(ord(ch) < 32 and ch not in '\n\r\t' for ch in new_value):
                    raise ValueError('内容超出合法Excel单元格范围；不截断')
                needs_wrap, height_row, height = (False,r,None) if extension else _geometry(ws, cell, new_value)
                sheet_xml = archive.read(members[sheet]).decode('utf-8')
                original_cell = next((m.group(0) for m in _CELLS.finditer(sheet_xml)
                                      if _attribute(m.group(0), 'r') == coordinate), '')
                rich = _rich_text_patch(original_cell, shared_raw, sheet_xml, value, segments)
                if rich is not None:
                    rich_values[sheet][coordinate] = rich
                changed[sheet][coordinate] = new_value
                if needs_wrap:
                    wraps[sheet].add(coordinate)
                if height is not None:
                    heights[sheet][height_row] = max(heights[sheet].get(height_row, 0), height)
                for record in records:
                    record['new'] = new_value
                accepted_rows.extend(records)
            except (ValueError, KeyError, TypeError, ET.ParseError) as error:
                for record in records:
                    record['status'], record['reason'] = '保留', str(error)
                    failed_blocks.update(record['_patch'].get('party_blocks', []))
        # A rejected address/contact must roll back its sibling company name.
        if failed_blocks:
            for (sheet, coordinate), records in grouped.items():
                if any(failed_blocks.intersection(r['_patch'].get('party_blocks', [])) for r in records):
                    changed[sheet].pop(coordinate, None)
                    rich_values[sheet].pop(coordinate, None)
                    wraps[sheet].discard(coordinate)
                    for record in records:
                        record['status'], record['reason'] = '保留', '主体块某格无法保真写入，整体保留以免拼接新旧信息'
                        if record in accepted_rows:
                            accepted_rows.remove(record)
            # Recompute only the geometry still needed by surviving changes.
            for sheet in heights:
                heights[sheet] = {}
                for coordinate, value in changed[sheet].items():
                    _, row, height = _geometry(source.workbook[sheet], source.workbook[sheet][coordinate], value)
                    if height is not None:
                        heights[sheet][row] = max(heights[sheet].get(row, 0), height)
        replacements = {}
        extension_sheets={r['_patch']['sheet']:r['_patch']['original_max_column'] for r in accepted_rows if r['_patch'].get('customs_extension')}
        for sheet, values in changed.items():
            member = members[sheet]
            before = archive.read(member)
            after = _replace_cells(before, values, styles, wraps[sheet], heights[sheet],
                extend_dimension=sheet in extension_sheets, rich_values=rich_values[sheet])
            _verify_sheet(before, after, set(values), heights[sheet],extend_dimension=sheet in extension_sheets)
            replacements[member] = after
        # Freeze the original effective print rectangle only when it was implicit.
        extension_sheets={r['_patch']['sheet']:r['_patch']['original_max_column'] for r in accepted_rows if r['_patch'].get('customs_extension')}
        implicit={sheet:last for sheet,last in extension_sheets.items() if not source.workbook[sheet].print_area}
        if implicit:
            from openpyxl.utils.cell import get_column_letter,quote_sheetname
            root=ET.fromstring(archive.read('xl/workbook.xml'))
            names=root.find(TAG+'definedNames')
            if names is None:
                names=ET.Element(TAG+'definedNames')
                calc=root.find(TAG+'calcPr')
                root.insert(list(root).index(calc) if calc is not None else len(root),names)
            for sheet,last in implicit.items():
                node=ET.SubElement(names,TAG+'definedName',{'name':'_xlnm.Print_Area','localSheetId':str(source.workbook.sheetnames.index(sheet))})
                node.text=f'{quote_sheetname(sheet)}!$A$1:${get_column_letter(last)}${source.workbook[sheet].max_row}'
            replacements['xl/workbook.xml']=ET.tostring(root,encoding='utf-8',xml_declaration=True)
        styled = styles.bytes()
        if styled != archive.read('xl/styles.xml'):
            replacements['xl/styles.xml'] = styled
        buffer = io.BytesIO()
        if not replacements:
            output = original
        else:
            with ZipFile(buffer, 'w') as target:
                target.comment = archive.comment
                for entry in archive.infolist():
                    target.writestr(copy.copy(entry), replacements.get(entry.filename, archive.read(entry.filename)))
            output = buffer.getvalue()
        with ZipFile(io.BytesIO(output)) as check:
            if archive.namelist() != check.namelist():
                raise ValueError('保存后工作簿成员不完整')
            for member in archive.namelist():
                if member not in replacements and archive.read(member) != check.read(member):
                    raise ValueError('保存后原工作簿未授权成员改变')
    check_book = load_workbook(io.BytesIO(output), data_only=False, keep_links=True)
    try:
        if check_book.sheetnames != source.workbook.sheetnames:
            raise ValueError('保存后Sheet结构改变')
        for sheet, values in changed.items():
            for coordinate, value in values.items():
                if check_book[sheet][coordinate].value != value or check_book[sheet][coordinate].data_type == 'f':
                    raise ValueError('保存后核对发现文件内容与拟补写内容不一致')
    finally:
        check_book.close()
    with destination.open('xb') as stream:
        stream.write(output)
    if destination.read_bytes() != output:
        destination.unlink(missing_ok=True)
        raise ValueError('保存后无法打开文件核对')
    for record in accepted_rows:
        record['status'], record['reason'] = '已写入', '已补写选定文字，并按需调整换行和行高。已核对保存后的内容'
    return dict(filename=destination.name, source_name=source.name, size_bytes=len(output),
                sha256=hashlib.sha256(output).hexdigest(), original_sha256=source.snapshot.sha256,
                changed_cells=sum(len(v) for v in changed.values()),
                converted=source.snapshot.media_type == 'application/vnd.ms-excel')


_REPORT_WIDTHS = (5, 17, 33, 35, 34, 38)
_TONES = {'none': 'B42318', 'problem': 'B42318', 'partial': 'B54708', 'ok': '027A48'}


def write_report(result, destination, *, generated=None):
    """单页审核报告：先结论，再列问题、没能核对的、按提单改了什么，最后是核对一致的（规格 4.4）。"""
    book = Workbook()
    ws = book.active
    ws.title = 'BL审核报告'
    line = Side(style='thin', color='D0D5DD')
    box = Border(left=line, right=line, top=line, bottom=line)
    for index, width in enumerate(_REPORT_WIDTHS, 1):
        ws.column_dimensions[get_column_letter(index)].width = width
    row = 0

    def lines(value, width):
        return sum(max(1, math.ceil(_units(part) / (width - 1.5))) for part in text(value).split('\n'))

    def put(values, *, bold=False, fill=None, color='1F2937', size=10, merge=()):
        nonlocal row
        row += 1
        widths = list(_REPORT_WIDTHS)
        for first, last in merge:
            widths[first - 1] = sum(widths[first - 1:last])
        for index, value in enumerate(values, 1):
            cell = ws.cell(row, index, value)
            if isinstance(value, str):
                cell.data_type = 's'  # 来源文字不能变成公式
            cell.font = Font(name='微软雅黑', size=size, bold=bold, color=color)
            cell.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center' if index == 1 else 'left')
            cell.border = box
            if fill:
                cell.fill = PatternFill('solid', fgColor=fill)
        for first, last in merge:
            ws.merge_cells(start_row=row, start_column=first, end_row=row, end_column=last)
        ws.row_dimensions[row].height = min(400, max(20, 15 * max(
            lines(value, width) for value, width in zip(values, widths)) + 6))

    def wide(value, *, height, bold=False, fill=None, color='1F2937', size=10):
        nonlocal row
        row += 1
        for index in range(1, 7):
            cell = ws.cell(row, index, value if index == 1 else None)
            cell.font = Font(name='微软雅黑', size=size, bold=bold, color=color)
            cell.alignment = Alignment(wrap_text=True, vertical='center')
            if fill:
                cell.fill = PatternFill('solid', fgColor=fill)
        ws.cell(row, 1).data_type = 's'
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
        ws.row_dimensions[row].height = max(height, 15 * lines(value, sum(_REPORT_WIDTHS)) + 6)

    wide('BL审核报告', bold=True, size=16, height=30)
    wide(result['headline'], bold=True, size=14, fill=_TONES[result['level']], color='FFFFFF', height=34)
    wide(result['line'], fill='F3F4F6', height=24)
    wide(f"{result['documents']}\n生成时间 {(generated or datetime.now()).strftime('%Y-%m-%d %H:%M')}", color='475467', height=36)
    numbers = iter('一二三四')

    def section(title, heads, rows, fill, *, merge=()):
        nonlocal row
        if not rows:
            return
        row += 1
        wide(f'{next(numbers)}、{title}（{len(rows)}）', bold=True, size=12, height=26)
        put(['', *heads], bold=True, fill=fill, merge=merge)
        for index, values in enumerate(rows, 1):
            put([index, *values], merge=merge)

    section('需要处理的问题', ['项目', '提单／Invoice 写的', '对照单据写的', '在哪里', '怎么办'],
            [[r['item'], r['left'], r['right'], r['where'], r['action']] for r in result['problems']], 'FDE9E7')
    section('没能核对的项目', ['项目', '提单写的', '为什么没能核对', '缺什么', '怎么办'],
            [[r['item'], r['left'], r['why'], r['missing'], r['action']] for r in result['todo']], 'FFF4D6')
    section('按提单改了最终单据', ['项目', '原来写的', '改成', '哪份单据', '说明'],
            [[r['item'], r['old'], r['new'], r['where'], r['note']] for r in result['changes']], 'E8F0FE')
    section('核对一致', ['项目', '提单写的', 'Invoice／箱单写的', '', '说明'],
            [[r['item'], r['left'], r['right'], '', r['note']] for r in result['same']], 'E7F6EC', merge=((4, 5),))
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = ws.page_margins.top = ws.page_margins.bottom = 0.4
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    book.save(destination)
    book.close()
    load_workbook(destination, read_only=True).close()  # 打不开的报告不能算生成
