"""对原工作簿做局部OOXML补写：只改授权单元格，其余ZIP成员原字节复制，并回读证明授权区外无变化。"""
from __future__ import annotations

import copy
import io
import posixpath
import re
from dataclasses import dataclass
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape, quoteattr
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import column_index_from_string, coordinate_from_string, range_boundaries

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
TAG = '{' + NS + '}'
ET.register_namespace('', NS)
_Q = r'(?:[A-Za-z_][\w.-]*:)?'
_CELLS = re.compile(r'<' + _Q + r'c\b[^>]*?(?:/>|>.*?</' + _Q + r'c\s*>)', re.S)
_ROWS = re.compile(r'<' + _Q + r'row\b[^>]*?(?:/>|>.*?</' + _Q + r'row\s*>)', re.S)


@dataclass
class CellWrite:
    sheet: str
    coordinate: str
    text: str | None                # None: keep the cell's content and only apply wrap/height
    style_from: str | None = None   # neighbouring cell whose style a newly created cell copies
    wrap: bool = False              # automatic line wrap, so a longer text is never cut off at an unchanged column width
    row_height: float | None = None  # raise an already stored row height only; never lower it


def _attribute(tag, key):
    match = re.search(r'\s' + re.escape(key) + r'\s*=\s*([\'"])(.*?)\1', tag.split('>')[0], re.S)
    return None if match is None else match.group(2)


def _set_attribute(opening, key, value):
    opening = re.sub(r'\s' + re.escape(key) + r'\s*=\s*([\'"])(.*?)\1', '', opening, flags=re.S)
    position = opening.rfind('/>') if opening.endswith('/>') else opening.rfind('>')
    return opening[:position] + f' {key}={quoteattr(str(value))}' + opening[position:]


def _member_sheets(archive):
    workbook = ET.fromstring(archive.read('xl/workbook.xml'))
    relations = {r.attrib['Id']: r.attrib['Target'] for r in ET.fromstring(archive.read('xl/_rels/workbook.xml.rels'))}
    result = {}
    for sheet in workbook.find(TAG + 'sheets'):
        target = relations[sheet.attrib['{' + REL + '}id']]
        member = posixpath.normpath(target.lstrip('/') if target.startswith('/') else posixpath.join('xl', target))
        if member not in archive.namelist():
            raise ValueError('工作表关系不是原工作簿内的有效文件')
        result[sheet.attrib['name']] = member
    return result


def _column(coordinate):
    return column_index_from_string(coordinate_from_string(coordinate)[0])


def _row(coordinate):
    return coordinate_from_string(coordinate)[1]


def _expanded_dimension(reference, coordinates):
    a, b, x, y = range_boundaries(reference)
    for coordinate in coordinates:
        a, b, x, y = min(a, _column(coordinate)), min(b, _row(coordinate)), max(x, _column(coordinate)), max(y, _row(coordinate))
    return f'{get_column_letter(a)}{b}:{get_column_letter(x)}{y}'


def _cell_xml(prefix, opening, coordinate, content, style):
    if opening is None:
        opening = f'<{prefix}c r="{coordinate}">'
    elif opening.endswith('/>'):
        opening = opening[:-2] + '>'
    opening = _set_attribute(opening, 't', 'inlineStr')
    if style is not None:
        opening = _set_attribute(opening, 's', style)
    literal = escape(content).replace('\r', '&#13;')
    return f'{opening}<{prefix}is><{prefix}t xml:space="preserve">{literal}</{prefix}t></{prefix}is></{prefix}c>'


_FONT_FALLBACK = {TAG + 'rFont', TAG + 'charset', TAG + 'family', TAG + 'scheme'}


def _run_signatures(container):
    """Visible formatting variants among runs; Latin/CJK font fallback alone is not a visible variant."""
    result = set()
    for run in (child for child in container if child.tag == TAG + 'r'):
        properties = run.find(TAG + 'rPr')
        result.add(tuple(sorted((c.tag, tuple(sorted(c.attrib.items()))) for c in (properties if properties is not None else ())
                                if c.tag not in _FONT_FALLBACK)))
    return result


def _inline_rich(cell_xml):
    prefix = re.match(r'<([A-Za-z_][\w.-]*:)?c\b', cell_xml).group(1)
    declaration = f'xmlns="{NS}"' if not prefix else f'xmlns:{prefix[:-1]}="{NS}"'
    inline = ET.fromstring(f'<root {declaration}>{cell_xml}</root>')[0].find(TAG + 'is')
    return inline is not None and len(_run_signatures(inline)) > 1


class _Styles:
    """Append cell formats that equal an existing one plus wrapText; existing formats are never edited."""

    def __init__(self, raw):
        self.raw = raw
        self.root = ET.fromstring(raw)
        self.xfs = self.root.find(TAG + 'cellXfs')
        self.extra, self.cache = [], {}

    def wrap(self, index):
        xf = (list(self.xfs) + self.extra)[index]   # a cell created earlier in this run may already use an appended format
        alignment = xf.find(TAG + 'alignment')
        if alignment is not None and alignment.get('wrapText') in {'1', 'true'}:
            return index
        if index not in self.cache:
            new = copy.deepcopy(xf)
            alignment = new.find(TAG + 'alignment')
            if alignment is None:
                alignment = ET.Element(TAG + 'alignment')
                new.insert(0, alignment)
            alignment.set('wrapText', '1')
            new.set('applyAlignment', '1')
            self.cache[index] = len(self.xfs) + len(self.extra)
            self.extra.append(new)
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
        if re.match(r'<' + _Q + r'cellXfs', match.group(1)).group(0) != '<cellXfs':
            raise ValueError('样式表使用命名空间前缀，不能局部追加换行样式')
        added = re.sub(r'\sxmlns(?::\w+)?="[^"]*"', '', ''.join(ET.tostring(x, encoding='unicode') for x in self.extra))
        opening = _set_attribute(match.group(1), 'count', len(self.xfs) + len(self.extra))
        return (raw[:match.start()] + opening + match.group(2) + added + match.group(3) + raw[match.end():]).encode('utf-8')


def _verify_styles(before, after):
    old, new = ET.fromstring(before), ET.fromstring(after)
    old_xfs, new_xfs = old.find(TAG + 'cellXfs'), new.find(TAG + 'cellXfs')
    if [_value(c) for c in old_xfs] != [_value(c) for c in list(new_xfs)[:len(old_xfs)]]:
        raise ValueError('核对文件时发现原单元格格式发生了变动')
    for root, xfs in ((old, old_xfs), (new, new_xfs)):
        xfs.attrib.pop('count', None)
        for child in list(xfs):
            xfs.remove(child)
    if _value(old) != _value(new):
        raise ValueError('核对文件时发现其他格式发生了变动')


def _apply_cell(xml, write: CellWrite, rich_indexes, styles):
    """Replace or create exactly one cell inside its existing row. Returns new XML."""
    coordinate = write.coordinate
    target_row = _row(coordinate)
    done = []

    def change_row(match):
        original = match.group(0)
        if int(_attribute(original, 'r') or '0') != target_row:
            return original
        opening = original[:original.index('>') + 1]
        prefix = re.match(r'<(' + _Q + r')row\b', opening).group(1)
        if opening.endswith('/>'):
            opening, body = opening[:-2] + '>', f'</{prefix}row>'
        else:
            body = original[len(opening):]
        opening = re.sub(r'\sspans\s*=\s*([\'"])(.*?)\1', '', opening)  # optional hint; cell range may widen
        if write.row_height is not None:
            stored = _attribute(opening, 'ht')
            if stored is not None and float(stored) < write.row_height:
                opening = _set_attribute(_set_attribute(opening, 'ht', format(write.row_height, '.3f')), 'customHeight', '1')
        cells = list(_CELLS.finditer(body))
        existing = next((m for m in cells if _attribute(m.group(0), 'r') == coordinate), None)
        if existing is not None:
            old = existing.group(0)
            style = styles.wrap(int(_attribute(old, 's') or '0')) if write.wrap else None
            if write.text is None:
                head = old if old.endswith('/>') else old[:old.index('>') + 1]
                tail = '' if old.endswith('/>') else old[len(head):]
                body = body[:existing.start()] + (_set_attribute(head, 's', style) if style is not None else head) + tail + body[existing.end():]
            else:
                if re.search(r'<' + _Q + r'r(?:\s|>)', old) and _inline_rich(old):
                    raise ValueError('要补写的单元格已有分段文字格式，已保留原样')
                if _attribute(old, 't') == 's':
                    index = re.search(r'<' + _Q + r'v[^>]*>([0-9]+)</', old)
                    if index is not None and int(index[1]) in rich_indexes:
                        raise ValueError('要补写的单元格与其他位置共用带格式文字，已保留原样')
                replacement = _cell_xml(prefix, old[:old.index('>') + 1], coordinate, write.text, style)
                body = body[:existing.start()] + replacement + body[existing.end():]
        else:
            if write.text is None:
                raise ValueError('要调整的单元格没有内容，无需设置换行')
            style = None
            if write.style_from:
                source = next((m for m in cells if _attribute(m.group(0), 'r') == write.style_from), None)
                style = _attribute(source.group(0), 's') if source is not None else None
            if write.wrap:
                style = styles.wrap(int(style or '0'))
            column = _column(coordinate)
            following = next((m for m in cells if _column(_attribute(m.group(0), 'r')) > column), None)
            position = following.start() if following else body.rfind('</')
            body = body[:position] + _cell_xml(prefix, None, coordinate, write.text, style) + body[position:]
        done.append(True)
        return opening + body

    new = _ROWS.sub(change_row, xml)
    if not done:
        raise ValueError('原表没有对应可编辑行；未新增行')
    return new


def _apply_dimension(xml, coordinates):
    def dimension(match):
        original = match.group(0)
        reference = _attribute(original, 'ref')
        return original if not reference else _set_attribute(original, 'ref', _expanded_dimension(reference, coordinates))
    return re.sub(r'<' + _Q + r'dimension\b[^>]*/>', dimension, xml, count=1)


def _apply_widths(xml, widths):
    """Declare a width only for a new column that has no column definition."""
    added = []
    for letter, width in sorted(widths.items(), key=lambda kv: column_index_from_string(kv[0])):
        number = column_index_from_string(letter)
        covered = False
        for match in re.finditer(r'<' + _Q + r'col\b[^>]*/>', xml):
            low, high = int(_attribute(match.group(0), 'min')), int(_attribute(match.group(0), 'max'))
            if low <= number <= high:
                covered = True
        if covered:
            continue
        entry = f'<col min="{number}" max="{number}" width="{width}" customWidth="1"/>'
        if re.search(r'<' + _Q + r'cols\b', xml):
            xml = re.sub(r'(</' + _Q + r'cols\s*>)', lambda m: entry + m.group(1), xml, count=1)
        else:
            xml = re.sub(r'(<' + _Q + r'sheetData\b)', lambda m: f'<cols>{entry}</cols>' + m.group(1), xml, count=1)
        added.append(number)
    return xml, added


def _value(element):
    return element.tag, tuple(sorted(element.attrib.items())), element.text or '', tuple(_value(c) for c in element)


def _verify(before, after, written, added_columns, style_only=frozenset(), touched_rows=frozenset()):
    roots = [ET.fromstring(before), ET.fromstring(after)]
    for root in roots:
        dimension = root.find(TAG + 'dimension')
        if dimension is not None:
            root.remove(dimension)
        for row in root.findall(TAG + 'sheetData/' + TAG + 'row'):
            for cell in list(row):
                if cell.tag == TAG + 'c' and cell.get('r') in written:
                    row.remove(cell)
                elif cell.tag == TAG + 'c' and cell.get('r') in style_only:
                    cell.attrib.pop('s', None)
            row.attrib.pop('spans', None)
            if int(row.get('r', '0')) in touched_rows:
                row.attrib.pop('ht', None)
                row.attrib.pop('customHeight', None)
    cols = roots[1].find(TAG + 'cols')
    if cols is not None:
        for col in list(cols):
            if int(col.get('min')) == int(col.get('max')) and int(col.get('min')) in added_columns:
                cols.remove(col)
        if len(cols) == 0 and roots[0].find(TAG + 'cols') is None:
            roots[1].remove(cols)
    if _value(roots[0]) != _value(roots[1]):
        raise ValueError('核对文件时发现补写范围以外的表格结构、内容或公式发生了变动')


def patch_workbook(original: bytes, writes: list, widths: dict | None = None):
    """Return (new_bytes, {(sheet, coordinate): None | error text}). A failed cell never aborts the rest."""
    outcome = {(w.sheet, w.coordinate): None for w in writes}
    widths = widths or {}
    with ZipFile(io.BytesIO(original)) as archive:
        names = archive.namelist()
        if len(names) != len(set(names)):
            raise ValueError('原工作簿含重复ZIP成员，无法保真改写')
        if any(n.startswith('_xmlsignatures/') for n in names) and writes:
            raise ValueError('原工作簿含数字签名，不能在改动后声称保留其有效性')
        members = _member_sheets(archive)
        rich = set()
        if 'xl/sharedStrings.xml' in names:
            for index, item in enumerate(ET.fromstring(archive.read('xl/sharedStrings.xml'))):
                # 字体回退（如拉丁/中文使用不同字体）不是用户可见的格式差异；粗体、颜色、字号等不同才视为富文本。
                if len(_run_signatures(item)) > 1:
                    rich.add(index)
        replaced = {}
        styles = _Styles(archive.read('xl/styles.xml'))
        for sheet in {w.sheet for w in writes}:
            before = archive.read(members[sheet]).decode('utf-8')
            xml, applied = before, []
            for write in [w for w in writes if w.sheet == sheet]:
                try:
                    xml = _apply_cell(xml, write, rich, styles)
                    applied.append(write)
                except ValueError as error:
                    outcome[(sheet, write.coordinate)] = str(error)
            if not applied:
                continue
            coordinates = [w.coordinate for w in applied]
            xml = _apply_dimension(xml, [w.coordinate for w in applied if w.text is not None])
            xml, added = _apply_widths(xml, {c: w for c, w in widths.get(sheet, {}).items()
                                             if any(_column(a) == column_index_from_string(c) for a in coordinates)})
            _verify(before.encode('utf-8'), xml.encode('utf-8'), {w.coordinate for w in applied if w.text is not None},
                    set(added), style_only={w.coordinate for w in applied if w.text is None},
                    touched_rows={_row(w.coordinate) for w in applied})
            replaced[members[sheet]] = xml.encode('utf-8')
        if styles.extra:
            replaced['xl/styles.xml'] = styles.bytes()
            _verify_styles(styles.raw, replaced['xl/styles.xml'])
        output = io.BytesIO()
        with ZipFile(output, 'w', ZIP_DEFLATED) as target:
            for info in archive.infolist():
                data = replaced.get(info.filename, archive.read(info.filename))
                clone = ZipInfo(info.filename, info.date_time)
                clone.compress_type, clone.external_attr, clone.create_system = info.compress_type, info.external_attr, info.create_system
                target.writestr(clone, data)
    return output.getvalue(), outcome
