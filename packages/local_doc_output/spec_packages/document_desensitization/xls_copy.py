"""Save the edited and reviewed workbook as .xls and prove the file still matches it (human_spec section 4)."""
from __future__ import annotations

import shutil
import struct
import zipfile

import olefile
from lxml import etree as ET
from openpyxl.utils.cell import coordinate_to_tuple

from .ooxml import OOXMLSource, X, tag
from .policy import NeedsReview

FAILED = '存回 .xls 后和复核过的内容不一致：'
RESAVE = '请用 Excel 把原件另存为 .xlsx 后重新放入。'
CHANGED = '存回 .xls 后和检查过的内容不一致。' + RESAVE
IMAGE_PLACE = ('row', 'column', 'end_row', 'end_column')


def _records(stream):
    records, offset = [], 0
    while offset + 4 <= len(stream):
        kind, size = struct.unpack_from('<HH', stream, offset)
        records.append([kind, stream[offset + 4:offset + 4 + size]])
        offset += 4 + size
    return records


def _keep_original_pictures(records):
    """Set "do not compress pictures" ([MS-XLS] CompressPictures); the caller keeps the stream length."""
    setting = [0x89B, struct.pack('<H10xI', 0x89B, 0)]
    for index, (kind, body) in enumerate(records):
        if kind == 0x89B:
            records[index] = setting
            return
        if kind == 0x863:  # WPS writes no picture setting; use the room of the optional BookExt record.
            shift = len(setting[1]) - len(body)
            records[index] = setting
            for record in records:
                if record[0] == 0x85:  # BoundSheet8: absolute position of the sheet
                    record[1] = struct.pack('<I', struct.unpack_from('<I', record[1])[0] + shift) + record[1][4:]
                elif record[0] == 0x20B:  # Index: absolute positions from byte 12 on
                    places = struct.unpack_from(f'<{(len(record[1]) - 12) // 4}I', record[1], 12)
                    record[1] = record[1][:12] + struct.pack(f'<{len(places)}I', *(place and place + shift for place in places))
            return


def prepare_xls(native, original, scratch):
    """Convert to .xlsx without letting Excel shrink or crop the pictures of the original."""
    pictures = b''
    if olefile.isOleFile(str(original)):
        with olefile.OleFileIO(str(original)) as document:
            stream = document.openstream('Workbook').read() if document.exists('Workbook') else b''
        records = _records(stream)
        kinds = [kind for kind, _body in records]
        if 0xEB in kinds:  # MsoDrawingGroup and its Continue records hold the picture bytes.
            first = kinds.index(0xEB)
            pictures = b''.join(body for kind, body in records[first:] if kind in {0xEB, 0x3C})
            _keep_original_pictures(records)
            changed = b''.join(struct.pack('<HH', kind, len(body)) + body for kind, body in records)
            copy = scratch / 'pictures-kept.xls'
            shutil.copyfile(original, copy)
            with olefile.OleFileIO(str(copy), write_mode=True) as document:
                document.write_stream('Workbook', changed.ljust(len(stream), b'\0'))
            original = copy
    prepared = native.prepare(original, scratch)
    if pictures:
        with zipfile.ZipFile(prepared) as package:
            if any(package.read(name) not in pictures for name in package.namelist()
                   if name.startswith('xl/media/') and name.endswith(('.png', '.jpeg', '.jpg'))):
                raise NeedsReview('转换后图片数据与原件不同，Excel 会改动里面的图片', retryable=False,
                                  user='Excel 转换这份 .xls 时会改动里面的图片。' + RESAVE)
    return prepared


def _signature(node):
    """Element content without namespaces or the font charset/family hints Excel rewrites for the same face."""
    if node is None:
        return None
    return (ET.QName(node).localname, tuple(sorted(node.attrib.items())), node.text or '',
            tuple(_signature(child) for child in node if ET.QName(child).localname not in {'charset', 'family', 'scheme'}))


def _cell_styles(source):
    root = source.root('xl/styles.xml')
    fonts, fills, borders = ([_signature(item) for item in root.find(tag(X, name))] for name in ('fonts', 'fills', 'borders'))
    formats = {item.get('numFmtId'): item.get('formatCode') for item in root.findall('.//' + tag(X, 'numFmt'))}
    return [(fonts[int(item.get('fontId', 0))], fills[int(item.get('fillId', 0))], borders[int(item.get('borderId', 0))],
             formats.get(item.get('numFmtId'), item.get('numFmtId')), item.get('quotePrefix'),
             _signature(item.find(tag(X, 'alignment'))), _signature(item.find(tag(X, 'protection'))))
            for item in root.find(tag(X, 'cellXfs'))]


def _runs(source, cell):
    """Text with its in-cell fonts; numbers and formulas are compared by the source-unit check."""
    if cell.get('t') == 's':
        text = source.shared[int(cell.find(tag(X, 'v')).text)]
    else:
        text = cell.find(tag(X, 'is'))
    if text is None:
        return ()
    runs = text.findall(tag(X, 'r'))
    return tuple((_signature(run.find(tag(X, 'rPr'))), run.findtext(tag(X, 't')) or '') for run in runs) or (
        (None, text.findtext(tag(X, 't')) or ''),)


def format_difference(before, after):
    """First visible difference in structure, hidden state or formatting; None when equal."""
    def sheets(source):
        return [(item.get('name'), item.get('state', 'visible')) for item in source.root('xl/workbook.xml').iter(tag(X, 'sheet'))]

    def names(source):
        return sorted((item.get('name'), item.get('localSheetId', ''), item.get('hidden', ''), item.text or '')
                      for item in source.root('xl/workbook.xml').iter(tag(X, 'definedName')))

    if sheets(before) != sheets(after):
        return '工作表名称、顺序或隐藏状态'
    if names(before) != names(after):
        return '打印区、打印标题或其他名称的指向'
    styles = [(source, _cell_styles(source)) for source in (before, after)]
    for name in before.part_ids:
        views = []
        for source, formats in styles:
            root = source.root(source.sheet_parts[name])
            columns = {number: (item.get('width'), item.get('hidden'), formats[int(item.get('style', 0))])
                       for item in root.iter(tag(X, 'col')) for number in range(int(item.get('min')), int(item.get('max')) + 1)}
            row_formats = {int(item.get('r')): formats[int(item.get('s', 0))] for item in root.iter(tag(X, 'row'))
                           if item.get('customFormat') == '1'}
            rows = {item.get('r'): (item.get('ht'), item.get('hidden'), row_formats.get(int(item.get('r'))))
                    for item in root.iter(tag(X, 'row'))
                    if item.get('ht') or item.get('hidden') or item.get('customFormat') == '1'}
            merged = {item.get('ref') for item in root.iter(tag(X, 'mergeCell'))}
            cells = {}
            for cell in root.iter(tag(X, 'c')):
                value = formats[int(cell.get('s', 0))], _runs(source, cell)
                row, column = coordinate_to_tuple(cell.get('r'))
                inherited = row_formats.get(row) or columns.get(column, (None, None, formats[0]))[2]
                # Excel omits a blank cell that only repeats its row / column format.
                if value != (inherited, ()) or cell.find(tag(X, 'v')) is not None:
                    cells[cell.get('r')] = value
            views.append((merged, rows, columns, cells))
        (merged, rows, columns, cells), other = views
        if merged != other[0]:
            return name + ' 的合并区'
        if rows != other[1]:
            return name + ' 的行高或隐藏行'
        if columns != other[2]:
            return name + ' 的列宽、列格式或隐藏列'
        for reference in cells.keys() | other[3].keys():
            if cells.get(reference) != other[3].get(reference):
                return f'{name}:{reference} 的格式'
    return None


def leftover(texts, kept, path):
    """Whether removed text is still in the .xls bytes; text that also legitimately remains is not evidence."""
    data = [path.read_bytes()]
    with olefile.OleFileIO(str(path)) as document:
        data += [document.openstream(name).read() for name in document.listdir()]
    for text in {text.strip() for text in texts}:
        if any(text in item for item in kept):
            continue
        for encoding in ('utf-16-le', 'utf-8', 'gb18030'):
            encoded = text.encode(encoding)
            # Shorter byte runs occur by chance; those cells are covered by the readback.
            if len(encoded) >= 6 and any(encoded in block for block in data):
                return True
    return False


def save_xls(native, edited, source, targets, destination, scratch):
    changed = {target['id'] for target in targets}
    views = []

    class Readback(OOXMLSource):
        """What must survive the format change. Excel drops blank unformatted cells and restamps properties."""

        def __init__(self, *args, **options):
            super().__init__(*args, **options)
            units = {}
            for key, unit in self.original_units.items():
                if unit.get('metadata'):
                    continue
                if unit.get('header_footer'):
                    unit = {**unit, 'text': self.bindings[key][1].text or ''}
                if unit['kind'] == 'image' or unit.get('formula_protected') or unit['text'].strip():
                    units[key] = unit
            self.all_units, self.original_units = self.original_units, units
            views.append(self)

    before = Readback(edited, source.name, source.sha256)
    # Excel writes sheet references in names as invalid when the full path is long
    # (seen at 236 characters), so it saves under a short name first.
    saved = scratch / 'saved.xls'
    # No edits remain: Excel only changes the format, then the service converts the
    # .xls back and compares every value, formula, cached result and picture.
    native.apply(edited, before, [], saved, None, scratch)
    after = views[-1]
    for key, unit in before.original_units.items():
        if [unit.get(name) for name in IMAGE_PLACE] != [after.original_units[key].get(name) for name in IMAGE_PLACE]:
            raise NeedsReview(FAILED + before.location({'id': key}) + ' 的图片或文本框位置', retryable=False, user=CHANGED)
    difference = format_difference(before, after)
    if difference:
        raise NeedsReview(FAILED + difference, retryable=False, user=CHANGED)
    removed = [target['before'] for target in targets if target.get('before')]
    kept = [unit['text'] for unit in before.all_units.values() if unit['kind'] == 'text']
    properties = [unit['text'] for unit in after.all_units.values() if unit.get('metadata')]
    if (leftover(removed, kept, saved)
            or any(text.strip() in item for text in removed for item in properties
                   if not any(text.strip() in other for other in kept))):
        raise NeedsReview('存回 .xls 后，文件里仍能查到已清掉的原内容', retryable=False,
                          user='存回 .xls 后，文件里还查得到已清掉的内容。' + RESAVE)
    shutil.copyfile(saved, destination)
