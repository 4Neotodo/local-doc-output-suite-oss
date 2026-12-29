"""Edit identified OOXML objects without rebuilding sheets or document layout."""
from __future__ import annotations

import copy
import hashlib
import io
import json
import math
import posixpath
import re
import unicodedata
from pathlib import Path
from lxml import etree as ET
from zipfile import ZipFile

from openpyxl.utils.cell import range_boundaries, coordinate_to_tuple, get_column_letter
from PIL import Image, ImageDraw, ImageFont, ImageChops
from local_doc_output.source_materials import AIImageMaterial
from .policy import NeedsReview, blank, PRICE_FIELDS, rectangle, overlaps
from .wording import RETRY, places

X = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
P = 'http://schemas.openxmlformats.org/package/2006/relationships'
D = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture'
PICTURE = '文件里有图片读不出来，或图片格式不支持。请手工处理。'
WORD_AREAS = {'header': '页眉', 'footer': '页脚', 'footnotes': '脚注', 'endnotes': '尾注', 'comments': '批注'}
XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'
# The neutral Word service generates this one fixed 1x1 RGBA(0,0,0,0) PNG.
# Its exact bytes, including all ancillary data, carry no source pixels or text.
WORD_OCCUPANCY_PNG_SHA256 = '43739c566e26fd7cb88f69d3864ea34740372f5ee99acac169e090beffbce5c6'


# SpreadsheetML header/footer syntax (ISO 29500 18.3.1.39 / MS-OI29500).
# Preserve tokens verbatim: openpyxl only partially supports reading this language.
HEADER_CONTROL = re.compile(
    r'&(?:"[^"\r\n]*"|K(?:[0-9A-Fa-f]{6}|[0-9]{2}[+-][0-9]{3})'
    r'|[0-9]{1,3}|[PN](?:[+-][0-9]+)?|[+-][0-9]*|[LCRABDEFGHIOSTUXYZ])')
HEADER_ESCAPE = re.compile(r'_x[0-9A-Fa-f]{4}_')


def header_footer_parts(raw):
    """Lossless controls and decoded literal runs; unknown syntax stays read-only."""
    parts, literal = [], []
    offset = 0
    while offset < len(raw):
        if raw.startswith('&&', offset):
            literal.append('&')
            offset += 2
            continue
        escape = HEADER_ESCAPE.match(raw, offset)
        if escape and escape[0].lower() not in {'_x000a_', '_x000d_', '_x0009_'}:
            return None  # Do not guess the display/escaping of other ST_Xstring codes.
        if raw[offset] == '&':
            token = HEADER_CONTROL.match(raw, offset)
            if token is None:
                return None
            control = token[0]
        elif escape:
            control = escape[0]
        elif raw[offset] in '\r\n\t':
            control = raw[offset]
        else:
            literal.append(raw[offset])
            offset += 1
            continue
        if literal:
            parts.append((False, ''.join(literal)))
            literal.clear()
        parts.append((True, control))
        offset += len(control)
    if literal:
        parts.append((False, ''.join(literal)))
    return tuple(parts)


def header_footer_structure(parts):
    if parts is None:
        return None
    offset, controls = 0, []
    for control, value in parts:
        if control:
            controls.append((offset, value))
        else:
            offset += len(value)
    return tuple(controls)


def tag(namespace, local):
    return '{' + namespace + '}' + local


def text_nodes(node):
    result = []
    def visit(item):
        if item is not node and item.tag == tag(W, 'p'):
            return
        if item.tag in {tag(X, 't'), tag(X, 'v'), tag(W, 't'), tag(W, 'delText'), tag(A, 't')}:
            result.append(item)
        for child in item:
            visit(child)
    visit(node)
    return result


def text_of(nodes):
    return ''.join(item.text or '' for item in nodes)


def replace_span(nodes, start, end, replacement):
    if len(replacement) != end - start:
        raise NeedsReview('替换长度无法保持原文档结构，待检查')
    offset = 0
    for node in nodes:
        old = node.text or ''
        left, right = max(start - offset, 0), min(end - offset, len(old))
        if left < right:
            node.text = old[:left] + replacement[offset + left - start:offset + right - start] + old[right:]
            node.set(XML_SPACE, 'preserve')
        offset += len(old)


def word_slot_text(original, replacement):
    """Represent generated Word text without retaining sensitive source text.

    Preserve character slots and the existing run formatting. U+3000 is the
    ideographic space; fullwidth ASCII compatibility forms retain the same
    generated identity. This is local replacement, without native calibration.
    """
    if len(original) != len(replacement):
        raise NeedsReview('替换长度无法保持原文档结构，待检查')
    clearing = not replacement.strip()
    result = []
    for before, after in zip(original, replacement, strict=True):
        # Combining marks, format controls and whitespace are not independent
        # wide glyph slots. Never normalize the source used for exact binding.
        wide = (unicodedata.east_asian_width(before) in {'W', 'F'}
                and unicodedata.category(before)[0] in {'L', 'N', 'P', 'S'})
        if wide and after == ' ':
            after = '\uff0a' if clearing else '\u3000'
        elif wide and '!' <= after <= '~':
            after = chr(ord(after) + 0xFEE0)
        result.append(after)
    rendered = ''.join(result)
    if not clearing and unicodedata.normalize('NFKC', rendered) != unicodedata.normalize('NFKC', replacement):
        raise NeedsReview('Word目标占位无法保持本批模拟身份，待检查', retryable=False)
    return rendered


def word_field_nodes(root):
    """Read actual Word field boundaries, with an independent stack per story."""
    protected, uncertain = set(), set()
    stories = {tag(W, name) for name in ('txbxContent', 'footnote', 'endnote', 'comment')}

    def story(start):
        stack = []

        def visit(node, paragraph=None, simple=False):
            if node is not start and node.tag in stories:
                story(node)
                return
            if node.tag == tag(W, 'p'):
                paragraph = node
            for frame in stack:
                if paragraph is not None:
                    frame.add(paragraph)
            if node.tag == tag(W, 'fldSimple'):
                simple = True
            if node.tag == tag(W, 'fldChar'):
                kind = node.get(tag(W, 'fldCharType'))
                if kind == 'begin':
                    stack.append({paragraph} if paragraph is not None else set())
                elif kind == 'end' and stack:
                    stack.pop()
                elif kind != 'separate' or not stack:
                    if paragraph is not None:
                        uncertain.add(paragraph)
            if node.tag in {tag(W, 't'), tag(A, 'blip')} and (simple or stack):
                protected.add(node)
            for child in node:
                visit(child, paragraph, simple)

        visit(start)
        for frame in stack:
            uncertain.update(frame)

    story(root)
    return protected, uncertain


def cleared_image(original, rectangles):
    """Remove pixels, then prove every pixel outside the source-bound boxes stayed."""
    with Image.open(io.BytesIO(original)) as old:
        old.load()
        image_format = old.format
        before = old.convert('RGBA')
        image = old.copy()
        if image.mode not in {'RGB', 'RGBA', 'L'}:
            image = image.convert('RGB')
        draw = ImageDraw.Draw(image)
        mask = Image.new('L', image.size, 255)
        mask_draw = ImageDraw.Draw(mask)
        for x0, y0, x1, y1 in rectangles:
            box = (math.floor(x0 * image.width), math.floor(y0 * image.height),
                   math.ceil(x1 * image.width) - 1, math.ceil(y1 * image.height) - 1)
            draw.rectangle(box, fill='white')
            mask_draw.rectangle(box, fill=0)
        buffer = io.BytesIO()
        image.save(buffer, image_format, **({'quality': 100, 'subsampling': 0} if image_format == 'JPEG' else {}))
    with Image.open(io.BytesIO(buffer.getvalue())) as checked:
        after = checked.convert('RGBA')
        if after.size != before.size:
            raise NeedsReview('局部图像保存后尺寸改变，待检查', retryable=False)
        difference = ImageChops.difference(before, after)
        if any(ImageChops.multiply(channel, mask).getbbox() for channel in difference.split()):
            raise NeedsReview('图像编码不能保持价格区域外像素，待检查', retryable=False)
    return buffer.getvalue()


class OOXMLSource:
    def __init__(self, path, name=None, source_sha=None, *, word_occupancy=None):
        self.path, self.name = Path(path), name or Path(path).name
        self.sha256 = source_sha or hashlib.sha256(self.path.read_bytes()).hexdigest()
        with ZipFile(path) as archive:
            self.infos = archive.infolist()
            self.members = {info.filename: archive.read(info) for info in self.infos}
        self.roots, self.bindings, self.units, self.images, self.part_ids = {}, {}, [], [], []
        self.media_uses = {}
        self.formula_xml = {}
        self.word_fields = {}
        self.header_footer_parts = {}
        self.header_footer_format = {}
        if word_occupancy is not None and not isinstance(word_occupancy, dict):
            raise NeedsReview('Word目标占位来源凭据无效，待检查', retryable=False)
        self.word_occupancy = copy.deepcopy(word_occupancy)
        self._word_occupancy_blips = set()
        self.format = 'xlsx' if 'xl/workbook.xml' in self.members else 'docx'
        if any('vbaProject' in name or '/embeddings/' in name or name.endswith('.vml')
               or name.startswith(('_xmlsignatures/', 'xl/comments', 'xl/threadedComments', 'xl/charts/'))
               for name in self.members):
            raise NeedsReview('含宏、旧式图形、嵌入对象、批注、图表或自定义数据，无法完整核验，待检查', user='文件里有宏、批注、图表、嵌入对象或旧式图形，程序处理不了。请去掉这些内容后重新放入，或手工处理。')
        for name, data in self.members.items():
            if name.startswith('customXml/') and name.endswith('.xml'):
                root = ET.fromstring(data, ET.XMLParser(resolve_entities=False, no_network=True))
                if any(node.text and node.text.strip() for node in root.iter()):
                    raise NeedsReview('含有内容的自定义XML，无法完整核验，待检查', user='文件里带有自定义附加数据，程序处理不了。请手工处理。')
            if name.endswith('.rels'):
                root = ET.fromstring(data, ET.XMLParser(resolve_entities=False, no_network=True))
                if any(item.attrib.get('TargetMode') == 'External' for item in root):
                    raise NeedsReview('含外部链接或关联对象，需检查关联地址后处理', user='文件里有指向网址或其他文件的链接，程序处理不了。请去掉链接后重新放入，或手工处理。')
        if self.format == 'xlsx':
            if word_occupancy and word_occupancy.get('objects'):
                raise NeedsReview('Word占位凭据不能用于其他格式，待检查', retryable=False)
            self._workbook()
        else:
            self._validate_word_occupancy()
            self._word()
        self._properties()
        self.original_units = {unit['id']: copy.deepcopy(unit) for unit in self.units}

    def root(self, path):
        if path not in self.roots:
            self.roots[path] = ET.fromstring(self.members[path], ET.XMLParser(resolve_entities=False, no_network=True))
        return self.roots[path]

    def relationships(self, path):
        rel = posixpath.join(posixpath.dirname(path), '_rels', posixpath.basename(path) + '.rels')
        if rel not in self.members:
            return {}
        return {item.attrib['Id']: posixpath.normpath(posixpath.join(posixpath.dirname(path), item.attrib['Target'].lstrip('/')))
                if not item.attrib['Target'].startswith('/') else item.attrib['Target'].lstrip('/')
                for item in self.root(rel) if item.attrib.get('TargetMode') != 'External'}

    def add_text(self, identifier, part, node, metadata, *, editable=True):
        nodes = text_nodes(node)
        if not nodes and node.text:
            nodes = [node]
        value = text_of(nodes)
        unit = {'id': identifier, 'kind': 'text', 'text': value, 'editable': editable, **metadata}
        self.units.append(unit)
        self.bindings[identifier] = (part, node, nodes)

    def _workbook(self):
        self.shared = self.root('xl/sharedStrings.xml') if 'xl/sharedStrings.xml' in self.members else None
        rels = self.relationships('xl/workbook.xml')
        self.sheet_parts = {}
        for index, sheet in enumerate(self.root('xl/workbook.xml').findall('.//' + tag(X, 'sheet'))):
            name = sheet.attrib['name']
            part = rels[sheet.attrib[tag(R, 'id')]]
            self.sheet_parts[name] = part
            self.part_ids.append(name)
            root = self.root(part)
            formula_ranges = []
            for formula in root.findall('.//' + tag(X, 'f')):
                if formula.get('ref'):
                    try:
                        formula_ranges.append(range_boundaries(formula.get('ref')))
                    except ValueError as error:
                        raise NeedsReview('公式范围无法回读，待检查', retryable=False) from error
            for cell in root.findall('.//' + tag(X, 'c')):
                ref = cell.attrib['r']
                row, column = coordinate_to_tuple(ref)
                metadata = {'part': name, 'cell': ref, 'row': row, 'column': column}
                formula = cell.find(tag(X, 'f'))
                formula_protected = formula is not None or any(
                    (left is None or left <= column) and (right is None or column <= right)
                    and (top is None or top <= row) and (bottom is None or row <= bottom)
                    for left, top, right, bottom in formula_ranges)
                if formula_protected:
                    metadata['formula_protected'] = True
                    metadata['formula'] = formula.text or '' if formula is not None else ''
                    self.formula_xml[(name, ref)] = ET.tostring(cell)
                    self.add_text(f'c{index}:{ref}', part, cell, metadata, editable=False)
                elif cell.attrib.get('t') == 's':
                    if self.shared is None:
                        raise NeedsReview('共享文本缺失，待检查')
                    number = int(cell.find(tag(X, 'v')).text)
                    self.add_text(f'c{index}:{ref}', part, self.shared[number], {**metadata, 'shared_index': number})
                    self.bindings[f'c{index}:{ref}'] = (part, cell, text_nodes(self.shared[number]))
                else:
                    metadata['numeric_cell'] = cell.attrib.get('t', 'n') == 'n'
                    self.add_text(f'c{index}:{ref}', part, cell, metadata,
                                   editable=cell.attrib.get('t', 'n') in {'n', 'inlineStr', 'str'})
            for element in root.findall('.//' + tag(X, 'headerFooter') + '/*'):
                self._header_footer(f'h{index}:{element.tag.rsplit("}", 1)[-1]}', part, element, name)
            for number, drawing in enumerate(root.findall('.//' + tag(X, 'drawing'))):
                drawing_part = self.relationships(part).get(drawing.attrib[tag(R, 'id')])
                if drawing_part:
                    self._drawing(drawing_part, name, f's{index}d{number}')

    def _header_footer(self, identifier, part, element, sheet):
        raw = element.text or ''
        parts = header_footer_parts(raw) if len(element) == 0 else None
        self.header_footer_parts[identifier] = parts
        self.header_footer_format[identifier] = (
            tuple(sorted(element.getparent().attrib.items())), tuple(sorted(element.attrib.items())),
            header_footer_structure(parts) if parts is not None else ('unparsed', raw))
        self.add_text(identifier, part, element,
                      {'part': sheet, 'header_footer': element.tag.rsplit('}', 1)[-1]},
                      editable=parts is not None)
        unit = self.units[-1]
        unit['header_footer_text_spans'] = []
        if parts is not None:
            unit['text'] = ''
            for control, value in parts:
                if not control:
                    start = len(unit['text'])
                    unit['text'] += value
                    unit['header_footer_text_spans'].append([start, len(unit['text'])])

    def _drawing(self, part, sheet, prefix):
        rels = self.relationships(part)
        for number, anchor in enumerate(self.root(part)):
            start = anchor.find(tag(D, 'from'))
            end = anchor.find(tag(D, 'to'))
            metadata = {'part': sheet, 'drawing': part}
            if start is not None:
                metadata['row'] = int(start.find(tag(D, 'row')).text) + 1
                metadata['column'] = int(start.find(tag(D, 'col')).text) + 1
                metadata['end_row'] = int(end.find(tag(D, 'row')).text) + 1 if end is not None else metadata['row']
                metadata['end_column'] = int(end.find(tag(D, 'col')).text) + 1 if end is not None else metadata['column']
            properties = anchor.find('.//' + tag(D, 'cNvPr'))
            if properties is not None:
                metadata['shape_name'] = properties.attrib.get('name', '')
            if text_nodes(anchor):
                self.add_text(f'{prefix}t{number}', part, anchor, metadata)
            for image_index, image in enumerate(anchor.findall('.//' + tag(A, 'blip'))):
                media = rels.get(image.attrib.get(tag(R, 'embed')))
                if media:
                    self.add_image(f'{prefix}i{number}.{image_index}', part, media, metadata)

    def _word(self):
        parts = ['word/document.xml'] + sorted(name for name in self.members
                  if name.startswith(('word/header', 'word/footer', 'word/footnotes', 'word/endnotes', 'word/comments')) and name.endswith('.xml'))
        for part_index, part in enumerate(parts):
            self.part_ids.append(part)
            root = self.root(part)
            if root.findall('.//' + tag(W, 'altChunk')):
                raise NeedsReview('含外部嵌入正文，无法完整识别，待检查', user='文件里嵌入了别的文档，程序处理不了。请手工处理。')
            if root.findall('.//' + tag(W, 'pict')):
                raise NeedsReview('含旧式Word图形，无法完整核验，待检查', user='文件里有旧式 Word 图形，程序处理不了。请手工处理。')
            rels = self.relationships(part)
            field_nodes, uncertain = word_field_nodes(root)
            self.word_fields[part] = [ET.tostring(node) for node in root.iter()
                                     if node.tag in {tag(W, 'fldSimple'), tag(W, 'fldChar'), tag(W, 'instrText')}]
            table_rows = {}
            for table_index, table in enumerate(root.findall('.//' + tag(W, 'tbl'))):
                for row_index, row in enumerate(table.findall(tag(W, 'tr'))):
                    for paragraph in row.findall('.//' + tag(W, 'p')):
                        table_rows[paragraph] = {'table': table_index, 'table_row': row_index}
            for index, paragraph in enumerate(root.findall('.//' + tag(W, 'p'))):
                metadata = {'part': part, 'paragraph': index, **table_rows.get(paragraph, {})}
                spans, offset = [], 0
                for node in text_nodes(paragraph):
                    length = len(node.text or '')
                    if node in field_nodes or node.tag == tag(W, 'delText'):
                        spans.append([offset, offset + length])
                    offset += length
                metadata['field_spans'] = spans
                metadata['field_boundary_unknown'] = paragraph in uncertain
                editable = not metadata['field_boundary_unknown']
                self.add_text(f'p{part_index}:{index}', part, paragraph, metadata, editable=editable)
                image_index = 0
                for image in paragraph.findall('.//' + tag(A, 'blip')):
                    if image in self._word_occupancy_blips:
                        continue
                    media = rels.get(image.attrib.get(tag(R, 'embed')))
                    if media:
                        image_metadata = {key: value for key, value in metadata.items() if key != 'field_spans'}
                        if image in field_nodes:
                            image_metadata['formula_protected'] = True
                        self.add_image(f'p{part_index}:{index}:i{image_index}', part, media, image_metadata)
                    image_index += 1

    def _validate_word_occupancy(self):
        """Exclude only source-bound, exactly generated target carriers from AI inputs.

        This is an in-memory service receipt, never inferred from transparent
        pixels, a file name or an object's description in an input document.
        The service separately proves the original ZIP, relationships and
        drawings are unchanged except for these declared additions.
        """
        manifest = self.word_occupancy
        if manifest is None or manifest == {}:
            return
        failure = 'Word目标占位对象与来源凭据不一致，待检查'
        if (not isinstance(manifest, dict) or manifest.get('source_sha256') != self.sha256
                or not isinstance(manifest.get('objects'), list)):
            raise NeedsReview(failure, retryable=False)
        objects = manifest['objects']
        if not objects:
            return
        keys, docpr_ids, declared, declared_rels, media_names = set(), set(), set(), {}, set()
        for item in objects:
            if not isinstance(item, dict):
                raise NeedsReview(failure, retryable=False)
            part, index, offset = item.get('part'), item.get('paragraph'), item.get('offset')
            key, identity = item.get('key'), item.get('docpr_id')
            media, relationship_id = item.get('media'), item.get('relationship_id')
            width, height = item.get('width_emu'), item.get('height_emu')
            if (not isinstance(key, str) or not key or key in keys
                    or type(identity) is not int or identity < 1 or identity in docpr_ids
                    or not isinstance(part, str) or part not in self.members
                    or not part.startswith('word/') or not part.endswith('.xml')
                    or type(index) is not int or index < 0 or type(offset) is not int or offset < 0
                    or not isinstance(item.get('reference_key'), str) or not item['reference_key']
                    or type(width) is not int or width < 0 or type(height) is not int or height <= 0
                    or not isinstance(media, str) or not media.startswith('word/media/')
                    or posixpath.normpath(media) != media or '\\' in media or ':' in media
                    or not isinstance(relationship_id, str) or not relationship_id):
                raise NeedsReview(failure, retryable=False)
            keys.add(key)
            docpr_ids.add(identity)
            paragraphs = self.root(part).findall('.//' + tag(W, 'p'))
            if index >= len(paragraphs):
                raise NeedsReview(failure, retryable=False)
            paragraph = paragraphs[index]
            matches = [node for node in paragraph.findall('.//' + tag(W, 'drawing'))
                       if next((parent for parent in node.iterancestors() if parent.tag == tag(W, 'p')), None) is paragraph
                       and node.find(tag(WP, 'inline') + '/' + tag(WP, 'docPr')) is not None
                       and node.find(tag(WP, 'inline') + '/' + tag(WP, 'docPr')).get('id') == str(identity)]
            if len(matches) != 1:
                raise NeedsReview(failure, retryable=False)
            drawing = matches[0]
            if hashlib.sha256(ET.tostring(drawing, method='c14n', exclusive=True)).hexdigest() != item.get('drawing_sha256'):
                raise NeedsReview(failure, retryable=False)
            # The carrier belongs at this exact logical text insertion point;
            # Word's new object character is not a new source-text character.
            position, found = 0, False
            def locate(node):
                nonlocal position, found
                if found or (node is not paragraph and node.tag == tag(W, 'p')):
                    return
                if node is drawing:
                    found = True
                    return
                if node.tag in {tag(W, 't'), tag(W, 'delText'), tag(A, 't')}:
                    position += len(node.text or '')
                for child in node:
                    locate(child)
            locate(paragraph)
            blips = drawing.findall('.//' + tag(A, 'blip'))
            inline = drawing.find(tag(WP, 'inline'))
            extents = drawing.findall('.//' + tag(WP, 'extent')) + drawing.findall('.//' + tag(A, 'xfrm') + '/' + tag(A, 'ext'))
            if (not found or position != offset or inline is None or len(drawing) != 1
                    or len(blips) != 1 or blips[0].get(tag(R, 'embed')) != relationship_id
                    or set(blips[0].attrib) != {tag(R, 'embed')} or len(blips[0])
                    or len(drawing.findall('.//' + tag(PIC, 'pic'))) != 1
                    or text_nodes(drawing) or len(extents) != 2
                    or any(node.get('cx') != str(width) or node.get('cy') != str(height) for node in extents)):
                raise NeedsReview(failure, retryable=False)
            relpart = posixpath.join(posixpath.dirname(part), '_rels', posixpath.basename(part) + '.rels')
            if item.get('relationships_part') != relpart or relpart not in self.members:
                raise NeedsReview(failure, retryable=False)
            relationships = self.root(relpart)
            ids = [node.get('Id') for node in relationships]
            matches = [node for node in relationships if node.get('Id') == relationship_id]
            if len(ids) != len(set(ids)) or len(matches) != 1:
                raise NeedsReview(failure, retryable=False)
            relation = matches[0]
            if (relation.tag != tag(P, 'Relationship') or relation.get('Type') != R + '/image'
                    or relation.get('TargetMode') not in {None, 'Internal'}
                    or self.relationships(part).get(relationship_id) != media
                    or hashlib.sha256(ET.tostring(relation, method='c14n', exclusive=True)).hexdigest()
                    != item.get('relationship_sha256') or media not in self.members
                    or item.get('media_sha256') != WORD_OCCUPANCY_PNG_SHA256
                    or hashlib.sha256(self.members[media]).hexdigest() != WORD_OCCUPANCY_PNG_SHA256):
                raise NeedsReview(failure, retryable=False)
            media_names.add(media)
            declared.add(blips[0])
            declared_rels.setdefault((part, relationship_id), set()).add(blips[0])
        if len(media_names) != 1:
            raise NeedsReview(failure, retryable=False)
        # A declared image relationship cannot also be used by an undeclared
        # object, and a new ID cannot impersonate a retained drawing elsewhere.
        counts = {identity: 0 for identity in docpr_ids}
        for name in self.members:
            if not name.startswith('word/') or not name.endswith('.xml'):
                continue
            root = self.root(name)
            for prop in root.findall('.//' + tag(WP, 'docPr')):
                if prop.get('id', '').isdigit() and int(prop.get('id')) in counts:
                    counts[int(prop.get('id'))] += 1
            for (part, relationship_id), expected in declared_rels.items():
                if part == name:
                    actual = {node for node in root.findall('.//' + tag(A, 'blip'))
                              if node.get(tag(R, 'embed')) == relationship_id}
                    if actual != expected:
                        raise NeedsReview(failure, retryable=False)
        if any(count != 1 for count in counts.values()):
            raise NeedsReview(failure, retryable=False)
        self._word_occupancy_blips = declared

    def _properties(self):
        for part in sorted(name for name in self.members if name.startswith('docProps/') and name.endswith('.xml')):
            for index, node in enumerate(self.root(part).iter()):
                if node.text is not None and not list(node):
                    self.add_text(f'm:{part}:{index}', part, node, {'part': part, 'metadata': True})

    def add_image(self, identifier, part, media, metadata):
        if media not in self.members:
            raise NeedsReview('内嵌图像关系不完整，待检查', user=PICTURE)
        try:
            with Image.open(io.BytesIO(self.members[media])) as image:
                image.load()
                if image.format not in {'PNG', 'JPEG', 'BMP', 'GIF', 'TIFF'} or getattr(image, 'n_frames', 1) != 1:
                    raise NeedsReview('内嵌图像类型不能可靠局部修改，待检查', user=PICTURE)
                preview = image.convert('RGB')
                preview.thumbnail((1600, 1600))
                buffer = io.BytesIO()
                preview.save(buffer, 'PNG')
                size = image.size
        except NeedsReview:
            raise
        except Exception as error:
            raise NeedsReview('内嵌标识无法可靠读取，待检查', user=PICTURE) from error
        image_number = len(self.images) + 1
        self.images.append(AIImageMaterial(self.name, self.sha256, 'image/png', buffer.getvalue(), page_number=image_number))
        self.units.append({'id': identifier, 'kind': 'image', 'image_number': image_number,
                           'width': size[0], 'height': size[1], 'media': media, **metadata})
        self.bindings[identifier] = (part, media, None)
        self.media_uses.setdefault(media, []).append(identifier)

    def inventory(self, *, include_ids=()):
        """Model material only; result review keeps emptied original content explicit."""
        include_ids = set(include_ids)
        units = [unit for unit in self.units
                 if not (unit['kind'] == 'text' and 'cell' in unit and unit['text'] == ''
                         and not unit.get('formula_protected')) or unit['id'] in include_ids]
        return {'format': self.format, 'parts': self.part_ids, 'units': units}

    def model_scopes(self):
        """Material views only; editing and conservation always use this full source."""
        if self.format != 'xlsx' or len(self.part_ids) < 2:
            return (self,)
        material = self.inventory()
        scopes = [OOXMLScope(self, 'sheet', [part], material) for part in self.part_ids]
        metadata_parts = list(dict.fromkeys(unit['part'] for unit in self.units if unit.get('metadata')))
        if metadata_parts:
            scopes.append(OOXMLScope(self, 'metadata', metadata_parts, material))
        return tuple(scopes)

    def edit_copy(self):
        """Reuse original bytes/materials and copy XML with its binding aliases intact."""
        result = copy.copy(self)
        result.members = dict(self.members)
        result.roots = {part: copy.deepcopy(root) for part, root in self.roots.items()}
        nodes = {old: new for part, root in self.roots.items()
                 for old, new in zip(root.iter(), result.roots[part].iter())}
        result.bindings = {key: (part, nodes.get(node, node),
                                None if texts is None else [nodes[text] for text in texts])
                           for key, (part, node, texts) in self.bindings.items()}
        if self.format == 'xlsx':
            result.shared = result.roots.get('xl/sharedStrings.xml')
        return result

    def render_replacement(self, target, value):
        unit = self.original_units[target['id']]
        if self.format == 'docx' and unit['kind'] == 'text' and not unit.get('metadata'):
            return word_slot_text(target['before'], value)
        return value

    def protection(self, declarations):
        protected = set()
        for region in declarations:
            if type(region) is not dict:
                raise NeedsReview('明细保护声明无效，待检查')
            if 'ids' in region:
                if type(region['ids']) is not list or any(item not in self.bindings for item in region['ids']):
                    raise NeedsReview('明细保护位置无法回查，待检查')
                protected.update(region['ids'])
            elif self.format == 'xlsx' and region.get('part') in self.sheet_parts and 'range' in region:
                try:
                    left, top, right, bottom = range_boundaries(region['range'])
                    if not all(type(item) is int and item > 0 for item in (left, top, right, bottom)):
                        raise ValueError('unbounded')
                except Exception as error:
                    raise NeedsReview('产品明细单元格范围无效，待检查') from error
                for unit in self.units:
                    if (unit.get('part') == region['part'] and 'row' in unit
                            and unit['row'] <= bottom and unit.get('end_row', unit['row']) >= top
                            and unit['column'] <= right and unit.get('end_column', unit['column']) >= left):
                        protected.add(unit['id'])
            else:
                raise NeedsReview('产品明细保护区域类型无效，待检查')
        return protected

    def location(self, target):
        unit = self.original_units.get(target.get('id'), {})
        return str(unit.get('part', '')) + ':' + str(unit.get('cell', target.get('id', '未定位')))

    def assign_repeated_quotes(self, targets):
        """One target per occurrence of the same quote (Tel and Fax sharing a number) leaves nothing to guess."""
        groups = {}
        for target in targets:
            unit = self.original_units.get(target.get('id'))
            before = target.get('before')
            if unit and unit['kind'] == 'text' and isinstance(before, str) and before.strip():
                groups.setdefault((target['id'], before), []).append(target)
        for (identifier, before), items in groups.items():
            text = self.original_units[identifier]['text']
            if len(items) > 1 and len(items) == text.count(before):
                position = 0
                for target in items:
                    start = text.index(before, position)
                    position = start + len(before)
                    target.update(start=start, end=position)

    def _bind_span(self, target, unit):
        start, end, before = target.get('start'), target.get('end'), target.get('before')
        if (type(before) is str and before.strip() and unit['text'].count(before) == 1
                and (type(start) is not int or type(end) is not int
                     or not 0 <= start < end <= len(unit['text']) or unit['text'][start:end] != before)):
            start = unit['text'].index(before)
            end = start + len(before)
            target.update(start=start, end=end)
        if (type(start) is not int or type(end) is not int or not 0 <= start < end <= len(unit['text'])
                or type(before) is not str or not before.strip() or unit['text'][start:end] != before):
            raise NeedsReview('目标原文无法精确回读：' + self.location(target))
        return start, end

    def formula_target(self, target):
        unit = self.original_units.get(target.get('id'))
        if unit is None:
            raise NeedsReview('目标位置无法回读')
        if unit.get('formula_protected'):
            return True
        if unit.get('field_boundary_unknown'):
            raise NeedsReview('Word计算域边界无法确认：' + self.location(target), retryable=False,
                              user=places(self, [target]) + '有自动计算的内容，分不清哪些是手填的。请手工处理。')
        if unit.get('field_spans'):
            start, end = self._bind_span(target, unit)
            protected = {index for left, right in unit['field_spans'] for index in range(left, right)}
            span = set(range(start, end))
            if span <= protected:
                return True
            if span & protected:
                raise NeedsReview('目标同时包含计算域和手填内容，请分离位置：' + self.location(target))
        return False

    def validate_reference(self, reference):
        unit = self.original_units.get(reference.get('id'))
        if unit is None:
            raise NeedsReview('保留值位置无法回读')
        if unit['kind'] == 'image':
            if reference.get('rect') is None:
                # A whole kept picture (e.g. a product photo) has no local region.
                reference['rect'] = [0, 0, 1, 1]
                return reference
            reference['rect'] = list(rectangle(reference['rect'], self.location(reference) + '的图片'))
            if not isinstance(reference.get('before'), str) or not reference['before'].strip():
                raise NeedsReview('图像保留值缺少原文定位')
        elif unit.get('formula_protected') and not unit['text']:
            if reference.get('formula') != unit.get('formula'):
                raise NeedsReview('保留公式无法回读：' + self.location(reference))
            reference.update(start=0, end=0)
        else:
            self._bind_span(reference, unit)
        return reference

    def references_overlap(self, left, right):
        if left.get('id') != right.get('id'):
            return False
        unit = self.original_units[left['id']]
        if unit['kind'] == 'image':
            return overlaps(left.get('rect', (0, 0, 1, 1)), right.get('rect', (0, 0, 1, 1)))
        return left.get('start', 0) < right.get('end', 0) and right.get('start', 0) < left.get('end', 0)

    def validate_target(self, target, protected, occupied):
        identifier = target.get('id')
        unit = self.original_units.get(identifier)
        price = target['field'] in PRICE_FIELDS
        if unit is None or (identifier in protected and not price):
            raise NeedsReview('修改位置与产品明细重叠或无法定位，待检查')
        if unit.get('formula_protected'):
            raise NeedsReview('公式及缓存必须保留：' + self.location(target), retryable=False,
                              user=places(self, [target]) + '是公式，公式不能改，里面要处理的内容清不掉。请手工处理。')
        if unit['kind'] == 'image':
            if not price and target['field'] not in {'logo', 'stamp'}:
                raise NeedsReview('图像修改类型或位置无效，待检查')
            box = rectangle(target.get('rect'), self.location(target) + '的图片') if price else (0, 0, 1, 1)
            if price and (not isinstance(target.get('before'), str) or not target['before'].strip()):
                raise NeedsReview('图像价格缺少原文与局部位置，待检查')
            if any(isinstance(item, tuple) and len(item) == 5 and item[0] == identifier
                   and overlaps(box, item[1:]) for item in occupied):
                raise NeedsReview('图像目标位置重复，待检查')
            target['rect'] = list(box)
            occupied.add((identifier, *box))
        else:
            start, end = self._bind_span(target, unit)
            if unit.get('header_footer') and not any(
                    left <= start < end <= right for left, right in unit['header_footer_text_spans']):
                raise NeedsReview('页眉/页脚目标无法与可见文字及格式控制分离：' + self.location(target))
            if (not unit['editable'] or target['field'] in {'logo', 'stamp'} or type(start) is not int
                    or type(end) is not int or not 0 <= start < end <= len(unit['text'])
                    or any(start < right and left < end for left, right in unit.get('field_spans', []))):
                raise NeedsReview('文字位置无法与原文精确对应或涉及公式，待检查')
            if unit.get('numeric_cell'):
                if not price or start != 0 or end != len(unit['text']):
                    raise NeedsReview('数值单元格只允许按完整非公式价格清空：' + self.location(target))
                target['_clear_numeric'] = True
            if any((identifier, index) in occupied for index in range(start, end)):
                raise NeedsReview('同一位置被重复修改，待检查')
            occupied.update((identifier, index) for index in range(start, end))

    def place(self, reference):
        """Sheet, column and row of a cell, otherwise words a user can follow."""
        unit = self.original_units.get(reference.get('id'))
        if unit is None:
            return '没有说清的位置'
        if unit.get('metadata'):
            return '文件属性'
        picture = unit['kind'] == 'image'
        if self.format == 'xlsx':
            sheet = f"‘{unit['part']}’表"
            if 'cell' in unit:
                return sheet, unit['column'], unit['row']
            if 'header_footer' in unit:
                return sheet + ('的页眉' if 'header' in unit['header_footer'].lower() else '的页脚')
            shape = '图片' if picture else '文本框'
            return (f"{sheet} {get_column_letter(unit['column'])} 列第 {unit['row']} 行处的{shape}" if 'row' in unit
                    else f'{sheet}里的{shape}')
        area = next((label for name, label in WORD_AREAS.items() if unit['part'].startswith('word/' + name)), '正文')
        if 'table' in unit:
            where = f"{area}第 {unit['table'] + 1} 个表格第 {unit['table_row'] + 1} 行"
        else:
            number = sum(item['kind'] == 'text' and item.get('part') == unit['part'] and 'table' not in item
                         and item.get('paragraph', -1) <= unit['paragraph'] and bool(item['text'].strip())
                         for item in self.original_units.values())
            where = f'{area}第 {max(number, 1)} 段（空行不算）'
        return where + ('的图片' if picture else '')

    def visible_references(self, identifiers, owned=None):
        """Kept formulas and written calculations the model says still show a price; plain numbers are not listed."""
        known = {identifier: self.original_units[identifier] for identifier in identifiers or ()
                 if type(identifier) is str and identifier in self.original_units
                 and (owned is None or identifier in owned)} if type(identifiers) is list else {}
        return [{'id': key} for key, unit in known.items() if unit['kind'] == 'text' and not unit.get('metadata')
                and (unit.get('formula_protected') or unit['text'].strip() and not unit.get('numeric_cell'))]

    def in_details(self, reference, protected):
        return reference.get('id') in protected

    def only_kept_text(self, reference, keep):
        return (self.original_units[reference['id']]['kind'] == 'image'
                or not self.uncertain_targets(reference, keep, True))

    def uncertain_targets(self, reference, keep=(), exact=False):
        """Clear a located but unresolved position; text confirmed as kept stays (human_spec section 4)."""
        unit = self.original_units.get(reference.get('id'))
        if unit is None:
            raise NeedsReview('有一处拿不准，但识别没有说清在哪里', retryable=False,
                              user='有内容拿不准要不要清掉，又说不清在哪里。' + RETRY)
        where = self.location(reference)
        if (unit.get('formula_protected') or unit.get('field_spans') or unit.get('field_boundary_unknown')
                or unit['kind'] == 'text' and not unit['editable']):
            raise NeedsReview('有一处拿不准，但它是公式或不能修改的内容，没法先清掉：' + where, retryable=False,
                              user=places(self, [reference]) + '拿不准要不要清掉，但那里是公式或不能修改的内容，没法先清掉。请手工处理。')
        base = {'id': unit['id'], 'role': reference.get('field')}
        if unit['kind'] == 'image':
            if keep:
                raise NeedsReview('有一处拿不准，但和要保留的内容在同一张图里：' + where, retryable=False,
                                  user=places(self, [reference]) + '拿不准要不要清掉，但和要保留的内容在同一张图里。请手工处理。')
            return [{**base, 'field': 'logo', 'rect': [0, 0, 1, 1]}]
        if unit.get('numeric_cell'):
            return [{**base, 'field': 'uncertain', 'start': 0, 'end': len(unit['text']), 'before': unit['text'],
                     '_clear_numeric': True}]
        first, last = (reference['start'], reference['end']) if exact else (0, len(unit['text']))
        targets = []
        for start, end in unit.get('header_footer_text_spans', [[0, len(unit['text'])]]):
            position = max(start, first)
            for left, right in [*sorted((item['start'], item['end']) for item in keep), (len(unit['text']),) * 2]:
                stop = min(left, end, last)
                if unit['text'][position:stop].strip():
                    targets.append({**base, 'field': 'uncertain', 'start': position, 'end': stop,
                                    'before': unit['text'][position:stop]})
                position = max(position, right)
        return targets

    def _write_header_footer(self, identifier, items, replacement):
        parts = self.header_footer_parts[identifier]
        if parts is None:
            raise NeedsReview('页眉/页脚格式无法可靠分离：' + self.location(items[0]))
        result, offset, applied = [], 0, 0
        for control, original in parts:
            if control:
                result.append(original)
                continue
            value = original
            for target in sorted(items, key=lambda item: item['start'], reverse=True):
                if offset <= target['start'] < target['end'] <= offset + len(original):
                    text = replacement(target)
                    if len(text) != target['end'] - target['start']:
                        raise NeedsReview('替换长度无法保持原文档结构，待检查')
                    left, right = target['start'] - offset, target['end'] - offset
                    value = value[:left] + text + value[right:]
                    applied += 1
            result.append(value.replace('&', '&&'))
            offset += len(original)
        raw = ''.join(result)
        # Also catches a numeric replacement being swallowed by an adjacent font-size code.
        if (applied != len(items)
                or header_footer_structure(header_footer_parts(raw)) != header_footer_structure(parts)):
            raise NeedsReview('页眉/页脚文字替换会改变格式控制：' + self.location(items[0]))
        self.bindings[identifier][1].text = raw

    def apply(self, targets, destination, replacement, *, return_checked=False):
        canonical_replacement = replacement
        replacement = lambda target: self.render_replacement(target, canonical_replacement(target))
        edits = {}
        for target in targets:
            edits.setdefault(target['id'], []).append(target)
        touched = set()
        shared_changed = set()
        shared_spans = {}
        changed_media = set()
        for identifier, items in edits.items():
            unit = self.original_units[identifier]
            part, node, nodes = self.bindings[identifier]
            if unit.get('header_footer'):
                self._write_header_footer(identifier, items, replacement)
                touched.add(part)
                continue
            if unit['kind'] == 'image':
                media = node
                if media in changed_media:
                    continue
                if any(other not in edits for other in self.media_uses[media]):
                    raise NeedsReview('同一图像被未修改或受保护位置复用，待检查', user='同一张图片既用在要处理的地方，也用在要保留的地方，程序分不开。请手工处理。')
                signatures = {tuple(sorted((tuple(item['rect']), item['field'] in PRICE_FIELDS,
                                             replacement(item) if item['field'] not in PRICE_FIELDS else '')
                                            for item in edits[other])) for other in self.media_uses[media]}
                if len(signatures) != 1:
                    raise NeedsReview('同一图像的处理位置或模拟身份不一致，待检查')
                if all(item['field'] in PRICE_FIELDS for item in items):
                    self.members[media] = cleared_image(self.members[media], [item['rect'] for item in items])
                elif len(items) == 1 and items[0]['field'] in {'logo', 'stamp'}:
                    self.members[media] = simulated_image(self.members[media], replacement(items[0]))
                else:
                    raise NeedsReview('图像中的身份与价格目标无法可靠分离，待检查', user='图片里的公司信息和价格连在一起，程序分不开。请手工处理。')
                changed_media.add(media)
                continue
            if any(item.get('_clear_numeric') for item in items):
                if len(items) != 1:
                    raise NeedsReview('同一数值目标重复，待检查')
                for child in list(node):
                    if child.tag in {tag(X, 'v'), tag(X, 'is')}:
                        node.remove(child)
                node.attrib.pop('t', None)
                touched.add(part)
                continue
            if 'shared_index' in unit:
                number = unit['shared_index']
                inline = copy.deepcopy(self.shared[number])
                inline.tag = tag(X, 'is')
                for child in list(node):
                    if child.tag in {tag(X, 'v'), tag(X, 'is')}:
                        node.remove(child)
                node.attrib['t'] = 'inlineStr'
                node.append(inline)
                nodes = text_nodes(inline)
                shared_changed.add(number)
                shared_spans.setdefault(number, []).extend((item['start'], item['end']) for item in items)
            for target in sorted(items, key=lambda item: item['start'], reverse=True):
                replace_span(nodes, target['start'], target['end'], replacement(target))
            touched.add(part)
        if shared_changed:
            used = {int(cell.find(tag(X, 'v')).text) for part in self.sheet_parts.values()
                    for cell in self.root(part).findall('.//' + tag(X, 'c')) if cell.attrib.get('t') == 's'}
            for index in shared_changed - used:
                nodes = text_nodes(self.shared[index])
                original = text_of(nodes)
                for start, end in sorted(set(shared_spans[index]), reverse=True):
                    replace_span(nodes, start, end, blank(original[start:end]))
                touched.add('xl/sharedStrings.xml')
        for part in touched:
            self.members[part] = ET.tostring(self.roots[part], encoding='utf-8', xml_declaration=True)
        destination = Path(destination)
        destination.parent.mkdir(parents=True, exist_ok=True)
        with ZipFile(destination, 'w') as archive:
            for info in self.infos:
                archive.writestr(info, self.members[info.filename])
        checked = OOXMLSource(destination, self.name, self.sha256, word_occupancy=self.word_occupancy)
        before = self.original_units
        after = checked.original_units
        if set(before) != set(after) or checked.part_ids != self.part_ids:
            raise NeedsReview('保存后文档或工作表构成发生变化，待检查')
        if checked.formula_xml != self.formula_xml or checked.word_fields != self.word_fields:
            raise NeedsReview('保存后公式、既有缓存或Word计算域改变，待检查', retryable=False)
        if checked.header_footer_format != self.header_footer_format:
            raise NeedsReview('保存后页眉/页脚格式控制或布局属性改变，待检查', retryable=False)
        for identifier, unit in before.items():
            if unit['kind'] == 'image':
                continue
            expected = unit.get('text', '')
            for target in sorted(edits.get(identifier, ()), key=lambda item: item['start'], reverse=True):
                expected = '' if target.get('_clear_numeric') else expected[:target['start']] + replacement(target) + expected[target['end']:]
            if after[identifier].get('text') != expected or after[identifier].get('formula') != unit.get('formula'):
                raise NeedsReview('保存后非目标文字或公式不一致，待检查')
        with ZipFile(self.path) as original, ZipFile(destination) as output:
            allowed = touched | {self.original_units[key]['media'] for key in edits if self.original_units[key]['kind'] == 'image'}
            if any(original.read(name) != output.read(name) for name in original.namelist() if name not in allowed):
                raise NeedsReview('保存后非目标文档部件发生变化，待检查')
        if return_checked:
            return checked
        return {'changed_objects': len(edits), 'preserved_parts': len(self.members) - len(touched), 'formula_and_text_check': 'PASS'}


class OOXMLScope:
    """One real sheet or the single document-properties owner, without copying XML."""

    def __init__(self, source, kind, parts, material):
        self.source, self.kind, self.part_ids = source, kind, list(parts)
        self.key = json.dumps([kind, *parts], ensure_ascii=False, separators=(',', ':'))
        self.owned_ids = frozenset(unit['id'] for unit in source.units
                                  if bool(unit.get('metadata')) == (kind == 'metadata')
                                  and unit.get('part') in parts)
        self.units = tuple(unit for unit in material['units'] if unit['id'] in self.owned_ids)
        self.material_ids = tuple(unit['id'] for unit in self.units)
        self.image_mapping = tuple({'attachment_number': index, 'image_number': unit['image_number'],
                                    'id': unit['id'], 'part': unit['part']}
                                   for index, unit in enumerate((unit for unit in self.units
                                                                 if unit['kind'] == 'image'), 1))
        self.images = tuple(source.images[item['image_number'] - 1] for item in self.image_mapping)
        self.header_footer_parts = source.header_footer_parts
        self.readonly_context = {'parts': list(source.part_ids)}

    def inventory(self):
        return {'format': self.source.format, 'parts': self.part_ids, 'units': list(self.units),
                'scope': {'id': self.key, 'kind': self.kind, 'source_name': self.source.name,
                          'source_sha256': self.source.sha256},
                'image_mapping': list(self.image_mapping), 'readonly_context': self.readonly_context}

    def result_inventory(self, checked):
        # The original necessary IDs are authoritative, including cleared numeric cells.
        result = self.inventory()
        result['units'] = [checked.original_units[identifier] for identifier in self.material_ids]
        return result

    def _owned(self, reference):
        if reference.get('id') not in self.owned_ids:
            raise NeedsReview('引用位置不属于当前工作表或元数据范围：' + self.source.location(reference))

    def protection(self, declarations):
        for region in declarations:
            if isinstance(region, dict):
                if 'ids' in region and isinstance(region['ids'], list):
                    for identifier in region['ids']:
                        self._owned({'id': identifier})
                elif region.get('part') not in self.part_ids:
                    raise NeedsReview('明细保护范围不属于当前工作表，待检查')
        return self.source.protection(declarations)

    def validate_reference(self, reference):
        self._owned(reference)
        return self.source.validate_reference(reference)

    def formula_target(self, target):
        self._owned(target)
        return self.source.formula_target(target)

    def validate_target(self, target, protected, occupied):
        self._owned(target)
        return self.source.validate_target(target, protected, occupied)

    def location(self, target):
        return self.source.location(target)

    def place(self, reference):
        return self.source.place(reference)

    def visible_references(self, identifiers):
        return self.source.visible_references(identifiers, self.owned_ids)

    def assign_repeated_quotes(self, targets):
        self.source.assign_repeated_quotes(targets)

    def in_details(self, reference, protected):
        return self.source.in_details(reference, protected)

    def only_kept_text(self, reference, keep):
        return self.source.only_kept_text(reference, keep)

    def uncertain_targets(self, reference, keep=(), exact=False):
        self._owned(reference)
        return self.source.uncertain_targets(reference, keep, exact)

    def references_overlap(self, left, right):
        return self.source.references_overlap(left, right)


def simulated_image(original, label):
    with Image.open(io.BytesIO(original)) as old:
        image = Image.new('RGBA' if old.format == 'PNG' else 'RGB', old.size,
                          (255, 255, 255, 0) if old.format == 'PNG' else 'white')
        if label:
            draw = ImageDraw.Draw(image)
            font = ImageFont.load_default(size=max(6, min(old.width // max(len(label), 1), old.height // 3)))
            draw.text((old.width / 2, old.height / 2), label, fill='black', anchor='mm', font=font)
        buffer = io.BytesIO()
        image.save(buffer, old.format, **({'quality': 100, 'subsampling': 0} if old.format == 'JPEG' else {}))
        return buffer.getvalue()

