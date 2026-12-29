"""直接编辑 OOXML 的值和引用，保留原版式、打印设置和共用图片。"""
from copy import deepcopy
from hashlib import sha256
from io import BytesIO
from math import ceil, sqrt
import posixpath
import re
from zipfile import ZipFile, ZIP_DEFLATED

from lxml import etree as ET
from openpyxl.utils import get_column_letter, range_boundaries
from PIL import Image, ImageDraw
from local_doc_output.source_materials import AIImageMaterial

S = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
BOOK = 'xl/workbook.xml'
STRINGS = 'xl/sharedStrings.xml'


class MissingResult(ValueError):
    pass


def normalized(text):
    return ' '.join(text.split())


def span(text, fragment):
    pattern = r'\s+'.join(map(re.escape, fragment.split()))
    match = pattern and re.search(pattern, text)
    if not match:
        raise ValueError('原文不一致：' + fragment)
    return match.span()


def _erase(nodes, fragment):
    start, end = span(''.join(n.text or '' for n in nodes), fragment)
    for node in nodes:
        text = node.text or ''
        if start < len(text) and end > 0:
            node.text = text[:max(start, 0)] + text[end:]
        start -= len(text)
        end -= len(text)


def _remove(node):
    node.getparent().remove(node)


def _rels(part):
    folder, name = posixpath.split(part)
    return posixpath.join(folder, '_rels', name + '.rels')


def _target(part, rel):
    return posixpath.normpath(posixpath.join(posixpath.dirname(part), rel.get('Target'))).lstrip('/')


def _texts(element):
    return list(element.iter('{*}t'))


def _value(nodes):
    return ''.join(n.text or '' for n in nodes)


def _contact_sheet(images, source_hash):
    if not images:
        return []
    columns = ceil(sqrt(len(images)))
    size = min(256, 2048 // columns)
    sheet = Image.new('RGB', (columns * size, ceil(len(images) / columns) * size), 'white')
    draw = ImageDraw.Draw(sheet)
    for index, data in enumerate(images):
        x, y = index % columns * size, index // columns * size
        draw.text((x + 2, y + 2), str(index + 1), fill='black', font_size=16)
        try:
            with Image.open(BytesIO(data)) as image:
                image.thumbnail((size - 4, size - 24))
                tile = image.convert('RGBA')
                sheet.paste(tile, (x + 2, y + 22), tile)
        except (OSError, ValueError, Image.DecompressionBombError):
            continue  # 无法解码时只保留编号对应的原件位置。
    out = BytesIO()
    sheet.save(out, 'JPEG', quality=85)
    return [AIImageMaterial('工作簿.xlsx', source_hash, 'image/jpeg', out.getvalue())]


class Workbook:
    def __init__(self, data):
        with ZipFile(BytesIO(data)) as archive:
            self.parts = {p: archive.read(p) for p in archive.namelist() if not p.endswith('/')}
        self.xml = {p: ET.fromstring(b) for p, b in self.parts.items() if p.endswith(('.xml', '.rels', '.vml'))}
        self.book = self.xml[BOOK]
        self.strings = self.xml.get(STRINGS)
        self.sheets = {}
        self.cells = {}
        self.extras = {}
        self.pictures = {}
        self.values = {}
        self.source_hash = sha256(data).hexdigest()
        self.image_data = []
        self.repeated = []
        image_numbers = {}
        for sheet in self.book.find(S + 'sheets'):
            name = sheet.get('name')
            part = self.links(BOOK)[sheet.get(R + 'id')]
            self.sheets[name] = part
            root = self.xml[part]
            self.cells[name] = {c.get('r'): c for c in root.iter(S + 'c')}
            self.values[name] = {addr: text for addr, cell in self.cells[name].items()
                                 if (text := _value(self.nodes(cell)))}
            for hf in root.iter(S + 'headerFooter'):
                for field in hf:
                    self.extra(name, ET.QName(field).localname, [field])
            for related in self.links(part).values():
                if related not in self.xml:
                    continue
                tree = self.xml[related]
                for comment in tree.iter(S + 'comment'):
                    self.extra(name, '批注' + comment.get('ref'), _texts(comment))
                for i, shape in enumerate(tree.iter('{*}sp'), 1):
                    self.extra(name, f'文本框{i}', _texts(shape))
                for i, picture in enumerate(tree.iter('{*}pic'), 1):
                    blip = picture.find('.//{*}blip')
                    if blip is None or not blip.get(R + 'embed'):
                        continue
                    image_part = self.links(related)[blip.get(R + 'embed')]
                    image = self.parts[image_part]
                    digest = sha256(image).hexdigest()
                    if digest not in image_numbers:
                        self.image_data.append(image)
                        image_numbers[digest] = len(self.image_data)
                    anchor = picture.getparent()
                    col = int(anchor.findtext('{*}from/{*}col', '0')) + 1
                    row = int(anchor.findtext('{*}from/{*}row', '0')) + 1
                    key = f'图片{i}@{get_column_letter(col)}{row}'
                    self.values[name][key] = f'附图{image_numbers[digest]}'
                    self.pictures[name, key] = anchor

    @property
    def images(self):
        return _contact_sheet(self.image_data, self.source_hash)

    def links(self, part):
        return {r.get('Id'): _target(part, r) for r in self.xml.get(_rels(part), ())
                if r.get('TargetMode') != 'External'}

    def extra(self, sheet, key, nodes):
        if _value(nodes):
            self.values[sheet][key] = _value(nodes)
            self.extras[sheet, key] = nodes

    def nodes(self, cell):
        if cell.get('t') == 's':
            return _texts(self.strings[int(cell.findtext(S + 'v'))])
        if cell.get('t') == 'inlineStr':
            return _texts(cell)
        return cell.findall(S + 'v')

    def erase(self, sheet, key, fragment):
        if (sheet, key) in self.extras:
            _erase(self.extras[sheet, key], fragment)
            return
        cell = self.cells[sheet][key]
        if cell.get('t') == 's':
            value = cell.find(S + 'v')
            copy = deepcopy(self.strings[int(value.text)])
            value.text = str(len(self.strings))
            self.strings.append(copy)
        nodes = self.nodes(cell)
        _erase(nodes, fragment)
        if not _value(nodes).strip():
            self.blank(cell)
            return
        # Excel 无法打开带空富文本段的工作簿，只移除清空的段。
        for node in nodes:
            if not node.text and node.getparent().tag == S + 'r':
                _remove(node.getparent())

    @staticmethod
    def blank(cell):
        for child in list(cell):
            if child.tag in (S + 'v', S + 'is', S + 'f'):
                cell.remove(child)
        cell.attrib.pop('t', None)

    def clean(self, plans):
        kept = {p['sheet']: p for p in plans}
        removed, customer, changed = [], [], set()
        for sheet, plan in kept.items():
            cells = self.cells[sheet]
            for key, text, kind in plan['erase']:
                self.erase(sheet, key, text)
                changed.add((sheet, key))
                removed.append([sheet, key, text])
                if kind == 'customer':
                    customer.append(normalized(text))
            for area in plan['prices']:
                left, top, right, bottom = range_boundaries(area)
                if not (1 <= top <= bottom <= max(int(c.get('r').lstrip('ABCDEFGHIJKLMNOPQRSTUVWXYZ')) for c in cells.values())):
                    raise ValueError('价格范围超出工作表：' + area)
                for row in range(top, bottom + 1):
                    for col in range(left, right + 1):
                        key = f'{get_column_letter(col)}{row}'
                        if key in cells:
                            if key in self.values[sheet]:
                                removed.append([sheet, key, self.values[sheet][key]])
                            changed.add((sheet, key))
                            self.blank(cells[key])
            for key in plan['pictures']:
                _remove(self.pictures[sheet, key])
                removed.append([sheet, key, self.values[sheet][key]])
            for addr, cell in cells.items():
                formula = cell.find(S + 'f')
                if formula is not None:
                    result = cell.find(S + 'v')
                    if result is None:
                        raise MissingResult(f'{sheet} {addr} 的公式没有存下结果，请用 Excel 打开、保存后重新导入。')
                    if result.text:
                        cell.remove(formula)
                    else:
                        self.blank(cell)
            root = self.xml[self.sheets[sheet]]
            for links in root.findall(S + 'hyperlinks'):
                _remove(links)
        names = self.keep_sheets(kept)
        self.compact_strings(kept)
        data = self.save()
        checked = Workbook(data)
        expected_images = sum(s in kept for s, _ in self.pictures) - sum(len(p['pictures']) for p in plans)
        if len(checked.pictures) != expected_images:
            raise ValueError('图片数量不一致')
        for sheet in kept:
            for key, value in self.values[sheet].items():
                if (sheet, key) not in changed and (sheet, key) not in self.pictures:
                    if checked.values[names[sheet]].get(key) != value:
                        raise ValueError(f'{sheet} {key} 的值发生变化')
        if customer:
            checked.check_customer_text(customer)
        return data, checked, removed

    def check_customer_text(self, customer):
        # 单元格中的同文（如地址和目的港同国）交给复核；其他部件不放行。
        cell_nodes = set()
        for sheet, cells in self.cells.items():
            for addr, cell in cells.items():
                nodes = self.nodes(cell)
                cell_nodes.update(nodes)
                text = normalized(_value(nodes))
                for value in customer:
                    if value in text:
                        self.repeated.append([sheet, addr, value])
        for part, root in self.xml.items():
            text = normalized(''.join(node.text or '' for node in root.iter() if node not in cell_nodes))
            attrs = normalized(' '.join(v for node in root.iter() for v in node.attrib.values()))
            for value in customer:
                if value in text or value in attrs:
                    raise ValueError(f'仍有客户信息：{value}（{part}）')

    def keep_sheets(self, kept):
        names, indexes = {}, {}
        links = self.links(BOOK)
        for i, sheet in enumerate(list(self.book.find(S + 'sheets'))):
            name = sheet.get('name')
            if name not in kept:
                _remove(sheet)
                continue
            indexes[str(i)] = str(len(names))
            if kept[name].get('rename'):
                sheet.set('name', 'PL' if not names else f'PL{len(names) + 1}')
            names[name] = sheet.get('name')
        for rel in list(self.xml[_rels(BOOK)]):
            if rel.get('Type').endswith('/worksheet') and links[rel.get('Id')] not in {self.sheets[k] for k in kept}:
                _remove(rel)
        for node in list(self.book.iter(S + 'definedName')):
            local = node.get('localSheetId')
            text = node.text or ''
            if local is not None and local not in indexes or '#REF!' in text or '[' in text:
                _remove(node)
                continue
            if local is not None:
                node.set('localSheetId', indexes[local])
            for old in self.sheets:
                pattern = rf"(?:'{re.escape(old.replace(chr(39), chr(39)*2))}'|(?<!\w){re.escape(old)})!"
                if re.search(pattern, text):
                    if old not in names:
                        _remove(node)
                        break
                    if names[old] != old:
                        node.text = text = re.sub(pattern, names[old] + '!', text)
        for view in self.book.iter(S + 'workbookView'):
            for key in ('activeTab', 'firstSheet'):
                if key in view.attrib:
                    view.set(key, indexes.get(view.get(key), '0'))
        for tag in ('absPath', 'externalReferences'):
            for node in list(self.book.iter('{*}' + tag)):
                _remove(node)
        return names

    def compact_strings(self, kept):
        if self.strings is None:
            return
        used = {}
        count = 0
        for sheet in kept:
            for cell in self.cells[sheet].values():
                if cell.get('t') == 's':
                    v = cell.find(S + 'v')
                    v.text = str(used.setdefault(int(v.text), len(used)))
                    count += 1
        old = list(self.strings)
        self.strings[:] = [old[i] for i in used]
        self.strings.set('count', str(count))
        self.strings.set('uniqueCount', str(len(used)))

    def save(self):
        # 从包根沿关系图收集，已删工作表、属性、外链和不再引用的图片不写出。
        keep = {'[Content_Types].xml'}
        todo = ['']
        while todo:
            part = todo.pop()
            rels = _rels(part)
            if rels not in self.xml or rels in keep:
                continue
            keep.add(rels)
            for rel in list(self.xml[rels]):
                target = _target(part, rel)
                if (rel.get('TargetMode') == 'External' or target.startswith(('docProps/', 'xl/externalLinks/'))
                        or rel.get('Type').endswith(('/calcChain', '/hyperlink'))
                        or (rel.get('Type').endswith('/image') and part in self.xml
                            and not self.xml[part].xpath('//*[@*[.=$rid]]', rid=rel.get('Id')))):
                    _remove(rel)
                elif target in self.parts:
                    keep.add(target)
                    todo.append(target)
        for node in list(self.xml['[Content_Types].xml']):
            if node.get('PartName') and node.get('PartName').lstrip('/') not in keep:
                _remove(node)
        output = BytesIO()
        with ZipFile(output, 'w', ZIP_DEFLATED) as archive:
            for part in sorted(keep):
                archive.writestr(part, ET.tostring(self.xml[part], encoding='UTF-8') if part in self.xml else self.parts[part])
        return output.getvalue()
