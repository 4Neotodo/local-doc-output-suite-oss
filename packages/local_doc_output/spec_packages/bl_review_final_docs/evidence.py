"""Source-bound facts. Semantic roles come from the model, never from labels/filenames."""
from __future__ import annotations

import io
import json
import re
import unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, localcontext
from pathlib import Path
from zipfile import ZipFile
import posixpath
from xml.etree import ElementTree as ET

from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries, range_to_tuple
from local_doc_output.source_materials import AIImageMaterial, AITextMaterial, workbook_cell_facts


def text(value) -> str:
    return "" if value is None else str(value)


def display_page_region(region) -> str:
    if not isinstance(region, dict):
        return text(region).strip()
    x, y = (text(region.get(name)) for name in ('x', 'y'))
    width = text(region.get('width', region.get('w')))
    height = text(region.get('height', region.get('h')))
    if all(re.fullmatch(r'[+-]?\d+(?:\.\d+)?', n) for n in (x, y, width, height)):
        return f'左上横坐标 {x}、纵坐标 {y}，宽 {width}、高 {height}'
    return '页内标注区域'


def comparable(value) -> str:
    # Only presentation normalization; no fuzzy company/address equivalence.
    return " ".join(unicodedata.normalize("NFKC", text(value)).split()).casefold()


def protected_region(value, default_sheet, sheetnames):
    """Resolve model-declared protection without losing its worksheet scope."""
    sheet = default_sheet
    region = value
    if isinstance(value, dict):
        sheet = value.get('sheet', default_sheet)
        region = value.get('range', value.get('cell'))
    if not isinstance(region, str) or not region.strip():
        raise ValueError('保护范围须为A1:B2字符串或{sheet, range}对象（单格可用cell）')
    try:
        if '!' in region:
            qualified_sheet, bounds = range_to_tuple(region)
            if isinstance(value, dict) and value.get('sheet') and sheet != qualified_sheet:
                raise ValueError('保护范围工作表声明冲突')
            sheet = qualified_sheet
        else:
            bounds = range_boundaries(region)
        left, top, right, bottom = bounds
        bounds = (left or 1, top or 1, right or 16384, bottom or 1048576)
        if not (1 <= bounds[0] <= bounds[2] <= 16384 and 1 <= bounds[1] <= bounds[3] <= 1048576):
            raise ValueError('保护范围超出Excel有效边界')
    except (ValueError, TypeError) as error:
        raise ValueError('保护范围无法读取：' + text(region)) from error
    if sheet not in sheetnames:
        raise ValueError('保护范围未指定有效工作表')
    return sheet, bounds


def decimal_value(value) -> Decimal:
    if isinstance(value, bool) or isinstance(value, float):
        raise ValueError("数值必须来自原始十进制文字，不接受模型浮点数")
    try:
        result = Decimal(unicodedata.normalize("NFKC", text(value)).strip())
    except InvalidOperation as error:
        raise ValueError("无法读取来源十进制数") from error
    if not result.is_finite():
        raise ValueError("来源数值不是有限数")
    return result


_NUMBER_WITH_UNIT = re.compile(r'([+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?)\s*(\D*|[Mm]3)')


def stated_number(item) -> str:
    """PDF、图片上的数常和单位、千分号连着印（26,002.00KGS），识别服务有时照样交回；后面跟的就是所给单位时取出数。"""
    unit = text(item.get('unit'))
    for key in ('value', 'raw_value'):
        found = _NUMBER_WITH_UNIT.fullmatch(unicodedata.normalize('NFKC', text(item.get(key))).strip())
        if found and (not found[2] or unit and _unit_word_present(unit, found[2])):
            return found[1].replace(',', '')
    return text(item.get('value'))


def display_places(number_format: str) -> int | None:
    """Recognize explicit fixed decimal display, not a guessed business tolerance."""
    fmt = number_format.split(";")[0]
    # Excel underscore/asterisk pairs control spacing, not decimal precision.
    fmt = re.sub(r'"[^"]*"|\\.|_.|\*.|\[[^\]]*\]', '', fmt).strip()
    if re.fullmatch(r'[#,]*0(?:\.(0+))?', fmt):
        return len(fmt.split('.')[1]) if '.' in fmt else 0
    return None


# Exact definitions. A spelling must be explicitly present in the source.
_UNITS = {
    "kg": ("gross_weight", "kg", "1"), "kgs": ("gross_weight", "kg", "1"),
    "kilogram": ("gross_weight", "kg", "1"), "kilograms": ("gross_weight", "kg", "1"),
    "千克": ("gross_weight", "kg", "1"), "公斤": ("gross_weight", "kg", "1"),
    "кг": ("gross_weight", "kg", "1"),
    "g": ("gross_weight", "kg", "0.001"), "gram": ("gross_weight", "kg", "0.001"),
    "grams": ("gross_weight", "kg", "0.001"), "克": ("gross_weight", "kg", "0.001"),
    "t": ("gross_weight", "kg", "1000"), "mt": ("gross_weight", "kg", "1000"),
    "tonne": ("gross_weight", "kg", "1000"), "tonnes": ("gross_weight", "kg", "1000"),
    "metric ton": ("gross_weight", "kg", "1000"), "metric tons": ("gross_weight", "kg", "1000"),
    "吨": ("gross_weight", "kg", "1000"),
    "lb": ("gross_weight", "kg", "0.45359237"), "lbs": ("gross_weight", "kg", "0.45359237"),
    "cbm": ("volume", "m³", "1"), "m3": ("volume", "m³", "1"),
    "m^3": ("volume", "m³", "1"), "立方米": ("volume", "m³", "1"),
    "м3": ("volume", "m³", "1"), "м^3": ("volume", "m³", "1"), "куб.м": ("volume", "m³", "1"),
    "cm3": ("volume", "m³", "0.000001"), "cm^3": ("volume", "m³", "0.000001"),
    "ft3": ("volume", "m³", "0.028316846592"), "ft^3": ("volume", "m³", "0.028316846592"),
    "cft": ("volume", "m³", "0.028316846592"), "cu.ft": ("volume", "m³", "0.028316846592"),
}


def unit_factor(unit: str, kind: str, unit_basis: str = '') -> tuple[str, Decimal]:
    if kind == 'quantity':
        # The model declares the meaning of the *source* unit. No header/unit
        # dictionary guesses whether a package is a piece, carton or pallet.
        # Unclassified literal units stay separate; no packaging conversion.
        basis = comparable(unit_basis) or 'literal:' + comparable(unit)
        return 'quantity:' + basis, Decimal(1)
    key = comparable(unit).rstrip('.')
    definition = _UNITS.get(key)
    if definition is None or definition[0] != kind:
        raise ValueError("单位或重量性质不明确，不能换算")
    return definition[1], Decimal(definition[2])


def _unit_word_present(spelling: str, original: str, *, scalar=True) -> bool:
    # Whole unit tokens, with numbers allowed immediately before the unit.
    # NFKC maps superscript dimensions such as m³ to m3.
    spelling = comparable(spelling).rstrip('.')
    pattern = r'(?<![^\W\d_])' + re.escape(spelling).replace(r'\ ', r'\s+') + r'(?![\w^])'
    original = comparable(original)
    for match in re.finditer(pattern, original):
        if not scalar:
            return True
        left, right = original[:match.start()].rstrip(), original[match.end():].lstrip()
        # A factor inside a ratio/product is not a scalar weight or volume.
        if (left and left[-1] in '/÷·*×') or (right and right[0] in '/÷·*×'):
            continue
        return True
    return False


def source_unit_matches(unit: str, original: str, kind: str) -> bool:
    if kind == 'quantity':
        return _unit_word_present(unit, original)
    expected = unit_factor(unit, kind)
    return any(definition[0] == kind and (definition[1], Decimal(definition[2])) == expected
               and _unit_word_present(spelling, original) for spelling, definition in _UNITS.items())


_NUMBER_WORDS = {word: n for n, word in enumerate(
    'zero one two three four five six seven eight nine ten eleven twelve thirteen fourteen fifteen sixteen '
    'seventeen eighteen nineteen'.split())} | {word: n for n, word in zip(range(20, 100, 10),
    'twenty thirty forty fifty sixty seventy eighty ninety'.split())}


def number_in_words(value) -> int | None:
    """“SAY: TOTAL SIXTY FIVE PACKAGES ONLY.”里的 65；没有英文数词时为 None。"""
    total = current = 0
    found = False
    for word in re.findall(r'[a-z]+', comparable(value)):
        if word in _NUMBER_WORDS:
            current, found = current + _NUMBER_WORDS[word], True
        elif word == 'hundred' and found:
            current *= 100
        elif word == 'thousand' and found:
            total, current = total + current * 1000, 0
        elif found and word != 'and':
            break
    return total + current if found else None


class MissingFormulaCache(ValueError):
    """A source formula can be reported separately from complete numeric details."""


_MONTHS = {
    'jan': 1, 'january': 1, 'feb': 2, 'february': 2, 'mar': 3, 'march': 3,
    'apr': 4, 'april': 4, 'may': 5, 'jun': 6, 'june': 6,
    'jul': 7, 'july': 7, 'aug': 8, 'august': 8, 'sep': 9, 'sept': 9, 'september': 9,
    'oct': 10, 'october': 10, 'nov': 11, 'november': 11, 'dec': 12, 'december': 12,
}


def _parse_date_tuple(raw):
    s = unicodedata.normalize('NFKC', text(raw)).strip()
    if not s:
        return None
    m = re.fullmatch(r'(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[T ]\d{2}:\d{2}(?::\d{2})?)?', s)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3))).timetuple()[:3]
        except ValueError:
            return None
    m = re.fullmatch(r'(\d{4})年(\d{1,2})月(\d{1,2})日', s)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3))).timetuple()[:3]
        except ValueError:
            return None
    m = re.fullmatch(r'([A-Za-z]+)\.?\s+(\d{1,2}),?\s+(\d{4})', s)
    if m and m.group(1).lower() in _MONTHS:
        try:
            return date(int(m.group(3)), _MONTHS[m.group(1).lower()], int(m.group(2))).timetuple()[:3]
        except ValueError:
            return None
    m = re.fullmatch(r'(\d{1,2})\s+([A-Za-z]+)\.?,?\s+(\d{4})', s)
    if m and m.group(2).lower() in _MONTHS:
        try:
            return date(int(m.group(3)), _MONTHS[m.group(2).lower()], int(m.group(1))).timetuple()[:3]
        except ValueError:
            return None
    return None


@dataclass
class Source:
    source_id: str
    snapshot: object
    material: AITextMaterial
    facts: dict = field(default_factory=dict)
    workbook: object | None = None
    noncell_visual_sheets: tuple[str, ...] = ()
    c1_reviewed_images: set = field(default_factory=set)

    @classmethod
    def from_snapshot(cls, source_id, snapshot):
        parts, images = [], []
        for part in snapshot.content_view.parts:
            if part.text is not None:
                parts.append(part.text if part.kind == 'workbook' else
                             f"[页 {part.page_number or 1} / {part.kind}]\n{part.text}")
            if part.binary is not None:
                images.append(AIImageMaterial(snapshot.source_name, snapshot.sha256, part.media_type,
                    part.binary, part.worksheet_name, part.page_number or part.index + 1))
        material = AITextMaterial(snapshot.source_name, "\n\n".join(parts) or "仅有已绑定的原始页图。", tuple(images))
        instance = cls(source_id, snapshot, material)
        if snapshot.media_type.endswith('spreadsheetml.sheet') or snapshot.media_type == 'application/vnd.ms-excel':
            # Shared source facts preserve OOXML lexemes / original BIFF caches.
            try:
                instance.facts = workbook_cell_facts(material)
            except ValueError:
                if 'NON_EMPTY_CELLS_BEGIN\nNON_EMPTY_CELLS_END' not in material.content:
                    raise
            data = getattr(snapshot.content_view, 'editable_workbook', None)
            if snapshot.media_type == 'application/vnd.ms-excel' and data is None:
                raise ValueError("未保留共用XLS转换副本，不能重建原单据")
            instance.workbook = load_workbook(io.BytesIO(data) if data is not None else snapshot.snapshot_path,
                                             data_only=False, keep_links=True)
            # Drawings/controls can carry facts absent from cell text. Select
            # sheets from their original OOXML structure, never from business
            # labels or guessed cell coordinates; the model interprets images.
            with ZipFile(io.BytesIO(data) if data is not None else snapshot.snapshot_path) as archive:
                relationships = {item.get('Id'): item.get('Target') for item in
                                 ET.fromstring(archive.read('xl/_rels/workbook.xml.rels'))}
                visual_sheets = []
                for sheet in ET.fromstring(archive.read('xl/workbook.xml')).iter():
                    if sheet.tag.rsplit('}', 1)[-1] != 'sheet':
                        continue
                    target = relationships.get(sheet.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'))
                    if not target:
                        continue
                    path = target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/' + target)
                    if any(item.tag.rsplit('}', 1)[-1] in {'drawing', 'legacyDrawing', 'controls', 'oleObjects'}
                           for item in ET.fromstring(archive.read(path)).iter()):
                        visual_sheets.append(sheet.get('name'))
                instance.noncell_visual_sheets = tuple(visual_sheets)
        return instance

    @property
    def name(self):
        return self.snapshot.source_name

    def location(self, ref, *, sheet=None, label="字段") -> str:
        ref = ref if isinstance(ref, dict) else {}
        if self.workbook is not None:
            name = ref.get('sheet', sheet)
            cells = ref.get('cells') or [ref.get('cell')]
            if name not in self.workbook.sheetnames or not isinstance(cells, list) or not cells:
                raise ValueError("Excel来源缺少有效Sheet/单元格")
            from local_doc_output.source_materials import validate_cell_coordinate
            for cell in cells:
                try:
                    validate_cell_coordinate(cell)
                except ValueError as exc:
                    raise ValueError('来源位置未定位到具体单元格。请在原工作表核对这个字段，本项暂列为无法核对。') from exc
            return f"{self.name} / {name} / {', '.join(cells)}"
        pages = {p.page_number or 1 for p in self.snapshot.content_view.parts}
        page = ref.get('page', next(iter(pages)) if len(pages) == 1 else None)
        if type(page) is not int or page not in pages:
            raise ValueError("来源缺少有效页码")
        region = display_page_region(ref.get('region') or label)
        return f"{self.name} / 第{page}页 / {region}"

    def field_value(self, item, *, sheet=None, label="字段") -> tuple[str, str]:
        if not isinstance(item, dict) or item.get('confirmed') is False or item.get('value') in (None, ''):
            return '', ''
        value = text(item['value'])
        if not value.strip():
            return '', ''
        ref = item.get('ref', {})
        location = self.location(ref, sheet=sheet, label=label)
        if self.workbook is not None:
            name = ref.get('sheet', sheet)
            cells = ref.get('cells') or [ref['cell']]
            def _cell_text(coord):
                raw = self.workbook[name][coord].value
                if isinstance(raw, (date, datetime)):
                    return raw.strftime('%Y-%m-%d'), (raw.year, raw.month, raw.day)
                fact = self.facts.get((name, coord)) if hasattr(self, 'facts') else None
                if fact is not None and fact.is_formula and fact.value_text is not None:
                    if fact.value_type in {'DATE', 'DATETIME'}:
                        return fact.value_text[:10], _parse_date_tuple(fact.value_text)
                    if fact.value_type == 'STRING':
                        try:
                            return json.loads(fact.value_text), None
                        except ValueError:
                            return fact.value_text, None
                    return text(fact.value_text), None
                if fact is not None and fact.value_type in {'DATE', 'DATETIME'} and fact.value_text:
                    return fact.value_text[:10], _parse_date_tuple(fact.value_text)
                return text(raw), None
            resolved = [_cell_text(cell) for cell in cells]
            if len(cells) == 1 and resolved[0][1] is not None:
                val_date = _parse_date_tuple(value)
                if val_date is not None:
                    if val_date != resolved[0][1]:
                        raise ValueError("字段文字不在所指原单元格中")
                    return value, location
            original = '\n'.join(part for part, _ in resolved)
            # A model can select a field substring in a combined cell; it may
            # not replace source text with a newly invented standardized name.
            if comparable(value) not in comparable(original):
                raise ValueError("字段文字不在所指原单元格中")
        return value, location

    def measurement(self, item, *, sheet=None) -> dict:
        kind = item.get('kind')
        if kind not in {'gross_weight', 'volume', 'quantity'}:
            raise ValueError("本次核数量、毛重与体积，不能代入净重或单件重量")
        if item.get('confirmed') is False:
            raise ValueError("未确定选项或填表提示不作为确定数值")
        ref = item.get('ref', {})
        location = self.location(ref, sheet=sheet, label=kind)
        original = text(item.get('raw_value', item.get('value')))
        places = item.get('display_decimals')
        if type(places) is not int or not 0 <= places <= 15:
            places = None
        exact_general = False
        if self.workbook is not None:
            name, cell = ref.get('sheet', sheet), ref['cell']
            fact = self.facts.get((name, cell))
            if fact is None:
                raise ValueError("原数值单元格不存在")
            try:
                number = fact.numeric_value()
                fmt = self.workbook[name][cell].number_format or ''
                places = display_places(fmt)
                if places is None and fmt.strip().casefold() in {'', 'general', '@'}:
                    exp = number.normalize().as_tuple().exponent
                    if isinstance(exp, int) and -exp > 0:
                        places = min(15, -exp)
                    elif isinstance(exp, int):
                        exact_general = True
                original = fact.value_text
                # The model's number cannot replace a stored number or cache.
            except ValueError:
                if fact.is_formula:
                    raise MissingFormulaCache("原公式没有可用数字缓存") from None
                raw_cell = text(self.workbook[name][cell].value)
                if not original or comparable(original) not in comparable(raw_cell):
                    raise ValueError("文字数值没有原单元格依据") from None
                # 只解析已核对的原文片段，不用整格或回答中另列的 value 替换它。
                stated = original
                try:
                    number = decimal_value(stated)
                except ValueError:
                    stated = stated_number({'value': original, 'unit': item.get('unit')})
                    number = decimal_value(stated)
                places = len(stated.rsplit('.', 1)[1]) if re.fullmatch(r'[+-]?\d+\.\d+', stated) else 0
        else:
            stated = stated_number(item)
            number = decimal_value(stated)
            if places is None:
                raw_txt = comparable(stated).strip()
                m = re.fullmatch(r'[+-]?\d+\.(\d+)', raw_txt)
                if m:
                    places = min(15, len(m.group(1)))
                elif re.fullmatch(r'[+-]?\d+', raw_txt):
                    exact_general = True
        unit = text(item.get('unit'))
        if not unit:
            raise ValueError("原来源未给出明确单位")
        unit_ref = item.get('unit_ref', ref)
        unit_location = self.location(unit_ref, sheet=sheet, label='单位')
        if self.workbook is not None:
            unit_cell = text(self.workbook[unit_ref.get('sheet', sheet)][unit_ref['cell']].value)
            if not source_unit_matches(unit, unit_cell, kind):
                # An explicit different source unit cannot be overridden by a format.
                has_source_unit = any(_unit_word_present(spelling, unit_cell, scalar=False) for spelling in _UNITS)
                fmt = self.workbook[ref.get('sheet', sheet)][ref['cell']].number_format
                if has_source_unit or not source_unit_matches(unit, fmt, kind):
                    raise ValueError("单位与原字段或数字格式的完整单位词元/维度不符")
            # 单位取自另一格的英文大写合计时，那句话写的数必须就是这个数。
            if kind == 'quantity' and unit_ref.get('cell') != ref.get('cell'):
                stated = number_in_words(unit_cell)
                if stated is not None and stated != number:
                    raise ValueError(f"英文大写合计写的是 {stated}，与数字 {original} 不同")
        canonical_unit, factor = unit_factor(unit, kind, text(item.get('unit_basis')))
        with localcontext() as ctx:
            ctx.prec = 80
            canonical_value = number * factor
        return dict(value=canonical_value, original=original, original_unit=unit,
                    unit=canonical_unit, factor=factor, places=places, exact_general=exact_general,
                    location=f"{location}；单位：{unit_location}")

    def close(self):
        if self.workbook is not None:
            self.workbook.close()


def json_text(value) -> str:
    return json.dumps(value, ensure_ascii=False, separators=(',', ':'))
