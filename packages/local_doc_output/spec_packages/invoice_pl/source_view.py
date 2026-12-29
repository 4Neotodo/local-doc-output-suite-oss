"""一份来源文件的逐行原文视图：给短题附原件行，并核对某个给值出自该行的哪一列（AGENTS §14 ①）。"""
from __future__ import annotations

import json
import re

from local_doc_output.source_materials import validate_cell_coordinate, workbook_cell_facts

from .invoice_scope import _merged_ranges
from .semantic_data import _SIZE_TEXT, number
from .variant_match import squash

CELL_TEXT = 200      # 短题里单格最多附的字数
HEADER_ROWS = 20     # 短题里首条明细之前最多附的表头行数
TAIL_ROWS = 30       # 末条明细之后最多附的表尾行数


def _column(coordinate):
    return coordinate.rstrip("0123456789")


class SourceView:
    def __init__(self, material, detail_rows=()):
        try:
            facts = workbook_cell_facts(material) if material is not None else {}
        except (TypeError, ValueError):
            facts = {}
        self.name = getattr(material, "source_name", None)
        self.facts, self.lines = facts, {}
        for (sheet, coordinate), fact in facts.items():
            row, column = validate_cell_coordinate(coordinate)
            self.lines.setdefault((sheet, row), []).append((column, coordinate, fact))
        for cells in self.lines.values():
            cells.sort(key=lambda cell: cell[0])
        self.detail = set(detail_rows)
        self.covered = {}                                  # 被纵向合并格覆盖（非左上角）的行 -> [(合并格, 左上角内容)]
        for sheet, ranges in (_merged_ranges(material) if facts else {}).items():
            for first, last, (top, _), (bottom, _) in ranges:
                if (sheet, first) in facts:
                    for row in range(top + 1, bottom + 1):
                        self.covered.setdefault((sheet, row), []).append((f"{first}:{last}", facts[sheet, first]))

    @staticmethod
    def value(fact):
        if fact.value_text is None:
            return None
        return json.loads(fact.value_text) if fact.value_type == "STRING" else fact.value_text

    def _shown(self, fact):
        value = self.value(fact)
        content = "无缓存值" if value is None else str(value)[:CELL_TEXT]
        return f"{fact.formula_text}（{'缓存值 ' if value is not None else ''}{content}）" if fact.formula_text else content

    def row_text(self, sheet, row):
        parts = [f"{coordinate}: {self._shown(fact)}" for _, coordinate, fact in self.lines.get((sheet, row), [])
                 if self.value(fact) is not None or fact.formula_text]
        parts += [f"合并格{area}覆盖本行: {self._shown(fact)}" for area, fact in self.covered.get((sheet, row), [])]
        return " | ".join(parts)

    def rows_text(self, places):
        """去掉没有内容的行；places 为 (工作表, 行) 的集合。"""
        return [f"[{sheet}] 第{row}行 {text}" for sheet, row in sorted(places) if (text := self.row_text(sheet, row))]

    def _bounds(self):
        bounds = {}
        for sheet, row in self.detail:
            low, high = bounds.get(sheet, (row, row))
            bounds[sheet] = (min(low, row), max(high, row))
        return bounds

    def header(self):
        bounds = self._bounds()
        rows = sorted(k for k in self.lines if k[0] in bounds and k[1] < bounds[k[0]][0]) if bounds else sorted(self.lines)
        return rows[-HEADER_ROWS:] if bounds else rows[:HEADER_ROWS]

    def tail(self):
        bounds = self._bounds()
        return sorted(k for k in self.lines if k[0] in bounds and k[1] > bounds[k[0]][1])[:TAIL_ROWS]

    def between(self):
        """明细之间的非明细行（分组标题、托盘重量行等）。"""
        bounds = self._bounds()
        return sorted(k for k in self.lines if k[0] in bounds and bounds[k[0]][0] < k[1] < bounds[k[0]][1] and k not in self.detail)

    def on_row(self, sheet, row):
        """该行各格（含覆盖该行的合并格左上角）：[(列, 内容)]。"""
        cells = [(_column(coordinate), self.value(fact)) for _, coordinate, fact in self.lines.get((sheet, row), [])]
        cells += [(_column(area.split(":")[0]), self.value(fact)) for area, fact in self.covered.get((sheet, row), [])]
        return [(column, value) for column, value in cells if value is not None]

    def columns(self, value, sheet, row):
        """给值（数值、短代码或三轴尺寸）在该行的出处列；尺寸另带换算倍数。读不到为空集合。"""
        found = set()
        for column, cell in self.on_row(sheet, row):
            if isinstance(value, tuple):
                match = _SIZE_TEXT.fullmatch(str(cell))
                if match and all(number(p) for p in match.groups()):
                    ratios = {v / number(p) for v, p in zip(value, match.groups())}
                    if len(ratios) == 1:
                        found.add((column, str(ratios.pop().normalize())))
            elif squash(cell) == squash(value) or (number(value, signed=True) is not None and number(cell, signed=True) == number(value, signed=True)):
                found.add(column)
        return frozenset(found)

    def prints(self, text, sheet=None, row=None):
        """长文本（按换行、逗号分段）能否在该行各格或本文件的非明细行回读到，或逐词都在该行各格；不给行时看全部格。"""
        if sheet is None:
            cells = [squash(self.value(f)) for f in self.facts.values() if self.value(f) is not None]
        else:
            own = cells = [squash(v) for _, v in self.on_row(sheet, row)]
            if str(text).split() and all(any(squash(word) in cell for cell in own) for word in str(text).split()):
                return True
            cells = own + [squash(self.value(f)) for key, line in self.lines.items() if key not in self.detail for _, _, f in line
                      if self.value(f) is not None]
        parts = [squash(part) for part in re.split(r"[\n,，;；]", str(text)) if part.strip()]
        return bool(parts) and all(any(part in cell for cell in cells) for part in parts)

    def number_printed(self, value):
        """数值是否在本文件任一格印出（或为公式缓存）。"""
        given = number(value)
        return given is not None and any(
            (cell := number(self.value(f))) is not None and abs(cell - given) <= abs(given) * number("0.0000001") for f in self.facts.values())
