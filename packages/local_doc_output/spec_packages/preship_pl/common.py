"""工作簿读取与文本归一的公共函数。归一只做展示层处理，不改变业务身份。"""
from __future__ import annotations

import io
import re
import unicodedata
from dataclasses import dataclass
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils.cell import column_index_from_string, coordinate_from_string, get_column_letter

XLS_MEDIA = 'application/vnd.ms-excel'
_ZERO_WIDTH = dict.fromkeys(map(ord, '​‌‍﻿'), None)


def text(value) -> str:
    if value is None:
        return ''
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def comparable(value) -> str:
    """Compare whole business identifiers only after presentation normalization."""
    return ''.join(unicodedata.normalize('NFKC', text(value)).translate(_ZERO_WIDTH).split()).casefold()


def split_coordinate(coordinate: str) -> tuple[str, int]:
    letters, row = coordinate_from_string(coordinate)
    return letters, row


def column_number(letters: str) -> int:
    return column_index_from_string(letters)


def valid_cell(value) -> bool:
    return isinstance(value, str) and re.fullmatch(r'[A-Z]{1,3}[1-9][0-9]*', value) is not None


def valid_column(value) -> bool:
    return isinstance(value, str) and re.fullmatch(r'[A-Z]{1,3}', value) is not None


@dataclass
class OpenedWorkbook:
    name: str
    sha256: str
    data: bytes
    formulas: object
    values: object

    def sheet_names(self):
        return list(self.formulas.sheetnames)

    def display(self, sheet: str, coordinate: str) -> str:
        """Value a person sees: cached formula value when available."""
        shown = self.values[sheet][coordinate].value
        if shown is None:
            shown = self.formulas[sheet][coordinate].value
        return text(shown)

    def merged_anchor(self, sheet: str, coordinate: str) -> str:
        ws = self.formulas[sheet]
        column, row = split_coordinate(coordinate)
        number = column_number(column)
        for region in ws.merged_cells.ranges:
            if region.min_row <= row <= region.max_row and region.min_col <= number <= region.max_col:
                return get_column_letter(region.min_col) + str(region.min_row)
        return coordinate

    def merged_covers(self, sheet: str, anchor: str, row: int) -> bool:
        ws = self.formulas[sheet]
        column, anchor_row = split_coordinate(anchor)
        number = column_number(column)
        return any(region.min_col <= number <= region.max_col and region.min_row == anchor_row
                   and region.min_row <= row <= region.max_row for region in ws.merged_cells.ranges)

    def close(self):
        self.formulas.close()
        self.values.close()


def open_snapshot(snapshot) -> OpenedWorkbook:
    """Open the kernel's read-only snapshot, or its retained XLSX conversion for legacy XLS."""
    data = getattr(snapshot.content_view, 'editable_workbook', None)
    if data is None:
        if snapshot.media_type == XLS_MEDIA:
            raise ValueError('未取得历史XLS的共用转换副本，不能可靠读取或补写')
        data = Path(snapshot.snapshot_path).read_bytes()
    return OpenedWorkbook(snapshot.source_name, snapshot.sha256, data,
                          load_workbook(io.BytesIO(data), data_only=False, keep_links=True),
                          load_workbook(io.BytesIO(data), data_only=True, keep_links=True))


def used_cells(book: OpenedWorkbook, sheet: str):
    """Yield (row, column_letter, shown_text) for non-empty cells, in sheet order."""
    ws = book.formulas[sheet]
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell, MergedCell) or cell.value is None:
                continue
            shown = book.display(sheet, cell.coordinate)
            if shown.strip():
                yield cell.row, cell.column_letter, shown
