"""完整性守卫（识别抽取路线 v1.1 第 6 节第 2 项；治理 v0.7 第 15 节“成套完整性”）。

两级守卫，都只做检测，不替模型决定语义：

- 行级：0 条业务记录、明显少于解析出的数据行、输出 token 远低于历史下限、被截断；
  以及业务记录所在区段内有非空原件行既未列为任何类别的行（漏行）。
- 格级：同一业务记录行（含合并单元格展开后继承的格）中，每个非空原格要么被某个字段
  引用，要么由模型声明“与本次输出无关”并给出理由。程序只列出未覆盖的格（按列归并，
  同一列多行是一项决定），交模型定向重判。

真实触发例：报关 108 一次识别出 0 条货物（行级）；R9 中 E901 两轮都漏了 48 条型号、
105 漏了料厚和表面处理（格级，行级守卫发现不了）。
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Iterable, Mapping, Sequence

from openpyxl.utils.cell import column_index_from_string, coordinate_from_string, get_column_letter

ROW_ZERO = "ZERO_RECORDS"
ROW_FEWER = "FEWER_THAN_PARSED_ROWS"
ROW_OUTPUT_LOW = "OUTPUT_BELOW_HISTORY_FLOOR"
ROW_TRUNCATED = "OUTPUT_TRUNCATED"
ROW_UNLISTED = "UNLISTED_ROWS_IN_RECORD_BAND"
CELL_UNCOVERED = "CELL_NOT_COVERED"


@dataclass(frozen=True, slots=True)
class Gap:
    level: str  # 'row' | 'cell'
    code: str
    scope: Mapping[str, object]
    message: str
    user_text: str

    def to_dict(self) -> dict[str, object]:
        return {"level": self.level, "code": self.code, "scope": dict(self.scope),
                "message": self.message, "user_text": self.user_text}


def row_level_gaps(*, extracted_records: int, parsed_rows: int | None = None, min_ratio: float = 0.5,
                   truncated: bool = False, output_tokens: int | None = None,
                   output_token_floor: int | None = None, floor_ratio: float = 0.5,
                   scope: Mapping[str, object] | None = None, label: str = "业务记录") -> list[Gap]:
    """行级守卫。parsed_rows 为解析层统计的候选数据行数；为 None 时不做比例判断。"""
    scope = dict(scope or {})
    gaps: list[Gap] = []
    if truncated:
        gaps.append(Gap("row", ROW_TRUNCATED, scope, "上次回答被截断，未完整返回", "识别输出被截断"))
    if extracted_records == 0:
        gaps.append(Gap("row", ROW_ZERO, scope, f"没有识别出任何{label}", f"未识别出{label}"))
    elif parsed_rows and extracted_records < parsed_rows * min_ratio:
        gaps.append(Gap("row", ROW_FEWER, {**scope, "parsed_rows": parsed_rows, "extracted": extracted_records},
                        f"只识别出{extracted_records}条{label}，原件解析出{parsed_rows}个数据行",
                        f"识别出的{label}明显少于原件数据行"))
    if output_tokens is not None and output_token_floor and output_tokens < output_token_floor * floor_ratio:
        gaps.append(Gap("row", ROW_OUTPUT_LOW, {**scope, "output_tokens": output_tokens, "floor": output_token_floor},
                        "本次输出量远低于该资料的历史下限，可能有遗漏", "识别输出量异常偏低"))
    return gaps


def unlisted_rows_in_band(*, record_rows: Iterable[int], listed_rows: Iterable[int],
                          non_empty_rows: Iterable[int]) -> list[int]:
    """业务记录区段（首条到末条记录之间）内的非空行，既不是记录也未被列为其他类别。"""
    records = sorted(set(record_rows))
    if not records:
        return []
    listed = set(listed_rows) | set(records)
    return sorted(r for r in set(non_empty_rows) if records[0] < r < records[-1] and r not in listed)


@dataclass(frozen=True, slots=True)
class SourceCell:
    """一行中的一个非空原格；inherited_from 为合并区域锚格（自身为锚格时为 None）。"""

    coordinate: str
    text: str
    inherited_from: str | None = None

    @property
    def anchor(self) -> str:
        return self.inherited_from or self.coordinate

    @property
    def column(self) -> str:
        return coordinate_from_string(self.coordinate)[0]


def worksheet_row_cells(worksheet, row: int, anchor_map: Mapping[tuple[int, int], tuple[int, int]] | None = None,
                        *, max_text: int = 60) -> list[SourceCell]:
    """读取 openpyxl 工作表某行的非空原格，含合并区域继承的格（取锚格值）。"""
    from .merged_view import merged_anchor_map

    anchor_map = merged_anchor_map(worksheet) if anchor_map is None else anchor_map
    existing = getattr(worksheet, "_cells", None)

    def read(r: int, c: int):
        # 只读已存在的格：ws.cell() 会为空位新建格，表格格式铺到 XFD 时每行要建上万个。
        if existing is not None:
            cell = existing.get((r, c))
            return None if cell is None else cell.value
        return worksheet.cell(r, c).value

    if existing is not None:
        columns = sorted({c for (r, c) in existing if r == row} | {c for (r, c) in anchor_map if r == row})
    else:
        columns = range(1, (worksheet.max_column or 0) + 1)
    cells: list[SourceCell] = []
    seen_anchor: set[tuple[int, int]] = set()
    for column in columns:
        anchor = anchor_map.get((row, column))
        if anchor is not None:
            if anchor in seen_anchor:
                continue  # 同一合并区域在本行只算一格
            seen_anchor.add(anchor)
            value = read(*anchor)
            inherited = f"{get_column_letter(anchor[1])}{anchor[0]}"
            if anchor[0] == row:
                # 横向合并的锚格就在本行：本行已有该锚格（下面按锚格本身处理）。
                continue
        else:
            value = read(row, column)
            inherited = None
            if (row, column) in seen_anchor:
                continue
            seen_anchor.add((row, column))
        if value is None or not str(value).strip():
            continue
        text = re.sub(r"\s+", " ", str(value)).strip()
        cells.append(SourceCell(f"{get_column_letter(column)}{row}", text[:max_text], inherited))
    return cells


@dataclass
class CoverageDeclarations:
    """模型声明“与本次输出无关”的列与格（须附理由）。"""

    columns: dict[tuple[str, str], str] = field(default_factory=dict)  # (sheet, 列字母) → 理由
    cells: dict[tuple[str, str], str] = field(default_factory=dict)  # (sheet, 坐标) → 理由
    rejected: list[dict[str, object]] = field(default_factory=list)

    def covers(self, sheet: str, cell: SourceCell) -> bool:
        return ((sheet, cell.column) in self.columns or (sheet, cell.coordinate) in self.cells
                or (sheet, cell.anchor) in self.cells)

    def to_dict(self) -> dict[str, object]:
        return {"columns": [{"sheet": s, "column": c, "reason": r} for (s, c), r in sorted(self.columns.items())],
                "cells": [{"sheet": s, "cell": c, "reason": r} for (s, c), r in sorted(self.cells.items())],
                "rejected": list(self.rejected)}


_COLUMN = re.compile(r"[A-Z]{1,3}")
_CELL = re.compile(r"[A-Z]{1,3}[1-9][0-9]*")


def parse_coverage_declarations(items: object, default_sheet: str | None,
                                into: CoverageDeclarations | None = None) -> CoverageDeclarations:
    """解析 [{"sheet":..,"columns":[..]|"cells":[..],"reason":..}]；缺理由或坐标无效的不采用。"""
    result = into if into is not None else CoverageDeclarations()
    for index, item in enumerate(items if isinstance(items, list) else []):
        if not isinstance(item, dict):
            result.rejected.append({"index": index, "reason": "not_object"})
            continue
        sheet = item.get("sheet", default_sheet)
        reason = item.get("reason")
        if not isinstance(sheet, str) or not sheet or not isinstance(reason, str) or not reason.strip():
            result.rejected.append({"index": index, "reason": "sheet_and_reason_required"})
            continue
        columns = item.get("columns", [])
        cells = item.get("cells", [])
        if not isinstance(columns, list) or not isinstance(cells, list) or not (columns or cells):
            result.rejected.append({"index": index, "reason": "columns_or_cells_required"})
            continue
        for column in columns:
            if isinstance(column, int) and column >= 1:
                column = get_column_letter(column)
            if isinstance(column, str) and _COLUMN.fullmatch(column.strip().upper()):
                result.columns[(sheet, column.strip().upper())] = reason.strip()
            else:
                result.rejected.append({"index": index, "reason": "invalid_column"})
        for cell in cells:
            if isinstance(cell, str) and _CELL.fullmatch(cell.replace("$", "").strip().upper()):
                result.cells[(sheet, cell.replace("$", "").strip().upper())] = reason.strip()
            else:
                result.rejected.append({"index": index, "reason": "invalid_cell"})
    return result


@dataclass(frozen=True, slots=True)
class ColumnGap:
    """同一文档同一列在若干业务记录行上未被引用、也未声明无关。"""

    document: str
    sheet: str
    column: str
    rows: tuple[int, ...]
    samples: tuple[str, ...]
    header: str = ""
    inherited: bool = False

    def to_gap(self, *, location: str = "") -> Gap:
        rows = list(self.rows)
        sample = "、".join(self.samples)
        header = f"（表头附近：{self.header}）" if self.header else ""
        return Gap("cell", CELL_UNCOVERED,
                   {"document": self.document, "sheet": self.sheet, "column": self.column, "rows": rows},
                   f"{self.sheet}表{self.column}列{header}在{len(rows)}条记录行有非空原格，既没有被任何字段引用，"
                   f"也没有声明与本次输出无关；示例值：{sample}",
                   f"{location or self.sheet} {self.column}列（{len(rows)}行，如：{sample}）未写入任何字段，请核对是否漏写规格、型号等文字")


def uncovered_by_column(*, document: str, sheet: str, rows: Mapping[int, Sequence[SourceCell]],
                        referenced: Mapping[int, set[str]], declarations: CoverageDeclarations,
                        shared_referenced: set[str] = frozenset(), header_of=None, max_samples: int = 3) -> list[ColumnGap]:
    """按列归并未覆盖格。referenced[行] 为该行字段（含解释证据、包装组）引用的坐标集合；
    shared_referenced 为文档级字段引用的坐标（例如表头共有规格），对所有行都算覆盖。"""
    per_column: dict[str, list[tuple[int, SourceCell]]] = {}
    for row, cells in sorted(rows.items()):
        mine = referenced.get(row, set()) | set(shared_referenced)
        for cell in cells:
            if cell.coordinate in mine or cell.anchor in mine or declarations.covers(sheet, cell):
                continue
            per_column.setdefault(cell.column, []).append((row, cell))
    result = []
    for column, found in sorted(per_column.items(), key=lambda item: column_index_from_string(item[0])):
        samples = tuple(dict.fromkeys(cell.text for _, cell in found))[:max_samples]
        result.append(ColumnGap(document, sheet, column, tuple(r for r, _ in found), samples,
                                header_of(column) if header_of else "", any(c.inherited_from for _, c in found)))
    return result


def header_text_above(worksheet, column: str, first_record_row: int, *, rows: int = 4, max_text: int = 40,
                      anchor_map: Mapping[tuple[int, int], tuple[int, int]] | None = None) -> str:
    """记录区段上方最近几行该列的非空文字（横向合并的表头取其锚格），只作定位提示，不作字段判断。"""
    index = column_index_from_string(column)
    texts = []
    existing = getattr(worksheet, "_cells", None)
    for row in range(max(1, first_record_row - rows), first_record_row):
        position = (anchor_map or {}).get((row, index)) or (row, index)
        if existing is not None:
            cell = existing.get(position)
            value = None if cell is None else cell.value
        else:
            value = worksheet.cell(*position).value
        if value is not None and str(value).strip():
            text = re.sub(r"\s+", " ", str(value)).strip()
            if text not in texts:
                texts.append(text)
    return " / ".join(texts)[:max_text]
