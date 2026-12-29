"""合并单元格展开视图（识别抽取路线 v1.1 第 6 节第 1 项）。

现有 Excel 序列化只在 MERGED_RANGES 里列出合并区域，模型要自己推断哪些行同属一组；
B901、F901 的错误都出在这里。展开视图为合并区域覆盖到的每个其他行补一条记录：

    B6<TAB>MERGED_FROM<TAB>B5<TAB><锚格原值>

意思是“B6 所在行属于以 B5 为左上格的合并区域，显示值就是 B5 的值”。原格坐标不变，
证据仍绑定锚格 B5。纯解析工作，不涉及业务判断。只在锚格非空时补记录；同一行只补
该区域最左一列的一条，横向合并在锚格所在行不重复补。

本函数作用于报关等包已去掉 SOURCE_ROW_* 框架行的紧凑内容，不改变
``workbook_cell_facts`` 读取的原始序列化；是否启用由规格包决定（默认不影响其他包）。
"""
from __future__ import annotations

import json
from dataclasses import dataclass

from openpyxl.utils.cell import get_column_letter, range_boundaries

from ..source_materials import validate_cell_coordinate

MERGED_FROM = "MERGED_FROM"
DEFAULT_VALUE_CHARS = 80


@dataclass(frozen=True, slots=True)
class MergedViewStats:
    ranges_expanded: int
    records_added: int
    characters_added: int

    def to_dict(self) -> dict[str, int]:
        return {"ranges_expanded": self.ranges_expanded, "records_added": self.records_added,
                "characters_added": self.characters_added}


def _short(value_text: str, limit: int) -> str:
    """锚格值原样（序列化文本），过长时截断并注明，模型引用仍须绑定锚格。"""
    if len(value_text) <= limit:
        return value_text
    try:
        decoded = json.loads(value_text)
    except (ValueError, TypeError):
        decoded = None
    if isinstance(decoded, str):
        return json.dumps(decoded[: max(8, limit - 12)] + "…（见锚格）", ensure_ascii=False)
    return value_text[:limit] + "…"


def expand_merged_cells(content: str, *, value_chars: int = DEFAULT_VALUE_CHARS) -> tuple[str, MergedViewStats]:
    """在紧凑工作簿内容中补“继承自锚格”的记录；返回 (新内容, 统计)。"""
    lines = content.splitlines()
    if any(line.startswith("SOURCE_ROW_TOKEN ") for line in lines):
        raise ValueError("expand_merged_cells requires compact content without SOURCE_ROW framing")
    output: list[str] = []
    ranges_expanded = records = added_chars = 0
    index = 0
    while index < len(lines):
        line = lines[index]
        output.append(line)
        index += 1
        if line != "MERGED_RANGES_BEGIN":
            continue
        merged: list[str] = []
        while index < len(lines) and lines[index] != "MERGED_RANGES_END":
            merged.append(lines[index])
            output.append(lines[index])
            index += 1
        # 复制到 NON_EMPTY_CELLS_BEGIN 之前的元数据行。
        while index < len(lines) and lines[index] != "NON_EMPTY_CELLS_BEGIN":
            output.append(lines[index])
            index += 1
        if index >= len(lines):
            break
        output.append(lines[index])  # NON_EMPTY_CELLS_BEGIN
        index += 1
        cell_lines: list[tuple[int, int, str]] = []
        values: dict[str, str] = {}
        tail: list[str] = []
        while index < len(lines) and lines[index] != "NON_EMPTY_CELLS_END":
            current = lines[index]
            index += 1
            if "\t" not in current:
                tail.append(current)
                continue
            parts = current.split("\t")
            row, column = validate_cell_coordinate(parts[0])
            cell_lines.append((row, column, current))
            # 公式格取缓存值；其他取序列化值文本。
            values[parts[0]] = parts[4] if len(parts) >= 5 and parts[3].startswith("CACHED_") else parts[2]
        present = {(r, c) for r, c, _ in cell_lines}
        additions: list[tuple[int, int, str]] = []
        for cell_range in merged:
            if ":" not in cell_range:
                continue
            left, top, right, bottom = range_boundaries(cell_range)
            anchor = f"{get_column_letter(left)}{top}"
            if anchor not in values or bottom == top:
                continue
            expanded = False
            for row in range(top + 1, bottom + 1):
                if any((row, c) in present for c in range(left, right + 1)):
                    continue  # 子格自身有值：不覆盖原件事实
                record = f"{get_column_letter(left)}{row}\t{MERGED_FROM}\t{anchor}\t{_short(values[anchor], value_chars)}"
                additions.append((row, left, record))
                expanded = True
                records += 1
                added_chars += len(record) + 1
            ranges_expanded += expanded
        merged_lines = sorted(cell_lines + additions, key=lambda item: (item[0], item[1]))
        output.extend(text for _, _, text in merged_lines)
        output.extend(tail)
        if index < len(lines):
            output.append(lines[index])  # NON_EMPTY_CELLS_END
            index += 1
    return "\n".join(output), MergedViewStats(ranges_expanded, records, added_chars)


MERGED_VIEW_PROMPT_NOTE = (
    "MERGED_FROM记录：形如“B6\tMERGED_FROM\tB5\t值”，表示B6所在行属于以B5为左上格的纵向合并区域，"
    "该行显示的就是B5的值（程序已展开，不必自己推断哪些行同属一组）。引用这类值时ref绑定锚格B5，"
    "不要引用空的子格；同一合并区域管着的每一行都按它判断。"
)


def merged_anchor_map(worksheet) -> dict[tuple[int, int], tuple[int, int]]:
    """openpyxl 工作表：子格 (行, 列) → 锚格 (行, 列)。只含非左上格。"""
    result: dict[tuple[int, int], tuple[int, int]] = {}
    for cell_range in worksheet.merged_cells.ranges:
        for row in range(cell_range.min_row, cell_range.max_row + 1):
            for column in range(cell_range.min_col, cell_range.max_col + 1):
                if (row, column) != (cell_range.min_row, cell_range.min_col):
                    result[(row, column)] = (cell_range.min_row, cell_range.min_col)
    return result
