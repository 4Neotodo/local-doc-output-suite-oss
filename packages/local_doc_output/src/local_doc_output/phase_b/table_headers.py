"""受控表声明列索引；不识别原始资料，不推断业务别名或数据范围。"""
from __future__ import annotations

from dataclasses import dataclass
from typing import Mapping, Sequence


@dataclass(frozen=True)
class HeaderIssue:
    kind: str
    source: str
    sheet: str
    header: str
    columns: tuple[int, ...]
    location: str


@dataclass(frozen=True)
class HeaderIndex:
    # openpyxl 使用的一基列号；有歧义的名称不会进入索引。
    columns: Mapping[str, int]
    issues: tuple[HeaderIssue, ...]


def index_table_headers(worksheet, *, header_row: int, required: Sequence[str],
                        aliases: Mapping[str, str] | None = None, source: str = "",
                        data_rows: tuple[int, int] | None = None) -> HeaderIndex:
    """按包声明的准确表头映射；调用者按自身规格决定结构问题是否阻断。

    aliases 为实际列名到规范列名；不去空格、不模糊匹配。data_rows 必须由
    调用者明确给出，只有该区域与必要字段相交的合并才报告数据歧义。
    """
    if header_row < 1 or len(set(required)) != len(required):
        raise ValueError("表头行和必要列声明无效")
    if data_rows is not None and not (header_row < data_rows[0] <= data_rows[1]):
        raise ValueError("数据行范围必须位于表头之后")
    aliases = dict(aliases or {})
    if any(target not in required or (name in required and name != target)
           for name, target in aliases.items()):
        raise ValueError("别名必须对应声明的必要列，且不得覆盖其他规范列名")
    found: dict[str, list[int]] = {}
    for cell in worksheet[header_row]:
        name = cell.value
        if not isinstance(name, str) or not name:
            continue
        found.setdefault(aliases.get(name, name), []).append(cell.column)
    issues = []
    def issue(kind, name, columns, location):
        issues.append(HeaderIssue(kind, source, worksheet.title, name, tuple(columns), location))
    for name in required:
        if name not in found:
            issue("missing_header", name, (), str(header_row))
    for name, columns in found.items():
        if len(columns) > 1:
            issue("duplicate_header", name, columns, str(header_row))
    columns = {name: values[0] for name, values in found.items() if len(values) == 1}
    for merged in worksheet.merged_cells.ranges:
        relevant_rows = merged.min_row <= header_row <= merged.max_row or (
            data_rows is not None and merged.min_row <= data_rows[1] and merged.max_row >= data_rows[0])
        if not relevant_rows:
            continue
        for name in required:
            matches = [col for col in found.get(name, ()) if merged.min_col <= col <= merged.max_col]
            if matches:
                issue("merged_required_field", name, matches, str(merged))
                columns.pop(name, None)
    return HeaderIndex(columns, tuple(issues))
