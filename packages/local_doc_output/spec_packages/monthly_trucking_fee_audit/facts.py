"""事实块：把输入快照转成带位置的文本，并按位置回读（basis_rule_spec §2）。

位置引用（文件序号由程序在本次运行内分配）：

  表格单元格  F2!工作表!K9         区域  F2!工作表!K9:N12      整行  F2!工作表!9
  单元格批注  F2!工作表!K9#批注
  PDF 行      F5!第1页!3             该页文本的第 3 个非空行
  Word 段落   F6!段落!4              正文第 4 个非空段落
  Word 表格   F6!表格1!R2C3          第 1 个表格第 2 行第 3 格

工作表名可以含“!”，所以按第一个和最后一个“!”切分。

表格读取：xlsx 读输入快照，xls 读共用层受控转换出的 ``content_view.editable_workbook``
（INTERFACE_CHECK ①）。取文件里保存的值（公式取已保存结果，不重算），另记公式、
非常规数字格式、合并范围和批注。给模型的文本与回读用同一份读取结果，每行都带完整位置，
模型照抄位置即可，不需要自己拼文件序号和工作表名。PDF、Word 用共用层已抽出的文本。
空值、只有空白的单元格和空行不产生事实块。
"""
from __future__ import annotations

import io
import json
import re
from dataclasses import dataclass
from datetime import date, datetime, time
from decimal import Decimal
from typing import Iterable, Sequence

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils.cell import range_boundaries

XLSX_MEDIA_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
XLS_MEDIA_TYPE = "application/vnd.ms-excel"
PDF_MEDIA_TYPE = "application/pdf"
DOCX_MEDIA_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

COMMENT_SUFFIX = "#批注"
PLAIN_NUMBER_FORMATS = frozenset({"General", "0", "0.00", "#,##0", "#,##0.00", "@"})

_RANGE = re.compile(r"^[A-Z]{1,3}[1-9][0-9]*:[A-Z]{1,3}[1-9][0-9]*$")
_ROW = re.compile(r"^[1-9][0-9]*$")
_SPLIT_CELL = re.compile(r"^([A-Z]{1,3})([1-9][0-9]*)$")


@dataclass(frozen=True, slots=True)
class Ref:
    file_id: str
    area: str
    position: str
    comment: bool


@dataclass(frozen=True, slots=True)
class Fact:
    """一个非空事实块。value 为单元格保存的值或一段文本。"""

    ref: str
    value: object
    formula: str | None = None
    number_format: str | None = None
    merged_range: str | None = None


@dataclass(frozen=True, slots=True)
class FactFile:
    file_id: str
    material_id: str
    source_name: str
    media_type: str
    sha256: str
    kind: str  # workbook | pdf | word
    text: str
    facts: dict[str, Fact]
    images: tuple = ()
    error_code: str | None = None

    def rows(self) -> tuple[str, ...]:
        """表格中有非空单元格的行，按工作表、行号顺序，写作 ``F2!工作表!9``。"""
        seen: dict[str, None] = {}
        if self.kind != "workbook":
            return ()
        for ref in self.facts:
            parsed = parse_ref(ref)
            if not parsed.comment:
                seen.setdefault(f"{parsed.file_id}!{parsed.area}!{_SPLIT_CELL.match(parsed.position)[2]}")
        return tuple(seen)


def parse_ref(ref: str) -> Ref:
    if type(ref) is not str:
        raise ValueError(f"位置引用必须是字符串：{ref!r}")
    comment = ref.endswith(COMMENT_SUFFIX)
    body = ref[: -len(COMMENT_SUFFIX)] if comment else ref
    first, last = body.find("!"), body.rfind("!")
    if first <= 0 or last == first or last == len(body) - 1:
        raise ValueError(f"位置引用格式不对：{ref!r}")
    return Ref(body[:first], body[first + 1:last], body[last + 1:], comment)


def default_file_ids(count: int) -> tuple[str, ...]:
    return tuple(f"F{index}" for index in range(1, count + 1))


def build_fact_book(snapshots: Sequence, file_ids: Sequence[str] | None = None) -> "FactBook":
    """按给定顺序为每个 MaterialSnapshot 生成事实块；默认序号 F1、F2……"""
    ids = tuple(file_ids) if file_ids is not None else default_file_ids(len(snapshots))
    if len(ids) != len(snapshots) or len(set(ids)) != len(ids):
        raise ValueError("文件序号须与输入一一对应且不重复")
    return FactBook(build_fact_file(file_id, snapshot) for file_id, snapshot in zip(ids, snapshots))


def build_fact_file(file_id: str, snapshot) -> FactFile:
    view = snapshot.content_view
    header = f"文件 {file_id} {_quote(snapshot.source_name)}"
    common = dict(file_id=file_id, material_id=snapshot.material_id, source_name=snapshot.source_name,
                  media_type=snapshot.media_type, sha256=snapshot.sha256)
    if view.error_code is not None:
        return FactFile(**common, kind=_KINDS[snapshot.media_type], text=f"{header}\n无法读取 {view.error_code}",
                        facts={}, error_code=view.error_code)
    if snapshot.media_type == XLSX_MEDIA_TYPE:
        facts, lines, images = _workbook(file_id, snapshot.snapshot_path.read_bytes())
    elif snapshot.media_type == XLS_MEDIA_TYPE:
        facts, lines, images = _workbook(file_id, view.editable_workbook)
    elif snapshot.media_type == PDF_MEDIA_TYPE:
        facts, lines, images = _pdf(file_id, view.parts)
    elif snapshot.media_type == DOCX_MEDIA_TYPE:
        facts, lines, images = _word(file_id, view.parts)
    else:
        raise ValueError(f"本包不读取这种文件：{snapshot.media_type}")
    return FactFile(**common, kind=_KINDS[snapshot.media_type], text="\n".join([header, *lines]),
                    facts=facts, images=images)


_KINDS = {XLSX_MEDIA_TYPE: "workbook", XLS_MEDIA_TYPE: "workbook", PDF_MEDIA_TYPE: "pdf", DOCX_MEDIA_TYPE: "word"}


class FactBook:
    """本次运行全部事实块；按位置回读（AGENTS §14① 取值绑定、③ 完整性）。"""

    def __init__(self, files: Iterable[FactFile]):
        self.files = tuple(files)
        self._files = {item.file_id: item for item in self.files}
        self._row_index: dict[tuple[str, str, str], list[str]] = {}
        for item in self.files:
            for ref in item.facts:
                parsed = parse_ref(ref)
                if item.kind == "workbook" and not parsed.comment:
                    row = _SPLIT_CELL.match(parsed.position)[2]
                    self._row_index.setdefault((parsed.file_id, parsed.area, row), []).append(ref)

    def file(self, file_id: str) -> FactFile:
        return self._files[file_id]

    def fact(self, ref: str) -> Fact | None:
        """单个位置（单元格、批注、行、段落、表格格）的事实块；位置不存在或为空时为 None。"""
        try:
            parsed = parse_ref(ref)
        except ValueError:
            return None
        item = self._files.get(parsed.file_id)
        return None if item is None else item.facts.get(ref)

    def value(self, ref: str) -> object:
        fact = self.fact(ref)
        return None if fact is None else fact.value

    def number(self, ref: str) -> Decimal | None:
        """回读得到数值时返回十进制值，否则为 None（文本、日期、空位置都不算数值）。"""
        value = self.value(ref)
        if type(value) is bool or not isinstance(value, (int, float, Decimal)):
            return None
        return value if isinstance(value, Decimal) else Decimal(str(value))

    def covered(self, ref: str) -> tuple[str, ...]:
        """一个位置引用覆盖到的非空事实块。区域和整行展开为其中的单元格，不含批注。"""
        try:
            parsed = parse_ref(ref)
        except ValueError:
            return ()
        item = self._files.get(parsed.file_id)
        if item is None:
            return ()
        if item.kind == "workbook" and not parsed.comment:
            if _ROW.match(parsed.position):
                return tuple(self._row_index.get((parsed.file_id, parsed.area, parsed.position), ()))
            if _RANGE.match(parsed.position):
                min_col, min_row, max_col, max_row = range_boundaries(parsed.position)
                prefix = f"{parsed.file_id}!{parsed.area}!"
                found = []
                for row in range(min_row, max_row + 1):
                    for candidate in self._row_index.get((parsed.file_id, parsed.area, str(row)), ()):
                        column = _column_index(_SPLIT_CELL.match(candidate[len(prefix):])[1])
                        if min_col <= column <= max_col:
                            found.append(candidate)
                return tuple(found)
        return (ref,) if ref in item.facts else ()

    def exists(self, ref: str) -> bool:
        """位置存在且非空（basis_rule_spec §3.5、§4.3 的取值绑定）。"""
        return bool(self.covered(ref))


def _column_index(letters: str) -> int:
    index = 0
    for letter in letters:
        index = index * 26 + ord(letter) - 64
    return index


def _quote(text: str) -> str:
    return json.dumps(text, ensure_ascii=False)


def _blank(value: object) -> bool:
    return value is None or (isinstance(value, str) and not value.strip())


def _render(value: object) -> str:
    if isinstance(value, str):
        return _quote(value)
    if type(value) is bool:
        return "TRUE" if value else "FALSE"
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    return str(value)


def _workbook(file_id: str, data: bytes):
    values = load_workbook(io.BytesIO(data), data_only=True)
    formulas = load_workbook(io.BytesIO(data), data_only=False)
    facts: dict[str, Fact] = {}
    lines: list[str] = []
    try:
        for sheet in values.worksheets:
            formula_sheet = formulas[sheet.title]
            anchors = {str(item).split(":")[0]: str(item) for item in sheet.merged_cells.ranges}
            lines.append(f"工作表 {_quote(sheet.title)}")
            for row in sheet.iter_rows():
                for cell in row:
                    if isinstance(cell, MergedCell):
                        continue  # 合并区域内非左上角的格，值在左上角
                    ref = f"{file_id}!{sheet.title}!{cell.coordinate}"
                    value = cell.value
                    if not _blank(value):
                        source = formula_sheet[cell.coordinate]
                        formula = str(getattr(source.value, "text", source.value)) if source.data_type == "f" else None
                        number_format = (cell.number_format
                                         if type(value) is not bool and isinstance(value, (int, float))
                                         and cell.number_format not in PLAIN_NUMBER_FORMATS else None)
                        fact = Fact(ref, value, formula, number_format, anchors.get(cell.coordinate))
                        facts[ref] = fact
                        line = f"{ref}\t{_render(value)}"
                        if formula is not None:
                            line += f"\t公式 {formula}"
                        if number_format is not None:
                            line += f"\t格式 {_quote(number_format)}"
                        if fact.merged_range is not None:
                            line += f"\t合并 {fact.merged_range}"
                        lines.append(line)
                    if cell.comment is not None and not _blank(cell.comment.text):
                        comment_ref = ref + COMMENT_SUFFIX
                        facts[comment_ref] = Fact(comment_ref, cell.comment.text.strip())
                        lines.append(f"{comment_ref}\t{_quote(cell.comment.text.strip())}")
    finally:
        values.close()
        formulas.close()
    return facts, lines, ()


def _pdf(file_id: str, parts):
    facts: dict[str, Fact] = {}
    lines: list[str] = []
    images = []
    for part in parts:
        if part.binary is not None:
            images.append(part)
            lines.append(f"{file_id}!第{part.page_number}页 附图像")
            continue
        number = 0
        for raw in part.text.splitlines():
            text = raw.strip()
            if text:
                number += 1
                ref = f"{file_id}!第{part.page_number}页!{number}"
                facts[ref] = Fact(ref, text)
                lines.append(f"{ref}\t{text}")
    return facts, lines, tuple(images)


def _word(file_id: str, parts):
    facts: dict[str, Fact] = {}
    lines: list[str] = []
    images = []
    paragraphs = tables = 0
    for part in parts:
        if part.binary is not None:
            images.append(part)
            lines.append(f"{file_id} 附图像 {len(images)}")
        elif part.kind == "table":
            tables += 1
            for row_number, row in enumerate(part.text.split("\n"), start=1):
                for column_number, raw in enumerate(row.split("\t"), start=1):
                    text = raw.strip()
                    if text:
                        ref = f"{file_id}!表格{tables}!R{row_number}C{column_number}"
                        facts[ref] = Fact(ref, text)
                        lines.append(f"{ref}\t{text}")
        else:
            paragraphs += 1
            ref = f"{file_id}!段落!{paragraphs}"
            facts[ref] = Fact(ref, part.text)
            lines.append(f"{ref}\t{part.text}")
    return facts, lines, tuple(images)
