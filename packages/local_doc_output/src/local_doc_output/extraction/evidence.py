"""格式无关的证据与回读核对合同（识别抽取路线 v1.1 第 6 节第 7 项）。

证据统一记为“资料＋位置＋原文”。位置按输入格式取：

- Excel：工作表＋单元格（可多格）；
- Word：段落（正文、页眉、页脚）或表格的表/行/列；
- PDF：页＋区域（可带坐标框）；
- 图片（含扫描件、手机拍照、Word 嵌入图片）：页或帧＋区域（可带坐标框）；
- 邮件：邮件头某项、正文，或第几个附件（附件内部再嵌一条按其自身格式的证据）。

程序按格式回读核对，结果只有三种：已核对（VERIFIED）、不一致（MISMATCH）、
无法回读（UNVERIFIABLE）。无法回读的值可以采用，但关键字段只能标为待复核，
不能标为通过（治理 v0.7 第 15 节）。本模块只做结构和原文核对，不判断业务含义。
"""
from __future__ import annotations

import email
import email.policy
import io
import re
import unicodedata
from dataclasses import dataclass, field
from enum import Enum
from typing import Mapping, Protocol, Union


class InputFormat(str, Enum):
    EXCEL = "excel"
    WORD = "word"
    PDF = "pdf"
    IMAGE = "image"
    EMAIL = "email"


class ReadbackStatus(str, Enum):
    VERIFIED = "verified"
    MISMATCH = "mismatch"
    UNVERIFIABLE = "unverifiable"


_CELL = re.compile(r"\$?[A-Z]{1,3}\$?[1-9][0-9]*")
_WORD_PARTS = frozenset({"body", "header", "footer"})
_EMAIL_PARTS = frozenset({"header", "body", "attachment"})


def _positive(value: object, name: str) -> int:
    if type(value) is not int or value < 1:
        raise ValueError(f"{name} must be a positive integer")
    return value


@dataclass(frozen=True, slots=True)
class ExcelCellLocation:
    sheet: str
    cells: tuple[str, ...]

    def __post_init__(self) -> None:
        if type(self.sheet) is not str or not self.sheet:
            raise ValueError("sheet is required")
        if type(self.cells) is not tuple or not self.cells or not all(
                type(c) is str and _CELL.fullmatch(c) for c in self.cells):
            raise ValueError("cells must be a non-empty tuple of A1 coordinates")

    def describe(self) -> str:
        return f"{self.sheet}!{','.join(self.cells)}"


@dataclass(frozen=True, slots=True)
class WordParagraphLocation:
    paragraph: int
    part: str = "body"
    section: int = 1

    def __post_init__(self) -> None:
        _positive(self.paragraph, "paragraph")
        _positive(self.section, "section")
        if self.part not in _WORD_PARTS:
            raise ValueError("part must be body, header or footer")

    def describe(self) -> str:
        names = {"header": "页眉", "footer": "页脚"}
        prefix = "" if self.part == "body" else "第" + str(self.section) + "节" + names[self.part] + "/"
        return f"{prefix}第{self.paragraph}段"


@dataclass(frozen=True, slots=True)
class WordTableCellLocation:
    table: int
    row: int
    column: int
    part: str = "body"
    section: int = 1

    def __post_init__(self) -> None:
        for name in ("table", "row", "column", "section"):
            _positive(getattr(self, name), name)
        if self.part not in _WORD_PARTS:
            raise ValueError("part must be body, header or footer")

    def describe(self) -> str:
        return f"表{self.table}/第{self.row}行/第{self.column}列"


@dataclass(frozen=True, slots=True)
class PageRegionLocation:
    """PDF 页或图片帧上的区域；bbox 为 (x0, y0, x1, y1)，单位由解析器约定。"""

    page: int
    region: str | None = None
    bbox: tuple[float, float, float, float] | None = None

    def __post_init__(self) -> None:
        _positive(self.page, "page")
        if self.region is not None and type(self.region) is not str:
            raise ValueError("region must be text")
        if self.bbox is not None and (type(self.bbox) is not tuple or len(self.bbox) != 4
                or not all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in self.bbox)):
            raise ValueError("bbox must be four numbers")

    def describe(self) -> str:
        return f"第{self.page}页" + (f" / {self.region}" if self.region else "")


@dataclass(frozen=True, slots=True)
class EmailPartLocation:
    """邮件头某项、正文或第几个附件；附件内的位置由 inner 证据按其格式表达。"""

    part: str
    header: str | None = None
    attachment_index: int | None = None
    inner: "Evidence | None" = None

    def __post_init__(self) -> None:
        if self.part not in _EMAIL_PARTS:
            raise ValueError("part must be header, body or attachment")
        if self.part == "header" and (type(self.header) is not str or not self.header):
            raise ValueError("header part needs a header name")
        if self.part == "attachment":
            _positive(self.attachment_index, "attachment_index")
        elif self.attachment_index is not None or self.inner is not None:
            raise ValueError("only an attachment part has an index or inner evidence")

    def describe(self) -> str:
        if self.part == "header":
            return f"邮件头 {self.header}"
        if self.part == "body":
            return "邮件正文"
        inner = f" / {self.inner.location.describe()}" if self.inner is not None else ""
        return f"附件{self.attachment_index}{inner}"


Location = Union[ExcelCellLocation, WordParagraphLocation, WordTableCellLocation, PageRegionLocation, EmailPartLocation]

_ALLOWED_LOCATIONS: dict[InputFormat, tuple[type, ...]] = {
    InputFormat.EXCEL: (ExcelCellLocation,),
    InputFormat.WORD: (WordParagraphLocation, WordTableCellLocation),
    InputFormat.PDF: (PageRegionLocation,),
    InputFormat.IMAGE: (PageRegionLocation,),
    InputFormat.EMAIL: (EmailPartLocation,),
}


@dataclass(frozen=True, slots=True)
class Evidence:
    """资料＋位置＋原文。text 为模型选取或程序回读的原文。"""

    source_name: str
    format: InputFormat
    location: Location
    text: str
    sha256: str | None = None
    material_id: str | None = None

    def __post_init__(self) -> None:
        if type(self.source_name) is not str or not self.source_name:
            raise ValueError("source_name is required")
        if not isinstance(self.format, InputFormat):
            raise ValueError("format must be an InputFormat")
        if not isinstance(self.location, _ALLOWED_LOCATIONS[self.format]):
            raise ValueError(f"{type(self.location).__name__} is not a location for {self.format.value}")
        if type(self.text) is not str:
            raise ValueError("text must be a string")

    def describe(self) -> str:
        return f"{self.source_name} / {self.location.describe()}"

    def to_dict(self) -> dict[str, object]:
        return {"source_name": self.source_name, "format": self.format.value,
                "location": location_to_dict(self.location), "text": self.text,
                **({"sha256": self.sha256} if self.sha256 else {}),
                **({"material_id": self.material_id} if self.material_id else {})}

    @classmethod
    def from_dict(cls, value: Mapping[str, object]) -> "Evidence":
        return cls(str(value["source_name"]), InputFormat(value["format"]), location_from_dict(value["location"]),
                   str(value["text"]), value.get("sha256"), value.get("material_id"))


def location_to_dict(location: Location) -> dict[str, object]:
    if isinstance(location, ExcelCellLocation):
        return {"kind": "excel_cells", "sheet": location.sheet, "cells": list(location.cells)}
    if isinstance(location, WordParagraphLocation):
        return {"kind": "word_paragraph", "paragraph": location.paragraph, "part": location.part, "section": location.section}
    if isinstance(location, WordTableCellLocation):
        return {"kind": "word_table_cell", "table": location.table, "row": location.row, "column": location.column,
                "part": location.part, "section": location.section}
    if isinstance(location, PageRegionLocation):
        return {"kind": "page_region", "page": location.page, "region": location.region,
                "bbox": list(location.bbox) if location.bbox else None}
    if isinstance(location, EmailPartLocation):
        return {"kind": "email_part", "part": location.part, "header": location.header,
                "attachment_index": location.attachment_index,
                "inner": location.inner.to_dict() if location.inner is not None else None}
    raise TypeError("unknown location")


def location_from_dict(value: object) -> Location:
    if not isinstance(value, Mapping):
        raise ValueError("location must be an object")
    kind = value.get("kind")
    if kind == "excel_cells":
        return ExcelCellLocation(value["sheet"], tuple(value["cells"]))
    if kind == "word_paragraph":
        return WordParagraphLocation(value["paragraph"], value.get("part", "body"), value.get("section", 1))
    if kind == "word_table_cell":
        return WordTableCellLocation(value["table"], value["row"], value["column"], value.get("part", "body"), value.get("section", 1))
    if kind == "page_region":
        bbox = value.get("bbox")
        return PageRegionLocation(value["page"], value.get("region"), tuple(bbox) if bbox else None)
    if kind == "email_part":
        inner = value.get("inner")
        return EmailPartLocation(value["part"], value.get("header"), value.get("attachment_index"),
                                 Evidence.from_dict(inner) if inner else None)
    raise ValueError("unknown location kind")


@dataclass(frozen=True, slots=True)
class ReadbackResult:
    status: ReadbackStatus
    reason: str
    observed: str | None = None

    @property
    def verified(self) -> bool:
        return self.status is ReadbackStatus.VERIFIED


def normalize_text(value: object) -> str:
    """回读比较口径：NFKC、忽略大小写和空白。不做同义或翻译。"""
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", "" if value is None else str(value))).casefold()


def _contains(observed: str, claimed: str) -> bool:
    wanted = normalize_text(claimed)
    return bool(wanted) and wanted in normalize_text(observed)


class ReadbackSource(Protocol):
    format: InputFormat

    def read(self, location: Location) -> str | None:
        """返回位置处的原文；无法读取（位置不存在或该格式无文字层）返回 None。"""


def verify(evidence: Evidence, source: ReadbackSource | None) -> ReadbackResult:
    """按格式回读核对一条证据。没有回读源一律 UNVERIFIABLE，不猜测通过。"""
    if source is None:
        return ReadbackResult(ReadbackStatus.UNVERIFIABLE, "no_readback_source")
    if source.format is not evidence.format:
        return ReadbackResult(ReadbackStatus.UNVERIFIABLE, "readback_format_mismatch")
    location = evidence.location
    if isinstance(location, EmailPartLocation) and location.part == "attachment":
        if location.inner is None:
            return ReadbackResult(ReadbackStatus.UNVERIFIABLE, "attachment_without_inner_location")
        inner_source = getattr(source, "attachment_source", lambda index: None)(location.attachment_index)
        return verify(location.inner, inner_source)
    observed = source.read(location)
    if observed is None:
        return ReadbackResult(ReadbackStatus.UNVERIFIABLE, "location_has_no_readable_text")
    if not normalize_text(evidence.text):
        return ReadbackResult(ReadbackStatus.MISMATCH, "empty_claimed_text", observed)
    if _contains(observed, evidence.text):
        return ReadbackResult(ReadbackStatus.VERIFIED, "text_found_at_location", observed)
    return ReadbackResult(ReadbackStatus.MISMATCH, "text_not_found_at_location", observed)


# ---------------------------------------------------------------- 各格式回读源


@dataclass
class ExcelReadback:
    """openpyxl 工作簿回读；合并区域非左上格读其锚格的值。"""

    workbook: object
    format: InputFormat = InputFormat.EXCEL

    def read(self, location: Location) -> str | None:
        if not isinstance(location, ExcelCellLocation) or location.sheet not in self.workbook.sheetnames:
            return None
        ws = self.workbook[location.sheet]
        texts = []
        for coordinate in location.cells:
            cell = ws[coordinate.replace("$", "")]
            for merged in ws.merged_cells.ranges:
                if cell.coordinate in merged:
                    cell = ws.cell(merged.min_row, merged.min_col)
                    break
            if cell.value is not None:
                texts.append(str(cell.value))
        return "\n".join(texts)


@dataclass
class WordReadback:
    """Word 段落与表格单元格回读。键为 (part, section, 段号) 和 (part, section, 表, 行, 列)。"""

    paragraphs: Mapping[tuple[str, int, int], str]
    cells: Mapping[tuple[str, int, int, int, int], str]
    format: InputFormat = InputFormat.WORD

    def read(self, location: Location) -> str | None:
        if isinstance(location, WordParagraphLocation):
            return self.paragraphs.get((location.part, location.section, location.paragraph))
        if isinstance(location, WordTableCellLocation):
            return self.cells.get((location.part, location.section, location.table, location.row, location.column))
        return None

    @classmethod
    def from_docx(cls, data: bytes) -> "WordReadback":
        """python-docx 读取正文与各节页眉页脚。纵向合并的子格读到锚格同一文字。"""
        import docx  # 已是仓库依赖（phase_b.materials 使用）

        document = docx.Document(io.BytesIO(data))
        paragraphs: dict[tuple[str, int, int], str] = {}
        cells: dict[tuple[str, int, int, int, int], str] = {}

        def collect(part: str, section: int, container) -> None:
            for index, paragraph in enumerate(container.paragraphs, start=1):
                paragraphs[(part, section, index)] = paragraph.text
            for t_index, table in enumerate(container.tables, start=1):
                for r_index, row in enumerate(table.rows, start=1):
                    for c_index, cell in enumerate(row.cells, start=1):
                        cells[(part, section, t_index, r_index, c_index)] = cell.text

        collect("body", 1, document)
        for s_index, section in enumerate(document.sections, start=1):
            collect("header", s_index, section.header)
            collect("footer", s_index, section.footer)
        return cls(paragraphs, cells)


@dataclass
class PageTextReadback:
    """PDF 文字层或图片 OCR 文字的页级回读。

    当前只核对“原文出现在所指页”。区域坐标在 P3 接入带坐标的解析器后收紧；
    没有文字层（扫描件、图片且未做 OCR）的页返回 None，即无法回读。
    """

    page_texts: Mapping[int, str]
    format: InputFormat = InputFormat.PDF

    def read(self, location: Location) -> str | None:
        if not isinstance(location, PageRegionLocation):
            return None
        text = self.page_texts.get(location.page)
        return text if text and text.strip() else None


@dataclass
class EmailReadback:
    headers: Mapping[str, str]
    body: str
    attachments: Mapping[int, ReadbackSource] = field(default_factory=dict)
    format: InputFormat = InputFormat.EMAIL

    def read(self, location: Location) -> str | None:
        if not isinstance(location, EmailPartLocation):
            return None
        if location.part == "header":
            return next((v for k, v in self.headers.items() if k.casefold() == location.header.casefold()), None)
        if location.part == "body":
            return self.body or None
        return None

    def attachment_source(self, index: int) -> ReadbackSource | None:
        return self.attachments.get(index)

    @classmethod
    def from_eml(cls, data: bytes, attachment_sources: Mapping[int, ReadbackSource] | None = None) -> "EmailReadback":
        message = email.message_from_bytes(data, policy=email.policy.default)
        headers = {k: str(v) for k, v in message.items()}
        body_part = message.get_body(preferencelist=("plain", "html"))
        body = body_part.get_content() if body_part is not None else ""
        return cls(headers, body, dict(attachment_sources or {}))
