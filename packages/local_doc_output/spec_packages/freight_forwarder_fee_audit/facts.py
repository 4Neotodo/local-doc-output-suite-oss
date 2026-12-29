"""源实现：对应通用模块。

事实块：将各类输入快照转为带精确位置的文本，并支持按位置回读与指纹比对。

位置引用格式（按第一个和最后一个 ``!`` 切分，兼容工作表名内含 ``!``）：
  - 表格单元格：``F1!工作表!C7``
  - 表格区域：  ``F1!工作表!A5:H12``
  - 表格整行：  ``F1!工作表!12``
  - 单元格批注：``F1!工作表!C7#批注``
  - PDF 文本行：``F2!第1页!3``（该页第 3 个非空行）
  - PDF 扫描页：``F2!第1页!图像``（该页无文本仅含渲染图时的定位锚点）
  - Word 段落： ``F3!段落!4``
  - Word 表格： ``F3!表格1!R2C3``
  - 纯图片：    ``F4!图片!1``

关键安全与性能保障：
1. 严禁调用 ``sheet.iter_rows()``：统一按稀疏 ``sheet._cells`` 排序遍历，规避超大空样式维度
   （如 ``XFD1046029``）导致的内存爆炸或卡死。
2. 自动跳过隐藏表 ``_机器数据``，避免用户将 AI 整理稿放回“用户维护”时把机器数据送给模型。
3. 通用敏感凭据脱敏守卫：自动识别并隐去与货代业务无关的登录账号/密码文本，不按表名硬编码。
4. ``FactFile.text_fingerprint()`` 计算去除了文件序号与文件名、归一化空白后的正文 SHA256，
   用于可靠识别字节不同但正文相同的异名副本。
"""

from __future__ import annotations

import hashlib
import io
import json
import re
from dataclasses import dataclass
from datetime import date, datetime, time
from decimal import Decimal, InvalidOperation
from typing import Iterable, Sequence

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils.cell import get_column_letter, range_boundaries

XLSX_MEDIA_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
XLS_MEDIA_TYPE = "application/vnd.ms-excel"
PDF_MEDIA_TYPE = "application/pdf"
DOCX_MEDIA_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
DOC_MEDIA_TYPE = "application/msword"
PNG_MEDIA_TYPE = "image/png"
JPEG_MEDIA_TYPE = "image/jpeg"

MACHINE_SHEET = "_机器数据"
COMMENT_SUFFIX = "#批注"
REDACTED_CREDENTIAL = "[已隐去无关凭据]"

PLAIN_NUMBER_FORMATS = frozenset({"General", "0", "0.00", "#,##0", "#,##0.00", "@"})

_KINDS = {
    XLSX_MEDIA_TYPE: "workbook",
    XLS_MEDIA_TYPE: "workbook",
    PDF_MEDIA_TYPE: "pdf",
    DOCX_MEDIA_TYPE: "word",
    DOC_MEDIA_TYPE: "word",
    PNG_MEDIA_TYPE: "image",
    JPEG_MEDIA_TYPE: "image",
}

_RANGE = re.compile(r"^[A-Z]{1,3}[1-9][0-9]*:[A-Z]{1,3}[1-9][0-9]*$")
_ROW = re.compile(r"^[1-9][0-9]*$")
_SPLIT_CELL = re.compile(r"^([A-Z]{1,3})([1-9][0-9]*)$")
_NUMERIC_TEXT = re.compile(r"^[+-]?(?:\d+(?:\.\d+)?|\.\d+)$")
_WHITESPACE_RUN = re.compile(r"[\s\u00a0\u3000\u200b\ufeff]+")

# 通用登录凭据检测（不针对特定表名、文件名或系统名硬编码）
_PASSWORD_TOKEN_RE = re.compile(
    r"(?:密码|口令|\bpassword\b|\bpasswd\b|\bpasscode\b|\bpwd\b)",
    re.IGNORECASE,
)
_ACCOUNT_CONTEXT_RE = re.compile(
    r"(?:用户名|用户名称|账号|帐号|登录名|登陆名|登录|登陆|网址|网站|后台|系统|\busername\b|\buser\s*name\b|\blogin\b|\baccount\b|https?://)",
    re.IGNORECASE,
)
_EXPLICIT_PASSWORD_ASSIGN_RE = re.compile(
    r"(?:登录|登陆|查询|系统|网站|后台)?(?:密码|口令|\bpassword\b|\bpasswd\b|\bpasscode\b|\bpwd\b)\s*[:：=]\s*\S+",
    re.IGNORECASE,
)
_PASSWORD_LABEL_ONLY_RE = re.compile(
    r"^(?:登录|登陆|查询|系统|网站|后台)?(?:密码|口令|password|passwd|passcode|pwd)\s*[:：]?$",
    re.IGNORECASE,
)
_ACCOUNT_LABEL_ONLY_RE = re.compile(
    r"^(?:登录|登陆|查询|系统|网站|后台|企业|会员)?(?:用户名|用户名称|账号|帐号|登录名|登陆名|网址|网站|链接|username|user\s*name|login|account|url)\s*[:：]?$",
    re.IGNORECASE,
)
_NEIGHBOR_LOGIN_ASSIGN_RE = re.compile(
    r"(?:(?:登录|登陆|查询|系统|网站|后台|企业|会员)?(?:用户名|用户名称|账号|帐号|登录名|登陆名|网址|网站|链接|\busername\b|\buser\s*name\b|\blogin\b|\baccount\b|\burl\b)\s*[:：=]\s*\S+|https?://\S+)",
    re.IGNORECASE,
)
_BANK_ACCOUNT_GUARD_RE = re.compile(
    r"(?:开户行|开户银行|银行名称|银行账号|银行账户|银行帐号|收款人|收款方|收款账户|户名|\bSWIFT\b|\bIBAN\b)",
    re.IGNORECASE,
)


class UnreadableWorkbook(ValueError):
    """工作簿打不开。"""


@dataclass(frozen=True, slots=True)
class Ref:
    file_id: str
    area: str
    position: str
    comment: bool


@dataclass(frozen=True, slots=True)
class Fact:
    """单个非空事实块。``value`` 为单元格缓存值或文本内容。"""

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
    kind: str  # "workbook" | "pdf" | "word" | "image"
    text: str
    facts: dict[str, Fact]
    images: tuple = ()  # ContentPart 或 (media_type, bytes, page_number)
    error_code: str | None = None

    def rows(self) -> tuple[str, ...]:
        """表格中有非空单元格的行，按工作表与行号顺序，写作 ``F1!工作表!9``。"""
        if self.kind != "workbook":
            return ()
        seen: dict[str, None] = {}
        for ref in self.facts:
            parsed = parse_ref(ref)
            if not parsed.comment:
                match = _SPLIT_CELL.match(parsed.position)
                if match is not None:
                    seen.setdefault(f"{parsed.file_id}!{parsed.area}!{match.group(2)}")
        return tuple(seen)

    def text_pages(self) -> frozenset[int]:
        """PDF 中提取到非空文本的页码集合。"""
        if self.kind != "pdf":
            return frozenset()
        pages: set[int] = set()
        for ref in self.facts:
            parsed = parse_ref(ref)
            if parsed.position == "图像":
                continue
            match = re.fullmatch(r"第(\d+)页", parsed.area)
            if match is not None:
                pages.add(int(match.group(1)))
        return frozenset(pages)

    def text_fingerprint(self) -> str:
        """归一化空白后的纯文本 SHA256，剔除文件序号与文件名以识别异名副本。"""
        if self.kind == "image" and self.images:
            digests = []
            for part in self.images:
                sha = getattr(part, "binary_sha256", None)
                if sha:
                    digests.append(str(sha))
                elif isinstance(part, tuple) and len(part) >= 2 and isinstance(part[1], bytes):
                    digests.append(hashlib.sha256(part[1]).hexdigest())
            if digests:
                return hashlib.sha256("\0".join(digests).encode("utf-8")).hexdigest()

        pieces: list[str] = []
        for fact in self.facts.values():
            val = fact.value
            if val is None:
                continue
            if isinstance(val, (datetime, date, time)):
                pieces.append(val.isoformat())
            elif type(val) is bool:
                pieces.append("TRUE" if val else "FALSE")
            else:
                pieces.append(str(val))
        normalized = _WHITESPACE_RUN.sub(" ", " ".join(pieces)).strip()
        return hashlib.sha256(normalized.encode("utf-8")).hexdigest()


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


def sanitize_text(text: str) -> str:
    """通用登录凭据脱敏：仅在明确出现登录密码模式时替换，绝不误伤银行账号。"""
    if not text or not _PASSWORD_TOKEN_RE.search(text):
        return text
    if _EXPLICIT_PASSWORD_ASSIGN_RE.search(text):
        return REDACTED_CREDENTIAL
    if _ACCOUNT_CONTEXT_RE.search(text):
        return REDACTED_CREDENTIAL
    return text


def build_fact_book(snapshots: Sequence, file_ids: Sequence[str] | None = None) -> "FactBook":
    """按给定顺序为每个 MaterialSnapshot 生成事实块；默认序号 F1、F2……"""
    ids = tuple(file_ids) if file_ids is not None else default_file_ids(len(snapshots))
    if len(ids) != len(snapshots) or len(set(ids)) != len(ids):
        raise ValueError("文件序号须与输入一一对应且不重复")
    return FactBook(build_fact_file(file_id, snapshot) for file_id, snapshot in zip(ids, snapshots))


def build_fact_file(file_id: str, snapshot) -> FactFile:
    view = getattr(snapshot, "content_view", None)
    error_code = None if view is None else getattr(view, "error_code", None)
    media_type = snapshot.media_type
    kind = _KINDS.get(media_type)
    if kind is None:
        raise ValueError(f"本包不支持读取的媒体类型：{media_type}")

    header = f"文件 {file_id} {_quote(snapshot.source_name)}"
    common = dict(
        file_id=file_id,
        material_id=snapshot.material_id,
        source_name=snapshot.source_name,
        media_type=media_type,
        sha256=snapshot.sha256,
    )
    if error_code is not None:
        return FactFile(
            **common,
            kind=kind,
            text=f"{header}\n无法读取 {error_code}",
            facts={},
            images=(),
            error_code=error_code,
        )

    if media_type == XLSX_MEDIA_TYPE:
        raw_bytes = snapshot.snapshot_path.read_bytes()
        try:
            facts, lines, images = _workbook(file_id, raw_bytes)
        except UnreadableWorkbook:
            return FactFile(
                **common,
                kind=kind,
                text=f"{header}\n无法读取 UNREADABLE_WORKBOOK",
                facts={},
                images=(),
                error_code="UNREADABLE_WORKBOOK",
            )
    elif media_type == XLS_MEDIA_TYPE:
        editable = None if view is None else getattr(view, "editable_workbook", None)
        if editable is None:
            return FactFile(
                **common,
                kind=kind,
                text=f"{header}\n无法读取 MISSING_EDITABLE_WORKBOOK",
                facts={},
                images=(),
                error_code="MISSING_EDITABLE_WORKBOOK",
            )
        facts, lines, images = _workbook(file_id, editable)
    elif media_type == PDF_MEDIA_TYPE:
        parts = () if view is None else getattr(view, "parts", ())
        facts, lines, images = _pdf(file_id, parts)
    elif media_type in {DOCX_MEDIA_TYPE, DOC_MEDIA_TYPE}:
        parts = () if view is None else getattr(view, "parts", ())
        facts, lines, images = _word(file_id, parts)
    elif media_type in {PNG_MEDIA_TYPE, JPEG_MEDIA_TYPE}:
        parts = () if view is None else getattr(view, "parts", ())
        facts, lines, images = _image(file_id, parts, snapshot)
    else:
        raise ValueError(f"本包不支持读取的媒体类型：{media_type}")

    return FactFile(
        **common,
        kind=kind,
        text="\n".join([header, *lines]),
        facts=facts,
        images=images,
    )


class FactBook:
    """运行内全部事实块索引，支撑取值绑定与完整性核查（AGENTS §14）。"""

    def __init__(self, files: Iterable[FactFile]):
        self.files = tuple(files)
        self._files = {item.file_id: item for item in self.files}
        self._row_index: dict[tuple[str, str, str], list[str]] = {}
        for item in self.files:
            if item.kind != "workbook":
                continue
            for ref in item.facts:
                parsed = parse_ref(ref)
                if not parsed.comment:
                    match = _SPLIT_CELL.match(parsed.position)
                    if match is not None:
                        self._row_index.setdefault(
                            (parsed.file_id, parsed.area, match.group(2)), []
                        ).append(ref)

    def file(self, file_id: str) -> FactFile:
        return self._files[file_id]

    def fact(self, ref: str) -> Fact | None:
        """返回单个位置的事实块；不存在或格式不合法时返回 None。"""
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
        """回读得到数值（或纯数字单元格文本）时返回 Decimal，否则为 None。"""
        value = self.value(ref)
        if value is None or type(value) is bool:
            return None
        if isinstance(value, Decimal):
            return value
        if isinstance(value, (int, float)):
            try:
                return Decimal(str(value))
            except InvalidOperation:
                return None
        if isinstance(value, str):
            cleaned = value.replace(",", "").replace("\u00a0", " ").strip()
            if _NUMERIC_TEXT.fullmatch(cleaned):
                try:
                    return Decimal(cleaned)
                except InvalidOperation:
                    return None
        return None

    def covered(self, ref: str) -> tuple[str, ...]:
        """返回一个位置引用覆盖到的全部非空事实块（支持区域与整行展开，不含批注）。"""
        try:
            parsed = parse_ref(ref)
        except ValueError:
            return ()
        item = self._files.get(parsed.file_id)
        if item is None:
            return ()
        if item.kind == "workbook" and not parsed.comment:
            if _ROW.match(parsed.position):
                return tuple(
                    self._row_index.get((parsed.file_id, parsed.area, parsed.position), ())
                )
            if _RANGE.match(parsed.position):
                min_col, min_row, max_col, max_row = range_boundaries(parsed.position)
                prefix = f"{parsed.file_id}!{parsed.area}!"
                found: list[str] = []
                for row in range(min_row, max_row + 1):
                    for candidate in self._row_index.get(
                        (parsed.file_id, parsed.area, str(row)), ()
                    ):
                        match = _SPLIT_CELL.match(candidate[len(prefix) :])
                        if match is None:
                            continue
                        column = _column_index(match.group(1))
                        if min_col <= column <= max_col:
                            found.append(candidate)
                return tuple(found)
        if item.kind == "pdf" and not parsed.comment:
            span = re.fullmatch(r"([1-9]\d*)[:-]([1-9]\d*)", parsed.position)
            if span:
                first, last = (int(v) for v in span.groups())
                prefix = f"{parsed.file_id}!{parsed.area}!"
                return tuple(k for k in item.facts if k.startswith(prefix)
                             and k[len(prefix):].isdecimal() and first <= int(k[len(prefix):]) <= last)
        return (ref,) if ref in item.facts else ()

    def exists(self, ref: str) -> bool:
        """位置存在且对应至少一个非空事实块。"""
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
    """稀疏读取工作簿：仅遍历 ``_cells`` 实际存在的稀疏格，严禁调用 ``iter_rows()``。"""
    try:
        values_wb = load_workbook(io.BytesIO(data), data_only=True)
        formulas_wb = load_workbook(io.BytesIO(data), data_only=False)
    except Exception as error:  # 压缩包完好、里面的工作表损坏时，读取库抛出的异常类型不固定
        raise UnreadableWorkbook(str(error)) from error
    facts: dict[str, Fact] = {}
    lines: list[str] = []
    try:
        for sheet in values_wb.worksheets:
            if sheet.title == MACHINE_SHEET:
                continue
            formula_sheet = formulas_wb[sheet.title]
            anchors = {str(rng).split(":")[0]: str(rng) for rng in sheet.merged_cells.ranges}
            # 稀疏合并两份工作簿中实际存在的 (row, col) 坐标，彻底避开空样式全网格扫描
            raw_cells = getattr(sheet, "_cells", {})
            raw_formula_cells = getattr(formula_sheet, "_cells", {})
            keys = sorted(set(raw_cells.keys()) | set(raw_formula_cells.keys()))

            # 按行分组以支持同行键值对密码脱敏及同列紧邻上下 1–2 行登录账号/网址脱敏
            rows_map: dict[int, list[tuple[int, object, object]]] = {}
            for row_idx, col_idx in keys:
                cell = raw_cells.get((row_idx, col_idx))
                fcell = raw_formula_cells.get((row_idx, col_idx))
                if isinstance(cell, MergedCell) or isinstance(fcell, MergedCell):
                    continue
                rows_map.setdefault(row_idx, []).append((col_idx, cell, fcell))

            # 第一遍：计算每格初步脱敏值，记录触发密码脱敏的坐标（通用规则，绝不按表名硬编码）
            resolved_values: dict[tuple[int, int], object] = {}
            pw_anchors: set[tuple[int, int]] = set()
            kv_label_anchors: set[tuple[int, int]] = set()

            for row_idx in sorted(rows_map):
                row_entries = rows_map[row_idx]
                row_has_account_ctx = any(
                    isinstance(getattr(c, "value", None), str)
                    and _ACCOUNT_CONTEXT_RE.search(c.value)
                    for _, c, _ in row_entries
                )
                redact_next_col: set[int] = set()
                if row_has_account_ctx:
                    for idx_in_row, (col_idx, cell, _) in enumerate(row_entries):
                        val = None if cell is None else cell.value
                        if isinstance(val, str) and _PASSWORD_LABEL_ONLY_RE.fullmatch(val.strip()):
                            if idx_in_row + 1 < len(row_entries):
                                next_col = row_entries[idx_in_row + 1][0]
                                redact_next_col.add(next_col)
                                kv_label_anchors.add((row_idx, col_idx))

                for col_idx, cell, _ in row_entries:
                    value = None if cell is None else cell.value
                    if col_idx in redact_next_col and not _blank(value):
                        value = REDACTED_CREDENTIAL
                        pw_anchors.add((row_idx, col_idx))
                    elif isinstance(value, str) and not _blank(value):
                        sanitized = sanitize_text(value)
                        if sanitized == REDACTED_CREDENTIAL and value != REDACTED_CREDENTIAL:
                            pw_anchors.add((row_idx, col_idx))
                        value = sanitized
                    resolved_values[(row_idx, col_idx)] = value

            # 第二遍：对触发密码脱敏格的同列紧邻上下 1–2 行，若含登录账号/用户名/登录网址赋值模式
            # 且不含银行收款特征词，一并脱敏（最多传递 2 步以覆盖“网址→账号→密码”纵向紧邻块）
            if pw_anchors or kv_label_anchors:
                frontier = set(pw_anchors)
                for _ in range(2):
                    newly_redacted: set[tuple[int, int]] = set()
                    for anchor_r, anchor_c in frontier:
                        for delta in (-2, -1, 1, 2):
                            nb_key = (anchor_r + delta, anchor_c)
                            nb_val = resolved_values.get(nb_key)
                            if (
                                isinstance(nb_val, str)
                                and nb_val != REDACTED_CREDENTIAL
                                and _NEIGHBOR_LOGIN_ASSIGN_RE.search(nb_val)
                                and not _BANK_ACCOUNT_GUARD_RE.search(nb_val)
                            ):
                                resolved_values[nb_key] = REDACTED_CREDENTIAL
                                newly_redacted.add(nb_key)
                    if not newly_redacted:
                        break
                    frontier = newly_redacted

                # 同步覆盖紧邻横排键值对（如密码行上方的“登录账号 | user1”）
                for anchor_r, label_c in kv_label_anchors:
                    for delta in (-2, -1, 0, 1, 2):
                        r_nb = anchor_r + delta
                        row_entries = rows_map.get(r_nb)
                        if not row_entries:
                            continue
                        for idx_in_row, (col_idx, cell, _) in enumerate(row_entries):
                            if delta == 0 and col_idx == label_c:
                                continue
                            val = None if cell is None else cell.value
                            if (
                                isinstance(val, str)
                                and _ACCOUNT_LABEL_ONLY_RE.fullmatch(val.strip())
                                and not _BANK_ACCOUNT_GUARD_RE.search(val)
                                and idx_in_row + 1 < len(row_entries)
                            ):
                                next_col = row_entries[idx_in_row + 1][0]
                                nb_val = resolved_values.get((r_nb, next_col))
                                if not _blank(nb_val):
                                    resolved_values[(r_nb, next_col)] = REDACTED_CREDENTIAL

            sheet_lines: list[str] = []
            for row_idx in sorted(rows_map):
                for col_idx, cell, fcell in rows_map[row_idx]:
                    coord = (
                        cell.coordinate
                        if cell is not None
                        else fcell.coordinate
                        if fcell is not None
                        else f"{get_column_letter(col_idx)}{row_idx}"
                    )
                    ref = f"{file_id}!{sheet.title}!{coord}"
                    value = resolved_values.get((row_idx, col_idx))

                    formula: str | None = None
                    if fcell is not None and getattr(fcell, "data_type", None) == "f":
                        raw_f = fcell.value
                        formula = str(getattr(raw_f, "text", raw_f))

                    if not _blank(value) or formula is not None:
                        stored_value = None if _blank(value) else value
                        num_fmt = None
                        if (
                            cell is not None
                            and stored_value is not None
                            and type(stored_value) is not bool
                            and isinstance(stored_value, (int, float))
                            and cell.number_format not in PLAIN_NUMBER_FORMATS
                        ):
                            num_fmt = cell.number_format
                        merged = anchors.get(coord)
                        fact = Fact(ref, stored_value, formula, num_fmt, merged)
                        facts[ref] = fact
                        rendered = "(无缓存值)" if stored_value is None else _render(stored_value)
                        line = f"{ref}\t{rendered}"
                        if formula is not None:
                            line += f"\t公式 {formula}"
                        if num_fmt is not None:
                            line += f"\t格式 {_quote(num_fmt)}"
                        if merged is not None:
                            line += f"\t合并 {merged}"
                        sheet_lines.append(line)

                    comment_obj = None
                    if cell is not None and cell.comment is not None:
                        comment_obj = cell.comment
                    elif fcell is not None and fcell.comment is not None:
                        comment_obj = fcell.comment
                    if comment_obj is not None and not _blank(comment_obj.text):
                        comment_text = sanitize_text(comment_obj.text.strip())
                        comment_ref = ref + COMMENT_SUFFIX
                        facts[comment_ref] = Fact(comment_ref, comment_text)
                        sheet_lines.append(f"{comment_ref}\t{_quote(comment_text)}")

            lines.append(f"工作表 {_quote(sheet.title)}")
            lines.extend(sheet_lines)
    finally:
        values_wb.close()
        formulas_wb.close()
    return facts, lines, ()


def _pdf(file_id: str, parts):
    facts: dict[str, Fact] = {}
    lines: list[str] = []
    images = []
    pages_with_text: set[int] = set()
    image_pages: list[int] = []
    for part in parts:
        page_no = getattr(part, "page_number", None) or 1
        if part.binary is not None:
            images.append(part)
            image_pages.append(page_no)
            lines.append(f"{file_id}!第{page_no}页 附图像")
            continue
        number = 0
        for raw in (part.text or "").splitlines():
            text = raw.strip()
            if text:
                text = sanitize_text(text)
                number += 1
                pages_with_text.add(page_no)
                ref = f"{file_id}!第{page_no}页!{number}"
                facts[ref] = Fact(ref, text)
                lines.append(f"{ref}\t{text}")
    # 无文本的纯扫描页生成稳定定位锚点，便于模型引用与覆盖检查
    for page_no in image_pages:
        if page_no not in pages_with_text:
            ref = f"{file_id}!第{page_no}页!图像"
            if ref not in facts:
                facts[ref] = Fact(ref, f"第{page_no}页扫描图像")
                lines.append(f"{ref}\t第{page_no}页扫描图像")
    return facts, lines, tuple(images)


def _word(file_id: str, parts):
    facts: dict[str, Fact] = {}
    lines: list[str] = []
    images = []
    paragraphs = 0
    tables = 0
    for part in parts:
        if part.binary is not None:
            images.append(part)
            ref = f"{file_id}!图片!{len(images)}"
            facts[ref] = Fact(ref, f"文档内嵌图像 {len(images)}")
            lines.append(f"{ref}\t文档内嵌图像 {len(images)}")
        elif part.kind == "table":
            tables += 1
            for row_number, row in enumerate((part.text or "").split("\n"), start=1):
                for column_number, raw in enumerate(row.split("\t"), start=1):
                    text = raw.strip()
                    if text:
                        text = sanitize_text(text)
                        ref = f"{file_id}!表格{tables}!R{row_number}C{column_number}"
                        facts[ref] = Fact(ref, text)
                        lines.append(f"{ref}\t{text}")
        else:
            raw_text = (part.text or "").strip()
            if raw_text:
                paragraphs += 1
                text = sanitize_text(raw_text)
                ref = f"{file_id}!段落!{paragraphs}"
                facts[ref] = Fact(ref, text)
                lines.append(f"{ref}\t{text}")
    return facts, lines, tuple(images)


def _image(file_id: str, parts, snapshot):
    facts: dict[str, Fact] = {}
    lines: list[str] = []
    images = []
    for part in parts:
        if getattr(part, "binary", None) is not None:
            images.append(part)
    # 若某些测试场景未物化 ContentPart，则回退读快照字节
    if not images and getattr(snapshot, "snapshot_path", None) is not None:
        raw = snapshot.snapshot_path.read_bytes()
        images.append((snapshot.media_type, raw, 1))
    count = max(len(images), 1)
    for idx in range(1, count + 1):
        ref = f"{file_id}!图片!{idx}"
        facts[ref] = Fact(ref, f"图像材料 {idx}")
        lines.append(f"{ref}\t图像材料 {idx}（附图像）")
    return facts, lines, tuple(images)
