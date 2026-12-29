"""S1 中立事实提取：工作簿裁剪、百万空行防护、合并展开、公式缓存/隔离重算结果与 PDF 页提取。

本模块只做中性结构与原件事实提取，不做任何业务语义判断或列位硬编码。
"""
from __future__ import annotations

import hashlib
import io
import json
import math
import posixpath
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta
from decimal import Decimal
from pathlib import Path
from typing import Any, Mapping
from xml.etree import ElementTree
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.utils.cell import column_index_from_string, get_column_letter
from pypdf import PdfReader
from pypdf.errors import DependencyError

from local_doc_output.extraction.merged_view import MERGED_FROM
from local_doc_output.source_materials import (
    AITextMaterial,
    WorkbookFormulaResults,
    workbook_cell_facts,
)

from .visible_text import extract_visible_pdf_texts

ENCRYPTED_PDF = "ENCRYPTED_PDF"
INVOICE_MAX_COLUMN = 11  # A:K 有效边界（对应 recognition_policy.json）
_NUMERIC_TYPES = frozenset({"INTEGER", "NUMBER", "DECIMAL"})


@dataclass(frozen=True, slots=True)
class CellFact:
    """单个工作簿单元格的中立事实。"""

    source_name: str
    worksheet_name: str
    coordinate: str
    row: int
    column: int
    column_letter: str
    is_formula: bool
    formula_text: str | None
    raw_lexeme: str | None
    value_type: str
    cached_value: Any
    recalculated_value: Any
    effective_value: Any
    value_source: str  # 原件原值 | 原件缓存 | 隔离重算 | 缺失
    missing_reason: str | None = None
    recalculated_tool_version: str | None = None
    recalculated_derived_sha256: str | None = None
    hidden_column: bool = False

    @property
    def display_text(self) -> str:
        if self.effective_value is None:
            return ""
        if isinstance(self.effective_value, (datetime, date)):
            return self.effective_value.isoformat()
        return str(self.effective_value)


@dataclass(frozen=True, slots=True)
class WorksheetFacts:
    """单个工作表在中立裁剪与去空行后的完整事实。"""

    source_name: str
    worksheet_name: str
    merged_ranges: tuple[str, ...]
    merged_anchors: Mapping[str, str]  # 子格坐标 -> 左上锚格坐标
    hidden_columns: tuple[str, ...]
    non_empty_rows: tuple[int, ...]
    cells: Mapping[str, CellFact]  # 坐标 -> CellFact


@dataclass(frozen=True, slots=True)
class WorkbookFacts:
    """整本工作簿的中立事实集合。"""

    source_name: str
    sha256: str
    material_id: str
    max_column: int | None
    worksheets: tuple[WorksheetFacts, ...]
    formula_results: WorkbookFormulaResults | None = None
    error_code: str | None = None

    def get_worksheet(self, name: str) -> WorksheetFacts | None:
        return next((ws for ws in self.worksheets if ws.worksheet_name == name), None)

    def read_cell(self, sheet: str, coordinate: str) -> CellFact | None:
        ws = self.get_worksheet(sheet)
        if ws is None:
            return None
        coord = coordinate.replace("$", "").strip().upper()
        if coord in ws.merged_anchors:
            coord = ws.merged_anchors[coord]
        return ws.cells.get(coord)


@dataclass(frozen=True, slots=True)
class PageFact:
    """PDF/图片单页中立事实。"""

    page_number: int
    text: str | None
    image_bytes: bytes | None
    image_media_type: str | None
    image_sha256: str | None


@dataclass(frozen=True, slots=True)
class DocumentFacts:
    """报关单（PDF/图片/Excel）中立事实。"""

    source_name: str
    sha256: str
    material_id: str
    media_type: str
    pages: tuple[PageFact, ...] = ()
    workbook: WorkbookFacts | None = None
    error_code: str | None = None

    def page_text(self, page_number: int) -> str | None:
        for page in self.pages:
            if page.page_number == page_number:
                return page.text
        return None


@dataclass(frozen=True, slots=True)
class BatchFacts:
    """一次运行 S1 产出全部材料的中立事实。"""

    invoice_workbooks: tuple[WorkbookFacts, ...] = ()
    declarations: tuple[DocumentFacts, ...] = ()
    company_masters: tuple[WorkbookFacts, ...] = ()
    factory_masters: tuple[WorkbookFacts, ...] = ()
    cross_slot_conflicts: tuple[tuple[str, tuple[str, ...]], ...] = ()
    unreadable_sources: tuple[tuple[str, str, str], ...] = ()


def load_policy(policy_path: Path | None = None) -> dict[str, Any]:
    path = policy_path or Path(__file__).with_name("recognition_policy.json")
    return json.loads(path.read_text(encoding="utf-8"))


def _read_raw_xlsx_numbers(source: Path | bytes) -> dict[tuple[str, str], str]:
    """从 OOXML 读取原始 <v> 字符串，保留 IEEE-754 原始存储字面量供精度核对。"""
    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    rel_attr = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    values: dict[tuple[str, str], str] = {}
    stream = io.BytesIO(source) if isinstance(source, (bytes, bytearray)) else source
    with ZipFile(stream) as archive:
        if "xl/workbook.xml" not in archive.namelist():
            return values
        workbook = ElementTree.fromstring(archive.read("xl/workbook.xml"))
        relationships = ElementTree.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        targets = {
            item.attrib["Id"]: item.attrib["Target"]
            for item in relationships
            if item.attrib.get("TargetMode") != "External"
        }
        for sheet in workbook.findall("m:sheets/m:sheet", ns):
            target = targets.get(sheet.attrib.get(rel_attr, ""))
            if target is None:
                continue
            member = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join("xl", target))
            if member not in archive.namelist():
                continue
            root = ElementTree.fromstring(archive.read(member))
            for cell in root.findall("m:sheetData/m:row/m:c", ns):
                value = cell.find("m:v", ns)
                if cell.attrib.get("t", "n") != "n" or value is None or value.text is None or not value.text.strip():
                    continue
                text = value.text.strip()
                values[(sheet.attrib["name"], cell.attrib["r"])] = text
    return values


def _hidden_columns(worksheet) -> set[int]:
    hidden: set[int] = set()
    for key, dim in worksheet.column_dimensions.items():
        if not dim.hidden:
            continue
        low = dim.min
        high = dim.max
        if low is None or high is None:
            try:
                col_idx = column_index_from_string(str(key))
                low = low or col_idx
                high = high or col_idx
            except ValueError:
                continue
        for idx in range(int(low), int(high) + 1):
            hidden.add(idx)
    return hidden


def _clip_merged_ranges(worksheet, max_column: int | None) -> tuple[tuple[str, ...], dict[str, str]]:
    """按 max_column 裁剪合并区域并建立 子格->锚格 映射。"""
    clipped_ranges: list[tuple[int, int, int, int]] = []
    anchors: dict[str, str] = {}
    for cell_range in worksheet.merged_cells.ranges:
        min_col = int(cell_range.min_col)
        max_col = int(cell_range.max_col)
        min_row = int(cell_range.min_row)
        max_row = int(cell_range.max_row)
        if max_column is not None:
            if min_col > max_column:
                continue
            max_col = min(max_col, max_column)
            if min_col == max_col and min_row == max_row:
                continue
        clipped_ranges.append((min_row, min_col, max_row, max_col))
    clipped_ranges.sort()
    range_strings: list[str] = []
    for min_row, min_col, max_row, max_col in clipped_ranges:
        start_coord = f"{get_column_letter(min_col)}{min_row}"
        end_coord = f"{get_column_letter(max_col)}{max_row}"
        range_strings.append(f"{start_coord}:{end_coord}")
        for r in range(min_row, max_row + 1):
            for c in range(min_col, max_col + 1):
                if (r, c) != (min_row, min_col):
                    anchors[f"{get_column_letter(c)}{r}"] = start_coord
    return tuple(range_strings), anchors


def _classify_scalar(value: object, raw_lexeme: str | None) -> tuple[str, Any]:
    if value is None:
        return "EMPTY", None
    if isinstance(value, bool):
        return "BOOLEAN", value
    if isinstance(value, int):
        return "INTEGER", value
    if isinstance(value, float):
        if not math.isfinite(value):
            return "ERROR", str(value)
        return "NUMBER", value
    if isinstance(value, Decimal):
        return "DECIMAL", value
    if isinstance(value, datetime):
        return "DATETIME", value
    if isinstance(value, date):
        return "DATE", value
    if isinstance(value, time):
        return "TIME", value
    if isinstance(value, timedelta):
        return "DURATION", value
    return "STRING", str(value)


def _parse_recalc_value(value_type: str, value_text: str) -> Any:
    if value_type == "INTEGER":
        return int(value_text)
    if value_type in {"NUMBER", "DECIMAL"}:
        return Decimal(value_text)
    if value_type == "BOOLEAN":
        return value_text == "true"
    if value_type == "STRING":
        return json.loads(value_text)
    return value_text


def extract_workbook_facts(
    source: Path | bytes,
    *,
    source_name: str,
    sha256: str = "",
    material_id: str = "invoice_records",
    max_column: int | None = None,
    formula_results: WorkbookFormulaResults | None = None,
    biff_text_material: AITextMaterial | None = None,
) -> WorkbookFacts:
    """从工作簿（只读路径或字节）提取 S1 中立事实。

    - ``max_column=11`` 时严格裁剪到 A:K（列号 <= 11）；L 列及以后单元格与合并区域全部丢弃。
    - 仅扫描 ``ws._cells`` 中真实有值或公式的单元格，避开样式延伸形成的百万空行。
    """
    if not sha256:
        raw_bytes = source.read_bytes() if isinstance(source, Path) else bytes(source)
        sha256 = hashlib.sha256(raw_bytes).hexdigest()

    biff_facts = (
        workbook_cell_facts(biff_text_material, allow_empty=True)
        if biff_text_material is not None
        else {}
    )

    raw_numbers = _read_raw_xlsx_numbers(source) if not biff_facts else {}
    loader_arg = source if isinstance(source, Path) else io.BytesIO(source)
    formula_wb = load_workbook(loader_arg, data_only=False, read_only=False, keep_links=False)
    if isinstance(source, (bytes, bytearray)):
        loader_arg2 = io.BytesIO(source)
    else:
        loader_arg2 = source
    cached_wb = load_workbook(loader_arg2, data_only=True, read_only=False, keep_links=False)

    worksheets: list[WorksheetFacts] = []
    try:
        for f_ws, c_ws in zip(formula_wb.worksheets, cached_wb.worksheets):
            sname = f_ws.title
            hidden_cols = _hidden_columns(f_ws)
            merged_ranges, merged_anchors = _clip_merged_ranges(f_ws, max_column)

            existing = getattr(f_ws, "_cells", {})
            c_existing = getattr(c_ws, "_cells", {})

            cells: dict[str, CellFact] = {}
            non_empty_rows_set: set[int] = set()

            # 仅遍历物理存在单元格，避开百万空格式行
            coords_sorted = sorted(existing.keys(), key=lambda rc: (rc[0], rc[1]))
            for row_idx, col_idx in coords_sorted:
                if max_column is not None and col_idx > max_column:
                    continue
                f_cell = existing[(row_idx, col_idx)]
                is_formula = f_cell.data_type == "f"
                if not is_formula and (f_cell.value is None or f_cell.value == ""):
                    continue

                col_letter = get_column_letter(col_idx)
                coord = f"{col_letter}{row_idx}"
                non_empty_rows_set.add(row_idx)

                c_cell = c_existing.get((row_idx, col_idx))
                raw_lexeme = raw_numbers.get((sname, coord))
                biff_fact = biff_facts.get((sname, coord))

                if biff_fact is not None:
                    is_formula = biff_fact.is_formula
                    formula_text = biff_fact.formula_text
                    if biff_fact.value_type in _NUMERIC_TYPES and biff_fact.value_text is not None:
                        raw_lexeme = biff_fact.value_text
                        cached_val: Any = Decimal(biff_fact.value_text)
                        val_type = biff_fact.value_type
                    elif biff_fact.value_type == "CACHED_RESULT_MISSING":
                        cached_val = None
                        val_type = "CACHED_RESULT_MISSING"
                    else:
                        cached_val = c_cell.value if c_cell is not None else None
                        val_type, cached_val = _classify_scalar(cached_val, raw_lexeme)
                elif is_formula:
                    formula_text = str(f_cell.value)
                    raw_cached = None if c_cell is None else c_cell.value
                    if raw_cached is None:
                        val_type = "CACHED_RESULT_MISSING"
                        cached_val = None
                    elif c_cell is not None and c_cell.data_type == "e":
                        val_type = "ERROR"
                        cached_val = str(raw_cached)
                    else:
                        val_type, cached_val = _classify_scalar(raw_cached, raw_lexeme)
                else:
                    formula_text = None
                    if f_cell.data_type == "e":
                        val_type = "ERROR"
                        cached_val = str(f_cell.value)
                    else:
                        val_type, cached_val = _classify_scalar(f_cell.value, raw_lexeme)

                recalc_val: Any = None
                recalc_tool: str | None = None
                recalc_sha: str | None = None
                missing_reason: str | None = None

                if is_formula:
                    if cached_val is not None and val_type != "ERROR":
                        eff_val = cached_val
                        val_source = "原件缓存"
                    else:
                        recalc_item = formula_results.cell(sname, coord) if formula_results is not None else None
                        if recalc_item is not None:
                            recalc_val = _parse_recalc_value(recalc_item.value_type, recalc_item.value_text)
                            val_type = recalc_item.value_type
                            if recalc_item.value_type in _NUMERIC_TYPES:
                                raw_lexeme = recalc_item.value_text
                            eff_val = recalc_val
                            val_source = "隔离重算"
                            recalc_tool = formula_results.tool_version if formula_results else None
                            recalc_sha = formula_results.derived_sha256 if formula_results else None
                        else:
                            eff_val = None
                            val_source = "缺失"
                            missing_reason = (
                                formula_results.error_code
                                if formula_results is not None and formula_results.error_code
                                else "CACHED_RESULT_MISSING"
                            )
                else:
                    eff_val = cached_val
                    val_source = "原件原值"

                cells[coord] = CellFact(
                    source_name=source_name,
                    worksheet_name=sname,
                    coordinate=coord,
                    row=row_idx,
                    column=col_idx,
                    column_letter=col_letter,
                    is_formula=is_formula,
                    formula_text=formula_text,
                    raw_lexeme=raw_lexeme,
                    value_type=val_type,
                    cached_value=cached_val,
                    recalculated_value=recalc_val,
                    effective_value=eff_val,
                    value_source=val_source,
                    missing_reason=missing_reason,
                    recalculated_tool_version=recalc_tool,
                    recalculated_derived_sha256=recalc_sha,
                    hidden_column=col_idx in hidden_cols,
                )

            hidden_letters = tuple(
                get_column_letter(c)
                for c in sorted(hidden_cols)
                if max_column is None or c <= max_column
            )
            worksheets.append(
                WorksheetFacts(
                    source_name=source_name,
                    worksheet_name=sname,
                    merged_ranges=merged_ranges,
                    merged_anchors=merged_anchors,
                    hidden_columns=hidden_letters,
                    non_empty_rows=tuple(sorted(non_empty_rows_set)),
                    cells=cells,
                )
            )
    finally:
        formula_wb.close()
        cached_wb.close()

    return WorkbookFacts(
        source_name=source_name,
        sha256=sha256,
        material_id=material_id,
        max_column=max_column,
        worksheets=tuple(worksheets),
        formula_results=formula_results,
    )


def _format_cell_for_model(cell: CellFact) -> str:
    """将单个 CellFact 格式化为给模型的紧凑稳定行。"""
    if cell.is_formula:
        ftext = json.dumps(cell.formula_text or "", ensure_ascii=False)
        if cell.value_source == "原件缓存":
            vtext = cell.raw_lexeme if (cell.raw_lexeme is not None and cell.value_type in _NUMERIC_TYPES) else json.dumps(cell.display_text, ensure_ascii=False)
            return f"{cell.coordinate}\tFORMULA\t{ftext}\tCACHED_{cell.value_type}\t{vtext}"
        if cell.value_source == "隔离重算":
            vtext = cell.raw_lexeme if (cell.raw_lexeme is not None and cell.value_type in _NUMERIC_TYPES) else json.dumps(cell.display_text, ensure_ascii=False)
            return f"{cell.coordinate}\tFORMULA\t{ftext}\tRECALCULATED_{cell.value_type}\t{vtext}"
        return f"{cell.coordinate}\tFORMULA\t{ftext}\tCACHED_RESULT_MISSING"

    if cell.value_type in _NUMERIC_TYPES and cell.raw_lexeme is not None:
        return f"{cell.coordinate}\t{cell.value_type}\t{cell.raw_lexeme}"
    if cell.value_type == "BOOLEAN":
        return f"{cell.coordinate}\tBOOLEAN\t{'true' if cell.effective_value else 'false'}"
    if cell.value_type in {"DATE", "DATETIME", "TIME"}:
        return f"{cell.coordinate}\t{cell.value_type}\t{cell.display_text}"
    return f"{cell.coordinate}\t{cell.value_type}\t{json.dumps(cell.display_text, ensure_ascii=False)}"


def serialize_workbook_facts_to_model_text(
    facts: WorkbookFacts,
    *,
    expand_merges: bool = True,
    row_filter: set[tuple[str, int]] | None = None,
) -> str:
    """将 WorkbookFacts 序列化为给模型的确定性文本。

    - 若 facts.max_column=11（开票记录），输出绝不包含任何 L+ 列的格、合并区域或行数信息，
      保证 L+ 任意修改后本函数输出逐字节完全相同。
    - ``row_filter`` 可按 ``{(sheet_name, row)}`` 截取局部上下文窗口。
    """
    lines: list[str] = [
        "WORKBOOK_SOURCE_BEGIN",
        f"SOURCE_NAME {json.dumps(facts.source_name, ensure_ascii=False)}",
        f"COLUMN_BOUNDARY {json.dumps(f'A:{get_column_letter(facts.max_column)}' if facts.max_column else 'ALL')}",
        f"WORKSHEET_COUNT {len(facts.worksheets)}",
    ]

    for idx, ws in enumerate(facts.worksheets, start=1):
        lines.extend(
            (
                f"WORKSHEET_BEGIN {idx}",
                f"WORKSHEET_NAME {json.dumps(ws.worksheet_name, ensure_ascii=False)}",
                "MERGED_RANGES_BEGIN",
                *ws.merged_ranges,
                "MERGED_RANGES_END",
            )
        )
        if ws.hidden_columns:
            lines.append("HIDDEN_COLUMNS " + json.dumps(list(ws.hidden_columns)))
        lines.append("NON_EMPTY_CELLS_BEGIN")

        entries: list[tuple[int, int, str]] = []
        present_rc: set[tuple[int, int]] = set()
        for cell in ws.cells.values():
            if row_filter is not None and (ws.worksheet_name, cell.row) not in row_filter:
                continue
            present_rc.add((cell.row, cell.column))
            entries.append((cell.row, cell.column, _format_cell_for_model(cell)))

        if expand_merges and ws.merged_anchors:
            # 仅为同合并区纵向子行左首列补充 MERGED_FROM 提示行
            seen_row_anchor: set[tuple[int, str]] = set()
            for child_coord, anchor_coord in ws.merged_anchors.items():
                anchor_cell = ws.cells.get(anchor_coord)
                if anchor_cell is None or anchor_cell.effective_value is None:
                    continue
                # 解析子格坐标
                col_part = "".join(ch for ch in child_coord if ch.isalpha())
                row_part = int("".join(ch for ch in child_coord if ch.isdigit()))
                col_idx = column_index_from_string(col_part)
                if row_filter is not None and (ws.worksheet_name, row_part) not in row_filter:
                    continue
                if row_part == anchor_cell.row or col_idx != anchor_cell.column:
                    continue
                if (row_part, col_idx) in present_rc or (row_part, anchor_coord) in seen_row_anchor:
                    continue
                seen_row_anchor.add((row_part, anchor_coord))
                short_val = anchor_cell.display_text[:80]
                rec = f"{child_coord}\t{MERGED_FROM}\t{anchor_coord}\t{json.dumps(short_val, ensure_ascii=False)}"
                entries.append((row_part, col_idx, rec))

        entries.sort(key=lambda item: (item[0], item[1]))
        lines.extend(item[2] for item in entries)
        lines.extend(("NON_EMPTY_CELLS_END", f"WORKSHEET_END {idx}"))

    lines.append("WORKBOOK_SOURCE_END")
    return "\n".join(lines)


def extract_snapshot_workbook_facts(
    snapshot: Any,
    *,
    policy: Mapping[str, Any] | None = None,
) -> WorkbookFacts:
    """从 MaterialSnapshot 提取工作簿中立事实，自动对开票记录应用 A:K 裁剪。"""
    policy_obj = policy or load_policy()
    max_col: int | None = None
    if snapshot.material_id == "invoice_records":
        max_col = int(policy_obj.get("invoice_max_column_index", INVOICE_MAX_COLUMN))

    view = getattr(snapshot, "content_view", None)
    if view is not None and getattr(view, "error_code", None):
        return WorkbookFacts(
            source_name=snapshot.source_name,
            sha256=snapshot.sha256,
            material_id=snapshot.material_id,
            max_column=max_col,
            worksheets=(),
            error_code=view.error_code,
        )

    formula_results = getattr(view, "formula_results", None)
    if snapshot.media_type == "application/vnd.ms-excel":
        editable = getattr(view, "editable_workbook", None)
        biff_mat: AITextMaterial | None = None
        if view is not None:
            for part in getattr(view, "parts", ()):
                if part.kind == "workbook" and part.text:
                    biff_mat = AITextMaterial(snapshot.source_name, part.text)
                    break
        if editable is None:
            return WorkbookFacts(
                source_name=snapshot.source_name,
                sha256=snapshot.sha256,
                material_id=snapshot.material_id,
                max_column=max_col,
                worksheets=(),
                error_code="XLS_EDITABLE_WORKBOOK_MISSING",
            )
        return extract_workbook_facts(
            editable,
            source_name=snapshot.source_name,
            sha256=snapshot.sha256,
            material_id=snapshot.material_id,
            max_column=max_col,
            formula_results=formula_results,
            biff_text_material=biff_mat,
        )

    return extract_workbook_facts(
        Path(snapshot.snapshot_path),
        source_name=snapshot.source_name,
        sha256=snapshot.sha256,
        material_id=snapshot.material_id,
        max_column=max_col,
        formula_results=formula_results,
    )


def extract_declaration_facts(
    snapshot: Any,
    *,
    policy: Mapping[str, Any] | None = None,
) -> DocumentFacts:
    """从报关单 MaterialSnapshot 提取文字层、页面图像或 Excel 中立事实。"""
    view = getattr(snapshot, "content_view", None)
    if view is not None and getattr(view, "error_code", None):
        error_code = view.error_code
        if snapshot.media_type == "application/pdf":
            try:
                reader = PdfReader(snapshot.snapshot_path)
                if reader.is_encrypted and not reader.decrypt(""):
                    error_code = ENCRYPTED_PDF
            except DependencyError:  # 安装版缺少 AES 解密依赖
                error_code = ENCRYPTED_PDF
            except Exception:
                pass  # 损坏等原因无法判明是否加密，保留原读取错误。
        return DocumentFacts(
            source_name=snapshot.source_name,
            sha256=snapshot.sha256,
            material_id=snapshot.material_id,
            media_type=snapshot.media_type,
            error_code=error_code,
        )

    if snapshot.media_type in {
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "application/vnd.ms-excel",
    }:
        wb_facts = extract_snapshot_workbook_facts(snapshot, policy=policy)
        return DocumentFacts(
            source_name=snapshot.source_name,
            sha256=snapshot.sha256,
            material_id=snapshot.material_id,
            media_type=snapshot.media_type,
            workbook=wb_facts,
            error_code=wb_facts.error_code,
        )

    if snapshot.media_type in {"image/png", "image/jpeg"}:
        parts = getattr(view, "parts", ()) if view is not None else ()
        img_part = next((p for p in parts if p.binary), None)
        binary = img_part.binary if img_part is not None else Path(snapshot.snapshot_path).read_bytes()
        sha = img_part.binary_sha256 if img_part is not None else hashlib.sha256(binary).hexdigest()
        return DocumentFacts(
            source_name=snapshot.source_name,
            sha256=snapshot.sha256,
            material_id=snapshot.material_id,
            media_type=snapshot.media_type,
            pages=(PageFact(1, None, binary, snapshot.media_type, sha),),
        )

    # PDF: 按页合并看得见的文字层与页面图像（页码集合仍取“有文字或有页图”的页）
    page_images: dict[int, tuple[bytes, str, str]] = {}
    for part in getattr(view, "parts", ()) if view is not None else ():
        page_no = part.page_number or 1
        if part.kind == "page_image" and part.binary:
            page_images[page_no] = (
                part.binary,
                part.media_type,
                part.binary_sha256 or hashlib.sha256(part.binary).hexdigest(),
            )
    page_texts: dict[int, str] = {
        pno: text
        for pno, text in extract_visible_pdf_texts(snapshot.snapshot_path).items()
        if text
    }
    all_pages = sorted(set(page_texts) | set(page_images))
    pages = tuple(
        PageFact(
            page_number=pno,
            text=page_texts.get(pno),
            image_bytes=page_images[pno][0] if pno in page_images else None,
            image_media_type=page_images[pno][1] if pno in page_images else None,
            image_sha256=page_images[pno][2] if pno in page_images else None,
        )
        for pno in all_pages
    )
    return DocumentFacts(
        source_name=snapshot.source_name,
        sha256=snapshot.sha256,
        material_id=snapshot.material_id,
        media_type=snapshot.media_type,
        pages=pages,
    )


def collect_batch_facts(
    snapshots: tuple[Any, ...],
    *,
    policy: Mapping[str, Any] | None = None,
) -> BatchFacts:
    """汇总全部输入快照的 S1 中立事实，保留重复与跨槽冲突标识。"""
    policy_obj = policy or load_policy()
    roles_by_sha: dict[str, set[str]] = {}
    for snap in snapshots:
        roles_by_sha.setdefault(snap.sha256, set()).add(snap.material_id)
    conflicts = tuple(
        (sha, tuple(sorted(roles)))
        for sha, roles in sorted(roles_by_sha.items())
        if len(roles) > 1
    )

    seen_key: set[tuple[str, str]] = set()
    invoices: list[WorkbookFacts] = []
    decls: list[DocumentFacts] = []
    companies: list[WorkbookFacts] = []
    factories: list[WorkbookFacts] = []
    unreadable: list[tuple[str, str, str]] = []

    for snap in snapshots:
        key = (snap.material_id, snap.sha256)
        if key in seen_key:
            continue
        seen_key.add(key)
        if snap.material_id == "declarations":
            doc = extract_declaration_facts(snap, policy=policy_obj)
            decls.append(doc)
            if doc.error_code:
                unreadable.append((snap.material_id, snap.source_name, doc.error_code))
        else:
            wb = extract_snapshot_workbook_facts(snap, policy=policy_obj)
            if wb.error_code:
                unreadable.append((snap.material_id, snap.source_name, wb.error_code))
            if snap.material_id == "invoice_records":
                invoices.append(wb)
            elif snap.material_id == "company_master":
                companies.append(wb)
            elif snap.material_id == "factory_master":
                factories.append(wb)

    return BatchFacts(
        invoice_workbooks=tuple(invoices),
        declarations=tuple(decls),
        company_masters=tuple(companies),
        factory_masters=tuple(factories),
        cross_slot_conflicts=conflicts,
        unreadable_sources=tuple(unreadable),
    )
