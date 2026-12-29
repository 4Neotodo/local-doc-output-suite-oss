"""从固定原簿底座生成；比较视图不参与原格复制。"""
from __future__ import annotations
from copy import copy, deepcopy
from datetime import date, datetime
from decimal import Decimal
from math import ceil
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from xml.etree import ElementTree as ET
import posixpath
import re
import unicodedata
import uuid
import warnings

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.comments import Comment
from openpyxl.formula import Tokenizer
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, coordinate_to_tuple, get_column_letter, range_boundaries
from openpyxl.workbook.properties import CalcProperties
from local_doc_output.phase_b.workspaces import replace_file
from .business import FIELDS, HEADERS, PayableUserError, amount, currency, norm, split_amount_currency, text, flag_rows
from .corrections import same_value, _is_paid_status, payment_change_warning
from .history import EXTRA_FIELDS, inspect_history, excluded_shared_evidence, build_shared_group
from .workbook_transfer import _column_dimension

ALIASES = {"收款账户列": "收款账户", "收款户名列": "收款户名", "转账金额列": "转账金额",
           "备注列": "备注", "收款银行列": "收款银行", "收款银行支行列": "收款银行支行", "币种": "币别",
           "订单号": "销售订单号", "邮件": "邮件标题"}
CRITICAL_TYPO_FIELDS = frozenset({"amount", "account", "payee", "bank", "branch", "currency"})
BATCH_COLORS = (
    {"base": "FFF2E6", "yellow": "F8C690", "red": "F0A05A"},
    {"base": "EEF7EA", "yellow": "B9DDA6", "red": "86BF6B"},
)
BATCH_BY_COLOR = {color: index for index, palette in enumerate(BATCH_COLORS) for color in palette.values()}
HISTORY_COLORS = {"red": "FFC7CE", "yellow": "FFEB9C"}
MARK_RANK = {palette[level]: rank for palette in (*BATCH_COLORS, HISTORY_COLORS)
             for rank, level in enumerate(("yellow", "red"), 1)}
REMARK_ALIGNMENT = Alignment(horizontal="left", vertical="center", wrap_text=False)
DEFAULT_WIDTHS = (28, 26, 32, 15, 16, 20, 34, 36, 20, 12, 18, 22, 16, 30, 32, 42, 18, 96, 110)
MERGEABLE_EMAIL_FIELDS = frozenset({
    "requested_at", "requester", "supplier", "account", "payee", "payment_header",
    "payment_time", "fee_type", "bank", "branch", "source_mailbox", "email_subject",
})
FIELD_BY_HEADER = dict(zip(HEADERS, FIELDS))
FORMAL_RECOVERY_HINT = (
    "请在“结果 → 历史版本与恢复”恢复保存后的完整备份，或在“工作区管理 → 在新位置全新开始”新建工作区后"
    "将原表放入“项目与材料 → 历史应付明细导入”目录迁入，原表不会被覆盖"
)


def load_preserved_book(path):
    """读取时已明确报告会丢弃的对象不能在保存时静默消失。"""
    with warnings.catch_warnings(record=True) as observed:
        warnings.simplefilter("always")
        book = load_workbook(path, data_only=False, keep_links=True, rich_text=True)
    dropped = [str(value.message) for value in observed if any(
        word in str(value.message).lower() for word in ("will be removed", "will be lost", "not supported", "cannot be read"))]
    if dropped:
        book.close()
        raise PayableUserError(Path(path).name + " 含本次读写器明确不能保留的对象：" + "；".join(dropped)
            + "。原件保留，本份未迁入；请在Excel核对并另存处理副本后重试，不要覆盖原件。")
    return book


def _last_nonempty_row(sheet, start_row=1):
    last = start_row
    for row in sheet.iter_rows(min_row=start_row):
        if any(cell.value is not None and cell.value != "" for cell in row):
            last = row[0].row
    # 与实际内容相交的连通合并区不能被追加切开；不计纯格式空白尾部。
    while True:
        extended = max([last] + [area.max_row for area in sheet.merged_cells.ranges if area.min_row <= last])
        if extended == last:
            return last
        last = extended


def read_rows(path, *, strict=False, return_meta=False, mapping=None, descriptor=None, service=None):
    rows, meta = inspect_history(path, mapping=mapping, descriptor=descriptor, service=service)
    return (rows, meta) if return_meta else rows


def _inspect_sheet(book, *, strict=False, source=""):
    """兼容既有包内调用；只有第一表参与，不重排/删除用户列。"""
    sheet = book.worksheets[0]
    candidates = []
    for cells in sheet.iter_rows():
        found = {}
        for cell in cells:
            header = ALIASES.get(text(cell.value), text(cell.value))
            if header in FIELD_BY_HEADER:
                found.setdefault(FIELD_BY_HEADER[header], []).append(cell.column)
        if found:
            candidates.append((len(found), cells[0].row, found))
    if not candidates:
        return sheet, 1, {}, HEADERS
    best = max(x[0] for x in candidates)
    tops = [x for x in candidates if x[0] == best]
    # 重复表头的最上面一条是版面表头，不为歧义源列选“第一列”。
    _, header_row, found = tops[0]
    columns = {field: cols[0] for field, cols in found.items() if len(cols) == 1}
    missing = tuple(header for field, header in zip(FIELDS, HEADERS) if field not in columns)
    return sheet, header_row, columns, missing


def sheet_and_columns(book, *, strict=False, source=""):
    sheet, _, columns, _ = _inspect_sheet(book, strict=strict, source=source)
    return sheet, columns


def _new_book():
    book = Workbook()
    sheet = book.worksheets[0]
    sheet.title = "应付明细表"
    sheet.append(HEADERS)
    for index, width in enumerate(DEFAULT_WIDTHS, 1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    for cell in sheet[1]:
        cell.fill = PatternFill("solid", fgColor="17365D")
        cell.font = Font(name="微软雅黑", size=14, bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    sheet.row_dimensions[1].height = 38
    sheet.freeze_panes = "D2"
    sheet.sheet_view.showGridLines = False
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A3
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.print_title_rows = "1:1"
    sheet.print_title_cols = "A:C"
    return book, {"header_row": 1, "sheet_title": sheet.title,
                  "columns": {field: i + 1 for i, field in enumerate(FIELDS)}, "data_ranges": []}


def ensure_write_columns(sheet, columns, header_row, required=FIELDS):
    """只新增需要写入的规格字段；旧歧义列和自用列原位保留。"""
    columns = dict(columns)
    used = {text(cell.value) for cell in sheet[header_row] if cell.value is not None}
    for field in required:
        if field in columns:
            continue
        label = HEADERS[FIELDS.index(field)]
        name = label if label not in used else label + "（自动填写）"
        stem = name
        suffix = 2
        while name in used:
            name = f"{stem}({suffix})"
            suffix += 1
        col = sheet.max_column + 1
        cell = sheet.cell(header_row, col, name)
        cell.font = Font(name="微软雅黑", size=14, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="17365D")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        if _column_dimension(sheet, col) is None:
            sheet.column_dimensions[get_column_letter(col)].width = DEFAULT_WIDTHS[FIELDS.index(field)]
        columns[field] = col
        used.add(name)
    return columns


def _prune_empty_tail_columns(sheet, header_row, columns):
    """清理纯空无头无隐藏属性的尾部空列，保留分组列宽定义，不调用 delete_cols。"""
    active = set(columns.values())
    for cell in sheet._cells.values():
        if (cell.value is not None and cell.value != "") or cell.comment is not None or cell.hyperlink is not None:
            active.add(cell.column)
    for rng in sheet.merged_cells.ranges:
        active.update(range(rng.min_col, rng.max_col + 1))
    for col in range(1, sheet.max_column + 1):
        dim = _column_dimension(sheet, col)
        if dim is not None and dim.hidden:
            active.add(col)
    last_active = max(active, default=0)
    for point in [pt for pt in sheet._cells if pt[1] > last_active]:
        del sheet._cells[point]
    for key, dim in list(sheet.column_dimensions.items()):
        try:
            col_idx = dim.min or column_index_from_string(key)
            col_max = dim.max or col_idx
        except (TypeError, ValueError):
            continue
        if col_max == col_idx and col_idx > last_active:
            del sheet.column_dimensions[key]


_A1_CELL_RE = re.compile(r"(\$?)([A-Za-z]{1,3})(\$?)([1-9][0-9]*)\Z")
_COL_ONLY_RE = re.compile(r"(\$?)([A-Za-z]{1,3})(?::(\$?)([A-Za-z]{1,3}))?\Z")


def _remap_coord_str(coord, col_map, header_row):
    if not col_map or not coord:
        return coord
    try:
        r, c = coordinate_to_tuple(text(coord))
    except (TypeError, ValueError):
        return coord
    if r >= header_row and c in col_map:
        return f"{get_column_letter(col_map[c])}{r}"
    return coord


def _remap_main_ref_address(address, col_map, header_row):
    pieces = address.split(":")
    if len(pieces) in (1, 2):
        cells = []
        ok = True
        for piece in pieces:
            m = _A1_CELL_RE.fullmatch(piece)
            if m is None:
                ok = False
                break
            cabs, letters, rabs, row_s = m.groups()
            cells.append((column_index_from_string(letters), int(row_s), bool(cabs), bool(rabs)))
        if ok:
            if len(cells) == 1:
                c, r, ca, ra = cells[0]
                if r >= header_row and c in col_map:
                    c = col_map[c]
                return ("$" if ca else "") + get_column_letter(c) + ("$" if ra else "") + str(r)
            (c1, r1, ca1, ra1), (c2, r2, ca2, ra2) = cells
            if r2 < header_row:
                return address
            if r1 >= header_row:
                if c1 == c2 and c1 in col_map:
                    nc1 = nc2 = col_map[c1]
                elif (all(c in col_map for c in range(c1, c2 + 1))
                      and all(col_map[c] == col_map[c1] + (c - c1) for c in range(c1, c2 + 1))):
                    nc1, nc2 = col_map[c1], col_map[c2]
                else:
                    return address
                return (f"{'$' if ca1 else ''}{get_column_letter(nc1)}{'$' if ra1 else ''}{r1}:"
                        f"{'$' if ca2 else ''}{get_column_letter(nc2)}{'$' if ra2 else ''}{r2}")
            return address
    m_col = _COL_ONLY_RE.fullmatch(address)
    if m_col:
        ca1, let1, ca2, let2 = m_col.groups()
        c1 = column_index_from_string(let1)
        if let2 is None:
            nc1 = col_map.get(c1, c1)
            return ("$" if ca1 else "") + get_column_letter(nc1)
        c2 = column_index_from_string(let2)
        if c1 == c2 and c1 in col_map:
            nc = col_map[c1]
            return f"{'$' if ca1 else ''}{get_column_letter(nc)}:{'$' if ca2 else ''}{get_column_letter(nc)}"
        if (all(c in col_map for c in range(c1, c2 + 1))
                and all(col_map[c] == col_map[c1] + (c - c1) for c in range(c1, c2 + 1))):
            return (f"{'$' if ca1 else ''}{get_column_letter(col_map[c1])}:"
                    f"{'$' if ca2 else ''}{get_column_letter(col_map[c2])}")
    return address


def _rewrite_formula_cols(source, *, sheet_title, same_sheet, col_map, header_row):
    if not col_map or not isinstance(source, str) or not source:
        return source
    had_equals = source.startswith("=")
    try:
        tokens = Tokenizer(source if had_equals else "=" + source).items
    except Exception:
        return source
    # Also rewrite HYPERLINK("#...") internal jump literals
    for idx, tok in enumerate(tokens):
        if not (tok.type == "FUNC" and tok.subtype == "OPEN"
                and tok.value[:-1].rsplit(".", 1)[-1].upper() == "HYPERLINK"):
            continue
        arg, depth = [], 0
        for part in tokens[idx + 1:]:
            if depth == 0 and (part.type == "SEP" and part.subtype == "ARG"
                               or part.type == "FUNC" and part.subtype == "CLOSE"):
                break
            if part.subtype == "OPEN":
                depth += 1
            elif part.subtype == "CLOSE":
                depth -= 1
            if part.type != "WHITE-SPACE":
                arg.append(part)
        if len(arg) == 1 and arg[0].type == "OPERAND" and arg[0].subtype == "TEXT":
            lit = arg[0].value[1:-1].replace('""', '"')
            if lit.startswith("#"):
                updated = _rewrite_formula_cols(
                    "=" + lit[1:], sheet_title=sheet_title, same_sheet=same_sheet,
                    col_map=col_map, header_row=header_row,
                )[1:]
                arg[0].value = '"' + ("#" + updated).replace('"', '""') + '"'
    out = []
    for tok in tokens:
        if tok.type != "OPERAND" or tok.subtype != "RANGE":
            out.append(tok.value)
            continue
        val = tok.value
        if "[" in val or "]" in val:
            out.append(val)
            continue
        if "!" in val:
            raw_title, addr = val.rsplit("!", 1)
            clean = raw_title[1:-1].replace("''", "'") if raw_title.startswith("'") and raw_title.endswith("'") else raw_title
            if clean.casefold() != sheet_title.casefold():
                out.append(val)
                continue
            out.append(raw_title + "!" + _remap_main_ref_address(addr, col_map, header_row))
        else:
            out.append(_remap_main_ref_address(val, col_map, header_row) if same_sheet else val)
    rendered = "".join(out)
    return ("=" if had_equals else "") + rendered


def _rewrite_hyperlink_cols(link, *, sheet_title, same_sheet, col_map, header_row):
    if link is None or not col_map:
        return link
    res = copy(link)
    if res.target and not res.target.startswith("#"):
        return res
    for attr in ("target", "location"):
        raw = getattr(res, attr, None)
        if not raw:
            continue
        if attr == "target" and not raw.startswith("#"):
            continue
        body = raw[1:] if raw.startswith("#") else raw
        updated = _rewrite_formula_cols(
            "=" + body, sheet_title=sheet_title, same_sheet=same_sheet,
            col_map=col_map, header_row=header_row,
        )[1:]
        setattr(res, attr, ("#" if raw.startswith("#") else "") + updated)
    return res


def _copy_col_dim_attrs(src_dim, dst_dim, dim_names):
    for k in dim_names:
        setattr(dst_dim, k, getattr(src_dim, k))
    if src_dim.has_style:
        dst_dim.font = copy(src_dim.font)
        dst_dim.number_format = src_dim.number_format


def _apply_aligned_main_column_dimensions(sheet, old_max_col, col_map, header_row, total_cols):
    dim_names = ("width", "hidden", "outlineLevel", "collapsed", "bestFit")
    tail_groups = []
    preserved_spans = []
    covered_dst = set()
    explicit_src_dims = {}
    last_src = max(col_map, default=0)
    for key, dim in list(sheet.column_dimensions.items()):
        try:
            c_min = dim.min or column_index_from_string(key)
            c_max = dim.max or c_min
        except (TypeError, ValueError):
            continue
        if c_max >= 16384 and c_min > last_src:
            tail_groups.append(copy(dim))
        elif (c_max > c_min
              and all(c in col_map and col_map[c] == col_map[c_min] + (c - c_min) for c in range(c_min, c_max + 1))):
            dst_min, dst_max = col_map[c_min], col_map[c_max]
            preserved_spans.append((dst_min, dst_max, copy(dim)))
            covered_dst.update(range(dst_min, dst_max + 1))
        else:
            dim_copy = copy(dim)
            for c in range(c_min, c_max + 1):
                if c in col_map:
                    explicit_src_dims[c] = dim_copy
    sheet.column_dimensions.clear()
    for dst_min, dst_max, src_dim in preserved_spans:
        target = sheet.column_dimensions[get_column_letter(dst_min)]
        _copy_col_dim_attrs(src_dim, target, dim_names)
        target.min = dst_min
        target.max = dst_max
    inv_map = {v: k for k, v in col_map.items()}
    for dst_c in range(1, total_cols + 1):
        if dst_c in covered_dst:
            continue
        letter = get_column_letter(dst_c)
        src_c = inv_map.get(dst_c)
        if src_c is not None:
            if src_c in explicit_src_dims:
                src_dim = explicit_src_dims[src_c]
                target = sheet.column_dimensions[letter]
                _copy_col_dim_attrs(src_dim, target, dim_names)
                if src_dim.min is not None and src_dim.max is not None and src_dim.min == src_dim.max:
                    target.min = dst_c
                    target.max = dst_c
        elif 1 <= dst_c <= len(DEFAULT_WIDTHS):
            sheet.column_dimensions[letter].width = DEFAULT_WIDTHS[dst_c - 1]
    for idx, gdim in enumerate(tail_groups):
        new_min = total_cols + 1 + idx
        if new_min > 16384:
            break
        target = sheet.column_dimensions[get_column_letter(new_min)]
        _copy_col_dim_attrs(gdim, target, dim_names)
        target.min = new_min
        target.max = 16384


def _remap_meta_coords(mapping, col_map, header_row, sheet_title):
    if not isinstance(mapping, dict) or not col_map:
        return
    for rel in mapping.get("shared", ()):
        if not isinstance(rel, dict):
            continue
        if rel.get("anchor"):
            rel["anchor"] = _remap_coord_str(rel["anchor"], col_map, header_row)
        for ref in rel.get("refs", ()):
            if isinstance(ref, dict) and ref.get("sheet") in (None, "", sheet_title):
                for key in ("cell", "header_ref"):
                    if ref.get(key):
                        ref[key] = _remap_coord_str(ref[key], col_map, header_row)
    for exc in mapping.get("excluded_ranges", ()):
        if isinstance(exc, dict):
            for ref in exc.get("refs", ()):
                if isinstance(ref, dict) and ref.get("sheet") in (None, "", sheet_title):
                    for key in ("cell", "header_ref"):
                        if ref.get(key):
                            ref[key] = _remap_coord_str(ref[key], col_map, header_row)
    for rc in mapping.get("row_currencies", ()):
        if isinstance(rc, dict):
            for ref in rc.get("refs", ()):
                if isinstance(ref, dict) and ref.get("sheet") in (None, "", sheet_title):
                    for key in ("cell", "header_ref"):
                        if ref.get(key):
                            ref[key] = _remap_coord_str(ref[key], col_map, header_row)


def _align_columns_to_standard_template(book, sheet, header_row, columns, *,
                                        meta=None, entries=(), invalidated_shared=None,
                                        has_base_history=False):
    """对齐主表前 19 列为标准模板顺序，非标准列按原相对顺序后置至 T+，并改写公式/超链接/坐标。"""
    bound_std = {f: c for f, c in columns.items() if f in FIELDS and type(c) is int and c >= 1}
    if header_row < 1 or not bound_std:
        return columns, None, {}
    mapping = (meta or {}).get("mapping") or {}
    extra_cols_map = {
        f: info.get("column")
        for f, info in mapping.get("columns", {}).items()
        if f in EXTRA_FIELDS and isinstance(info, dict) and type(info.get("column")) is int
    }
    bound_src_vals = set(bound_std.values())
    active_extra_set = set(extra_cols_map.values()) - bound_src_vals
    for cell in sheet._cells.values():
        if cell.column in bound_src_vals or cell.row < header_row:
            continue
        if (cell.value is not None and cell.value != "") or cell.comment is not None or cell.hyperlink is not None:
            active_extra_set.add(cell.column)
    for rng in sheet.merged_cells.ranges:
        if rng.max_row >= header_row:
            for c in range(rng.min_col, rng.max_col + 1):
                if c not in bound_src_vals:
                    active_extra_set.add(c)
    for c in range(1, sheet.max_column + 1):
        if c in bound_src_vals:
            continue
        dim = _column_dimension(sheet, c)
        if dim is not None and dim.hidden:
            active_extra_set.add(c)
    active_extra = sorted(active_extra_set)
    col_map = {}
    for idx, field in enumerate(FIELDS, start=1):
        if field in bound_std:
            col_map[bound_std[field]] = idx
    for offset, src_c in enumerate(active_extra, start=len(FIELDS) + 1):
        col_map[src_c] = offset
    total_cols = len(FIELDS) + len(active_extra)
    new_columns = {field: idx for idx, field in enumerate(FIELDS, start=1)}
    new_extra = {f: col_map[c] for f, c in extra_cols_map.items() if c in col_map}

    already_aligned = (
        len(bound_std) == len(FIELDS)
        and all(col_map.get(c) == c for c in col_map)
        and sheet.max_column <= total_cols
        and tuple(text(sheet.cell(header_row, idx).value) for idx in range(1, len(FIELDS) + 1)) == HEADERS
    )
    if already_aligned:
        return new_columns, None, new_extra

    old_max_col = sheet.max_column
    # 快照合并区（min_row >= header_row）
    merges_to_move = [rng for rng in list(sheet.merged_cells.ranges) if rng.min_row >= header_row]
    merge_spans = [(rng.min_row, rng.max_row, rng.min_col, rng.max_col) for rng in merges_to_move]
    for rng in merges_to_move:
        try:
            sheet.unmerge_cells(str(rng))
        except KeyError:
            sheet.merged_cells.remove(rng)

    # 快照并清理 r >= header_row 的单元格
    captured = {}
    for pt in [pt for pt in sheet._cells if pt[0] >= header_row]:
        cell = sheet._cells.pop(pt)
        if isinstance(cell, MergedCell):
            continue
        captured[pt] = (
            copy(cell.value), cell.data_type,
            copy(cell.font) if cell.has_style else None,
            copy(cell.fill) if cell.has_style else None,
            copy(cell.border) if cell.has_style else None,
            copy(cell.alignment) if cell.has_style else None,
            copy(cell.protection) if cell.has_style else None,
            cell.number_format, cell.quotePrefix, cell.pivotButton,
            copy(cell.comment) if cell.comment else None,
            copy(cell.hyperlink) if cell.hyperlink else None,
        )
    is_standard_main = _is_standard_styled_main_sheet(sheet, header_row)
    for (r, src_c), payload in captured.items():
        dst_c = col_map.get(src_c)
        if dst_c is None:
            continue
        dst = sheet.cell(r, dst_c)
        val, dtype, fnt, fl, brd, aln, prt, numfmt, qp, pb, cmt, hl = payload
        dst.value = val
        dst.data_type = dtype
        if fnt is not None:
            dst.font = fnt
        if fl is not None:
            dst.fill = fl
        if brd is not None:
            dst.border = brd
        if aln is not None:
            dst.alignment = aln
        if prt is not None:
            dst.protection = prt
        dst.number_format = numfmt
        dst.quotePrefix = qp
        dst.pivotButton = pb
        dst.comment = cmt
        dst.hyperlink = hl

    # 写入规范表头并消歧后置非标准列表头
    std_header_set = set(HEADERS) | set(ALIASES)
    used_extra_headers = set(HEADERS)
    last_data_row = max((r for r, _ in captured if r > header_row), default=header_row)
    for idx, (field, label) in enumerate(zip(FIELDS, HEADERS), start=1):
        hcell = sheet.cell(header_row, idx)
        hcell.value = label
        hcell.data_type = "s"
        if field not in bound_std:
            hcell.fill = PatternFill("solid", fgColor="17365D")
            hcell.font = Font(name="微软雅黑", size=14, bold=True, color="FFFFFF")
            hcell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            if (is_standard_main or has_base_history) and last_data_row > header_row:
                for rn in range(header_row + 1, last_data_row + 1):
                    dcell = sheet.cell(rn, idx)
                    if not isinstance(dcell, MergedCell) and dcell.value is None and dcell.comment is None and dcell.hyperlink is None:
                        _apply_standard_data_cell_style(dcell)
    for offset, src_c in enumerate(active_extra, start=len(FIELDS) + 1):
        hcell = sheet.cell(header_row, offset)
        raw_h = text(hcell.value)
        if raw_h:
            candidate = raw_h
            if raw_h in std_header_set or raw_h in used_extra_headers:
                candidate = f"{raw_h}（原{get_column_letter(src_c)}列）"
            stem, suffix = candidate, 2
            while candidate in used_extra_headers:
                candidate = f"{stem}({suffix})"
                suffix += 1
            if candidate != raw_h:
                hcell.value = candidate
                hcell.data_type = "s"
            used_extra_headers.add(candidate)

    _apply_aligned_main_column_dimensions(sheet, old_max_col, col_map, header_row, total_cols)

    # 恢复非 history_flatten 路径的合并区（base_history 紧接着会统一展平）
    for r0, r1, c0, c1 in merge_spans:
        if c0 in col_map and c1 in col_map:
            nc0, nc1 = col_map[c0], col_map[c1]
            if c0 == c1:
                sheet.merge_cells(start_row=r0, start_column=nc0, end_row=r1, end_column=nc1)
            elif all(c in col_map and col_map[c] == nc0 + (c - c0) for c in range(c0, c1 + 1)):
                sheet.merge_cells(start_row=r0, start_column=nc0, end_row=r1, end_column=nc1)

    # 改写全簿公式、超链接及主表数据验证引用
    for ws in book.worksheets:
        same_sheet = ws is sheet
        for cell in ws._cells.values():
            if isinstance(cell, MergedCell):
                continue
            if cell.data_type == "f" and isinstance(cell.value, str):
                cell.value = _rewrite_formula_cols(
                    cell.value, sheet_title=sheet.title, same_sheet=same_sheet,
                    col_map=col_map, header_row=header_row,
                )
            if cell.hyperlink is not None:
                cell.hyperlink = _rewrite_hyperlink_cols(
                    cell.hyperlink, sheet_title=sheet.title, same_sheet=same_sheet,
                    col_map=col_map, header_row=header_row,
                )
    for dv in sheet.data_validations.dataValidation:
        if dv.sqref:
            remapped_areas = []
            for area in dv.sqref.ranges:
                if area.max_row >= header_row and area.min_col == area.max_col and area.min_col in col_map:
                    nc = col_map[area.min_col]
                    remapped_areas.append(f"{get_column_letter(nc)}{area.min_row}:{get_column_letter(nc)}{area.max_row}")
                else:
                    remapped_areas.append(str(area))
            dv.sqref = " ".join(remapped_areas)
        for fname in ("formula1", "formula2"):
            fval = getattr(dv, fname, None)
            if isinstance(fval, str) and fval:
                setattr(dv, fname, _rewrite_formula_cols(
                    fval, sheet_title=sheet.title, same_sheet=True,
                    col_map=col_map, header_row=header_row,
                ))
    if not has_base_history and sheet.auto_filter.ref and sheet.auto_filter.filterColumn:
        try:
            af_left = range_boundaries(sheet.auto_filter.ref)[0] or 1
        except (TypeError, ValueError):
            af_left = 1
        kept_fcs = []
        for fc in sheet.auto_filter.filterColumn:
            src_col = af_left + int(fc.colId)
            if src_col in col_map:
                fc.colId = col_map[src_col] - af_left
                kept_fcs.append(fc)
        sheet.auto_filter.filterColumn = kept_fcs

    # 同步更新 metadata 与 entries 坐标
    _remap_meta_coords(mapping, col_map, header_row, sheet.title)
    for item in entries:
        if not item.get("base_history"):
            continue
        for shared in item.get("shared_amounts", ()):
            if shared.get("anchor"):
                shared["anchor"] = _remap_coord_str(shared["anchor"], col_map, header_row)
        for row in [item["row"], *item.get("group_rows", ())]:
            if row.get("_amount_anchor"):
                row["_amount_anchor"] = _remap_coord_str(row["_amount_anchor"], col_map, header_row)
            sg = row.get("_shared_group")
            if isinstance(sg, dict) and sg.get("anchor"):
                sg["anchor"] = _remap_coord_str(sg["anchor"], col_map, header_row)
            sc = row.get("_source_cells")
            if isinstance(sc, dict):
                for fld, ccoord in list(sc.items()):
                    sc[fld] = _remap_coord_str(ccoord, col_map, header_row)
    if invalidated_shared:
        updated_inv = {_remap_coord_str(a, col_map, header_row) for a in invalidated_shared}
        invalidated_shared.clear()
        invalidated_shared.update(updated_inv)

    return new_columns, col_map, new_extra


def _apply_history_currency_and_amount_cells(sheet, by_row, columns):
    """对历史业务行在工作表中拆出连写币种金额并补填标准币别代码。"""
    amt_col = columns.get("amount")
    curr_col = columns.get("currency")
    for rownum, row in by_row.items():
        if "currency" in row.get("_comparison_unknown", ()):
            continue
        amt_curr = ""
        if amt_col is not None:
            acell = sheet.cell(rownum, amt_col)
            if not isinstance(acell, MergedCell) and acell.data_type != "f" and isinstance(acell.value, str):
                amt_str, amt_curr = split_amount_currency(acell.value)
                if amt_str:
                    acell.value = Decimal(amt_str)
                    acell.number_format = "#,##0.00;[Red](#,##0.00)"
        if curr_col is not None:
            ccell = sheet.cell(rownum, curr_col)
            if not isinstance(ccell, MergedCell) and ccell.data_type != "f":
                curr_val = currency(row.get("currency")) or amt_curr or currency(ccell.value) or "CNY"
                ccell.value = curr_val
                ccell.data_type = "s"
                ccell.number_format = "@"


def _fill_bound_blank_headers(sheet, header_row, columns):
    """为通过数据实证语义绑定的空白表头补写标准列名。"""
    used = {
        text(sheet.cell(header_row, c).value)
        for c in range(1, sheet.max_column + 1)
        if text(sheet.cell(header_row, c).value)
    }
    for field, col in columns.items():
        if field not in FIELDS:
            continue
        cell = sheet.cell(header_row, col)
        if text(cell.value) == "":
            label = HEADERS[FIELDS.index(field)]
            name = label if label not in used else label + "（自动补写）"
            stem, suffix = name, 2
            while name in used:
                name = f"{stem}({suffix})"
                suffix += 1
            cell.value = name
            cell.data_type = "s"
            used.add(name)


def _copy_cell_payload(src, dst):
    dst.value = copy(src.value)
    dst.data_type = src.data_type
    dst.number_format = src.number_format
    dst.quotePrefix = src.quotePrefix
    dst.pivotButton = src.pivotButton
    dst.hyperlink = copy(src.hyperlink) if src.hyperlink else None


def _is_plain_text_cell(cell):
    return (cell.data_type != "f"
            and isinstance(cell.value, str)
            and not cell.value.startswith("="))


def _shared_amount_comment(r0, r1, keep_row, amount_col, anchor_val, *, single_record=False):
    col_letter = get_column_letter(amount_col)
    if single_record:
        return (f"原合并金额归属第{keep_row}行（第{r0}～{r1}行共 {text(anchor_val)}），"
                f"金额仅保留在{col_letter}{keep_row}，本行不重复计入。")
    return (f"原合并共享金额（第{r0}～{r1}行共 {text(anchor_val)}），"
            f"金额仅保留在{col_letter}{keep_row}，不重复计入汇总。")


def _flatten_merge_span(sheet, r0, r1, c0, c1, columns, *, shared_lookup=None):
    if r1 <= r0:
        return
    amount_col = columns.get("amount")
    bound_non_amount = {c for f, c in columns.items() if f != "amount"}
    anchor = sheet.cell(r0, c0)
    if amount_col is not None and c0 == amount_col:
        anchor_coord = f"{get_column_letter(amount_col)}{r0}"
        info = (shared_lookup or {}).get(anchor_coord, {})
        owner = info.get("owner_row")
        is_single = info.get("kind") == "single_record" and type(owner) is int and r0 <= owner <= r1
        keep_row = owner if is_single else r0
        anchor_val = anchor.value
        anchor_dtype = anchor.data_type
        anchor_fmt = anchor.number_format
        anchor_qp = anchor.quotePrefix
        anchor_pb = anchor.pivotButton
        anchor_hl = copy(anchor.hyperlink) if anchor.hyperlink else None
        anchor_cmt = copy(anchor.comment) if anchor.comment else None
        for r in range(r0, r1 + 1):
            cell = sheet.cell(r, amount_col)
            cell.value = None
            cell.comment = None
            cell.hyperlink = None
        keeper = sheet.cell(keep_row, amount_col)
        keeper.value = copy(anchor_val)
        keeper.data_type = anchor_dtype
        keeper.number_format = anchor_fmt
        keeper.quotePrefix = anchor_qp
        keeper.pivotButton = anchor_pb
        keeper.hyperlink = anchor_hl
        keeper.comment = anchor_cmt
        if anchor_val is not None and anchor_val != "":
            note = _shared_amount_comment(r0, r1, keep_row, amount_col, anchor_val, single_record=is_single)
            for r in range(r0, r1 + 1):
                if r != keep_row:
                    sheet.cell(r, amount_col).comment = Comment(note, "应付明细")
    elif c0 in bound_non_amount:
        if anchor.data_type != "f" and anchor.value is not None and anchor.value != "":
            for r in range(r0 + 1, r1 + 1):
                _copy_cell_payload(anchor, sheet.cell(r, c0))
    else:
        if _is_plain_text_cell(anchor) and anchor.value != "":
            for r in range(r0 + 1, r1 + 1):
                _copy_cell_payload(anchor, sheet.cell(r, c0))


def request_merge_spans(sheet, spans, columns):
    """原表已合并、且属于同一封请款的相邻行，填齐后仍按原范围合回去（不含金额）。"""
    allowed = {columns[k] for k in MERGEABLE_EMAIL_FIELDS if k in columns}
    identity = [columns[k] for k in ("email_subject", "requested_at", "source_mailbox") if k in columns]
    result = set()
    if "email_subject" not in columns:
        return result
    for r0, r1, c0, c1 in spans:
        if c0 != c1 or c0 not in allowed:
            continue
        start = r0
        for r in range(r0, r1 + 1):
            same = r < r1 and text(sheet.cell(r, columns["email_subject"]).value) and all(
                sheet.cell(r, c).value == sheet.cell(r + 1, c).value for c in identity)
            if not same:
                if r > start:
                    result.add((start, r, c0))
                start = r + 1
    return result


def _flatten_history_merges(sheet, header_row, columns, *, shared_amounts=(), shared_meta=(), invalidated_shared=()):
    """取消主表数据区合并单元格；金额列仅保留首行/唯一归属行并在从属行写共用批注。返回待合回的范围。"""
    shared_lookup = {}
    for item in shared_amounts:
        anchor = item.get("anchor")
        if anchor and anchor not in invalidated_shared:
            shared_lookup[anchor] = item
    for item in shared_meta:
        if isinstance(item, dict):
            anchor = item.get("anchor")
            if anchor and anchor not in shared_lookup and anchor not in invalidated_shared:
                if item.get("kind") != "single_record":
                    shared_lookup[anchor] = item
    merges = [rng for rng in list(sheet.merged_cells.ranges) if rng.min_row > header_row]
    spans = []
    for rng in merges:
        spans.append((rng.min_row, rng.max_row, rng.min_col, rng.max_col))
        try:
            sheet.unmerge_cells(str(rng))
        except KeyError:
            sheet.merged_cells.remove(rng)
            for r in range(rng.min_row, rng.max_row + 1):
                for c in range(rng.min_col, rng.max_col + 1):
                    if (r, c) != (rng.min_row, rng.min_col):
                        sheet._cells.pop((r, c), None)
    for r0, r1, c0, c1 in spans:
        _flatten_merge_span(sheet, r0, r1, c0, c1, columns, shared_lookup=shared_lookup)
    return request_merge_spans(sheet, spans, columns)


def _normalize_main_sheet_style(sheet, header_row, columns, *, row_range=None,
                                clear_cf=True, normalize_headers=True, update_view=True,
                                preserve_taller_heights=False):
    """统一主表表头与数据区样式，清除旧 CF 与杂乱底色字色，保留原值类型、格式、公式、批注、链接及隐藏列。"""
    last_col = max([sheet.max_column, *(columns.values())], default=1)
    if clear_cf:
        sheet.conditional_formatting._cf_rules.clear()
    if normalize_headers:
        header_fill = PatternFill("solid", fgColor="17365D")
        header_font = Font(name="微软雅黑", size=14, bold=True, color="FFFFFF")
        header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
        header_border = Border()
        for col in range(1, last_col + 1):
            cell = sheet.cell(header_row, col)
            cell.fill = copy(header_fill)
            cell.font = copy(header_font)
            cell.alignment = copy(header_align)
            cell.border = copy(header_border)
        sheet.row_dimensions[header_row].height = 38
        sheet.row_dimensions[header_row].hidden = False
    if row_range is not None:
        r_start, r_end = row_range
    else:
        r_start, r_end = header_row + 1, max(header_row, sheet.max_row)
        for rd in sheet.row_dimensions.values():
            if rd.hidden:
                rd.hidden = False
    data_font = Font(name="微软雅黑", size=14, color="202C39")
    no_fill = PatternFill()
    data_border = Border(bottom=Side(style="hair", color="DCE3EC"))
    data_align = Alignment(vertical="center", wrap_text=True)
    amount_col = columns.get("amount")
    remark_col = columns.get("remarks")
    if normalize_headers and remark_col:
        sheet.column_dimensions[get_column_letter(remark_col)].width = DEFAULT_WIDTHS[FIELDS.index("remarks")]
    visible_widths = []
    default_w = sheet.sheet_format.defaultColWidth or 13
    for col in range(1, last_col + 1):
        dim = _column_dimension(sheet, col)
        if col == remark_col or (dim is not None and dim.hidden):
            continue
        visible_widths.append((col, max(8, (dim.width if dim and dim.width else default_w) - 2)))
    for rownum in range(r_start, r_end + 1):
        lines = 1
        for col in range(1, last_col + 1):
            cell = sheet.cell(rownum, col)
            if isinstance(cell, MergedCell):
                continue
            cell.font = data_font
            cell.fill = no_fill
            cell.border = data_border
            cell.alignment = REMARK_ALIGNMENT if col == remark_col else data_align
            val = cell.value
            if cell.data_type == "f":
                pass
            elif isinstance(val, (datetime, date)):
                cell.number_format = "yy/mm/dd" if col == columns.get("requested_at") else "yyyy-mm-dd"
            elif isinstance(val, (int, float, Decimal)) and not isinstance(val, bool):
                if col == amount_col or (
                    cell.number_format not in (None, "", "General", "@")
                    and any(ch in str(cell.number_format) for ch in ("0", "#"))
                ):
                    cell.number_format = "#,##0.00;[Red](#,##0.00)"
            elif isinstance(val, str):
                cell.number_format = "@"
        for col, width in visible_widths:
            cell = sheet._cells.get((rownum, col))
            if cell is None or cell.value is None or cell.value == "":
                continue
            val = cell.value
            if cell.data_type == "f":
                display = ""
            elif isinstance(val, datetime):
                display = val.strftime("%Y-%m-%d")
            elif isinstance(val, date):
                display = val.isoformat()
            elif isinstance(val, (int, float, Decimal)) and not isinstance(val, bool):
                display = f"{val:,.2f}" if col == amount_col else str(val)
            else:
                display = text(val)
            if display:
                lines = max(lines, sum(
                    max(1, ceil(sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in line) * 1.62 / width))
                    for line in display.split("\n")
                ))
        target_h = max(36, min(409, lines * 24 + 10))
        if preserve_taller_heights:
            existing_h = sheet.row_dimensions[rownum].height
            if existing_h is not None and existing_h > target_h:
                target_h = min(409, existing_h)
        sheet.row_dimensions[rownum].height = target_h
        sheet.row_dimensions[rownum].hidden = False
    if update_view:
        sheet.freeze_panes = f"A{header_row + 1}"
        sheet.auto_filter.filterColumn.clear()
        sheet.auto_filter.sortState = None
        last_row = max(header_row, _last_nonempty_row(sheet, header_row))
        sheet.auto_filter.ref = f"A{header_row}:{get_column_letter(last_col)}{last_row}"


def _is_standard_styled_main_sheet(sheet, header_row):
    """判定主表是否为已规范化的标准正式表，用于跨批补列基础样式对齐。"""
    if bool(sheet.auto_filter.ref):
        return True
    for cell in sheet[header_row]:
        fill = getattr(cell, "fill", None)
        if fill is not None and getattr(fill, "patternType", None) == "solid":
            fg = getattr(getattr(fill, "fgColor", None), "rgb", None)
            if isinstance(fg, str) and fg.upper().endswith("17365D"):
                return True
    return False


_DATA_FONT = Font(name="微软雅黑", size=14, color="202C39")
_NO_FILL = PatternFill()
_DATA_BORDER = Border(bottom=Side(style="hair", color="DCE3EC"))
_DATA_ALIGNMENT = Alignment(vertical="center", wrap_text=True)


def _apply_standard_data_cell_style(cell):
    """为数据行单元格设置统一的 0.3.0 基础文本样式。"""
    cell.font = copy(_DATA_FONT)
    cell.fill = copy(_NO_FILL)
    cell.border = copy(_DATA_BORDER)
    cell.alignment = copy(_DATA_ALIGNMENT)
    cell.number_format = "@"


def _style_added_blank_rows(sheet, header_row, append_floor, added_cols):
    """跨批新增标准列时，同步初始化已有数据行段中的空白格基础样式。"""
    for rownum in range(header_row + 1, append_floor + 1):
        for col in sorted(added_cols):
            cell = sheet.cell(rownum, col)
            if (isinstance(cell, MergedCell)
                    or (cell.value is not None and cell.value != "")
                    or cell.comment is not None
                    or cell.hyperlink is not None):
                continue
            _apply_standard_data_cell_style(cell)


def _next_batch(sheet, prior, columns):
    for row in range(prior, 1, -1):
        for col in columns.values():
            cell = sheet._cells.get((row, col))
            if cell is not None and cell.fill.patternType == 'solid':
                index = BATCH_BY_COLOR.get(str(cell.fill.fgColor.rgb)[-6:])
                if index is not None:
                    return BATCH_COLORS[1 - index]
    return BATCH_COLORS[0]


def mark_cell(cell, level, *, history=False):
    if history:
        palette = HISTORY_COLORS
    else:
        rgb = str(cell.fill.fgColor.rgb)[-6:]
        index = BATCH_BY_COLOR.get(rgb)
        if index is None:
            return  # 旧版本或人工底色不改。
        palette = BATCH_COLORS[index]
        if rgb == palette['red']:
            return
        if level == 'red':
            font = copy(cell.font)
            font.bold, font.color = True, '9C0006'
            cell.font = font
    cell.fill = PatternFill('solid', fgColor=palette[level])


def _upgrade_remarks(sheet, columns, header_row, prior):
    col = columns.get('remarks')
    if not col:
        return
    dimension = sheet.column_dimensions.get(get_column_letter(col))
    if dimension is None or dimension.width != 56:
        return
    for number in range(header_row + 1, prior + 1):
        cell = sheet.cell(number, col)
        if isinstance(cell, MergedCell):
            continue
        cell.alignment = REMARK_ALIGNMENT
        height = sheet.row_dimensions[number].height
        if height is not None and height == _email_height(sheet, number, columns, legacy=True):
            sheet.row_dimensions[number].height = _email_height(sheet, number, columns)
    dimension.width = DEFAULT_WIDTHS[FIELDS.index('remarks')]


def _append_email(sheet, item, columns, rownum, palette):
    last_col = max([sheet.max_column, *(columns.values())], default=1)
    for col in range(1, last_col + 1):
        cell = sheet.cell(rownum, col)
        _apply_standard_data_cell_style(cell)
        cell.fill = PatternFill('solid', fgColor=palette['base'])
    sheet.cell(rownum, columns['remarks']).alignment = REMARK_ALIGNMENT
    row = item["row"]
    for field, column in columns.items():
        if field not in FIELDS:
            continue
        value = text(row.get(field))
        cell = sheet.cell(rownum, column)
        if field == "amount" and amount(value):
            cell.value = Decimal(amount(value))
            cell.number_format = "#,##0.00;[Red](#,##0.00)"
        else:
            cell.value = value or None
            cell.data_type = "s"
    _colour_item(sheet, item, [rownum], columns)
    for warning in row.get("_source_warnings", []):
        for field in warning.get("fields", []):
            if field not in columns:
                continue
            cell = sheet.cell(rownum, columns[field])
            mark_cell(cell, 'red')
            cell.comment = Comment("疑似原文笔误，保留原字待核对。\n" + text(warning.get("reason"))
                                   + "\n原文：" + text(warning.get("quote"))
                                   + "\n来源：" + text(warning.get("source")), "应付明细")
    sheet.row_dimensions[rownum].height = _email_height(sheet, rownum, columns)
    item["_excel_rows"] = [rownum]


def _email_height(sheet, rownum, columns, *, legacy=False):
    lines = 1
    for field, column in columns.items():
        if not legacy and field == 'remarks':
            continue
        dimension = _column_dimension(sheet, column)
        width = max(8, ((dimension.width if dimension else sheet.sheet_format.defaultColWidth) or 13) - 2)
        lines = max(lines, sum(max(1, ceil(sum(2 if unicodedata.east_asian_width(c) in "WF" else 1
            for c in line) * 1.62 / width)) for line in text(sheet.cell(rownum, column).value).split("\n")))
    return max(36, min(409, lines * 24 + 10))


def _colour_item(sheet, item, rows, columns):
    skip_history_yellow = (
        item.get("is_history")
        and item.get("level") == "yellow"
        and bool(item.get("matches"))
        and all(m.get("matched_history") for m in item["matches"])
    )
    if item.get("level") in HISTORY_COLORS and not skip_history_yellow:
        history = bool(item.get('is_history'))
        for rownum in rows:
            for col in columns.values() if history else range(1, sheet.max_column + 1):
                cell = sheet.cell(rownum, col)
                if not isinstance(cell, MergedCell):
                    mark_cell(cell, item['level'], history=history)
    if item.get("matches") and not item.get("is_history") and "remarks" in columns:
        cell = sheet.cell(rows[0], columns["remarks"])
        note = "重复请款" if item.get("level") == "red" else "可能重复"
        note += "\n" + "\n".join(m["matched"] + "：" + m["reason"] for m in item["matches"])
        if cell.comment:
            note = cell.comment.text + "\n" + note
        cell.comment = Comment(note, "应付明细")


def _unmerge_email(sheet, number, columns, spans):
    allowed = {columns[k] for k in MERGEABLE_EMAIL_FIELDS if k in columns}
    for area in list(sheet.merged_cells.ranges):
        col, start, end = area.min_col, area.min_row, area.max_row
        if col != area.max_col or col not in allowed or not start <= number <= end:
            continue
        anchor = sheet.cell(start, col)
        if anchor.data_type == "f" or not text(anchor.value):
            continue
        spans.add((start, end, col))
        sheet.unmerge_cells(str(area))
        for r in range(start + 1, end + 1):
            cell = sheet.cell(r, col)
            _copy_cell_payload(anchor, cell)
            cell._style = copy(anchor._style)
            cell.comment = copy(anchor.comment)


def _merged_style_cell(cells, levels):
    """合并段的样式来源：逐格标出的疑似笔误保留红色；整行重复标记不带进合并格，取最浅的一格。"""
    rank = {c.row: MARK_RANK.get(str(c.fill.fgColor.rgb)[-6:], 0) for c in cells}
    typo = next((c for c in cells if rank[c.row] == 2 and levels.get(c.row) != "red"), None)
    return typo or min(cells, key=lambda c: rank[c.row])


def _merge_equal(sheet, start, end, col, levels):
    while start < end:
        anchor = sheet.cell(start, col)
        stop = start
        if text(anchor.value) and anchor.data_type != "f":
            while stop < end:
                other = sheet.cell(stop + 1, col)
                if other.value != anchor.value or other.data_type == "f":
                    break
                stop += 1
        if stop > start:
            cells = [sheet.cell(r, col) for r in range(start, stop + 1)]
            notes = list(dict.fromkeys(c.comment.text for c in cells if c.comment))
            if notes:
                anchor.comment = Comment("\n\n".join(notes), "应付明细")
            link = next((c.hyperlink for c in cells if c.hyperlink), None)
            if link:
                anchor.hyperlink = copy(link)
            anchor._style = copy(_merged_style_cell(cells, levels)._style)
            anchor.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            sheet.merge_cells(start_row=start, end_row=stop, start_column=col, end_column=col)
        start = stop + 1


def _group_emails(sheet, entries, columns, spans):
    groups = []
    levels = {number: item.get("level") for item in entries for number in item.get("_excel_rows") or ()}
    for item in entries:
        if item.get("is_history") or item.get("replacement"):
            continue
        number = item["_excel_rows"][0]
        origin = item.get("origin") or item["id"]
        if groups and groups[-1][0] == origin and groups[-1][2] + 1 == number:
            groups[-1][2] = number
        else:
            groups.append([origin, number, number])
    for span in sorted(spans):
        _merge_equal(sheet, *span, levels)
    if not groups:
        return
    for _, start, end in groups:
        for key, col in columns.items():
            if key in MERGEABLE_EMAIL_FIELDS:
                _merge_equal(sheet, start, end, col, levels)
        for cell in sheet[end]:
            border = copy(cell.border)
            border.bottom = Side(style="thin", color="8FAADC")
            cell.border = border
        for area in sheet.merged_cells.ranges:
            if area.max_row == end and area.min_row >= start:
                sheet.cell(area.min_row, area.min_col).border = Border(bottom=Side(style="thin", color="8FAADC"))


def _replace_email(sheet, item, columns, warnings, *, shared_amount_rows=(), remerge_spans=None):
    replacement = item["replacement"]
    number = replacement["number"]
    direct = replacement.get("mode") == "direct_match"
    trace = replacement.get("trace", {})
    original = {**trace, **trace.get("_model_baseline", {})}
    if _is_paid_status(sheet.cell(number, columns["payment_status"]).value):
        warnings.append({"title": "已付原行禁止更正", "level": "important", "source_name": item["source_name"],
                         "message": f"第{number}行已付，保留原行，按退款或差额处理。"})
        return False
    if direct:
        row = item["row"]
        warning = payment_change_warning(item, f"{sheet.title}第{number}行")
        if warning:
            warnings.append(warning)
            return False
    if remerge_spans is not None:
        _unmerge_email(sheet, number, columns, remerge_spans)
    prior_payment = {key: text(sheet.cell(number, columns[key]).value)
                     for key in ("amount", "currency", "payment_status")}
    clear = set()
    if direct:
        if any(not same_value(k, sheet.cell(number, columns[k]).value, row[k]) for k in ("payee", "account")):
            clear.update(("bank", "branch"))
        clear.update(row.get("_conflicting_fields", ()))
        if "bank" in clear or (row.get("bank") and not same_value("bank", sheet.cell(number, columns["bank"]).value, row["bank"])):
            clear.add("branch")
        if row.get("_header_unresolved"):
            clear.add("payment_header")
    changes = []
    preserved = []
    writes = []
    for key in FIELDS:
        if key == "payment_status":
            continue
        cell = sheet.cell(number, columns[key])
        old, new = original.get(key), item["row"].get(key)
        if direct:
            # 收款资料按新件成组写入，不能把原银行的支行挂到新银行。
            if not text(new) and key not in clear:
                if key in ("payment_time", "remarks") and text(cell.value):
                    preserved.append(HEADERS[FIELDS.index(key)])
                continue
            if text(cell.value) and key in ("payment_time", "sales_order", "invoice", "po", "supplier", "fee_type"):
                if not same_value(key, cell.value, new):
                    preserved.append(HEADERS[FIELDS.index(key)])
                continue
            if key == "remarks" and text(cell.value) and text(new) != text(cell.value):
                new = f"{cell.value}；更正：{new}"
                preserved.append("备注")
            old = cell.value
        if same_value(key, old, new):
            continue
        is_shared_amount = key == "amount" and (
            number in shared_amount_rows or bool(original.get("_shared_group"))
        )
        if (cell.data_type == "f" or isinstance(cell, MergedCell) or is_shared_amount or
                any(cell.coordinate in merged for merged in sheet.merged_cells.ranges)):
            warnings.append({"title": "人工公式或合并格需核对更正", "level": "important", "is_history": False,
                "source_name": item["source_name"], "location": f"{sheet.title}!{cell.coordinate}",
                "message": replacement["sources"] + (
                    "。旧行中受影响的金额格属于多行共享金额组（group_total），已保留整行。"
                    if is_shared_amount else "。旧行中受影响的格子是公式或合并格，已保留整行。"
                )})
            return False
        if not direct and not same_value(key, cell.value, old):
            preserved.append(HEADERS[FIELDS.index(key)])
            continue
        changes.append(f"{HEADERS[FIELDS.index(key)]}：{text(old) or '（空）'} → {text(new) or '（空）'}")
        writes.append((key, cell, new))
    for key, cell, value in writes:
        if key == "amount" and amount(value):
            cell.value = Decimal(amount(value))
        else:
            cell.value = text(value) or None
            cell.data_type = "s"
    # 原行可能比新户名或追加后的备注短，只增加不足的高度。
    sheet.row_dimensions[number].height = max(sheet.row_dimensions[number].height or 0,
                                             _email_height(sheet, number, columns))
    item["_excel_rows"] = [number]
    item["saved_values"] = {key: text(sheet.cell(number, columns[key]).value) for key in FIELDS}
    message = replacement["sources"] + f"。原位更新表内第{number}行。"
    if changes:
        message += "；".join(changes) + "。"
    if preserved:
        message += "沿用人工值：" + "、".join(preserved) + "。"
    level = "general"
    action = "请核对更新行、原付款登记及两封来源。"
    if prior_payment["payment_status"]:
        updated = item["saved_values"]
        if any(not same_value(k, prior_payment[k], updated[k]) for k in ("amount", "currency")):
            level = "important"
            message += (f"原应付 {prior_payment['amount'] or '金额未知'} {prior_payment['currency'] or '币别未知'}，"
                        f"更新应付 {updated['amount'] or '金额未知'} {updated['currency'] or '币别未知'}。"
                        f"保留的原付款情况“{prior_payment['payment_status']}”对应更新前的款项。")
            action = "请核对差额是否已结算，按实际付款记录确认或更新付款情况。"
        else:
            message += "付款情况沿用原登记，请同时核对原付款记录。"
    warnings.append({"title": "已按更正邮件更新原明细", "level": level, "is_history": False, "message": message,
        "source_name": item["source_name"], "location": f"{sheet.title} 第{number}行",
        "action": action})
    return True


def _excluded_formula_issues(book, first_title, excluded):
    """只报告实际引用排除行的公式，不算公式、更不回写猜测结果。"""
    issues = []
    for sheet in book.worksheets:
        for cells in sheet.iter_rows():
            for cell in cells:
                if cell.data_type != "f" or not isinstance(cell.value, str):
                    continue
                try:
                    tokens = Tokenizer(cell.value).items
                except Exception:
                    continue
                for token in tokens:
                    if token.type != "OPERAND" or token.subtype != "RANGE":
                        continue
                    ref = token.value
                    if "!" in ref:
                        title, ref = ref.rsplit("!", 1)
                        title = title.strip("'").replace("''", "'")
                    else:
                        title = sheet.title
                    if title != first_title:
                        continue
                    try:
                        _, start, _, end = range_boundaries(ref)
                    except ValueError:
                        continue
                    if start is None or end is None or any(start <= n <= end for n in excluded):
                        issues.append({"title": "排除历史组影响公式", "level": "important",
                            "message": f"{sheet.title}!{cell.coordinate}：{cell.value} 引用已排除行；公式保留，缓存作废。",
                            "reason": "请在Excel核对该公式适用范围并重算后保存。", "source": sheet.title})
                        break
    return issues


_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _sheet_parts(archive):
    rels = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
    targets = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels}
    result = {}
    for element in ET.fromstring(archive.read("xl/workbook.xml")).find(f"{{{_NS}}}sheets"):
        target = targets[element.attrib[f"{{{_REL}}}id"]]
        result[element.attrib["name"]] = target.lstrip("/") if target.startswith("/") else posixpath.normpath("xl/" + target)
    return result


def _invalidated_formula_cells(base, book, *, main_col_map=None, main_header_row=1):
    """追加/排除或列对齐后，计算引用值发生实际变更的公式集合，含整列与跨表传递依赖。"""
    if base is None:
        return set()
    old = load_workbook(base, data_only=False, keep_links=True)
    try:
        changed = {}
        formulas = {}
        titles = {name.casefold(): name for name in old.sheetnames}
        first_old = old.worksheets[0] if old.worksheets else None
        first_title = first_old.title if first_old is not None else ""
        for sheet in old.worksheets:
            if sheet.title not in book.sheetnames:
                continue
            target = book[sheet.title]
            differing = set()
            is_first = (sheet is first_old and bool(main_col_map))
            if is_first:
                visited_target = set()
                for point, first in sheet._cells.items():
                    r, c = point
                    if r >= main_header_row:
                        dst_c = main_col_map.get(c)
                        if dst_c is None:
                            continue
                        tpt = (r, dst_c)
                    else:
                        tpt = point
                    visited_target.add(tpt)
                    second = target._cells.get(tpt)
                    if first.data_type == "f" and isinstance(first.value, str):
                        expected_f = _rewrite_formula_cols(
                            first.value, sheet_title=first_title, same_sheet=True,
                            col_map=main_col_map, header_row=main_header_row,
                        )
                        actual_f = second.value if (second is not None and second.data_type == "f") else None
                        if actual_f != expected_f:
                            differing.add(tpt)
                        formulas[(sheet.title, f"{get_column_letter(tpt[1])}{tpt[0]}")] = (
                            tpt[0], tpt[1], actual_f or expected_f
                        )
                    else:
                        left = first.value
                        right = second.value if second is not None else None
                        if left != right:
                            differing.add(tpt)
                for tpt, second in target._cells.items():
                    if tpt not in visited_target and second.value is not None:
                        differing.add(tpt)
            else:
                points = set(sheet._cells) | set(target._cells)
                for point in points:
                    first = sheet._cells.get(point)
                    second = target._cells.get(point)
                    if main_col_map and first is not None and first.data_type == "f" and isinstance(first.value, str):
                        expected_f = _rewrite_formula_cols(
                            first.value, sheet_title=first_title, same_sheet=False,
                            col_map=main_col_map, header_row=main_header_row,
                        )
                        actual_f = second.value if (second is not None and second.data_type == "f") else None
                        if actual_f != expected_f:
                            differing.add(point)
                        formulas[(sheet.title, first.coordinate)] = (first.row, first.column, actual_f or expected_f)
                    else:
                        left = first.value if first is not None else None
                        right = second.value if second is not None else None
                        if left != right:
                            differing.add(point)
                        if first is not None and first.data_type == "f" and isinstance(first.value, str):
                            formulas[(sheet.title, first.coordinate)] = (first.row, first.column, first.value)
            changed[sheet.title] = differing
        if not any(changed.values()):
            return set()
        invalid = set()
        pending = True
        while pending:
            pending = False
            for key, (rownum, colnum, formula) in formulas.items():
                if key in invalid:
                    continue
                affected = (rownum, colnum) in changed.get(key[0], set())
                try:
                    tokens = Tokenizer(formula).items
                except Exception:
                    tokens = []
                    affected = True
                for token in tokens:
                    if token.type == "FUNC" and token.subtype == "OPEN" and token.value[:-1].upper() in {"INDIRECT", "OFFSET"}:
                        affected = True
                    if token.type != "OPERAND" or token.subtype != "RANGE":
                        continue
                    reference = token.value
                    title = key[0]
                    if "!" in reference:
                        title, reference = reference.rsplit("!", 1)
                        title = title.strip("'").replace("''", "'")
                    title = titles.get(title.casefold(), title)
                    if "[" in title:
                        continue  # 未变更已有外部引用的源文件。
                    try:
                        left, top, right, bottom = range_boundaries(reference)
                        if all(value is None for value in (left, top, right, bottom)):
                            raise ValueError
                    except ValueError:
                        affected = True  # 命名/动态引用未计算，不能沿用旧结果。
                        continue
                    for r, c in changed.get(title, set()):
                        if (top is None or r >= top) and (bottom is None or r <= bottom) and (left is None or c >= left) and (right is None or c <= right):
                            affected = True
                            break
                if affected:
                    invalid.add(key)
                    changed.setdefault(key[0], set()).add((rownum, colnum))
                    pending = True
        return invalid
    finally:
        old.close()


def _restore_formula_caches(base, target, invalidated=(), *, main_col_map=None, main_header_row=1):
    """openpyxl会清缓存；仅公式位置/本体（含合法列平移）均符合预期且依赖未变时恢复原缓存。"""
    if base is None:
        return
    changed = {}
    inv_col_map = {v: k for k, v in main_col_map.items()} if main_col_map else None
    with ZipFile(base) as original, ZipFile(target) as generated:
        old_parts, new_parts = _sheet_parts(original), _sheet_parts(generated)
        first_title = next(iter(old_parts), "")
        for name, old_part in old_parts.items():
            if name not in new_parts:
                continue
            old_cells = {c.attrib["r"]: c for c in ET.fromstring(original.read(old_part)).iter(f"{{{_NS}}}c")
                         if c.find(f"{{{_NS}}}f") is not None}
            if not old_cells:
                continue
            root = ET.fromstring(generated.read(new_parts[name]))
            altered = False
            is_first = (name == first_title and inv_col_map is not None)
            for cell in root.iter(f"{{{_NS}}}c"):
                new_coord = cell.attrib.get("r")
                if not new_coord:
                    continue
                if is_first:
                    try:
                        r, c = coordinate_to_tuple(new_coord)
                    except (TypeError, ValueError):
                        continue
                    if r >= main_header_row:
                        src_c = inv_col_map.get(c)
                        if src_c is None:
                            continue
                        old_coord = f"{get_column_letter(src_c)}{r}"
                    else:
                        old_coord = new_coord
                else:
                    old_coord = new_coord
                prior = old_cells.get(old_coord)
                formula = cell.find(f"{{{_NS}}}f")
                if prior is None or formula is None or (name, new_coord) in invalidated:
                    continue
                old_formula = prior.find(f"{{{_NS}}}f")
                cached = prior.find(f"{{{_NS}}}v")
                expected_text = old_formula.text
                if main_col_map and old_formula.text:
                    expected_text = _rewrite_formula_cols(
                        "=" + old_formula.text, sheet_title=first_title, same_sheet=(name == first_title),
                        col_map=main_col_map, header_row=main_header_row,
                    )[1:]
                if cached is not None and cached.text is not None and formula.text == expected_text and formula.attrib == old_formula.attrib:
                    value = cell.find(f"{{{_NS}}}v")
                    if value is not None:
                        cell.remove(value)
                    cell.append(deepcopy(cached))
                    if "t" in prior.attrib:
                        cell.set("t", prior.attrib["t"])
                    else:
                        cell.attrib.pop("t", None)
                    altered = True
            if altered:
                changed[new_parts[name]] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
        if changed:
            rebuilt = target.with_name(target.name + ".cache")
            with ZipFile(rebuilt, "w", ZIP_DEFLATED) as archive:
                for info in generated.infolist():
                    archive.writestr(info, changed.get(info.filename, generated.read(info.filename)))
    if changed:
        replace_file(rebuilt, target)


def save_workbook(book, target, *, base=None, invalidated=(), main_col_map=None, main_header_row=1):
    target = Path(target)
    target.parent.mkdir(parents=True, exist_ok=True)
    temp = target.with_name(f".{target.stem}.{uuid.uuid4().hex}.tmp.xlsx")
    try:
        book.save(temp)
        _restore_formula_caches(
            base, temp, invalidated, main_col_map=main_col_map, main_header_row=main_header_row,
        )
        replace_file(temp, target)
    finally:
        temp.unlink(missing_ok=True)


def render_workbook(target, entries, *, base=None, base_meta=None, all_entries=None,
                    source=None, owned_sheet=None, batch="", historical=()):
    """在内存完成原格保留/追加/提示后一次写盘；不从候选成品删尾。"""
    from .notices import build_records, render_notices, summary_report
    from .workbook_transfer import transfer_history
    if base and Path(base).exists():
        book = load_preserved_book(base)
        if base_meta is None:
            _, base_meta = read_rows(base, return_meta=True)
        meta = deepcopy(base_meta)
    else:
        book, meta = _new_book()
    try:
        sheet = book.worksheets[0]
        # 重新生成只使用原底座的颜色，不复用预览派生的重复标记。
        for item in entries:
            item["matches"] = []
            item["level"] = ""
        columns = dict(meta.get("columns", {}))
        header_row = max(1, meta.get("header_row", 1))
        # 原坐标排除后仍保留；本批和后续批次均不复用其位置。
        append_floor = max(_last_nonempty_row(sheet, header_row), meta.get("append_floor", 0))
        transferred_formulas = []
        source = deepcopy(source or {})
        all_entries = all_entries if all_entries is not None else entries
        selected_ids = {item["id"] for item in entries}
        excluded = {number for item in all_entries if item.get("base_history") and item["id"] not in selected_ids
                    for number in item.get("source_rows", [])}
        if excluded:
            source.setdefault("map_warnings", []).extend(_excluded_formula_issues(book, sheet.title, excluded))
            for rownum in sorted(excluded):
                for cell in sheet[rownum]:
                    if not isinstance(cell, MergedCell):
                        cell.value = None
                        cell.comment = None
                        cell.hyperlink = None
        invalidated_shared = excluded_shared_evidence(sheet, meta.get("mapping", {}), excluded) if excluded else set()
        has_base_history = any(item.get("base_history") for item in all_entries)
        emails = [item for item in entries if not item.get("is_history")]
        history_to_move = [item for item in entries if item.get("is_history") and not item.get("base_history")]
        for item in entries:
            if item.get("base_history"):
                for shared in item.get("shared_amounts", []):
                    if shared.get("anchor") in invalidated_shared:
                        shared.update(kind="group_total", owner_row=None)
        align_col_map = None
        aligned_extra = {}
        if has_base_history:
            _prune_empty_tail_columns(sheet, header_row, columns)
            _fill_bound_blank_headers(sheet, header_row, columns)
        if has_base_history or emails or history_to_move:
            columns, align_col_map, aligned_extra = _align_columns_to_standard_template(
                book, sheet, header_row, columns,
                meta=meta, entries=entries, invalidated_shared=invalidated_shared,
                has_base_history=has_base_history,
            )
            if align_col_map:
                for h_row in historical:
                    if h_row.get("_amount_anchor"):
                        h_row["_amount_anchor"] = _remap_coord_str(h_row["_amount_anchor"], align_col_map, header_row)
                    sg = h_row.get("_shared_group")
                    if isinstance(sg, dict) and sg.get("anchor"):
                        sg["anchor"] = _remap_coord_str(sg["anchor"], align_col_map, header_row)
            if not set(FIELDS) <= columns.keys():
                old_cols = set(columns.values())
                is_standard_main = _is_standard_styled_main_sheet(sheet, header_row)
                required = list(FIELDS) if emails else list(dict.fromkeys(field for item in history_to_move
                               for field in item["history_meta"]["columns"] if field in FIELDS))
                columns = ensure_write_columns(sheet, columns, header_row, required)
                added_cols = set(columns.values()) - old_cols
                if not has_base_history and added_cols and is_standard_main and append_floor > header_row:
                    _style_added_blank_rows(sheet, header_row, append_floor, added_cols)
        remerge_spans = set()
        if has_base_history:
            base_shared_amounts = [
                shared
                for item in entries
                if item.get("base_history")
                for shared in item.get("shared_amounts", [])
            ]
            remerge_spans |= _flatten_history_merges(
                sheet, header_row, columns,
                shared_amounts=base_shared_amounts,
                shared_meta=meta.get("mapping", {}).get("shared", []),
                invalidated_shared=invalidated_shared,
            )
            base_by_row = {
                row.get("_excel_row"): row
                for item in entries
                if item.get("base_history")
                for row in (item.get("group_rows") or [item["row"]])
                if type(row.get("_excel_row")) is int
            }
            _apply_history_currency_and_amount_cells(sheet, base_by_row, columns)
            _normalize_main_sheet_style(sheet, header_row, columns, clear_cf=True)
        elif emails or history_to_move:
            _upgrade_remarks(sheet, columns, header_row, append_floor)
        accepted = []
        for item in entries:
            if item.get("base_history"):
                item["_excel_rows"] = list(item["source_rows"])
                # 排除行使共享归属依据失效时，只降比较视图；原金额格仍照原簿保留。
                for row in [item["row"], *item.get("group_rows", [])]:
                    anchor = row.get("_amount_anchor")
                    if anchor in invalidated_shared:
                        row["amount"] = ""
                        row["_comparison_unknown"] = list(dict.fromkeys(row.get("_comparison_unknown", []) + ["amount"]))
                        row["_amount_issue"] = (f"{sheet.title}!{anchor}的金额归属依据位于已排除行，原合并金额保留；"
                            "逐记录归属按未知处理。请核对原件并补充能够确认金额归属的依据。")
                for shared in item.get("shared_amounts", []):
                    anchor = shared.get("anchor")
                    if anchor in invalidated_shared and len(shared.get("rows", ())) > 1:
                        matching = [r for r in item.get("group_rows", []) if r.get("_amount_anchor") == anchor]
                        if matching:
                            sg = build_shared_group(anchor, shared["rows"], shared.get("amount", ""), matching)
                            for r in matching:
                                r["_shared_group"] = deepcopy(sg)
                            if item["row"].get("_amount_anchor") == anchor:
                                item["row"]["_shared_group"] = deepcopy(sg)
                _colour_item(sheet, item, item["_excel_rows"], columns)
                accepted.append(item)
        paths = list(dict.fromkeys(item["history_path"] for item in history_to_move))
        for path in paths:
            group_items = [item for item in history_to_move if item["history_path"] == path]
            transfer = transfer_history(book, sheet, path, {**group_items[0]["history_meta"], "target_header_row": header_row, "append_after": append_floor, "columns": {field: col for field, col in group_items[0]["history_meta"]["columns"].items() if field in FIELDS}}, group_items, columns)
            columns = transfer["columns"]
            remerge_spans |= transfer.get("merge_spans", set())
            source.setdefault("map_warnings", []).extend(transfer["issues"])
            transferred_formulas.extend(transfer.get("formula_cells", []))
            for item in group_items:
                if item["id"] in transfer["accepted_ids"]:
                    # 每次重建都记录本次真实映射，供共享金额归属跨保存回读。
                    item["_history_transfer"] = {
                        key: ({str(number): target for number, target in transfer[key].items()}
                              if key in {"source_row_map", "source_col_map"} else deepcopy(transfer[key]))
                        for key in ("source_row_map", "source_col_map", "sheet_names", "source_sheet", "target_sheet")
                    }
                    _colour_item(sheet, item, item["_excel_rows"], columns)
                    accepted.append(item)
        shared_amount_rows = {
            row.get("_excel_row")
            for row in historical
            if isinstance(row.get("_shared_group"), dict)
            and len(row["_shared_group"].get("range_rows") or row["_shared_group"].get("rows") or ()) > 1
            and type(row.get("_excel_row")) is int
        }
        amount_col = columns.get("amount")
        if amount_col is not None:
            payee_col = columns.get("payee")
            account_col = columns.get("account")
            shared_by_anchor = {
                s_item.get("anchor"): s_item
                for s_item in meta.get("mapping", {}).get("shared", ())
                if isinstance(s_item, dict) and s_item.get("field", "amount") == "amount" and s_item.get("anchor")
            }
            for pair in meta.get("mapping", {}).get("amount_merge_ranges", ()):
                if isinstance(pair, (list, tuple)) and len(pair) == 2:
                    r0, r1 = int(pair[0]), int(pair[1])
                    if r1 > r0:
                        anchor = f"{get_column_letter(amount_col)}{r0}"
                        rel = shared_by_anchor.get(anchor, {})
                        if rel.get("kind") == "not_related":
                            continue
                        if rel.get("kind") == "single_record" and anchor not in invalidated_shared:
                            payees = ({norm(sheet.cell(r, payee_col).value) for r in range(r0, r1 + 1)
                                       if norm(sheet.cell(r, payee_col).value)} if payee_col is not None else set())
                            accts = ({norm(sheet.cell(r, account_col).value) for r in range(r0, r1 + 1)
                                      if norm(sheet.cell(r, account_col).value)} if account_col is not None else set())
                            if len(payees) <= 1 and len(accts) <= 1:
                                continue
                        nonempty_cnt = sum(
                            1 for r in range(r0, r1 + 1)
                            if (v := sheet.cell(r, amount_col).value) is not None and v != ""
                        )
                        if nonempty_cnt <= 1:
                            shared_amount_rows.update(range(r0, r1 + 1))
        history_positions = {(h["id"], src): dst for h in accepted
                             for src, dst in zip(h["source_rows"], h["_excel_rows"])}
        palette = _next_batch(sheet, append_floor, columns) if emails else None
        for item in emails:
            replacement = item.get("replacement") or {}
            if replacement.get("target_history_id"):
                dst = history_positions.get((replacement["target_history_id"], replacement["target_source_row"]))
                if dst is None:
                    item.pop("replacement")
                    item["_history_not_selected"] = True
                else:
                    replacement["number"] = dst
            if item.get("replacement"):
                if not _replace_email(sheet, item, columns, source.setdefault("map_warnings", []),
                                      shared_amount_rows=shared_amount_rows, remerge_spans=remerge_spans):
                    continue
            else:
                _append_email(sheet, item, columns, max(append_floor, _last_nonempty_row(sheet, header_row)) + 1, palette)
            accepted.append(item)
        # 顺序使用最终物理位置；合并组只占一个选择项。
        accepted.sort(key=lambda item: min(item.get("_excel_rows") or [10**9]))
        # 比较标签以最终位置为准；源坐标仍单独保留。
        for item in accepted:
            if item.get("group_rows"):
                positions = dict(zip(item["source_rows"], item["_excel_rows"]))
                transfer_info = item.get("_history_transfer") or {}
                col_map = {int(k): v for k, v in transfer_info.get("source_col_map", {}).items()}
                for row in [item["row"], *item["group_rows"]]:
                    old_r = row.get("_source_excel_row", row.get("_excel_row"))
                    if old_r in positions:
                        row["_excel_row"] = positions[old_r]
                    sg = row.get("_shared_group")
                    if isinstance(sg, dict):
                        sg["rows"] = [positions[r] for r in sg.get("rows", ()) if r in positions]
                        sg["range_rows"] = [positions[r] for r in sg.get("range_rows", ()) if r in positions]
                        if sg.get("anchor") and col_map:
                            try:
                                arow, acol = coordinate_to_tuple(sg["anchor"])
                                if arow in positions and acol in col_map:
                                    sg["anchor"] = f"{get_column_letter(col_map[acol])}{positions[arow]}"
                            except (TypeError, ValueError):
                                pass
                    if row.get("_amount_anchor") and col_map:
                        try:
                            arow, acol = coordinate_to_tuple(row["_amount_anchor"])
                            if arow in positions and acol in col_map:
                                row["_amount_anchor"] = f"{get_column_letter(col_map[acol])}{positions[arow]}"
                        except (TypeError, ValueError):
                            pass
            else:
                item["row"]["_excel_row"] = item["_excel_rows"][0]
        replaced_rows = {entry["replacement"]["number"] for entry in accepted if entry.get("replacement")}
        accepted = flag_rows(accepted, [row for row in historical if row.get("_excel_row") not in replaced_rows])
        for item in accepted:
            if item.get("_unlocated_correction"):
                item["level"] = item["level"] or "yellow"
            if not item.get("replacement"):
                _colour_item(sheet, item, item["_excel_rows"], columns)
        # 此处仅用于说明业务数据改动；最终缓存失效集须在提示表等全部写入之后计算。
        data_invalidated = _invalidated_formula_cells(
            base, book, main_col_map=align_col_map, main_header_row=header_row,
        )
        if data_invalidated:
            source.setdefault("map_warnings", []).append({"title": "公式引用已变化，需重算", "level": "general",
                "message": "已追加或排除的单元格影响公式：" + "、".join(title + "!" + cell for title, cell in sorted(data_invalidated))
                    + "。公式保留且旧缓存已作废，金额无缓存时按未知处理。", "action": "请在Excel核对并重算后保存。"})
        if transferred_formulas:
            source.setdefault("map_warnings", []).append({"title": "迁入公式需要重算", "level": "important",
                "message": "跨簿迁入的公式已按真实坐标保留：" + "、".join(
                    value["target_sheet"] + "!" + value["target_cell"] for value in transferred_formulas)
                    + "。原缓存不冒充迁入后的计算结果；重算前无缓存金额按未知处理。",
                "action": "请在 Excel 中打开本次结果，核对公式、重新计算后保存。"})
        records = build_records(accepted, source)
        notices = render_notices(book, sheet, columns, records, owned_sheet=owned_sheet, batch=batch)
        _group_emails(sheet, accepted, columns, remerge_spans)
        if base is None or has_base_history or bool(sheet.auto_filter.ref):
            last_row = max(header_row, append_floor, _last_nonempty_row(sheet, header_row))
            last_col = max([sheet.max_column, *(columns.values())], default=1)
            sheet.auto_filter.ref = f"A{header_row}:{get_column_letter(last_col)}{last_row}"
        if base is None:
            sheet.print_options.horizontalCentered = True
        # render_notices也会新增/追加单元格，必须纳入直接与传递依赖后再决定缓存。
        invalidated = _invalidated_formula_cells(
            base, book, main_col_map=align_col_map, main_header_row=header_row,
        )
        if invalidated or transferred_formulas:
            if book.calculation is None:
                book.calculation = CalcProperties()
            book.calculation.fullCalcOnLoad = True
            book.calculation.forceFullCalc = True
        save_workbook(
            book, target, base=base, invalidated=invalidated,
            main_col_map=align_col_map, main_header_row=header_row,
        )
        return {"entries": accepted, "records": notices["records"], "notices_sheet_name": notices["sheet_name"],
                "columns": columns, "extra_columns": aligned_extra, "base_mapping": meta.get("mapping"),
                "header_row": header_row, "sheet_title": sheet.title,
                "last_row": _last_nonempty_row(sheet, header_row),
                "append_floor": max(append_floor, _last_nonempty_row(sheet, header_row)), "source": source,
                "invalidated_shared_anchors": sorted(invalidated_shared),
                "column_headers": {field: text(sheet.cell(header_row, col).value) for field, col in columns.items()},
                "summary_report": summary_report(notices["records"], notices["sheet_name"], "")}
    finally:
        book.close()


def append_rows(target, items, *, base=None, remove_tail=0):
    """低层追加接口供已有调用使用；确认保存不使用remove_tail。"""
    if remove_tail:
        raise PayableUserError("本次结果无法保存，应付明细表保持原样。请放弃本次结果后重新处理")
    if base and Path(base).exists():
        _, meta = read_rows(base, return_meta=True)
        book = load_preserved_book(base)
    else:
        book, meta = _new_book()
    try:
        sheet = book.worksheets[0]
        header_row = max(1, meta.get("header_row", 1))
        columns = meta["columns"]
        align_col_map = None
        if items:
            _prune_empty_tail_columns(sheet, header_row, columns)
            columns, align_col_map, _ = _align_columns_to_standard_template(
                book, sheet, header_row, columns, meta=meta,
            )
            if not set(FIELDS) <= columns.keys():
                columns = ensure_write_columns(sheet, columns, header_row)
            prior = _last_nonempty_row(sheet, header_row)
            _upgrade_remarks(sheet, columns, header_row, prior)
            palette = _next_batch(sheet, prior, columns)
        for item in items:
            _append_email(sheet, item, columns, _last_nonempty_row(sheet, header_row) + 1, palette)
        save_workbook(
            book, target, base=base,
            invalidated=_invalidated_formula_cells(
                base, book, main_col_map=align_col_map, main_header_row=header_row,
            ),
            main_col_map=align_col_map, main_header_row=header_row,
        )
    finally:
        book.close()
