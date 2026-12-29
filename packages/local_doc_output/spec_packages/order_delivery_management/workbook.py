"""复用既有 openpyxl 输出方式，提供本表的十三列按唯一列名读写与合并阻断合同。"""
from __future__ import annotations
import math
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation

from local_doc_output.phase_b.table_headers import index_table_headers
from .business import HEADERS, FIELDS, MANUAL_FIELDS, STATUSES, OrderDeliveryBlockedError, row_key, json_value

WIDTHS = (13, 19, 19, 19, 28, 14, 17, 12, 16, 15, 17, 42, 15)
CORE_IDENTITY_HEADERS = ("销售订单号", "采购订单号")
HEADER_ALIASES = {"含税": "含税/是否"}


def _locate_header_row(sheet) -> int:
    known = set(HEADERS) | set(HEADER_ALIASES)
    for row_num in range(1, min(10, sheet.max_row) + 1):
        values = [cell.value for cell in sheet[row_num]
                  if not isinstance(cell, MergedCell) and cell.value is not None]
        if not values:
            continue
        matched = [v for v in values if isinstance(v, str) and v in known]
        if any(v in CORE_IDENTITY_HEADERS for v in matched) or len(matched) >= 2:
            return row_num
        if len(values) > 1:
            return row_num
    return 1


def read_rows_with_meta(path: Path, *, allow_missing_optional: bool = False,
                        source_label: str = "订单及交期报表") -> tuple[list[dict], list[str]]:
    book = None
    formulas = None
    try:
        try:
            book = load_workbook(path, data_only=True)
        except Exception as exc:
            raise OrderDeliveryBlockedError(f"{source_label}无法作为有效 Excel 工作簿读取，请检查文件是否损坏后重试。") from exc
        if len(book.worksheets) != 1:
            raise OrderDeliveryBlockedError(
                f"{source_label}只能包含一个业务工作表（当前共有 {len(book.worksheets)} 个工作表：{'、'.join(book.sheetnames)}）。"
            )
        sheet = book.active
        known = set(HEADERS) | set(HEADER_ALIASES)
        header_row = _locate_header_row(sheet)
        unknown_headers = [
            str(cell.value) for cell in sheet[header_row]
            if not isinstance(cell, MergedCell) and cell.value is not None
            and (not isinstance(cell.value, str) or cell.value not in known)
        ]
        data_row_numbers = [
            cells[0].row for cells in sheet.iter_rows(min_row=header_row + 1)
            if any(not isinstance(cell, MergedCell) and cell.value is not None for cell in cells)
        ]
        data_rows = (header_row + 1, max(data_row_numbers)) if data_row_numbers else None
        if allow_missing_optional:
            present = {
                HEADER_ALIASES.get(cell.value, cell.value)
                for cell in sheet[header_row]
                if not isinstance(cell, MergedCell) and isinstance(cell.value, str) and cell.value in known
            }
            required = tuple(h for h in HEADERS if h in CORE_IDENTITY_HEADERS or h in present)
            aliases = {k: v for k, v in HEADER_ALIASES.items() if v in required}
        else:
            required = HEADERS
            aliases = HEADER_ALIASES
        header_index = index_table_headers(
            sheet, header_row=header_row, required=required,
            aliases=aliases, source=source_label, data_rows=data_rows,
        )
        duplicates = [iss.header for iss in header_index.issues if iss.kind == "duplicate_header"]
        merged = [f"{iss.header}（{iss.location}）" for iss in header_index.issues if iss.kind == "merged_required_field"]
        missing = [iss.header for iss in header_index.issues if iss.kind == "missing_header"]
        if duplicates:
            raise OrderDeliveryBlockedError(
                f"{source_label}（工作表「{sheet.title}」）存在重复列名：{'、'.join(duplicates)}；请保留唯一列名后重试。"
            )
        if merged:
            raise OrderDeliveryBlockedError(
                f"{source_label}（工作表「{sheet.title}」）表头或数据区存在合并单元格：{'、'.join(merged)}；请拆分合并单元格并补齐每行明确值后重试。"
            )
        if unknown_headers:
            detail = f"存在未声明的表头列：{'、'.join(unknown_headers)}"
            if missing:
                detail += f"，且缺少必要列：{'、'.join(missing)}"
            raise OrderDeliveryBlockedError(
                f"{source_label}（工作表「{sheet.title}」）{detail}；请按规范十三列及已登记别名修正表头后重试。"
            )
        if missing:
            raise OrderDeliveryBlockedError(
                f"{source_label}（工作表「{sheet.title}」）缺少必要列：{'、'.join(missing)}；请补齐必要列后重试。"
            )
        indexed_cols = set(header_index.columns.values())
        rows, seen = [], set()
        for row_num in data_row_numbers:
            if any(not isinstance(sheet.cell(row_num, col), MergedCell) and sheet.cell(row_num, col).value is not None
                   for col in range(1, sheet.max_column + 1) if col not in indexed_cols):
                raise OrderDeliveryBlockedError(
                    f"{source_label}（工作表「{sheet.title}」）第 {row_num} 行存在表头之外的非空业务列数据；请检查列对齐后重试。"
                )
            row = {
                field: (json_value(sheet.cell(row_num, header_index.columns[header]).value)
                        if header in header_index.columns else None)
                for header, field in zip(HEADERS, FIELDS)
            }
            key = row_key(row)
            if key is None:
                raise OrderDeliveryBlockedError(
                    f"{source_label}（工作表「{sheet.title}」）第 {row_num} 行缺少可靠的销售订单号或采购订单号。"
                )
            if key in seen:
                raise OrderDeliveryBlockedError(
                    f"{source_label}（工作表「{sheet.title}」）第 {row_num} 行存在重复的（销售订单号，采购订单号）记录。"
                )
            seen.add(key)
            row["sales_order_no"] = str(row["sales_order_no"]).strip()
            row["purchase_order_no"] = str(row["purchase_order_no"]).strip()
            rows.append((row_num, row))
        # 保留用户公式；按唯一列名绑定的列号回读，不受列顺序调整影响。
        formulas = load_workbook(path, data_only=False)
        formula_sheet = formulas[sheet.title]
        for source_row, row in rows:
            for header, name in zip(HEADERS, FIELDS):
                col = header_index.columns.get(header)
                if col is None or name in {"sales_order_no", "purchase_order_no"}:
                    continue
                cell = formula_sheet.cell(source_row, col)
                if cell.data_type == "f":
                    row[name] = {"excel_formula": cell.value}
        missing_optional = [header for header in HEADERS if header not in header_index.columns]
        return [row for _, row in rows], missing_optional
    finally:
        if book is not None:
            book.close()
        if formulas is not None:
            formulas.close()


def read_rows(path: Path, *, allow_missing_optional: bool = False,
              source_label: str = "订单及交期报表") -> list[dict]:
    rows, _ = read_rows_with_meta(path, allow_missing_optional=allow_missing_optional, source_label=source_label)
    return rows


def write_workbook(rows, path: Path):
    book = Workbook()
    sheet = book.active
    sheet.title = "订单及交期报表"
    sheet.sheet_view.showGridLines = False
    header_fill = PatternFill("solid", fgColor="DCE6F1")
    manual_header = PatternFill("solid", fgColor="E2EFDA")
    separator = Side(style="thin", color="D5DEE7")
    for index, (title, width) in enumerate(zip(HEADERS, WIDTHS), 1):
        cell = sheet.cell(1, index, title)
        cell.font = Font(name="等线", size=11, bold=True, color="243746")
        cell.fill = manual_header if index >= 11 else header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(bottom=separator)
        sheet.column_dimensions[cell.column_letter].width = width
    sheet.row_dimensions[1].height = 32
    for number, row in enumerate(rows, 2):
        max_lines = 1
        for index, name in enumerate(FIELDS, 1):
            value = row.get(name)
            formula = isinstance(value, dict) and "excel_formula" in value
            if formula:
                value = value["excel_formula"]
            if name in {"quantity", "amount"} and value is not None:
                try:
                    value = Decimal(str(value))
                except Exception:
                    pass  # 保留历史/人工当前值，不把无法解析的旧值改成零。
            if name in {"order_date", "requested_delivery_date", "factory_delivery_date"} and isinstance(value, str):
                try:
                    value = date.fromisoformat(value)
                except ValueError:
                    pass
            cell = sheet.cell(number, index, value)
            if isinstance(value, str) and value.startswith("=") and not formula:
                cell.data_type = "s"
            cell.font = Font(name="等线", size=11, color="263238")
            cell.fill = PatternFill("solid", fgColor=("F1F6ED" if index >= 11 else "F3F7FB") if number % 2 == 0 else
                                    ("F8FBF5" if index >= 11 else "FFFFFF"))
            numeric = name in {"quantity", "amount"}
            cell.alignment = Alignment(horizontal="right" if numeric else "left", vertical="center", wrap_text=True)
            if isinstance(value, (date, datetime)):
                cell.number_format = "yyyy-mm-dd"
            elif name == "amount":
                cell.number_format = "#,##0.00"
            elif name == "quantity" and isinstance(value, (int, float, Decimal)):
                digits = max(0, -Decimal(str(value)).as_tuple().exponent)
                cell.number_format = "#,##0" + ("." + "#" * digits if digits else "")
            length = max((sum(2 if ord(c) > 255 else 1 for c in line) for line in str(value or "").split("\n")), default=0)
            max_lines = max(max_lines, math.ceil(length / max(1, WIDTHS[index - 1] - 2)), len(str(value or "").split("\n")))
        sheet.row_dimensions[number].height = max(28, max_lines * 16 + 8)
    last = max(1, len(rows) + 1)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:M{last}"
    statuses = DataValidation(type="list", formula1='"' + ",".join(STATUSES) + '"', allow_blank=True)
    statuses.errorTitle, statuses.error = "请选择订单状态", "请从列表选择订单状态，或保持为空。"
    statuses.showErrorMessage, statuses.errorStyle = True, "stop"
    statuses.showDropDown = False
    sheet.add_data_validation(statuses)
    statuses.add("M2:M1048576")
    sheet.print_title_rows = "1:1"
    sheet.print_area = f"A1:M{last}"
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A3
    sheet.page_setup.fitToWidth, sheet.page_setup.fitToHeight = 1, 0
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.sheet_view.zoomScale = 85
    book.save(path)
    book.close()
