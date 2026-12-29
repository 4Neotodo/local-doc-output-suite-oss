# Source: monthly_trucking_fee_audit@公开候选来源记录
"""按样式底板渲染可编辑、可打印的一张报销明细表。"""
from __future__ import annotations

from copy import copy
from io import BytesIO
from math import ceil
from pathlib import Path
from unicodedata import east_asian_width

from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from openpyxl.utils.cell import get_column_letter

from .recognition import Recognition

TEMPLATE = Path(__file__).with_name("templates") / "reimbursement_detail.xlsx"
HEADER_ROW, FIRST_ROW = 6, 7
AMOUNT_COLUMN, EXPRESSION_COLUMN, VISIBLE_COLUMNS = 6, 7, 8
SOURCE_COLUMN = VISIBLE_COLUMNS + 1
MISSING_FILL = PatternFill("solid", fgColor="FFF2CC")


def _literal(cell, value):
    cell.value = value
    if isinstance(value, str):
        cell.data_type = "s"


def _height(value: object, width: float) -> int:
    if not isinstance(value, str):
        return 1
    # Excel 合并格不能自动调行高。用全角字符占两格估算换行，再留边距。
    usable = max(1, width - 2)
    return sum(max(1, ceil(sum(2 if east_asian_width(c) in ("F", "W", "A") else 1 for c in line) / usable))
               for line in value.split("\n"))


def render_workbook(source: str, month, result: Recognition, notices: list[dict]) -> bytes:
    wb = load_workbook(TEMPLATE)
    template = load_workbook(TEMPLATE)
    try:
        ws, tpl = wb.active, template.active
        for region in list(ws.merged_cells.ranges):
            if region.min_row >= FIRST_ROW:
                ws.unmerge_cells(str(region))
        ws.delete_rows(FIRST_ROW, ws.max_row - HEADER_ROW)
        ws.delete_cols(SOURCE_COLUMN, ws.max_column - VISIBLE_COLUMNS)

        def src(column):
            return min(column, SOURCE_COLUMN + 1)

        def copy_style(row, column, template_row):
            cell = ws.cell(row, column)
            cell._style = copy(tpl.cell(template_row, src(column))._style)
            return cell

        def band(row, value, template_row):
            cell = copy_style(row, 1, template_row)
            _literal(cell, value)
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=VISIBLE_COLUMNS)
            lines = _height(value, printed_width)
            template_height = tpl.row_dimensions[template_row].height
            ws.row_dimensions[row].height = max(template_height, 16 * lines + 4)

        widths = [ws.column_dimensions[get_column_letter(i)].width for i in range(1, VISIBLE_COLUMNS + 1)]
        printed_width = sum(widths)
        ws["A3"] = f"费用所属年月：{month.year}年{month.month}月"
        source_label = (f"数据来源：《{source}》{result.sheet}。"
                        "第二部分默认折叠，可点击列上方的“+”展开原表字段。")
        _literal(ws["A5"], source_label)
        ws.row_dimensions[5].height = max(tpl.row_dimensions[5].height, 15 * _height(source_label, printed_width) + 3)

        last_column = SOURCE_COLUMN + len(result.headers)
        for column, heading in enumerate(("原表行号", *(fact.value if fact else None for fact in result.headers)),
                                         SOURCE_COLUMN):
            _literal(copy_style(HEADER_ROW, column, HEADER_ROW), heading)

        for number, row in enumerate(result.included, FIRST_ROW):
            expression = row.amount.expression if row.amount is not None else None
            fields = (row.date, row.invoice, row.order, row.so, row.trucking, None, expression, row.sales)
            for column, value in enumerate(fields, 1):
                _literal(copy_style(number, column, FIRST_ROW), value)
            expression_cell = ws.cell(number, EXPRESSION_COLUMN)
            expression_cell.number_format = "@"
            if expression is not None:
                expression_cell.data_type = "s"
            amount_cell = ws.cell(number, AMOUNT_COLUMN)
            if row.amount is None:
                amount_cell.fill = copy(MISSING_FILL)
            else:
                amount_cell.value = row.amount.value
            copy_style(number, SOURCE_COLUMN, FIRST_ROW).value = row.number
            for column in range(SOURCE_COLUMN + 1, last_column + 1):
                fact = row.raw.get(get_column_letter(column - SOURCE_COLUMN))
                cell = copy_style(number, column, FIRST_ROW)
                if fact is not None:
                    _literal(cell, fact.value)
                    if fact.number_format:
                        cell.number_format = fact.number_format
            lines = max(_height(value, width) for value, width in zip(fields, widths))
            ws.row_dimensions[number].height = max(tpl.row_dimensions[FIRST_ROW].height, 15 * lines + 5)

        last_row = FIRST_ROW + len(result.included) - 1
        total_row = last_row + 1
        value_range = f"F{FIRST_ROW}:F{last_row}"
        for column in range(1, VISIBLE_COLUMNS + 1):
            copy_style(total_row, column, 12)
        ws.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=AMOUNT_COLUMN - 1)
        partial = sum(row.partial for row in result.included)
        pending = partial or result.unconfirmed_rows or any(row.amount is None for row in result.included)
        ws.cell(total_row, 1).value = "已知金额合计" if pending else "金额合计"
        ws.cell(total_row, AMOUNT_COLUMN).value = f'=IF(COUNT({value_range})=0,"",SUM({value_range}))'
        ws.row_dimensions[total_row].height = tpl.row_dimensions[12].height

        footer = total_row + 1
        band(footer, None, 13)
        partial_text = f"另有 {partial} 条仅列入已知金额。" if partial else ""
        ws.cell(footer, 1).value = (f'="明细共 {len(result.included)} 条，当前金额空白 "&'
                                    f'COUNTBLANK({value_range})&" 条。{partial_text}"')
        for level, label, label_style, text_style in (
            ("important", "重要提示", 14, 15),
            ("general", "一般提示", 16, 17),
        ):
            messages = [item["message"] for item in notices if item["level"] == level]
            if messages:
                footer += 1
                band(footer, label, label_style)
                for message in messages:
                    footer += 1
                    band(footer, message, text_style)

        right = get_column_letter(last_column)
        ws.column_dimensions.group(get_column_letter(SOURCE_COLUMN), right, outline_level=1, hidden=True)
        ws.column_dimensions[get_column_letter(VISIBLE_COLUMNS)].collapsed = True
        ws.sheet_properties.outlinePr.summaryRight = False
        ws.sheet_format.outlineLevelCol = 1
        ws.freeze_panes = f"A{FIRST_ROW}"
        ws.auto_filter.ref = f"A{HEADER_ROW}:{right}{last_row}"
        ws.print_title_rows = f"{HEADER_ROW}:{HEADER_ROW}"
        ws.print_area = f"A1:{get_column_letter(VISIBLE_COLUMNS)}{footer}"

        binary = BytesIO()
        wb.save(binary)
        return binary.getvalue()
    finally:
        wb.close()
        template.close()
