"""B901 and E901 layouts, with template-backed styling, remark columns, and exact numeric output."""
import re
from copy import copy
from decimal import Decimal, ROUND_HALF_UP
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile
from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.drawing.image import Image
from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.cell_range import CellRange, MultiCellRange
from openpyxl.worksheet.pagebreak import Break

from .invoice_workbook import (
    _X,
    _fit_wrapped_description,
    _literal_text,
    _save_exact_workbook,
    _stage_number, _stage_formula, _fit_wrapped_column_text,
    _worksheet_cells,
    _worksheet_part,
    format_total_amount_text,
    money_description,
    unit_price_number_format,
)
from .cell_formulas import line_amount_formula, product_formula, volume_formula
from .packing_list_workbook import _optional_size_text, _say_text, sum_formula
from ..baseline.semantic_data import decimal_text, number, product, total

CUSTOMER_INT_FMT = "#,##0"
CUSTOMER_WEIGHT_FMT = "#,##0.00"
CUSTOMER_CBM_FMT = "#,##0.000"

_TEMPLATE_META = {
    "b901_invoice_template.xlsx": {"orientation": "portrait", "print_titles": "15:16", "proto_rows": tuple(range(17, 26))},
    "b901_packing_template.xlsx": {"orientation": "landscape", "print_titles": "12:14", "proto_rows": tuple(range(16, 23))},
    "e901_pi_template.xlsx": {"orientation": "landscape", "print_titles": "14:16", "proto_rows": tuple(range(17, 23))},
    "e901_packing_template.xlsx": {"orientation": "landscape", "print_titles": "14:16", "proto_rows": tuple(range(17, 23))},
}


def customer_currency_format(currency, places=2):
    """Build Excel number format with currency prefix, thousands separator, and red parentheses."""
    zeros = "0" * places
    raw = str(currency).strip() if currency else ""
    if not raw:
        return f"#,##0.{zeros};[Red](#,##0.{zeros});0.{zeros}"
    prefix = unit_price_number_format(raw)[: -len("0.000")]
    return f"{prefix}#,##0.{zeros};[Red]({prefix}#,##0.{zeros});{prefix}0.{zeros}"


def _side(style="thin"):
    return Side(style=style, color="000000") if style else Side(style=None)


class Sheet:
    """Workbook sheet wrapper cloning styles from template prototype rows."""

    def __init__(self, title, width, template, body_start=18, prototype=19):
        self.book = load_workbook(Path(__file__).with_name("templates") / template)
        self.ws = self.book.active
        self.ws.title = title
        self.template = template
        self.body_start = body_start
        self.default_proto = prototype
        self.width = width
        self.numbers, self.formulas = {}, {}
        self.proto_styles, self.proto_heights = {}, {}
        self.headings = set()   # 订单标题、商品标题行：须与下方第一行明细同页

        meta = _TEMPLATE_META[template]
        max_proto_col = self.ws.max_column
        for pr in meta["proto_rows"]:
            self.proto_styles[pr] = {c: copy(self.ws.cell(pr, c)._style) for c in range(1, max_proto_col + 1)}
            self.proto_heights[pr] = self.ws.row_dimensions[pr].height
        for r in range(body_start, self.ws.max_row + 1):
            for c in range(1, max_proto_col + 1):
                cell = self.ws.cell(r, c)
                cell.value = None
                cell.comment = None
            self.ws.row_dimensions[r].height = None
        for rng in list(self.ws.merged_cells.ranges):
            if rng.min_row >= body_start:
                self.ws.unmerge_cells(str(rng))
        self.ws.page_setup.orientation = meta["orientation"]
        self.ws.print_title_rows = meta["print_titles"]
        self.ws.sheet_view.showGridLines = False
        self.ws.page_setup.paperSize = self.ws.PAPERSIZE_A4
        self.ws.page_setup.fitToWidth = 1
        self.ws.page_setup.fitToHeight = 0
        self.ws.sheet_properties.pageSetUpPr.fitToPage = True

    def apply_proto(self, row, proto_row=None, end_col=None):
        """Clone cell styles and height from a template prototype row."""
        pr = proto_row or self.default_proto
        styles = self.proto_styles.get(pr)
        if not styles:
            return
        max_col = end_col or max(styles)
        for c in range(1, min(max_col, max(styles)) + 1):
            self.ws.cell(row, c)._style = copy(styles[c])
        if self.proto_heights.get(pr) is not None:
            self.ws.row_dimensions[row].height = self.proto_heights[pr]

    def put_header(self, row, col, value, *, fit_end_col=None):
        """Populate a template header cell without clobbering template fonts or borders."""
        if value == "":
            value = None
        cell = self.ws.cell(row, col)
        cell.value = value
        if fit_end_col is not None and cell.alignment and cell.alignment.wrap_text and value:
            _fit_wrapped_description(self.ws, cell, fit_end_col)
        return cell

    def put(self, row, col, value, *, numeric=False, fmt="0.00", bold=False, proto=None, wrap=None, align_h=None):
        if not numeric and value == "":
            value = None
        cell = self.ws.cell(row, col)
        if proto is not None:
            self.ws.cell(row, col)._style = copy(self.proto_styles[proto][col])
        elif self.template and row >= self.body_start and col in self.proto_styles.get(self.default_proto, {}):
            if cell.border == Border() and cell.font == Font():
                cell._style = copy(self.proto_styles[self.default_proto][col])
        if bold:
            font = copy(cell.font)
            font.bold = True
            cell.font = font
        if wrap is not None or align_h is not None:
            al = copy(cell.alignment)
            if wrap is not None:
                al.wrap_text = wrap
            if align_h is not None:
                al.horizontal = align_h
            cell.alignment = al
        if numeric:
            _stage_number(self.ws, row, col, value, self.numbers)
            cell.number_format = fmt
        else:
            cell.value = value
        return cell

    def put_formula(self, row, col, expr, result, *, fmt="0.00", bold=False):
        """Write a formula whose independently recomputed result is `result` (Decimal text)."""
        cell = self.put(row, col, None, numeric=False, fmt=fmt, bold=bold)
        cell.value = expr
        cell.number_format = fmt
        self.formulas[cell.coordinate] = (expr, Decimal(str(result)))
        return cell

    def put_computed(self, row, col, expr, value, *, fmt):
        """Detail cell: `expr` has already been proven to reproduce `value`; without one, keep the number."""
        if expr:
            return self.put_formula(row, col, expr, value, fmt=fmt)
        return self.put(row, col, value, numeric=True, fmt=fmt)

    def put_amount(self, row, col, expr, operands, places, expected, *, fmt, bold=False):
        """Use `expr` only when the rendered operands reproduce `expected`; otherwise keep the number."""
        if expr is not None and expected is not None and operands is not None:
            terms = list(operands)
            if all(t is not None for t in terms):
                value = sum((Decimal(str(t)) for t in terms), Decimal(0))
                if places is not None:
                    value = value.quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP)
                if value == Decimal(str(expected)):
                    return self.put_formula(row, col, expr, expected, fmt=fmt, bold=bold)
        return self.put(row, col, expected, numeric=True, fmt=fmt, bold=bold)

    def column_values(self, col, first_row, last_row):
        """Numeric values already staged in one column, for recomputing a SUM formula."""
        values = []
        for r in range(first_row, last_row + 1):
            address = self.ws.cell(r, col).coordinate
            if address in self.numbers:
                values.append(self.numbers[address])
            elif address in self.formulas:
                values.append(self.formulas[address][1])
        return values

    def merged(self, row, start, end, value, *, bold=False, fit=True):
        self.put(row, start, value, bold=bold)
        if end > start:
            self.ws.merge_cells(start_row=row, start_column=start, end_row=row, end_column=end)
        if fit:
            _fit_wrapped_description(self.ws, self.ws.cell(row, start), end)

    def frame_table_row(self, row, first=1, last=None, bottom_style=None):
        """Ensure thin interior grid and medium left/right outer borders on a row."""
        last_col = last or self.width
        for c in range(first, last_col + 1):
            b = copy(self.ws.cell(row, c).border)
            b.left = _side("medium" if c == first else (b.left.style or "thin"))
            b.right = _side("medium" if c == last_col else (b.right.style or "thin"))
            b.top = _side(b.top.style or "thin")
            b.bottom = _side(bottom_style or b.bottom.style or "thin")
            self.ws.cell(row, c).border = b

    def _relocate_source_columns(self):
        """Move the left-hand source column (built in column width+1) to A and shift the body right by one."""
        ws = self.ws

        def column(index):
            if index <= self.width:
                return index + 1
            return 1 if index == self.width + 1 else index

        def coordinate(address):
            match = re.fullmatch(r"(\$?)([A-Z]{1,3})(\$?[1-9][0-9]*)", address)
            if not match:
                return address
            mark, letter, row = match.groups()
            return mark + get_column_letter(column(column_index_from_string(letter))) + row

        def formula(expr):
            tokens = Tokenizer(expr).items
            return "=" + "".join(
                ":".join(coordinate(part) for part in token.value.split(":"))
                if token.type == "OPERAND" and token.subtype == "RANGE" else token.value
                for token in tokens
            )

        cells = {}
        for (row, col), cell in ws._cells.items():
            cell.column = column(col)
            cells[row, cell.column] = cell
        ws._cells = cells
        moved = {}
        for old, (expr, result) in self.formulas.items():
            new = coordinate(old)
            ws[new].value = formula(expr)
            moved[new] = (ws[new].value, result)
        self.formulas = moved
        self.numbers = {coordinate(old): value for old, value in self.numbers.items()}

        merges = MultiCellRange()
        for old in ws.merged_cells.ranges:
            area = CellRange(str(old))
            if area.max_col <= self.width:
                area.shift(col_shift=1)
            elif area.min_col == area.max_col == self.width + 1:
                # Ref. No. 的合并表头与本列明细一起移到 A 列。
                area.shift(col_shift=-self.width)
            merges.add(area)
        ws.merged_cells = merges

        dimensions = list(ws.column_dimensions.items())
        ws.column_dimensions.clear()
        for letter, dimension in dimensions:
            new_letter = get_column_letter(column(column_index_from_string(letter)))
            dimension.index = new_letter
            dimension.min = dimension.max = column_index_from_string(new_letter)
            ws.column_dimensions[new_letter] = dimension

        for image in ws._images:
            image.anchor._from.col = column(image.anchor._from.col + 1) - 1

    def finish(self, end):
        if self.ws.max_row > end:
            self.ws.delete_rows(end + 1, self.ws.max_row - end)
        self._relocate_source_columns()
        self.ws.print_area = f"B1:{get_column_letter(self.width + 1)}{end}"
        self._keep_headings_with_details(end)
        self.book.calculation.calcMode = "auto"
        self.book.calculation.fullCalcOnLoad = True
        self.book.calculation.forceFullCalc = True
        _literal_text(self.ws, set(self.formulas))

    def _keep_headings_with_details(self, end):
        """标题行不落在页底与明细分开：按纸张、页边距、按宽缩放和固定行高估算分页，标题连同其下第一行明细
        放不进本页时在标题前分页。01af1fec 验收 B901 箱单第 1 页最后一行是“PO: 803728 (B90126138)”，明细在第 2 页。
        列宽按每字符 7 像素加 7 像素余白折算：以第 22 轮 LibreOffice 实际分页校准（E901 第 1、3 页止于第 26、56 行，
        B901 箱单第 1 页止于第 24 行），不加分页符时与实际分页一致。"""
        ws = self.ws
        if not self.headings:
            return
        margins = ws.page_margins
        landscape = ws.page_setup.orientation == "landscape"
        page_width, page_height = (841.89, 595.28) if landscape else (595.28, 841.89)
        points = sum(((ws.column_dimensions[get_column_letter(c)].width or 8.43) * 7 + 7) * 0.75
                     for c in range(2, self.width + 2))
        scale = min(1.0, (page_width - (margins.left + margins.right) * 72) / points) if points else 1.0
        capacity = (page_height - (margins.top + margins.bottom) * 72) / scale * 0.995
        height = lambda r: ws.row_dimensions[r].height or ws.sheet_format.defaultRowHeight or 15
        titles = [int(x) for x in re.findall(r"\d+", str(ws.print_title_rows or ""))]
        repeated = sum(height(r) for r in range(titles[0], titles[-1] + 1)) if titles else 0
        used, row = 0.0, 1
        while row <= end:
            if row in self.headings and used > repeated:
                last = row
                while last in self.headings and last < end:
                    last += 1
                if used + sum(height(r) for r in range(row, last + 1)) > capacity:
                    ws.row_breaks.append(Break(id=row - 1))
                    used = repeated
            if used + height(row) > capacity and used > repeated:
                used = repeated
            used += height(row)
            row += 1

    def save(self, path, notes):
        _save_exact_workbook(self.book, path, self.ws.title, self.numbers, lambda book, output: book.save(output),
                             {coordinate: str(result) for coordinate, (_, result) in self.formulas.items()}, notes)


def trace_comment(cell, *references):
    refs = list(dict.fromkeys(ref for ref in references if isinstance(ref, str) and ref))
    if refs:
        cell.comment = Comment("\n".join(refs), "local-doc-output")


def b901_order_title(item):
    pi_no = item.get("pi_no")
    # 客户 PO 号为空（他票组）时不留双空格：此前示例 验收 B901 箱单“PO:  (EX-B90125159-G90125054)”。
    return "PO: " + " ".join(part for part in (item.get("customer_po_no"), f"({pi_no})" if pi_no else None) if part)


def _split_e901_address_lines(address):
    if not address:
        return []
    raw_lines = [line.strip() for line in address.splitlines() if line.strip()]
    if len(raw_lines) >= 2:
        return [raw_lines[0], raw_lines[1], ", ".join(raw_lines[2:])] if len(raw_lines) > 2 else raw_lines
    text = raw_lines[0] if raw_lines else ""
    if len(text) <= 55:
        return [text]
    words, lines, cur = text.split(), [], ""
    for w in words:
        candidate = f"{cur} {w}".strip()
        if len(candidate) > 55 and cur and len(lines) < 2:
            lines.append(cur)
            cur = w
        else:
            cur = candidate
    if cur:
        lines.append(cur)
    return lines[:3]


def _populate_header(sheet, data, layout):
    if layout == "b901_invoice":
        sheet.put_header(2, 1, data.get("seller_name"), fit_end_col=6)
        sheet.put_header(3, 1, data.get("seller_address"), fit_end_col=6)
        sheet.put_header(6, 1, "CUSTOMER: " + (data.get("customer_name") or ""))
        sheet.put_header(7, 1, data.get("customer_address"), fit_end_col=2)
        sheet.put_header(7, 4, "DATE：" + (data.get("invoice_date") or ""))
        sheet.put_header(5, 1, "PROFORMA INVOICE\n预出货 PI")
        sheet.put_header(8, 1, "PI 号")
        sheet.put_header(9, 1, "PI NO.: " + (data.get("pi_no") or ""))
        sheet.put_header(9, 4, "From：" + (data.get("shipped_from") or ""))
        sheet.put_header(11, 1, "CONTRACT NO.: " + (data.get("pi_no") or ""), fit_end_col=3)
        sheet.put_header(11, 4, "To：" + (data.get("shipped_to") or ""))
        sheet.put_header(12, 1, "YOUR CONTRACT NO.: " + (data.get("customer_contract_no") or ""), fit_end_col=3)
        sheet.put_header(13, 4, "SHIPPED PER: " + (data.get("shipped_per") or ""), fit_end_col=6)
        sheet.put_header(14, 1, "Delivery Term：" + (data.get("delivery_term") or ""))
        sheet.put_header(14, 4, "CONTAINER NO.: " + (data.get("container_no") or ""))
    elif layout == "b901_packing":
        sheet.put_header(2, 1, data.get("seller_name"), fit_end_col=14)
        sheet.put_header(3, 1, data.get("seller_address"), fit_end_col=14)
        sheet.ws.merge_cells("A6:N6")
        sheet.put_header(6, 1, data["subtitle"])
        sheet.ws.row_dimensions[6].height = 18
        if data["unit"]:
            sheet.put_header(13, 7, "Product Qty\n" + data["unit"])
        sheet.put_header(7, 1, f"SHIPPED FROM {data.get('shipped_from') or ''} TO {data.get('shipped_to') or ''}".strip())
        sheet.put_header(7, 8, "DATE：" + (data.get("invoice_date") or ""))
        sheet.put_header(8, 1, "CONTRACT NO.: " + (data.get("pi_no") or ""), fit_end_col=7)
        sheet.put_header(8, 8, "INVOICE NO.: " + (data.get("invoice_no") or ""))
        sheet.put_header(9, 1, "YOUR CONTRACT NO.: " + (data.get("customer_contract_no") or ""), fit_end_col=7)
        sheet.put_header(9, 8, "SHIPPED PER: " + (data.get("shipped_per") or ""), fit_end_col=12)
        sheet.put_header(10, 1, "CUSTOMER: " + (data.get("customer_name") or ""))
        sheet.put_header(10, 8, "CONTAINER NO.: " + (data.get("container_no") or ""))
        sheet.put_header(11, 1, data.get("customer_address"), fit_end_col=3)
        term = data.get("delivery_term")
        sheet.put_header(15, 1, f"TERMS ARE {term}" if term else None)
    elif layout == "e901":
        sheet.put_header(1, 1, data.get("seller_name"), fit_end_col=sheet.width)
        sheet.put_header(2, 1, data.get("seller_address"), fit_end_col=sheet.width)
        sheet.put_header(5, 1, "APPLICANT: " + (data.get("customer_name") or ""))
        addr_lines = _split_e901_address_lines(data.get("customer_address"))
        for idx, line in enumerate(addr_lines):
            sheet.put_header(6 + idx, 1, line)
        sheet.put_header(6, 5, "DATE / Дата：" + (data.get("invoice_date") or ""))
        sheet.put_header(8, 5, "From / Из：" + (data.get("shipped_from") or ""))
        if "subtitle" in data:
            sheet.put_header(10, 1, "INVOICE NO. / Инвойс №:")
            sheet.put_header(4, 1, sheet.ws['A4'].value + '\n' + data['subtitle'])
        else:
            sheet.put_header(10, 1, "PI NO.: " + (data.get("pi_no") or ""))
        if data.get("shipped_per"):
            sheet.put_header(11, 7, "SHIPPED PER: " + data["shipped_per"])
        sheet.put_header(10, 5, "To / В：" + (data.get("shipped_to") or ""))
        sheet.put_header(11, 1, "CONTRACT NO.: " + (data.get("pi_no") or ""))
        sheet.put_header(12, 1, "Delivery Term / Условия：" + (data.get("delivery_term") or ""))
        sheet.put_header(12, 5, "CONTAINER NO.: " + (data.get("container_no") or ""))


def _write_shipping_mark_box(sheet, start_row, width, data, *, proto_row, side_col):
    main_lines = list(data.get("main_mark_lines") or [])
    if not main_lines and data.get("main_mark"):
        main_lines = [data["main_mark"]]
    side_lines = list(data.get("side_mark_lines") or [])
    if not side_lines and data.get("side_mark"):
        side_lines = [data["side_mark"]]

    content_rows = max(4, len(main_lines), len(side_lines))
    end_row = start_row + content_rows
    for r in range(start_row, end_row + 1):
        sheet.apply_proto(r, proto_row, end_col=width)
        for c in range(1, width + 1):
            b = copy(sheet.ws.cell(r, c).border)
            b.left = _side("medium" if c == 1 else None)
            b.right = _side("medium" if c == width else None)
            b.top = _side("medium" if r == start_row else None)
            b.bottom = _side("medium" if r == end_row else None)
            sheet.ws.cell(r, c).border = b

    sheet.put(start_row, 1, "唛头/Shipping Mark:", wrap=False)
    for idx in range(content_rows):
        r = start_row + 1 + idx
        if idx < len(main_lines):
            sheet.put(r, 2, main_lines[idx], wrap=False)
        if idx < len(side_lines):
            sheet.put(r, side_col, side_lines[idx], wrap=False)
    return end_row + 1


def _write_footer_lines(sheet, row, data, *, merge_cols, proto_row, first_bold=False):
    raw = data.get("footer_text") or ""
    for idx, value in enumerate(raw.splitlines()):
        sheet.apply_proto(row, proto_row, end_col=sheet.width)
        if merge_cols and sheet.width > 1:
            sheet.merged(row, 1, sheet.width, value, bold=(first_bold and idx == 0), fit=bool(value and len(value) > 85))
        else:
            sheet.put(row, 1, value, bold=(first_bold and idx == 0), wrap=False)
        row += 1
    return row


def _b901_line_amount(s, row, item, fmt):
    """Line amount = ROUND(quantity x unit price, 2); a kit uses its pricing quantity, kept in column I (outside the print area)."""
    price, amount = number(item.get("unit_price")), item.get("amount")
    quantity = number(item.get("quantity"))
    operand = f"D{row}"
    if item.get("pricing_group_id"):
        pricing = number(item.get("pricing_quantity"))
        if pricing is not None and pricing != quantity:
            if s.ws.cell(16, 9).value is None:
                s.ws.cell(16, 9)._style = copy(s.ws.cell(16, 8)._style)
                s.put_header(16, 9, "计价数量")
                s.ws.column_dimensions["I"].width = 10
            s.ws.cell(row, 9)._style = copy(s.proto_styles[19][8])
            s.put(row, 9, item["pricing_quantity"], numeric=True, fmt=CUSTOMER_INT_FMT)
            operand = f"I{row}"
        if pricing is not None:
            quantity = pricing
    s.put_computed(row, 6, line_amount_formula(f"{operand}*E{row}", product(quantity, price), amount), amount, fmt=fmt)


def b901_invoice(data, path, day):
    s = Sheet("预出货PI", 6, "b901_invoice_template.xlsx", 17, 19)
    _populate_header(s, data, "b901_invoice")
    currency = "see row" if data.get("mixed_currencies") else (data.get("currency") or "")
    if currency:
        s.put_header(16, 5, f"Unit Price({currency})")
        s.put_header(16, 6, f"Amount({currency})")

    row, previous_po, previous_desc = 17, object(), None
    price_groups = {}
    product_rows = []
    doc_currency = None if data.get("mixed_currencies") else data.get("currency")

    for item in data["lines"]:
        po = (item.get("customer_po_no"), item.get("pi_no"))
        if po != previous_po:
            s.apply_proto(row, 17, end_col=6)
            s.put(row, 2, b901_order_title(item), bold=True, wrap=False)
            s.frame_table_row(row, 1, 6)
            s.headings.add(row)
            row += 1
            previous_desc = None
        previous_po = po

        description = item.get("description_group")
        if description and description != previous_desc:
            s.apply_proto(row, 18, end_col=6)
            s.merged(row, 2, 6, description, bold=False)
            s.frame_table_row(row, 1, 6)
            s.headings.add(row)
            row += 1
        previous_desc = description

        line_cur = item.get("currency", data.get("currency"))
        product_rows.append(row)
        s.apply_proto(row, 19, end_col=8)
        s.put(row, 1, item.get("item_no"))
        s.put(row, 2, money_description(item, data.get("mixed_currencies")))
        s.put(row, 3, item.get("hs_code"))
        s.put(row, 4, item.get("quantity"), numeric=True, fmt=CUSTOMER_INT_FMT)
        s.put(row, 5, item.get("unit_price"), numeric=True, fmt=customer_currency_format(line_cur, 3))
        _b901_line_amount(s, row, item, customer_currency_format(line_cur, 2))
        s.frame_table_row(row, 1, 6)
        _fit_wrapped_description(s.ws, s.ws.cell(row, 2), 2)

        source_columns(s, row, item)

        if item.get("pricing_group_id"):
            price_groups.setdefault((item.get("_source_name"), item["pricing_group_id"], item.get("shared_unit_price", True)), []).append(row)
        row += 1

    for group_key, members in price_groups.items():
        if len(members) > 1 and members == list(range(members[0], members[-1] + 1)):
            for col in ((5, 6) if group_key[2] else (6,)):
                s.ws.merge_cells(start_row=members[0], start_column=col, end_row=members[-1], end_column=col)

    # Subtotal row (unmerged col B, matching reference)
    sub_row = row
    s.apply_proto(sub_row, 20, end_col=6)
    s.put(sub_row, 2, "Subtotal:")
    s.put_amount(sub_row, 6, f"=ROUND(SUM(F17:F{sub_row - 1}),2)" if sub_row > 17 else None,
                 s.column_values(6, 17, sub_row - 1), 2, data.get("merchandise_total"),
                 fmt=customer_currency_format(doc_currency, 2))
    s.frame_table_row(sub_row, 1, 6)
    row = sub_row + 1

    for charge in data["additional_charges"]:
        s.apply_proto(row, 20, end_col=6)
        s.put(row, 7, charge.get("pi_no"))
        charge_text = money_description(charge, data.get("mixed_currencies"))
        s.put(row, 2, charge_text, wrap=True)
        charge_cur = charge.get("currency") or doc_currency
        s.put(row, 6, charge.get("amount"), numeric=True, fmt=customer_currency_format(charge_cur, 2))
        s.frame_table_row(row, 1, 6)
        _fit_wrapped_description(s.ws, s.ws.cell(row, 2), 2)
        row += 1

    charge_rows = range(sub_row + 1, row)
    # TOTAL row (col A unmerged, medium bottom border)
    s.apply_proto(row, 21, end_col=6)
    s.put(row, 1, "TOTAL", bold=True)
    s.put_amount(row, 4, f"=SUM(D17:D{sub_row - 1})" if sub_row > 17 else None,
                 s.column_values(4, 17, sub_row - 1), None, data.get("total_quantity"), fmt=CUSTOMER_INT_FMT, bold=True)
    s.put_amount(row, 6, f"=ROUND(SUM(F{sub_row}:F{row - 1}),2)", s.column_values(6, sub_row, row - 1), 2,
                 data.get("grand_total"), fmt=customer_currency_format(doc_currency, 2), bold=True)
    s.frame_table_row(row, 1, 6, bottom_style="medium")
    row += 1

    # SAY row (A:F merged, medium bottom border)
    say_text = format_total_amount_text(data["grand_total"], data.get("currency")) if data.get("grand_total") is not None else None
    s.apply_proto(row, 22, end_col=6)
    s.merged(row, 1, 6, say_text, fit=bool(say_text and len(say_text) > 95))
    s.frame_table_row(row, 1, 6, bottom_style="medium")
    row += 1

    # Boxed 5-row shipping marks
    row = _write_shipping_mark_box(s, row, 6, data, proto_row=23, side_col=4)
    # Blank spacer row + bank/account footer + SIGNATURE underline
    row += 1
    row = _write_footer_lines(s, row, data, merge_cols=True, proto_row=24)
    s.apply_proto(row, 25, end_col=6)
    s.put(row, 2, "SIGNATURE:", bold=True)
    finish_pi(s, data, path, row, product_rows, charge_rows)


def b901_packing(data, path, day):
    s = Sheet("预估PL", 14, "b901_packing_template.xlsx", 16, 18)
    _populate_header(s, data, "b901_packing")
    # 模板第13行（英文表头）只有一行半高：“Net weight/CTN”等窄列表头折三行被截断，0.6.5 起就如此。
    s.ws.row_dimensions[13].height = 40
    s.put_header(15, 16, "客户PO、采购PO、工厂及来源箱单行号")

    row = 16
    anchors = []
    by_group = {}
    for line in data["lines"]:
        by_group.setdefault(line["pallet_group_id"], []).append(line)
    previous_po = object()
    previous_description = None   # 同一订单内标题只印一次，换托不重复印

    for group in data["pallet_groups"]:
        start = row
        first_product = None
        members = []
        for item in by_group.get(group["pallet_group_id"], []):
            po = (item.get("customer_po_no"), item.get("pi_no"))
            if po != previous_po:
                s.apply_proto(row, 16, end_col=14)
                s.put(row, 3, b901_order_title(item), bold=True, wrap=False)
                s.frame_table_row(row, 1, 14)
                s.headings.add(row)
                row += 1
                previous_description = None
            previous_po = po

            if item.get("description_group") and item["description_group"] != previous_description:
                s.apply_proto(row, 17, end_col=14)
                # Above first_product we can merge C:K; once product rows started, merge C:E so F can merge vertically
                end_col = 11 if first_product is None else 5
                s.merged(row, 3, end_col, item["description_group"], bold=False)
                s.frame_table_row(row, 1, 14)
                s.headings.add(row)
                row += 1
            previous_description = item.get("description_group")

            if first_product is None:
                first_product = row
            s.apply_proto(row, 18, end_col=16)
            s.put(row, 2, item.get("item_no"), wrap=True)
            s.put(row, 3, item.get("description"))
            for col, key in ((4, "pcs_per_carton"), (5, "cartons")):
                s.put(row, col, item.get(key), numeric=True, fmt=CUSTOMER_INT_FMT)
            cartons = (f"E{row}", item.get("cartons"))
            members.append((f"E{row}", item))
            s.put_computed(row, 7, product_formula([[(f"D{row}", item.get("pcs_per_carton")), cartons]], item.get("quantity")),
                           item.get("quantity"), fmt=CUSTOMER_INT_FMT)
            count = number(item.get("cartons"))
            for col, letter, key in ((8, "H", "net_weight"), (10, "J", "gross_weight")):
                unit = decimal_text(number(item[key]) / count) if item.get(key) is not None and count else None
                s.put(row, col, unit, numeric=True, fmt=CUSTOMER_WEIGHT_FMT)
                s.put_computed(row, col + 1, product_formula([[cartons, (f"{letter}{row}", unit)]], item.get(key)),
                               item.get(key), fmt=CUSTOMER_WEIGHT_FMT)
            s.put(row, 12, _optional_size_text(item.get("carton_size_cm"), "carton size"))
            _fit_wrapped_column_text(s.ws, s.ws.cell(row, 12), row)
            s.frame_table_row(row, 1, 14)
            _fit_wrapped_description(s.ws, s.ws.cell(row, 2), 2)
            _fit_wrapped_description(s.ws, s.ws.cell(row, 3), 3)

            source_columns(s, row, item)
            row += 1

        from ..baseline.layout_data import pallet_size_display

        anchor_f = first_product
        if group["crate_pallets"] is not None:
            anchors.append(anchor_f)
        group_weights(s, group, first_product, row - 1, 9, 11)
        s.put(start, 1, group.get("pallet_no"), wrap=False, align_h="center")
        s.put(anchor_f, 6, group.get("crate_pallets"), numeric=True, fmt=CUSTOMER_INT_FMT)
        s.put(start, 13, pallet_size_display(group), wrap=True, align_h="center")
        s.put_computed(start, 14, volume_formula(group, members, f"F{anchor_f}"), group.get("cbm_unrounded"),
                       fmt=CUSTOMER_CBM_FMT)
        for col in (1, 13, 14):
            if row - start > 1:
                s.ws.merge_cells(start_row=start, start_column=col, end_row=row - 1, end_column=col)
        if row - anchor_f > 1:
            s.ws.merge_cells(start_row=anchor_f, start_column=6, end_row=row - 1, end_column=6)

        _fit_wrapped_column_text(s.ws, s.ws.cell(start, 13), row - 1)

    if data["has_tare"]:
        s.apply_proto(row, 18, end_col=14)
        s.put(row, 3, "PALLET")
        s.put(row, 11, data["pallet_tare_weight"], numeric=True, fmt=CUSTOMER_WEIGHT_FMT)
        s.frame_table_row(row, 1, 14)
        row += 1

    # TOTAL row (A:C merged matching reference A31:C31)
    s.apply_proto(row, 19, end_col=14)
    s.merged(row, 1, 3, "TOTAL", bold=True, fit=False)
    pl_totals(s, data, row, anchors, (5, 6, 7, 9, 11, 14))
    s.frame_table_row(row, 1, 14)
    row += 1

    # SAY row (A:N merged matching reference A33:N33)
    say_text = (
        _say_text(int(data["total_cartons"]), int(data["total_pallets"]))
        if data.get("total_cartons") is not None and data.get("total_pallets") is not None
        else None
    )
    s.apply_proto(row, 20, end_col=14)
    s.merged(row, 1, 14, say_text, fit=bool(say_text and len(say_text) > 120))
    s.frame_table_row(row, 1, 14)
    row += 1

    # Boxed 5-row shipping marks + SIGNATURE underline
    row = _write_shipping_mark_box(s, row, 14, data, proto_row=21, side_col=5)
    s.apply_proto(row, 22, end_col=14)
    s.put(row, 9, "SIGNATURE:", bold=True)
    s.finish(row)
    s.save(path, data["notes"])


def _compress_e901_image(pixels, tile_width, cache):
    """Shrink oversized E901 images to at most 2x displayed pixels while keeping aspect ratio."""
    from openpyxl.utils.units import pixels_to_EMU
    from PIL import Image as PILImage

    with PILImage.open(BytesIO(pixels)) as opened:
        w, h = opened.size
        factor = min((tile_width - 2) / w, 75 / h)
        dw, dh = w * factor, h * factor
        ext_w, ext_h = pixels_to_EMU(dw), pixels_to_EMU(dh)
        tw = max(1, (2 * ext_w) // 9525)
        th = max(1, (2 * ext_h) // 9525)
        key = (pixels, tw, th)
        if key not in cache:
            if w <= tw and h <= th:
                cache[key] = pixels
            else:
                opened.load()
                pil = opened
                if pil.mode not in ("RGB", "RGBA"):
                    if pil.mode in ("LA", "PA") or (pil.mode == "P" and "transparency" in pil.info):
                        pil = pil.convert("RGBA")
                    else:
                        pil = pil.convert("RGB")
                resample = getattr(PILImage, "Resampling", PILImage).LANCZOS
                resized = pil.resize((tw, th), resample)
                buf = BytesIO()
                resized.save(buf, format="PNG", optimize=True)
                cache[key] = buf.getvalue()
    return cache[key], dw, dh, ext_w, ext_h


def source_columns(sheet, row, item):
    left = sheet.width + 1
    ref = sheet.put(row, left, item['pi_trace'])
    _fit_wrapped_description(sheet.ws, ref, left)
    sheet.put(row, left + 1, item['po_trace'])
    trace_comment(sheet.ws.cell(row, left), item.get('source_ref'), item.get('_component_evidence'))
    trace_comment(sheet.ws.cell(row, left + 1), *item.get('po_source_refs', []), item.get('source_remark'))


def pictures(ws, row, column, image, cache, width=95):
    from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
    from openpyxl.drawing.xdr import XDRPositiveSize2D
    from openpyxl.utils.units import pixels_to_EMU

    if not image:
        return
    tiles = (image,) if isinstance(image, bytes) else image
    columns = min(2, len(tiles))
    tile_width = width / columns
    for index, pixels in enumerate(tiles):
        compressed, dw, dh, ext_w, ext_h = _compress_e901_image(pixels, tile_width, cache)
        img = Image(BytesIO(compressed))
        img.width, img.height = dw, dh
        img.anchor = OneCellAnchor(
            _from=AnchorMarker(col=column - 1, row=row - 1,
                               colOff=pixels_to_EMU(2 + (index % columns) * tile_width),
                               rowOff=pixels_to_EMU(2 + (index // columns) * 80)),
            ext=XDRPositiveSize2D(ext_w, ext_h),
        )
        ws.add_image(img)
    ws.row_dimensions[row].height = max(ws.row_dimensions[row].height or 0, 62 * ((len(tiles) + columns - 1) // columns))


def pi_appendix(ws, data, row, product_rows, charge_rows, first, last, numbers, results):
    """在签名后排好分计、附图。客户版此时还未移动来源列。"""
    for groups, records, rows, column, key, field, label in (
        (data['quantity_totals'], data['lines'], product_rows, 4, 'unit', 'quantity', '数量'),
        (data['currency_totals'], data['lines'] + data['additional_charges'], [*product_rows, *charge_rows],
         last, 'currency', 'amount', '金额'),
    ):
        if len(groups) == 1:
            continue
        for group in groups:
            if not group[key]:
                continue
            row += 1
            ws.merge_cells(start_row=row, start_column=first, end_row=row, end_column=last - 1)
            ws.cell(row, first).value = label + ' / ' + group[key]
            refs = [ws.cell(r, column).coordinate for item, r in zip(records, rows, strict=True)
                    if item.get('quantity_unit' if key == 'unit' else key) == group[key]]
            values = [Decimal(str(numbers.get(c, results.get(c)))) for c in refs if c in numbers or c in results]
            if group[field] is not None and values and sum(values) == group[field]:
                _stage_formula(ws, row, last, '=SUM(' + ','.join(refs) + ')', group[field], results)
            else:
                _stage_number(ws, row, last, group[field], numbers)
            ws.cell(row, last).number_format = '#,##0.00' if field == 'amount' else CUSTOMER_INT_FMT
    if last == 6:
        cache = {}
        for item in data['lines']:
            if item['image']:
                row += 1
                ws.merge_cells(start_row=row, start_column=first, end_row=row, end_column=3)
                cell = ws.cell(row, first)
                cell.value = '\n'.join(v for v in (item['pi_trace'], item.get('item_no')) if v)
                cell.alignment = Alignment(wrap_text=True, vertical='center')
                pictures(ws, row, 4, item['image'], cache, 210)
                _fit_wrapped_description(ws, cell, 3)
    return row


def finish_pi(s, data, path, row, product_rows, charge_rows):
    results = {c: value for c, (_, value) in s.formulas.items()}
    end = pi_appendix(s.ws, data, row, product_rows, charge_rows, 1, s.width, s.numbers, results)
    for c, result in results.items():
        if c not in s.formulas:
            s.formulas[c] = (s.ws[c].value, result)
    s.finish(end)
    s.save(path, data['notes'])


def group_weights(s, group, first, last, net, gross):
    for key, col in (('net', net), ('gross', gross)):
        if key in group:
            s.put(first, col, group[key], numeric=True, fmt=CUSTOMER_WEIGHT_FMT)
            if first < last:
                s.ws.merge_cells(start_row=first, start_column=col, end_row=last, end_column=col)


def pl_totals(s, data, row, anchors, columns):
    results = {c: value for c, (_, value) in s.formulas.items()}
    for col, key, fmt in zip(columns, ('total_cartons', 'total_pallets', 'total_quantity', 'total_net_weight',
                                       'total_gross_weight', 'total_cbm'),
                             [CUSTOMER_INT_FMT] * 3 + [CUSTOMER_WEIGHT_FMT] * 2 + [CUSTOMER_CBM_FMT], strict=True):
        expr = sum_formula(get_column_letter(col), s.body_start, row - 1, data[key], s.numbers, results,
                           anchors=anchors if key == 'total_pallets' else None)
        s.put_computed(row, col, expr, data[key], fmt=fmt)


def e901_rows(s, data):
    _populate_header(s, data, 'e901')
    s.apply_proto(17, 17, end_col=s.width)
    s.ws.merge_cells('E17:G17')
    s.put(17, 5, data.get('delivery_term'), bold=True, wrap=True, align_h='center')
    _fit_wrapped_description(s.ws, s.ws['E17'], 7)
    s.frame_table_row(17)
    previous = None
    cache = {}
    row = 18
    for item in data['lines']:
        group = item.get('description_group')
        if group and group != previous:
            s.apply_proto(row, 18, end_col=s.width)
            s.put(row, 2, group, bold=True, wrap=True, align_h='left')
            _fit_wrapped_description(s.ws, s.ws.cell(row, 2), 2)
            s.frame_table_row(row)
            s.headings.add(row)
            row += 1
        previous = group
        s.apply_proto(row, 19)
        s.put(row, 1, item.get('item_no'), wrap=True)
        s.put(row, 2, money_description(item, s.width == 8 and data.get('mixed_currencies')), wrap=True)
        source_columns(s, row, item)
        pictures(s.ws, row, 3, item['image'], cache)
        for c in (1, 2):
            _fit_wrapped_description(s.ws, s.ws.cell(row, c), c)
        s.frame_table_row(row)
        yield row, item
        row += 1


def e901_footer(s, row, data, say):
    s.apply_proto(row, 21, end_col=s.width)
    s.merged(row, 1, s.width, say, bold=True)
    s.frame_table_row(row, bottom_style='medium')
    row += 2
    if s.width == 8:
        row = _write_footer_lines(s, row, data, merge_cols=True, proto_row=22, first_bold=True)
    if data.get('main_mark') or data.get('side_mark'):
        row = _write_shipping_mark_box(s, row + 1, s.width, data, proto_row=22, side_col=4)
    row += 1
    s.apply_proto(row, 22, end_col=s.width)
    start = 5 if s.width == 8 else 9
    s.put(row, start, 'SIGNATURE:', bold=True, wrap=False)
    for col in range(start + 1, start + 4):
        border = copy(s.ws.cell(row, col).border)
        border.bottom = _side('thin')
        s.ws.cell(row, col).border = border
    return row


def e901_invoice(data, path, day):
    s = Sheet('预出货PI', 8, 'e901_pi_template.xlsx')
    doc_currency = None if data.get('mixed_currencies') else data.get('currency')
    currency = 'see row' if data.get('mixed_currencies') else doc_currency
    if currency:
        s.put_header(14, 6, f'Unit price Packing({currency})')
        s.put_header(15, 5, f'Unit Price({currency})')
        s.put_header(15, 8, f'Amount({currency})')
        s.put_header(16, 5, f'Цена, {currency}')
        s.put_header(16, 8, f'Сумма, {currency}')
    product_rows = []
    for row, item in e901_rows(s, data):
        product_rows.append(row)
        cur = item.get('currency')
        s.put(row, 4, item.get('quantity'), numeric=True, fmt=CUSTOMER_INT_FMT)
        for col, key in ((5, 'unit_price'), (6, 'bag_fee_per_piece'), (7, 'label_fee_per_carton')):
            s.put(row, col, item.get(key), numeric=True, fmt=customer_currency_format(cur, 3))
        s.put(row, 11, item.get('billing_cartons'), numeric=True, fmt=CUSTOMER_INT_FMT)
        if item.get('quantity') == 0:
            s.put(row, 8, 0, numeric=True, fmt=customer_currency_format(cur))
            continue
        fees = [number(item.get(key)) or Decimal(0) for key in ('unit_price', 'bag_fee_per_piece', 'label_fee_per_carton')]
        value = total([product(number(item.get('quantity')), fees[0] + fees[1]),
                       product(fees[2], number(item.get('billing_cartons')) or Decimal(0))])
        expr = line_amount_formula(f'D{row}*(E{row}+F{row})+G{row}*K{row}', value, item['amount']) if item.get('unit_price') is not None else None
        s.put_computed(row, 8, expr, item['amount'], fmt=customer_currency_format(cur))
    row += 1
    charge_rows = range(row, row + len(data['additional_charges']))
    for charge in data['additional_charges']:
        s.apply_proto(row, 19, end_col=8)
        s.merged(row, 1, 7, money_description(charge, data.get('mixed_currencies')))
        s.put(row, 8, charge.get('amount'), numeric=True, fmt=customer_currency_format(charge.get('currency')))
        s.put(row, 9, charge.get('pi_no'))
        s.frame_table_row(row)
        row += 1
    s.apply_proto(row, 20, end_col=8)
    s.merged(row, 1, 2, 'TOTAL', bold=True, fit=False)
    s.put_amount(row, 4, f'=SUM(D18:D{row - 1})', s.column_values(4, 18, row - 1), None,
                 data['total_quantity'], fmt=CUSTOMER_INT_FMT, bold=True)
    s.put_amount(row, 8, f'=ROUND(SUM(H18:H{row - 1}),2)', s.column_values(8, 18, row - 1), 2,
                 data['grand_total'], fmt=customer_currency_format(doc_currency), bold=True)
    s.frame_table_row(row, bottom_style='medium')
    say = format_total_amount_text(data['grand_total'], doc_currency) if data['grand_total'] is not None else None
    end = e901_footer(s, row + 1, data, say)
    finish_pi(s, data, path, end, product_rows, charge_rows)


def e901_packing(data, path, day):
    s = Sheet('预估PL', 13, 'e901_packing_template.xlsx')
    if data['unit']:
        s.put_header(15, 4, 'Quantity\n' + data['unit'])
    groups = {g['pallet_group_id']: g for g in data['pallet_groups']}
    anchors = []
    for i, (row, item) in enumerate(e901_rows(s, data)):
        gid = item['pallet_group_id']
        if not i or data['lines'][i - 1]['pallet_group_id'] != gid:
            start = row
            members = []
        members.append((f'F{row}', item))
        for col, key in ((5, 'pcs_per_carton'), (6, 'cartons'), (8, 'net_weight'), (9, 'gross_weight')):
            s.put(row, col, item[key], numeric=True, fmt=CUSTOMER_INT_FMT if col < 7 else CUSTOMER_WEIGHT_FMT)
        expr = product_formula([[(f'E{row}', item['pcs_per_carton']), (f'F{row}', item['cartons'])]], item['quantity'])
        s.put_computed(row, 4, expr, item['quantity'], fmt=CUSTOMER_INT_FMT)
        s.put(row, 7, _optional_size_text(item['carton_size_cm'], 'carton size'), wrap=True)
        if i + 1 < len(data['lines']) and data['lines'][i + 1]['pallet_group_id'] == gid:
            continue
        group = groups[gid]
        group_weights(s, group, start, row, 8, 9)
        if group['crate_pallets'] is not None:
            anchors.append(start)
        s.put(start, 10, group['pallet_no'])
        s.put(start, 11, group['crate_pallets'], numeric=True, fmt=CUSTOMER_INT_FMT)
        s.put(start, 12, _optional_size_text(group['pallet_size_cm'], 'pallet size'), wrap=True)
        s.put_computed(start, 13, volume_formula(group, members, f'K{start}'), group['cbm_unrounded'], fmt=CUSTOMER_CBM_FMT)
        if start < row:
            for col in range(10, 14):
                s.ws.merge_cells(start_row=start, start_column=col, end_row=row, end_column=col)
    row += 1
    if data['has_tare']:
        s.apply_proto(row, 19, end_col=13)
        s.merged(row, 1, 3, 'PALLET / 托板')
        s.put(row, 9, data['pallet_tare_weight'], numeric=True, fmt=CUSTOMER_WEIGHT_FMT)
        s.frame_table_row(row)
        row += 1
    s.apply_proto(row, 20, end_col=13)
    s.merged(row, 1, 2, 'TOTAL', bold=True, fit=False)
    pl_totals(s, data, row, anchors, (6, 11, 4, 8, 9, 13))
    s.frame_table_row(row, bottom_style='medium')
    say = _say_text(int(data['total_cartons']), int(data['total_pallets'])) if data['total_cartons'] is not None and data['total_pallets'] is not None else None
    s.finish(e901_footer(s, row + 1, data, say))
    s.save(path, data['notes'])


def verify(original, path, numbers, results):
    """按业务表＋说明回读，核对原始数值、公式缓存、文字和版面。"""
    from ..baseline.post_render import RenderedBusinessConformanceError, _expect, _read_number

    book = load_workbook(path, data_only=False)
    try:
        before, ws = original.active, book.active
        titles = [before.title, '说明']
        _expect(book.sheetnames, titles, 'worksheets')
        _expect(list(book['说明'].values), list(original['说明'].values), '说明')
        with ZipFile(path) as archive:
            _, xml = _worksheet_part(archive, ws.title, expected_titles=titles)
            cells = _worksheet_cells(xml)
        for coordinate, value in results.items():
            expr = before[coordinate].value
            _expect(ws[coordinate].value, expr, coordinate)
            _expect(cells[coordinate].find(_X + 'f').text, expr[1:], f'stored formula text at {coordinate}')
            _expect(_read_number(cells, coordinate, formula=True), Decimal(value), f'formula result at {coordinate}')
        for coordinate, value in numbers.items():
            _expect(_read_number(cells, coordinate), Decimal(value), coordinate)
        end = CellRange(ws.print_area).max_col
        for row in ws:
            for cell in row:
                c = cell.coordinate
                if 2 <= cell.column <= end and cell.comment is not None:
                    raise RenderedBusinessConformanceError(f'comment leaked into print area at {c}')
                if c in numbers or c in results:
                    _expect(cell.number_format, before[c].number_format, f'number format at {c}')
                else:
                    _expect(cell.value, before[c].value, c)
                    if cell.data_type == 'f':
                        raise RenderedBusinessConformanceError('literal became a formula')
        _expect({str(m) for m in ws.merged_cells.ranges}, {str(m) for m in before.merged_cells.ranges}, 'layout merges')
        _expect(len(ws._images), len(before._images), 'source images')
        _expect(str(ws.print_area), str(before.print_area), 'print area')
    finally:
        book.close()
