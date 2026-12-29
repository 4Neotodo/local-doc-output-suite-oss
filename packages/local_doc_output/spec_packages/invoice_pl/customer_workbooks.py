"""B901 and E901 layouts, with template-backed styling, remark columns, and exact numeric output."""
import re
from copy import copy
from decimal import Decimal, ROUND_HALF_UP
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile
from openpyxl import Workbook, load_workbook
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
    _stage_number,
    _worksheet_cells,
    _worksheet_part,
    format_total_amount_text,
    money_description,
    unit_price_number_format,
)
from .cell_formulas import line_amount_formula, product_formula, volume_formula
from .packing_list_workbook import _optional_size_text
from .semantic_data import decimal_text, identity, number, product, total
from .pi_references import pi_label, po_label

CUSTOMER_INT_FMT = "#,##0"
CUSTOMER_WEIGHT_FMT = "#,##0.00"
CUSTOMER_CBM_FMT = "#,##0.000"

_TEMPLATE_META = {
    "b901_invoice_template.xlsx": {"orientation": "portrait", "print_titles": "15:16", "proto_rows": tuple(range(17, 26))},
    "b901_packing_template.xlsx": {"orientation": "landscape", "print_titles": "12:14", "proto_rows": tuple(range(16, 23))},
    "e901_combined_template.xlsx": {"orientation": "landscape", "print_titles": "14:16", "proto_rows": tuple(range(17, 23))},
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


def _compact_ref_label(ref_value):
    parsed = identity(ref_value)
    if parsed and parsed.worksheet_name and parsed.physical_row:
        return f"{parsed.source_name}!{parsed.worksheet_name}:R{parsed.physical_row}"
    return ref_value or ""


def _join_parts(*parts):
    cleaned = [str(p).strip() for p in parts if p is not None and str(p).strip()]
    return " | ".join(dict.fromkeys(cleaned))


class Sheet:
    """Workbook sheet wrapper cloning styles from template prototype rows."""

    def __init__(self, title, widths, template=None, body_start=18, prototype=19):
        self.book = load_workbook(Path(__file__).with_name("templates") / template) if template else Workbook()
        self.ws = self.book.active
        self.ws.title = title
        self.template = template
        self.body_start = body_start
        self.default_proto = prototype
        self.width = len(widths)
        self.numbers, self.expected, self.formulas = {}, {}, {}
        self.proto_styles, self.proto_heights = {}, {}
        self.headings = set()   # 订单标题、商品标题行：须与下方第一行明细同页

        if template:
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
        else:
            for i, width in enumerate(widths, 1):
                self.ws.column_dimensions[get_column_letter(i)].width = width
            self.ws.page_setup.orientation = "portrait"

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
        self.expected[cell.coordinate] = (False, value)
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
        self.expected[cell.coordinate] = (numeric, value)
        return cell

    def put_formula(self, row, col, expr, result, *, fmt="0.00", bold=False):
        """Write a formula whose independently recomputed result is `result` (Decimal text)."""
        cell = self.put(row, col, None, numeric=False, fmt=fmt, bold=bold)
        cell.value = expr
        cell.number_format = fmt
        self.formulas[cell.coordinate] = (expr, Decimal(str(result)))
        self.expected.pop(cell.coordinate, None)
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
            spec = self.expected.get(self.ws.cell(r, col).coordinate)
            if spec and spec[0] and spec[1] is not None:
                values.append(spec[1])
            elif (f := self.formulas.get(self.ws.cell(r, col).coordinate)):
                values.append(f[1])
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
        self.expected = {coordinate(old): spec for old, spec in self.expected.items()}
        self.numbers = {coordinate(old): value for old, value in self.numbers.items()}

        merges = MultiCellRange()
        for old in ws.merged_cells.ranges:
            area = CellRange(str(old))
            if area.max_col <= self.width:
                area.shift(col_shift=1)
            elif area.min_col == area.max_col == self.width + 1:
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
        for row in range(self.body_start, end + 1):
            _fit_wrapped_description(self.ws, self.ws.cell(row, 1), 1, padding=0)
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

    def save(self, path):
        _save_exact_workbook(self.book, path, self.ws.title, self.numbers, lambda book, output: book.save(output),
                             {coordinate: str(result) for coordinate, (_, result) in self.formulas.items()})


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
        sheet.put_header(9, 1, "INVOICE NO.: " + (data.get("invoice_no") or ""))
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
        sheet.put_header(7, 1, f"SHIPPED FROM {data.get('shipped_from_country') or ''} TO {data.get('shipped_to_country') or ''}".strip())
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
        sheet.put_header(1, 1, data.get("seller_name"), fit_end_col=13)
        sheet.put_header(2, 1, data.get("seller_address"), fit_end_col=13)
        sheet.put_header(5, 1, "APPLICANT: " + (data.get("customer_name") or ""))
        addr_lines = _split_e901_address_lines(data.get("customer_address"))
        for idx, line in enumerate(addr_lines):
            sheet.put_header(6 + idx, 1, line)
        sheet.put_header(6, 5, "DATE / Дата：" + (data.get("invoice_date") or ""))
        sheet.put_header(8, 5, "From / Из：" + (data.get("shipped_from") or ""))
        sheet.put_header(10, 1, "INVOICE NO. / Инвойс №: " + (data.get("invoice_no") or ""))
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


def b901_invoice(data, day):
    s = Sheet("INVOICE", [19.625, 32.625, 14.375, 16.375, 12.2, 20.625], "b901_invoice_template.xlsx", 17, 19)
    _populate_header(s, data, "b901_invoice")
    currency = "see row" if data.get("mixed_currencies") else (data.get("currency") or "")
    if currency:
        s.put_header(16, 5, f"Unit Price({currency})")
        s.put_header(16, 6, f"Amount({currency})")

    row, previous_po, previous_desc = 17, object(), None
    price_groups = {}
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
        is_anchor = item.get("pricing_anchor", True)
        s.apply_proto(row, 19, end_col=8)
        s.put(row, 1, item.get("item_no"))
        s.put(row, 2, money_description(item, data.get("mixed_currencies")))
        s.put(row, 3, item.get("hs_code"))
        s.put(row, 4, item.get("quantity"), numeric=True, fmt=CUSTOMER_INT_FMT)
        s.put(
            row,
            5,
            item.get("unit_price") if is_anchor or not item.get("shared_unit_price", True) else None,
            numeric=True,
            fmt=customer_currency_format(line_cur, 3),
        )
        amount_fmt = customer_currency_format(line_cur, 2)
        if not is_anchor:
            s.put(row, 6, None, numeric=True, fmt=amount_fmt)
        else:
            _b901_line_amount(s, row, item, amount_fmt)
        s.frame_table_row(row, 1, 6)
        _fit_wrapped_description(s.ws, s.ws.cell(row, 2), 2)

        # Out-of-print remark columns G (7) and H (8); never attach comments inside A:F
        pi_remark = pi_label(item)
        po_remark = _join_parts(
            po_label(item),
            item.get("source_remark"),
            item.get("_component_evidence"),
        )
        s.put(row, 7, pi_remark or None, proto=19)
        s.put(row, 8, po_remark or None, proto=19)
        trace_comment(s.ws.cell(row, 7), item.get("source_ref"), item.get("_component_evidence"))
        trace_comment(s.ws.cell(row, 8), *item.get("po_source_refs", []), item.get("source_remark"))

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
        charge_text = money_description(charge, data.get("mixed_currencies"))
        s.put(row, 2, charge_text, wrap=True)
        charge_cur = charge.get("currency") or doc_currency
        s.put(row, 6, charge.get("amount"), numeric=True, fmt=customer_currency_format(charge_cur, 2))
        s.frame_table_row(row, 1, 6)
        _fit_wrapped_description(s.ws, s.ws.cell(row, 2), 2)
        row += 1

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
    s.finish(row)
    return s


def b901_packing(data, day):
    s = Sheet(
        "PACKING LIST",
        [9.09, 17.33, 29.74, 8.32, 7.24, 6.83, 10.62, 6.58, 11.32, 7.57, 8.32, 13.08, 14.24, 6.33],
        "b901_packing_template.xlsx",
        16,
        18,
    )
    _populate_header(s, data, "b901_packing")
    # 模板第13行（英文表头）只有一行半高：“Net weight/CTN”等窄列表头折三行被截断，0.6.5 起就如此。
    s.ws.row_dimensions[13].height = 40

    row = 16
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
            s.frame_table_row(row, 1, 14)
            _fit_wrapped_description(s.ws, s.ws.cell(row, 2), 2)
            _fit_wrapped_description(s.ws, s.ws.cell(row, 3), 3)

            # Out-of-print remark columns O (15) and P (16)
            origin = item.get('source_pi_ref') or (item.get('source_pl_ref') if item.get('_pi_refs') else None)
            pi_refs = [origin, *item.get('source_pi_refs', [])]
            pl_refs = [item.get("source_pl_ref"), *item.get("source_refs", [])]
            pi_text = pi_label(item)
            po_text = _join_parts(
                po_label(item),
                *(_compact_ref_label(r) for r in pl_refs if r),
                item.get("source_remark"),
            )
            s.put(row, 15, pi_text or None, proto=18)
            s.put(row, 16, po_text or None, proto=18)
            trace_comment(s.ws.cell(row, 15), *pi_refs)
            trace_comment(s.ws.cell(row, 16), *pl_refs, *pi_refs, item.get("source_remark"))
            row += 1

        from .layout_data import pallet_size_display

        anchor_f = first_product or start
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
        from .packing_list_workbook import _fit_wrapped_column_text

        _fit_wrapped_column_text(s.ws, s.ws.cell(start, 13), row - 1)

    if data.get("pallet_tare_weight") is not None:
        s.apply_proto(row, 18, end_col=14)
        s.put(row, 3, "PALLET")
        s.put(row, 11, data["pallet_tare_weight"], numeric=True, fmt=CUSTOMER_WEIGHT_FMT)
        s.frame_table_row(row, 1, 14)
        row += 1

    # TOTAL row (A:C merged matching reference A31:C31)
    s.apply_proto(row, 19, end_col=14)
    s.merged(row, 1, 3, "TOTAL", bold=True, fit=False)
    for col, key, places in (
        (5, "total_cartons", None),
        (6, "total_pallets", None),
        (7, "total_quantity", None),
        (9, "total_net_weight", 2),
        (11, "total_gross_weight", 2),
        (14, "total_cbm", 3),
    ):
        letter = get_column_letter(col)
        sum_text = f"SUM({letter}16:{letter}{row - 1})"
        s.put_amount(
            row,
            col,
            (f"=ROUND({sum_text},{places})" if places is not None else f"={sum_text}") if row > 16 else None,
            s.column_values(col, 16, row - 1),
            places,
            data.get(key),
            fmt=CUSTOMER_CBM_FMT if col == 14 else CUSTOMER_INT_FMT if col in (5, 6, 7) else CUSTOMER_WEIGHT_FMT,
            bold=True,
        )
    s.frame_table_row(row, 1, 14)
    row += 1

    # SAY row (A:N merged matching reference A33:N33)
    from .packing_list_workbook import _say_text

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
    return s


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


def e901(data, day, images=None):
    invoice, packing = data["invoice"], data["packing_list"]
    s = Sheet(
        "INVOICE & PACKING LIST",
        [12.125, 36.375, 33.125, 11.25, 12.625, 12.0, 11.75, 12.25, 9.75, 9.875, 11.125, 10.875, 10.375],
        "e901_combined_template.xlsx",
        18,
        19,
    )
    _populate_header(s, invoice, "e901")
    currency = "see row" if invoice.get("mixed_currencies") else (invoice.get("currency") or "")
    doc_currency = None if invoice.get("mixed_currencies") else invoice.get("currency")
    if currency:
        s.put_header(14, 6, f"Unit price Packing({currency})")
        s.put_header(15, 5, f"Unit Price({currency})")
        s.put_header(15, 8, f"Amount({currency})")
        s.put_header(16, 5, f"Цена, {currency}")
        s.put_header(16, 8, f"Сумма, {currency}")

    # R17: delivery_term row matching reference
    s.apply_proto(17, 17, end_col=13)
    s.put(17, 5, invoice.get("delivery_term"), bold=True, wrap=False, align_h="center")
    s.frame_table_row(17, 1, 13)

    original = packing.get("source_lines", packing["lines"])
    groups = {g["pallet_group_id"]: g for g in packing.get("source_pallet_groups", packing["pallet_groups"])}
    group_members = {}
    for line in original:
        group_members.setdefault(line["pallet_group_id"], []).append(line)
    linked = {}
    for line in original:
        linked.setdefault(line.get("matched_invoice_line_id"), []).append(line)
    items = [(item, linked.get(item["line_id"], [])) for item in invoice["lines"]]
    items += [(None, [item]) for item in original if not item.get("matched_invoice_line_id")]

    row = 18
    previous_group = None
    image_cache = {}
    for item, members in items:
        invoice_item = item is not None
        item = item or {}
        fallback = members[0] if members else {}
        description_group = item.get("description_group") or fallback.get("description_group")
        if description_group and description_group != previous_group:
            s.apply_proto(row, 18, end_col=13)
            s.put(row, 2, description_group, bold=True, wrap=False, align_h="left")
            s.frame_table_row(row, 1, 13)
            s.headings.add(row)
            row += 1
        previous_group = description_group

        line_cur = item.get("currency", invoice.get("currency")) if invoice_item else doc_currency
        price_fmt = customer_currency_format(line_cur, 3)
        amount_fmt = customer_currency_format(line_cur, 2)

        s.apply_proto(row, 19, end_col=15)
        s.put(row, 1, item.get("item_no") if invoice_item else fallback.get("item_no") or fallback.get("source_item_no"))
        s.put(row, 2, money_description(item, invoice.get("mixed_currencies")) or fallback.get("description"))
        quantity = item.get('quantity')
        if not invoice_item and (fallback.get('quantity') == 0 or fallback.get('_reference_problem')):
            quantity = fallback.get('quantity')
        s.put(row, 4, quantity, numeric=True, fmt=CUSTOMER_INT_FMT)
        for col, key in ((5, "unit_price"), (6, "bag_fee_per_piece"), (7, "label_fee_per_carton")):
            s.put(row, col, item.get(key), numeric=True, fmt=price_fmt)
        cartons = decimal_text(total(number(m.get("cartons")) for m in members)) if members else None
        fees = [number(item.get(key)) or Decimal(0) for key in ("unit_price", "bag_fee_per_piece", "label_fee_per_carton")]
        s.put_computed(
            row, 8,
            line_amount_formula(
                f"D{row}*(E{row}+F{row})+G{row}*J{row}",
                total([product(number(item.get("quantity")), fees[0] + fees[1]), product(fees[2], number(cartons) or Decimal(0))]),
                item.get("amount"),
            ) if item.get('unit_price') is not None and item.get('quantity') != 0 else None,
            item.get("amount"), fmt=amount_fmt)

        pcs = {m.get('pcs_per_carton') for m in members}
        if not members and quantity == 0:
            pcs.add(item.get('pcs_per_carton'))
        s.put(row, 9, next(iter(pcs)) if len(pcs) == 1 else None, numeric=True, fmt=CUSTOMER_INT_FMT)
        for col, key in ((10, "cartons"), (11, "net_weight"), (12, "gross_weight")):
            s.put(
                row,
                col,
                decimal_text(total(number(m.get(key)) for m in members)) if members else None,
                numeric=True,
                fmt=CUSTOMER_INT_FMT if col == 10 else CUSTOMER_WEIGHT_FMT,
            )

        used = {m["pallet_group_id"] for m in members}
        volumes = []
        for g in used:
            group = groups[g]
            if group.get("cbm_basis") == "carton_dimensions":
                volumes.extend(
                    product(*(number(m["carton_size_cm"][axis]) for axis in ("length", "width", "height")), number(m.get("cartons")), Decimal("0.000001"))
                    if m.get("carton_size_cm")
                    else None
                    for m in members
                    if m["pallet_group_id"] == g
                )
            else:
                volumes.append(number(group.get("cbm_unrounded")) if all(any(x is m for m in members) for x in group_members[g]) else None)
        s.put(row, 13, decimal_text(total(volumes)) if members else None, numeric=True, fmt=CUSTOMER_CBM_FMT)
        s.frame_table_row(row, 1, 13)

        # Out-of-print remark columns N (14) and O (15), unmerged per detail row; zero comments in A:M
        # 仅装箱行（另票）的 PI 备注列写所属票号。
        pi_remark = pi_label(item if invoice_item else fallback)
        pl_parts = [po_label(item)] if not members else []
        pl_refs = []
        for m in members:
            pl_ref = m.get("source_pl_ref")
            if pl_ref:
                pl_refs.append(pl_ref)
            pl_parts.append(
                _join_parts(
                    m.get("factory_code"),
                    po_label(m),
                    _compact_ref_label(pl_ref),
                    m.get("source_remark"),
                )
            )
        pl_remark = "\n".join(dict.fromkeys(p for p in pl_parts if p))
        s.put(row, 14, pi_remark or None, proto=19)
        s.put(row, 15, pl_remark or None, proto=19)
        trace_comment(s.ws.cell(row, 14), item.get('source_ref') or fallback.get('source_pl_ref'), item.get("_component_evidence"), item.get("source_remark"))
        trace_comment(s.ws.cell(row, 15), *pl_refs, *(m.get("source_remark") for m in members))

        image = (images or {}).get(item.get("line_id"))
        if image:
            from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
            from openpyxl.drawing.xdr import XDRPositiveSize2D
            from openpyxl.utils.units import pixels_to_EMU

            pictures = (image,) if isinstance(image, bytes) else image
            columns = min(2, len(pictures))
            tile_width = 95 / columns
            for index, pixels in enumerate(pictures):
                compressed, dw, dh, ext_w, ext_h = _compress_e901_image(pixels, tile_width, image_cache)
                img = Image(BytesIO(compressed))
                img.width = dw
                img.height = dh
                img.anchor = OneCellAnchor(
                    _from=AnchorMarker(
                        col=2,
                        row=row - 1,
                        colOff=pixels_to_EMU(2 + (index % columns) * tile_width),
                        rowOff=pixels_to_EMU(2 + (index // columns) * 80),
                    ),
                    ext=XDRPositiveSize2D(ext_w, ext_h),
                )
                s.ws.add_image(img)
            s.ws.row_dimensions[row].height = 62 * ((len(pictures) + columns - 1) // columns)
        _fit_wrapped_description(s.ws, s.ws.cell(row, 2), 2)
        row += 1

    if packing.get("pallet_tare_weight") is not None:
        s.apply_proto(row, 19, end_col=13)
        s.merged(row, 1, 3, "PALLET / 托板")
        s.put(row, 12, packing["pallet_tare_weight"], numeric=True, fmt=CUSTOMER_WEIGHT_FMT)
        s.frame_table_row(row, 1, 13)
        row += 1

    for charge in invoice["additional_charges"]:
        s.apply_proto(row, 19, end_col=13)
        s.merged(row, 1, 7, money_description(charge, invoice.get("mixed_currencies")))
        charge_cur = charge.get("currency") or doc_currency
        s.put(row, 8, charge.get("amount"), numeric=True, fmt=customer_currency_format(charge_cur, 2))
        s.frame_table_row(row, 1, 13)
        row += 1

    # TOTAL row (A:B merged matching reference A87:B87, medium bottom border)
    s.apply_proto(row, 20, end_col=13)
    s.merged(row, 1, 2, "TOTAL", bold=True, fit=False)
    s.put_amount(row, 4, f"=SUM(D18:D{row - 1})" if row > 18 else None, s.column_values(4, 18, row - 1), None,
                 invoice.get("total_quantity"), fmt=CUSTOMER_INT_FMT, bold=True)
    s.put_amount(row, 8, f"=ROUND(SUM(H18:H{row - 1}),2)" if row > 18 else None, s.column_values(8, 18, row - 1), 2,
                 invoice.get("grand_total"), fmt=customer_currency_format(doc_currency, 2), bold=True)
    for col, key, places in ((10, "total_cartons", None), (11, "total_net_weight", 2), (12, "total_gross_weight", 2), (13, "total_cbm", 3)):
        letter = get_column_letter(col)
        sum_text = f"SUM({letter}18:{letter}{row - 1})"
        s.put_amount(
            row,
            col,
            (f"=ROUND({sum_text},{places})" if places is not None else f"={sum_text}") if row > 18 else None,
            s.column_values(col, 18, row - 1),
            places,
            packing.get(key),
            fmt=CUSTOMER_CBM_FMT if col == 13 else CUSTOMER_INT_FMT if col == 10 else CUSTOMER_WEIGHT_FMT,
            bold=True,
        )
    s.frame_table_row(row, 1, 13, bottom_style="medium")
    row += 1

    # SAY row (A:M merged matching reference A88:M88, medium bottom border)
    say_text = format_total_amount_text(invoice["grand_total"], invoice.get("currency")) if invoice.get("grand_total") is not None else None
    s.apply_proto(row, 21, end_col=13)
    s.merged(row, 1, 13, say_text, bold=True, fit=bool(say_text and len(say_text) > 120))
    s.frame_table_row(row, 1, 13, bottom_style="medium")
    row += 1

    # Blank spacer + footer lines unmerged in col A
    row += 1
    row = _write_footer_lines(s, row, invoice, merge_cols=False, proto_row=22, first_bold=True)
    if invoice.get("main_mark") or invoice.get("side_mark"):
        row += 1
        row = _write_shipping_mark_box(s, row, 13, invoice, proto_row=22, side_col=4)
    row += 1
    s.apply_proto(row, 22, end_col=13)
    s.put(row, 9, "SIGNATURE:", bold=True, wrap=False)
    for sig_col in (10, 11, 12):
        b = copy(s.ws.cell(row, sig_col).border)
        b.bottom = _side("thin")
        s.ws.cell(row, sig_col).border = b
    row += 1
    s.finish(row - 1)
    return s


def verify(sheet, path):
    """Read every mapped literal/number, check number formats, and ensure zero comments inside print area."""
    from .post_render import RenderedBusinessConformanceError, _expect, _read_number

    book = load_workbook(path, data_only=False)
    try:
        _expect(book.sheetnames, [sheet.ws.title], "customer worksheet")
        ws = book.active
        with ZipFile(path) as archive:
            _, xml = _worksheet_part(archive, ws.title)
            cells = _worksheet_cells(xml)
        for coordinate, (expr, value) in sheet.formulas.items():
            cell = ws[coordinate]
            _expect(cell.value, expr, coordinate)
            _expect(cell.number_format, sheet.ws[coordinate].number_format, f"number format at {coordinate}")
            _expect(cells[coordinate].find(_X + "f").text, expr[1:], f"stored formula text at {coordinate}")
            _expect(_read_number(cells, coordinate, formula=True), value, f"formula result at {coordinate}")
        for coordinate, (numeric, value) in sheet.expected.items():
            cell = ws[coordinate]
            if numeric and value is not None:
                _expect(_read_number(cells, coordinate), Decimal(str(value)), coordinate)
                _expect(cell.number_format, sheet.ws[coordinate].number_format, f"number format at {coordinate}")
            else:
                _expect(cell.value, value, coordinate)
                if cell.data_type == "f":
                    raise RenderedBusinessConformanceError("literal became a formula")
        for row in ws:
            for cell in row:
                if 2 <= cell.column <= sheet.width + 1 and cell.comment is not None:
                    raise RenderedBusinessConformanceError(f"comment leaked into print area at {cell.coordinate}")
                if cell.value is not None and cell.data_type in {"n", "f"} and cell.coordinate not in sheet.expected and cell.coordinate not in sheet.formulas:
                    raise RenderedBusinessConformanceError("unexpected numeric cell")
        _expect({str(m) for m in ws.merged_cells.ranges}, {str(m) for m in sheet.ws.merged_cells.ranges}, "layout merges")
        _expect(len(ws._images), len(sheet.ws._images), "source images")
        _expect(str(ws.print_area), str(sheet.ws.print_area), "print area")
    finally:
        book.close()
        sheet.book.close()
