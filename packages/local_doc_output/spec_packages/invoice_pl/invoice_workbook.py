"""Deterministic Invoice candidate-workbook rendering."""

from __future__ import annotations

import re
from math import ceil
from unicodedata import combining, east_asian_width
from copy import copy
from dataclasses import dataclass
from datetime import date
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP, localcontext
from io import BytesIO
from xml.etree import ElementTree as ET
from zipfile import ZipFile, ZIP_DEFLATED
from pathlib import Path
from textwrap import wrap
from typing import Any, BinaryIO

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.comments import Comment

from local_doc_output.source_materials import parse_canonical_source_row_token


_MONEY_PATTERN = re.compile(r"-?(?:0|[1-9][0-9]*)\.[0-9]{2}\Z")
_DECIMAL_PATTERN = re.compile(r"-?(?:0|[1-9][0-9]*)(?:\.[0-9]+)?\Z")
_REQUIRED_INVOICE_FIELDS = frozenset(
    {
        "invoice_no",
        "pi_no",
        "customer_contract_no",
        "seller_name",
        "seller_address",
        "customer_name",
        "customer_address",
        "delivery_term",
        "currency",
        "main_mark",
        "side_mark",
        "shipped_from",
        "shipped_to",
        "additional_charges",
        "lines",
        "total_quantity",
        "merchandise_total",
        "grand_total",
    }
)
_REQUIRED_CHARGE_FIELDS = frozenset(
    {"description", "quantity", "unit_price", "amount", "source_ref"}
)
_REQUIRED_LINE_FIELDS = frozenset(
    {
        "pi_no",
        "item_no",
        "description_group",
        "description",
        "quantity",
        "unit_price",
        "amount",
        "po_no",
        "source_ref",
    }
)
_ONES = (
    "ZERO",
    "ONE",
    "TWO",
    "THREE",
    "FOUR",
    "FIVE",
    "SIX",
    "SEVEN",
    "EIGHT",
    "NINE",
)
_TEENS = (
    "TEN",
    "ELEVEN",
    "TWELVE",
    "THIRTEEN",
    "FOURTEEN",
    "FIFTEEN",
    "SIXTEEN",
    "SEVENTEEN",
    "EIGHTEEN",
    "NINETEEN",
)
_TENS = (
    "",
    "",
    "TWENTY",
    "THIRTY",
    "FORTY",
    "FIFTY",
    "SIXTY",
    "SEVENTY",
    "EIGHTY",
    "NINETY",
)
_SCALES = (
    (1_000_000_000, "BILLION"),
    (1_000_000, "MILLION"),
    (1_000, "THOUSAND"),
)


class InvoiceWorkbookError(RuntimeError):
    """The Invoice workbook could not be rendered from validated document data."""

    diagnostic_component = "package"


@dataclass(frozen=True, slots=True)
class _CellSnapshot:
    value: object
    style: object
    hyperlink: object
    comment: object


@dataclass(frozen=True, slots=True)
class _RowSnapshot:
    cells: tuple[_CellSnapshot, ...]
    height: float | None
    hidden: bool
    outline_level: int


def _template_path() -> Path:
    return Path(__file__).with_name("templates") / "invoice_template.xlsx"


def _non_empty_string(value: object, path: str) -> str:
    if not isinstance(value, str) or not value.strip():
        raise InvoiceWorkbookError(f"{path} must be a non-empty string")
    return value.strip()


def _optional_string(value: object, path: str) -> str | None:
    if value is None:
        return None
    if not isinstance(value, str):
        raise InvoiceWorkbookError(f"{path} must be a string or null")
    normalized = value.strip()
    if not normalized:
        raise InvoiceWorkbookError(
            f"{path} must not be empty; use null when unavailable"
        )
    return normalized


def _money(value: object, path: str, *, allow_negative: bool = True) -> Decimal:
    if not isinstance(value, str) or _MONEY_PATTERN.fullmatch(value) is None:
        raise InvoiceWorkbookError(
            f"{path} must be a signed USD amount with two decimals"
        )
    try:
        parsed = Decimal(value)
    except InvalidOperation as exc:
        raise InvoiceWorkbookError(f"{path} must be a valid decimal") from exc
    if not parsed.is_finite() or (not allow_negative and parsed < 0):
        condition = "finite" if allow_negative else "finite and non-negative"
        raise InvoiceWorkbookError(f"{path} must be {condition}")
    return parsed


def _decimal(
    value: object,
    path: str,
    *,
    allow_negative: bool,
) -> Decimal:
    if not isinstance(value, str) or _DECIMAL_PATTERN.fullmatch(value) is None:
        raise InvoiceWorkbookError(
            f"{path} must be a canonical decimal string"
        )
    try:
        parsed = Decimal(value)
    except InvalidOperation as exc:
        raise InvoiceWorkbookError(f"{path} must be a valid decimal") from exc
    if not parsed.is_finite() or (not allow_negative and parsed < 0):
        condition = "finite" if allow_negative else "finite and non-negative"
        raise InvoiceWorkbookError(f"{path} must be {condition}")
    return parsed


def unit_price_number_format(currency: str | None) -> str:
    """Display a source-currency price to three places, without rounding its value."""
    code = (currency or "").strip()
    symbols = {"USD": "$", "US$": "$", "$": "$", "RMB": "¥", "CNY": "¥",
               "EUR": "€", "GBP": "£", "JPY": "¥", "HKD": "HK$",
               "AUD": "A$", "CAD": "C$", "SGD": "S$"}
    prefix = symbols.get(code.upper(), code + " " if code else "")
    # Quotes inside quoted Excel literals terminate the literal even when
    # preceded by a backslash. Escape each character outside quotes instead.
    if '"' in prefix or "\\" in prefix:
        return "".join("\\" + char for char in prefix) + "0.000"
    return ('"' + prefix + '"' if prefix else "") + "0.000"


def _under_thousand(value: int) -> str:
    if not 0 <= value < 1000:
        raise ValueError("value must be between zero and 999")
    if value == 0:
        return _ONES[0]
    words: list[str] = []
    hundreds, remainder = divmod(value, 100)
    if hundreds:
        words.extend((_ONES[hundreds], "HUNDRED"))
        if remainder:
            words.append("AND")
    if 10 <= remainder < 20:
        words.append(_TEENS[remainder - 10])
    else:
        tens, ones = divmod(remainder, 10)
        if tens:
            words.append(_TENS[tens])
        if ones:
            words.append(_ONES[ones])
    return " ".join(words)


def _integer_words(value: int) -> str:
    if not 0 <= value < 1_000_000_000_000:
        raise InvoiceWorkbookError("USD whole amount must be below one trillion")
    if value == 0:
        return _ONES[0]
    words: list[str] = []
    remainder = value
    for scale, label in _SCALES:
        group, remainder = divmod(remainder, scale)
        if group:
            words.extend((_under_thousand(group), label))
    if remainder:
        words.append(_under_thousand(remainder))
    return " ".join(words)


def format_total_amount_text(grand_total: str, currency: str = "USD") -> str:
    """Return the deterministic amount sentence in the source currency."""

    amount = _money(grand_total, "grand_total")
    sign = "MINUS " if amount < 0 else ""
    absolute = amount.copy_abs()
    if absolute >= 1_000_000_000_000:
        return None
    whole = int(absolute)
    cents = int(_exact_product(absolute, Decimal(100))) % 100
    return (
        f"TOTAL AMOUNT: SAY {currency or ''} "
        f"{sign}{_integer_words(whole)}{f' AND CENTS {_under_thousand(cents)}' if cents else ''} ONLY."
    )


def _invoice_data(value):
    from .semantic_data import validate_document
    return validate_document(value, "invoice")


def _snapshot_row(worksheet: Any, row: int) -> _RowSnapshot:
    cells: list[_CellSnapshot] = []
    for column in range(1, 10):
        cell = worksheet.cell(row=row, column=column)
        cells.append(
            _CellSnapshot(
                value=None if isinstance(cell, MergedCell) else cell.value,
                style=copy(cell._style),
                hyperlink=copy(getattr(cell, "hyperlink", None)),
                comment=copy(getattr(cell, "comment", None)),
            )
        )
    dimensions = worksheet.row_dimensions[row]
    return _RowSnapshot(
        cells=tuple(cells),
        height=dimensions.height,
        hidden=bool(dimensions.hidden),
        outline_level=int(dimensions.outlineLevel or 0),
    )


def _apply_row(worksheet: Any, row: int, snapshot: _RowSnapshot) -> None:
    dimensions = worksheet.row_dimensions[row]
    dimensions.height = snapshot.height
    bases = getattr(worksheet, "_ldos_base_row_heights", None)
    if bases is None:
        bases = worksheet._ldos_base_row_heights = {}
    bases[row] = snapshot.height or worksheet.sheet_format.defaultRowHeight
    dimensions.hidden = snapshot.hidden
    dimensions.outlineLevel = snapshot.outline_level
    for column, source in enumerate(snapshot.cells, start=1):
        cell = worksheet.cell(row=row, column=column)
        cell.value = source.value
        cell._style = copy(source.style)
        cell._hyperlink = copy(source.hyperlink)
        cell.comment = copy(source.comment)


def _load_template() -> Any:
    path = _template_path()
    if not path.is_file():
        raise InvoiceWorkbookError(f"Invoice template is missing: '{path}'")
    try:
        workbook = load_workbook(path)
    except Exception as exc:
        raise InvoiceWorkbookError(
            f"Could not open Invoice template '{path}' ({type(exc).__name__})"
        ) from exc
    if workbook.sheetnames != ["INVOICE"]:
        raise InvoiceWorkbookError("Invoice template must contain only the INVOICE worksheet")
    if workbook.active.title != "INVOICE":
        raise InvoiceWorkbookError("Invoice template active worksheet must be INVOICE")
    return workbook


def _literal_text(worksheet, formula_coordinates):
    """Only renderer-created total cells may contain executable formulas."""
    for row in worksheet:
        for cell in row:
            if cell.data_type == "f" and cell.coordinate not in formula_coordinates:
                cell.data_type = "s"


def _save_workbook(workbook: Any, output_path: Path | BinaryIO) -> None:
    workbook.save(output_path)


# Do not route source decimals through float or assume the workbook library
# preserves decimal text. Stage numeric cells, then replace only their actual
# worksheet <v> texts in the serialized package. Styles and formulas stay cells,
# not strings; post_render reads the resulting artifact independently.
_X = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_P = "{http://schemas.openxmlformats.org/package/2006/relationships}"
_CT = "{http://schemas.openxmlformats.org/package/2006/content-types}"
_WORKBOOK_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
# Ordinary workbook loaders may select any of these main parts by ContentType.
# This output contract emits XLSX only, and must have just its one main part.
_WORKBOOK_TYPES = frozenset({
    _WORKBOOK_TYPE,
    "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml",
    "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
    "application/vnd.ms-excel.template.macroEnabled.main+xml",
})
_WORKSHEET_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
_XML_NUMBER = re.compile(r"[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?\Z")
_CELL_REF = re.compile(r"([A-Z]{1,3})([1-9][0-9]{0,6})\Z")


def _exact_product(*values: Decimal) -> Decimal:
    with localcontext() as context:
        context.prec = max(28, sum(len(value.as_tuple().digits) for value in values) + 2)
        result = Decimal(1)
        for value in values:
            result *= value
        return result


def _exact_sum(values: Any) -> Decimal:
    terms = tuple(values)
    if not terms:
        return Decimal(0)
    with localcontext() as context:
        context.prec = max(28, max(value.adjusted() for value in terms)
                           - min(value.as_tuple().exponent for value in terms)
                           + len(str(len(terms))) + 3)
        return sum(terms, Decimal(0))


def _rounded(value: Decimal, quantum: str) -> Decimal:
    with localcontext() as context:
        context.prec = max(28, len(value.as_tuple().digits),
                           value.adjusted() - Decimal(quantum).as_tuple().exponent + 3)
        return value.quantize(Decimal(quantum), rounding=ROUND_HALF_UP)


def _number_text(value: object) -> str:
    if type(value) not in (int, str, Decimal):
        raise ValueError("exact workbook operands must be integers or decimal text, not float/bool")
    text = str(value)
    if _XML_NUMBER.fullmatch(text) is None or not Decimal(text).is_finite():
        raise ValueError("exact workbook operand must be a finite number")
    return text


def _stage_number(worksheet: Any, row: int, column: int, value: object,
                  numbers: dict[str, str]) -> None:
    cell = worksheet.cell(row=row, column=column)
    if cell.coordinate in numbers:
        raise ValueError("numeric output coordinate was staged twice")
    if value is None:
        cell.value = None
        return
    numbers[cell.coordinate] = _number_text(value)
    cell.value = 0  # Numeric placeholder; never emitted as the final operand.


def _stage_formula(worksheet: Any, row: int, column: int, expression: str, result: object,
                   results: dict[str, str]) -> None:
    """Write a formula together with its result, so viewers that do not calculate still show it."""
    cell = worksheet.cell(row=row, column=column)
    results[cell.coordinate] = _number_text(result)
    cell.value = expression


def _xml(data: bytes) -> ET.Element:
    # Do not resolve DTDs/entities in a candidate package. Generated OOXML is UTF-8.
    if b"\x00" in data or b"<!DOCTYPE" in data.upper() or b"<!ENTITY" in data.upper():
        raise ValueError("DTD/entity declarations are not permitted in candidate OOXML")
    return ET.fromstring(data)


def _worksheet_part(archive: ZipFile, title: str, *, expected_titles=None) -> tuple[str, ET.Element]:
    """Resolve the one real worksheet by package relationships, never sheet1 guesswork."""
    infos = archive.infolist()
    names = [item.filename for item in infos]
    if len(names) != len(set(names)) or any(item.flag_bits & 1 for item in infos):
        raise ValueError("ambiguous or encrypted candidate ZIP")
    for name in names:
        if (name.startswith("/") or "\\" in name or ".." in name.split("/")
                or ":" in name or "\x00" in name):
            raise ValueError("unsafe candidate ZIP member")
    root_links = _xml(archive.read("_rels/.rels"))
    root_relationships = root_links.findall(_P + "Relationship")
    root_ids = [item.get("Id") for item in root_relationships]
    if (root_links.tag != _P + "Relationships"
            or any(not value for value in root_ids) or len(root_ids) != len(set(root_ids))):
        raise ValueError("ambiguous package relationship")
    documents = [item for item in root_relationships
                 if item.get("Type") == _R[1:-1] + "/officeDocument"]
    if (len(documents) != 1 or documents[0].get("TargetMode", "Internal") != "Internal"
            or documents[0].get("Target") not in ("xl/workbook.xml", "/xl/workbook.xml")):
        raise ValueError("candidate workbook relationship is invalid")

    # A root relationship alone does not bind load_workbook(): it selects a main
    # part by ContentType. Reject replacement/second/default workbook declarations
    # before either the precision view or the ordinary loader consumes the file.
    types = _xml(archive.read("[Content_Types].xml"))
    if types.tag != _CT + "Types":
        raise ValueError("candidate ContentTypes root is invalid")
    overrides: dict[str, str] = {}
    defaults: dict[str, str] = {}
    workbook_parts = []
    for item in types:
        content_type = item.get("ContentType", "")
        if item.tag == _CT + "Override":
            part_name = item.get("PartName", "")
            if (not part_name.startswith("/")
                    or any(segment in ("", ".", "..") for segment in part_name[1:].split("/"))
                    or any(char in part_name for char in "\\:%?#")
                    or part_name in overrides or not content_type):
                raise ValueError("ambiguous candidate ContentType override")
            overrides[part_name] = content_type
            if content_type in _WORKBOOK_TYPES:
                workbook_parts.append((part_name, content_type))
        elif item.tag == _CT + "Default":
            extension = item.get("Extension", "").lower()
            if not extension or extension in defaults or not content_type:
                raise ValueError("ambiguous candidate ContentType default")
            defaults[extension] = content_type
            if content_type in _WORKBOOK_TYPES:
                raise ValueError("candidate workbook cannot be selected by a default ContentType")
        else:
            raise ValueError("unsupported candidate ContentType declaration")
    if workbook_parts != [("/xl/workbook.xml", _WORKBOOK_TYPE)]:
        raise ValueError("candidate root and workbook ContentType must identify one XLSX main part")
    book = _xml(archive.read("xl/workbook.xml"))
    sheets = book.findall(_X + "sheets/" + _X + "sheet")
    expected_titles = (title,) if expected_titles is None else tuple(expected_titles)
    if book.tag != _X + "workbook" or tuple(s.get("name") for s in sheets) != expected_titles or title not in expected_titles:
        raise ValueError("candidate must contain exactly its declared worksheet")
    selected_sheet = next(s for s in sheets if s.get("name") == title)
    links = _xml(archive.read("xl/_rels/workbook.xml.rels"))
    relationships = links.findall(_P + "Relationship")
    ids = [item.get("Id") for item in relationships]
    if (links.tag != _P + "Relationships" or any(not value for value in ids)
            or len(ids) != len(set(ids))
            or len([item for item in relationships if item.get("Type") == _R[1:-1] + "/worksheet"]) != len(expected_titles)):
        raise ValueError("ambiguous worksheet relationship")
    match = [item for item in relationships if item.get("Id") == selected_sheet.get(_R + "id")]
    if (len(match) != 1 or match[0].get("Type") != _R[1:-1] + "/worksheet"
            or match[0].get("TargetMode", "Internal") != "Internal"):
        raise ValueError("candidate worksheet must be an internal worksheet relationship")
    target = match[0].get("Target", "")
    part = target[1:] if target.startswith("/") else "xl/" + target
    if (not part.startswith("xl/worksheets/") or not part.endswith(".xml")
            or any(segment in ("", ".", "..") for segment in part.split("/"))
            or any(char in part for char in "\\:%?#") or part not in names):
        raise ValueError("unsafe or missing candidate worksheet target")
    if overrides.get("/" + part) != _WORKSHEET_TYPE:
        raise ValueError("candidate part is not a worksheet")
    sheet = _xml(archive.read(part))
    if sheet.tag != _X + "worksheet":
        raise ValueError("candidate worksheet root is invalid")
    return part, sheet


def _worksheet_cells(sheet: ET.Element) -> dict[str, ET.Element]:
    containers = sheet.findall(_X + "sheetData")
    if len(containers) != 1:
        raise ValueError("candidate sheetData is missing or ambiguous")
    cells: dict[str, ET.Element] = {}
    rows: set[int] = set()
    for row in containers[0].findall(_X + "row"):
        row_text = row.get("r", "")
        if not row_text.isascii() or not row_text.isdecimal():
            raise ValueError("invalid worksheet row")
        row_number = int(row_text)
        if row_number in rows or not 1 <= row_number <= 1048576:
            raise ValueError("ambiguous worksheet row")
        rows.add(row_number)
        for cell in row.findall(_X + "c"):
            coordinate = cell.get("r", "")
            match = _CELL_REF.fullmatch(coordinate)
            if match is None or int(match[2]) != row_number or coordinate in cells:
                raise ValueError("ambiguous or misplaced worksheet cell")
            column = 0
            for char in match[1]:
                column = column * 26 + ord(char) - ord("A") + 1
            if column > 16384:
                raise ValueError("worksheet column is out of range")
            cells[coordinate] = cell
    if len(cells) != len(list(sheet.iter(_X + "c"))):
        raise ValueError("worksheet cell is outside sheetData")
    return cells


def _save_exact_workbook(workbook: Any, output_path: Path, title: str,
                         numbers: dict[str, str], save: Any,
                         results: dict[str, str] | None = None) -> None:
    """Serialize to memory, patch only proven numeric placeholders and formula results, publish exclusively."""
    with BytesIO() as serialized, BytesIO() as completed:
        try:
            save(workbook, serialized)
        finally:
            workbook.close()
        serialized.seek(0)
        with ZipFile(serialized) as source:
            part, sheet = _worksheet_part(source, title)
            cells = _worksheet_cells(sheet)
            for coordinate, text in numbers.items():
                cell = cells.get(coordinate)
                if (cell is None or cell.get("t", "n") != "n"
                        or cell.find(_X + "f") is not None or len(cell.findall(_X + "v")) != 1
                        or any(child.tag != _X + "v" for child in cell)):
                    raise ValueError("staged number is not the expected literal numeric cell")
                value = cell.find(_X + "v")
                if value is None or len(value) or value.text != "0":
                    raise ValueError("numeric staging placeholder was changed during serialization")
                value.text = _number_text(text)
                cell.set("t", "n")
            for coordinate, text in (results or {}).items():
                cell = cells.get(coordinate)
                if cell is None or cell.get("t", "n") != "n" or len(cell.findall(_X + "f")) != 1:
                    raise ValueError("staged formula is not the expected formula cell")
                value = cell.find(_X + "v")
                if value is None:
                    value = ET.SubElement(cell, _X + "v")
                value.text = _number_text(text)
            # ElementTree emits text/tail CRs literally, even when they came
            # from &#13;. XML readers then normalize CR/CRLF to LF. Escape only
            # those serialized CR bytes (not source text or already-escaped
            # ampersands). Attribute TAB/LF/CR references and xml:space are
            # already preserved by ElementTree; ordinary text LF stays LF.
            replacement = ET.tostring(
                sheet, encoding="utf-8", xml_declaration=True
            ).replace(b"\r", b"&#13;")
            with ZipFile(completed, "w", ZIP_DEFLATED) as target:
                target.comment = source.comment
                for info in source.infolist():
                    target.writestr(info, replacement if info.filename == part else source.read(info.filename))
        # All package/worksheet/coordinate validation completes before any path write.
        # xb refuses existing files and links, including targets created after preflight.
        with output_path.open("xb") as target:
            target.write(completed.getvalue())


def _reset_dynamic_rows(worksheet: Any, start: int) -> None:
    """Replace only the template's dynamic tail, not its fixed heading or source file."""
    for region in list(worksheet.merged_cells.ranges):
        if region.min_row >= start:
            worksheet.unmerge_cells(str(region))
    if worksheet.max_row >= start:
        worksheet.delete_rows(start, worksheet.max_row - start + 1)
    for row in list(worksheet.row_dimensions):
        if row >= start:
            del worksheet.row_dimensions[row]


def _base_row_height(worksheet: Any, row: int) -> float:
    return float(getattr(worksheet, "_ldos_base_row_heights", {}).get(row)
                 or worksheet.row_dimensions[row].height
                 or worksheet.sheet_format.defaultRowHeight or 15)


def _column_width(worksheet: Any, column: int) -> float:
    # A span such as H:N must not be replaced by a newly created default column.
    dimension = next((item for item in worksheet.column_dimensions.values()
                      if item.min and item.max and item.min <= column <= item.max), None)
    return (dimension.width if dimension is not None else
            worksheet.sheet_format.defaultColWidth or worksheet.sheet_format.baseColWidth)


def _fit_wrapped_description(worksheet: Any, cell: Any, end_column: int, *, padding: float = 6) -> None:
    """Reserve content-dependent line space using the unchanged template columns."""
    if cell.value is None or not cell.alignment.wrap_text:
        return
    font_size = cell.font.sz or 11
    available = max(font_size, sum(_column_width(worksheet, col)
                    for col in range(cell.column, end_column + 1)) * 5 - 6)

    def width(text: str) -> float:
        # Conservative em widths for the template fonts. Office still performs
        # its own wrapping; this reserves room without a font/runtime dependency.
        units = 0.0
        for char in text:
            if combining(char):
                continue
            if east_asian_width(char) in ("W", "F") or char in "MW@%":
                units += 1.0
            elif char.isspace() or char in "ilI.,:;!'|":
                units += 0.33
            elif char.isupper():
                units += 0.75
            else:
                units += 0.56
        return units * font_size * (1.05 if cell.font.b else 1.0)

    lines = 0
    for paragraph in str(cell.value).replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        lines += 1
        used = 0.0
        # Count explicit line breaks and wrap whole words; an unbroken value
        # may wrap between characters. Text stored in the workbook is untouched.
        for token in re.findall(r"\s+|\S+", paragraph.expandtabs(4)):
            if token.isspace():
                used = min(available, used + width(token)) if used else 0.0
                continue
            token_width = width(token)
            if used and used + token_width > available:
                lines += 1
                used = 0.0
            if token_width <= available:
                used += token_width
            else:
                for char in token:
                    char_width = width(char)
                    if used and used + char_width > available:
                        lines += 1
                        used = 0.0
                    used += char_width
    required_height = lines * font_size * 1.2 + padding
    current_height = (worksheet.row_dimensions[cell.row].height
                      or worksheet.sheet_format.defaultRowHeight)
    if required_height > current_height:
        base = _base_row_height(worksheet, cell.row)
        worksheet.row_dimensions[cell.row].height = ceil(required_height / base) * base


def _fit_header_text(worksheet: Any, coordinate: str, end_column: int) -> None:
    """Keep full headers inside their template region without shrinking the font."""
    cell = worksheet[coordinate]
    if cell.value is None:
        return
    region = f"{cell.coordinate}:{worksheet.cell(cell.row, end_column).coordinate}"
    if region not in {str(item) for item in worksheet.merged_cells.ranges}:
        # The region contains only the header and empty template continuation cells.
        if any(worksheet.cell(cell.row, col).value is not None
               for col in range(cell.column + 1, end_column + 1)):
            raise InvoiceWorkbookError("header region contains another template value")
        worksheet.merge_cells(region)
    alignment = copy(cell.alignment)
    alignment.wrap_text = True
    alignment.shrink_to_fit = False
    cell.alignment = alignment
    _fit_wrapped_description(worksheet, cell, end_column, padding=0)


def _fit_wrapped_column_text(worksheet: Any, cell: Any, end_row: int) -> None:
    """Give a one-column value real line space, including a vertical merged block."""
    if cell.value is None:
        return
    alignment = copy(cell.alignment)
    alignment.wrap_text = True
    alignment.shrink_to_fit = False
    cell.alignment = alignment

    width = _column_width(worksheet, cell.column)
    font_size = cell.font.sz or 11
    # Conservative allowance for these fixed templates: five points per column
    # width unit, one em per character, plus padding and line leading. This is
    # not Office font measurement; the unchanged value is wrapped by Office.
    capacity = max(1, int((width * 5 - 6) / font_size))
    line_count = sum(max(1, len(wrap(line, width=capacity)))
                     for line in str(cell.value).split("\n"))
    required_height = line_count * (font_size + 3) + 3
    default_height = worksheet.sheet_format.defaultRowHeight
    heights = [worksheet.row_dimensions[row].height or default_height
               for row in range(cell.row, end_row + 1)]
    # Auto-height is not reliable for vertical merges. Add only a deficit to
    # the last detail row; keep existing title heights and taller rows intact.
    if required_height > sum(heights):
        base = _base_row_height(worksheet, end_row)
        worksheet.row_dimensions[end_row].height = heights[-1] + ceil(
            (required_height - sum(heights)) / base
        ) * base


def _set_mark_value(cell: Any, value: object) -> None:
    cell.value = value
    alignment = copy(cell.alignment)
    alignment.horizontal = "left"
    alignment.wrap_text = False
    alignment.shrink_to_fit = True
    cell.alignment = alignment


def _set_trace_cell(cell: Any, business_text: str, full_token: str) -> None:
    cell.value = business_text
    cell.comment = Comment(
        f"Full canonical source trace: {full_token}",
        "local-doc-output",
    ) if full_token else None


def money_description(item, mixed=False):
    description = item.get("description")
    return "\n".join(v for v in (description, "Currency: " + (item.get("currency") or "")) if v) if mixed else description


def write_invoice_workbook(
    invoice_document_data: dict[str, object],
    output_path: Path,
    document_date: date,
) -> None:
    """Write one complete Invoice workbook from prepared Invoice document data."""

    if not isinstance(output_path, Path):
        raise InvoiceWorkbookError("output_path must be a pathlib.Path")
    if type(document_date) is not date:
        raise InvoiceWorkbookError("document_date must be a datetime.date")
    if output_path.exists():
        raise InvoiceWorkbookError(
            f"Invoice candidate already exists and will not be overwritten: '{output_path}'"
        )
    if not output_path.parent.is_dir():
        raise InvoiceWorkbookError(
            f"Invoice candidate directory does not exist: '{output_path.parent}'"
        )

    invoice = _invoice_data(invoice_document_data)
    lines = invoice["lines"]
    assert type(lines) is list
    workbook = _load_template()
    worksheet = workbook["INVOICE"]
    currency = "see row" if invoice.get("mixed_currencies") else (invoice.get("currency") or "")
    worksheet["E16"] = f"Unit Price({currency})"
    worksheet["F16"] = f"Amount({currency})"
    exact_numbers: dict[str, str] = {}
    results: dict[str, str] = {}
    from .cell_formulas import line_amount_formula
    from .semantic_data import number, product, total
    prototypes = {
        "group": _snapshot_row(worksheet, 18),
        "product": _snapshot_row(worksheet, 19),
        "detail_interior": _snapshot_row(worksheet, 27),
        "detail_blank": _snapshot_row(worksheet, 28),
        "charge": _snapshot_row(worksheet, 29),
        "tail_blank": _snapshot_row(worksheet, 30),
        "total": _snapshot_row(worksheet, 31),
        "say": _snapshot_row(worksheet, 32),
        "shipping": _snapshot_row(worksheet, 33),
        "shipping_blank": _snapshot_row(worksheet, 34),
        "main_title": _snapshot_row(worksheet, 35),
        "main_value": _snapshot_row(worksheet, 36),
        "between_marks": _snapshot_row(worksheet, 37),
        "side_title": _snapshot_row(worksheet, 38),
        "side_value": _snapshot_row(worksheet, 39),
        "signature_blank_1": _snapshot_row(worksheet, 40),
        "signature_blank_2": _snapshot_row(worksheet, 41),
        "signature": _snapshot_row(worksheet, 42),
        "outside": _snapshot_row(worksheet, 43),
    }

    dynamic_rows: list[tuple[str, dict[str, object]]] = []
    previous_group: str | None = None
    for item in lines:
        assert type(item) is dict
        group = item["description_group"]
        if group is not None and group != previous_group:
            dynamic_rows.append(("group", item))
        previous_group = group
        dynamic_rows.append(("product", item))

    details_start = 18
    details_end = details_start + len(dynamic_rows) - 1
    # Keep one normal-height separator; blank demonstration rows are not data.
    detail_blank_row = details_end + 1
    charge_start_row = detail_blank_row + 1
    charges = invoice["additional_charges"]
    assert type(charges) is list
    rendered_charge_count = len(charges)
    charge_end_row = charge_start_row + rendered_charge_count - 1
    pallet_row = charge_start_row + rendered_charge_count
    total_row = pallet_row + 2
    say_row = total_row + 1
    shipping_row = total_row + 2
    main_mark_row = shipping_row + 2
    main_value_row = shipping_row + 3
    side_mark_row = shipping_row + 5
    side_value_row = shipping_row + 6
    footer_lines = (invoice.get("footer_text") or "").splitlines()
    signature_row = shipping_row + 8 + len(footer_lines)

    _reset_dynamic_rows(worksheet, details_start)

    # 打印区外给采购 PO 标签留出宽度，不使普通单号撑高整行。
    worksheet.column_dimensions['G'].width = max(20, _column_width(worksheet, 7))
    for offset, (row_type, item) in enumerate(dynamic_rows):
        row = details_start + offset
        _apply_row(worksheet, row, prototypes[row_type])
        if row_type == "group":
            description_group = str(item["description_group"])
            worksheet.cell(row=row, column=3).value = description_group
            _fit_wrapped_description(worksheet, worksheet.cell(row=row, column=3), 6)
            worksheet.merge_cells(
                start_row=row, start_column=3, end_row=row, end_column=6
            )
        else:
            from .pi_references import pi_label, po_label
            source_ref = item["source_ref"]
            _set_trace_cell(
                worksheet.cell(row=row, column=1),
                pi_label(item),
                source_ref,
            )
            _fit_wrapped_description(worksheet, worksheet.cell(row, 1), 1, padding=0)
            worksheet.cell(row=row, column=2).value = item["item_no"]
            _fit_wrapped_column_text(worksheet, worksheet.cell(row=row, column=2), row)
            worksheet.cell(row=row, column=3).value = money_description(item, invoice.get("mixed_currencies"))
            _fit_wrapped_description(worksheet, worksheet.cell(row=row, column=3), 3)
            _stage_number(worksheet, row, 4, item["quantity"], exact_numbers)
            unit_price_text = item["unit_price"]
            unit_price_cell = worksheet.cell(row=row, column=5)
            _stage_number(worksheet, row, 5, unit_price_text, exact_numbers)
            unit_price_cell.number_format = unit_price_number_format(item.get("currency", invoice.get("currency")))
            amount_formula = line_amount_formula(
                f"D{row}*E{row}", product(number(item["quantity"]), number(unit_price_text)), item["amount"])
            if amount_formula:
                _stage_formula(worksheet, row, 6, amount_formula, item["amount"], results)
            else:
                _stage_number(worksheet, row, 6, item["amount"], exact_numbers)
            worksheet.cell(row=row, column=6).number_format = "0.00"
            _set_trace_cell(worksheet.cell(row, 7), po_label(item), '\n'.join(item.get('po_source_refs', [])))
            _fit_wrapped_description(worksheet, worksheet.cell(row, 7), 7, padding=0)

    _apply_row(worksheet, detail_blank_row, prototypes["detail_blank"])
    for offset in range(rendered_charge_count):
        row = charge_start_row + offset
        _apply_row(worksheet, row, prototypes["charge"])
        for column in range(1, 10):
            worksheet.cell(row=row, column=column).value = None
        if offset < len(charges):
            charge = charges[offset]
            assert type(charge) is dict
            worksheet.cell(row=row, column=3).value = money_description(charge, invoice.get("mixed_currencies"))
            if charge["quantity"] is not None:
                _stage_number(worksheet, row, 4, charge["quantity"], exact_numbers)
            unit_price = charge["unit_price"]
            unit_price_cell = worksheet.cell(row=row, column=5)
            if unit_price is None:
                unit_price_cell.value = None
            else:
                unit_price_text = str(unit_price)
                _stage_number(worksheet, row, 5, unit_price_text, exact_numbers)
                unit_price_cell.number_format = unit_price_number_format(charge.get("currency", invoice.get("currency")))
            _stage_number(worksheet, row, 6, charge["amount"], exact_numbers)
            worksheet.cell(row=row, column=6).number_format = "0.00"
            _fit_wrapped_description(worksheet, worksheet.cell(row=row, column=3), 3)
    # This single packaging label is authorized by human_spec §9; no invented fee.
    _apply_row(worksheet, pallet_row, prototypes["charge"])
    for cell in worksheet[pallet_row]:
        cell.value = None
    worksheet.cell(row=pallet_row, column=3).value = "PALLET"
    _apply_row(worksheet, pallet_row + 1, prototypes["tail_blank"])
    _apply_row(worksheet, total_row, prototypes["total"])
    worksheet.merge_cells(
        start_row=total_row, start_column=2, end_row=total_row, end_column=3
    )
    for column, expression, result in (
        (4, f"=SUM(D{details_start}:D{details_end})", invoice["total_quantity"]),
        (6, f"=ROUND(SUM(F{details_start}:F{pallet_row}),2)", invoice["grand_total"]),
    ):
        if result is None:
            worksheet.cell(row=total_row, column=column).value = None
        else:
            _stage_formula(worksheet, total_row, column, expression, result, results)
    worksheet.cell(row=total_row, column=6).number_format = "0.00"
    _apply_row(worksheet, say_row, prototypes["say"])
    worksheet.merge_cells(
        start_row=say_row, start_column=2, end_row=say_row, end_column=6
    )
    worksheet.cell(row=say_row, column=2).value = format_total_amount_text(
        invoice["grand_total"], invoice.get("currency", "USD")
    ) if invoice["grand_total"] is not None else None
    _fit_wrapped_description(worksheet, worksheet.cell(row=say_row, column=2), 6)
    _apply_row(worksheet, shipping_row, prototypes["shipping"])
    worksheet.merge_cells(
        start_row=shipping_row, start_column=2, end_row=shipping_row, end_column=6
    )
    _apply_row(worksheet, shipping_row + 1, prototypes["shipping_blank"])
    _apply_row(worksheet, main_mark_row, prototypes["main_title"])
    _apply_row(worksheet, main_value_row, prototypes["main_value"])
    _set_mark_value(worksheet.cell(row=main_value_row, column=3), invoice["main_mark"])
    _apply_row(worksheet, shipping_row + 4, prototypes["between_marks"])
    _apply_row(worksheet, side_mark_row, prototypes["side_title"])
    _apply_row(worksheet, side_value_row, prototypes["side_value"])
    _set_mark_value(worksheet.cell(row=side_value_row, column=3), invoice["side_mark"])
    _apply_row(worksheet, shipping_row + 7, prototypes["signature_blank_1"])
    for offset, value in enumerate(footer_lines):
        r = shipping_row + 8 + offset
        _apply_row(worksheet, r, prototypes["signature_blank_1"])
        worksheet.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
        worksheet.cell(r, 2, value)
        _fit_wrapped_description(worksheet, worksheet.cell(r, 2), 6)
    _apply_row(worksheet, signature_row, prototypes["signature"])

    worksheet["B2"] = invoice["seller_name"]
    worksheet["B3"] = invoice["seller_address"]
    worksheet["B6"] = f"CUSTOMER:{invoice['customer_name'] or ''}"
    worksheet["B7"] = invoice["customer_address"]
    worksheet["B9"] = f"INVOICE NO.:{invoice['invoice_no'] or ''}"
    worksheet["B11"] = f"CONTRACT NO.:{invoice['pi_no'] or ''}"
    customer_contract_no = invoice["customer_contract_no"]
    worksheet["B12"] = (
        "YOUR CONTRACT NO.:"
        + ("" if customer_contract_no is None else str(customer_contract_no))
    )
    worksheet["B14"] = f"Delivery Term：{invoice['delivery_term'] or ''}"
    worksheet["D7"] = "DATE：" + (invoice.get("invoice_date") or "")
    worksheet["D9"] = f"From：{invoice['shipped_from'] or ''}"
    worksheet["D11"] = f"To：{invoice['shipped_to'] or ''}"
    worksheet["D13"] = "SHIPPED PER:" + (invoice.get("shipped_per") or "")
    worksheet["B17"] = invoice["delivery_term"]

    for coordinate, end_column in (("B2", 6), ("B3", 6), ("B6", 3), ("B7", 3),
                                   ("B9", 3), ("B11", 3), ("B12", 3), ("B14", 3),
                                   ("D7", 6), ("D9", 6), ("D11", 6)):
        _fit_header_text(worksheet, coordinate, end_column)

    # E contains only staged product prices and explicitly supplied fee prices.
    # Size from the displayed cents, never the hidden source decimal scale.
    price_column = worksheet.column_dimensions["E"]
    for coordinate, number_text in exact_numbers.items():
        price_cell = worksheet[coordinate]
        if price_cell.column == 5:
            price_column.width = max(price_column.width, len(format(Decimal(number_text), ".2f")) + 2)
            price_alignment = copy(price_cell.alignment)
            price_alignment.wrap_text = False
            price_alignment.shrink_to_fit = True
            price_cell.alignment = price_alignment

    worksheet.print_area = f"$B$1:$F${signature_row}"
    worksheet.print_title_rows = "15:16"
    worksheet.page_setup.orientation = "portrait"
    worksheet.page_setup.paperSize = worksheet.PAPERSIZE_A4
    worksheet.page_setup.scale = None
    worksheet.page_setup.fitToWidth = 1
    worksheet.page_setup.fitToHeight = 0
    worksheet.sheet_properties.pageSetUpPr.fitToPage = True
    workbook.calculation.calcMode = "auto"
    workbook.calculation.fullCalcOnLoad = True
    workbook.calculation.forceFullCalc = True
    _literal_text(worksheet, set(results))
    try:
        _save_exact_workbook(workbook, output_path, "INVOICE", exact_numbers, _save_workbook, results)
    except Exception as exc:
        raise InvoiceWorkbookError(
            f"Could not save Invoice candidate '{output_path}' ({type(exc).__name__})"
        ) from exc
