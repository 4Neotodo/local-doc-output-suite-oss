"""Package-owned readback verification for rendered Invoice / Packing List values."""

from __future__ import annotations

import math
import re
from io import BytesIO
from zipfile import ZipFile

from datetime import date
from decimal import Decimal, ROUND_HALF_UP, localcontext
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from local_doc_output.source_materials import parse_canonical_source_row_token

from .invoice_workbook import (
    format_total_amount_text, _worksheet_part, _worksheet_cells, _X,
)
from .packing_list_workbook import _MONTHS, _optional_size_text, _say_text, _size_text


class RenderedBusinessConformanceError(RuntimeError):
    """A candidate workbook does not match the prepared business document data."""

    diagnostic_component = "package"


def _plain_dict(value: object, path: str) -> dict[str, object]:
    if type(value) is not dict:
        raise RenderedBusinessConformanceError(f"{path} must be a plain object")
    return value


def _plain_list(value: object, path: str) -> list[object]:
    if type(value) is not list:
        raise RenderedBusinessConformanceError(f"{path} must be an array")
    return value


def _expect(actual: object, expected: object, location: str) -> None:
    if actual != expected:
        raise RenderedBusinessConformanceError(
            f"{location} rendered {actual!r}, expected {expected!r}"
        )


def _expect_cell(worksheet: Any, coordinate: str, expected: object) -> None:
    _expect(worksheet[coordinate].value, expected, f"{worksheet.title}!{coordinate}")


def _expect_row_cell(
    worksheet: Any,
    row: int,
    column: int,
    expected: object,
) -> None:
    coordinate = worksheet.cell(row=row, column=column).coordinate
    _expect_cell(worksheet, coordinate, expected)


def _read_number(cells: dict[str, Any], coordinate: str, *, formula: bool = False,
                 optional_cache: bool = False) -> Decimal | None:
    """Read an actual typed OOXML value; never use openpyxl's float projection."""
    cell = cells.get(coordinate)
    if cell is None or cell.get("t", "n") != "n":
        raise RenderedBusinessConformanceError("rendered numerical cell has no numeric type")
    expressions = cell.findall(_X + "f")
    if len(expressions) != int(formula) or any(child.tag not in {_X + "v", _X + "f"} for child in cell):
        raise RenderedBusinessConformanceError("rendered numeric/formula cell type changed")
    if formula and (expressions[0].attrib or not expressions[0].text):
        raise RenderedBusinessConformanceError("rendered formula is not an explicit scalar formula")
    values = cell.findall(_X + "v")
    if len(values) > 1 or (values and len(values[0])):
        raise RenderedBusinessConformanceError("ambiguous rendered numerical value")
    text = values[0].text if values else None
    if text in (None, ""):
        if formula and optional_cache:
            return None  # Fresh outputs need Office recalculation; this is not an Office PASS.
        raise RenderedBusinessConformanceError("rendered numerical value is missing")
    if re.fullmatch(r"[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?", text) is None:
        raise RenderedBusinessConformanceError("rendered value is not finite decimal text")
    value = Decimal(text)
    if not value.is_finite():
        raise RenderedBusinessConformanceError("rendered value is nonfinite")
    return value


def _expect_numeric(worksheet: Any, cells: dict[str, Any], row: int,
                    column: int, expected: object) -> Decimal:
    cell = worksheet.cell(row=row, column=column)
    if (cell.data_type != "n" or type(cell.value) not in (int, float, Decimal)
            or (type(cell.value) is float and not math.isfinite(cell.value))):
        raise RenderedBusinessConformanceError("rendered numerical cell is not a finite number")
    actual = _read_number(cells, cell.coordinate)
    wanted = Decimal(str(expected))
    if not wanted.is_finite() or actual != wanted:
        raise RenderedBusinessConformanceError("rendered numerical cell lost prepared source precision")
    assert actual is not None
    return actual


def _expect_blank(worksheet: Any, cells: dict[str, Any], row: int, column: int) -> None:
    cell = worksheet.cell(row=row, column=column)
    _expect(cell.value, None, "blank formula-range operand")
    stored = cells.get(cell.coordinate)
    if stored is not None and (stored.get("t", "n") != "n" or any(
            child.tag != _X + "v" or child.text not in (None, "") or len(child)
            for child in stored)):
        raise RenderedBusinessConformanceError("unplanned value in a rendered formula range")


def _expect_formula(worksheet: Any, cells: dict[str, Any], row: int, column: int,
                    expression: str, expected_result: Decimal) -> None:
    coordinate = worksheet.cell(row=row, column=column).coordinate
    _expect_row_cell(worksheet, row, column, expression)
    actual = _read_number(cells, coordinate, formula=True, optional_cache=True)
    _expect(cells[coordinate].find(_X + "f").text, expression[1:], "stored formula text")
    if actual is not None:
        _expect(actual, expected_result, "independently recomputed formula cache")


def _sum_readback(values: Any) -> Decimal:
    terms = tuple(values)
    if not terms:
        return Decimal(0)
    with localcontext() as context:
        context.prec = max(28, max(term.adjusted() for term in terms)
                           - min(term.as_tuple().exponent for term in terms)
                           + len(str(len(terms))) + 3)
        return sum(terms, Decimal(0))


def _multiply_readback(*values: Decimal) -> Decimal:
    with localcontext() as context:
        context.prec = max(28, sum(len(value.as_tuple().digits) for value in values) + 2)
        answer = Decimal(1)
        for value in values:
            answer *= value
        return answer


def _round_readback(value: Decimal, places: int) -> Decimal:
    with localcontext() as context:
        context.prec = max(28, len(value.as_tuple().digits), value.adjusted() + places + 3)
        return value.quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP)


def _expect_trace_comment(
    worksheet: Any,
    coordinate: str,
    full_token: str,
) -> None:
    comment = worksheet[coordinate].comment
    expected = f"Full canonical source trace: {full_token}"
    actual = None if comment is None else comment.text
    _expect(actual, expected, f"{worksheet.title}!{coordinate} comment")


def _open_single_sheet(path: Path, expected_title: str) -> tuple[Any, Any, dict[str, Any]]:
    if not isinstance(path, Path) or path.is_symlink() or not path.is_file():
        raise RenderedBusinessConformanceError("candidate must be an existing regular, non-link file")
    try:
        # Both independent XML and ordinary workbook views consume the same
        # actual file bytes, not prepared data or the renderer's staging map.
        # _worksheet_part first binds the root officeDocument AND the sole main
        # ContentType to xl/workbook.xml, then its unique worksheet relationship.
        # Thus the ordinary ContentType-based loader cannot select another book.
        content = path.read_bytes()
        with ZipFile(BytesIO(content)) as archive:
            _part, sheet = _worksheet_part(archive, expected_title)
            cells = _worksheet_cells(sheet)
        workbook = load_workbook(BytesIO(content), data_only=False, read_only=False)
    except Exception as exc:
        raise RenderedBusinessConformanceError("could not read candidate workbook structure") from exc
    try:
        if workbook.sheetnames != [expected_title] or workbook.active.title != expected_title:
            raise RenderedBusinessConformanceError("candidate worksheet identity is invalid")
        return workbook, workbook[expected_title], cells
    except BaseException:
        workbook.close()
        raise


def verify_invoice_candidate_workbook(invoice_document_data, candidate_path, document_date):
    from .nullable_readback import invoice
    invoice(invoice_document_data, candidate_path, document_date)


def verify_packing_list_candidate_workbook(packing_list_document_data, candidate_path, document_date):
    from .nullable_readback import packing
    packing(packing_list_document_data, candidate_path, document_date)
