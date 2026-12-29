"""Deterministic Packing List candidate-workbook rendering."""

from __future__ import annotations

import re
from copy import copy
from dataclasses import dataclass
from datetime import date
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any, BinaryIO

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.comments import Comment
from openpyxl.styles import Border

from local_doc_output.source_materials import parse_canonical_source_row_token

from .invoice_workbook import _save_exact_workbook, _stage_formula, _stage_number, _rounded, _fit_wrapped_column_text, _fit_wrapped_description, _reset_dynamic_rows, _fit_header_text


_DECIMAL_PATTERN = re.compile(r"(?:0|[1-9][0-9]*)(?:\.[0-9]+)?\Z")
_REQUIRED_FIELDS = frozenset(
    {
        "invoice_no",
        "pi_no",
        "customer_contract_no",
        "seller_name",
        "seller_address",
        "customer_name",
        "customer_address",
        "delivery_term",
        "main_mark",
        "side_mark",
        "shipped_from_country",
        "shipped_to_country",
        "lines",
        "pallet_groups",
        "total_cartons",
        "total_pallets",
        "total_quantity",
        "total_net_weight",
        "total_gross_weight",
        "total_cbm",
    }
)
_REQUIRED_LINE_FIELDS = frozenset(
    {
        "pallet_group_id",
        "pi_no",
        "item_no",
        "description_group",
        "description",
        "pcs_per_carton",
        "cartons",
        "quantity",
        "net_weight",
        "gross_weight",
        "carton_size_cm",
        "po_no",
        "source_pi_ref",
        "source_pl_ref",
    }
)
_REQUIRED_GROUP_FIELDS = frozenset(
    {
        "pallet_group_id",
        "pallet_no",
        "final_pallet_no",
        "source_file",
        "source_file_order",
        "source_pallet_group_id",
        "source_pallet_no",
        "crate_pallets",
        "pallet_size_cm",
        "source_pl_ref",
        "cbm",
        "cbm_unrounded",
    }
)
_SIZE_FIELDS = frozenset({"length", "width", "height"})
_MONTHS = (
    "",
    "JAN.",
    "FEB.",
    "MAR.",
    "APR.",
    "MAY.",
    "JUN.",
    "JUL.",
    "AUG.",
    "SEP.",
    "OCT.",
    "NOV.",
    "DEC.",
)
_ONES = ("ZERO", "ONE", "TWO", "THREE", "FOUR", "FIVE", "SIX", "SEVEN", "EIGHT", "NINE")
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
_TENS = ("", "", "TWENTY", "THIRTY", "FORTY", "FIFTY", "SIXTY", "SEVENTY", "EIGHTY", "NINETY")
_SCALES = ((1_000_000_000, "BILLION"), (1_000_000, "MILLION"), (1_000, "THOUSAND"))


class PackingListWorkbookError(RuntimeError):
    """The Packing List workbook could not be rendered."""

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
    return Path(__file__).with_name("templates") / "packing_list_template.xlsx"


def _plain_dict(value: object, path: str) -> dict[str, object]:
    if type(value) is not dict:
        raise PackingListWorkbookError(f"{path} must be a plain object")
    return value


def _non_empty_string(value: object, path: str) -> str:
    if not isinstance(value, str) or not value.strip():
        raise PackingListWorkbookError(f"{path} must be a non-empty string")
    return value.strip()


def _optional_string(value: object, path: str) -> str | None:
    if value is None:
        return None
    if not isinstance(value, str):
        raise PackingListWorkbookError(f"{path} must be a string or null")
    normalized = value.strip()
    if not normalized:
        raise PackingListWorkbookError(
            f"{path} must not be empty; use null when unavailable"
        )
    return normalized


def _positive_int(value: object, path: str) -> int:
    if type(value) is not int or value <= 0:
        raise PackingListWorkbookError(
            f"{path} must be a positive non-boolean integer"
        )
    return value


def _non_negative_decimal(value: object, path: str) -> Decimal:
    if not isinstance(value, str) or _DECIMAL_PATTERN.fullmatch(value) is None:
        raise PackingListWorkbookError(
            f"{path} must be a canonical non-negative decimal string"
        )
    try:
        parsed = Decimal(value)
    except InvalidOperation as exc:
        raise PackingListWorkbookError(f"{path} must be a valid decimal") from exc
    if not parsed.is_finite() or parsed < 0:
        raise PackingListWorkbookError(f"{path} must be finite and non-negative")
    return parsed


def _size_text(value: object, path: str) -> str:
    size = _plain_dict(value, path)
    missing = sorted(_SIZE_FIELDS - set(size))
    if missing:
        raise PackingListWorkbookError(f"{path} is missing fields: {', '.join(missing)}")
    dimensions: list[str] = []
    for field_name in ("length", "width", "height"):
        dimension = _non_empty_string(size[field_name], f"{path}.{field_name}")
        if _non_negative_decimal(dimension, f"{path}.{field_name}") <= 0:
            raise PackingListWorkbookError(f"{path}.{field_name} must be positive")
        dimensions.append(dimension)
    return "*".join(dimensions)


def _optional_size_text(value: object, path: str) -> str | None:
    return None if value is None else _size_text(value, path)


def _packing_list_data(value):
    from .semantic_data import validate_document
    return validate_document(value, "packing_list")


def _snapshot_row(worksheet: Any, row: int) -> _RowSnapshot:
    cells: list[_CellSnapshot] = []
    for column in range(1, 17):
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


def _under_thousand(value: int) -> str:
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
    return " ".join(words) if words else _ONES[0]


def _integer_words(value: int) -> str:
    if not 0 <= value < 1_000_000_000_000:
        raise PackingListWorkbookError(
            "Packing List SAY values must be below one trillion"
        )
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


def _say_text(total_cartons: int, total_pallets: int) -> str:
    if not (0 <= total_cartons < 1_000_000_000_000 and 0 <= total_pallets < 1_000_000_000_000):
        return None
    carton_label = "CARTON" if total_cartons == 1 else "CARTONS"
    pallet_label = "PALLET" if total_pallets == 1 else "PALLETS"
    return (
        f"SAY: TOTAL {_integer_words(total_cartons)} {carton_label} "
        f"({_integer_words(total_pallets)} {pallet_label}) ONLY."
    )


def _load_template() -> Any:
    path = _template_path()
    if not path.is_file():
        raise PackingListWorkbookError(f"Packing List template is missing: '{path}'")
    try:
        workbook = load_workbook(path)
    except Exception as exc:
        raise PackingListWorkbookError(
            f"Could not open Packing List template '{path}' ({type(exc).__name__})"
        ) from exc
    if workbook.sheetnames != ["PACKING LIST"]:
        raise PackingListWorkbookError(
            "Packing List template must contain only the PACKING LIST worksheet"
        )
    if workbook.active.title != "PACKING LIST":
        raise PackingListWorkbookError(
            "Packing List template active worksheet must be PACKING LIST"
        )
    return workbook


def _save_workbook(workbook: Any, output_path: Path | BinaryIO) -> None:
    workbook.save(output_path)


def _set_merged_block_border(
    worksheet: Any,
    start_row: int,
    end_row: int,
    column: int,
    prototype_border: Border,
) -> None:
    worksheet.merge_cells(
        start_row=start_row,
        start_column=column,
        end_row=end_row,
        end_column=column,
    )
    worksheet.cell(row=start_row, column=column).border = Border(
        left=copy(prototype_border.left),
        right=copy(prototype_border.right),
        top=copy(prototype_border.top),
        bottom=copy(prototype_border.bottom),
    )


def _set_mark_value(cell: Any, value: object) -> None:
    cell.value = value
    alignment = copy(cell.alignment)
    alignment.horizontal = "left"
    alignment.wrap_text = False
    alignment.shrink_to_fit = True
    cell.alignment = alignment


def _set_trace_cell(cell: Any, business_text: str | None, full_token: str) -> None:
    cell.value = business_text
    cell.comment = Comment(
        f"Full canonical source trace: {full_token}",
        "local-doc-output",
    ) if full_token else None


def write_packing_list_workbook(
    packing_list_document_data: dict[str, object],
    output_path: Path,
    document_date: date,
) -> None:
    """Write one Packing List workbook from prepared document data."""

    if not isinstance(output_path, Path):
        raise PackingListWorkbookError("output_path must be a pathlib.Path")
    if type(document_date) is not date:
        raise PackingListWorkbookError("document_date must be a datetime.date")
    if output_path.exists():
        raise PackingListWorkbookError(
            "Packing List candidate already exists and will not be overwritten: "
            f"'{output_path}'"
        )
    if not output_path.parent.is_dir():
        raise PackingListWorkbookError(
            f"Packing List candidate directory does not exist: '{output_path.parent}'"
        )

    packing_list = _packing_list_data(packing_list_document_data)
    lines = packing_list["lines"]
    pallet_groups = packing_list["pallet_groups"]
    assert type(lines) is list
    assert type(pallet_groups) is list
    metadata_by_id = {
        str(group["pallet_group_id"]): group
        for group in pallet_groups
        if type(group) is dict
    }

    workbook = _load_template()
    worksheet = workbook["PACKING LIST"]
    exact_numbers: dict[str, str] = {}
    results: dict[str, str] = {}
    from .cell_formulas import product_formula, volume_formula
    from .semantic_data import decimal_text, number, total
    from .pi_references import pi_label, po_label
    member_rows: dict[str, list[tuple[str, dict[str, object]]]] = {}

    def computed(row: int, column: int, expression: str | None, value: object) -> None:
        if expression:
            _stage_formula(worksheet, row, column, expression, value, results)
        else:
            _stage_number(worksheet, row, column, value, exact_numbers)

    prototypes = {
        "group": _snapshot_row(worksheet, 16),
        "detail": _snapshot_row(worksheet, 17),
        "reserve_blank_1": _snapshot_row(worksheet, 27),
        "reserve_pallet": _snapshot_row(worksheet, 28),
        "reserve_blank_2": _snapshot_row(worksheet, 29),
        "reserve_blank_3": _snapshot_row(worksheet, 30),
        "total": _snapshot_row(worksheet, 31),
        "say": _snapshot_row(worksheet, 32),
        "shipping": _snapshot_row(worksheet, 33),
        "mark_titles": _snapshot_row(worksheet, 34),
        "mark_values": _snapshot_row(worksheet, 35),
        "tail_blank_1": _snapshot_row(worksheet, 36),
        "tail_blank_2": _snapshot_row(worksheet, 37),
        "tail_blank_3": _snapshot_row(worksheet, 38),
        "signature": _snapshot_row(worksheet, 39),
        "outside": _snapshot_row(worksheet, 40),
    }
    block_styles = {column: copy(worksheet.cell(16, column)._style)
                    for column in (2, 13, 14, 15)}
    block_borders = {
        column: copy(worksheet.cell(row=16, column=column).border)
        for column in (2, 13, 14, 15)
    }

    dynamic_rows: list[tuple[str, dict[str, object]]] = []
    block_ranges: list[tuple[str, int, int]] = []
    body_start = 16
    current_group_id: str | None = None
    previous_description_group: str | None = None
    block_start = body_start
    for item in lines:
        assert type(item) is dict
        group_id = str(item["pallet_group_id"])
        description_group = item["description_group"]
        if group_id != current_group_id:
            if current_group_id is not None:
                block_ranges.append(
                    (current_group_id, block_start, body_start + len(dynamic_rows) - 1)
                )
            current_group_id = group_id
            previous_description_group = None
            block_start = body_start + len(dynamic_rows)
        if description_group is not None and description_group != previous_description_group:
            dynamic_rows.append(("group", item))
        previous_description_group = description_group
        dynamic_rows.append(("detail", item))
    if current_group_id is not None:
        block_ranges.append(
            (current_group_id, block_start, body_start + len(dynamic_rows) - 1)
        )

    body_end = body_start + len(dynamic_rows) - 1
    reserve_start = body_end + 1
    reserve_end = reserve_start + 2
    total_row = reserve_end + 1
    say_row = total_row + 1
    shipping_row = total_row + 2
    main_mark_row = shipping_row + 1
    mark_value_row = shipping_row + 2
    signature_row = shipping_row + 5

    _reset_dynamic_rows(worksheet, body_start)

    for offset, (row_type, item) in enumerate(dynamic_rows):
        row = body_start + offset
        _apply_row(worksheet, row, prototypes[row_type])
        if row_type == "group":
            description_group = str(item["description_group"])
            worksheet.cell(row=row, column=3).value = description_group
            _fit_wrapped_description(worksheet, worksheet.cell(row=row, column=3), 12)
            worksheet.merge_cells(
                start_row=row, start_column=3, end_row=row, end_column=12
            )
        else:
            pi_trace = pi_label(item)
            po_trace = po_label(item, item['source_pl_ref'])
            _set_trace_cell(
                worksheet.cell(row=row, column=1),
                pi_trace,
                "\n".join(dict.fromkeys(r for r in item.get('source_pi_refs', [item['source_pi_ref'] or (item['source_pl_ref'] if item.get('_pi_refs') else None)]) if r)),
            )
            _fit_wrapped_description(worksheet, worksheet.cell(row, 1), 1, padding=0)
            item_number_cell = worksheet.cell(row=row, column=3)
            item_number_cell.value = item["item_no"]
            item_number_alignment = copy(item_number_cell.alignment)
            item_number_alignment.wrap_text = True
            item_number_cell.alignment = item_number_alignment
            worksheet.cell(row=row, column=4).value = item["description"]
            _fit_wrapped_description(worksheet, item_number_cell, 3)
            _fit_wrapped_description(worksheet, worksheet.cell(row=row, column=4), 4)
            if item["pcs_per_carton"] is None:
                worksheet.cell(row=row, column=5).value = None
            else:
                _stage_number(worksheet, row, 5, item["pcs_per_carton"], exact_numbers)
            _stage_number(worksheet, row, 6, item["cartons"], exact_numbers)
            cartons = (f"F{row}", item["cartons"])
            member_rows.setdefault(str(item["pallet_group_id"]), [])
            if item['quantity'] != 0:
                member_rows[str(item['pallet_group_id'])].append((f'F{row}', item))
            computed(row, 7, product_formula([[(f"E{row}", item["pcs_per_carton"]), cartons]], item["quantity"]),
                     item["quantity"])
            count = number(item["cartons"])
            for column, letter, key in ((8, "H", "net_weight"), (10, "J", "gross_weight")):
                unit = decimal_text(number(item[key]) / count if count and item[key] is not None else None)
                _stage_number(worksheet, row, column, unit, exact_numbers)
                worksheet.cell(row, column).number_format = "0.00"
                computed(row, column + 1, product_formula([[cartons, (f"{letter}{row}", unit)]], item[key]), item[key])
            worksheet.cell(row=row, column=12).value = _optional_size_text(
                item["carton_size_cm"],
                f"packing_list detail row {row}.carton_size_cm",
            )
            _fit_wrapped_column_text(worksheet, worksheet.cell(row=row, column=12), row)
            _set_trace_cell(
                worksheet.cell(row=row, column=16),
                po_trace,
                "\n".join(dict.fromkeys(r for r in item.get("source_refs", [item["source_pl_ref"]]) if r)),
            )

            _fit_wrapped_column_text(worksheet, worksheet.cell(row, 16), row)

    anchor_rows: list[int] = []
    for group_id, start_row, end_row in block_ranges:
        group = metadata_by_id[group_id]
        if not group.get('zero_only'):
            anchor_rows.append(start_row)
        for column, style in block_styles.items():
            worksheet.cell(row=start_row, column=column)._style = copy(style)
        worksheet.cell(row=start_row, column=2).value = group["pallet_no"]
        _stage_number(worksheet, start_row, 13, group["crate_pallets"], exact_numbers)
        pallet_size_cell = worksheet.cell(row=start_row, column=14)
        from .layout_data import pallet_size_display
        pallet_size_cell.value = pallet_size_display(group)
        pallet_size_alignment = copy(pallet_size_cell.alignment)
        pallet_size_alignment.horizontal = "center"
        pallet_size_alignment.vertical = "center"
        pallet_size_cell.alignment = pallet_size_alignment
        computed(start_row, 15, volume_formula(group, member_rows[group_id], f"M{start_row}"), group["cbm_unrounded"])
        worksheet.cell(row=start_row, column=15).number_format = "0.000"
        for column in (2, 13, 14, 15):
            _set_merged_block_border(
                worksheet,
                start_row,
                end_row,
                column,
                block_borders[column],
            )
        _fit_wrapped_column_text(worksheet, pallet_size_cell, end_row)

    _apply_row(worksheet, reserve_start, prototypes["reserve_blank_1"])
    _apply_row(worksheet, reserve_start + 1, prototypes["reserve_pallet"])
    worksheet.cell(row=reserve_start + 1, column=3).value = "PALLET"
    _stage_number(worksheet, reserve_start + 1, 11, packing_list.get("pallet_tare_weight"), exact_numbers)
    _apply_row(worksheet, reserve_end, prototypes["reserve_blank_3"])

    _apply_row(worksheet, total_row, prototypes["total"])
    worksheet.merge_cells(
        start_row=total_row, start_column=3, end_row=total_row, end_column=4
    )
    worksheet.cell(row=total_row, column=3).value = "TOTAL"
    anchor_groups = [metadata_by_id[group_id] for group_id, start, _end in block_ranges if start in anchor_rows]
    zero_rows = [body_start + i for i, (kind, item) in enumerate(dynamic_rows) if kind != 'group' and item['quantity'] == 0]
    lines = [item for item in lines if item['quantity'] != 0]

    def known(values: Any) -> Decimal | None:
        return total(number(value) for value in values)

    for column, key, expression, result in (
        (6, "total_cartons", f"=SUM(F{body_start}:F{reserve_end})", known(item["cartons"] for item in lines)),
        (13, "total_pallets", "=SUM(" + ",".join(f"M{row}" for row in anchor_rows) + ")",
         known(group["crate_pallets"] for group in anchor_groups)),
        (7, "total_quantity", f"=SUM(G{body_start}:G{reserve_end})", known(item["quantity"] for item in lines)),
        (9, "total_net_weight", f"=SUM(I{body_start}:I{reserve_end})", known(item["net_weight"] for item in lines)),
        (11, "total_gross_weight", f"=SUM(K{body_start}:K{reserve_end})",
         known([*(item["gross_weight"] for item in lines), packing_list.get("pallet_tare_weight") or 0])),
        (15, "total_cbm", "=SUM(" + ",".join(f"O{row}" for row in anchor_rows) + ")",
         known(group["cbm_unrounded"] for group in anchor_groups)),
    ):
        if packing_list[key] is None:
            worksheet.cell(row=total_row, column=column).value = None
        else:
            if column in (6, 9, 11) and zero_rows:
                letter = worksheet.cell(total_row, column).column_letter
                expression += ''.join(f'-{letter}{r}' for r in zero_rows)
            _stage_formula(worksheet, total_row, column, expression, result, results)
    worksheet.cell(row=total_row, column=15).number_format = "0.000"

    _apply_row(worksheet, say_row, prototypes["say"])
    worksheet.cell(row=say_row, column=2).value = _say_text(
        int(packing_list["total_cartons"]), int(packing_list["total_pallets"])
    ) if packing_list["total_cartons"] is not None and packing_list["total_pallets"] is not None else None
    # SAY is one sentence across the existing printed width, never a one-cell clip.
    worksheet.merge_cells(start_row=say_row, start_column=2, end_row=say_row, end_column=15)
    say_cell = worksheet.cell(row=say_row, column=2)
    say_alignment = copy(say_cell.alignment)
    say_alignment.wrap_text = True
    say_alignment.shrink_to_fit = False
    say_cell.alignment = say_alignment
    _fit_wrapped_description(worksheet, say_cell, 15)
    _apply_row(worksheet, shipping_row, prototypes["shipping"])
    _apply_row(worksheet, main_mark_row, prototypes["mark_titles"])
    _apply_row(worksheet, mark_value_row, prototypes["mark_values"])
    # Keep the two original value anchors; use their existing blank neighbours.
    worksheet.merge_cells(start_row=mark_value_row, start_column=4,
                          end_row=mark_value_row, end_column=9)
    worksheet.merge_cells(start_row=mark_value_row, start_column=10,
                          end_row=mark_value_row, end_column=14)
    _set_mark_value(
        worksheet.cell(row=mark_value_row, column=4), packing_list["main_mark"]
    )
    _set_mark_value(
        worksheet.cell(row=mark_value_row, column=10), packing_list["side_mark"]
    )
    # Remove surplus blank space, not the template's closing border or its
    # separation from the signature. Row 37 owns the marks-area bottom edge.
    _apply_row(worksheet, shipping_row + 3, prototypes["tail_blank_2"])
    _apply_row(worksheet, shipping_row + 4, prototypes["tail_blank_3"])
    _apply_row(worksheet, signature_row, prototypes["signature"])

    worksheet["B2"] = packing_list["seller_name"]
    worksheet["B3"] = packing_list["seller_address"]
    worksheet["B7"] = (
        f"SHIPPED FROM {packing_list['shipped_from_country'] or ''} "
        f"TO {packing_list['shipped_to_country'] or ''}"
    )
    worksheet["B8"] = f"CONTRACT NO.: {packing_list['pi_no'] or ''}"
    worksheet["B9"] = f"CUSTOMER: {packing_list['customer_name'] or ''}"
    worksheet["B10"] = packing_list["customer_address"]
    worksheet["J7"] = (
        "DATE：" + (packing_list.get("invoice_date") or "")
    )
    worksheet["J8"] = f"INVOICE NO.: {packing_list['invoice_no'] or ''}"
    worksheet["J9"] = "SHIPPED PER: " + (packing_list.get("shipped_per") or "")
    if "C15:L15" not in {
        str(merged_range) for merged_range in worksheet.merged_cells.ranges
    }:
        worksheet.merge_cells("C15:L15")
    delivery_term_cell = worksheet["C15"]
    delivery_term_cell.value = packing_list["delivery_term"]
    delivery_term_alignment = copy(delivery_term_cell.alignment)
    delivery_term_alignment.horizontal = "center"
    delivery_term_alignment.vertical = "center"
    delivery_term_cell.alignment = delivery_term_alignment

    for coordinate, end_column in (("B2", 15), ("B3", 15), ("B7", 9), ("B8", 9),
                                   ("B9", 9), ("B10", 15), ("J7", 15), ("J8", 15)):
        _fit_header_text(worksheet, coordinate, end_column)

    worksheet.print_area = f"$B$1:$O${signature_row}"
    worksheet.page_setup.orientation = "portrait"
    worksheet.print_title_rows = "12:14"
    worksheet.page_setup.paperSize = worksheet.PAPERSIZE_A4
    worksheet.page_setup.scale = None
    worksheet.page_setup.fitToWidth = 1
    worksheet.page_setup.fitToHeight = 0
    worksheet.sheet_properties.pageSetUpPr.fitToPage = True
    worksheet.sheet_properties.pageSetUpPr.autoPageBreaks = False
    workbook.calculation.calcMode = "auto"
    workbook.calculation.fullCalcOnLoad = True
    workbook.calculation.forceFullCalc = True
    from .invoice_workbook import _literal_text
    _literal_text(worksheet, set(results))
    try:
        _save_exact_workbook(workbook, output_path, "PACKING LIST", exact_numbers, _save_workbook, results)
    except Exception as exc:
        raise PackingListWorkbookError(
            f"Could not save Packing List candidate '{output_path}' ({type(exc).__name__})"
        ) from exc
