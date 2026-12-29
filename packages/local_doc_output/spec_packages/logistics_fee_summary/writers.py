"""Excel workbook writers for the ``logistics_fee_summary`` specification package.

Generates the three formal output workbooks directly from the blank templates
under ``templates/`` using ``openpyxl`` only (never launching Office):

1. ``物流费用累计汇总明细.xlsx`` (sheets ``累计明细`` and ``说明``)
2. ``物流费用原币底表.xlsx`` (sheet ``物流费用（原币）``)
3. ``C_物流费用表.xlsx`` (single visible sheet ``物流费用表``, 下游汇总系统-strict formatting)
"""

from __future__ import annotations

from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from .models import (
    CATEGORY_KEYS,
    COMMON_DETAIL_COLUMNS,
    CUMULATIVE_DETAIL_FILENAME,
    C_COLUMNS,
    C_WORKBOOK_FILENAME,
    DEFAULT_EXTRA_COLUMNS_BY_GROUP,
    EXTRA_GROUP_ORDER,
    ORIGINAL_CURRENCY_COLUMNS,
    ORIGINAL_CURRENCY_FILENAME,
    READ_SCOPE_TEXT,
    DuplicateOriginOverlap,
    NegativeCategoryRecord,
    SummaryNotice,
    SummaryRow,
    WorkbookBundleInput,
    canonical_decimal_str,
    display_rel_path,
    format_source_display,
    nfc_text,
    parse_decimal,
    parse_single_iso_date,
    round_fen,
    sort_notices,
    to_excel_number,
)


TEMPLATES_DIR = Path(__file__).resolve().parent / "templates"

SHEET_CUMULATIVE_DETAIL = "累计明细"
SHEET_NOTES = "说明"
SHEET_ORIGINAL_CURRENCY = "物流费用（原币）"
SHEET_C_TABLE = "物流费用表"

NUMBER_FMT_MONEY = "#,##0.00"
NUMBER_FMT_DATE = "yyyy-mm-dd"
NUMBER_FMT_DATETIME = "yyyy-mm-dd hh:mm:ss"
NUMBER_FMT_C_MONEY = "#,##0.00;(#,##0.00);0.00"
NUMBER_FMT_TEXT = "@"

# Common column widths matching the blank template and sample workbook (cols 1..22).
_COMMON_COL_WIDTHS: dict[int, float] = {
    5: 30.0,
    17: 64.0,
    20: 30.0,
    22: 46.0,
}
_DEFAULT_COMMON_COL_WIDTH = 14.0

# Specific wide extra columns matching the blank template and sample workbook.
_EXTRA_COL_WIDTHS: dict[str, float] = {
    "拖车｜分摊说明": 60.0,
    "拖车｜对应费用／付款说明": 30.0,
}
_DEFAULT_EXTRA_COL_WIDTH = 16.0

# Extra money columns formatted as '#,##0.00' when numeric (matching sample workbook).
_EXTRA_MONEY_COLUMNS: frozenset[str] = frozenset(
    {
        "货代｜原单金额",
        "独立报关｜原单金额",
        "独立报关｜报关费",
        "独立报关｜港杂费",
        "独立报关｜其他费用金额",
        "独立报关｜本行请款金额",
        "内陆｜金额（按报价）",
    }
)

# Extra columns whose ISO YYYY-MM-DD strings should be written as Excel dates.
_EXTRA_DATE_COLUMNS: frozenset[str] = frozenset(
    {
        "内陆｜日期（按装柜日期）",
        "出货记录｜装柜时间",
    }
)

# Reusable style objects (avoids repeated allocations on 1,000+ row writes).
_DETAIL_HEADER_FONT = Font(bold=True)
_DETAIL_HEADER_COMMON_FILL = PatternFill(fill_type="solid", fgColor="00D9E1F2")
_DETAIL_HEADER_EXTRA_FILL = PatternFill(fill_type="solid", fgColor="00EDEDED")
_DETAIL_HEADER_ALIGN = Alignment(vertical="center", wrap_text=True)
_DETAIL_DATA_ALIGN = Alignment(vertical="top", wrap_text=True)

_NOTES_TEXT_ALIGN = Alignment(vertical="top", wrap_text=True)

_C_DATA_FONT = Font(name="Noto Sans CJK SC", size=10, bold=False, color="FF1F2930")
_C_ZEBRA_FILL = PatternFill(fill_type="solid", fgColor="FFF2F5F7")
_C_PLAIN_FILL = PatternFill(fill_type=None)
_C_LAST_ROW_BORDER = Border(bottom=Side(style="thin", color="FF8FAABC"))
_C_NO_BORDER = Border()
_C_INVOICE_ALIGN = Alignment(horizontal="left", vertical="center")
_C_AMOUNT_ALIGN = Alignment(horizontal="right", vertical="center")


def _template_path(filename: str) -> Path:
    path = TEMPLATES_DIR / filename
    if not path.is_file():
        raise FileNotFoundError(f"Missing workbook template: {path}")
    return path


def _set_cell_value_no_formula(cell: Any, value: Any) -> None:
    """Assign a plain value and prevent string values starting with '=' becoming formulas."""
    if value is None or value == "":
        cell.value = None
        return
    if isinstance(value, str) and value.startswith("="):
        cell.value = value
        cell.data_type = "s"
        return
    cell.value = value


def _resolve_extra_columns(bundle: WorkbookBundleInput) -> list[str]:
    """Build the ordered list of right-side collapsed extra columns across the 5 groups."""
    grouped: dict[str, list[str]] = {}
    seen: dict[str, set[str]] = {}

    for prefix in EXTRA_GROUP_ORDER:
        provided = bundle.extra_columns_by_group.get(prefix) if bundle.extra_columns_by_group else None
        base_cols = list(provided) if provided else list(DEFAULT_EXTRA_COLUMNS_BY_GROUP[prefix])
        # Always keep all default template columns in their exact baseline order if a caller
        # only passed newly discovered columns or a partial group.
        ordered: list[str] = []
        col_seen: set[str] = set()
        for col in DEFAULT_EXTRA_COLUMNS_BY_GROUP[prefix]:
            if col not in col_seen:
                ordered.append(col)
                col_seen.add(col)
        for col in base_cols:
            cleaned = nfc_text(col).strip()
            if cleaned and cleaned not in col_seen:
                ordered.append(cleaned)
                col_seen.add(cleaned)
        grouped[prefix] = ordered
        seen[prefix] = col_seen

    # Ensure any extra field present on detail_rows is not silently dropped.
    for row in bundle.detail_rows:
        for raw_key in row.extra_fields:
            cleaned = nfc_text(raw_key).strip()
            if not cleaned:
                continue
            for prefix in EXTRA_GROUP_ORDER:
                if cleaned.startswith(prefix):
                    if cleaned not in seen[prefix]:
                        grouped[prefix].append(cleaned)
                        seen[prefix].add(cleaned)
                    break

    result: list[str] = []
    for prefix in EXTRA_GROUP_ORDER:
        result.extend(grouped[prefix])
    return result


def _is_extra_date_column(col_name: str) -> bool:
    return col_name in _EXTRA_DATE_COLUMNS or col_name.endswith(("日期", "装柜时间"))


def _resolve_extra_cell_payload(col_name: str, value: Any) -> tuple[Any, str | None]:
    """Resolve an extra-group scalar to ``(excel_value, number_format_or_none)``.

    Returns ``(None, None)`` for empty values so callers skip creating blank styled cells.
    """
    if value is None or value == "":
        return None, None

    if isinstance(value, datetime):
        if value.hour == 0 and value.minute == 0 and value.second == 0 and value.microsecond == 0:
            return value, NUMBER_FMT_DATE
        return value, NUMBER_FMT_DATETIME

    if isinstance(value, date):
        return datetime(value.year, value.month, value.day), NUMBER_FMT_DATE

    if isinstance(value, bool):
        return value, None

    if isinstance(value, (Decimal, int, float)):
        num = to_excel_number(value)
        if num is None:
            return None, None
        return num, (NUMBER_FMT_MONEY if col_name in _EXTRA_MONEY_COLUMNS else None)

    text = nfc_text(value)
    if not text:
        return None, None

    if _is_extra_date_column(col_name):
        parsed_date = parse_single_iso_date(text)
        if parsed_date is not None:
            return datetime(parsed_date.year, parsed_date.month, parsed_date.day), NUMBER_FMT_DATE

    return text, None


def _write_non_empty_text(ws: Worksheet, excel_row: int, col_idx: int, text: str) -> None:
    if not text:
        return
    cell = ws.cell(row=excel_row, column=col_idx)
    _set_cell_value_no_formula(cell, text)
    cell.alignment = _DETAIL_DATA_ALIGN


def _write_non_empty_number(
    ws: Worksheet,
    excel_row: int,
    col_idx: int,
    value: Decimal | int | float | None,
    *,
    number_format: str | None = None,
) -> None:
    num = to_excel_number(value)
    if num is None:
        return
    cell = ws.cell(row=excel_row, column=col_idx, value=num)
    cell.alignment = _DETAIL_DATA_ALIGN
    if number_format is not None:
        cell.number_format = number_format


def _write_detail_row(
    ws: Worksheet,
    excel_row: int,
    row: SummaryRow,
    extra_col_index: dict[str, int],
) -> None:
    """Write one data row of ``累计明细`` (values only, no formulas, skipping empty cells)."""
    # 1..6: 来源费用类型、发票号、C表归属、收费名称、币种
    _write_non_empty_text(ws, excel_row, 1, row.source_fee_type)
    _write_non_empty_text(ws, excel_row, 2, row.invoice_raw)
    _write_non_empty_text(ws, excel_row, 3, row.invoice_for_c)
    _write_non_empty_text(ws, excel_row, 4, row.c_inclusion)
    _write_non_empty_text(ws, excel_row, 5, row.fee_description)
    _write_non_empty_text(ws, excel_row, 6, row.currency)

    # 7..8: 本行来源金额（原币）、本行我方金额（原币）
    _write_non_empty_number(ws, excel_row, 7, row.source_amount, number_format=NUMBER_FMT_MONEY)
    _write_non_empty_number(ws, excel_row, 8, row.our_amount, number_format=NUMBER_FMT_MONEY)

    # 9: PI／订单号原文
    _write_non_empty_text(ws, excel_row, 9, row.pi_order_raw)

    # 10: 装柜日期 (single ISO date -> Excel datetime yyyy-mm-dd; multi-date -> text)
    if row.loading_date:
        loading_raw = nfc_text(row.loading_date).strip()
        if loading_raw:
            c10 = ws.cell(row=excel_row, column=10)
            single_date = parse_single_iso_date(loading_raw)
            if single_date is not None:
                c10.value = datetime(single_date.year, single_date.month, single_date.day)
                c10.number_format = NUMBER_FMT_DATE
            else:
                _set_cell_value_no_formula(c10, nfc_text(row.loading_date))
            c10.alignment = _DETAIL_DATA_ALIGN

    # 11: 汇率（1 原币＝人民币）
    _write_non_empty_number(ws, excel_row, 11, row.exchange_rate)

    # 12..16: 五类（计入C原币）
    for offset, cat_key in enumerate(CATEGORY_KEYS):
        _write_non_empty_number(
            ws,
            excel_row,
            12 + offset,
            row.category_amounts.get(cat_key),
            number_format=NUMBER_FMT_MONEY,
        )

    # 17..22: 来源明细文件、来源工作表、来源明细行、原始单据文件、原件位置、归集备注
    if row.source_detail_file:
        _write_non_empty_text(ws, excel_row, 17, display_rel_path(row.source_detail_file))
    _write_non_empty_text(ws, excel_row, 18, row.source_sheet)
    if row.source_row:
        c19 = ws.cell(row=excel_row, column=19, value=int(row.source_row))
        c19.alignment = _DETAIL_DATA_ALIGN
    _write_non_empty_text(ws, excel_row, 20, row.original_doc_name)
    _write_non_empty_text(ws, excel_row, 21, row.original_doc_location)
    _write_non_empty_text(ws, excel_row, 22, row.collection_note)

    # 23+: Right-side source & shipment extra columns (only materialize non-empty cells)
    extra_map = row.extra_fields
    if extra_map:
        for raw_key, raw_val in extra_map.items():
            if raw_val is None or raw_val == "":
                continue
            col_idx = extra_col_index.get(raw_key)
            col_name = raw_key
            if col_idx is None:
                col_name = nfc_text(raw_key).strip()
                col_idx = extra_col_index.get(col_name)
                if col_idx is None:
                    continue
            payload, num_fmt = _resolve_extra_cell_payload(col_name, raw_val)
            if payload is None:
                continue
            cell = ws.cell(row=excel_row, column=col_idx)
            _set_cell_value_no_formula(cell, payload)
            cell.alignment = _DETAIL_DATA_ALIGN
            if num_fmt is not None:
                cell.number_format = num_fmt


def _configure_detail_headers_and_columns(
    ws: Worksheet,
    extra_columns: list[str],
    row_count: int,
) -> None:
    """Set exact Row 1 headers, styles, widths, collapsed outline groups, freeze panes & filter."""
    all_headers = list(COMMON_DETAIL_COLUMNS) + extra_columns
    total_cols = len(all_headers)

    # Clear stale columns if template had more than total_cols (defensive).
    if ws.max_column > total_cols:
        ws.delete_cols(total_cols + 1, ws.max_column - total_cols)

    # Reset column dimensions cleanly so outline/hidden attributes are exact even if columns shifted.
    ws.column_dimensions.clear()

    ws.row_dimensions[1].height = 45.0
    for col_idx, header in enumerate(all_headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = _DETAIL_HEADER_FONT
        cell.alignment = _DETAIL_HEADER_ALIGN
        cell.number_format = "General"

        col_letter = get_column_letter(col_idx)
        dim = ws.column_dimensions[col_letter]
        dim.min = col_idx
        dim.max = col_idx

        if col_idx <= 22:
            cell.fill = _DETAIL_HEADER_COMMON_FILL
            dim.width = _COMMON_COL_WIDTHS.get(col_idx, _DEFAULT_COMMON_COL_WIDTH)
            dim.hidden = False
            dim.outlineLevel = 0
            dim.collapsed = False
        else:
            cell.fill = _DETAIL_HEADER_EXTRA_FILL
            dim.width = _EXTRA_COL_WIDTHS.get(header, _DEFAULT_EXTRA_COL_WIDTH)
            dim.hidden = True
            dim.outlineLevel = 1
            dim.collapsed = False

    ws.sheet_properties.outlinePr.summaryRight = False
    ws.sheet_properties.outlinePr.summaryBelow = True
    ws.freeze_panes = "D2"
    ws.auto_filter.ref = f"A1:{get_column_letter(total_cols)}{max(1, 1 + row_count)}"


def _format_notice_content(notice: SummaryNotice) -> str:
    msg = nfc_text(notice.message).strip()
    act = nfc_text(notice.action).strip()
    if act and act not in msg:
        if msg and not msg.endswith(("。", "！", "!", "；", ";")):
            return f"{msg}。{act}"
        return f"{msg}{act}" if msg else act
    return msg or nfc_text(notice.title).strip()


def _format_zero_c_invoices(zero_c_invoices: tuple[tuple[str, str], ...]) -> str:
    if not zero_c_invoices:
        return "无"
    parts: list[str] = []
    for inv, reason in zero_c_invoices:
        inv_text = nfc_text(inv).strip()
        reason_text = nfc_text(reason).strip()
        if not inv_text:
            continue
        if reason_text:
            parts.append(f"{inv_text}（{reason_text}）")
        else:
            parts.append(inv_text)
    return "、".join(parts) if parts else "无"


def _format_negative_categories(
    negative_categories: tuple[NegativeCategoryRecord, ...],
) -> str:
    if not negative_categories:
        return "无"
    parts: list[str] = []
    for rec in negative_categories:
        inv = nfc_text(rec.invoice_no).strip()
        cat_label = nfc_text(rec.category_label).strip()
        orig_summary = nfc_text(rec.original_currency_summary).strip()
        if orig_summary:
            parts.append(f"{inv} {cat_label}（原币合计：{orig_summary}）")
        else:
            rmb_text = canonical_decimal_str(rec.rmb_total) or "0"
            parts.append(f"{inv} {cat_label}（人民币合计：{rmb_text}）")
    return "；".join(parts) if parts else "无"


def _format_duplicate_overlaps(
    duplicate_overlaps: tuple[DuplicateOriginOverlap, ...],
) -> str:
    if not duplicate_overlaps:
        return "无"
    lines: list[str] = []
    for ov in duplicate_overlaps:
        files_text = "、".join(display_rel_path(p) for p in ov.files if p)
        origin_text = nfc_text(ov.origin_doc_label or ov.origin_doc_key).strip()
        invoices_text = "、".join(nfc_text(i).strip() for i in ov.invoices if i) or "无"
        lines.append(f"两份文件：{files_text}；重合原单：{origin_text}；涉及票号：{invoices_text}")
    return "\n".join(lines) if lines else "无"


def _populate_notes_sheet(ws: Worksheet, bundle: WorkbookBundleInput) -> None:
    """Populate the ``说明`` sheet preserving the blank template's fixed header/legend rows."""
    ws["B2"].value = nfc_text(bundle.generated_at).strip()
    ws["B3"].value = nfc_text(bundle.read_scope_text or READ_SCOPE_TEXT).strip()
    ws["B4"].value = nfc_text(bundle.c_export_scope_label).strip()
    for r in (2, 3, 4):
        ws.cell(row=r, column=2).alignment = _NOTES_TEXT_ALIGN

    # Clear placeholder rows from Row 16 downward (Rows 1..15 are fixed structure in template).
    if ws.max_row >= 16:
        ws.delete_rows(16, ws.max_row - 15)

    ordered_notices = sort_notices(bundle.notices)
    row_idx = 16
    if ordered_notices:
        for notice in ordered_notices:
            c_level = ws.cell(row=row_idx, column=1, value=notice.level_label)
            c_msg = ws.cell(row=row_idx, column=2)
            _set_cell_value_no_formula(c_msg, _format_notice_content(notice))
            src_disp = nfc_text(notice.source_display).strip()
            if not src_disp and notice.source_file:
                src_disp = format_source_display(
                    notice.source_file, notice.sheet_name, notice.row_number
                )
            c_src = ws.cell(row=row_idx, column=3)
            _set_cell_value_no_formula(c_src, src_disp or None)
            c_level.alignment = _NOTES_TEXT_ALIGN
            c_msg.alignment = _NOTES_TEXT_ALIGN
            c_src.alignment = _NOTES_TEXT_ALIGN
            row_idx += 1
    else:
        for col_idx, val in ((1, "无"), (2, "无"), (3, None)):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.alignment = _NOTES_TEXT_ALIGN
        row_idx += 1

    # Blank separator row before bottom summary items (matches template & sample).
    for col_idx in (1, 2, 3):
        ws.cell(row=row_idx, column=col_idx, value=None).alignment = _NOTES_TEXT_ALIGN
    row_idx += 1

    bottom_items = (
        ("本次 C 写 0 的票", _format_zero_c_invoices(bundle.zero_c_invoices)),
        ("某类合计为负、写 0 的票", _format_negative_categories(bundle.negative_categories)),
        ("原单在两份明细里都出现", _format_duplicate_overlaps(bundle.duplicate_overlaps)),
    )
    for idx, (label, text) in enumerate(bottom_items):
        c_label = ws.cell(row=row_idx, column=1, value=label)
        c_val = ws.cell(row=row_idx, column=2)
        _set_cell_value_no_formula(c_val, text)
        c_label.alignment = _NOTES_TEXT_ALIGN
        c_val.alignment = _NOTES_TEXT_ALIGN
        if idx < len(bottom_items) - 1:
            ws.cell(row=row_idx, column=3, value=None).alignment = _NOTES_TEXT_ALIGN
        row_idx += 1

    ws.column_dimensions["A"].width = 14.0
    ws.column_dimensions["B"].width = 90.0
    ws.column_dimensions["C"].width = 46.0


def write_cumulative_detail_workbook(bundle: WorkbookBundleInput, output_path: Path) -> Path:
    """Write ``物流费用累计汇总明细.xlsx`` (``累计明细`` + ``说明``)."""
    wb = openpyxl.load_workbook(_template_path(CUMULATIVE_DETAIL_FILENAME))
    ws_detail = wb[SHEET_CUMULATIVE_DETAIL]
    ws_notes = wb[SHEET_NOTES]

    if ws_detail.max_row > 1:
        ws_detail.delete_rows(2, ws_detail.max_row - 1)

    extra_columns = _resolve_extra_columns(bundle)
    _configure_detail_headers_and_columns(ws_detail, extra_columns, len(bundle.detail_rows))
    extra_col_index = {col_name: 23 + idx for idx, col_name in enumerate(extra_columns)}

    for excel_row, detail_row in enumerate(bundle.detail_rows, start=2):
        _write_detail_row(ws_detail, excel_row, detail_row, extra_col_index)

    _populate_notes_sheet(ws_notes, bundle)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    wb.close()
    return output_path


def write_original_currency_workbook(bundle: WorkbookBundleInput, output_path: Path) -> Path:
    """Write ``物流费用原币底表.xlsx`` (single sheet ``物流费用（原币）``)."""
    wb = openpyxl.load_workbook(_template_path(ORIGINAL_CURRENCY_FILENAME))
    ws = wb[SHEET_ORIGINAL_CURRENCY]

    # Ensure template headers match exact specification.
    for col_idx, header in enumerate(ORIGINAL_CURRENCY_COLUMNS, start=1):
        ws.cell(row=1, column=col_idx, value=header)
    ws.row_dimensions[1].height = 45.0
    ws.freeze_panes = "A2"

    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)

    for excel_row, orig_row in enumerate(bundle.original_currency_rows, start=2):
        c_inv = ws.cell(row=excel_row, column=1)
        _set_cell_value_no_formula(c_inv, orig_row.invoice_no)

        c_curr = ws.cell(row=excel_row, column=2)
        _set_cell_value_no_formula(c_curr, orig_row.currency)

        for offset, cat_key in enumerate(CATEGORY_KEYS):
            raw_amt = orig_row.category_amounts.get(cat_key, Decimal("0"))
            num = to_excel_number(raw_amt)
            cell = ws.cell(row=excel_row, column=3 + offset, value=0 if num is None else num)
            cell.number_format = NUMBER_FMT_MONEY

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    wb.close()
    return output_path


def _to_c_excel_amount(value: Decimal | int | float | None, *, invoice_no: str, category_key: str) -> int | float:
    """Convert RMB amount to 下游汇总系统-safe Excel scalar: whole yuan -> Python int, cents -> float."""
    parsed = parse_decimal(value)
    dec = round_fen(parsed if parsed is not None else Decimal("0"))
    if dec < 0:
        raise ValueError(
            f"C_物流费用表不允许负数金额: invoice={invoice_no!r}, category={category_key!r}, amount={dec}"
        )
    num = to_excel_number(dec)
    if num is None:
        return 0
    if isinstance(num, float) and num.is_integer():
        return int(num)
    return num


def write_c_workbook(bundle: WorkbookBundleInput, output_path: Path) -> Path:
    """Write ``C_物流费用表.xlsx`` complying with all 下游汇总系统 v2.2 parser hard rules."""
    wb = openpyxl.load_workbook(_template_path(C_WORKBOOK_FILENAME))

    # 下游汇总系统 hard rule: strictly one visible sheet named '物流费用表', zero hidden sheets.
    for sheet_name in list(wb.sheetnames):
        if sheet_name != SHEET_C_TABLE:
            del wb[sheet_name]
    if wb.sheetnames != [SHEET_C_TABLE]:
        raise ValueError(f"C workbook template must contain only {SHEET_C_TABLE!r}")

    ws = wb[SHEET_C_TABLE]
    ws.sheet_state = "visible"

    for col_idx, header in enumerate(C_COLUMNS, start=1):
        ws.cell(row=1, column=col_idx, value=header)
    if ws.max_column > len(C_COLUMNS):
        ws.delete_cols(len(C_COLUMNS) + 1, ws.max_column - len(C_COLUMNS))
    ws.row_dimensions[1].height = 22.0
    ws.freeze_panes = "A2"
    if ws.views.sheetView:
        ws.views.sheetView[0].showGridLines = False

    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)

    seen_invoices: set[str] = set()
    total_rows = len(bundle.c_rows)
    for idx, c_row in enumerate(bundle.c_rows):
        invoice_no = nfc_text(c_row.invoice_no).strip()
        if not invoice_no:
            raise ValueError("C_物流费用表存在空发票号行")
        if invoice_no in seen_invoices:
            raise ValueError(f"C_物流费用表存在重复发票号: {invoice_no!r}")
        seen_invoices.add(invoice_no)

        excel_row = 2 + idx
        ws.row_dimensions[excel_row].height = 14.0
        row_fill = _C_ZEBRA_FILL if (idx % 2 == 1) else _C_PLAIN_FILL
        row_border = _C_LAST_ROW_BORDER if (idx == total_rows - 1) else _C_NO_BORDER

        c_inv = ws.cell(row=excel_row, column=1)
        _set_cell_value_no_formula(c_inv, invoice_no)
        c_inv.font = _C_DATA_FONT
        c_inv.fill = row_fill
        c_inv.border = row_border
        c_inv.alignment = _C_INVOICE_ALIGN
        c_inv.number_format = NUMBER_FMT_TEXT

        for offset, cat_key in enumerate(CATEGORY_KEYS):
            raw_amt = c_row.category_amounts_rmb.get(cat_key, Decimal("0"))
            excel_amt = _to_c_excel_amount(raw_amt, invoice_no=invoice_no, category_key=cat_key)
            cell = ws.cell(row=excel_row, column=2 + offset, value=excel_amt)
            cell.font = _C_DATA_FONT
            cell.fill = row_fill
            cell.border = row_border
            cell.alignment = _C_AMOUNT_ALIGN
            cell.number_format = NUMBER_FMT_C_MONEY

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    wb.close()
    return output_path


def write_all_workbooks(bundle: WorkbookBundleInput, output_dir: Path) -> tuple[Path, Path, Path]:
    """Write all three summary workbooks directly into ``output_dir``."""
    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    cumulative_path = write_cumulative_detail_workbook(
        bundle, out_dir / CUMULATIVE_DETAIL_FILENAME
    )
    original_path = write_original_currency_workbook(
        bundle, out_dir / ORIGINAL_CURRENCY_FILENAME
    )
    c_path = write_c_workbook(bundle, out_dir / C_WORKBOOK_FILENAME)
    return cumulative_path, original_path, c_path
