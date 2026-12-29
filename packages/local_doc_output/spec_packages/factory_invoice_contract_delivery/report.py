"""S7 检查报告输出：生成《制作检查报告.xlsx》（零模型调用）。

严格对照开发方案第 5.2 节与 P2/P7 呈现约定：
- 四个工作表：`总览`、`待处理事项`、`取值来源`、`说明`（无内容时不建此表）；
- 严禁出现“草稿”“降草稿”“降级”“置信”“阶段”“通过”“合格”等字样；
- 总览状态仅使用 `"可直接转发"` 或 `"转发前先处理 N 项"`；
- 取值来源“核对情况”仅使用 `"已核对原件"` / `"看图识别"` / `"程序计算"`（及对应的缺失/冲突/待核对说明）。
"""
from __future__ import annotations

import re
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Mapping, Sequence

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .candidate import assert_valid_candidate, plain_place
from .notice_adapter import (
    build_batch_overview_sentence,
    format_sources_summary,
    merge_candidate_notices,
    sanitize_business_text,
    summarize_batch_notices,
)
from .workbooks import (
    WorkbookRenderRecord,
    estimate_row_height,
    format_chinese_date,
    resolve_group_filename,
)

REPORT_FILENAME = "制作检查报告.xlsx"

_FONT_NAME = "宋体"
_THIN_SIDE = Side(style="thin", color="555555")
_BORDER = Border(left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_THIN_SIDE)
_HEADER_FILL = PatternFill("solid", fgColor="E8EEEE")
_SECTION_FILL = PatternFill("solid", fgColor="F2F4F7")
_IMPORTANT_FILL = PatternFill("solid", fgColor="FDE9E7")
_GENERAL_FILL = PatternFill("solid", fgColor="FFF7DF")


def _set_cell(
    ws: Any,
    row: int,
    col: int,
    value: Any,
    *,
    bold: bool = False,
    font_size: int = 10,
    font_color: str = "000000",
    horizontal: str = "left",
    vertical: str = "center",
    wrap_text: bool = True,
    border: Border | None = None,
    fill: PatternFill | None = None,
    number_format: str | None = None,
) -> Any:
    cell = ws.cell(row=row, column=col)
    cell.value = value
    if isinstance(value, str):
        cell.data_type = "s"
    cell.font = Font(name=_FONT_NAME, size=font_size, bold=bold, color=font_color)
    cell.alignment = Alignment(horizontal=horizontal, vertical=vertical, wrap_text=wrap_text)
    if border is not None:
        cell.border = border
    if fill is not None:
        cell.fill = fill
    if number_format is not None:
        cell.number_format = number_format
    return cell


def _field_val(field_obj: Any) -> Any:
    if not isinstance(field_obj, Mapping):
        return None
    if field_obj.get("state") in ("缺失", "冲突"):
        return None
    val = field_obj.get("value")
    if val is None or (isinstance(val, str) and not val.strip()):
        return None
    return val


def _to_decimal(val: Any) -> Decimal | None:
    if val is None or isinstance(val, bool):
        return None
    try:
        dec = Decimal(str(val).strip())
    except InvalidOperation:
        return None
    return dec if dec.is_finite() else None


def _format_qty_summary(totals: Mapping[str, Any]) -> str:
    parts: list[str] = []
    for item in totals.get("quantity_by_unit") or ():
        if not isinstance(item, Mapping):
            continue
        unit = str(item.get("unit") or "").strip()
        qty = item.get("quantity")
        if qty is None or not unit:
            continue
        dec = _to_decimal(qty)
        if dec is not None:
            qtxt = str(int(dec)) if dec == dec.to_integral_value() else format(dec.normalize(), "f").rstrip("0").rstrip(".")
        else:
            qtxt = str(qty)
        parts.append(f"{qtxt} {unit}")
    return "；".join(parts)


def _check_status_label(field_obj: Any) -> str:
    """将字段内部状态转为面向用户的核对情况，绝不输出禁用词“通过”。"""
    if not isinstance(field_obj, Mapping):
        return "缺失（已留空）"
    state = str(field_obj.get("state") or "")
    source = str(field_obj.get("source") or "")
    evidences = field_obj.get("evidence") or ()
    readbacks = [str(ev.get("readback") or "") for ev in evidences if isinstance(ev, Mapping)]

    if state == "缺失":
        return "缺失（已留空）"
    if state == "冲突":
        return "存在冲突（待核对）"
    if "不符" in readbacks:
        return "核对不符（待核对）"
    if "看图识别" in readbacks:
        return "看图识别"
    if source == "程序计算":
        return "程序计算（待核对）" if state == "待复核" else "程序计算"
    return "已核对原件（待核对）" if state == "待复核" else "已核对原件"


def _format_field_evidence_sources(field_obj: Any) -> tuple[str, str]:
    if not isinstance(field_obj, Mapping):
        return "", ""
    locs: list[str] = []
    originals: list[str] = []
    for ev in field_obj.get("evidence") or ():
        if not isinstance(ev, Mapping):
            continue
        src = str(ev.get("source_name") or "").strip()
        loc = str(ev.get("location") or "").strip()
        orig = str(ev.get("original_text") or "").strip()
        combined = f"{src} · {plain_place(loc)}".strip(" ·")
        if combined and combined not in locs:
            locs.append(combined)
        if orig and orig not in originals:
            originals.append(orig)
    return "；".join(locs), "；".join(originals)


def _resolve_group_filenames(
    candidate: Mapping[str, Any],
    render_records: Sequence[WorkbookRenderRecord] | None,
) -> dict[str, str]:
    by_group_id: dict[str, str] = {}
    if render_records:
        for rec in render_records:
            by_group_id[rec.group_id] = rec.output_filename
    used: set[str] = set(n.casefold() for n in by_group_id.values())
    mapping: dict[str, str] = {}
    for idx, grp in enumerate(candidate.get("groups") or ()):
        gid = str(grp.get("group_id") or f"group_{idx}")
        if gid in by_group_id:
            mapping[gid] = by_group_id[gid]
        else:
            mapping[gid] = resolve_group_filename(grp, used_names=used)
    return mapping


def _build_overview_sheet(
    ws: Any,
    candidate: Mapping[str, Any],
    merged_notices: Sequence[Mapping[str, Any]],
    filename_map: Mapping[str, str],
) -> None:
    col_widths = {
        "A": 34.0,
        "B": 14.0,
        "C": 26.0,
        "D": 26.0,
        "E": 10.0,
        "F": 18.0,
        "G": 16.0,
        "H": 14.0,
        "I": 14.0,
        "J": 20.0,
        "K": 20.0,
    }
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width

    batch_summary = summarize_batch_notices(candidate, merged_notices, filename_map=filename_map)
    summary_sentence = build_batch_overview_sentence(candidate, merged_notices, filename_map=filename_map)
    ws.merge_cells("A1:K1")
    _set_cell(
        ws,
        1,
        1,
        summary_sentence,
        bold=True,
        font_size=12,
        horizontal="left",
        fill=_SECTION_FILL,
        border=_BORDER,
    )
    for c in range(2, 12):
        ws.cell(1, c).border = _BORDER
        ws.cell(1, c).fill = _SECTION_FILL
    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 8

    headers = (
        "文件名",
        "合同号",
        "工厂",
        "需方",
        "明细行数",
        "数量合计",
        "金额合计",
        "签订日期",
        "交货期",
        "状态",
        "待处理事项数（重要／一般）",
    )
    header_row = 3
    for col_idx, heading in enumerate(headers, start=1):
        _set_cell(ws, header_row, col_idx, heading, bold=True, horizontal="center", border=_BORDER, fill=_HEADER_FILL)
    ws.row_dimensions[header_row].height = 32

    cur_row = header_row + 1
    groups = list(candidate.get("groups") or ())
    for idx, grp in enumerate(groups):
        gid = str(grp.get("group_id") or f"group_{idx}")
        fc = batch_summary.file_counts[gid]
        actual_name = fc.output_filename
        imp_cnt = fc.important_count
        gen_cnt = fc.general_count
        status_text = fc.status_label

        contract_val = _field_val(grp.get("contract_no")) or ""
        supplier = grp.get("supplier") or {}
        factory_text = _field_val(supplier.get("name")) or str(supplier.get("short_name") or "")
        buyer_text = _field_val((grp.get("buyer") or {}).get("name")) or ""
        lines = list(grp.get("lines") or ())
        totals = grp.get("totals") or {}
        qty_text = _format_qty_summary(totals)

        nature = totals.get("nature")
        if nature == "完整":
            amt_val: Any = _to_decimal(_field_val(totals.get("amount_total")))
            amt_fmt: str | None = "#,##0.00"
            amt_horiz = "right"
        elif nature == "只有组级总额":
            shared_amt = (totals.get("shared_group_amount") or {}).get("amount")
            amt_val = f"未分项（组级总额 {shared_amt}）" if shared_amt is not None else "未分项（待补）"
            amt_fmt = None
            amt_horiz = "center"
        else:
            amt_val = "部分待补"
            amt_fmt = None
            amt_horiz = "center"

        signing_text = format_chinese_date(_field_val(grp.get("signing_date"))) or ""
        delivery_text = format_chinese_date(_field_val(grp.get("delivery_date"))) or ""

        row_values = (
            (actual_name, "left", None),
            (str(contract_val), "center", None),
            (str(factory_text), "left", None),
            (str(buyer_text), "left", None),
            (len(lines), "center", "0"),
            (qty_text, "center", None),
            (amt_val, amt_horiz, amt_fmt),
            (signing_text, "center", None),
            (delivery_text, "center", None),
            (status_text, "center", None),
            (f"重要 {imp_cnt} / 一般 {gen_cnt}", "center", None),
        )
        for col_idx, (val, horiz, num_fmt) in enumerate(row_values, start=1):
            fill = _IMPORTANT_FILL if (col_idx == 10 and not fc.can_forward_directly) else None
            _set_cell(ws, cur_row, col_idx, val, horizontal=horiz, border=_BORDER, fill=fill, number_format=num_fmt)
        ws.row_dimensions[cur_row].height = estimate_row_height([
            (actual_name, col_widths["A"]),
            (str(factory_text), col_widths["C"]),
            (str(buyer_text), col_widths["D"]),
            (qty_text, col_widths["F"]),
        ], min_height=24.0)
        cur_row += 1

    # 末尾段落一：未生成行及原因
    cur_row += 1
    ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=11)
    _set_cell(ws, cur_row, 1, "未生成行及原因", bold=True, fill=_SECTION_FILL, border=_BORDER)
    for c in range(2, 12):
        ws.cell(cur_row, c).border = _BORDER
        ws.cell(cur_row, c).fill = _SECTION_FILL
    ws.row_dimensions[cur_row].height = 24
    cur_row += 1

    unassigned = list(candidate.get("unassigned") or ())
    if unassigned:
        u_headers = ("来源文件", "工作表", "行号", "单元格", "合同号", "工厂", "品名")
        for col_idx, heading in enumerate(u_headers, start=1):
            _set_cell(ws, cur_row, col_idx, heading, bold=True, horizontal="center", border=_BORDER, fill=_HEADER_FILL)
        ws.merge_cells(start_row=cur_row, start_column=8, end_row=cur_row, end_column=11)
        _set_cell(ws, cur_row, 8, "未生成原因", bold=True, horizontal="center", border=_BORDER, fill=_HEADER_FILL)
        for c in range(9, 12):
            ws.cell(cur_row, c).border = _BORDER
            ws.cell(cur_row, c).fill = _HEADER_FILL
        ws.row_dimensions[cur_row].height = 24
        cur_row += 1
        reason_width = col_widths["H"] + col_widths["I"] + col_widths["J"] + col_widths["K"]
        for item in unassigned:
            reason = sanitize_business_text(str(item.get("reason") or ""))
            vals = (
                str(item.get("source_name") or ""),
                str(item.get("sheet") or ""),
                int(item["row"]) if item.get("row") is not None else "",
                str(item.get("cell") or ""),
                str(item.get("contract_no") or ""),
                str(item.get("factory") or ""),
                str(item.get("product_name") or ""),
            )
            for col_idx, val in enumerate(vals, start=1):
                _set_cell(ws, cur_row, col_idx, val, horizontal="center" if col_idx in (3, 4) else "left", border=_BORDER)
            ws.merge_cells(start_row=cur_row, start_column=8, end_row=cur_row, end_column=11)
            _set_cell(ws, cur_row, 8, reason, horizontal="left", border=_BORDER)
            for c in range(9, 12):
                ws.cell(cur_row, c).border = _BORDER
            ws.row_dimensions[cur_row].height = estimate_row_height([
                (str(vals[0]), col_widths["A"]),
                (str(vals[5]), col_widths["F"]),
                (reason, reason_width),
            ], min_height=24.0)
            cur_row += 1
    else:
        batch = candidate.get("batch") or {}
        empty_msg = (
            "本次未选中任何标有大写 Y 的行。"
            if int(batch.get("selected_row_count") or 0) == 0
            else "本次选中的行全部已生成对应文件。"
        )
        ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=11)
        _set_cell(ws, cur_row, 1, empty_msg, horizontal="left", border=_BORDER)
        for c in range(2, 12):
            ws.cell(cur_row, c).border = _BORDER
        ws.row_dimensions[cur_row].height = 24
        cur_row += 1

    # 末尾段落二：清 Y 提醒与全部已处理行位置（P7）
    cur_row += 1
    ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=11)
    _set_cell(
        ws,
        cur_row,
        1,
        "本次已处理的行，请在开票记录表里清掉 Y，以免下次重复生成",
        bold=True,
        font_color="805A00",
        fill=_GENERAL_FILL,
        border=_BORDER,
    )
    for c in range(2, 12):
        ws.cell(cur_row, c).border = _BORDER
        ws.cell(cur_row, c).fill = _GENERAL_FILL
    ws.row_dimensions[cur_row].height = 26
    cur_row += 1

    batch = candidate.get("batch") or {}
    selected_locs = list(batch.get("selected_row_locations") or ())
    selected_by_key = {
        (str(loc.get("source_name") or ""), str(loc.get("sheet") or ""), int(loc.get("row") or 0)): loc
        for loc in selected_locs
        if isinstance(loc, Mapping)
    }

    processed_rows: list[tuple[str, str, int, str, str]] = []
    seen_processed: set[tuple[str, str, int]] = set()
    for grp in groups:
        cno = str(_field_val(grp.get("contract_no")) or "")
        for line in grp.get("lines") or ():
            for lr in line.get("ledger_rows") or ():
                if not isinstance(lr, Mapping):
                    continue
                key = (str(lr.get("source_name") or ""), str(lr.get("sheet") or ""), int(lr.get("row") or 0))
                if key in seen_processed:
                    continue
                seen_processed.add(key)
                sel = selected_by_key.get(key) or {}
                cell_ref = str(sel.get("cell") or f"第{key[2]}行")
                processed_rows.append((key[0], key[1], key[2], cell_ref, cno or str(sel.get("contract_no_hint") or "")))

    if processed_rows:
        y_headers = ("来源文件", "工作表", "行号", "待处理栏格位", "对应合同号")
        for col_idx, heading in enumerate(y_headers, start=1):
            _set_cell(ws, cur_row, col_idx, heading, bold=True, horizontal="center", border=_BORDER, fill=_HEADER_FILL)
        ws.row_dimensions[cur_row].height = 24
        cur_row += 1
        for src_name, sheet_name, row_num, cell_ref, cno in processed_rows:
            for col_idx, val in enumerate((src_name, sheet_name, row_num, cell_ref, cno), start=1):
                _set_cell(ws, cur_row, col_idx, val, horizontal="center" if col_idx in (3, 4) else "left", border=_BORDER)
            ws.row_dimensions[cur_row].height = 22
            cur_row += 1
    else:
        ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=5)
        _set_cell(ws, cur_row, 1, "本次没有已生成文件对应的 Y 行需要清理。", horizontal="left", border=_BORDER)
        for c in range(2, 6):
            ws.cell(cur_row, c).border = _BORDER
        ws.row_dimensions[cur_row].height = 22
        cur_row += 1

    # 若存在已标 Y 但未生成文件的行，明确提示暂勿清 Y
    pending_unprocessed = [
        loc for key, loc in selected_by_key.items() if key not in seen_processed
    ]
    if pending_unprocessed:
        locs_text = "、".join(
            f"{loc.get('source_name')} · {plain_place(str(loc.get('sheet')) + '!' + str(loc.get('cell')))}"
            for loc in pending_unprocessed
        )
        ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=11)
        _set_cell(
            ws,
            cur_row,
            1,
            f"下列选中行本次未生成文件，补齐材料重跑前请勿清 Y：{locs_text}",
            horizontal="left",
            border=_BORDER,
        )
        for c in range(2, 12):
            ws.cell(cur_row, c).border = _BORDER
        ws.row_dimensions[cur_row].height = estimate_row_height([(locs_text, 180.0)], min_height=24.0)

    ws.freeze_panes = "A4"


def _build_pending_sheet(
    ws: Any,
    merged_notices: Sequence[Mapping[str, Any]],
    filename_map: Mapping[str, str],
    candidate: Mapping[str, Any],
) -> None:
    col_widths = {"A": 10.0, "B": 32.0, "C": 38.0, "D": 36.0, "E": 44.0, "F": 36.0}
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width

    headers = ("级别", "影响的文件", "问题", "文件里现在是什么", "你可以怎么做", "原件位置")
    for col_idx, heading in enumerate(headers, start=1):
        _set_cell(ws, 1, col_idx, heading, bold=True, horizontal="center", border=_BORDER, fill=_HEADER_FILL)
    ws.row_dimensions[1].height = 26

    # 若候选中有重名去重映射，映射原输出文件名到实际文件名
    orig_to_actual: dict[str, str] = {}
    for idx, grp in enumerate(candidate.get("groups") or ()):
        gid = str(grp.get("group_id") or f"group_{idx}")
        orig = str(grp.get("output_filename") or "")
        actual = filename_map.get(gid) or orig
        if orig:
            orig_to_actual[orig] = actual

    cur_row = 2
    for item in merged_notices:
        level = item.get("level")
        if level not in ("important", "general"):
            continue
        level_label = "重要" if level == "important" else "一般"
        files = [orig_to_actual.get(f, f) for f in (item.get("affected_files") or ())]
        files_text = "、".join(files) if files else "未生成文件 / 整批处理"
        title = str(item.get("title") or "")
        msg = str(item.get("message") or "")
        problem_text = f"{title}：{msg}" if msg and msg != title else title
        effect_text = str(item.get("effect") or "")
        action_text = str(item.get("action") or "")
        sources_text = format_sources_summary(item.get("sources") or ())

        fill = _IMPORTANT_FILL if level == "important" else _GENERAL_FILL
        _set_cell(ws, cur_row, 1, level_label, bold=True, horizontal="center", border=_BORDER, fill=fill)
        _set_cell(ws, cur_row, 2, files_text, horizontal="left", border=_BORDER)
        _set_cell(ws, cur_row, 3, problem_text, horizontal="left", border=_BORDER)
        _set_cell(ws, cur_row, 4, effect_text, horizontal="left", border=_BORDER)
        _set_cell(ws, cur_row, 5, action_text, horizontal="left", border=_BORDER)
        _set_cell(ws, cur_row, 6, sources_text, horizontal="left", border=_BORDER)

        ws.row_dimensions[cur_row].height = estimate_row_height([
            (files_text, col_widths["B"]),
            (problem_text, col_widths["C"]),
            (effect_text, col_widths["D"]),
            (action_text, col_widths["E"]),
            (sources_text, col_widths["F"]),
        ], min_height=24.0)
        cur_row += 1

    if cur_row == 2:
        ws.merge_cells("A2:F2")
        _set_cell(ws, 2, 1, "本次没有待处理事项。", horizontal="left", border=_BORDER)
        for c in range(2, 7):
            ws.cell(2, c).border = _BORDER
        ws.row_dimensions[2].height = 24

    ws.freeze_panes = "A2"


def _plain_position(pos: str) -> str:
    """输出位置：``购销合同!F4 / 送货单!G6（合同号）`` 逐个换成行列说法，字段名放在最前。"""
    m = re.match(r"^(.*[!列].*)（([^（）]+)）$", pos)
    if not m:
        return pos
    places = [plain_place(part) for part in re.split(r" / |；", m.group(1))]
    return f"{m.group(2)}（{'；'.join(places)}）"


def _iter_group_output_fields(
    grp: Mapping[str, Any],
    filename: str,
    rec: WorkbookRenderRecord | None,
) -> list[tuple[str, str, Mapping[str, Any]]]:
    lines = list(grp.get("lines") or ())
    c_first = rec.contract_first_line_row if rec else 11
    c_tot = rec.contract_totals_row if rec else (11 + len(lines))
    c_cap = rec.contract_capital_row if rec else (c_tot + 1)
    d_first = rec.delivery_first_line_row if rec else 6
    d_tot = rec.delivery_totals_row if rec else (6 + len(lines))

    if not lines:
        contract_no_pos = "购销合同!F4（合同号）"
    else:
        d_last = rec.delivery_last_line_row if rec else (d_first + len(lines) - 1)
        d_remark_ref = f"G{d_first}" if d_last == d_first else f"G{d_first}:G{d_last}"
        contract_no_pos = f"购销合同!F4 / 送货单!{d_remark_ref}（合同号）"

    entries: list[tuple[str, str, Mapping[str, Any]]] = [
        (filename, contract_no_pos, grp.get("contract_no") or {}),
        (filename, "购销合同!B4 / 送货单!A2（供方名称）", (grp.get("supplier") or {}).get("name") or {}),
        (filename, "购销合同!B5（供方地址）", (grp.get("supplier") or {}).get("address") or {}),
        (filename, "购销合同!B6 / 送货单!C4（需方名称）", (grp.get("buyer") or {}).get("name") or {}),
        (filename, "购销合同!B7（需方地址）", (grp.get("buyer") or {}).get("address") or {}),
        (filename, "购销合同!F5（签订地点）", grp.get("signing_place") or {}),
        (filename, "日期计算基准（申报日期）", grp.get("declaration_date") or {}),
        (filename, "购销合同!F6（签订日期）", grp.get("signing_date") or {}),
        (filename, "‘购销合同’表 G 列；送货单!F4（交货期）", grp.get("delivery_date") or {}),
    ]

    for idx, line in enumerate(lines, start=1):
        r1 = c_first + idx - 1
        r2 = d_first + idx - 1
        entries.extend([
            (filename, f"购销合同!A{r1} / 送货单!B{r2}（第{idx}行品名）", line.get("product_name") or {}),
            (filename, f"购销合同!B{r1} / 送货单!C{r2}（第{idx}行规格型号）", line.get("specification") or {}),
            (filename, f"购销合同!C{r1} / 送货单!D{r2}（第{idx}行单位）", line.get("unit") or {}),
            (filename, f"购销合同!D{r1} / 送货单!E{r2}（第{idx}行数量）", line.get("quantity") or {}),
            (filename, f"购销合同!E{r1}（第{idx}行单价）", line.get("unit_price") or {}),
            (filename, f"购销合同!F{r1} / 送货单!F{r2}（第{idx}行金额）", line.get("amount") or {}),
        ])

    totals = grp.get("totals") or {}
    entries.extend([
        (filename, f"购销合同!F{c_tot} / 送货单!F{d_tot}（金额合计）", totals.get("amount_total") or {}),
        (filename, f"购销合同!B{c_cap}（人民币大写）", totals.get("amount_capital") or {}),
    ])

    origin = grp.get("origin_check") or {}
    entries.extend([
        (filename, "货源地核对（工厂开票信息表货源地）", origin.get("master_origin") or {}),
        (filename, "货源地核对（报关单境内货源地）", origin.get("declaration_origin") or {}),
    ])
    return [(name, _plain_position(pos), fobj) for name, pos, fobj in entries]


def _build_provenance_sheet(
    ws: Any,
    candidate: Mapping[str, Any],
    filename_map: Mapping[str, str],
    render_records: Sequence[WorkbookRenderRecord] | None,
) -> None:
    col_widths = {"A": 32.0, "B": 36.0, "C": 22.0, "D": 36.0, "E": 28.0, "F": 20.0}
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width

    headers = ("文件", "输出位置", "值", "来源资料与位置", "原文", "核对情况")
    for col_idx, heading in enumerate(headers, start=1):
        _set_cell(ws, 1, col_idx, heading, bold=True, horizontal="center", border=_BORDER, fill=_HEADER_FILL)
    ws.row_dimensions[1].height = 26

    rec_by_gid = {rec.group_id: rec for rec in (render_records or ())}
    cur_row = 2
    for idx, grp in enumerate(candidate.get("groups") or ()):
        gid = str(grp.get("group_id") or f"group_{idx}")
        fname = filename_map.get(gid) or str(grp.get("output_filename") or "")
        rec = rec_by_gid.get(gid)
        for out_file, out_pos, fobj in _iter_group_output_fields(grp, fname, rec):
            raw_val = _field_val(fobj)
            val_text = "" if raw_val is None else str(raw_val)
            src_text, orig_text = _format_field_evidence_sources(fobj)
            status_text = _check_status_label(fobj)

            _set_cell(ws, cur_row, 1, out_file, border=_BORDER)
            _set_cell(ws, cur_row, 2, out_pos, border=_BORDER)
            _set_cell(ws, cur_row, 3, val_text, border=_BORDER)
            _set_cell(ws, cur_row, 4, src_text, border=_BORDER)
            _set_cell(ws, cur_row, 5, orig_text, border=_BORDER)
            _set_cell(ws, cur_row, 6, status_text, horizontal="center", border=_BORDER)

            ws.row_dimensions[cur_row].height = estimate_row_height([
                (out_file, col_widths["A"]),
                (out_pos, col_widths["B"]),
                (val_text, col_widths["C"]),
                (src_text, col_widths["D"]),
                (orig_text, col_widths["E"]),
            ], min_height=22.0)
            cur_row += 1

    ws.freeze_panes = "A2"


def _collect_explanation_rows(
    candidate: Mapping[str, Any],
    merged_notices: Sequence[Mapping[str, Any]],
    filename_map: Mapping[str, str],
    extra_notes: Sequence[Mapping[str, str]] | None,
    *,
    render_records: Sequence[WorkbookRenderRecord] | None = None,
) -> list[tuple[str, str, str, str]]:
    rows: list[tuple[str, str, str, str]] = []
    seen: set[tuple[str, str, str, str]] = set()
    seen_alloc_details: set[tuple[str, str]] = set()

    def _add(kind_label: str, files_text: str, detail: str, source_text: str) -> None:
        cleaned_detail = sanitize_business_text(detail)
        if not cleaned_detail:
            return
        if kind_label == "共享金额分摊明细":
            alloc_key = (files_text, cleaned_detail)
            if alloc_key in seen_alloc_details:
                return
            seen_alloc_details.add(alloc_key)
        entry = (kind_label, files_text, cleaned_detail, source_text)
        if entry not in seen:
            seen.add(entry)
            rows.append(entry)

    # 1. level == "explanation" 的识别说明（及需折叠展开的一般提示明细）
    for item in merged_notices:
        if item.get("level") == "explanation":
            files = "、".join(item.get("affected_files") or ()) or "整批处理"
            detail = "；".join(p for p in (item.get("title"), item.get("message"), item.get("effect")) if p)
            _add("识别说明", files, detail, format_sources_summary(item.get("sources") or ()))

    # 2. 组内字段附带 notes 与“型号按原文恢复了换行”等正常识别记录（与取值来源共用实际渲染行号）
    rec_by_gid = {rec.group_id: rec for rec in (render_records or ())}
    for idx, grp in enumerate(candidate.get("groups") or ()):
        gid = str(grp.get("group_id") or f"group_{idx}")
        fname = filename_map.get(gid) or str(grp.get("output_filename") or "")
        rec = rec_by_gid.get(gid)

        for line in grp.get("lines") or ():
            spec_obj = line.get("specification") or {}
            spec_val = _field_val(spec_obj)
            if isinstance(spec_val, str) and "\n" in spec_val:
                evidences = spec_obj.get("evidence") or ()
                orig_joined = " ".join(str(ev.get("original_text") or "") for ev in evidences if isinstance(ev, Mapping))
                if "\n" not in orig_joined:
                    src_text, _ = _format_field_evidence_sources(spec_obj)
                    _add(
                        "正常排版说明",
                        fname,
                        f"第{line.get('line_index')}行规格型号按原文视觉结构恢复了换行展示，未拆分为多条业务行。",
                        src_text,
                    )

        for _out_file, out_pos, fobj in _iter_group_output_fields(grp, fname, rec):
            for note_text in fobj.get("notes") or ():
                cleaned_note = str(note_text).strip()
                if not cleaned_note:
                    continue
                src_text, _ = _format_field_evidence_sources(fobj)
                if cleaned_note.startswith("共享金额分摊明细（") or cleaned_note.startswith("共享金额分摊明细"):
                    _add("共享金额分摊明细", fname, cleaned_note, src_text)
                else:
                    _add("字段补充说明", fname, f"{out_pos}：{cleaned_note}", src_text)

    # 3. 外部显式传入的说明项
    for item in extra_notes or ():
        _add(
            str(item.get("category") or "说明"),
            str(item.get("files") or "整批处理"),
            str(item.get("detail") or ""),
            str(item.get("source") or ""),
        )

    return rows


def _build_explanation_sheet(ws: Any, rows: Sequence[tuple[str, str, str, str]]) -> None:
    col_widths = {"A": 16.0, "B": 32.0, "C": 62.0, "D": 38.0}
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width

    headers = ("说明类别", "影响的文件", "说明内容", "来源位置")
    for col_idx, heading in enumerate(headers, start=1):
        _set_cell(ws, 1, col_idx, heading, bold=True, horizontal="center", border=_BORDER, fill=_HEADER_FILL)
    ws.row_dimensions[1].height = 26

    for cur_row, (kind_label, files_text, detail, source_text) in enumerate(rows, start=2):
        _set_cell(ws, cur_row, 1, kind_label, horizontal="center", border=_BORDER)
        _set_cell(ws, cur_row, 2, files_text, border=_BORDER)
        _set_cell(ws, cur_row, 3, detail, border=_BORDER)
        _set_cell(ws, cur_row, 4, source_text, border=_BORDER)
        ws.row_dimensions[cur_row].height = estimate_row_height([
            (files_text, col_widths["B"]),
            (detail, col_widths["C"]),
            (source_text, col_widths["D"]),
        ], min_height=22.0)

    ws.freeze_panes = "A2"


def write_check_report(
    candidate: Mapping[str, Any],
    output_path: Path,
    *,
    render_records: Sequence[WorkbookRenderRecord] | None = None,
    explanation_notes: Sequence[Mapping[str, str]] | None = None,
    validate: bool = True,
) -> Path:
    """生成《制作检查报告.xlsx》；无说明内容时不建立“说明”工作表。"""
    if validate:
        assert_valid_candidate(candidate)

    merged_notices = merge_candidate_notices(candidate)
    filename_map = _resolve_group_filenames(candidate, render_records)

    wb = Workbook()
    ws_overview = wb.active
    ws_overview.title = "总览"
    _build_overview_sheet(ws_overview, candidate, merged_notices, filename_map)

    ws_pending = wb.create_sheet("待处理事项")
    _build_pending_sheet(ws_pending, merged_notices, filename_map, candidate)

    ws_provenance = wb.create_sheet("取值来源")
    _build_provenance_sheet(ws_provenance, candidate, filename_map, render_records)

    explanation_rows = _collect_explanation_rows(
        candidate,
        merged_notices,
        filename_map,
        explanation_notes,
        render_records=render_records,
    )
    if explanation_rows:
        ws_explanation = wb.create_sheet("说明")
        _build_explanation_sheet(ws_explanation, explanation_rows)

    for ws in wb.worksheets:
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    wb.close()
    return output_path


__all__ = [
    "REPORT_FILENAME",
    "write_check_report",
]
