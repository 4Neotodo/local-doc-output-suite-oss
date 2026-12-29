"""受控交换表与身份确认表按唯一声明列名直接读取；历史任意布局交给语义识别。输出保留原始观察与公式。"""
from __future__ import annotations
import hashlib
import os
import re
import uuid
from .source_date import business_day
from decimal import Decimal
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter
from local_doc_output.phase_b.table_headers import index_table_headers
from local_doc_output.phase_b.workspaces import replace_file
from .business import (HEADERS, FIELDS, V1_HEADERS, V1_FIELDS, OBSERVATION_FIELDS, DISPLAY_FIELDS, NUMERIC,
                       EXTRA_NUMERIC, EXTRA_HEADERS, CONFIRM_HEADERS, CONFIRM_FIELDS, V1_CONFIRM_HEADERS, V1_CONFIRM_FIELDS, text,
                       make_observation, eligibility, stable)

SHEET = "产品包装明细"
CONFIRM_SHEET = "身份确认"
AUDIT_HEADERS = ("观察ID", "记录状态", "来源核验口径", "实际导入文件及SHA256", "原始记录", "问题说明", "其他工厂简称声明及来源", "工厂对应依据", "最后更新日期")
# 程序用来认行和追溯的列，保留但不显示。
HIDDEN_HEADERS = ("来源SHA256", "观察ID", "来源核验口径", "实际导入文件及SHA256", "原始记录")
V1_AUDIT_HEADERS = AUDIT_HEADERS[:6]
V1_SUMMARY_HEADERS = ("客户代码", "工厂代码", "客户产品型号", "完整描述/规格", "包装口径", "每包装装量",
                   "长(cm)", "宽(cm)", "高(cm)", "净重(kg)", "毛重(kg)", "每包装材积(m³)",
                   "每件材积(m³)", "每件毛重(kg)", "观察次数", "使用提示", "观察ID", "原文每包装材积(m³)")
SUMMARY_HEADERS = HEADERS[:6] + V1_SUMMARY_HEADERS[4:]
EXCHANGE_PROTOCOL_MARKERS = frozenset({
    "包装口径", "单品托装数量", "来源文件", "来源SHA256", "来源工作表", "来源行", "来源单据号",
    "格式版本", "交接批次", *EXTRA_HEADERS,
})


def exchange_fields(headers):
    headers = tuple(headers)
    present = {name for name in headers if isinstance(name, str) and name}
    if set(HEADERS).issubset(present):
        return FIELDS
    if set(V1_HEADERS).issubset(present) and "工厂简称" not in present:
        return V1_FIELDS
    return ()


def summary_formulas_for_columns(row, columns):
    def cell(label):
        return f"{get_column_letter(columns[label])}{row}"
    l_col, w_col, h_col = (columns[label] for label in ("长(cm)", "宽(cm)", "高(cm)"))
    direct = cell("原文每包装材积(m³)")
    length, width, height = (cell(label) for label in ("长(cm)", "宽(cm)", "高(cm)"))
    quantity, gross, volume = (cell(label) for label in ("每包装装量", "毛重(kg)", "每包装材积(m³)"))
    if max(l_col, w_col, h_col) - min(l_col, w_col, h_col) == 2 and len({l_col, w_col, h_col}) == 3:
        first = f"{get_column_letter(min(l_col, w_col, h_col))}{row}"
        last = f"{get_column_letter(max(l_col, w_col, h_col))}{row}"
        count_expr = f"COUNT({first}:{last})=3"
    else:
        count_expr = f"COUNT({length},{width},{height})=3"
    return (f'=IF(ISNUMBER({direct}),{direct},IF({count_expr},{length}*{width}*{height}/1000000,""))',
            f'=IF(AND(ISNUMBER({volume}),ISNUMBER({quantity}),{quantity}>0),{volume}/{quantity},"")',
            f'=IF(AND(ISNUMBER({gross}),ISNUMBER({quantity}),{quantity}>0),{gross}/{quantity},"")')


def summary_formulas(row, *, legacy=False):
    headers = V1_SUMMARY_HEADERS if legacy else SUMMARY_HEADERS
    columns = {label: index for index, label in enumerate(headers, 1)}
    return summary_formulas_for_columns(row, columns)


def _open(path, data_only=True):
    return load_workbook(path, read_only=False, data_only=data_only, keep_links=False)


def _save_workbook(book, path):
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    temporary = target.parent / f".{target.name}.{os.getpid()}.{uuid.uuid4().hex[:8]}.tmp"
    try:
        book.save(temporary)
        book.close()
        replace_file(temporary, target)
    except Exception:
        try:
            book.close()
        except Exception:
            pass
        try:
            temporary.unlink(missing_ok=True)
        except OSError:
            pass
        raise


def _last_data_row(sheet, start_row=2):
    last = 0
    for row_index, values in enumerate(sheet.iter_rows(min_row=start_row, values_only=True), start_row):
        if any(value is not None and text(value) != "" for value in values):
            last = row_index
    return last


def _format_header_error(prefix, issues):
    missing = [item.header for item in issues if item.kind == "missing_header"]
    duplicates = [item.header for item in issues if item.kind == "duplicate_header"]
    merged = [f"{item.header}({item.location})" for item in issues if item.kind == "merged_required_field"]
    parts = []
    if missing:
        parts.append(f"缺少必要表头列：{'、'.join(dict.fromkeys(missing))}")
    if duplicates:
        parts.append(f"表头存在重复列名：{'、'.join(dict.fromkeys(duplicates))}")
    if merged:
        parts.append(f"表头或数据区存在合并单元格：{'、'.join(dict.fromkeys(merged))}")
    return f"{prefix}{'；'.join(parts)}"


def index_controlled_sheet(sheet, *, required, allowed_only=None, source="", header_row=1):
    prefix = f"{source} / {sheet.title}：" if source else f"{sheet.title}："
    non_text = [
        get_column_letter(cell.column)
        for cell in sheet[header_row]
        if cell.value is not None and not isinstance(cell.value, str)
    ]
    if non_text:
        raise ValueError(f"{prefix}表头存在非文本列名（列 {', '.join(non_text)}）；请使用规定列名")
    present_unique = tuple(dict.fromkeys(
        cell.value for cell in sheet[header_row] if isinstance(cell.value, str) and cell.value
    ))
    effective_required = tuple(dict.fromkeys((*required, *present_unique)))
    last_row = _last_data_row(sheet, start_row=header_row + 1)
    data_rows = (header_row + 1, last_row) if last_row >= header_row + 1 else None
    header_index = index_table_headers(
        sheet,
        header_row=header_row,
        required=effective_required,
        source=source,
        data_rows=data_rows,
    )
    if header_index.issues:
        raise ValueError(_format_header_error(prefix, header_index.issues))
    if allowed_only is not None:
        unexpected = [name for name in present_unique if name not in allowed_only]
        if unexpected:
            raise ValueError(f"{prefix}表头存在未声明的列名：{'、'.join(unexpected)}；请保留规范列名")
    return header_index


def resolve_exchange_headers(sheet, *, source=""):
    present = {cell.value for cell in sheet[1] if isinstance(cell.value, str) and cell.value}
    if "工厂简称" in present:
        expected_headers, expected_fields, version = HEADERS, FIELDS, "v2"
    else:
        expected_headers, expected_fields, version = V1_HEADERS, V1_FIELDS, "v1"
    header_index = index_controlled_sheet(sheet, required=expected_headers, source=source)
    return header_index, expected_headers, expected_fields, version


def is_exchange(path):
    if path.suffix.lower() != ".xlsx":
        return False
    book = _open(path, False)
    try:
        if SHEET not in book.sheetnames:
            return False
        sheet = book[SHEET]
        present = {cell.value for cell in sheet[1] if isinstance(cell.value, str) and cell.value}
        if not present:
            return False
        return set(V1_HEADERS).issubset(present) or bool(present & EXCHANGE_PROTOCOL_MARKERS)
    finally:
        book.close()


def is_blank_exchange_workbook(path):
    if path.suffix.lower() != ".xlsx":
        return False
    book = _open(path, False)
    try:
        return SHEET in book.sheetnames and not any(
            text(value) for sheet in book.worksheets for row in sheet.values for value in row)
    finally:
        book.close()


def read_exchange(snapshot):
    snapshot_path = Path(snapshot.snapshot_path)
    source_name = getattr(snapshot, "source_name", None) or snapshot_path.name
    source_sha256 = getattr(snapshot, "sha256", None) or hashlib.sha256(snapshot_path.read_bytes()).hexdigest()
    book, formulas = _open(snapshot_path, True), _open(snapshot_path, False)
    observations = []
    try:
        if SHEET not in book.sheetnames:
            raise ValueError(f"{source_name}：缺少“{SHEET}”工作表")
        sheet, raw_sheet = book[SHEET], formulas[SHEET]
        header_index, expected_headers, fields, version = resolve_exchange_headers(raw_sheet, source=source_name)
        columns = header_index.columns
        version_col = columns.get("格式版本")
        extra_columns = {
            name: col for name, col in columns.items()
            if name not in expected_headers and name not in EXTRA_HEADERS and name not in AUDIT_HEADERS and name != "格式版本"
        }
        for row in range(2, raw_sheet.max_row + 1):
            if version_col:
                v_cell = raw_sheet.cell(row, version_col)
                if v_cell.data_type in {"f", "e"}:
                    raise ValueError(f"{raw_sheet.title}第{row}行格式版本不能使用公式或错误值")
                declared = text(v_cell.value)
                if declared and declared != version:
                    raise ValueError(f"{raw_sheet.title}第{row}行格式版本 {declared} 与 {version} 表头不符")
            raw = {key: raw_sheet.cell(row, columns[label]).value for label, key in zip(expected_headers, fields)}
            for key, label in zip(EXTRA_NUMERIC, EXTRA_HEADERS):
                col = columns.get(label)
                if col:
                    raw[key] = raw_sheet.cell(row, col).value
            if not any(value is not None and text(value) != "" for value in raw.values()):
                continue
            values, issues = {}, []
            for label, key in zip(expected_headers, fields):
                col = columns[label]
                cell, orig = sheet.cell(row, col), raw_sheet.cell(row, col)
                if cell.data_type == "e" or (orig.data_type == "f" and cell.value is None):
                    values[key] = None
                    issues.append(f"{label}：公式缺少缓存或单元格错误，已留空")
                else:
                    values[key] = text(cell.value) or None
            for key, label in zip(EXTRA_NUMERIC, EXTRA_HEADERS):
                col = columns.get(label)
                values[key] = None
                if col:
                    cell, orig = sheet.cell(row, col), raw_sheet.cell(row, col)
                    if cell.data_type == "e" or (orig.data_type == "f" and cell.value is None):
                        issues.append(f"{label}：公式缺少缓存或单元格错误，已留空")
                    else:
                        values[key] = text(cell.value) or None
            transport = {"file": source_name, "sha256": source_sha256, "sheet": SHEET, "row": str(row)}
            declared_sha = text(values.get("source_sha256")).lower()
            complete_origin = (re.fullmatch(r"[0-9a-f]{64}", declared_sha)
                               and all(text(values.get(key)) for key in ("source_file", "source_sheet", "source_row")))
            if complete_origin:
                origin = {"file": values["source_file"], "sha256": declared_sha, "sheet": values["source_sheet"],
                          "row": values["source_row"], "document": values["document_number"], "evidence": "交换表声明"}
            else:
                origin = {**transport, "document": values.get("document_number"), "evidence": "输入快照"}
                if any(values.get(key) for key in ("source_file", "source_sha256", "source_sheet", "source_row")):
                    issues.append("原始来源声明不完整；以本次导入文件及行定位，原声明保留")
            raw_values = {key: text(value) or None for key, value in raw.items() if key in fields or raw.get(key) is not None}
            for key in fields:
                raw_values.setdefault(key, None)
            extra_values = {
                name: text(raw_sheet.cell(row, col).value)
                for name, col in extra_columns.items()
                if text(raw_sheet.cell(row, col).value)
            }
            if extra_values:
                raw_values["交换附加字段"] = extra_values
            observation = make_observation(values, origin=origin, transport=transport, raw=raw_values, issues=issues)
            if "最后更新日期" in columns:
                observation["updated_on"] = business_day(sheet.cell(row, columns["最后更新日期"]).value)
            observations.append(observation)
        if not observations:
            raise ValueError(f"{source_name}：{SHEET}表中没有可导入的包装记录，未生成文件")
        return observations
    finally:
        book.close()
        formulas.close()


def read_confirmations(snapshot):
    snapshot_path = Path(snapshot.snapshot_path)
    source_name = getattr(snapshot, "source_name", None) or snapshot_path.name
    source_sha256 = getattr(snapshot, "sha256", None) or hashlib.sha256(snapshot_path.read_bytes()).hexdigest()
    book, formulas = _open(snapshot_path, True), _open(snapshot_path, False)
    try:
        if CONFIRM_SHEET not in book.sheetnames:
            raise ValueError("确认资料必须包含“身份确认”工作表")
        sheet, raw_sheet = book[CONFIRM_SHEET], formulas[CONFIRM_SHEET]
        present = {cell.value for cell in raw_sheet[1] if isinstance(cell.value, str) and cell.value}
        if "工厂简称" in present:
            expected_headers, fields = CONFIRM_HEADERS, CONFIRM_FIELDS
        else:
            expected_headers, fields = V1_CONFIRM_HEADERS, V1_CONFIRM_FIELDS
        allowed = set(expected_headers) | {"当前状态（说明）"}
        header_index = index_controlled_sheet(raw_sheet, required=expected_headers, allowed_only=allowed, source=source_name)
        columns = header_index.columns
        commands = []
        for row in range(2, raw_sheet.max_row + 1):
            cells = [(label, key, sheet.cell(row, columns[label]), raw_sheet.cell(row, columns[label]))
                     for label, key in zip(expected_headers, fields)]
            data = {key: text(cell.value) for _, key, cell, _ in cells}
            if not data["action"]:
                continue
            if any(cell.data_type == "e" or (orig.data_type == "f" and cell.value is None) for _, _, cell, orig in cells):
                raise ValueError(f"{source_name} / {CONFIRM_SHEET} / 第{row}行：确认表含错误单元格或无缓存公式")
            data["confirmation_source"] = {"file": source_name, "sha256": source_sha256,
                                           "sheet": CONFIRM_SHEET, "row": str(row)}
            commands.append(data)
        return commands
    finally:
        book.close()
        formulas.close()


def set_cell(sheet, row, col, value):
    if isinstance(value, Decimal):
        value = float(value)
    cell = sheet.cell(row, col, value)
    if isinstance(value, str):
        cell.data_type = "s"
    return cell


def style(sheet, widths, *, title_row=1, visible_columns=None):
    from math import ceil
    from unicodedata import east_asian_width
    sheet.sheet_view.showGridLines = False
    for row in sheet.iter_rows():
        for cell in row:
            cell.font = Font(name="等线", size=10, color="203947", bold=cell.row == title_row)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if cell.row == title_row:
                cell.fill = PatternFill("solid", fgColor="D8E9ED")
            elif cell.row > title_row and cell.row % 2 == 0:
                cell.fill = PatternFill("solid", fgColor="F2F6F7")
    for col, width in enumerate(widths, 1):
        sheet.column_dimensions[get_column_letter(col)].width = width
    sheet.row_dimensions[title_row].height = 34
    for row in range(title_row + 1, sheet.max_row + 1):
        lines = 1
        for col, width in enumerate(widths[:visible_columns], 1):
            cell = sheet.cell(row, col)
            if not isinstance(cell.value, str) or cell.data_type == "f":
                continue
            count = sum(max(1, ceil(sum(2 if east_asian_width(c) in "WF" else 1 for c in part)
                                         / max(1, width - 2))) for part in cell.value.split("\n"))
            lines = max(lines, count)
        sheet.row_dimensions[row].height = min(409, max(48, lines * 14 + 8))
    sheet.freeze_panes = f"F{title_row + 1}"
    end = f"{get_column_letter(sheet.max_column)}{max(sheet.max_row, title_row)}"
    sheet.auto_filter.ref = f"A{title_row}:{end}"
    sheet.print_title_rows = f"1:{title_row}"
    sheet.print_area = f"A1:{end}"
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A3
    sheet.page_setup.fitToWidth, sheet.page_setup.fitToHeight = 1, 0
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.sheet_view.zoomScale = 80


def _headers(sheet, headers):
    for col, value in enumerate(headers, 1):
        set_cell(sheet, 1, col, value)


def add_observations(book, observations):
    sheet = book.create_sheet(SHEET)
    _headers(sheet, HEADERS + EXTRA_HEADERS + AUDIT_HEADERS)
    for row, observation in enumerate(observations, 2):
        origin, values = observation["origin"], observation["values"]
        data = [values.get(key) for key in OBSERVATION_FIELDS] + [origin.get(key) for key in ("file", "sha256", "sheet", "row", "document")]
        data += [Decimal(values[key]) if values.get(key) else None for key in EXTRA_NUMERIC]
        data += [observation["id"], eligibility(observation), origin["evidence"],
                 stable(observation["transports"]), stable(observation["raw"]), "；".join(observation["issues"]),
                 stable(observation["factory_short_name_claims"]) if observation.get("factory_short_name_claims") else None,
                 stable(observation["factory_reference_sources"]) if observation.get("factory_reference_sources") else None,
                 observation.get("updated_on")]
        for col, value in enumerate(data, 1):
            numeric = col <= len(FIELDS) and FIELDS[col - 1] in NUMERIC
            if numeric and value is not None:
                value = Decimal(value)
            cell = set_cell(sheet, row, col, value)
            if numeric:
                cell.number_format = "0.######"
    style(sheet, [14, 22, 14, 18, 23, 52, 26] + [15] * 12 + [36, 68, 25, 14, 25, 20, 20, 68, 40, 22, 70, 85, 65, 55, 18])
    sheet.freeze_panes = "G2"
    return sheet


def hide_program_columns(sheet):
    for cell in sheet[1]:
        if cell.value in HIDDEN_HEADERS:
            sheet.column_dimensions[cell.column_letter].hidden = True


def add_confirmation_sheet(book, observations=()):
    sheet = book.create_sheet(CONFIRM_SHEET)
    _headers(sheet, CONFIRM_HEADERS + ("当前状态（说明）",))
    for row, item in enumerate(observations, 2):
        values = item["values"]
        data = [item["id"]] + [values.get(key) for key in CONFIRM_FIELDS[1:-1]] + [None, eligibility(item)]
        for col, value in enumerate(data, 1):
            set_cell(sheet, row, col, value)
    rule = DataValidation(type="list", formula1='"补足身份,排除"', allow_blank=True)
    rule.showErrorMessage, rule.error = True, "请选择补足身份或排除；留空表示不作决定。"
    sheet.add_data_validation(rule)
    rule.add("H2:H1048576")
    style(sheet, [68, 16, 25, 16, 18, 25, 58, 20, 60])
    for (cell,) in sheet.iter_rows(min_row=2, max_col=1):
        cell.alignment = Alignment(vertical="top")
    sheet.column_dimensions["A"].width = 10
    keep = DataValidation(type="custom", formula1="TRUE", allow_blank=True)
    keep.showInputMessage, keep.promptTitle, keep.prompt = True, "请勿修改", "程序靠这个编号认行，请不要改动或清空。"
    sheet.add_data_validation(keep)
    keep.add("A2:A1048576")
    return sheet


def add_guide(book):
    sheet = book.create_sheet("使用说明")
    lines = ["使用本表", "适用于尚无工厂箱单时的装柜粗算；尺寸、装量和重量来自历史观察，实际出货仍以本次箱单为准。",
             "同一产品出现多行差异时，请自行选择本次适用包装；不能相加、取平均或默认采用最新值。",
             "空白表示未知。仅有材积或重量时可以参考已知部分；客户、工厂、产品信息或装量不完整的记录不进入参考明细。",
             "混托不纳入客户基础表；导入记录仅说明排除原因，不将整托尺寸、重量套给每个产品。",
             "已保留原始包装记录，并记录实际导入的文件和原表位置。交换表填入的来源信息，请对照原件核对。",
             "新版交换表采用24个受控核心列（含工厂简称），旧版23列表继续兼容；按唯一受支持列名读取，允许调整列顺序，但请勿删除必要列、制造重复列名或在表头及数据区合并单元格。",
             "要补客户、工厂或产品信息时，打开《待确认与导入记录》的“身份确认”表，填好后“处理”一列选“补足身份”，保存后放进“填好的待确认与导入记录”，再重新生成。第一列的编号请勿修改。",
             "核对本次结果后，点击“确认并保存”更新正式基础表；如需查看或恢复历史版本，可使用“结果”页的“历史版本与恢复”或“工作区管理”。",
             "可直接维护当前基础表：修改参考明细中的客户、工厂、产品信息、包装、装量、尺寸和净毛重，或在产品包装明细修改对应输入值。",
             "每包装材积可填写明确数值；每件材积和每件毛重由公式计算。清空输入表示未知，删除行表示停用；原始证据保留。",
             "新增行请填在估算参考明细，填写完整的客户、工厂和产品信息，“观察ID”一栏留空。两张表同一字段若改为不同值，需统一后生成。",
             "保存 Excel 后再次生成，核对结果并确认保存；相同业务记录自动去重，新数值另保留一行，输出恢复规范列序与公式。"]
    for row, value in enumerate(lines, 1):
        set_cell(sheet, row, 1, value)
    style(sheet, [125])
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = None
    return sheet


def write_customer(path, customer, variants, observations):
    book = Workbook()
    sheet = book.active
    sheet.title = "估算参考明细"
    _headers(sheet, SUMMARY_HEADERS)
    for row, entry in enumerate(variants, 2):
        value = entry["values"]
        prefix = "carton" if value["basis"] == "carton" else "pallet"
        data = [value.get(field) for field in DISPLAY_FIELDS] + [value["basis"]]
        data += [Decimal(value[prefix + "_" + key]) if value.get(prefix + "_" + key) else None
                 for key in ("quantity", "length", "width", "height", "net", "gross")]
        data += [None, None, None, len(entry["records"]), entry["status"], "\n".join(item["id"] for item in entry["records"]),
                 Decimal(value[prefix + "_volume"]) if value.get(prefix + "_volume") else None]
        for col, val in enumerate(data, 1):
            set_cell(sheet, row, col, val)
        for col, formula in enumerate(summary_formulas(row), 14):
            sheet.cell(row, col, formula)
        for col in range(8, 17):
            sheet.cell(row, col).number_format = "0.######"
    style(sheet, [12, 20, 12, 18, 20, 52, 22, 12, 10, 10, 10, 12, 12, 15, 15, 15, 10, 34, 68, 22], visible_columns=18)
    sheet.freeze_panes = "G2"
    sheet.column_dimensions["S"].hidden = True
    sheet.column_dimensions["T"].hidden = True
    sheet.print_area = f"A1:R{max(1, sheet.max_row)}"
    for row, entry in enumerate(variants, 2):
        if entry["conflict"]:
            sheet.cell(row, 18).fill = PatternFill("solid", fgColor="FFF0CB")
    hide_program_columns(add_observations(book, observations))
    add_guide(book)
    _save_workbook(book, path)


def write_review(path, observations, confirmation_history, manual_history=()):
    book = Workbook()
    book.remove(book.active)
    add_confirmation_sheet(book, observations)
    hide_program_columns(add_observations(book, observations))
    history = book.create_sheet("确认历史")
    _headers(history, ("观察ID", "确认内容", "确认来源"))
    for row, entry in enumerate(confirmation_history, 2):
        for col, value in enumerate((entry["observation_id"], stable(entry["decision"]), stable(entry["source"])), 1):
            set_cell(history, row, col, value)
    style(history, [68, 100, 100])
    maintenance = book.create_sheet("人工维护历史")
    _headers(maintenance, ("次序", "记录标识", "维护内容与位置"))
    for row, entry in enumerate(manual_history, 2):
        for col, value in enumerate((row - 1, entry["record_key"], stable(entry)), 1):
            set_cell(maintenance, row, col, value)
    style(maintenance, [10, 68, 120])
    history.sheet_state = maintenance.sheet_state = "hidden"
    add_guide(book)
    _save_workbook(book, path)


def write_templates(directory):
    directory = Path(directory)
    directory.mkdir(parents=True, exist_ok=True)
    book = Workbook()
    book.remove(book.active)
    sheet = add_observations(book, ())
    # Export the 24-column v2 exchange contract plus its optional direct volumes.
    first_audit_column = len(HEADERS) + len(EXTRA_HEADERS) + 1
    sheet.delete_cols(first_audit_column, sheet.max_column - first_audit_column + 1)
    sheet.print_area = "A1:Z2"
    sheet.auto_filter.ref = "A1:Z1"
    rule = DataValidation(type="list", formula1='"carton,single_product_pallet"', allow_blank=False)
    sheet.add_data_validation(rule)
    rule.add("G2:G1048576")
    add_guide(book)
    _save_workbook(book, directory / "产品包装明细_导入模板.xlsx")
    book = Workbook()
    book.remove(book.active)
    add_confirmation_sheet(book)
    add_guide(book)
    _save_workbook(book, directory / "身份确认_模板.xlsx")
