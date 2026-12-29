"""Readable cumulative workbook with source labels and honest whole-ticket diffs."""
from __future__ import annotations

import base64
import copy
import io
import json
import re
import textwrap
import uuid
from decimal import Decimal
from pathlib import Path
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.drawing.image import Image
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.units import pixels_to_EMU

from local_doc_output.phase_b.workspaces import replace_file
from .user_messages import change_display
from .fixed_contract import (AUTHOR, FIELD_MARKER, VALUE_MARKER, SHEET_MARKER,
                             TEMPLATE_ID, FIELD_IDS, BY_ID, definitions)


def _save_exact_numbers(book, path):
    # openpyxl formats Decimal through a binary float, which can add tails even
    # to 0.07. Keep numeric cell types and write the already-bound decimal text.
    values = {f"xl/worksheets/sheet{index}.xml": {
        cell.coordinate: format(cell.value, "f") for row in sheet for cell in row
        if isinstance(cell.value, Decimal)} for index, sheet in enumerate(book, 1)}
    stream = io.BytesIO()
    book.save(stream)
    cell_pattern = re.compile(r'(<c\b[^>]*\br="([A-Z]+[1-9][0-9]*)"[^>]*>)(.*?)</c>', re.S)
    destination = Path(path)
    destination.parent.mkdir(parents=True, exist_ok=True)
    temporary = destination.with_name(f".{destination.name}.{uuid.uuid4().hex}.tmp")
    try:
        with ZipFile(stream) as source, ZipFile(temporary, "w") as target:
            for entry in source.infolist():
                payload = source.read(entry.filename)
                exact = values.get(entry.filename, {})
                if exact:
                    written = set()
                    def replace_cell(match):
                        address = match.group(2)
                        if address not in exact:
                            return match.group(0)
                        body, count = re.subn(r"<v>[^<]*</v>", lambda _: "<v>" + exact[address] + "</v>", match.group(3), count=1)
                        if count != 1:
                            raise ValueError("数值输出缺少可核对位置：" + address)
                        written.add(address)
                        return match.group(1) + body + "</c>"
                    payload = cell_pattern.sub(replace_cell, payload.decode("utf-8")).encode("utf-8")
                    if written != set(exact):
                        raise ValueError("数值输出位置不完整，未写入正式结果。")
                target.writestr(entry, payload)
        replace_file(temporary, destination)
    except Exception:
        if temporary.exists():
            temporary.unlink()
        raise


def put_text(cell, value):
    text = "" if value is None else str(value)
    if len(text) > 32767:
        raise ValueError("单元格文字超过 Excel 可完整保存的长度，未截断、未保存正式结果：" + cell.coordinate)
    cell.value = text
    cell.data_type = "s"


def _json(value):
    return json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(",", ":"), allow_nan=False)


def _fields(documents, seed=None):
    return definitions()


def _ordered_columns(documents, columns=None, seed=None):
    return list(FIELD_IDS), definitions()


def _visual_lines(text, width):
    # CJK characters occupy approximately twice the width of Latin characters.
    count = 0
    for line in str(text or "").split("\n"):
        units = "".join("xx" if ord(character) > 255 else character for character in line)
        # Word wrapping leaves unused space at line ends; a character-count
        # quotient underestimates long addresses and amount-in-words blocks.
        count += max(1, len(textwrap.wrap(units, width=max(int(width * .8) - 2, 8),
                                          replace_whitespace=False)))
    return max(1, count)


def style(sheet):
    sheet.freeze_panes = "D2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.row_dimensions[1].height = 44
    for cell in sheet[1]:
        cell.font = Font(name="Microsoft YaHei", bold=True, color="FFFFFF", size=10)
        cell.fill = PatternFill("solid", fgColor="244B64")
        cell.alignment = Alignment(vertical="top", wrap_text=True)
    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            cell.font = Font(name="Microsoft YaHei", size=10)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if cell.row % 2 == 0:
                cell.fill = PatternFill("solid", fgColor="F0F5F7")
    sheet.sheet_view.zoomScale = 85
    # Keep a readable fixed scale and permit horizontal pages.  Fitting an
    # fixed report onto one page can make business values illegible.
    sheet.sheet_properties.pageSetUpPr.fitToPage = False
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A3
    sheet.page_setup.scale = 85
    sheet.page_setup.fitToWidth = 0
    sheet.page_setup.fitToHeight = 0
    sheet.print_title_rows = "1:1"
    sheet.print_title_cols = "A:C"
    sheet.print_options.horizontalCentered = False


def _mark_sheet(sheet, role):
    current = sheet["A1"].comment
    existing = current.text + "\n" if current and current.author == AUTHOR else ""
    sheet["A1"].comment = Comment(existing + SHEET_MARKER + _json({"role": role, "template_id": TEMPLATE_ID}), AUTHOR)


def _images(value):
    images = value.get("images", [])
    if images:
        return images
    if value.get("kind") == "image" and value.get("data"):
        return [{"data": value["data"], "sha256": value.get("image_sha256"),
                 "width": value.get("width"), "height": value.get("height")}]
    return []


def _semantic(value):
    # Only non-visible semantic qualifiers belong in metadata.  Values, format,
    # images and source references are read from the actual imported workbook.
    return {key: copy.deepcopy(value[key]) for key in (
        "pricing_scope", "group_scope", "applicability"
    ) if key in value}


def _write_value(sheet, output_row, column, identity, definition, value, row, source, *, blank_unpopulated=False):
    cell = sheet.cell(output_row, column)
    text = value.get("text", "")
    kind = value.get("kind", "text")
    numeric_as_text = False
    if not blank_unpopulated:
        if kind == "number" and text != "":
            decimal = Decimal(str(text))
            if not decimal.is_finite():
                raise ValueError("无法输出非有限数值：" + str(identity))
            if len(decimal.as_tuple().digits) > 15:
                put_text(cell, text)
                numeric_as_text = True
            else:
                cell.value = decimal
            cell.number_format = value.get("format", "General")
        else:
            put_text(cell, text)
            cell.number_format = value.get("format", "@")
        width = sheet.column_dimensions[get_column_letter(column)].width or 22
        text_height = _visual_lines(text, width) * 18 if text else 0
        image_y = text_height + (6 if text else 2)
        for picture in _images(value):
            image = Image(io.BytesIO(base64.b64decode(picture["data"], validate=True)))
            max_width = max(80, min(300, (width - 2) * 7))
            scale = min(max_width / image.width, 150 / image.height, 1)
            rendered_width, rendered_height = image.width * scale, image.height * scale
            image.width, image.height = rendered_width, rendered_height
            image.anchor = OneCellAnchor(
                _from=AnchorMarker(col=column - 1, colOff=pixels_to_EMU(3), row=output_row - 1,
                                   rowOff=pixels_to_EMU(image_y)),
                ext=XDRPositiveSize2D(pixels_to_EMU(rendered_width), pixels_to_EMU(rendered_height)))
            sheet.add_image(image)
            image_y += rendered_height + 6
        height = max(30, text_height * .75 + 6, image_y * .75 + 4 if _images(value) else 0)
        if not sheet.column_dimensions[get_column_letter(column)].hidden:
            sheet.row_dimensions[output_row].height = max(sheet.row_dimensions[output_row].height or 0, height)
    cell_source = value.get("source", source)
    metadata = {"present": True, "kind": kind, "semantic": _semantic(value), "field": definition}
    # This records an already confirmed relationship. History may check its
    # integrity after sorting; it must never use a hash to infer a new mapping.
    metadata["image_bindings"] = [entry["sha256"] for entry in _images(value)]
    provenance = {key: copy.deepcopy(value[key]) for key in ("sources", "source_literal", "derivation", "identity_label", "unavailable_values") if key in value}
    provenance.update(source=copy.deepcopy(cell_source), row_source=copy.deepcopy(source))
    metadata["provenance"] = provenance
    if isinstance(value.get("prior_provenance"), dict):
        metadata["prior_provenance"] = copy.deepcopy(value["prior_provenance"])
    if numeric_as_text:
        metadata["numeric_as_text"] = True
    if row.get("row_identity") is not None:
        metadata["row_identity"] = row["row_identity"]
    lines = [VALUE_MARKER + _json(metadata), "来源：" + str(cell_source.get("file", source.get("file", ""))),
             "工作表：" + str(cell_source.get("sheet", source.get("sheet", ""))),
             "单元格：" + ",".join(value.get("refs", [])),
             "SHA256：" + str(cell_source.get("sha256", source.get("sha256", "")))]
    for number, item in enumerate(value.get("sources", []), 1):
        lines.append("合并来源 " + str(number) + "：" + str(item.get("file", "")) + " / "
                     + str(item.get("sheet", "")) + " / " + ",".join(item.get("refs", []))
                     + " / SHA256 " + str(item.get("sha256", "")))
    if value.get("derivation") is not None:
        lines.append("派生依据：" + _json(value["derivation"]))
    if value.get("source_literal") is not None:
        lines.append("本字段原文片段：" + value["source_literal"])
    if value.get("prior_provenance"):
        lines.append("历史表附带的来源／派生记录（本次未重新核验原件）：" + _json(value["prior_provenance"]))
    if value.get("unavailable_values"):
        lines.append("未取得结果的部分留空，已读取内容保留（原公式仅作来源记录）：" + _json(value["unavailable_values"]))
    if value.get("format"):
        lines.append("原始格式／单位：" + value["format"])
    if value.get("identity_label"):
        label = value["identity_label"]
        lines.append("原标签：" + label["text"] + "（" + label["source"]["file"] + " / "
                     + label["source"]["sheet"] + "!" + ",".join(label["refs"]) + "）")
    if value.get("pricing_scope"):
        lines.append("共同计价作用范围（只保留一次原值）：" + _json(value["pricing_scope"]))
    if definition.get("scope") == "total":
        lines.append("整单总计，按明细重复展示；禁止逐行累加。")
    # Human-readable provenance first; machine identity remains available on its own line.
    cell.comment = Comment("\n".join(lines[1:] + lines[:1]), AUTHOR)


def _render_documents(sheet, documents, *, columns=None, field_seed=None, role="business"):
    names, definitions = _ordered_columns(documents, columns, field_seed)
    labels = {field_id: BY_ID[field_id]["title"] for field_id in names}
    for column, identity in enumerate(names, 1):
        definition = definitions[identity]
        put_text(sheet.cell(1, column), labels[identity])
        sheet.cell(1, column).comment = Comment(FIELD_MARKER + _json({
            "id": identity, "field": definition, "rendered_label": labels[identity]}), AUTHOR)
        column_info = BY_ID[identity]
        dimension = sheet.column_dimensions[get_column_letter(column)]
        dimension.width = column_info["width"]
        dimension.hidden = column_info["default_hidden"]
    _mark_sheet(sheet, role)
    output_row = 2
    for document in documents:
        for row in document["rows"]:
            row_src = row.get("source", document.get("source", {}))
            for column, identity in enumerate(names, 1):
                definition = document.get("fields", {}).get(identity, definitions[identity])
                if identity in row["values"]:
                    _write_value(sheet, output_row, column, identity, definition, row["values"][identity], row, row_src)
                else:
                    _write_value(
                        sheet,
                        output_row,
                        column,
                        identity,
                        definition,
                        {"text": "", "kind": "text", "refs": []},
                        row,
                        row_src,
                        blank_unpopulated=True,
                    )
            sheet.row_dimensions[output_row].height = max(sheet.row_dimensions[output_row].height or 0, 32)
            output_row += 1
    style(sheet)
    last_visible = max(BY_ID[key]["index"] for key in names if not BY_ID[key]["default_hidden"])
    sheet.print_area = f"A1:{get_column_letter(last_visible)}{max(sheet.max_row, 1)}"


def write_workbook(state, changes, path):
    book = load_workbook(Path(__file__).with_name("templates") / "Invoice明细报表固定模板.xlsx")
    sheet = book.active
    sheet.title = "Invoice明细"
    documents = list(state["documents"].values())
    _render_documents(sheet, documents, columns=state.get("columns", []), field_seed=state.get("fields"))
    diff = book.create_sheet("本次差异")
    diff.append(["Invoice号", "比较方式／位置", "字段", "原值", "新值", "原来源", "新来源", "核对说明"])
    for column in range(1, 9):
        diff.column_dimensions[get_column_letter(column)].width = 36 if column in {4, 5, 6, 7, 8} else 24
    comparison_number = 0
    for output_row, change in enumerate(changes, 2):
        shown = change_display(change)
        reason = shown["reason"]
        if change.get("type") == "whole_ticket":
            comparison_number += 1
            before_sheet = book.create_sheet("修订前-" + str(comparison_number))
            after_sheet = book.create_sheet("修订后-" + str(comparison_number))
            before = change.get("before_document")
            after = change.get("after_document")
            pair = [doc for doc in (before, after) if doc]
            pair_fields = _fields(pair)
            pair_columns = list(pair_fields)
            _render_documents(before_sheet, [before] if before else [], columns=pair_columns, field_seed=pair_fields, role="comparison")
            _render_documents(after_sheet, [after] if after else [], columns=pair_columns, field_seed=pair_fields, role="comparison")
            reason += "；完整前后明细见 " + before_sheet.title + " / " + after_sheet.title + "（包含图片）"
        values = [change.get("invoice_no"), "逐项对照" if change.get("type") == "field" else "整张发票",
                  shown["field"], shown["before"], shown["after"], shown["before_source"], shown["after_source"], reason]
        for column, value in enumerate(values, 1):
            put_text(diff.cell(output_row, column), _json(value) if isinstance(value, (dict, list)) else value)
        diff.row_dimensions[output_row].height = max(36, max(_visual_lines(value, 36) * 12 for value in values))
    if not changes:
        diff.append(["", "", "", "", "", "", "", "本次没有已存票据修订。"])
    style(diff)
    # The eight-column explanation belongs on one horizontal page. Business
    # sheets keep their fixed readable scale and may span horizontal pages.
    diff.sheet_properties.pageSetUpPr.fitToPage = True
    diff.page_setup.fitToWidth = 1
    diff.page_setup.fitToHeight = 0
    diff.page_setup.scale = None
    _mark_sheet(diff, "diff")
    guide = book.create_sheet("阅读说明")
    for text in [
        "Invoice 明细报表",
        "一行对应原 Invoice 的一条明细。发票表头和总计会在每行重复，只供逐张查看，不能按行相加；不同币种不换算、不合计。",
        "几件产品共用一个价格时，金额只写在原表填写的那一行，其他行留空；对应哪些产品看单元格批注。",
        "默认显示 15 栏，其余 56 栏（含包装、运输信息）已填好但隐藏，取消隐藏即可查看。鼠标停在单元格上可以看到来源。",
        "发票有变化时，“本次差异”列出改了什么；不能逐行对照的，看“修订前”“修订后”两页。",
        "请核对后点击“确认并保存”。需要恢复旧版时，在“结果 → 历史版本与恢复”里恢复，或把旧报表放进“历史明细表”文件夹重新处理。",
    ]:
        guide.append([text])
    guide.column_dimensions["A"].width = 110
    guide.print_area = f"A1:A{guide.max_row}"
    guide.sheet_properties.pageSetUpPr.fitToPage = True
    guide.page_setup.paperSize = guide.PAPERSIZE_A4
    guide.page_setup.orientation = "landscape"
    guide.page_setup.fitToWidth = 1
    guide.page_setup.fitToHeight = 0
    for row in guide:
        row[0].alignment = Alignment(wrap_text=True, vertical="top")
        row[0].font = Font(name="Microsoft YaHei", size=11, bold=row[0].row == 1)
        guide.row_dimensions[row[0].row].height = max(30, _visual_lines(row[0].value, 110) * 17)
    _mark_sheet(guide, "guide")
    _save_exact_numbers(book, path)
    book.close()
