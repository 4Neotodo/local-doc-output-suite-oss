"""Read only this package's intact fixed contract directly; other history uses AI.

Comments identify fields, provenance and an already established image relationship.
Actual cells remain the value authority. No keyword or old dynamic-column alias
is used to recognize ordinary history.
"""
from __future__ import annotations

import copy
import hashlib
import json
import re
from collections import defaultdict
from decimal import InvalidOperation
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from local_doc_output.phase_b.table_headers import index_table_headers
from local_doc_output.source_materials import serialize_workbook_to_text_material, workbook_cell_facts
from .business import BUSINESS_CONTRACT, business_value, digest, document_key, normalized_identity
from .extraction import _blank, fact_text, unavailable_values, images_in, open_source, text_material, normalized_number
from .fixed_contract import (AUTHOR, FIELD_MARKER, VALUE_MARKER, SHEET_MARKER, TEMPLATE_ID,
                             COLUMNS, FIELD_IDS, BY_ID, CONTEXTS, definitions)
from .user_messages import grade_issue


class HistoryModelRequired(ValueError):
    pass


class NativeHistoryStructureError(ValueError):
    def __init__(self, message):
        super().__init__(message)
        self.native_history_blocked = True


_TITLE_TO_ID = {column["title"]: column["field_id"] for column in COLUMNS}


def _comment(cell, marker, *, native_strict=False):
    comment = cell.comment
    if comment is None or comment.author != AUTHOR:
        return None
    for line in comment.text.splitlines():
        if line.startswith(marker):
            try:
                value = json.loads(line[len(marker):])
            except (ValueError, TypeError) as exc:
                if native_strict:
                    raise NativeHistoryStructureError("本包历史明细表批注元数据损坏，无法安全核对。") from exc
                raise HistoryModelRequired("历史表字段批注无法核对。") from exc
            return value if isinstance(value, dict) else None
    return None


def column_identity(cell):
    metadata = _comment(cell, FIELD_MARKER)
    return metadata.get("id") if metadata else None


def _field_identity(metadata, field_id):
    field = metadata.get("field")
    expected = BY_ID[field_id]
    return isinstance(field, dict) and all(
        field.get(key) == expected.get(key)
        for key in ("field_id", "scope", "data_type", "value_field", "context_kind"))


def _source_record(value, *, row=False, allow_empty=False):
    if (not isinstance(value, dict)
            or any(not isinstance(value.get(key), str) or not value[key].strip() for key in ("file", "sheet"))
            or not isinstance(value.get("sha256"), str)
            or re.fullmatch(r"[0-9a-fA-F]{64}", value["sha256"]) is None):
        return False
    row_position = type(value.get("row")) is int and value["row"] > 0
    if row:
        return row_position
    refs = value.get("refs", [])
    return (isinstance(refs, list)
            and all(isinstance(ref, str) and re.fullmatch(r"[A-Z]{1,3}[1-9][0-9]*(?::[A-Z]{1,3}[1-9][0-9]*)?", ref)
                    for ref in refs)
            and (bool(refs) or row_position or allow_empty))


def _provenance_record(metadata):
    value = metadata.get("provenance")
    if (not isinstance(value, dict) or not _source_record(value.get("source"), allow_empty=True)
            or not _source_record(value.get("row_source"), row=True)):
        return False
    sources = value.get("sources", [])
    return isinstance(sources, list) and all(_source_record(source) for source in sources)


def _sheet_marker_in(sheet):
    max_scan_row = min(max(sheet.max_row, 1), 10)
    for row in sheet.iter_rows(min_row=1, max_row=max_scan_row):
        for cell in row:
            marker = _comment(cell, SHEET_MARKER)
            if marker is not None:
                return marker
    return None


def _has_current_native_markers(book):
    for sheet in book:
        marker = _sheet_marker_in(sheet)
        if marker and marker.get("template_id") == TEMPLATE_ID and marker.get("role") == "business":
            return True
        max_scan_row = min(max(sheet.max_row, 1), 10)
        for row in sheet.iter_rows(min_row=1, max_row=max_scan_row):
            for cell in row:
                comment = cell.comment
                if comment and comment.author == AUTHOR and (
                        FIELD_MARKER in comment.text or VALUE_MARKER in comment.text):
                    return True
    return False


def _locate_header_row(sheet):
    max_scan_row = min(max(sheet.max_row, 1), 10)
    for row_idx in range(1, max_scan_row + 1):
        row_cells = list(sheet[row_idx])
        if any(_comment(cell, FIELD_MARKER, native_strict=True) is not None for cell in row_cells):
            return row_idx
    for row_idx in range(1, max_scan_row + 1):
        known = sum(1 for cell in sheet[row_idx] if isinstance(cell.value, str) and cell.value in _TITLE_TO_ID)
        if known >= 2:
            return row_idx
    raise NativeHistoryStructureError(f"本包历史明细表（{sheet.title}）未找到有效表头行，已阻断读取。")


def _business_sheet_and_columns(book, source_name):
    if not _has_current_native_markers(book):
        raise HistoryModelRequired("历史工作簿不具备当前固定模板身份，需要识别其实际业务字段。")
    business_sheets = []
    for sheet in book:
        marker = _sheet_marker_in(sheet)
        if marker is not None:
            if marker.get("template_id") != TEMPLATE_ID:
                raise HistoryModelRequired("历史工作簿不具备当前固定模板身份，需要识别其实际业务字段。")
            role = marker.get("role")
            if role == "business":
                business_sheets.append(sheet)
            elif role not in {"comparison", "diff", "guide"}:
                raise NativeHistoryStructureError(f"本包历史明细表（{source_name} · {sheet.title}）工作表角色无效。")
        else:
            max_scan_row = min(max(sheet.max_row, 1), 10)
            if any(cell.comment and cell.comment.author == AUTHOR and FIELD_MARKER in cell.comment.text
                   for row in sheet.iter_rows(min_row=1, max_row=max_scan_row) for cell in row):
                business_sheets.append(sheet)
    if len(business_sheets) != 1:
        raise NativeHistoryStructureError(f"本包历史明细表（{source_name}）缺少唯一的业务明细工作表，已阻断读取。")
    sheet = business_sheets[0]
    header_row = _locate_header_row(sheet)

    # 表头上方纯装饰合并接受；表头行或数据区出现任何合并单元格一律明确提示并阻断，严禁回退给模型重猜。
    for merged in sheet.merged_cells.ranges:
        if merged.max_row >= header_row:
            raise NativeHistoryStructureError(
                f"本包历史明细表（{source_name} · {sheet.title}!{merged}）在表头或数据区存在合并单元格，已阻断读取。"
            )

    seen_titles: dict[str, list[int]] = defaultdict(list)
    seen_field_ids: dict[str, list[int]] = defaultdict(list)
    extra_unknown_headers: list[tuple[str, str]] = []
    present_known_titles: list[str] = []

    for cell in sheet[header_row]:
        raw_title = cell.value
        title = raw_title if isinstance(raw_title, str) else ("" if raw_title is None else str(raw_title))
        metadata = _comment(cell, FIELD_MARKER, native_strict=True)
        if metadata is not None:
            meta_id = metadata.get("id")
            if meta_id not in BY_ID or not _field_identity(metadata, meta_id):
                raise NativeHistoryStructureError(
                    f"本包历史明细表（{source_name} · {sheet.title}!{cell.coordinate}）字段标识批注损坏或不一致，已阻断读取。"
                )
            expected_title = BY_ID[meta_id]["title"]
            if title != expected_title:
                raise NativeHistoryStructureError(
                    f"本包历史明细表（{source_name} · {sheet.title}!{cell.coordinate}）未声明或已改名的表头列："
                    f"{title or '空白'}（原字段为“{expected_title}”），已阻断读取。"
                )
            seen_field_ids[meta_id].append(cell.column)
        if title:
            seen_titles[title].append(cell.column)
            if title in _TITLE_TO_ID:
                if title not in present_known_titles:
                    present_known_titles.append(title)
            else:
                extra_unknown_headers.append((title, cell.coordinate))
        elif any(sheet.cell(r, cell.column).value not in (None, "")
                 for r in range(header_row + 1, sheet.max_row + 1)):
            raise NativeHistoryStructureError(
                f"本包历史明细表（{source_name} · {sheet.title}!第{get_column_letter(cell.column)}列）存在无表头的数据列，已阻断读取。"
            )

    for title, cols in seen_titles.items():
        if len(cols) > 1:
            letters = "、".join(get_column_letter(c) for c in cols)
            raise NativeHistoryStructureError(
                f"本包历史明细表（{source_name} · {sheet.title}）存在重复列名：{title}（第 {letters} 列），已阻断读取。"
            )
    for fid, cols in seen_field_ids.items():
        if len(cols) > 1:
            letters = "、".join(get_column_letter(c) for c in cols)
            raise NativeHistoryStructureError(
                f"本包历史明细表（{source_name} · {sheet.title}）存在重复字段标识：{BY_ID[fid]['title']}（第 {letters} 列），已阻断读取。"
            )

    core_title = BY_ID["invoice_no"]["title"]
    required_titles = tuple(dict.fromkeys([core_title, *present_known_titles]))
    data_bounds = (header_row + 1, max(sheet.max_row, header_row + 1))
    header_index = index_table_headers(
        sheet,
        header_row=header_row,
        required=required_titles,
        source=source_name,
        data_rows=data_bounds,
    )
    for issue in header_index.issues:
        if issue.kind == "missing_header":
            raise NativeHistoryStructureError(
                f"本包历史明细表（{source_name} · {sheet.title}）缺少必需的编号列：{issue.header}，已阻断读取。"
            )
        if issue.kind == "duplicate_header":
            raise NativeHistoryStructureError(
                f"本包历史明细表（{source_name} · {sheet.title}）存在重复列名：{issue.header}，已阻断读取。"
            )
        if issue.kind == "merged_required_field":
            raise NativeHistoryStructureError(
                f"本包历史明细表（{source_name} · {sheet.title}!{issue.location}）在关键区域存在合并单元格：{issue.header}，已阻断读取。"
            )

    col_map = {_TITLE_TO_ID[title]: col_idx for title, col_idx in header_index.columns.items() if title in _TITLE_TO_ID}
    if "invoice_no" not in col_map:
        raise NativeHistoryStructureError(
            f"本包历史明细表（{source_name} · {sheet.title}）缺少必需的编号列：{core_title}，已阻断读取。"
        )
    missing_field_ids = [fid for fid in FIELD_IDS if fid not in col_map]
    return sheet, header_row, col_map, missing_field_ids, extra_unknown_headers


def _cell_value(sheet, row, column, facts, field_id):
    cell = sheet.cell(row, column)
    fact = facts.get((sheet.title, cell.coordinate))
    metadata = _comment(cell, VALUE_MARKER) or {}
    text = "" if fact is None else str(fact_text(fact))
    numeric = fact is not None and fact.value_type in {"INTEGER", "DECIMAL", "NUMBER"}
    if not numeric and metadata.get("numeric_as_text") is True and text:
        try:
            normalized_number(text)
            numeric = True
        except (InvalidOperation, ValueError):
            pass
    value = {"text": normalized_number(text) if numeric else text,
             "kind": "number" if numeric else "text", "format": cell.number_format, "refs": [cell.coordinate]}
    if cell.value is not None and not metadata:
        raise HistoryModelRequired("历史表新增或移动的内容缺少当前字段记录，需要重新识别。")
    if metadata and (metadata.get("present") is not True
                     or not _field_identity(metadata, field_id)):
        raise HistoryModelRequired("历史值与固定字段记录不一致，需要重新识别。")
    if metadata and not _provenance_record(metadata):
        raise HistoryModelRequired("历史值缺少完整来源记录，需要按实际历史表重新识别。")
    semantic = metadata.get("semantic", {})
    if not isinstance(semantic, dict):
        raise HistoryModelRequired("历史字段的上下文记录无效。")
    if "contexts" in semantic or "context_targets" in semantic:
        raise HistoryModelRequired("旧共享单位或币种记录不能直接当作当前独立字段。")
    for key in ("pricing_scope", "group_scope", "applicability"):
        if key in semantic:
            value[key] = copy.deepcopy(semantic[key])
    provenance = metadata.get("prior_provenance") or metadata.get("provenance")
    if isinstance(provenance, dict):
        value["prior_provenance"] = copy.deepcopy(provenance)
    missing = unavailable_values(sheet, facts, [cell.coordinate])
    if missing:
        value["unavailable_values"] = missing
    return value, metadata


def _read_book(book, facts, source):
    sheet, header_row, col_map, missing_field_ids, extra_unknown_headers = _business_sheet_and_columns(
        book, source["file"]
    )
    inventory = images_in(book)
    pictures = defaultdict(list)
    images_col_letter = get_column_letter(col_map["images"]) if "images" in col_map else None
    for picture in inventory[sheet.title]:
        if (images_col_letter is None or picture["column"] != images_col_letter
                or not header_row + 1 <= picture["first_row"] <= sheet.max_row):
            raise HistoryModelRequired("历史图片已离开其已确认的图片列单元格，需要重新识别。")
        pictures[picture["first_row"]].append(picture)
    documents = {}
    mapped_indices = tuple(col_map.values())
    for number in range(header_row + 1, sheet.max_row + 1):
        has_values = any((sheet.title, sheet.cell(number, index).coordinate) in facts
                         for index in mapped_indices)
        if not has_values and number not in pictures:
            continue
        values, metadata = {}, {}
        for key in FIELD_IDS:
            if key in col_map:
                values[key], metadata[key] = _cell_value(sheet, number, col_map[key], facts, key)
            else:
                values[key] = _blank()
                metadata[key] = {}
        entries = sorted(pictures[number], key=lambda entry: (entry["anchor"]["row_offset"], entry["anchor"]["column_offset"]))
        if "images" in col_map:
            expected = metadata["images"].get("image_bindings", [])
            if expected != [entry["sha256"] for entry in entries]:
                raise HistoryModelRequired("历史图片与已确认的行记录不符，可能文字重排而浮图未移动；需要核对实际图像。")
            if entries:
                values["images"]["images"] = entries
        invoice_no = values["invoice_no"]["text"].strip()
        seller = values["seller_name"]["text"].strip()
        if not invoice_no:
            raise NativeHistoryStructureError(
                f"历史明细未能确认 Invoice 号（{source['file']} · {sheet.title} 第{number}行），本次未更新报表。"
            )
        row_source = dict(source, sheet=sheet.title, row=number, source_kind="historical_detail")
        for value in values.values():
            value["source"] = dict(row_source, refs=value["refs"])
        key = document_key(seller, invoice_no)
        document = documents.setdefault(key, {"key": key, "identity": {"seller": seller, "invoice_no": invoice_no},
            "business_contract": BUSINESS_CONTRACT, "fields": definitions(), "rows": [], "warnings": [], "issues": [],
            "source": row_source})
        row = {"values": values, "source": row_source}
        row_ids = {item["row_identity"] for item in metadata.values() if item.get("row_identity")}
        if len(row_ids) == 1:
            row["row_identity"] = next(iter(row_ids))
        document["rows"].append(row)
        for key_id, value in values.items():
            if value.get("unavailable_values"):
                document["issues"].append(grade_issue({
                    "field": key_id, "title": "历史字段没有可读取的公式结果",
                    "problem": "“" + BY_ID[key_id]["title"] + "”没有有效公式缓存，已保留空白。",
                    "effect": "其他可读取内容按原表保留。", "action": "可对照原表查看，不填0、不重算。",
                    "level": "important", "category": "recognition", "kind": "missing", "blocking": False,
                    "locations": [{"file": source["file"], "sheet": sheet.title,
                                   "cell_range": value["refs"][0], "relation": "evidence"}]},
                    formula_unavailable=True))
        for column in CONTEXTS:
            target, context_id = column["value_field"], column["field_id"]
            if context_id not in col_map:
                continue
            if values[target]["text"] and not values[context_id]["text"]:
                document["issues"].append(grade_issue({
                    "field": context_id, "title": "历史字段的币种或单位未确认",
                    "problem": "历史表“" + BY_ID[target]["title"] + "”有值，但“" + column["title"] + "”为空。",
                    "effect": "原值保留，对应币种或单位留空，不从其他字段推填。",
                    "action": "可对照历史表查看，无需为通过检查而补填原单。",
                    "level": "general", "category": "recognition", "kind": "missing", "blocking": False,
                    "locations": [{"file": source["file"], "sheet": sheet.title,
                                   "cell_range": values[context_id]["refs"][0], "relation": "evidence"}]}))
    if not documents:
        raise NativeHistoryStructureError(f"本包历史明细表（{source['file']} · {sheet.title}）没有可读取的实际明细行，已阻断读取。")
    header_ref = f"A{header_row}"
    for document in documents.values():
        for missing_id in missing_field_ids:
            col_title = BY_ID[missing_id]["title"]
            document["issues"].append(grade_issue({
                "field": missing_id,
                "title": f"历史明细表缺少“{col_title}”列",
                "problem": f"本包历史明细表未包含固定规格列“{col_title}”，该列已保留空白。",
                "effect": "输出报表恢复完整 71 列规范结构，缺失列留空，不猜填。",
                "action": "如无需补录可直接核对后保存；如需补齐该列，请在历史明细表补回对应列后重新导入。",
                "level": "general", "category": "supplement", "kind": "missing", "blocking": False,
                "locations": [{"file": source["file"], "sheet": sheet.title, "cell_range": header_ref, "relation": "context"}],
            }))
        for extra_title, extra_coord in extra_unknown_headers:
            document["issues"].append(grade_issue({
                "field": "",
                "title": f"发现模板外字段“{extra_title}”",
                "problem": f"发现固定模板未包含的字段“{extra_title}”，该字段未输出。",
                "effect": "报表的栏是固定的；原文件里的内容没有改动。",
                "action": "可对照原历史明细表查看该列内容。",
                "level": "general", "category": "supplement", "kind": "info", "blocking": False,
                "locations": [{"file": source["file"], "sheet": sheet.title, "cell_range": extra_coord, "relation": "evidence"}],
            }, unknown_template_field=True))
    # Actual blank seller cells stay blank. Within this one declared historical
    # business sheet, a unique known seller can identify their ticket without
    # making up values for those cells or inventing separate versions.
    for blank_key, blank in list(documents.items()):
        if blank["identity"]["seller"]:
            continue
        matching = [doc for doc in documents.values() if doc["identity"]["seller"]
                    and normalized_identity(doc["identity"]["invoice_no"]) == normalized_identity(blank["identity"]["invoice_no"])]
        if len(matching) > 1:
            raise HistoryModelRequired("历史同号记录有多个卖方，空卖方行的归属需要重新识别。")
        if matching:
            target = matching[0]
            target["rows"] = sorted([*target["rows"], *blank["rows"]], key=lambda row: row["source"]["row"])
            target["issues"].extend(blank["issues"])
            del documents[blank_key]
    for document in documents.values():
        document["business_hash"] = digest(business_value(document))
    return list(documents.values())


def history_requires_model(snapshot):
    book = open_source(snapshot)
    try:
        try:
            _read_book(book, workbook_cell_facts(text_material(snapshot)),
                       {"file": snapshot.source_name, "sha256": snapshot.sha256})
        except NativeHistoryStructureError:
            return False
        except (ValueError, TypeError, KeyError):
            return True
        return False
    finally:
        book.close()


def read_history(snapshot):
    book = open_source(snapshot)
    try:
        return _read_book(book, workbook_cell_facts(text_material(snapshot)),
                          {"file": snapshot.source_name, "sha256": snapshot.sha256})
    finally:
        book.close()


def read_history_workbook(path):
    path = Path(path)
    book = load_workbook(path, data_only=False, keep_links=False)
    try:
        return _read_book(book, workbook_cell_facts(serialize_workbook_to_text_material(path)),
                          {"file": path.name, "sha256": hashlib.sha256(path.read_bytes()).hexdigest()})
    finally:
        book.close()
