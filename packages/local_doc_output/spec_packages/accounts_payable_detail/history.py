"""历史布局只识别位置；比较值从原格读取，原簿复制由 workbook 负责。"""
from __future__ import annotations

import copy
import json
from pathlib import Path
import re

from openpyxl import load_workbook
from openpyxl.utils.cell import column_index_from_string, coordinate_to_tuple, get_column_letter
from openpyxl.worksheet.cell_range import CellRange

from local_doc_output.ai_structuring import AITextRequest, StructuredResultError, structure_business_input
from local_doc_output.extraction.reask import is_cancel
from local_doc_output.source_materials import AITextMaterial, serialize_workbook_to_text_material

from .business import FIELDS, HEADERS, PayableUserError, amount, currency, norm, split_amount_currency, stage, text, tokens
from .pipeline import invoke_stage


# These are schema aliases, not source-layout or sample-dependent rules.
ALIASES = {
    "收款账户列": "收款账户", "收款户名列": "收款户名", "转账金额列": "转账金额",
    "备注列": "备注", "收款银行列": "收款银行", "收款银行支行列": "收款银行支行", "币种": "币别",
    "订单号": "销售订单号", "邮件": "邮件标题",
}
FIELD_BY_HEADER = dict(zip(HEADERS, FIELDS))
HEADER_BY_FIELD = {**dict(zip(FIELDS, HEADERS)), "payment_stage": "付款阶段", "shipment": "发货批次", "business_voucher": "业务凭证"}
EXTRA_FIELDS = ("payment_stage", "shipment", "business_voucher")
MAPPED_FIELDS = FIELDS + EXTRA_FIELDS
_FX_HINT_RE = re.compile(r"(?:USD|EUR|HKD|GBP|JPY|AUD|CAD|SGD|CHF|TWD|美元|美金|港币|港元|欧元|英镑|日元|[$€£])", re.I)


def _canonical(value):
    return FIELD_BY_HEADER.get(ALIASES.get(value, value)) if isinstance(value, str) else None


def _nonempty_rows(sheet):
    return sorted({cell.row for cell in sheet._cells.values() if cell.value is not None and cell.value != ""})


def _ranges(rows):
    result = []
    for row in sorted(set(rows)):
        if result and row == result[-1][1] + 1:
            result[-1][1] = row
        else:
            result.append([row, row])
    return result


def _row_ranges(value, *, last, label):
    if not isinstance(value, list):
        raise PayableUserError(f"历史字段映射的{label}未给出有效行段；原表保留，请重新识别布局")
    result = []
    for entry in value:
        pair = [entry.get("start"), entry.get("end")] if isinstance(entry, dict) else entry
        if (not isinstance(pair, (list, tuple)) or len(pair) != 2
                or any(type(x) is not int for x in pair) or not 1 <= pair[0] <= pair[1] <= last):
            raise PayableUserError(f"历史字段映射的{label}超出原表有效范围；原表保留，请重新识别布局")
        result.append([pair[0], pair[1]])
    return result


def _unique_controlled_mapping(sheet):
    """Only an unambiguous, explicitly labelled schema can skip semantic mapping."""
    candidates = []
    for number in _nonempty_rows(sheet):
        hits = {}
        for cell in sheet[number]:
            field = _canonical(cell.value)
            if field:
                hits.setdefault(field, []).append(cell)
        # Two distinct exact schema names distinguish a controlled table heading
        # from a single business-cell word such as “备注”. Fewer require semantics.
        if len(hits) >= 2:
            candidates.append((number, hits))
    if len(candidates) != 1:
        return None, True
    header, hits = candidates[0]
    columns = {
        field: {"column": cells[0].column, "header_ref": cells[0].coordinate, "quote": text(cells[0].value)}
        for field, cells in hits.items() if len(cells) == 1
    }
    nonempty = [r for r in _nonempty_rows(sheet) if r > header]
    last = max(nonempty, default=header)
    missing_or_empty_curr = "currency" not in columns or any(
        text(sheet.cell(r, columns["currency"]["column"]).value) == ""
        for r in nonempty
    )
    amount_col = columns["amount"]["column"] if "amount" in columns else None
    fx_hint = False
    if missing_or_empty_curr:
        for cell in sheet._cells.values():
            if cell.row > header and cell.value is not None and cell.value != "":
                if cell.column == amount_col and split_amount_currency(cell.value)[1]:
                    continue
                if _FX_HINT_RE.search(text(cell.value)):
                    fx_hint = True
                    break
    complex_layout = fx_hint or any(len(cells) > 1 for cells in hits.values()) or any(
        rng.max_row > header and (rng.max_row > rng.min_row or rng.max_col > rng.min_col)
        for rng in sheet.merged_cells.ranges
    )
    return {
        "header_row": header, "columns": columns,
        "data_ranges": [[header + 1, last]] if last > header else [],
        "excluded_ranges": [], "shared": [], "row_currencies": [], "issues": [],
    }, complex_layout


def _first_sheet_material(path):
    # Reuse the existing original-number/formula-cache serializer. Restrict the
    # material sent for interpretation to the first worksheet, including its name.
    all_text = serialize_workbook_to_text_material(path)
    lines = all_text.content.splitlines()
    start = lines.index("WORKSHEET_BEGIN 1")
    stop = lines.index("WORKSHEET_END 1", start) + 1
    prefix = ["WORKBOOK_SOURCE_BEGIN", "SOURCE_NAME " + json.dumps(path.name, ensure_ascii=False), "WORKSHEET_COUNT 1"]
    return AITextMaterial(path.name, "\n".join(prefix + lines[start:stop] + ["WORKBOOK_SOURCE_END"]))


class HistoryMappingRequest:
    format_retry_hint = "上次返回未通过历史映射JSON合同。请返回完整header_row、columns、data_ranges及有原文引用的共享/排除关系；不填写业务值。"
    def __init__(self, descriptor, *, shared_targets=(), currency_targets=()):
        self.descriptor = descriptor
        self.shared_targets = shared_targets
        self.currency_targets = currency_targets

    def build_ai_request(self, materials):
        if self.shared_targets:
            prompt = (
                "复核历史应付表的转账金额列。前一答复没有说明下列原件锚点，"
                "程序已从有效行段、原合并范围和数值锚点核对它们的物理位置。"
                "仅根据原件读齐每个范围的所有成员及相关原格，包括各自合并的邮件标题、备注和凭证，判断付款覆盖范围。"
                "物理金额锚写在第一格不能证明首行独占；成员订单号只能证明有这些订单。"
                "多笔共用或逐行金额归属不明时，用group_total、owner_row=null，只保留一个原合并金额。"
                "只有原文证明付款只属于一笔且能确定唯一记录时才用single_record，给出owner_row和说明归属的原格引用。"
                "若合并金额范围内并列多个不同的收款账户或收款户名（如公私账备选行）、原件未指明唯一实际收款行时，"
                "必须用group_total、owner_row=null，不得任选一行标为single_record。"
                "例如合并标题写“订单甲和订单乙请款4800元”，用group_total。"
                "若原文明示“4800元仅付订单甲，下一行是订单甲的规格补充，不另请款”，可用single_record归给订单甲所在行。"
                "如果该锚与业务付款金额无关，使用not_related并说明原件依据。"
                "不拆分、不均摊、不抄写业务值。"
                '只返回JSON对象 {"shared":[{"field":"amount","anchor":"锚点","kind":"结论",'
                '"owner_row":null,"refs":[{"cell":"依据格","quote":"原字"}]}]}。'
                "其他布局和已核对关系沿用原结果。\n原件遗漏范围：" + "、".join(self.shared_targets)
            )
        elif self.currency_targets:
            prompt = (
                "复核历史应付表下列数据行的币别。程序检测到这些行存在外币名称、代码或货币符号线索，"
                "请仅根据原表相关原格判断每行的实际币种：无外币标识或标注人民币的返回\"CNY\"；"
                "明确标注美元/美金/USD 及无 HK$/CA$/A$/S$/NT$ 等前缀的单独 $ 返回\"USD\"；"
                "港币/港元/HKD/HK$ 返回\"HKD\"；欧元/EUR/€ 返回\"EUR\"；英镑/GBP/£ 返回\"GBP\"；日元/JPY 返回\"JPY\"。"
                "严禁仅凭境外账户、外资银行名或英文户名而原格未写任何外币标识就推断外币。"
                '只返回JSON对象 {"row_currencies":[{"rows":[行号,行号],"currency":"标准代码",'
                '"refs":[{"cell":"含依据的原格","quote":"原文"}]}]}。\n待核行号：'
                + "、".join(str(r) for r in self.currency_targets)
            )
        else:
            prompt = Path(__file__).with_name("history_mapping_prompt.txt").read_text(encoding="utf-8")
        return AITextRequest(
            prompt + "\n\n" + "\n\n".join(item.content for item in materials),
            images=tuple(image for item in materials for image in item.images),
            reasoning_effort="high", attempt_timeout_seconds=300,
        )

    def parse_ai_response(self, response):
        content = response.content.strip()
        start = content.find("{")
        if start < 0:
            raise ValueError("历史映射未返回JSON对象")
        raw, _ = json.JSONDecoder().raw_decode(content[start:])
        if self.shared_targets:
            if not isinstance(raw, dict) or not isinstance(raw.get("shared"), list):
                raise ValueError("历史共享金额复核缺少shared列表")
            return raw
        if self.currency_targets:
            if not isinstance(raw, dict) or not isinstance(raw.get("row_currencies"), list):
                raise ValueError("历史外币复核缺少row_currencies列表")
            return raw
        if (not isinstance(raw, dict) or type(raw.get("header_row")) is not int
                or not isinstance(raw.get("columns"), dict) or not isinstance(raw.get("data_ranges"), list)):
            raise ValueError("历史映射缺少表头、字段列或有效行段")
        return raw


def _reference_matches(sheet, reference, *, allow_other_sheets=False):
    if not isinstance(reference, dict):
        return False
    # 迁入后的归属证据可能仍在完整保留的源克隆表中；仅显式定位回读，
    # 不把这些辅助sheet作为业务记录输入。表头/排除映射仍只限第一表。
    source_sheet = reference.get("sheet")
    if source_sheet and source_sheet != sheet.title:
        if not allow_other_sheets or source_sheet not in sheet.parent.sheetnames:
            return False
        sheet = sheet.parent[source_sheet]
    coordinate = text(reference.get("cell") or reference.get("header_ref"))
    try:
        row, column = coordinate_to_tuple(coordinate)
    except (TypeError, ValueError):
        return False
    return (1 <= row <= sheet.max_row and 1 <= column <= sheet.max_column
            and "quote" in reference and text(sheet.cell(row, column).value) == text(reference["quote"]))


def _normalize_mapping(raw, sheet, *, fallback=False):
    if not isinstance(raw, dict):
        raise PayableUserError("历史字段映射不是对象；原表保留，请重新识别布局")
    last = max(sheet.max_row, 1)
    header = raw.get("header_row")
    if type(header) is not int or not 0 <= header <= last:
        raise PayableUserError("历史字段映射的表头不在原表有效范围；原表保留，请重新识别布局")
    issues = [text(item) for item in raw.get("issues", []) if text(item)]
    columns = {}
    refs = {}
    for field, binding in (raw.get("columns") or {}).items():
        if field not in MAPPED_FIELDS or binding is None:
            continue
        if isinstance(binding, (str, int)) and not isinstance(binding, bool):
            binding = {"column": binding}
        if not isinstance(binding, dict):
            issues.append(f"{field}的原列位置未能核对，按未知字段保留")
            continue
        column = binding.get("column")
        try:
            if isinstance(column, str):
                column = column_index_from_string(column)
            if type(column) is not int or not 1 <= column <= sheet.max_column or not header:
                raise ValueError
        except (TypeError, ValueError):
            issues.append(f"{field}的原列位置未能核对，按未知字段保留")
            continue
        ref = dict(binding)
        if not ref.get("header_ref"):
            ref["header_ref"] = sheet.cell(header, column).coordinate
        if "quote" not in ref:
            if _canonical(sheet.cell(header, column).value) == field:
                ref["quote"] = text(sheet.cell(header, column).value)
            elif text(sheet.cell(header, column).value) == "" and ref.get("data_refs"):
                ref["quote"] = ""
        try:
            reference_row, reference_column = coordinate_to_tuple(text(ref["header_ref"]))
        except (TypeError, ValueError):
            reference_row, reference_column = 0, 0
        # Header binding proves a physical field location. Interpretation belongs
        # to the model; quote shape and wording outside the source are not rules.
        same_header_column = reference_column == column or any(
            rng.min_row == reference_row and rng.min_col == reference_column
            and rng.min_col <= column <= rng.max_col and rng.max_row <= header
            for rng in sheet.merged_cells.ranges
        )
        if not same_header_column or reference_row > header or not _reference_matches(sheet, ref):
            issues.append(f"{field}的表头引用无法回读，字段映射未完成，无法充分查重")
            continue
        header_quote = text(ref["quote"])
        if header_quote == "":
            data_refs = binding.get("data_refs")
            if (field not in FIELDS or text(sheet.cell(header, column).value) != ""
                    or not isinstance(data_refs, (list, tuple)) or not data_refs):
                issues.append(f"{field}的空白表头缺少同列数据格实证，字段映射未完成，无法充分查重")
                continue
            valid_data_refs = []
            valid = True
            for dref in data_refs:
                if not isinstance(dref, dict) or dref.get("sheet") not in (None, "", sheet.title):
                    valid = False
                    break
                coord = text(dref.get("cell") or dref.get("header_ref"))
                try:
                    drow, dcol = coordinate_to_tuple(coord)
                except (TypeError, ValueError):
                    valid = False
                    break
                if dcol != column or drow <= header or not text(dref.get("quote")) or not _reference_matches(sheet, dref):
                    valid = False
                    break
                valid_data_refs.append({"cell": coord, "quote": text(dref.get("quote"))})
            if not valid or not valid_data_refs:
                issues.append(f"{field}的空白表头数据格实证无法回读，字段映射未完成，无法充分查重")
                continue
            columns[field] = column
            refs[field] = {"column": column, "header_ref": ref["header_ref"], "quote": "", "data_refs": valid_data_refs}
        else:
            columns[field] = column
            refs[field] = {"column": column, "header_ref": ref["header_ref"], "quote": header_quote}
    conflicted = {column for column in columns.values() if list(columns.values()).count(column) > 1}
    for field in list(columns):
        if columns[field] in conflicted:
            issues.append(f"{field}与其他字段指向同一源列，保留原列且暂不用于查重")
            del columns[field]
            del refs[field]

    # When bound column headers all sit above `header` and no vertical merge
    # spans across them into child sub-headers, trailing rows down to `header`
    # are field-filling instructions/notes rather than part of the header.
    ref_rows = []
    for r_info in refs.values():
        if text(r_info.get("quote")) != "":
            try:
                rr, _ = coordinate_to_tuple(text(r_info["header_ref"]))
                if rr >= 1:
                    ref_rows.append(rr)
            except (TypeError, ValueError):
                pass
    trailing_note_rows = []
    if ref_rows and max(ref_rows) < header:
        actual_header = max(ref_rows)
        has_spanning_merge = any(
            rng.min_row <= actual_header < rng.max_row <= header
            for rng in sheet.merged_cells.ranges
        )
        if not has_spanning_merge:
            trailing_note_rows = list(range(actual_header + 1, header + 1))
            header = actual_header
            for field in list(refs):
                r_info = refs[field]
                if text(r_info.get("quote")) == "":
                    col = r_info["column"]
                    if text(sheet.cell(header, col).value) == "":
                        r_info["header_ref"] = sheet.cell(header, col).coordinate
                    else:
                        issues.append(f"{field}的表头引用无法回读，字段映射未完成，无法充分查重")
                        del columns[field]
                        del refs[field]

    ranges = _row_ranges(raw.get("data_ranges", []), last=last, label="有效数据行段")
    raw_range_rows = {r for start, end in ranges for r in range(start, end + 1) if r > header}
    data_rows = set(raw_range_rows)
    exclusions = []
    for exclusion in raw.get("excluded_ranges", []):
        if not isinstance(exclusion, dict):
            issues.append("有未绑定依据的排除行段，已保留原行并标为待核对")
            continue
        bounds = _row_ranges([exclusion], last=last, label="排除行段")[0]
        references = exclusion.get("refs", [])
        if not text(exclusion.get("reason")) or not references or not all(_reference_matches(sheet, ref) for ref in references):
            issues.append(f"第{bounds[0]}–{bounds[1]}行的排除依据未能回读，已保留原行并标为待核对")
            continue
        exclusions.append({"start": bounds[0], "end": bounds[1], "reason": text(exclusion["reason"]), "refs": references})
    excluded_rows = {r for entry in exclusions for r in range(entry["start"], entry["end"] + 1)}
    for r_note in trailing_note_rows:
        if r_note not in excluded_rows and r_note not in raw_range_rows:
            note_cell = next((c for c in sheet[r_note] if text(c.value) != ""), None)
            if note_cell is not None:
                exclusions.append({
                    "start": r_note,
                    "end": r_note,
                    "reason": "表头下填写说明行",
                    "refs": [{"cell": note_cell.coordinate, "quote": text(note_cell.value)}],
                })
                excluded_rows.add(r_note)
    data_rows -= excluded_rows
    nonempty = set(_nonempty_rows(sheet))
    uncovered = {r for r in nonempty if r > header} - data_rows - excluded_rows
    for start, end in _row_ranges(raw.get("unmapped_ranges", []), last=last, label="未决行段"):
        uncovered.update(set(range(start, end + 1)) & nonempty - excluded_rows)
    if uncovered:
        issues.append("部分非空行未获布局归属，原行保留；字段映射未完成，无法充分查重："
                      + "、".join(f"{a}–{b}" for a, b in _ranges(uncovered)))
        data_rows |= uncovered
    incomplete = fallback or raw.get("incomplete") is True
    if incomplete:
        issues.append("字段映射未完成，无法充分查重；已保留原表及可直接核对的唯一标准列，请重新执行布局识别或对照原表核对")
    row_currencies = _valid_row_currencies(raw.get("row_currencies"), sheet, last=last)
    unknown = [field for field in FIELDS if field not in columns]
    normalized = {
        "header_row": header, "columns": refs, "data_ranges": _ranges(data_rows),
        "excluded_ranges": exclusions, "shared": raw["shared"] if isinstance(raw.get("shared"), list) else [],
        "amount_merge_ranges": [],
        "row_currencies": row_currencies,
        "issues": list(dict.fromkeys(issues)), "unmapped_ranges": _ranges(uncovered), "incomplete": incomplete,
    }
    return normalized, columns, data_rows, uncovered, unknown


def _valid_row_currencies(raw_entries, sheet, *, last):
    if not isinstance(raw_entries, list):
        return []
    merged_spans = {}
    for rng in sheet.merged_cells.ranges:
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                merged_spans[(r, c)] = (rng.min_row, rng.max_row)
    valid = []
    for entry in raw_entries:
        if not isinstance(entry, dict):
            continue
        curr = currency(entry.get("currency"))
        if not curr:
            continue
        rows_pair = entry.get("rows")
        if isinstance(rows_pair, (list, tuple)) and len(rows_pair) == 2:
            r0, r1 = rows_pair
        elif type(entry.get("row")) is int:
            r0 = r1 = entry["row"]
        else:
            continue
        if type(r0) is not int or type(r1) is not int or not 1 <= r0 <= r1 <= last:
            continue
        refs = entry.get("refs")
        if not isinstance(refs, (list, tuple)) or not refs:
            continue
        refs_ok = True
        for ref in refs:
            if not isinstance(ref, dict) or ref.get("sheet") not in (None, "", sheet.title):
                refs_ok = False
                break
            coord = text(ref.get("cell") or ref.get("header_ref"))
            try:
                rr, rc = coordinate_to_tuple(coord)
            except (TypeError, ValueError):
                refs_ok = False
                break
            if not _reference_matches(sheet, ref):
                refs_ok = False
                break
            m0, m1 = merged_spans.get((rr, rc), (rr, rr))
            if m1 < r0 or m0 > r1:
                refs_ok = False
                break
        if refs_ok:
            valid.append({"rows": [r0, r1], "currency": curr, "refs": list(refs)})
    return valid


def merged_row_groups(sheet, data_rows):
    """Complete connected merge spans, including blank physical rows."""
    intervals = sorted((rng.min_row, rng.max_row) for rng in sheet.merged_cells.ranges if rng.max_row > rng.min_row)
    connected = []
    for start, end in intervals:
        if connected and start <= connected[-1][1]:
            connected[-1][1] = max(connected[-1][1], end)
        else:
            connected.append([start, end])
    remaining = set(data_rows)
    groups = []
    for start, end in connected:
        span = set(range(start, end + 1))
        if not remaining.isdisjoint(span):
            groups.append(list(range(start, end + 1)))
            remaining.difference_update(span)
    groups.extend([row] for row in remaining)
    return sorted(groups, key=lambda group: group[0])


def _cell_value(sheet, cached, row, column, merged):
    source = sheet.cell(row, column)
    rng = merged.get((row, column)) if isinstance(merged, dict) else next(
        (item for item in merged if item.min_row <= row <= item.max_row and item.min_col <= column <= item.max_col),
        None,
    )
    if rng is not None:
        if rng.min_col != column:
            return None, source.coordinate, f"跨列合并{rng}的锚点不在该字段列，原格保留"
        source = sheet.cell(rng.min_row, rng.min_col)
    if source.data_type == "f":
        value = cached[source.coordinate].value
        return value, source.coordinate, "公式无原始缓存，仅保留公式" if value is None else ""
    return source.value, source.coordinate, ""


def build_shared_group(anchor, range_rows, amount_str, member_rows):
    """构建跨保存持久化及查重使用的共享金额组元数据（仅含可JSON序列化基础类型）。"""
    member_token_sets = []
    all_token_set = set()
    payees, accounts = set(), set()
    currencies, fee_types, payment_headers, stages, shipments = set(), set(), set(), set(), set()
    missing_meta = False
    for row in member_rows:
        toks = tokens(row)
        if toks:
            member_token_sets.append(sorted([k, v] for k, v in toks))
            all_token_set.update(toks)
        p = norm(row.get("payee"))
        if p:
            payees.add(p)
        acc = norm(row.get("account"))
        if acc:
            accounts.add(acc)
        curr = currency(row.get("currency"))
        if curr and "currency" not in row.get("_comparison_unknown", ()):
            currencies.add(curr)
        else:
            missing_meta = True
        ft = norm(row.get("fee_type") or row.get("_fee_type"))
        if ft and "fee_type" not in row.get("_comparison_unknown", ()):
            fee_types.add(ft)
        else:
            missing_meta = True
        ph = norm(row.get("payment_header"))
        if ph:
            payment_headers.add(ph)
        st = stage(row.get("_payment_stage"))
        if st:
            stages.add(st)
        sh = text(row.get("_shipment"))
        if sh:
            shipments.add(sh)
    return {
        "anchor": anchor,
        "rows": [row["_excel_row"] for row in member_rows if type(row.get("_excel_row")) is int],
        "range_rows": list(range_rows),
        "amount": amount_str,
        "member_tokens": member_token_sets,
        "all_tokens": sorted([k, v] for k, v in all_token_set),
        "single_party": len(payees) <= 1 and len(accounts) <= 1,
        "consistent_meta": (
            not missing_meta
            and len(currencies) == 1
            and len(fee_types) == 1
            and len(payment_headers) <= 1
            and len(stages) <= 1
            and len(shipments) <= 1
        ),
    }


def _shared_by_anchor(relations):
    result = {}
    for item in relations:
        if isinstance(item, dict) and item.get("field", "amount") == "amount" and isinstance(item.get("anchor"), str):
            result.setdefault(item["anchor"], item)
    return result


def _shared_review_material(material, header, ranges):
    """仅回送受影响的行和表头，复用原件序列化的数字及公式缓存原字。"""
    prefix, cells = material.content.split("NON_EMPTY_CELLS_BEGIN\n", 1)
    prefix = prefix.split("MERGED_RANGES_BEGIN\n", 1)[0]
    blocks = []
    for block in cells.split("SOURCE_ROW_BEGIN\n")[1:]:
        body = block.split("\nSOURCE_ROW_END", 1)[0]
        first_cell = body.split("\n", 2)[1].split("\t", 1)[0]
        row, _ = coordinate_to_tuple(first_cell)
        if row <= header or any(rng.min_row <= row <= rng.max_row for rng in ranges):
            blocks.append("SOURCE_ROW_BEGIN\n" + body + "\nSOURCE_ROW_END")
    return AITextMaterial(material.source_name, prefix + "\n".join(blocks) + "\nWORKBOOK_SOURCE_END")


def _review_missing_shared(normalized, missing, material, descriptor, service):
    for _ in range(2):
        if not missing:
            break
        ranges = tuple(missing.values())
        focus = _shared_review_material(material, normalized["header_row"], ranges)
        package = HistoryMappingRequest(descriptor, shared_targets=tuple(map(str, ranges)))
        try:
            # 每次可见的完整性补问只占一次结构化请求，含无效答复最多两次。
            revised = structure_business_input(package, service, (focus,))
        except StructuredResultError:
            continue
        except Exception as error:
            if is_cancel(error):
                raise
            break
        for anchor, item in _shared_by_anchor(revised["shared"]).items():
            if anchor in missing and item.get("kind") in ("single_record", "group_total", "not_related"):
                normalized["shared"].append(item)
                del missing[anchor]


def _row_currency_map(entries):
    result = {}
    for entry in entries or ():
        r0, r1 = entry["rows"]
        curr = entry["currency"]
        for r in range(r0, r1 + 1):
            result.setdefault(r, curr)
    return result


def _review_missing_currencies(normalized, missing_rows, sheet, material, descriptor, service, merged_map):
    if not missing_rows:
        return
    covered_ranges = {}
    for r in sorted(missing_rows):
        min_r = max_r = r
        for (mr, _), rng in merged_map.items():
            if mr == r:
                min_r = min(min_r, rng.min_row)
                max_r = max(max_r, rng.max_row)
        covered_ranges[(min_r, max_r)] = CellRange(min_col=1, max_col=1, min_row=min_r, max_row=max_r)
    ranges = list(covered_ranges.values())
    remaining = set(missing_rows)
    for _ in range(2):
        if not remaining:
            break
        focus = _shared_review_material(material, normalized["header_row"], ranges)
        package = HistoryMappingRequest(descriptor, currency_targets=tuple(sorted(remaining)))
        try:
            revised = structure_business_input(package, service, (focus,))
        except StructuredResultError:
            continue
        except Exception as error:
            if is_cancel(error):
                raise
            break
        valid = _valid_row_currencies(revised.get("row_currencies"), sheet, last=max(sheet.max_row, 1))
        if valid:
            normalized.setdefault("row_currencies", []).extend(valid)
            covered = {r for entry in valid for r in range(entry["rows"][0], entry["rows"][1] + 1)}
            remaining -= covered
        else:
            break


def inspect_history(path, *, descriptor=None, service=None, mapping=None):
    """Return JSON-safe comparison rows and the original-layout copy metadata.

    No returned value is an instruction to rewrite an original cell. Missing
    model access preserves the physical content and declares incomplete mapping.
    """
    path = Path(path)
    book = load_workbook(path, data_only=False, keep_links=True)
    cached_book = None
    try:
        cached_book = load_workbook(path, data_only=True, keep_links=True)
        sheet, cached = book.worksheets[0], cached_book.worksheets[0]
        controlled, complex_layout = _unique_controlled_mapping(sheet)
        fallback = False
        material = None
        if mapping is None:
            if controlled is not None and not complex_layout:
                mapping = controlled
            elif service is not None and descriptor is not None:
                material = _first_sheet_material(path)
                mapping = invoke_stage(HistoryMappingRequest(descriptor), service, (material,))
            else:
                fallback = True
                mapping = controlled or {
                    "header_row": 0, "columns": {}, "data_ranges": _ranges(_nonempty_rows(sheet)),
                    "excluded_ranges": [], "shared": [], "row_currencies": [], "issues": [],
                }
        normalized, columns, data_rows, uncovered, unknown = _normalize_mapping(mapping, sheet, fallback=fallback)
        merged = tuple(sheet.merged_cells.ranges)
        merged_map = {}
        for rng in merged:
            for r in range(rng.min_row, rng.max_row + 1):
                for c in range(rng.min_col, rng.max_col + 1):
                    merged_map[(r, c)] = rng
        amount_col = columns.get("amount")
        physical_amount_merges = [
            rng for rng in merged
            if amount_col is not None and rng.max_row > rng.min_row and rng.min_col == amount_col
        ]
        physical_spans = {(rng.min_row, rng.max_row): rng for rng in physical_amount_merges}
        persisted_ranges = []
        if amount_col is not None and isinstance(mapping, dict):
            for pair in mapping.get("amount_merge_ranges") or ():
                if (isinstance(pair, (list, tuple)) and len(pair) == 2
                        and type(pair[0]) is int and type(pair[1]) is int
                        and 1 <= pair[0] < pair[1] <= sheet.max_row):
                    r0, r1 = pair
                    if (r0, r1) in physical_spans or any(
                        rng.min_row <= r1 and r0 <= rng.max_row for rng in physical_amount_merges
                    ):
                        continue
                    nonempty_amount_rows = [
                        r for r in range(r0, r1 + 1)
                        if (val := sheet.cell(r, amount_col).value) is not None and val != ""
                    ]
                    if len(nonempty_amount_rows) == 1:
                        persisted_ranges.append((
                            CellRange(min_col=amount_col, max_col=amount_col, min_row=r0, max_row=r1),
                            nonempty_amount_rows[0],
                        ))
        amount_merge_entries = [(rng, rng.min_row) for rng in physical_amount_merges] + persisted_ranges
        amount_merge_entries.sort(key=lambda pair: pair[0].min_row)
        amount_merges = [rng for rng, _ in amount_merge_entries]
        val_row_by_anchor = {
            sheet.cell(rng.min_row, rng.min_col).coordinate: vrow
            for rng, vrow in amount_merge_entries
        }
        registered = _shared_by_anchor(normalized["shared"])
        missing_shared = {}
        for rng in amount_merges:
            anchor = sheet.cell(rng.min_row, rng.min_col).coordinate
            val_coord = sheet.cell(val_row_by_anchor[anchor], rng.min_col).coordinate
            if (anchor not in registered and rng.min_row in data_rows and rng.min_row not in uncovered
                    and split_amount_currency(cached[val_coord].value)[0]):
                missing_shared[anchor] = rng
        if material is not None and missing_shared:
            _review_missing_shared(normalized, missing_shared, material, descriptor, service)
            registered = _shared_by_anchor(normalized["shared"])
        if missing_shared:
            normalized["issues"].append(
                "原表合并金额归属待核（" + sheet.title + "）："
                + "、".join(map(str, missing_shared.values()))
                + "。原金额及完整分组保留，逐行金额留空，无法充分查重。请在原表按所列范围核对归属。"
            )
        physical_rows = set(_nonempty_rows(sheet)) & data_rows
        groups = merged_row_groups(sheet, physical_rows)
        # An unknown layout stays one preservation item; program code does not
        # guess that decorative headings or arbitrary notes are payment records.
        if normalized["header_row"] == 0 and groups:
            groups = [list(range(min(g[0] for g in groups), max(g[-1] for g in groups) + 1))]
        rows = []
        by_number = {}
        blocked_currency_rows = set()
        for number in sorted(physical_rows):
            row = {field: "" for field in FIELDS}
            row.update(_excel_row=number, _is_history=True, _source_cells={}, _comparison_unknown=[])
            for field, column in columns.items():
                if number in uncovered:
                    row["_comparison_unknown"].append(field)
                    continue
                value, coordinate, unavailable = _cell_value(sheet, cached, number, column, merged_map)
                key = "_" + field if field in EXTRA_FIELDS else field
                if unavailable:
                    row[key] = ""
                    row["_source_cells"][field] = coordinate
                    row["_comparison_unknown"].append(field)
                    if field == "currency":
                        blocked_currency_rows.add(number)
                    col_label = HEADER_BY_FIELD.get(field, field)
                    normalized["issues"].append(f"历史表“{sheet.title}”单元格 {coordinate}{unavailable}，对应“{col_label}”无法参与自动查重。")
                    continue
                row["_source_cells"][field] = coordinate
                if field == "amount":
                    row["_amount_anchor"] = coordinate
                    amt_str, amt_curr = split_amount_currency(value)
                    if amt_str:
                        row["amount"] = amt_str
                        if amt_curr:
                            row["_amount_currency"] = amt_curr
                    else:
                        row["amount"] = ""
                        if text(value):
                            row["_comparison_unknown"].append("amount")
                elif field == "currency":
                    row["currency"] = currency(value)
                else:
                    row[key] = text(value)
            row["_comparison_unknown"] = list(dict.fromkeys(row["_comparison_unknown"] + unknown))
            rows.append(row)
            by_number[number] = row

        # 币种解析与补填：原列 -> 金额格内嵌币种 -> 模型 row_currencies -> 合并金额组传播 -> 默认 CNY
        header_row_num = normalized["header_row"]
        ambiguous_currency_header = (
            header_row_num >= 1
            and "currency" not in columns
            and (
                sum(1 for cell in sheet[header_row_num] if _canonical(cell.value) == "currency") > 1
                or any("currency与其他字段指向同一源列" in issue for issue in normalized["issues"])
            )
        )
        if ambiguous_currency_header:
            blocked_currency_rows = set(blocked_currency_rows) | set(physical_rows)
        row_curr_map = _row_currency_map(normalized.get("row_currencies"))
        missing_fx_rows = []
        for number in sorted(physical_rows):
            if number in uncovered or number in blocked_currency_rows:
                continue
            row = by_number[number]
            if row.get("currency") or row.get("_amount_currency") or number in row_curr_map:
                continue
            for c_idx in range(1, sheet.max_column + 1):
                cval, _, cunavail = _cell_value(sheet, cached, number, c_idx, merged_map)
                if cunavail or cval is None or cval == "":
                    continue
                if c_idx == amount_col and split_amount_currency(cval)[1]:
                    continue
                if _FX_HINT_RE.search(text(cval)):
                    missing_fx_rows.append(number)
                    break
        if missing_fx_rows and material is not None:
            _review_missing_currencies(normalized, missing_fx_rows, sheet, material, descriptor, service, merged_map)
            row_curr_map = _row_currency_map(normalized.get("row_currencies"))
        for number in missing_fx_rows:
            if number not in row_curr_map:
                normalized["issues"].append(
                    f"{sheet.title} 第{number}行含外币文字线索但未能从原表回读确认外币，已按默认 CNY 处理，请核对。"
                )
        for number in sorted(physical_rows):
            if number in uncovered or number in blocked_currency_rows:
                continue
            row = by_number[number]
            resolved_curr = row.get("currency") or row.pop("_amount_currency", "") or row_curr_map.get(number, "")
            if resolved_curr:
                row["currency"] = resolved_curr
                row["_comparison_unknown"] = [k for k in row["_comparison_unknown"] if k != "currency"]
        if amount_merges:
            for rng in amount_merges:
                members = [
                    r for r in range(rng.min_row, rng.max_row + 1)
                    if r in physical_rows and r not in uncovered and r not in blocked_currency_rows
                ]
                member_currs = {by_number[r]["currency"] for r in members if by_number[r].get("currency")}
                if len(member_currs) == 1:
                    group_curr = next(iter(member_currs))
                    for number in members:
                        if not by_number[number].get("currency"):
                            by_number[number]["currency"] = group_curr
                            by_number[number]["_comparison_unknown"] = [
                                k for k in by_number[number]["_comparison_unknown"] if k != "currency"
                            ]
        for number in sorted(physical_rows):
            if number in uncovered or number in blocked_currency_rows:
                continue
            row = by_number[number]
            if not row.get("currency"):
                row["currency"] = "CNY"
            row["_comparison_unknown"] = [k for k in row["_comparison_unknown"] if k != "currency"]

        shared_amounts = []
        merged_amount_ranges = []
        if amount_merges:
            for rng in amount_merges:
                members = [r for r in range(rng.min_row, rng.max_row + 1) if r in physical_rows]
                if not members:
                    continue
                anchor = sheet.cell(rng.min_row, rng.min_col).coordinate
                val_row = val_row_by_anchor[anchor]
                value, _, unavailable = _cell_value(sheet, cached, val_row, rng.min_col, merged_map)
                source_amount = "" if unavailable else split_amount_currency(value)[0]
                shared = registered.get(anchor, {})
                owner = shared.get("owner_row")
                refs = shared.get("refs", [])
                member_payees = {norm(by_number[r].get("payee")) for r in members if norm(by_number[r].get("payee"))}
                member_accounts = {norm(by_number[r].get("account")) for r in members if norm(by_number[r].get("account"))}
                owner_valid = (type(owner) is int and owner in members and shared.get("kind") == "single_record"
                               and len(member_payees) <= 1 and len(member_accounts) <= 1
                               and isinstance(refs, (list, tuple)) and bool(refs)
                               and all(_reference_matches(sheet, ref, allow_other_sheets=True) for ref in refs))
                # A merged amount has one physical anchor. It is never expanded
                # into a separate payment amount on every member row.
                for number in members:
                    row = by_number[number]
                    row["_amount_anchor"] = anchor
                    row["amount"] = source_amount if owner_valid and number == owner else ""
                    if not row["amount"]:
                        row["_comparison_unknown"] = list(dict.fromkeys(row["_comparison_unknown"] + ["amount"]))
                if shared.get("kind") == "not_related":
                    continue
                range_rows = list(range(rng.min_row, rng.max_row + 1))
                shared_amounts.append({
                    "anchor": anchor, "range": str(rng), "rows": range_rows,
                    "amount": source_amount, "kind": "single_record" if owner_valid else "group_total",
                    "owner_row": owner if owner_valid else None,
                })
                if not owner_valid and rng.max_row > rng.min_row:
                    sg = build_shared_group(anchor, range_rows, source_amount, [by_number[r] for r in members])
                    for number in members:
                        by_number[number]["_shared_group"] = copy.deepcopy(sg)
                if not owner_valid and anchor not in missing_shared:
                    merged_amount_ranges.append(str(rng))
        if merged_amount_ranges:
            if len(merged_amount_ranges) == 1:
                normalized["issues"].append(
                    f"历史表“{sheet.title}”的 {merged_amount_ranges[0]} 为多行合并金额，导入时已保留原合并格且只统计一次金额；因未拆分到各行，后续按单行查重可能不完整。"
                )
            else:
                normalized["issues"].append(
                    f"历史表“{sheet.title}”共有 {len(merged_amount_ranges)} 处多行合并金额（{'、'.join(merged_amount_ranges)}），导入时已保留原合并格且每处只统计一次金额；因未拆分到各行，后续按单行查重可能不完整。"
                )
        normalized["amount_merge_ranges"] = [
            [rng.min_row, rng.max_row]
            for rng in amount_merges
            if any(r in data_rows for r in range(rng.min_row, rng.max_row + 1))
        ]
        normalized["issues"] = list(dict.fromkeys(normalized["issues"]))
        meta = {
            "sheet_title": sheet.title, "header_row": normalized["header_row"], "columns": columns,
            "data_ranges": normalized["data_ranges"], "groups": groups,
            "unknown_fields": unknown, "missing_headers": [HEADERS[FIELDS.index(field)] for field in unknown],
            "issues": normalized["issues"], "mapping": normalized, "shared_amounts": shared_amounts,
            "mapping_complete": not normalized["incomplete"] and not uncovered and not missing_shared,
            "unmapped_rows": sorted(uncovered),
        }
        return rows, meta
    finally:
        book.close()
        if cached_book is not None:
            cached_book.close()


def extend_mapping(mapping, last_row):
    """Extend a current, already-bound table; retain its exclusions/unresolved rows.

    The caller applies this only to the current cumulative workbook, never to an
    unreviewed new historical source. Positions within the old extent keep their
    original semantic classification.
    """
    import copy
    result = copy.deepcopy(mapping)
    extent = max([result.get("header_row", 0)]
                 + [int(pair[1]) for pair in result.get("data_ranges", [])]
                 + [int(entry["end"]) for entry in result.get("excluded_ranges", [])]
                 + [int(pair[1]) for pair in result.get("unmapped_ranges", [])])
    if type(last_row) is int and last_row > extent:
        result.setdefault("data_ranges", []).append([extent + 1, last_row])
    return result


def excluded_shared_evidence(sheet, mapping, excluded_rows):
    """只报告实际清空的原格使首条共享关系依据失效的锚点。"""
    excluded_rows = set(excluded_rows)
    affected, seen = set(), set()
    for relation in mapping.get("shared", []):
        if not isinstance(relation, dict) or relation.get("field", "amount") != "amount":
            continue
        anchor = relation.get("anchor")
        if not isinstance(anchor, str) or anchor in seen:
            continue
        seen.add(anchor)
        refs = relation.get("refs", [])
        if relation.get("kind") != "single_record" or not isinstance(refs, (list, tuple)):
            continue
        for ref in refs:
            if not isinstance(ref, dict) or ref.get("sheet") not in (None, "", sheet.title):
                continue
            try:
                row, _ = coordinate_to_tuple(text(ref.get("cell") or ref.get("header_ref")))
            except (TypeError, ValueError):
                continue
            if row in excluded_rows and not _reference_matches(sheet, ref):
                affected.add(anchor)
                break
    return affected


def merge_transferred_shared(existing, entries, *, excluded_rows=(), invalidated_anchors=()):
    """把本次实际迁入的共享关系映射到正式第一表，保留底座既有关系。

    坐标只能使用transfer返回的完整映射；不能从预览行数、相邻值或金额
    推断。确认时重新渲染会给出新的映射，所以部分选择也不会沿用旧位置。
    """
    import copy
    excluded_rows = set(excluded_rows)
    invalidated_anchors = set(invalidated_anchors)
    result = []
    for item in existing:
        if not isinstance(item, dict):
            continue
        relation = copy.deepcopy(item)
        try:
            anchor_row, _ = coordinate_to_tuple(text(relation.get("anchor")))
        except (TypeError, ValueError):
            result.append(relation)
            continue
        if anchor_row not in excluded_rows:
            if relation.get("field", "amount") == "amount" and relation.get("anchor") in invalidated_anchors:
                relation.update(kind="group_total", owner_row=None)
            result.append(relation)
    visited = set()
    for entry in entries:
        if not entry.get("is_history") or entry.get("base_history"):
            continue
        transfer = entry.get("_history_transfer") or {}
        source_rows = {int(source): int(target) for source, target in transfer.get("source_row_map", {}).items()}
        source_columns = {int(source): int(target) for source, target in transfer.get("source_col_map", {}).items()}
        if not source_rows or not source_columns:
            continue
        origin = (entry.get("origin") or entry.get("history_path"), tuple(sorted(source_rows.items())))
        if origin in visited:
            continue
        visited.add(origin)
        meta = entry["history_meta"]
        first_source = transfer.get("source_sheet") or meta["sheet_title"]
        sheet_names = transfer.get("sheet_names", {})
        source_seen = set()
        for item in meta.get("mapping", {}).get("shared", []):
            if not isinstance(item, dict):
                continue
            source_identity = (item.get("field", "amount"), item.get("anchor"))
            if not all(isinstance(value, str) for value in source_identity):
                continue
            if source_identity in source_seen:
                continue
            # 与inspect_history的next一致；后续矛盾项不能跨保存替换首条归属。
            source_seen.add(source_identity)
            try:
                source_row, source_column = coordinate_to_tuple(text(item.get("anchor")))
            except (TypeError, ValueError):
                continue
            if source_row not in source_rows or source_column not in source_columns:
                continue
            relation = copy.deepcopy(item)
            relation["anchor"] = f"{get_column_letter(source_columns[source_column])}{source_rows[source_row]}"
            owner = relation.get("owner_row")
            relation["owner_row"] = source_rows.get(owner) if type(owner) is int else None
            if owner is not None and relation["owner_row"] is None:
                relation["kind"] = "group_total"
            references = []
            original_refs = relation.get("refs", [])
            if not isinstance(original_refs, (list, tuple)):
                original_refs = []
            for original_ref in original_refs:
                reference = copy.deepcopy(original_ref)
                if not isinstance(reference, dict):
                    references.append(reference)
                    continue
                reference_sheet = reference.get("sheet") or first_source
                coordinate_key = "cell" if reference.get("cell") else "header_ref"
                try:
                    row, column = coordinate_to_tuple(text(reference.get(coordinate_key)))
                except (TypeError, ValueError):
                    references.append(reference)
                    continue
                if reference_sheet == first_source and row in source_rows and column in source_columns:
                    reference[coordinate_key] = f"{get_column_letter(source_columns[column])}{source_rows[row]}"
                    # 第一业务表的定位保留相对sheet语义，用户重命名首表不使依据失效。
                    reference.pop("sheet", None)
                elif reference_sheet in sheet_names:
                    # 表头或所选组以外的说明也被完整克隆，不冒指向现表同坐标。
                    reference["sheet"] = sheet_names[reference_sheet]
                references.append(reference)
            relation["refs"] = references
            identity = (relation.get("field", "amount"), relation["anchor"])
            # 同一源的多个候选组共享同一transfer映射，只登记一次同一原锚点。
            result = [old for old in result
                      if (old.get("field", "amount"), old.get("anchor")) != identity]
            result.append(relation)
    return result
