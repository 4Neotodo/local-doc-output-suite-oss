"""Bind model-labelled layout to immutable workbook facts; never invent values.

The model supplies roles, ranges and relationships.  Cell values, number formats,
images, ordering and the whole-ticket identity are read from the bound snapshot.
"""
from __future__ import annotations

import base64
import copy
import hashlib
import io
import json
import re
from collections import defaultdict
from decimal import Decimal

from openpyxl import load_workbook
from openpyxl.utils.cell import coordinate_from_string, column_index_from_string, get_column_letter, range_boundaries

from local_doc_output.source_materials import AITextMaterial, workbook_cell_facts
from .business import BUSINESS_CONTRACT, digest, business_value, document_key
from .fixed_contract import BY_ID, CONTEXT_IDS, CONTEXTS, PRICE_FIELDS, definitions
from .user_messages import grade_issue

NUMERIC = {"INTEGER", "NUMBER", "DECIMAL"}


def _image_mappings(items, location):
    if not isinstance(items, list):
        raise ValueError(location + " 应为图片声明列表。")
    for index, item in enumerate(items):
        where = location + "[" + str(index) + "]"
        if not isinstance(item, dict):
            raise ValueError(where + " 应为图片声明对象。")
        ids = item.get("image_ids", [item.get("image_id")])
        if not isinstance(ids, list) or not ids or any(type(value) is not int for value in ids):
            raise ValueError(where + ".image_ids 须为明确整数列表；不能用文字范围或图片数量代替身份。")
        if len(set(ids)) != len(ids):
            raise ValueError(where + ".image_ids 包含重复图片身份。")
        if "image_id" in item and (type(item["image_id"]) is not int or item["image_id"] not in ids):
            raise ValueError(where + " 的 image_id 与 image_ids 不一致。")
        if "image_count" in item and (type(item["image_count"]) is not int or item["image_count"] != len(ids)):
            raise ValueError(where + ".image_count 与明确图片身份数量不一致。")
        for image_id in ids:
            yield {**{key: value for key, value in item.items() if key not in {"image_ids", "image_count"}}, "image_id": image_id}


class VisualReviewRequired(ValueError):
    def __init__(self, sheets, reason):
        self.sheets = tuple(dict.fromkeys(sheets))
        self.reason = reason
        super().__init__("需要核对来源图像：" + ", ".join(self.sheets) + "；" + reason)


class BusinessIssuesError(ValueError):
    def __init__(self, issues):
        self.user_issues = issues
        super().__init__("；".join(issue["problem"] for issue in issues))


def _in_scope_issues(raw, excluded_pl, source_name):
    """Ignore notices wholly located in model-declared, excluded PL sheets."""
    if not isinstance(raw, list):
        raise ValueError("业务提醒应为列表。")
    result = []
    for item in raw:
        locations = item.get("locations") if isinstance(item, dict) else None
        if (isinstance(locations, list) and locations and all(
                isinstance(loc, dict) and loc.get("sheet", loc.get("worksheet_name")) in excluded_pl
                and loc.get("file", source_name) == source_name for loc in locations)):
            continue
        result.append(item)
    return result


def normalize_issues(raw, snapshot, book, *, allow_blocking=True):
    """Validate notice shape and locations without deciding business meaning."""
    if not isinstance(raw, list):
        raise ValueError("业务提醒应为列表。")
    result = []
    for item in raw:
        if not isinstance(item, dict):
            raise ValueError("业务提醒应包含问题、影响、建议和来源。")
        problem = item.get("problem", item.get("reason", item.get("title", "")))
        if not isinstance(problem, str) or not problem.strip():
            raise ValueError("业务提醒缺少问题描述。")
        if "blocking" in item and type(item["blocking"]) is not bool:
            raise ValueError("业务提醒的阻断状态须为布尔值。")
        locations = []
        for loc in item.get("locations", []) if isinstance(item.get("locations", []), list) else []:
            if not isinstance(loc, dict):
                continue
            bound = {"file": snapshot.source_name, "relation": "context" if loc.get("relation") == "context" else "evidence"}
            sheet = loc.get("sheet", loc.get("worksheet_name"))
            if sheet in book.sheetnames:
                bound["sheet"] = sheet
                address = loc.get("cell_range", loc.get("cell"))
                if address:
                    try:
                        refs_list([address], book[sheet])
                    except (ValueError, TypeError):
                        pass
                    else:
                        bound["cell_range"] = address
                if address and "cell_range" not in bound:
                    bound["relation"] = "context"
            else:
                bound["relation"] = "context"
            if bound not in locations:
                locations.append(bound)
        field = item.get("field", "")
        if not isinstance(field, (str, list)) or (isinstance(field, list) and any(not isinstance(part, str) for part in field)):
            raise ValueError("业务提醒的字段引用须为文字或文字列表。")
        invoice_issue = "identity.invoice_no" in (field if isinstance(field, list) else [field])
        blocking = item.get("blocking") is True and (allow_blocking or invoice_issue)
        downgraded = item.get("blocking") is True and not blocking
        result.append(grade_issue({
            "field": field,
            "title": str(item.get("title") or problem), "problem": problem,
            "effect": "本次按来源继续整理，这条说明不阻止保存。" if downgraded else str(item.get("effect", "")),
            "action": "可对照来源查看报表；缺失的可选信息保持空白，无需补填原单。" if downgraded else str(item.get("action") or "可对照来源查看报表。"),
            "level": item.get("level") if item.get("level") in {"important", "general"} else "general",
            "category": item.get("category") if item.get("category") in {"identity", "quantity", "amount", "weight_volume", "supplement", "recognition"} else "recognition",
            "kind": item.get("kind") if item.get("kind") in {"missing", "conflict", "uncertain", "normalization", "info"} else "uncertain",
            "blocking": blocking,
            "locations": locations or [{"file": snapshot.source_name, "relation": "context"}],
        }))
    return result


def text_material(snapshot):
    parts = [part.text for part in snapshot.content_view.parts if part.text is not None]
    if len(parts) != 1:
        raise ValueError("Invoice 需要完整的工作簿内容视图：" + snapshot.source_name)
    return AITextMaterial(snapshot.source_name, parts[0])


def open_source(snapshot):
    data = snapshot.content_view.editable_workbook
    if data is not None:
        return load_workbook(io.BytesIO(data), data_only=False)
    if snapshot.media_type.endswith("spreadsheetml.sheet"):
        return load_workbook(snapshot.snapshot_path, data_only=False)
    raise ValueError("XLS 缺少共用转换器的只读物化结果。")


def images_in(book):
    images = {}
    for sheet in book:
        entries = []
        for index, picture in enumerate(sheet._images):
            anchor = picture.anchor
            if not hasattr(anchor, "_from"):
                raise ValueError("图片缺少可核对的单元格锚点：" + sheet.title)
            start, end = anchor._from, getattr(anchor, "to", anchor._from)
            transform = getattr(getattr(getattr(anchor, "pic", None), "spPr", None), "xfrm", None)
            extent = getattr(transform, "ext", None) or getattr(anchor, "ext", None)
            data = picture._data()
            entries.append({"image_id": index, "first_row": start.row + 1,
                            "last_row": end.row + 1, "column": get_column_letter(start.col + 1),
                            "width": picture.width, "height": picture.height,
                            "display_width": str(Decimal(extent.cx) / Decimal(9525)) if extent is not None else None,
                            "display_height": str(Decimal(extent.cy) / Decimal(9525)) if extent is not None else None,
                            "anchor": {"row": start.row + 1, "column": get_column_letter(start.col + 1),
                                       "row_offset": getattr(start, "rowOff", 0), "column_offset": getattr(start, "colOff", 0)},
                            "data": base64.b64encode(data).decode("ascii"),
                            "sha256": hashlib.sha256(data).hexdigest()})
        images[sheet.title] = entries
    return images


def source_inventory(snapshot):
    """Formats are evidence, not merely renderer settings; expose them to AI."""
    book = open_source(snapshot)
    try:
        images = images_in(book)
        return [{"sheet": sheet.title, "print_area": str(sheet.print_area),
                 "merged_ranges": [str(r) for r in sheet.merged_cells.ranges],
                 "number_formats": {cell.coordinate: cell.number_format for row in sheet for cell in row
                                    if cell.value is not None and cell.number_format not in {"General", "@"}},
                 "images": [{k: v for k, v in entry.items() if k != "data"} for entry in images[sheet.title]]}
                for sheet in book]
    finally:
        book.close()


def refs_list(refs, sheet):
    if not isinstance(refs, list) or not refs:
        raise ValueError("字段缺少源单元格定位：" + sheet.title)
    result = []
    for ref in refs:
        if not isinstance(ref, str) or not re.fullmatch(r"[A-Z]{1,3}[1-9][0-9]*(?::[A-Z]{1,3}[1-9][0-9]*)?", ref):
            raise ValueError("无效的源单元格：" + str(ref))
        left, top, right, bottom = range_boundaries(ref)
        if right > sheet.max_column or bottom > sheet.max_row or (right-left+1)*(bottom-top+1) > 100000:
            raise ValueError("源范围越界：" + sheet.title + "!" + ref)
        result.extend(f"{get_column_letter(c)}{r}" for r in range(top, bottom+1) for c in range(left, right+1))
    return list(dict.fromkeys(result))


def fact_text(fact):
    if fact.value_type in {"CACHED_RESULT_MISSING", "ERROR"}:
        return ""
    if fact.value_type == "STRING":
        return json.loads(fact.value_text)
    return fact.value_text


def normalized_number(text):
    # Decimal.normalize() applies the default precision and can round long values.
    value = Decimal(str(text))
    if not value.is_finite():
        raise ValueError("来源数值不是有限值。")
    rendered = format(value, "f")
    if "." in rendered:
        rendered = rendered.rstrip("0").rstrip(".")
    return "0" if value == 0 else rendered


def _raw(facts, sheet, ref, *, tolerate_missing=False):
    fact = facts.get((sheet.title, ref))
    if fact is None:
        return ""
    if tolerate_missing and fact.value_type in {"CACHED_RESULT_MISSING", "ERROR"}:
        return ""
    return str(fact_text(fact))


def _blank():
    return {"text": "", "kind": "text", "refs": [], "format": "@"}


def unavailable_values(sheet, facts, refs):
    return [{"ref": ref, "formula": sheet[ref].value if sheet[ref].data_type == "f" else None,
             "value_status": facts[(sheet.title, ref)].value_type}
            for ref in refs if (sheet.title, ref) in facts
            and facts[(sheet.title, ref)].value_type in {"CACHED_RESULT_MISSING", "ERROR"}]


class _EmptySourceConflict(ValueError):
    """A valid reference contradicts an empty declaration, not a bad binding."""
    def __init__(self, sheet, refs, originals):
        self.refs, self.originals = refs, originals
        super().__init__('声明为空的来源实际有值，请核对引用和字段状态：' + sheet.title + '!' + ','.join(refs))


def _field_status(spec):
    if "status" in spec and "state" in spec and spec["status"] != spec["state"]:
        raise ValueError("字段状态 status 与 state 不一致。")
    status = spec.get("status", spec.get("state", "value"))
    if not isinstance(status, str) or status not in {"value", "empty", "unknown", "not_applicable"}:
        raise ValueError("字段状态须为 value / empty / unknown / not_applicable。")
    return status


def read_field(spec, sheet, facts, used, *, allow_missing=False):
    if not isinstance(spec, dict):
        if allow_missing and spec is None:
            return _blank()
        raise ValueError("字段结构不完整。")
    status = _field_status(spec)
    if status != 'value':
        refs = refs_list(spec['refs'], sheet) if spec.get('refs') else []
        used.update(refs)
        originals = {ref: _raw(facts, sheet, ref) for ref in refs}
        literal = spec.get('literal')
        if literal is not None and (not isinstance(literal, str) or not literal.strip()
                                    or not any(literal in text for text in originals.values())):
            raise ValueError("提取片段不在原单元格中：" + sheet.title + "!" + ",".join(refs))
        if status == 'empty' and any(originals.values()):
            raise _EmptySourceConflict(sheet, refs, originals)
        return {**_blank(), 'refs': refs, 'status': status, 'reason': str(spec.get('reason', '')),
                'unavailable_values': unavailable_values(sheet, facts, refs)}
    refs = refs_list(spec.get("refs"), sheet)
    found = [(ref, facts[(sheet.title, ref)]) for ref in refs if (sheet.title, ref) in facts]
    texts = [str(fact_text(fact)) for _, fact in found]
    used.update(refs)
    unavailable = unavailable_values(sheet, facts, refs)
    extra = {"unavailable_values": unavailable} if unavailable else {}
    if unavailable and not any(texts):
        return {**_blank(), "refs": refs, "status": "unknown", "reason": "来源没有可读取的有效结果，相关值留空。",
                "format": sheet[refs[0]].number_format if len(refs) == 1 else "@", **extra}
    literal = spec.get("literal")
    if literal is not None:
        if not isinstance(literal, str) or not literal.strip() or not any(literal in text for text in texts):
            raise ValueError("提取片段不在原单元格中：" + sheet.title + "!" + ",".join(refs))
        return {"text": literal, "kind": "text", "refs": refs, "format": "@", "extraction": "literal",
                "source_literal": literal, **extra}
    if len(found) == 1:
        ref, fact = found[0]
        kind = "number" if fact.value_type in NUMERIC else "text"
        return {"text": normalized_number(texts[0]) if kind == "number" else texts[0],
                "kind": kind, "refs": refs, "format": sheet[ref].number_format, **extra}
    return {"text": "\n".join(texts), "kind": "text", "refs": refs, "format": "@", **extra}


def _position(ref):
    column, row = coordinate_from_string(ref)
    return row, column_index_from_string(column)


class _Binder:
    def __init__(self, snapshot, book, facts, visual_evidence):
        self.snapshot, self.book, self.facts = snapshot, book, facts
        self.visual = set(visual_evidence or ())
        self.images = images_in(book)
        self.used = defaultdict(set)
        self.claimed_rows = set()
        self.claimed_images = defaultdict(set)
        self.active_sheets = set()
        self.issues = []
        self.excluded_pl = set()
        self.historical = snapshot.role == "current_state_import"
        self.pure_label_refs = set()

    def locate(self, cell, sheet):
        cell = copy.deepcopy(cell)
        cell["source"] = {"file": self.snapshot.source_name, "sha256": self.snapshot.sha256,
                          "sheet": sheet.title, "refs": list(cell.get("refs", []))}
        if self.historical:
            cell["source"]["source_kind"] = "historical_detail"
        return cell

    def issue(self, field_id, problem, sheet, refs=(), *, effect="对应字段保留空白。", kind="missing",
              action="可对照来源查看报表，无需为缺值补填原单。", formula_unavailable=False, unknown_template_field=False):
        item = normalize_issues([{
            "field": field_id, "problem": problem, "effect": effect,
            "action": action, "level": "important" if formula_unavailable else "general", "kind": kind,
            "locations": [{"sheet": sheet.title, "cell_range": ref} for ref in refs]
                         or [{"sheet": sheet.title, "relation": "context"}]}],
            self.snapshot, self.book, allow_blocking=False)[0]
        item = grade_issue(item, formula_unavailable=formula_unavailable, unknown_template_field=unknown_template_field)
        if item not in self.issues:
            self.issues.append(item)

    def read(self, spec, sheet, field_id="", *, semantic=False):
        if spec is None:
            return self.locate(_blank(), sheet)
        if not isinstance(spec, dict):
            raise ValueError("字段须为带来源引用的对象。")
        status = _field_status(spec)
        if spec.get("sheet", sheet.title) != sheet.title:
            raise ValueError("字段来源工作表与其所属区域不一致，不能跨表补值。")
        label_refs = list(dict.fromkeys(ref for key in ("label_refs", "header_refs") if spec.get(key)
                                        for ref in refs_list(spec[key], sheet)))
        self.used[sheet.title].update(label_refs)
        empty_uncertain = False
        effective_spec = spec
        if semantic and status == "value" and "value" in spec and not spec.get("refs") and spec.get("evidence_refs"):
            effective_spec = {**spec, "refs": spec["evidence_refs"]}
        try:
            cell = read_field(effective_spec, sheet, self.facts, self.used[sheet.title])
        except _EmptySourceConflict as conflict:
            nonempty = {ref for ref, text in conflict.originals.items() if text}
            pure_labels = nonempty.issubset(self.pure_label_refs)
            empty_uncertain = not pure_labels
            reason = (str(spec.get("reason", "")) if pure_labels else
                      "模型声明字段为空，但所引来源仍有非空内容，且未完整确认其为纯标签；本次识别未确定业务值，并非确认来源未填写。")
            cell = {**_blank(), "refs": [ref for ref in conflict.refs if ref not in nonempty] if pure_labels else conflict.refs,
                    "status": "empty" if pure_labels else "unknown", "reason": reason,
                    "unavailable_values": unavailable_values(sheet, self.facts, conflict.refs),
                    "derivation": {"kind": "model", "declared_status": "empty",
                                   "source_role": "label" if pure_labels else "unresolved",
                                   "reason": str(spec.get("reason", "")), "original_values": conflict.originals,
                                   "source": self.locate({"refs": conflict.refs}, sheet)["source"]}}
            if pure_labels:
                label_refs = list(dict.fromkeys([*label_refs, *(ref for ref in conflict.refs if ref in nonempty)]))
        if semantic and status == "value" and "value" in spec:
            value = spec["value"]
            if not isinstance(value, str):
                raise ValueError("语义身份和单位须为文本。")
            evidence = refs_list(spec["evidence_refs"], sheet) if spec.get("evidence_refs") else []
            self.used[sheet.title].update(evidence)
            evidence_refs = [*cell["refs"], *evidence]
            if value and not any(_raw(self.facts, sheet, ref)
                                 or field_id in CONTEXT_IDS and sheet[ref].number_format not in {"@", "General"}
                                 for ref in evidence_refs):
                raise ValueError("语义结果没有实际来源内容或格式依据：" + sheet.title)
            # A missing numeric cache does not erase a separately evidenced
            # currency/unit. Its format or another cited header may still be
            # readable; these are independent output fields in contract v2.
            derivation = {"kind": "model", "source_role": spec.get("source_role"),
                          "reason": str(spec.get("reason", "")), "evidence_refs": evidence,
                          "original": cell["text"]}
            if value and field_id in CONTEXT_IDS:
                if cell.get("unavailable_values"):
                    derivation["unavailable_evidence"] = cell.pop("unavailable_values")
                cell.pop("status", None)
                cell.pop("reason", None)
            if value and not cell["refs"]:
                cell["refs"] = list(evidence)
            cell.update(text=value, kind="text", format="@", derivation=derivation)
        elif not semantic and "value" in spec:
            raise ValueError("业务原值须引用来源，不能用模型填充值替代：" + field_id)
        if field_id in BY_ID and BY_ID[field_id]["data_type"] == "text":
            if cell["kind"] == "number" and re.fullmatch(r"0+", cell.get("format", "")):
                cell["text"] = cell["text"].zfill(len(cell["format"]))
            cell.update(kind="text", format="@")
        if label_refs:
            cell["identity_label"] = {"text": " / ".join(_raw(self.facts, sheet, ref) for ref in label_refs),
                                      "refs": label_refs, "source": self.locate({"refs": label_refs}, sheet)["source"]}
        cell = self.locate(cell, sheet)
        if cell.get("status") == "unknown" or cell.get("unavailable_values"):
            title = BY_ID.get(field_id, {}).get("title", "此项内容")
            has_formula_gap = bool(cell.get("unavailable_values"))
            self.issue(field_id, cell.get("reason") or spec.get("reason") or "未能从来源确认" + title + "。",
                       sheet, cell["refs"], kind="uncertain" if empty_uncertain else "missing",
                       action="可对照所引原文核对本次识别，不能据此认定源字段未填写。" if empty_uncertain
                       else "可对照来源查看报表，无需为缺值补填原单。",
                       formula_unavailable=has_formula_gap)
        return cell

    def label_evidence(self, spec, sheet):
        """Only explicit, whole-content label roles from this segment count."""
        refs = set()
        for item in spec.get("ignored", []):
            if not isinstance(item, dict):
                raise ValueError("排除用途声明须为对象。")
            if item.get("reason") != "label":
                continue
            if item.get("sheet", sheet.title) != sheet.title:
                raise ValueError("排除字段的来源工作表与所属区域不一致。")
            selection = read_field(item, sheet, self.facts, self.used[sheet.title])
            if _field_status(item) != "value" or selection.get("unavailable_values"):
                continue
            for ref in selection["refs"]:
                original = _raw(self.facts, sheet, ref)
                # A partial literal or header location cannot label the rest
                # of a cell. No label words, punctuation or templates are read.
                if original and (item.get("literal") is None or item["literal"] == original):
                    refs.add(ref)
        return refs

    def field(self, spec, sheet):
        field_id = spec.get("field_id")
        if field_id not in BY_ID:
            raise ValueError("输出字段须使用固定 field_id；新字段请列入 unknown_fields：" + str(field_id))
        if any(key in spec for key in ("context", "contexts", "context_targets")):
            raise ValueError("单位、币种和计价单位须按各自固定 field_id 独立映射，不使用旧 context。")
        cell = self.read(spec, sheet, field_id, semantic=field_id == "customer_code" or field_id in CONTEXT_IDS)
        if field_id == "shipping_marks" and cell["text"]:
            # refs are supplied in the model-confirmed reading order. Repeated
            # text in distinct source cells is deliberately not deduplicated.
            cell["text"] = " / ".join(part.strip() for part in cell["text"].splitlines() if part.strip())
        return field_id, cell

    def assign(self, row_map, members, field_id, cell, *, anchor_row=None):
        for number in members:
            bound = copy.deepcopy(cell)
            if anchor_row is not None:
                bound["pricing_scope" if field_id in PRICE_FIELDS else "group_scope"] = {
                    "rows": list(members), "anchor_row": anchor_row, "sheet": cell["source"]["sheet"]}
                if number != anchor_row:
                    bound.update(text="", kind="text")
            prior = row_map[number]["values"].get(field_id)
            if prior is not None:
                for name in ("pricing_scope", "group_scope"):
                    if name in prior and name in bound and prior[name] != bound[name]:
                        raise ValueError("同一来源的共同值作用范围不一致：" + field_id)
                    if name in prior and name not in bound:
                        bound[name] = copy.deepcopy(prior[name])
            if prior is not None and prior.get("text", "") != "":
                # One source may be declared as both a column and a group. Only
                # that exact source may coalesce; equal distinct values cannot.
                same_source = prior.get("source") == bound.get("source")
                if not same_source or prior.get("text") != bound.get("text"):
                    raise ValueError("同一行固定字段有重复或冲突的来源：" + BY_ID[field_id]["title"])
            row_map[number]["values"][field_id] = bound

    def members(self, rows, row_map):
        if (not isinstance(rows, list) or not rows or any(type(row) is not int or row not in row_map for row in rows)
                or len(rows) != len(set(rows))):
            raise ValueError("字段作用行缺失、重复或不属于本票真实明细。")
        return rows

    def assignment(self, spec, sheet, row_map, members=None, *, anchor_row=None):
        field_id, cell = self.field(spec, sheet)
        scope = BY_ID[field_id]["scope"]
        if members is None:
            members = spec.get("rows")
        if members is None:
            # A missing optional value has no row assignment to invent. Reading
            # it already records any genuine unknown-value notice and evidence.
            if scope not in {"invoice", "total"} and cell.get("status") in {"empty", "unknown", "not_applicable"} and not cell.get("text"):
                return
            if scope not in {"invoice", "total"} and (field_id != "customer_code" or self.historical):
                raise ValueError("行级字段必须明确实际作用行：" + field_id)
            members = list(row_map)
        else:
            members = self.members(members, row_map)
            if scope in {"invoice", "total"} and not self.historical and set(members) != set(row_map):
                raise ValueError("整票字段不能当成局部行字段；请核对固定字段语义：" + field_id)
        if field_id in PRICE_FIELDS and len(members) > 1 and anchor_row is None:
            raise ValueError("共同单价或金额必须明确原位置 anchor_row，不能复制到全部组件。")
        if anchor_row is not None:
            if anchor_row not in members:
                raise ValueError("共同值原位置不在其作用明细内。")
            if field_id not in PRICE_FIELDS and field_id != "quantity":
                # A separately mapped qualifier keeps its own evidenced rows.
                # Suppressing a shared numeric value does not erase its header.
                anchor_row = None
        self.assign(row_map, members, field_id, cell, anchor_row=anchor_row)

    def segment(self, spec, inherited=None):
        name = spec.get("sheet")
        if name not in self.book.sheetnames or spec.get("role") not in {"invoice", "combined"}:
            raise ValueError("Invoice 工作表身份不明。")
        sheet = self.book[name]
        self.active_sheets.add(name)
        tables = spec.get("tables", [])
        numbers = [row for table in tables for row in table.get("rows", [])]
        if not numbers or any(type(row) is not int or not 1 <= row <= sheet.max_row for row in numbers):
            raise ValueError("真实明细行缺失或越界：" + name)
        # Separate source-column mappings may cover the same physical detail.
        # Keep one row; assign() still rejects competing values/sources.
        numbers = list(dict.fromkeys(numbers))
        if any((name, row) in self.claimed_rows for row in numbers):
            raise ValueError("同一来源行被重复归入发票：" + name)
        self.claimed_rows.update((name, row) for row in numbers)
        identity_specs = spec.get("identity", {})
        if not isinstance(identity_specs, dict) or set(identity_specs) - {"invoice_no", "seller"}:
            raise ValueError("identity 仅承载 invoice_no 和 seller；其他内容及各专属单位币种须按固定字段映射。")
        if spec.get("marks") or spec.get("remarks"):
            raise ValueError("唛头和原追溯备注须使用固定 field_id 的来源映射，不能使用旧动态集合。")
        self.pure_label_refs = self.label_evidence(spec, sheet)
        identity_cells = {}
        for key, field_id in (("invoice_no", "invoice_no"), ("seller", "seller_name")):
            identity_cells[key] = (copy.deepcopy(inherited[key]) if key not in identity_specs and inherited
                                   else self.read(identity_specs.get(key), sheet, field_id, semantic=True))
        if not identity_cells["invoice_no"]["text"].strip():
            raise BusinessIssuesError(normalize_issues([{
                "field": "identity.invoice_no", "problem": "未能从文件确认 Invoice 号。",
                "title": "无法确认 Invoice 号", "effect": "无法确定本票身份，本次不更新报表。",
                "action": "请提供能够确认 Invoice 号的文件后重新处理。", "blocking": True,
                "level": "important", "category": "identity", "kind": "missing",
                "locations": [{"sheet": name, "relation": "context"}]}], self.snapshot, self.book))
        row_map = {number: {"source": {"file": self.snapshot.source_name, "sha256": self.snapshot.sha256,
                                       "sheet": name, "row": number}, "values": {} if self.historical else {
                       "invoice_no": copy.deepcopy(identity_cells["invoice_no"]),
                       "seller_name": copy.deepcopy(identity_cells["seller"])}} for number in sorted(numbers)}
        for table in tables:
            table_rows = self.members(table["rows"], row_map)
            for column in table.get("columns", []):
                letter, field_id = column.get("column"), column.get("field_id")
                if not isinstance(letter, str) or not re.fullmatch(r"[A-Z]{1,3}", letter):
                    raise ValueError("明细源列无效：" + str(letter))
                if field_id not in BY_ID:
                    raise ValueError("明细列必须映射固定字段；未知新字段只列入 unknown_fields。")
                if BY_ID[field_id]["scope"] in {"invoice", "total"} and not self.historical:
                    raise ValueError("最终 Invoice 的整票字段须在 fields 引用一次，不按明细源列读取。")
                for number in table_rows:
                    ref, anchor_row, members = letter + str(number), None, [number]
                    merged = next((area for area in sheet.merged_cells.ranges if ref in area), None)
                    if merged:
                        anchor = f"{get_column_letter(merged.min_col)}{merged.min_row}"
                        members = [row for row in row_map if merged.min_row <= row <= merged.max_row]
                        if field_id in PRICE_FIELDS or field_id == "quantity":
                            if merged.min_row not in members:
                                raise ValueError("合并数值原位置未列入明细；须用 group 指明原值和作用行。")
                            if number != merged.min_row:
                                continue
                            anchor_row = merged.min_row
                        else:
                            members = [number]
                        ref = anchor
                    actual = {**column, "refs": [ref]}
                    actual.pop("rows", None)
                    key, cell = self.field(actual, sheet)
                    self.assign(row_map, members, key, cell, anchor_row=anchor_row)
            for group in table.get("groups", []):
                members = self.members(group.get("rows"), row_map)
                if not set(members).issubset(table_rows):
                    raise ValueError("分组作用行不属于该明细区域。")
                for field in group.get("fields", []):
                    self.assignment(field, sheet, row_map, members, anchor_row=group.get("anchor_row"))
        for collection in ("fields", "header_fields", "footer_fields"):
            for field in spec.get(collection, []):
                self.assignment(field, sheet, row_map)
        for assignment in spec.get("row_fields", []):
            members = self.members(assignment.get("rows"), row_map)
            if not isinstance(assignment.get("fields"), list) or not assignment["fields"]:
                raise ValueError("row_fields 须有明确的固定字段 fields 列表，不能静默忽略旧动态业务键。")
            for field in assignment.get("fields", []):
                self.assignment(field, sheet, row_map, members, anchor_row=assignment.get("anchor_row"))
        if self.historical:
            for row in row_map.values():
                for key, identity_key in (("invoice_no", "invoice_no"), ("seller_name", "seller")):
                    row["values"].setdefault(key, copy.deepcopy(identity_cells[identity_key]))
        # A recognized invoice-wide seller may be supplied through its fixed
        # field instead of the optional identity alias. Reuse that same source;
        # do not leave accumulation identity blank while its field is known.
        if not identity_cells["seller"]["text"].strip():
            sellers = [row["values"].get("seller_name", {}) for row in row_map.values()
                       if row["values"].get("seller_name", {}).get("text", "").strip()]
            if len({cell["text"].strip() for cell in sellers}) == 1:
                identity_cells["seller"] = copy.deepcopy(sellers[0])
        self.bind_images(spec, sheet, row_map)
        self.record_exclusions(spec, sheet, row_map)
        return {"identity": {key: cell["text"].strip() for key, cell in identity_cells.items()},
                "identity_cells": identity_cells, "rows": list(row_map.values()), "source": {
                    "file": self.snapshot.source_name, "sha256": self.snapshot.sha256, "sheet": name}}

    def bind_images(self, spec, sheet, row_map):
        name = sheet.title
        for mapping in _image_mappings(spec.get("images", []), name + ".images"):
            image_id = mapping["image_id"]
            if not 0 <= image_id < len(self.images[name]) or image_id in self.claimed_images[name]:
                raise ValueError("图片身份越界或重复。")
            if name not in self.visual:
                raise VisualReviewRequired([name], "商品图片需要依据实际页面确认归属。")
            members = self.members(mapping.get("rows"), row_map)
            entry = self.images[name][image_id]
            anchor = entry["column"] + str(entry["first_row"])
            for number in members:
                value = row_map[number]["values"].setdefault("images", self.locate(_blank(), sheet))
                value.setdefault("images", []).append(copy.deepcopy(entry))
                value["refs"] = list(dict.fromkeys([*value.get("refs", []), anchor]))
                value["source"]["refs"] = list(value["refs"])
                value["visual_evidence"] = {"sheet": name, "reason": str(mapping.get("visual_reason", ""))}
            if mapping.get("text_refs"):
                self.assignment({"field_id": "image_text", "refs": mapping["text_refs"]},
                                sheet, row_map, members)
            self.claimed_images[name].add(image_id)
        invisible_refs = []
        for mapping in _image_mappings(spec.get("excluded_images", []), name + ".excluded_images"):
            image_id = mapping["image_id"]
            if not 0 <= image_id < len(self.images[name]) or image_id in self.claimed_images[name]:
                raise ValueError("图片排除身份越界或重复。")
            if not str(mapping.get("reason", "")).strip():
                raise ValueError("排除图片须注明实际用途。")
            if name not in self.visual:
                raise VisualReviewRequired([name], "图片分类需要实际页面。")
            self.claimed_images[name].add(image_id)
            entry = self.images[name][image_id]
            if any(entry.get(key) is not None and Decimal(entry[key]) < 1
                   for key in ("display_width", "display_height")):
                invisible_refs.append(entry["column"] + str(entry["first_row"]))
        if invisible_refs:
            self.issue("images", "有未采用的图片在原工作表中显示不足一个像素，页面无法辨认其内容。",
                       sheet, tuple(dict.fromkeys(invisible_refs)), kind="uncertain",
                       effect="这些图片未写入；其他明细按原件保留。",
                       action="如需纳入，请在副本中放大这些图片并确认对应商品，再重新处理。")

    def record_exclusions(self, spec, sheet, row_map):
        output = [value for row in row_map.values() for value in row["values"].values()
                  if value.get("source", {}).get("sheet") == sheet.title]

        def overlaps(selection):
            for value in output:
                shared_refs = set(selection["refs"]).intersection(value.get("refs", []))
                if not shared_refs:
                    continue
                if selection.get("extraction") != "literal" or value.get("extraction") != "literal":
                    return True
                original = value.get("source_literal", value.get("derivation", {}).get("original", value["text"]))
                # Compare only model-selected, already validated literal spans.
                # No word, customer or business role is interpreted here.
                for ref in shared_refs:
                    text = _raw(self.facts, sheet, ref)
                    selected = [match.span() for match in re.finditer(re.escape(selection["text"]), text)]
                    emitted = [match.span() for match in re.finditer(re.escape(original), text)]
                    if any(a < d and c < b for a, b in selected for c, d in emitted):
                        return True
            return False

        for unknown in spec.get("unknown_fields", []):
            if unknown.get("sheet") in self.excluded_pl:
                continue
            if unknown.get("sheet", sheet.title) != sheet.title:
                raise ValueError("未输出字段的来源工作表与所属区域不一致。")
            selection = read_field(unknown, sheet, self.facts, self.used[sheet.title])
            refs = selection["refs"]
            if overlaps(selection):
                raise ValueError("同一来源被声明为新字段未输出又作为固定字段输出，请核对映射。")
            label = str(unknown.get("name") or "未命名业务字段")
            self.issue("", "发现固定模板未包含的字段“" + label + "”，该字段未输出。", sheet, refs,
                       effect="报表的栏是固定的；原文件里的内容没有改动。", kind="info", unknown_template_field=True)
        for item in spec.get("ignored", []):
            if item.get("reason") not in {"label", "title", "payment", "subtotal", "repeated_header", "decoration", "other"}:
                raise ValueError("排除用途不在合同枚举中。")
            if item.get("sheet", sheet.title) != sheet.title:
                raise ValueError("排除字段的来源工作表与所属区域不一致。")
            selection = read_field(item, sheet, self.facts, self.used[sheet.title])
            refs = selection["refs"]
            if item["reason"] in {"payment", "subtotal"} and overlaps(selection):
                raise ValueError("同一来源同时被声明为输出和排除：" + sheet.title)
            self.used[sheet.title].update(refs)

    def finish(self, layout):
        excluded = set()
        for item in layout.get("excluded_sheets", []):
            name = item.get("sheet")
            if name not in self.book.sheetnames or name in self.active_sheets or name in excluded:
                raise ValueError("工作表的输出与排除身份冲突。")
            if item.get("reason") not in {"packing_list", "auxiliary"}:
                raise ValueError("独立工作表须注明 packing_list 或 auxiliary 用途。")
            if item.get("evidence_refs"):
                refs_list(item["evidence_refs"], self.book[name])
            excluded.add(name)
        if self.active_sheets | excluded != set(self.book.sheetnames):
            raise ValueError("模型结果缺少工作表角色。")
        for name in self.active_sheets:
            if self.claimed_images[name] != set(range(len(self.images[name]))):
                raise ValueError("仍有来源图片未明确归属或排除：" + name)

    def check_contexts(self, document):
        for row in document["rows"]:
            for column in CONTEXTS:
                target, context_id = column["value_field"], column["field_id"]
                value = row["values"].get(target, {})
                contextual = row["values"].get(context_id, {})
                if (value.get("status") == "not_applicable" and contextual.get("text")):
                    raise ValueError("不适用的数值字段不能有适用单位或币种：" + target)
                if (value.get("text", "") != "" and not contextual.get("text")
                        and contextual.get("status") != "unknown"):
                    source = value.get("source", row["source"])
                    self.issue(context_id, "未能确认“" + BY_ID[target]["title"] + "”的" + column["title"] + "。",
                               self.book[source["sheet"]], source.get("refs", []),
                               effect="原值保留，对应币种或单位留空，不推填、不换算。")


def bind_layout(layout, snapshot, *, visual_evidence=()):
    if not isinstance(layout, dict) or not isinstance(layout.get("documents"), list):
        raise ValueError("识别结果缺少 documents 列表。")
    facts, book = workbook_cell_facts(text_material(snapshot)), open_source(snapshot)
    try:
        binder = _Binder(snapshot, book, facts, visual_evidence)
        exclusions = layout.get("excluded_sheets", [])
        if not isinstance(exclusions, list) or any(not isinstance(item, dict) for item in exclusions):
            raise ValueError("工作表角色排除记录须为对象列表。")
        binder.excluded_pl = {item.get("sheet") for item in exclusions if item.get("reason") == "packing_list"}
        requested = {item.get("sheet") for item in layout.get("visual_requests", []) if isinstance(item, dict)}
        if any(name not in book.sheetnames for name in requested):
            raise ValueError("请求了不存在的来源工作表图像。")
        missing = requested - set(visual_evidence)
        if missing:
            raise VisualReviewRequired([name for name in book.sheetnames if name in missing], "模型请求实际来源页面。")
        if not layout["documents"]:
            issues = normalize_issues(_in_scope_issues(layout.get("issues", []), binder.excluded_pl, snapshot.source_name),
                                      snapshot, book, allow_blocking=False)
            if any(issue["blocking"] for issue in issues):
                raise BusinessIssuesError(issues)
            raise ValueError("未返回可定位的真实明细；请完成来源识别。")
        documents = []
        for container in layout["documents"]:
            if not isinstance(container, dict):
                raise ValueError("票据须为对象。")
            segments = container.get("segments") or [container]
            if not isinstance(segments, list) or any(not isinstance(segment, dict) for segment in segments):
                raise ValueError("票据来源区域无效。")
            if len(segments) > 1:
                evidence = container.get("continuation_evidence", [])
                for index, segment in enumerate(segments[1:], 1):
                    matches = [item for item in evidence if item.get("segment_index") == index
                               and item.get("sheet") == segment.get("sheet")]
                    if len(matches) != 1 or segment.get("sheet") not in book.sheetnames:
                        raise ValueError("发票续页缺少唯一来源关系。")
                    refs_list(matches[0].get("refs"), book[segment["sheet"]])
            raw_issues = list(layout.get("issues", [])) + list(container.get("issues", []))
            if container.get("segments"):
                raw_issues += [item for segment in segments for item in segment.get("issues", [])]
            issues = normalize_issues(_in_scope_issues(raw_issues, binder.excluded_pl, snapshot.source_name),
                                      snapshot, book, allow_blocking=False)
            if any(issue["blocking"] for issue in issues):
                raise BusinessIssuesError(issues)
            binder.issues = []
            pieces = []
            for segment in segments:
                pieces.append(binder.segment(segment, pieces[0]["identity_cells"] if pieces else None))
            identity = copy.deepcopy(pieces[0]["identity"])
            numbers = {" ".join(piece["identity"]["invoice_no"].split()).casefold() for piece in pieces}
            sellers = {" ".join(piece["identity"]["seller"].split()).casefold() for piece in pieces if piece["identity"]["seller"]}
            if len(numbers) != 1 or len(sellers) > 1:
                raise ValueError("续页身份指向不同发票，不能拼接。")
            identity["seller"] = next((piece["identity"]["seller"] for piece in pieces if piece["identity"]["seller"]), "")
            result = {"identity": identity, "rows": [row for piece in pieces for row in piece["rows"]],
                      "fields": definitions(), "warnings": [], "source": pieces[0]["source"],
                      "sources": [piece["source"] for piece in pieces], "business_contract": BUSINESS_CONTRACT,
                      "version_status": container.get("version_status", "confirmed")}
            if result["version_status"] not in {"confirmed", "uncertain"}:
                raise ValueError("票据版本状态须为 confirmed 或 uncertain。")
            # Propagate source-wide values across true continuation pages only.
            # Conflicting supplied originals remain on their own source rows;
            # the collector performs no internal business consistency audit.
            if not binder.historical:
                for key, column in BY_ID.items():
                    if column["scope"] not in {"invoice", "total"} or key == "shipping_marks":
                        continue
                    supplied = [row["values"][key] for row in result["rows"]
                                if row["values"].get(key, {}).get("text", "") != ""]
                    unique = {digest({"text": cell["text"], "kind": cell["kind"]}) for cell in supplied}
                    if len(unique) == 1:
                        for row in result["rows"]:
                            current = row["values"].get(key, {})
                            if (not current.get("text")
                                    and current.get("status") not in {"unknown", "empty", "not_applicable"}):
                                row["values"][key] = copy.deepcopy(supplied[0])
                mark_cells = []
                for piece in pieces:
                    cell = piece["rows"][0]["values"].get("shipping_marks")
                    if cell and cell.get("text"):
                        mark_cells.append(cell)
                if mark_cells:
                    joined = (copy.deepcopy(mark_cells[0]) if len(mark_cells) == 1 else
                              {"text": " / ".join(cell["text"] for cell in mark_cells), "kind": "text", "format": "@",
                               "refs": [], "sources": [cell["source"] for cell in mark_cells]})
                    for row in result["rows"]:
                        row["values"]["shipping_marks"] = copy.deepcopy(joined)
            binder.check_contexts(result)
            result["issues"] = issues + [issue for issue in binder.issues if issue not in issues]
            result["key"] = document_key(identity["seller"], identity["invoice_no"])
            if binder.historical:
                result["source"]["source_kind"] = "historical_detail"
                for row in result["rows"]:
                    row["source"]["source_kind"] = "historical_detail"
            result["business_hash"] = digest(business_value(result))
            documents.append(result)
        binder.finish(layout)
        return documents
    finally:
        book.close()
