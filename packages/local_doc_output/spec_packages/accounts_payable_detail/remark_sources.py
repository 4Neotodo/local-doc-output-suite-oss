"""Keep original references and bound edits to proposed remarks."""
from __future__ import annotations

import json
import re
from decimal import Decimal
from functools import cached_property

from local_doc_output.source_materials import AITextMaterial, workbook_cell_facts

from .business import amount, normalized_row, text


ATTACHMENT_TEXT_KINDS = frozenset({"attachment_text", "page_text", "text", "table", "workbook"})
BODY_MARKER = "\n\n邮件正文（最上面当前请款优先；下方引用只有相关时使用）\n"
ATTACHMENT_MARKER = "附件/内嵌材料："
NUMBER_FIELDS = ("sales_order", "invoice", "po", "business_voucher")
NUMBER_CHAR = r"[A-Za-zＡ-Ｚａ-ｚ\d]"
NUMBER_SEPARATOR = r"[-._/,，－．／]"


def _join_remarks(parts):
    """备注各句用“；”连接；去掉句末标点，避免“。；”。"""
    parts = (text(part).rstrip("。；;，, ") for part in parts)
    return "；".join(dict.fromkeys(part for part in parts if part))


def _contains(value, source):
    # Layout whitespace in extracted text can differ from a quoted region.
    normalized = " ".join(value.split())
    return bool(normalized and normalized in " ".join(source.split()))


def _number_expression(value):
    # Chinese prose can touch an identifier directly. Match the supplied raw
    # value without taking it from a longer identifier or a formatted amount.
    # A phrase in continuous prose is not a separate occurrence of an identifier.
    if value.isalpha() and not value.isascii():
        return rf"(?<!\w){re.escape(value)}(?!\w)"
    return (
        rf"(?<!{NUMBER_CHAR})(?<!{NUMBER_CHAR}{NUMBER_SEPARATOR})"
        rf"{re.escape(value)}(?!{NUMBER_CHAR}|{NUMBER_SEPARATOR}{NUMBER_CHAR})"
    )


def _contains_number(value, source):
    return bool(value and re.search(_number_expression(value), source))


def _workbook_quote(value, quote, cell):
    if not value or len(quote.splitlines()) != 1 or not _contains_number(value, quote):
        return ""
    # Preserve word and identifier boundaries. Only field colons can gain or
    # lose adjoining whitespace; elsewhere an existing space must remain.
    tokens = re.findall(r"[:：]|[^\s:：]+", quote)
    pattern = re.escape(tokens[0])
    for previous, token in zip(tokens, tokens[1:]):
        space = r"\s*" if previous in (":", "：") or token in (":", "：") else r"\s+"
        pattern += space + re.escape(token)
    if quote[0].isalnum():
        pattern = r"(?<!\w)" + pattern
    if quote[-1].isalnum():
        pattern += r"(?!\w)"
    number = re.compile(_number_expression(value))
    for line in cell.splitlines():
        for span in re.finditer(pattern, line):
            match = number.search(line, span.start())
            if match and match.end() <= span.end():
                return span.group()
    return ""


def _decimal_value(value):
    normalized = amount(value)
    return Decimal(normalized) if normalized else None


def _unlisted_numbers(original, references):
    values = dict.fromkeys(
        original[key].strip() for key in NUMBER_FIELDS if isinstance(original.get(key), str)
    )
    declared = {value for value, _ in references}
    amounts = [_decimal_value(original.get("amount"))]
    components = original.get("amount_components")
    if isinstance(components, list):
        amounts.extend(_decimal_value(item.get("amount")) for item in components if isinstance(item, dict))
    numeric_amounts = {value for value in amounts if value is not None}
    return tuple(
        value for value in values
        if value and value not in declared
        and _decimal_value(value) not in numeric_amounts
    )


class RemarkSources:
    def __init__(self, parts, subject):
        self.parts = {part.index: part for part in parts}
        self.subject = text(subject)
        self.attachment_names = {}
        self.images = []
        attachment_name = ""
        for part in self.parts.values():
            if part.kind == "attachment_label" and part.text:
                attachment_name = part.text.removeprefix(ATTACHMENT_MARKER).rsplit("；CID=", 1)[0]
            self.attachment_names[part.index] = attachment_name
            if part.binary is not None:
                self.images.append(part)

    def marker(self, part):
        if part.index == 0 and part.kind == "email_body":
            return "编号备注定位：当前邮件标题 Subject 或邮件正文。"
        if part.kind in ATTACHMENT_TEXT_KINDS and part.text:
            return f"编号备注定位：当前附件原文区块 {part.index}。"
        return ""

    @cached_property
    def workbook_facts(self):
        values = {}
        for index, part in self.parts.items():
            if part.kind != "workbook" or not part.text:
                continue
            try:
                source_name = json.loads(part.text.splitlines()[1].removeprefix("SOURCE_NAME "))
                facts = workbook_cell_facts(AITextMaterial(source_name, part.text), allow_empty=True)
            except (IndexError, TypeError, ValueError):
                continue
            values[index] = facts
        return values

    @cached_property
    def workbook_values(self):
        return {index: {
            key: json.loads(fact.value_text) if fact.value_type == "STRING" else fact.value_text
            for key, fact in facts.items() if fact.value_text is not None
        } for index, facts in self.workbook_facts.items()}

    def _attachment_text(self, reference):
        index = reference.get("part_index")
        if type(index) is not int or index <= 0:
            return ""
        part = self.parts.get(index)
        if part is None or part.kind not in ATTACHMENT_TEXT_KINDS:
            return ""
        if part.kind == "workbook":
            cells = self.workbook_values.get(index, {})
            key = (text(reference.get("sheet")), text(reference.get("cell")).upper())
            if all(key):
                return text(cells.get(key))
            # 未给单元格时，只认该区块内唯一含此号的单元格（M078 实例）。
            value = text(reference.get("value"))
            found = [text(cell) for cell in cells.values() if value and _contains_number(value, text(cell))]
            return found[0] if len(found) == 1 else ""
        return part.text or ""

    @staticmethod
    def uses_contract(original):
        general = original.get("general_remarks")
        return (isinstance(general, list) and all(isinstance(part, str) for part in general)
                and isinstance(original.get("remark_references"), list))

    def normalize(self, original, terms=()):
        general = original.get("general_remarks")
        has_general = isinstance(general, list) and all(isinstance(part, str) for part in general)
        raw_references = original.get("remark_references")
        if not has_general and not isinstance(raw_references, list):
            row = normalized_row(original)
            if text(original.get("remarks")):
                self._warn(row, "本笔保留未按原件位置核验的备注，请对照原件核实其中的编号及用途。")
            return row
        part_indexes = {str(index): index for index in self.parts}
        references = []
        for reference in raw_references if isinstance(raw_references, list) else []:
            part_index = reference.get("part_index") if isinstance(reference, dict) else None
            if isinstance(part_index, str) and reference.get("scope") == "attachment" and part_index in part_indexes:
                reference = {**reference, "part_index": part_indexes[part_index]}
            references.append(reference)
        with_values = [(text(ref.get("value")), ref) for ref in references if isinstance(ref, dict)]
        unlisted = _unlisted_numbers(original, with_values)
        body = self._reference_text({"scope": "body"}) if unlisted else ""
        retained, deferred = [], []
        subject_references = []
        for part in general if has_general else []:
            overlapping = [ref for value, ref in with_values if _contains(value, part)]
            unlocated = [value for value in unlisted if _contains_number(value, part)]
            if (
                not overlapping and not unlocated
                or any(_contains(part, self._reference_text(ref)) for ref in overlapping)
                or unlocated and _contains(part, body)
            ):
                retained.append(part)
            else:
                deferred.append(part)
                subject_references.extend(value for value in unlocated if _contains_number(value, self.subject))
        remarks = _join_remarks(retained) if has_general else original.get("remarks", "")
        row = normalized_row({**original, "remarks": remarks})
        if not has_general and row["remarks"]:
            self._warn(row, "本笔保留未按原件位置核验的备注，请对照原件核实其中的编号及用途。")
        for part in deferred:
            self._warn(row, f"本行备注包含编号及其他说明，尚未按原件证实。请核对原句：{part}", "原文复核本行备注")
        additions = [f"邮件标题参考 {value}" for value in subject_references]
        for reference in references:
            if not isinstance(reference, dict):
                self._warn(row, "本笔有一项编号备注缺少原件位置，请查原件后补充。")
                continue
            value, quote = text(reference.get("value")), text(reference.get("quote"))
            scope = reference.get("scope")
            if value and scope == "subject" and _contains_number(value, self.subject):
                additions.append(f"邮件标题参考 {value}")
                continue
            source = self._reference_text(reference)
            index = reference.get("part_index")
            if scope == "attachment" and type(index) is int and index in self.workbook_values:
                original_quote = _workbook_quote(value, quote, source)
                # The cited cell is the fact. A composite model quote cannot
                # remove its identifier or lend it a role from another cell.
                if not original_quote and _contains_number(value, source):
                    original_quote = source
                if original_quote:
                    additions.append(original_quote)
                    continue
            elif value and _contains(value, quote) and _contains(quote, source):
                additions.append(quote)
                continue
            if (scope == "attachment" and index not in self.workbook_values
                    and _contains_number(value, source)):
                # A readable identifier need not inherit an unbound caption.
                additions.append(f"原件参考 {value}")
                continue
            image_index = reference.get("image_index")
            if (value and scope == "image" and type(image_index) is int
                    and 1 <= image_index <= len(self.images) and _contains(value, quote)):
                additions.append(f"图片参考 {value}（待核对）")
                image = self.images[image_index - 1]
                location = self._location(image.index, f"图像 {image_index}", image.worksheet_name, image.page_number)
                self._warn(row, f"编号 {value} 来自图像读取，请对照原图核对。", location)
                continue
            if value and _contains_number(value, self.subject):
                additions.append(f"邮件标题参考 {value}")
            if value:
                part_index = reference.get("part_index")
                location = (
                    self._location(part_index, f"原文区块 {part_index}", reference.get("sheet"), reference.get("cell"))
                    if type(part_index) is int else "当前请款原件"
                )
                self._warn(row, f"拟写备注引用的编号 {value} 未能在所列位置回读，请核对该备注引用的原件位置。", location)
            else:
                self._warn(row, "本笔有一项编号备注缺少原字，请查原件后补充。")
        # 结构化备注可能漏掉原备注中的装货地址。编号仍只能走上面的定位校验。
        if has_general and text(original.get("remarks")):
            numbers = [value for value, _ in with_values] + list(unlisted)
            for fragment in re.split(r"[；;\r\n]+", text(original["remarks"])):
                fragment = fragment.strip().rstrip("。")
                value = re.sub(r"^(?:装货地址|装货地点|起运地|地点)\s*[:：]?\s*", "", fragment)
                if len("".join(value.split())) < 2:
                    continue
                if any(_contains(number, fragment) for number in numbers):
                    continue
                if any(_contains(value, part) for part in (*retained, *additions, *deferred)):
                    continue
                if any(_contains(value, source) for source in self.readable_sources):
                    additions.append(fragment)
        row["remarks"] = _join_remarks((row["remarks"], *additions))
        return row

    @cached_property
    def readable_sources(self):
        # 不把邮件标题、附件名或工作簿序列化标记当作原件内容。
        sources = [self._reference_text({"scope": "body"})]
        for index, part in self.parts.items():
            if part.kind == "workbook":
                sources.extend(text(cell) for cell in self.workbook_values.get(index, {}).values())
            elif part.kind in ATTACHMENT_TEXT_KINDS and part.text:
                sources.append(part.text)
        return sources

    def _reference_text(self, reference):
        scope = reference.get("scope")
        if scope == "body":
            body = self.parts.get(0)
            if body and body.kind == "email_body":
                return (body.text or "").partition(BODY_MARKER)[2]
        if scope == "attachment":
            return self._attachment_text(reference)
        return ""

    def _location(self, index, region, first=None, second=None):
        parts = (self.attachment_names.get(index), region, text(first), text(second))
        return " ".join(part for part in parts if part)

    @staticmethod
    def _warn(row, reason, source="当前请款原件"):
        row.setdefault("_evidence_warnings", []).append({"fields": ["remarks"], "reason": reason, "source": source})
