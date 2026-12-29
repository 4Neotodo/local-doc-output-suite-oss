"""语义模型定位业务含义，数值从原始单元格及单位证据确定性取得。"""
from __future__ import annotations
import json
import re
import unicodedata
from pathlib import Path
from decimal import Decimal
from time import monotonic
from local_doc_output.ai_structuring import AITextRequest
from local_doc_output.source_materials import AITextMaterial, workbook_cell_facts, validate_cell_coordinate
from .source_date import verified_day
from .business import (DISPLAY_FIELDS, FIELDS, NUMERIC, HEADERS, EXTRA_NUMERIC, EXTRA_HEADERS, text, decimal, number, convert, unit_name,
                       FACTORS, make_observation)


def material_for(snapshot):
    parts = [part.text for part in snapshot.content_view.parts if part.text]
    if not parts:
        raise ValueError(f"{snapshot.source_name}：无法读取原始工作簿单元格，请核对文件格式")
    return AITextMaterial(snapshot.source_name, "\n\n".join(parts))


def _fact(ref, facts):
    if not isinstance(ref, dict):
        raise ValueError("缺少原始单元格定位")
    key = (text(ref.get("sheet")), text(ref.get("cell")).upper())
    if key not in facts:
        raise ValueError("来源单元格不存在")
    fact = facts[key]
    if fact.value_text is None or fact.value_type in {"ERROR", "CACHED_RESULT_MISSING"}:
        raise ValueError("来源错误或公式缺少原始缓存")
    return fact


def _plain(fact):
    value = fact.value_text or ""
    if fact.value_type in {"TEXT", "STRING"}:
        try:
            decoded = json.loads(value)
            if isinstance(decoded, str):
                return decoded
        except (ValueError, TypeError):
            pass
    return value


def _compact(value):
    return re.sub(r"\s+", " ", text(value)).strip()


def bound_text(raw, facts):
    if raw is None:
        return None
    if not isinstance(raw, dict) or not isinstance(raw.get("refs"), list) or not raw["refs"]:
        raise ValueError("文字身份缺少正文来源")
    source = " ".join(_plain(_fact(ref, facts)) for ref in raw["refs"])
    value = _compact(raw["value"] if "value" in raw else source)
    if not value or value not in _compact(source):
        raise ValueError("身份值未出现在引用的原始正文中")
    return value


def _source_number(ref, facts):
    fact = _fact(ref, facts)
    try:
        return decimal(fact.numeric_value())
    except ValueError:
        # Text dimensions require an explicit positional component in a simple dimension expression.
        raw = _plain(fact).strip()
        if re.fullmatch(r"\+?\d+(?:\.\d+)?", raw):
            return decimal(raw)
        component = ref.get("component")
        parts = re.split(r"\s*[xX×*]\s*", re.sub(r"\s*(cm|mm|m|in|ft|厘米|毫米|米|英寸|英尺)\s*$", "", raw))
        if type(component) is int and len(parts) == 3 and component in range(3):
            return decimal(parts[component])
        raise ValueError("不是原始数值或明确的三维尺寸分量") from None


def _unit_present(unit, source):
    # Read a whole unit expression before applying aliases. In particular, 米/克
    # must not match 厘米/千克, and cm must not match cm3, cm³ or cm^3.
    source = unicodedata.normalize("NFKC", source).casefold()
    expression = (
        r"(?:(?:square|cubic)\s+|平方|立方)?"
        r"(?:[^\W\d_\u4e00-\u9fff]+|(?:微|毫|厘|分|千|公)?[米克]"
        r"|公分|英寸|英尺|公斤|磅|吨)(?:\s*(?:\^|\*\*)\s*[+-]?\d+|\d+)?"
    )
    matches = list(re.finditer(expression, source))
    for index, match in enumerate(matches):
        if unit_name(match.group()) != unit:
            continue
        # A density or other compound unit is not evidence for just its numerator.
        if re.match(r"\s*[/·*]", source[match.end():]):
            continue
        if index:
            previous = matches[index - 1]
            prefix = re.sub(r"^(?:(?:square|cubic)\s+|平方|立方)", "", previous.group())
            base = re.sub(r"(?:\s*(?:\^|\*\*)\s*[+-]?)?\d+$", "", prefix)
            if (re.fullmatch(r"\s*[/·*]\s*", source[previous.end():match.start()])
                    and (unit_name(prefix) in FACTORS or unit_name(base) in FACTORS)):
                continue
        return True
    return False


def bound_number(raw, facts, field):
    if raw is None:
        return None
    if not isinstance(raw, dict):
        raise ValueError("数值缺少原始定位")
    value = _source_number(raw, facts)
    divisor = raw.get("divisor")
    if divisor is not None:
        value /= _source_number(divisor, facts)
    if field.endswith("quantity"):
        return number(value)
    target = "cm" if field.endswith(("length", "width", "height")) else "m3" if field.endswith("volume") else "kg"
    unit = unit_name(raw.get("unit"))
    evidence = _plain(_fact(raw.get("unit_ref"), facts))
    if not _unit_present(unit, evidence):
        raise ValueError("单位未出现在引用的原始正文中")
    return convert(value, unit, target)


class Extractor:
    def __init__(self, descriptor):
        self.descriptor = descriptor
        self.facts = {}

    def build_ai_request(self, source_materials):
        if len(source_materials) != 1:
            raise ValueError("每次识别绑定一份完整工作簿")
        material = source_materials[0]
        self.facts = workbook_cell_facts(material)
        prompt = Path(__file__).with_name("prompt.txt").read_text(encoding="utf-8")
        return AITextRequest(prompt + "\n来源定位（不作业务取值）: " + material.source_name + "\n" + material.content,
                             reasoning_effort="low", deadline_monotonic=monotonic() + 300)

    def parse_ai_response(self, response):
        start = response.content.find("{")
        if start < 0:
            raise ValueError("识别结果缺少完整对象")
        result, _ = json.JSONDecoder().raw_decode(response.content[start:])
        if (not isinstance(result, dict) or not isinstance(result.get("observations"), list)
                or result.get("document_role") not in {"customer_pl", "packing_list", "unknown"}):
            raise ValueError("识别结果结构不完整")
        defaults = result.get("defaults", {})
        if not isinstance(defaults, dict) or set(defaults) - set(DISPLAY_FIELDS + ("document_number",)):
            raise ValueError("公共身份字段不合法")
        columns = result.get("observation_columns")
        if columns is not None and (not isinstance(columns, list) or not all(isinstance(c, str) for c in columns)
                                    or len(columns) != len(set(columns))):
            raise ValueError("紧凑观察列名不完整或重复")
        expanded = []
        for row in result["observations"]:
            if isinstance(row, list):
                if columns is None or len(row) != len(columns):
                    raise ValueError("紧凑观察行与列数不符")
                row = dict(zip(columns, row))
            if not isinstance(row, dict):
                raise ValueError("识别观察不是对象")
            row = {**defaults, **row}
            sheet = row.get("sheet", result.get("sheet"))
            row["sheet"] = sheet
            def ref(value):
                if isinstance(value, str):
                    return {"sheet": sheet, "cell": value}
                if isinstance(value, dict):
                    return {"sheet": sheet, **value}
                return value
            def wording(value):
                if isinstance(value, dict) and isinstance(value.get("refs"), list):
                    return {**value, "refs": [ref(v) for v in value["refs"]]}
                return value
            for field in DISPLAY_FIELDS + ("document_number",):
                row[field] = wording(row.get(field))
            for field in NUMERIC:
                value = row.get(field)
                if isinstance(value, list):
                    if not 1 <= len(value) <= 5:
                        raise ValueError("紧凑数值定位长度不正确")
                    value = dict(zip(("cell", "unit", "unit_ref", "divisor", "component"), value))
                value = ref(value)
                if isinstance(value, dict):
                    for key in ("unit_ref", "divisor"):
                        if key in value:
                            value[key] = ref(value[key])
                row[field] = value
            if isinstance(row.get("pallet_product_refs"), list):
                row["pallet_product_refs"] = [ref(v) for v in row["pallet_product_refs"]]
            if isinstance(row.get("quantity_check"), dict):
                row["quantity_check"] = {k: ref(v) for k, v in row["quantity_check"].items()}
            if isinstance(row.get("pallet_members"), list):
                row["pallet_members"] = [{k: wording(v) for k, v in m.items()} for m in row["pallet_members"]]
            expanded.append(row)
        result["observations"] = expanded
        return result


def extract_observations(payload, snapshot, facts):
    result = []
    if not payload["observations"]:
        raise ValueError(f"{snapshot.source_name}：未识别到包装记录，不能作为已完成导入；请提供箱单或填写观察模板")
    days = {}
    for item in payload.get('source_dates') or []:
        if not isinstance(item, dict):
            continue
        try:
            sheet = text(item.get('sheet'))
            fact = _fact({'sheet': sheet, 'cell': item.get('ref')}, facts)
        except ValueError:
            continue
        if day := verified_day(item.get('date'), _plain(fact)):
            days[sheet] = day
    for index, raw in enumerate(payload["observations"]):
        if not isinstance(raw, dict):
            raise ValueError("识别观察不是对象")
        values, issues = {}, [str(value) for value in raw.get("issues", [])]
        sheet, row = text(raw.get("sheet")), raw.get("row")
        if type(row) is not int or row < 1 or not any(s == sheet and validate_cell_coordinate(c)[0] == row for s, c in facts):
            raise ValueError("识别记录缺少可核验原始行；不能用结果序号代替来源行")
        for key in DISPLAY_FIELDS:
            try:
                values[key] = bound_text(raw.get(key), facts)
            except ValueError as exc:
                values[key] = None
                issues.append(f"{HEADERS[FIELDS.index(key)]}：{exc}")
        basis = text(raw.get("basis"))
        if basis == "single_product_pallet":
            refs = raw.get("pallet_product_refs")
            identity_members = raw.get("pallet_members")
            products = set()
            try:
                if not isinstance(refs, list) or not refs:
                    raise ValueError("缺少完整托组货物证据")
                products = {_compact(_plain(_fact(ref, facts))) for ref in refs}
            except ValueError as exc:
                issues.append(str(exc))
            identities = set()
            try:
                if not isinstance(identity_members, list) or not identity_members:
                    raise ValueError("缺少托组内完整单品身份清单")
                for member in identity_members:
                    identities.add(tuple(bound_text(member.get(key), facts) for key in ("factory_code", "product_model", "description")))
            except (ValueError, AttributeError) as exc:
                issues.append(str(exc))
            expected_identity = tuple(values.get(key) for key in ("factory_code", "product_model", "description"))
            if raw.get("pallet_kind") == "mixed" or len(products) > 1 or len(identities) > 1:
                basis = "mixed_pallet"
            elif raw.get("pallet_kind") != "single" or len(products) != 1 or values.get("product_model") not in products or identities != {expected_identity} or None in expected_identity:
                basis = None
                issues.append("不能证明整托只包含此单品，托盘观察暂停用于估算")
        values["basis"] = basis
        for key in NUMERIC:
            try:
                values[key] = bound_number(raw.get(key), facts, key)
            except (ValueError, ArithmeticError) as exc:
                values[key] = None
                label = HEADERS[FIELDS.index(key)] if key in FIELDS else EXTRA_HEADERS[EXTRA_NUMERIC.index(key)]
                issues.append(f"{label}：{exc}，已留空")
        quantity_check = raw.get("quantity_check")
        prefix = "carton" if basis == "carton" else "pallet"
        quantity_field = prefix + "_quantity"
        if quantity_check is not None and values.get(quantity_field) is not None:
            try:
                total = _source_number(quantity_check.get("total"), facts)
                packages = _source_number(quantity_check.get("packages"), facts)
                if abs(decimal(values[quantity_field]) * packages - total) > Decimal("0.000000001"):
                    raise ValueError("每包装件数 × 同行包装数不等于该行总件数，请核对数量口径")
            except (ValueError, AttributeError, ArithmeticError) as exc:
                values[quantity_field] = None
                issues.append(f"装量校验：{exc}，已留空")
        try:
            document = bound_text(raw.get("document_number"), facts)
        except ValueError:
            document = None
            issues.append("来源单据号缺少可核验依据，已留空")
        transport = {"file": snapshot.source_name, "sha256": snapshot.sha256, "sheet": sheet, "row": str(row)}
        origin = {**transport, "document": document, "evidence": "原始单元格绑定"}
        observation = make_observation(values, origin=origin, transport=transport, raw=raw, issues=issues)
        if sheet in days:
            observation['updated_on'] = days[sheet]
        result.append(observation)
    return result

