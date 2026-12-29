"""订单交期字段三态与累计规则；识别语义由模型提供。"""
from __future__ import annotations

import copy
import json
from datetime import date, datetime
from decimal import Decimal, InvalidOperation

from local_doc_output.source_materials import (
    AITextMaterial,
    validate_cell_coordinate,
    workbook_cell_facts,
    workbook_declared_extent,
    workbook_worksheet_names,
)

HEADERS = ("下单日期", "销售订单号", "供应商名称", "采购订单号", "产品",
           "采购数量", "采购金额", "含税/是否", "客户要求交期", "销售",
           "工厂回签交期", "备注", "订单状态")
FIELDS = ("order_date", "sales_order_no", "supplier_name", "purchase_order_no", "product",
          "quantity", "amount", "tax_included", "requested_delivery_date", "salesperson",
          "factory_delivery_date", "remarks", "order_status")
AUTO_FIELDS = ("order_date", "supplier_name", "product", "quantity", "amount",
               "tax_included", "requested_delivery_date")
MANUAL_FIELDS = FIELDS[10:]
STATUSES = ("未出货", "部分出货", "已交货", "已出货", "已取消")
STATE_SCHEMA = "order-delivery-state:v1"
OUTPUT_NAME = "订单及交期报表.xlsx"


class OrderDeliveryBlockedError(ValueError):
    """业务或受控表结构阻断异常，携带面向用户的具体可操作提示。"""


def text(value):
    return str(value).strip() if isinstance(value, (str, int, float, Decimal)) and not isinstance(value, bool) else ""


def identity(value):
    # 不固定编号长度、前缀或后缀；模型负责依据正文解释身份。
    return text(value)


def row_key(row):
    sales, purchase = identity(row.get("sales_order_no")), identity(row.get("purchase_order_no"))
    return json.dumps([sales, purchase], ensure_ascii=False, separators=(",", ":")) if sales and purchase else None


def json_value(value):
    if isinstance(value, (date, datetime)):
        return value.date().isoformat() if isinstance(value, datetime) else value.isoformat()
    if isinstance(value, (Decimal, float)):
        return str(value)
    if isinstance(value, dict):
        return {str(k): json_value(v) for k, v in value.items()}
    if isinstance(value, (list, tuple)):
        return [json_value(v) for v in value]
    return value


def stable(value):
    return json.dumps(json_value(value), ensure_ascii=False, sort_keys=True, separators=(",", ":"))


def unknown(reason="来源未提供充分依据", kind="unresolved"):
    return {"status": "unknown", "value": None, "reason": reason, "kind": kind}


def field_result(raw, name=""):
    if isinstance(raw, dict):
        status = raw.get("status", "value" if raw.get("value") is not None else "unknown")
        if status == "empty":
            return {"status": "empty", "value": None, "reason": text(raw.get("reason"))}
        if status != "value":
            return unknown(text(raw.get("reason")) or "该字段无法唯一确定", raw.get("kind", "unresolved"))
        value, reason = raw.get("value"), text(raw.get("reason"))
    else:
        value, reason = raw, ""
    if value is None or value == "":
        return unknown(reason or "来源未提供该字段", "missing")
    try:
        if name in {"quantity", "amount"}:
            number = Decimal(str(value).replace(",", "").strip())
            if not number.is_finite():
                raise ValueError("非有限数值")
            value = format(number.normalize(), "f")
        elif name in {"order_date", "requested_delivery_date"}:
            if isinstance(value, datetime):
                value = value.date()
            if not isinstance(value, date):
                value = date.fromisoformat(str(value).strip())
            value = value.isoformat()
        elif name == "product" and isinstance(value, list):
            value = "/".join(dict.fromkeys(text(item) for item in value if text(item)))
        elif not isinstance(value, (str, int, float, Decimal)):
            return unknown(reason or "字段含多个解释或不支持的值")
        else:
            value = text(value)
    except (ValueError, TypeError, InvalidOperation):
        return unknown(reason or "字段尚不能表示为唯一的具体日期或数值")
    return {"status": "value", "value": value, "reason": reason}


def _normalize_mapping_location_item(raw):
    if isinstance(raw, (list, tuple)):
        if len(raw) != 1:
            return None
        raw = raw[0]
    if not isinstance(raw, dict):
        return None
    normalized = {}
    sheet = raw.get("sheet", raw.get("worksheet_name"))
    if isinstance(sheet, str) and sheet:
        normalized["sheet"] = sheet
    cell_range = raw.get("cell_range", raw.get("cell"))
    if isinstance(cell_range, str) and cell_range.strip():
        normalized["cell_range"] = cell_range.strip()
    page = raw.get("page_number", raw.get("page"))
    if type(page) is int and page > 0:
        normalized["page_number"] = page
    region = raw.get("region")
    if isinstance(region, str) and region.strip():
        normalized["region"] = region.strip()
    return normalized or None


def _normalize_mapping_locations(raw):
    if not isinstance(raw, dict):
        return {}
    normalized = {}
    for key in ("customer_code", "effective_date", "salesperson"):
        item = _normalize_mapping_location_item(raw.get(key))
        if item is not None:
            normalized[key] = item
    return normalized


def _issue_locations_from_mapping(item):
    if not isinstance(item, dict):
        return []
    raw_locs = item.get("locations")
    if isinstance(raw_locs, dict):
        return [loc for loc in (_normalize_mapping_location_item(v) for v in raw_locs.values()) if loc]
    if isinstance(raw_locs, (list, tuple)):
        return list(raw_locs)
    raw_refs = item.get("source_refs")
    return list(raw_refs) if isinstance(raw_refs, (list, tuple)) else []


def mapping_has_locations(mapping):
    if not isinstance(mapping, dict):
        return False
    locs = mapping.get("locations")
    if not isinstance(locs, dict):
        return False
    return all(isinstance(locs.get(key), dict) and bool(locs.get(key))
               for key in ("customer_code", "effective_date"))


def has_unlocated_uncertain_sales_mapping(payload):
    if not isinstance(payload, dict):
        return False
    mappings = payload.get("sales_mappings")
    if not isinstance(mappings, list):
        return False
    return any(isinstance(item, dict) and bool(item.get("uncertain")) and not mapping_has_locations(item)
               for item in mappings)


def _extract_workbook_material(material):
    content = getattr(material, "content", None)
    if not isinstance(content, str):
        return None
    lines = content.splitlines()
    if not lines or lines[0] != "WORKBOOK_SOURCE_BEGIN":
        return None
    end_idx = next((idx for idx, line in enumerate(lines) if line == "WORKBOOK_SOURCE_END"), None)
    if end_idx is None:
        return None
    if end_idx == len(lines) - 1 and type(material) is AITextMaterial:
        return material
    return AITextMaterial(material.source_name, "\n".join(lines[: end_idx + 1]))


def _cell_fact_text(fact):
    if fact is None or fact.value_text is None or fact.value_type in {"CACHED_RESULT_MISSING", "ERROR"}:
        return None
    if fact.value_type == "STRING":
        try:
            decoded = json.loads(fact.value_text)
        except json.JSONDecodeError:
            return None
        return decoded if isinstance(decoded, str) else None
    return str(fact.value_text)


def _is_blank_cell_fact(fact):
    if fact is None:
        return True
    if fact.is_formula:
        return False
    if fact.value_type == "STRING" and fact.value_text is not None:
        try:
            decoded = json.loads(fact.value_text)
        except json.JSONDecodeError:
            return False
        return isinstance(decoded, str) and not decoded.strip()
    return False


def _workbook_nonempty_merged_ranges(workbook_material, facts):
    ranges_by_sheet = {}
    current = None
    in_merged = False
    for line in workbook_material.content.splitlines():
        if line.startswith("WORKSHEET_NAME "):
            try:
                current = json.loads(line[len("WORKSHEET_NAME "):])
            except (ValueError, TypeError):
                current = None
        elif line == "MERGED_RANGES_BEGIN":
            in_merged = True
        elif line == "MERGED_RANGES_END":
            in_merged = False
        elif in_merged and current is not None and ":" in line:
            first, last = line.split(":", 1)
            try:
                start = validate_cell_coordinate(first)
                end = validate_cell_coordinate(last)
            except (ValueError, TypeError):
                continue
            if start[0] <= end[0] and start[1] <= end[1] and (current, first) in facts:
                if not _is_blank_cell_fact(facts[(current, first)]):
                    ranges_by_sheet.setdefault(current, []).append((start[0], start[1], end[0], end[1]))
    return ranges_by_sheet


def _single_excel_cell(loc):
    if not isinstance(loc, dict):
        return None
    sheet = loc.get("sheet", loc.get("worksheet_name"))
    cell = loc.get("cell_range", loc.get("cell"))
    if not isinstance(sheet, str) or not sheet or not isinstance(cell, str):
        return None
    coord = cell.strip()
    try:
        row, col = validate_cell_coordinate(coord)
    except (ValueError, TypeError):
        return None
    return sheet, coord, row, col


def verify_blank_effective_dates(payload, material):
    """回读 Excel 原表核实空白生效日期映射；任一条件不满足或非 Excel 时保持模型原判。"""
    value = copy.deepcopy(payload)
    mappings = value.get("sales_mappings")
    if not isinstance(mappings, list) or not mappings:
        return value
    workbook_material = _extract_workbook_material(material)
    if workbook_material is None:
        return value
    try:
        facts = workbook_cell_facts(workbook_material, allow_empty=True)
        names = set(workbook_worksheet_names(workbook_material))
        extents = {sheet: workbook_declared_extent(workbook_material, sheet, facts) for sheet in names}
    except (ValueError, TypeError, KeyError, AttributeError):
        return value
    nonempty_merged = _workbook_nonempty_merged_ranges(workbook_material, facts)
    for item in mappings:
        if not isinstance(item, dict):
            continue
        if item.get("effective_date") is not None or item.get("uncertain") is not True:
            continue
        locs = item.get("locations")
        if not isinstance(locs, dict):
            continue
        cust_cell = _single_excel_cell(locs.get("customer_code"))
        date_cell = _single_excel_cell(locs.get("effective_date"))
        if cust_cell is None or date_cell is None:
            continue
        cust_sheet, cust_coord, _, _ = cust_cell
        date_sheet, date_coord, date_row, date_col = date_cell
        if cust_sheet not in names or date_sheet != cust_sheet:
            continue
        cust_text = _cell_fact_text(facts.get((cust_sheet, cust_coord)))
        expected_code = identity(item.get("customer_code"))
        if cust_text is None or not expected_code or cust_text.strip().casefold() != expected_code.casefold():
            continue
        max_row, max_col = extents.get(date_sheet, (0, 0))
        if not (1 <= date_row <= max_row and 1 <= date_col <= max_col):
            continue
        if not _is_blank_cell_fact(facts.get((date_sheet, date_coord))):
            continue
        if any(r1 <= date_row <= r2 and c1 <= date_col <= c2
               for r1, c1, r2, c2 in nonempty_merged.get(date_sheet, ())):
            continue
        item["uncertain"] = False
        item["blank_effective_date_verified"] = True
    return value


def normalize_payload(raw):
    if not isinstance(raw, dict):
        raise ValueError("模型返回内容应为一个 JSON 对象")
    raw_orders = raw.get("orders", raw.get("purchase_orders", []))
    raw_mappings = raw.get("sales_mappings", [])
    if not isinstance(raw_orders, list) or not isinstance(raw_mappings, list):
        raise ValueError("模型返回的订单和销售映射应为列表")
    result = {"orders": [], "sales_mappings": [], "issues": list(raw.get("issues", [])) if isinstance(raw.get("issues"), list) else []}
    for item in raw_orders:
        if not isinstance(item, dict):
            result["issues"].append({"level": "important", "category": "identity", "kind": "uncertain",
                                     "title": "订单内容无法读取，未形成报表行",
                                     "reason": "一项订单内容无法读取，未建立该行",
                                     "program_generated": True})
            continue
        order = {name: identity(item.get(name)) for name in ("sales_order_no", "purchase_order_no", "customer_code")}
        if not row_key(order):
            result["issues"].append({"level": "important", "category": "identity", "kind": "missing",
                                     "title": "缺少销售订单号或采购订单号，本条未写入报表",
                                     "locations": item.get("source_refs", []),
                                     "reason": "缺少可靠销售订单号或采购订单号，未建立该行",
                                     "sales_order_no": order["sales_order_no"], "purchase_order_no": order["purchase_order_no"]})
            continue
        order["fields"] = {name: field_result(item.get("fields", item).get(name), name) for name in AUTO_FIELDS}
        order["source_refs"] = item.get("source_refs", [])
        order["field_source_refs"] = {name: raw_field.get("locations", raw_field.get("source_refs", []))
                                     for name, raw_field in item.get("fields", {}).items()
                                     if isinstance(raw_field, dict)}
        result["orders"].append(order)
    for item in raw_mappings:
        if not isinstance(item, dict) or not identity(item.get("customer_code")):
            result["issues"].append({"level": "general", "category": "supplement", "kind": "missing",
                                     "title": "销售映射缺少客户代码",
                                     "locations": _issue_locations_from_mapping(item),
                                     "reason": "销售映射缺少客户代码，未采用该条",
                                     "action": "请核对「销售基础资料」中的客户编号列。",
                                     "program_generated": True})
            continue
        raw_effective = item.get("effective_date")
        effective = raw_effective
        uncertain = bool(item.get("uncertain", False))
        if effective:
            try:
                effective = date.fromisoformat(text(effective)).isoformat()
            except ValueError:
                uncertain = True
                effective = None
                result["issues"].append({"level": "general", "category": "supplement", "kind": "uncertain",
                                         "title": "销售映射生效日期格式异常",
                                         "locations": _issue_locations_from_mapping(item),
                                         "reason": f"客户 {identity(item['customer_code'])} 的生效日期「{text(raw_effective)}」不是有效日期，该客户销售映射待核对",
                                         "action": "请检查「销售基础资料」中的生效日期格式（YYYY-MM-DD）。",
                                         "program_generated": True})
        # 仅保留显式白名单字段，绝不从模型 JSON 复制已核实标记。
        mapping_entry = {
            "customer_code": identity(item["customer_code"]),
            "effective_date": effective or None,
            "salesperson": field_result(item.get("salesperson")),
            "uncertain": uncertain,
        }
        mapping_locations = _normalize_mapping_locations(item.get("locations"))
        if mapping_locations:
            mapping_entry["locations"] = mapping_locations
        result["sales_mappings"].append(mapping_entry)
    result["role"] = text(raw.get("role")) or ("mixed" if result["orders"] and result["sales_mappings"] else
                         "purchase_order" if result["orders"] else "sales_mapping" if result["sales_mappings"] else "")
    return result


def field_identity(field):
    return (field["status"], stable(field["value"]))


def combine_orders(items):
    first = items[0]
    combined = {key: first.get(key, "") for key in ("sales_order_no", "purchase_order_no")}
    customers = {item.get("customer_code") for item in items if item.get("customer_code")}
    combined["customer_code"] = next(iter(customers)) if len(customers) == 1 else ""
    combined["fields"] = {}
    for name in AUTO_FIELDS:
        values = [item["fields"][name] for item in items]
        definite = [value for value in values if value["status"] != "unknown"]
        if not definite or any(value["status"] == "unknown" and value.get("kind") != "missing" for value in values):
            # 真正的歧义/冲突不能被另一来源掩盖；单纯缺项可由另一可靠来源补全。
            reasons = list(dict.fromkeys(value["reason"] for value in values if value["status"] == "unknown"))
            combined["fields"][name] = unknown("；".join(reasons))
        elif len({field_identity(value) for value in definite}) > 1:
            combined["fields"][name] = unknown("当前有效材料对同一订单给出冲突值")
        else:
            combined["fields"][name] = copy.deepcopy(definite[0])
    return combined


def business_identity(order):
    return stable({"customer_code": order["customer_code"],
                   "fields": {name: field_identity(value) for name, value in order["fields"].items()}})


def customer_code_for(row, fact, mappings):
    if fact and fact.get("customer_code"):
        return fact["customer_code"]
    # 历史表没有原PO：仅与实际基础档中的客户编号作明确前缀匹配，不猜固定长度。
    candidates = {m["customer_code"] for m in mappings
                  if identity(row.get("sales_order_no")).casefold().startswith(m["customer_code"].casefold())}
    return next(iter(candidates)) if len(candidates) == 1 else ""


def select_salesperson(mappings, customer, order_date):
    if not customer:
        return unknown("无法可靠确定客户代码")
    relevant = [m for m in mappings if m["customer_code"].casefold() == customer.casefold()]
    if any(m.get("uncertain") for m in relevant):
        return unknown("该客户销售映射尚有未消解内容")
    try:
        event = date.fromisoformat(text(order_date)) if order_date else None
    except ValueError:
        event = None
    dated = [m for m in relevant if m["effective_date"] and event
             and date.fromisoformat(m["effective_date"]) <= event]
    if dated:
        latest = max(m["effective_date"] for m in dated)
        selected = [m for m in dated if m["effective_date"] == latest]
    else:
        selected = [m for m in relevant if m["effective_date"] is None]
    if not selected:
        return unknown("没有适用于本行下单日期的销售映射")
    values = [m["salesperson"] for m in selected]
    if len({field_identity(value) for value in values}) != 1:
        return unknown("同一优先级存在多个不同销售映射")
    return copy.deepcopy(values[0])


def mapping_groups(mappings):
    groups = {}
    for item in mappings:
        groups.setdefault(item["customer_code"].casefold(), set()).add(stable({
            "effective_date": item["effective_date"], "uncertain": item.get("uncertain", False),
            "salesperson": field_identity(item["salesperson"])}))
    return groups


def merge_rows(current_rows, saved_rows, prior_facts, orders, mappings, prior_mappings, history_rows=()):
    rows = copy.deepcopy(current_rows)
    positions = {row_key(row): i for i, row in enumerate(rows)}
    saved = {row_key(row): row for row in saved_rows}
    history_keys = set()
    added, updated, restored = set(), set(), set()
    for row in history_rows:
        key = row_key(row)
        history_keys.add(key)
        if key in positions:
            if rows[positions[key]] != row:
                rows[positions[key]] = copy.deepcopy(row)
                updated.add(key)
        else:
            positions[key] = len(rows)
            rows.append(copy.deepcopy(row))
            added.add(key)
    grouped = {}
    for order in orders:
        grouped.setdefault(row_key(order), []).append(order)
    facts = copy.deepcopy(prior_facts)
    warnings = []
    old_maps, new_maps = mapping_groups(prior_mappings), mapping_groups(mappings)
    changed_customers = {key for key in old_maps.keys() | new_maps.keys() if old_maps.get(key) != new_maps.get(key)}
    touched = set()
    for key, items in grouped.items():
        fact = combine_orders(items)
        previous = prior_facts.get(key)
        trigger = previous is None or business_identity(previous) != business_identity(fact) or key in history_keys
        was_existing = key in positions or key in saved
        if key not in positions:
            positions[key] = len(rows)
            if key in saved:
                rows.append(copy.deepcopy(saved[key]))
                restored.add(key)
            else:
                rows.append({name: None for name in FIELDS})
                added.add(key)
                trigger = True
        row = rows[positions[key]]
        before = copy.deepcopy(row)
        if trigger:
            row["sales_order_no"], row["purchase_order_no"] = fact["sales_order_no"], fact["purchase_order_no"]
            for name, value in fact["fields"].items():
                if value["status"] == "value":
                    row[name] = value["value"]
                elif value["status"] == "empty":
                    row[name] = None
            touched.add(key)
        # 即使材料复用，仍报告未消解字段，并明确旧值未重新核实。
        for name, value in fact["fields"].items():
            if value["status"] == "unknown":
                warnings.append({"key": key, "field": name, "reason": value["reason"],
                                 "action": "保留原值、未更新" if was_existing else "新增留空"})
        facts[key] = fact
        if before != row and key not in added and key not in restored:
            updated.add(key)
    for row in rows:
        key = row_key(row)
        fact = facts.get(key)
        customer = customer_code_for(row, fact, mappings)
        refresh = key in touched or key in history_keys or customer.casefold() in changed_customers
        if not refresh:
            continue
        # 有PO事实时使用它的下单日期；不拿人工改过的当前表值冒充来源日期。
        event = fact["fields"]["order_date"]["value"] if fact and fact["fields"]["order_date"]["status"] == "value" else None
        if fact is None:
            event = row.get("order_date")
        value = select_salesperson(mappings, customer, event)
        before = row.get("salesperson")
        if value["status"] != "unknown":
            row["salesperson"] = value["value"]
        else:
            warnings.append({"key": key, "field": "salesperson", "reason": value["reason"],
                             "action": "新增留空" if key in added else "保留原值、未更新"})
        if before != row.get("salesperson") and key not in added and key not in restored:
            updated.add(key)
    return rows, facts, warnings, {"added": len(added), "updated": len(updated - added - restored),
                                  "restored": len(restored)}
