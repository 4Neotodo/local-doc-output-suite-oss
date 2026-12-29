"""客户隔离、原始观察、单位换算及明确人工确认。数值均使用 Decimal。"""
from __future__ import annotations
import copy
import hashlib
import json
import re
from decimal import Decimal, InvalidOperation

SCHEMA = "customer-product-packing-master:v2"
V1_HEADERS = ("客户代码", "客户名称", "工厂代码", "客户产品型号", "产品描述", "包装口径", "每箱数量",
           "箱长(cm)", "箱宽(cm)", "箱高(cm)", "单箱净重(kg)", "单箱毛重(kg)", "单品托装数量",
           "托长(cm)", "托宽(cm)", "托高(cm)", "单托净重(kg)", "单托毛重(kg)",
           "来源文件", "来源SHA256", "来源工作表", "来源行", "来源单据号")
V1_FIELDS = ("customer_code", "customer_name", "factory_code", "product_model", "description", "basis",
          "carton_quantity", "carton_length", "carton_width", "carton_height", "carton_net", "carton_gross",
          "pallet_quantity", "pallet_length", "pallet_width", "pallet_height", "pallet_net", "pallet_gross",
          "source_file", "source_sha256", "source_sheet", "source_row", "document_number")
HEADERS = V1_HEADERS[:3] + ("工厂简称",) + V1_HEADERS[3:]
FIELDS = V1_FIELDS[:3] + ("factory_short_name",) + V1_FIELDS[3:]
DISPLAY_FIELDS = FIELDS[:6]
OBSERVATION_FIELDS = FIELDS[:19]
EXTRA_NUMERIC = ("carton_volume", "pallet_volume")
EXTRA_HEADERS = ("单箱材积(m³)", "单托材积(m³)")
NUMERIC = V1_FIELDS[6:18] + EXTRA_NUMERIC
IDENTITY = ("customer_code", "factory_code", "product_model", "description", "basis")
V1_CONFIRM_HEADERS = ("观察ID",) + V1_HEADERS[:5] + ("处理",)
V1_CONFIRM_FIELDS = ("observation_id",) + V1_FIELDS[:5] + ("action",)
CONFIRM_HEADERS = ("观察ID",) + HEADERS[:6] + ("处理",)
CONFIRM_FIELDS = ("observation_id",) + DISPLAY_FIELDS + ("action",)
FACTORS = {"cm": "1", "mm": "0.1", "m": "100", "in": "2.54", "ft": "30.48",
           "kg": "1", "g": "0.001", "lb": "0.45359237", "t": "1000",
           "m3": "1", "cm3": "0.000001", "ft3": "0.028316846592"}
UNIT_ALIASES = {"厘米": "cm", "公分": "cm", "毫米": "mm", "米": "m", "英寸": "in", "inch": "in",
                "inches": "in", "英尺": "ft", "feet": "ft", "千克": "kg", "公斤": "kg", "kgs": "kg",
                "克": "g", "磅": "lb", "lbs": "lb", "吨": "t", "кг": "kg", "см": "cm", "мм": "mm",
                "cbm": "m3", "m³": "m3", "м3": "m3", "м³": "m3", "立方米": "m3", "cm³": "cm3", "ft³": "ft3"}


def text(value):
    return "" if value is None else str(value).strip()


def stable(value):
    return json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(",", ":"), allow_nan=False)


def digest(value):
    return hashlib.sha256(stable(value).encode("utf-8")).hexdigest()


def decimal(value):
    if isinstance(value, bool):
        raise ValueError("数值不能是布尔值")
    try:
        result = Decimal(str(value).strip())
    except (InvalidOperation, ValueError):
        raise ValueError("不是有效数值") from None
    if not result.is_finite() or result <= 0:
        raise ValueError("数值必须为有限正数")
    return result


def number(value):
    return format(value, "f").rstrip("0").rstrip(".") if "." in format(value, "f") else format(value, "f")


def unit_name(unit):
    unit = text(unit).casefold()
    return UNIT_ALIASES.get(unit, unit)


def convert(value, unit, target):
    unit = unit_name(unit)
    allowed = ({"cm", "mm", "m", "in", "ft"} if target == "cm" else
               {"m3", "cm3", "ft3"} if target == "m3" else {"kg", "g", "lb", "t"})
    if unit not in allowed:
        raise ValueError("来源未明确可换算单位")
    return number(decimal(value) * Decimal(FACTORS[unit]))


def empty_state():
    return {"schema_version": SCHEMA, "materials": {}, "observations": {}, "confirmations": {},
            "confirmation_history": [], "manual_records": {}, "manual_history": []}


def record_key(observation):
    # Complete business values deduplicate across files; immutable source evidence remains separate.
    values = _identity_values(observation["values"])
    return digest({"values": values, "unresolved_source": observation["id"]
                   if any(not values.get(key) for key in IDENTITY) else None})


def _identity_values(values):
    # Preserve the exact pre-v2 hash payload and all saved observation/maintenance keys.
    return {key: value for key, value in values.items() if key != "factory_short_name"}


def observation_key(origin, values):
    # Stable source identity does not depend on transport name or how evidence was read.
    source = {key: origin.get(key) for key in ("sha256", "sheet", "row")}
    return digest({"source": source, "values": _identity_values(values)})


def validate_state(state):
    if isinstance(state, dict) and state.get("schema_version") == "customer-product-packing-master:v1":
        state["schema_version"] = SCHEMA
        state["manual_records"], state["manual_history"] = {}, []
    if (not isinstance(state, dict) or state.get("schema_version") != SCHEMA
            or any(not isinstance(state.get(key), dict) for key in ("materials", "observations", "confirmations"))
            or not isinstance(state.get("confirmation_history"), list)):
        raise ValueError("包装历史登记损坏，请在“结果”页的“历史版本与恢复”或“工作区管理”中恢复备份")
    for key, item in state["observations"].items():
        if (not isinstance(item, dict) or key != item.get("id") or not isinstance(item.get("values"), dict)
                or not isinstance(item.get("origin"), dict) or not isinstance(item.get("issues"), list)
                or not isinstance(item.get("transports"), list)):
            raise ValueError("包装观察登记不完整，请在“结果”页的“历史版本与恢复”中恢复已有备份")
    for item in state["materials"].values():
        if (not isinstance(item, dict) or not isinstance(item.get("observation_ids"), list)
                or any(oid not in state["observations"] for oid in item["observation_ids"])):
            raise ValueError("材料与观察登记不一致，请在“结果”页的“历史版本与恢复”中恢复备份")
    for key, item in state["observations"].items():
        if key != observation_key(item["origin"], item["values"]):
            raise ValueError("观察身份与内容不一致，请在“结果”页的“历史版本与恢复”中恢复备份")
    if any(key not in state["observations"] for key in state["confirmations"]):
        raise ValueError("确认登记引用不存在的观察，请在“结果”页的“历史版本与恢复”中恢复备份")
    if not isinstance(state.get("manual_records"), dict) or not isinstance(state.get("manual_history"), list):
        raise ValueError("人工维护登记损坏，请在“结果”页的“历史版本与恢复”中恢复备份")
    known = {record_key(item) for item in state["observations"].values()}
    for key, entry in state["manual_records"].items():
        if (key not in known or not isinstance(entry, dict) or not isinstance(entry.get("fields"), dict)
                or type(entry.get("excluded")) is not bool
                or any(field not in OBSERVATION_FIELDS + EXTRA_NUMERIC for field in entry["fields"])):
            raise ValueError("人工维护登记不完整，请在“结果”页的“历史版本与恢复”中恢复备份")
        for field, value in entry["fields"].items():
            if field in NUMERIC and value is not None:
                decimal(value)
    return state


def make_observation(values, *, origin, transport, raw, issues=()):
    clean = {key: text(values.get(key)) or None for key in OBSERVATION_FIELDS + EXTRA_NUMERIC}
    found = list(issues)
    for key in NUMERIC:
        if clean[key] is not None:
            try:
                clean[key] = number(decimal(clean[key]))
            except ValueError as exc:
                clean[key] = None
                label = HEADERS[FIELDS.index(key)] if key in FIELDS else EXTRA_HEADERS[EXTRA_NUMERIC.index(key)]
                found.append(f"{label}：{exc}，已留空")
    if clean["basis"] not in {"carton", "single_product_pallet", "mixed_pallet"}:
        clean["basis"] = None
        found.append("包装口径未确定")
    if clean["basis"] == "mixed_pallet":
        found.append("混托：整托材积和重量不分摊给单一产品")
    # origin uses a declared source only when complete; actual imported bytes remain in transports.
    observation_id = observation_key(origin, clean)
    return {"id": observation_id, "values": clean, "origin": copy.deepcopy(origin),
            "source_claims": [copy.deepcopy(origin)], "transports": [copy.deepcopy(transport)], "raw": copy.deepcopy(raw), "issues": sorted(set(found))}


def add_observation(state, observation):
    prior = state["observations"].get(observation["id"])
    if prior is None:
        observation["first_seen"] = len(state["observations"]) + 1
        state["observations"][observation["id"]] = observation
        return True
    alias = observation["values"].get("factory_short_name")
    if alias and alias != prior["values"].get("factory_short_name"):
        claims = prior.setdefault("factory_short_name_claims", [])
        for transport in observation["transports"]:
            claim = {"value": alias, "source": transport}
            if claim not in claims:
                claims.append(copy.deepcopy(claim))
    for claim in observation.get("source_claims", [observation["origin"]]):
        if claim not in prior.setdefault("source_claims", [copy.deepcopy(prior["origin"])]):
            prior["source_claims"].append(copy.deepcopy(claim))
    for entry in observation["transports"]:
        if entry not in prior["transports"]:
            prior["transports"].append(entry)
    return False


def apply_confirmations(state, commands):
    grouped = {}
    for command in commands:
        oid = text(command.get("observation_id"))
        if oid not in state["observations"]:
            raise ValueError("确认表中存在未知观察ID；请使用本工作区导出的待确认表")
        if command.get("action") not in {"补足身份", "排除"}:
            raise ValueError("确认表的处理栏只能填写“补足身份”或“排除”")
        logical = {key: text(command.get(key)) for key in CONFIRM_FIELDS}
        if oid in grouped and grouped[oid][0] != logical:
            raise ValueError("同一观察存在互相冲突的确认，请保留一项明确决定后重试")
        grouped[oid] = (logical, command["confirmation_source"])
    changed = 0
    for oid, (logical, source) in grouped.items():
        prior = state["confirmations"].get(oid)
        if prior and all(text(prior["decision"].get(key)) == value for key, value in logical.items()):
            continue
        entry = {"observation_id": oid, "decision": logical, "source": source,
                 "revision": len(state["confirmation_history"]) + len(state["manual_history"]) + 1}
        state["confirmations"][oid] = entry
        state["confirmation_history"].append(copy.deepcopy(entry))
        changed += 1
    return changed


def effective(observation, confirmations, manual_records=None):
    result = copy.deepcopy(observation)
    aliases = {claim["value"] for claim in result.get("factory_short_name_claims", [])}
    original_alias = result["values"].get("factory_short_name")
    if original_alias:
        aliases.add(original_alias)
    elif len(aliases) == 1:
        result["values"]["factory_short_name"] = next(iter(aliases))
    if len(aliases) > 1:
        result["issues"].append("同一来源行的工厂简称有不同声明：" + "、".join(sorted(aliases)) + "。请核对来源。")
    decision = confirmations.get(result["id"], {}).get("decision", {})
    result["excluded"] = decision.get("action") == "排除"
    result["confirmed"] = bool(decision)
    for key in CONFIRM_FIELDS[1:-1]:
        if text(decision.get(key)):
            result["values"][key] = text(decision[key])
    manual = (manual_records or {}).get(record_key(observation))
    if manual:
        result["values"].update(manual["fields"])
        # A newly submitted identity decision supersedes earlier edits to that field.
        # Re-importing an unchanged decision is a no-op; later manual edits still win.
        revision = confirmations.get(result["id"], {}).get("revision", 0)
        for key in CONFIRM_FIELDS[1:-1]:
            if text(decision.get(key)) and revision > manual.get("field_revisions", {}).get(key, 0):
                result["values"][key] = text(decision[key])
        result["excluded"] = result["excluded"] or manual["excluded"]
        result["manually_maintained"] = True
    display_revisions = {}
    for key in ("customer_name", "factory_short_name"):
        if text(decision.get(key)):
            display_revisions[key] = confirmations[result["id"]].get("revision", 0)
        if manual and key in manual["fields"]:
            display_revisions[key] = max(display_revisions.get(key, 0), manual.get("field_revisions", {}).get(key, 0))
    result["display_revisions"] = display_revisions
    return result


def eligibility(item):
    values = item["values"]
    if item.get("excluded"):
        return "人工排除"
    if values.get("basis") == "mixed_pallet":
        return "混托，不可作为单品托盘依据"
    missing = [HEADERS[FIELDS.index(key)] for key in IDENTITY if not text(values.get(key))]
    if missing:
        return "待补足：" + "、".join(missing)
    prefix = "carton" if values["basis"] == "carton" else "pallet"
    net, gross = values.get(prefix + "_net"), values.get(prefix + "_gross")
    if net and gross and decimal(net) > decimal(gross):
        return "净重大于毛重，待核原件"
    dims = [values.get(prefix + "_" + axis) for axis in ("length", "width", "height")]
    volume = values.get(prefix + "_volume")
    if volume and all(dims):
        geometry = decimal(dims[0]) * decimal(dims[1]) * decimal(dims[2]) / Decimal("1000000")
        if abs(decimal(volume) - geometry) > Decimal("0.000001"):
            return "原文材积与尺寸计算有差异，待核口径"
    if not values.get(prefix + "_quantity"):
        return "缺少装量，不能换算单品值"
    dimensions = bool(values.get(prefix + "_volume")) or all(values.get(prefix + "_" + axis) for axis in ("length", "width", "height"))
    weight = bool(values.get(prefix + "_gross"))
    if not dimensions and not weight:
        return "缺少完整尺寸/材积和毛重，仅保留观察"
    return "可参考" if dimensions and weight else "部分可参考；缺值留空"


def product_key(item):
    return stable([text(item["values"].get(key)) for key in IDENTITY])


def summaries(observations):
    groups = {}
    names_by_factory = {}
    for item in observations:
        factory = item["values"].get("factory_code")
        alias = item["values"].get("factory_short_name")
        if factory and alias and not item.get("excluded"):
            names_by_factory.setdefault(factory, set()).add(alias)
        status = eligibility(item)
        if item.get("excluded") or item["values"].get("basis") == "mixed_pallet":
            continue
        if any(not item["values"].get(field) for field in IDENTITY):
            continue
        if not status.startswith(("可参考", "部分可参考")) and not item.get("manually_maintained"):
            continue
        identity = product_key(item)
        variant = stable([item["values"].get(key) for key in NUMERIC])
        groups.setdefault(identity, {}).setdefault(variant, []).append(item)
    result = []
    for identity in sorted(groups):
        variants = groups[identity]
        for variant in sorted(variants):
            records = variants[variant]
            values = dict(records[0]["values"])
            for field in ("customer_name", "factory_short_name"):
                # A saved explicit edit (including a blank) takes precedence. Otherwise
                # retain the first sourced display value when another source is added.
                choices = [item for item in records if item["values"].get(field) or field in item.get("display_revisions", {})]
                if choices:
                    chosen = min(choices, key=lambda item: (
                        -item.get("display_revisions", {}).get(field, -1), item.get("first_seen", 0), item["id"]))
                    values[field] = chosen["values"].get(field)
            status = "历史包装有差异；请选择适用记录" if len(variants) > 1 else eligibility(records[0])
            if len(names_by_factory.get(values.get("factory_code"), ())) > 1:
                status += "；同一工厂代码有多个简称，请核对产品包装明细中的来源"
            result.append({"values": values, "records": records, "conflict": len(variants) > 1, "status": status})
    return result


def customer_filename(customer):
    safe = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", customer).strip(" .")[:45] or "客户"
    return f"客户_{safe}_{digest(customer)[:10]}_产品包装基础表.xlsx"
