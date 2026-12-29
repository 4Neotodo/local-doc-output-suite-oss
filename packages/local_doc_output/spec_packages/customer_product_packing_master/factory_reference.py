"""开票档中的实际工厂对应，按本次冻结的原件查证，不改写包装观察。"""
from __future__ import annotations

import json
from collections import defaultdict
from time import monotonic

from local_doc_output.ai_structuring import AITextRequest
from local_doc_output.source_materials import workbook_cell_facts

from .business import effective, record_key, stable
from .extraction import bound_text

MATERIAL_ID = "factory_billing_references"
CODE = "factory_code"
NAME = "factory_short_name"
_PROMPT = """这是用户提供的开票信息参考资料。请理解表头、分组和正文，只定位实际生产工厂的代码、简称及表中明确记录的别名。
开票主体、出口代理、报关公司可能与实际工厂不同；没有明确对应依据的主体不列为实际工厂。
只关联原文明确属于同一实际工厂的数据。每个值引用自己的单元格，并引用能说明主体角色或对应关系的表头或正文。"""
_FIELD = {"value": "原文中的值", "refs": [{"sheet": "原工作表", "cell": "原单元格"}]}
_CONTRACT = {"factories": [{"role": "actual_factory", "factory_code": _FIELD, "factory_short_name": _FIELD,
                            "aliases": [], "role_evidence": {"refs": _FIELD["refs"]}}]}


class FactoryReferenceExtractor:
    def __init__(self, descriptor, snapshot):
        self.descriptor = descriptor
        self.snapshot = snapshot

    def build_ai_request(self, source_materials):
        material, = source_materials
        self.facts = workbook_cell_facts(material)
        contract = json.dumps(_CONTRACT, ensure_ascii=False)
        return AITextRequest(f"{_PROMPT}\nJSON 结构：{contract}\naliases 中每一项采用相同的 value 和 refs 结构。\n{material.content}",
                             reasoning_effort="low", deadline_monotonic=monotonic() + 300)

    def parse_ai_response(self, response):
        start = response.content.find("{")
        if start < 0:
            raise ValueError("开票信息未返回对应关系")
        payload, _ = json.JSONDecoder().raw_decode(response.content[start:])
        if not isinstance(payload, dict) or not isinstance(payload.get("factories"), list):
            raise ValueError("开票信息未返回对应关系")
        rows, issues = [], []
        for row in payload["factories"]:
            if not isinstance(row, dict) or row.get("role") != "actual_factory":
                continue
            try:
                raw_fields = [row[CODE], row[NAME], row["role_evidence"]]
                aliases = row.get("aliases", [])
                if not isinstance(aliases, list):
                    raise ValueError("别名依据不完整")
                values = [bound_text(field, self.facts) for field in (*raw_fields, *aliases)]
                if not all(values):
                    raise ValueError("工厂对应缺少原文")
                fields = dict(zip((CODE, NAME, "role_evidence"), raw_fields))
                entry = {CODE: values[0], NAME: values[1], "aliases": values[3:],
                         "source": {"file": self.snapshot.source_name, "sha256": self.snapshot.sha256,
                                    "cells": {key: field["refs"] for key, field in fields.items()},
                                    "alias_cells": [field["refs"] for field in aliases]}}
            except (KeyError, TypeError, ValueError):
                issues.append("有一家工厂的代码或简称在原表里对不上，没有用它补工厂信息。")
                continue
            if entry not in rows:
                rows.append(entry)
        return {"rows": rows, "issues": sorted(set(issues))}


def with_saved_resolution(state, original, item):
    """供主表维护基线和候选输出共同调用，只应用与当前身份匹配的补值。"""
    saved = state.get("factory_resolutions", {}).get(original["id"])
    if not saved:
        return item
    values = item["values"]
    if saved["identity"] != [values.get(CODE), values.get(NAME)]:
        return item
    manual = state["manual_records"].get(record_key(original), {}).get("fields", {})
    for key, value in saved["filled"].items():
        if not values.get(key) and key not in manual:
            values[key] = value
    item["factory_reference_sources"] = saved["sources"]
    item["issues"] = sorted(set(item["issues"] + saved["issues"]))
    return item


def apply_factory_references(state, rows):
    if not rows:
        return
    by_code, by_name = defaultdict(list), defaultdict(list)
    for row in rows:
        by_code[row[CODE]].append(row)
        for name in (row[NAME], *row["aliases"]):
            by_name[name].append(row)

    resolutions = state.setdefault("factory_resolutions", {})
    for oid, original in state["observations"].items():
        item = effective(original, state["confirmations"], state["manual_records"])
        code, name = (item["values"].get(key) for key in (CODE, NAME))
        matches = by_code.get(code, []) + by_name.get(name, [])
        if not matches or item.get("excluded"):
            continue
        # Preserve evidence already used for this observation; it never supplies a new observation.
        previous = resolutions.get(oid, {})
        if previous.get("identity") != [code, name]:
            previous = {}
        unique = {stable(row): row for row in previous.get("sources", []) + matches}
        sources = list(unique.values())
        codes = {row[CODE] for row in sources if name in (row[NAME], *row["aliases"])}
        names = {row[NAME] for row in sources if row[CODE] == code}
        manual = state["manual_records"].get(record_key(original), {}).get("fields", {})
        filled, issues = {}, []
        if code and not name and NAME not in manual:
            if len(names) == 1:
                filled[NAME] = next(iter(names))
            elif previous.get("filled", {}).get(NAME):
                filled[NAME] = previous["filled"][NAME]
        if name and not code and len(codes) == 1 and CODE not in manual:
            filled[CODE] = next(iter(codes))
        if len(names) > 1 or len(codes) > 1 or (code and name and
                (codes != {code} or any(name not in (r[NAME], *r["aliases"]) for r in sources if r[CODE] == code))):
            issues.append("开票资料与当前工厂身份不一致或存在多个对应，请核对工厂对应依据。")
        resolutions[oid] = {"identity": [code, name], "filled": filled, "sources": sources, "issues": issues}
