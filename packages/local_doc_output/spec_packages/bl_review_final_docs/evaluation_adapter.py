"""BL 评测适配：把一次运行的 C1 诊断投影成按字段计分用的 {字段路径: FieldResult}。

字段路径：
- ``<PL文件>!<行ID>.<C1列名>``：报关明细交换每行每列（行ID 即 ``<PL工作表>!<行号>``，跨次稳定）；
- ``<PL文件>.header.<字段>``：报关表头交换；
- ``<PL文件>.total.<指标>``：产品数量、箱数、报关金额按币种的合计，以及包装组托数、净毛重、材积
  （按包装组只计一次，与 C1 合同 §2.1 读取规则一致）。任一行该值未知时合计为空。

状态取自本次字段状态台账：通过／待复核／缺失／冲突；合计在任一成员非“通过”时为待复核。只读诊断。
"""
from __future__ import annotations

from decimal import Decimal, InvalidOperation

from local_doc_output.extraction.evaluation import FieldResult

SKIP = frozenset({"行ID", "PL工作表", "PL行号", "待补与冲突", "字段来源"})
GROUP_METRICS = ("包装组托数", "包装组净重kg", "包装组毛重kg", "包装组材积m3")
ROW_METRICS = ("产品数量", "箱数")


def _number(value):
    try:
        return Decimal(str(value).replace(",", ""))
    except (InvalidOperation, TypeError, ValueError):
        return None


def _text(number):
    return None if number is None else format(number.normalize(), "f")


def c1_fields(diagnostics):
    result = {}
    for part in diagnostics.get("c1") or []:
        name = part.get("source") or "PL"
        states = {s["path"]: s["status"] for s in (part.get("field_states") or {}).get("open", [])}
        rows = part.get("rows") or []

        def status(row, key):
            return states.get(f"{name}!{row.get('行ID')}.{key}", "passed")

        for row in rows:
            for key, value in row.items():
                if key in SKIP:
                    continue
                result[f"{name}!{row.get('行ID')}.{key}"] = FieldResult(value, status(row, key))
        for key, value in (part.get("header") or {}).items():
            result[f"{name}.header.{key}"] = FieldResult(value, "passed")

        def total(values, members):
            known = [v for v in values if v is not None]
            value = None if not values or len(known) != len(values) else sum(known, Decimal(0))
            flagged = any(status(row, key) != "passed" for row, key in members)
            return FieldResult(_text(value), "review" if flagged else "missing" if value is None else "passed")

        for key in ROW_METRICS:
            result[f"{name}.total.{key}"] = total([_number(r.get(key)) for r in rows], [(r, key) for r in rows])
        by_currency = {}
        for row in rows:
            if row.get("报关金额") not in (None, ""):
                by_currency.setdefault(row.get("币种") or "?", []).append(row)
        for currency, members in sorted(by_currency.items()):
            result[f"{name}.total.报关金额.{currency}"] = total([_number(r.get("报关金额")) for r in members],
                                                             [(r, "报关金额") for r in members])
        firsts = {}
        for row in rows:
            group = row.get("包装组ID")
            if group and group not in firsts:
                firsts[group] = row
        for key in GROUP_METRICS:
            members = list(firsts.values())
            result[f"{name}.total.{key}"] = total([_number(r.get(key)) for r in members], [(r, key) for r in members])
    return result
