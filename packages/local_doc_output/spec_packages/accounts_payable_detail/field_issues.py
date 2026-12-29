"""可选的字段疑点快照；只更新事项，不解释自由文字或改写业务值。"""
from __future__ import annotations

import copy


FIELD_ISSUE_FIELDS = frozenset({"supplier", "sales_order", "payment_header"})
# 原文复核可对模型识别的任一列提事项（方案 2.4，如正文金额与附件金额不同）；字段核验、分歧核对仍只覆盖上面三列。
REVIEW_ISSUE_FIELDS = FIELD_ISSUE_FIELDS | frozenset({
    "invoice", "po", "account", "payee", "amount", "currency", "payment_time", "fee_type", "bank", "branch"})


def apply_field_issues(row, payload, covered_fields):
    """原地更新覆盖字段的事项，未提供或不能完整绑定的返回保持原状。

    明确的列表是本阶段覆盖字段的当前快照；空列表也只清除覆盖字段。
    条目越界或结构不完整时只跳过该条，其余条目照常生效；全部条目不可用时
    保持原状。旧事项同时涉及多个字段时，其未覆盖部分继续保留。
    """
    covered = set(covered_fields) & REVIEW_ISSUE_FIELDS
    if not covered or not isinstance(payload, list):
        return row
    current = []
    for issue in payload:
        if not isinstance(issue, dict):
            continue
        fields = issue.get("fields")
        reason = issue.get("reason")
        if (not isinstance(fields, list) or not fields
                or any(not isinstance(field, str) or field not in covered for field in fields)
                or not isinstance(reason, str) or not reason.strip()):
            continue
        source, quote = issue.get("source"), issue.get("quote")
        if any(value is not None and not isinstance(value, str) for value in (source, quote)):
            continue
        current.append({"fields": list(dict.fromkeys(fields)), "reason": reason,
                        "source": source if source is not None else "",
                        "quote": quote if quote is not None else ""})
    if payload and not current:
        # 列表非空却没有一项可用：不当作“事项已解决”，保持原状。
        return row
    previous = row.get("_field_issues", [])
    if not isinstance(previous, list):
        return row
    retained = []
    for issue in previous:
        if (not isinstance(issue, dict) or not isinstance(issue.get("fields"), list)
                or any(not isinstance(field, str) for field in issue["fields"])):
            return row
        remaining = [field for field in issue["fields"] if field not in covered]
        if remaining:
            retained.append({**copy.deepcopy(issue), "fields": remaining})
    if retained or current:
        row["_field_issues"] = retained + current
    else:
        row.pop("_field_issues", None)
    return row
