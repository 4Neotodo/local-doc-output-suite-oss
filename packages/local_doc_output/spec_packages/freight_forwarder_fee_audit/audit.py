"""货代核价与按原额归并的费用。"""
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
from decimal import Decimal
import json

from .allocation import allocate_bill
from .recognition import (
    Problem, as_dict, as_list, ask_with_reask, compact, decimal, filename_ref, load_prompt, money_text,
)
from .notices import fee_text, money, notice


def combine_tax(bill):
    """把单列金额纳入所属费用。只有一个币种内的同类费用可共用类别，整笔税款只计一次。"""
    fees = [f for f in bill["items"] if not f["tax_line"]]
    for tax in (f for f in bill["items"] if f["tax_line"]):
        same_currency = [f for f in fees if f["currency"] == tax["currency"] and not f["tax_line"]]
        owner = next((f for f in same_currency if f["item_id"] == tax["tax_for"]), None)
        if owner is None and len(same_currency) == 1:
            owner = same_currency[0]
        if owner is not None:
            owner.setdefault("amount_before_components", owner["amount"])
            owner.setdefault("components", []).append({"name": tax["raw_name"], "amount": tax["amount"],
                                                       "ref": tax["amount_ref"], "item_id": tax["item_id"],
                                                       "amount_bound": tax.get("amount_bound")})
            owner["amount"] = money_text(Decimal(owner["amount"]) + Decimal(tax["amount"]))
            continue
        categories = {f["category"] for f in same_currency}
        if len(categories) == 1:
            tax["category"] = next(iter(categories))
        elif categories:
            tax["category"] = "非报关"
            bill["bill_notices"].append(notice(
                "一般", "单列的税款分不清属于哪项收费",
                f"单列的税款 {money(tax['amount'], tax['currency'])}分不清属于哪项收费，整笔算进了非报关费用。",
                [tax["amount_ref"]], action="请对照原单核对；不对的，在请款单上改。"))
        fees.append(tax)
    bill["items"] = fees


def _duplicates(bills, excluded=()):
    indexed = defaultdict(list)
    excluded_by_id = {bill["bill_id"]: bill for bill in excluded}

    def body_number(bill_id, field):
        return field.get("v") and field.get("ref") and not filename_ref(bill_id, field["ref"])

    for bill in bills:
        vendor = compact(bill["vendor_short"])
        amounts = tuple(sorted((code, decimal(amount)) for code, amount in bill["amounts"].items()))
        if not vendor or not amounts or any(not code or amount is None for code, amount in amounts):
            continue
        bill_id = bill["bill_id"]
        identifiers = {compact(bill[k]["v"]) for k in ("bill_no", "transport_ref") if body_number(bill_id, bill[k])}
        # R8 的运输单号角色还包括订舱号和工作号，提单号以正文的 transport_ref 为据。
        # 留存答复明确标作“提单号”的键仍按其原角色处理。
        identifiers.update(compact(key["v"]) for key in bill.get("keys", [])
                           if key.get("role") in ("原单号", "提单号") and body_number(bill_id, key))
        for ident in identifiers:
            indexed[(vendor, ident, amounts)].append(bill)
    seen = set()
    for matched in indexed.values():
        if len(matched) < 2:
            continue
        identity = tuple(b["bill_id"] for b in matched)
        if identity not in seen:
            seen.add(identity)
            for b in matched:
                names = [other["source_name"] for other in matched if other is not b]
                others = "、".join(f"《{name}》" for name in names)
                omitted = excluded_by_id.get(b["bill_id"])
                if omitted is not None:
                    omitted["reason"] = f"{omitted['reason'].rstrip('。')}。与 {'、'.join(names)} 疑似重复。"
                    omitted["possible_duplicates"] = others
                else:
                    b["bill_notices"].append(notice(
                        "重要", "疑似重复原单", f"和{others}的货代、单号和金额都相同，可能是同一份账单。",
                        action="请核对是否重复请款。"))


def eligible_rules(bill, basis):
    # 规则有确切来源才参与核价。去除本单字节身份相同的来源。
    doc = basis.document or {}
    identical = {f.get("file_id") for f in doc.get("sources", []) if f.get("sha256") == bill["sha256"]}
    return {r["id"]: r for r in doc.get("rules", []) if r.get("source_check") == "通过" and r.get("refs")
            and not any(ref.split("!", 1)[0] in identical for ref in r["refs"])}


def _source_uncertainty(fee):
    if not fee.get("name_bound", True):
        return "未能从原单核实收费名称，请核对该项收费。"
    if not fee.get("amount_bound", True):
        return "未能从原单核实这笔金额，请核对该项收费。"
    if fee.get("currency_status") == "待复核":
        return "未能从原单核实币种，请核对该项收费。"
    return None


def _readable_opinion(text):
    """保留核价依据和结论，使用经办人能识别的费用用语。"""
    for original, plain in (
        ("计价单位unit_ref为空", "未能从原单确认计价单位"),
        ("unit_ref 为空", "未能从原单确认计价单位"),
        ("unit_ref为空", "未能从原单确认计价单位"),
        ("unit_ref 缺失", "未能从原单确认计价单位"),
        ("unit_ref", "计价单位出处"),
        ("amount_ref", "收费金额出处"),
        ("price_ref", "单价出处"),
        ("quantity_ref", "数量出处"),
        ("无法确立分母", "无法确认按什么单位计费"),
        ("无法确认分母", "无法确认按什么单位计费"),
        ("可回读且独立于本单的收费依据", "可用于核价的其他收费记录"),
        ("已回读原件", "已从原单核实"),
        ("已回读为", "核对原单后确认为"),
        ("无法回读", "未能从原单核实"),
        ("不可回读", "未能从原单核实"),
        ("回读", "核对"),
        ("不得给OK或NO", "暂不能判断费用是否合理"),
        ("不可判OK/NO", "暂不能判断费用是否合理"),
        ("OK/NO", "费用是否合理"),
        ("OK 或 NO", "费用是否合理"),
        ("OK或NO", "费用是否合理"),
        ("原格金额", "原单金额"),
        ("原格", "原单"),
    ):
        text = text.replace(original, plain)
    return text


def apply_review(bills, rules, reply, *, settle=False):
    results = defaultdict(list)
    for v in map(as_dict, as_list(reply.get("items"))):
        results[(str(v.get("bill_id")), str(v.get("item_id")))].append(v)
    issues = []
    for bill in bills:
        conclusions = []
        eligible = rules[bill["bill_id"]]
        unverified_units = set(bill.get("unverified_unit_items") or ())
        for fee in bill["items"]:
            fid, iid = bill["bill_id"], fee["item_id"]
            if fee["tax_line"]:
                if settle:
                    fee.update(conclusion="", opinion="按原单列示的单列款项随所属费用列示。", basis_refs=[])
                continue
            uncertainty = _source_uncertainty(fee)
            if uncertainty:
                if settle:
                    fee.update(conclusion="待核", opinion=uncertainty, basis_refs=[])
                conclusions.append("待核")
                continue
            options = results[(fid, iid)]
            v = options[0] if len(options) == 1 else {}
            status = v.get("conclusion")
            refs = [r for r in as_list(v.get("basis_refs")) if isinstance(r, str)]
            error = None
            user_error = None
            unit_unverified = not fee["unit_ref"] and iid in unverified_units
            if len(options) != 1 or status not in ("OK", "NO", "待核"):
                error = "该收费项审核结果缺失或重复。"
                user_error = "未能取得该收费项的审核意见，请核对这笔收费。"
            elif status != "待核" and not fee["unit_ref"]:
                error = "原单未提供有出处的本票计价单位。"
                user_error = (
                    "该项计价单位未能从原单核实，暂不能判断费用是否合理，请核对。"
                    if unit_unverified
                    else "原单未写明该项计价单位，暂不能判断费用是否合理，请核对。"
                )
            elif status != "待核" and (not refs or not set(refs) <= eligible.keys()):
                error = "没有可回读且独立于本单的收费依据。"
                user_error = "没有可用于核价的其他历史单据或报价依据，请核对这笔收费。"
            if error:
                issues.append(Problem(("audit", fid, iid), f"{fid} 第 {iid} 项：{error}"))
                status, refs = "待核", []
            elif settle and unit_unverified:
                user_error = "该项计价单位未能从原单核实，暂不能判断费用是否合理，请核对。"
            if settle:
                sources = [ref for r in refs if r in eligible for ref in eligible[r]["refs"]]
                fee.update(conclusion=status, basis_refs=list(dict.fromkeys(sources)),
                           opinion=user_error or _readable_opinion(str(v.get("opinion") or "请核对这笔收费的计算依据。")))
            conclusions.append(status)
        if settle:
            bill["conclusion"] = "NO" if "NO" in conclusions else "待核" if not conclusions or "待核" in conclusions else "OK"
            bill["payment_splits"] = allocate_bill(bill)
    return issues


def _review(service, group, basis):
    rules = {b["bill_id"]: eligible_rules(b, basis) for b in group}
    payload = [{"bill_id": b["bill_id"], "vendor": b["vendor"], "route": b["route"],
                "source_name": b["source_name"], "bill_no": b["bill_no"], "transport_ref": b["transport_ref"],
                "business_date": b["business_date"], "bill_date": b["bill_date"], "container": b["container"],
                "dates": b["load_dates"], "items": [f for f in b["items"] if not f["tax_line"] and not _source_uncertainty(f)],
                "applicable_rule_ids": list(rules[b["bill_id"]])} for b in group]
    payload = [entry for entry in payload if entry["items"]]
    if not payload:
        apply_review(group, rules, {}, settle=True)
        return []
    unique = {k: v for dict_of_rules in rules.values() for k, v in dict_of_rules.items()}
    prompt = (load_prompt("05_fee_audit.txt") + "\n\n【本票收费】\n" + json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
              + "\n\n【可回读的基础档规则】\n" + json.dumps(list(unique.values()), ensure_ascii=False, separators=(",", ":")))
    records = []
    answer, _ = ask_with_reask(service, prompt, lambda data: apply_review(group, rules, data),
                               stage="分组核价", unit=group[0]["bill_id"], timeout=360, records=records)
    apply_review(group, rules, answer, settle=True)
    return records


def audit_bills(service, bills, basis, *, concurrency=1):
    groups = defaultdict(list)
    for b in bills:
        if b["full_container"]:
            customs = [f for f in b["items"] if f["category"] == "报关" and not f["tax_line"]]
            if customs:
                b["bill_notices"].append(notice(
                    "重要", "整柜原单里有报关费",
                    f"收了{'、'.join(map(fee_text, customs))}，可能与拖车行代报关或自报关重复。",
                    action="请核对是不是报关费、有没有重复收。",
                ))
        for account in b["accounts"]:
            missing = [label for k, label in (("name", "户名"), ("bank", "开户行"), ("number", "账号"))
                       if not account[k]["v"]]
            if missing:
                b["bill_notices"].append(notice(
                    "重要", "收款资料不全", "原单上没有读全，请款单上留空了",
                    each=[f"第 {account['index']} 个收款账户缺{'、'.join(missing)}"],
                    action="请对照原单补全后再付款。"))
            if account["private_no_invoice"]:
                b["bill_notices"].append(notice(
                    "一般", "收款账户是私人账户", "原单写明付到私人账户不能开票。", action="请核对付款和开票安排。"))
        combine_tax(b)
        groups[compact(b["vendor_short"]) or b["bill_id"]].append(b)
    with ThreadPoolExecutor(max_workers=min(max(1, concurrency), len(groups))) as pool:
        batches = list(pool.map(lambda g: _review(service, g, basis), groups.values()))
    return [rec for records in batches for rec in records]
