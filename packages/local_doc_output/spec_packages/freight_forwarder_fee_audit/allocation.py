"""源实现：对应通用模块。"""
from decimal import Decimal
from .recognition import money_text

class ConservationError(RuntimeError):
    """分摊或合计不守恒：程序缺陷，阻断并报错（basis_rule_spec §5.2）。"""


def split_equally(amount: Decimal, parts: int) -> list[Decimal]:
    if parts < 1:
        raise ValueError("分摊份数至少为 1")
    unit = Decimal(1).scaleb(min(-2, amount.normalize().as_tuple().exponent))
    return _split_units(amount, parts, unit)


def _split_units(amount: Decimal, parts: int, unit: Decimal) -> list[Decimal]:
    units = int((amount / unit).to_integral_exact())
    base, remainder = divmod(abs(units), parts)
    sign = -1 if units < 0 else 1
    return [sign * (base + (1 if index < remainder else 0)) * unit for index in range(parts)]


def account_for(fee, accounts):
    compatible = [a for a in accounts if a["currency"] == fee["currency"]]
    chosen = next((a for a in compatible if a["index"] == fee["account_index"]), None)
    if chosen is None and len(compatible) == 1:
        chosen = compatible[0]
    return chosen


def allocate_bill(bill):
    """每项金额只分一次。相同抬头按出货原顺序去重，尾差采用月结拖车的规则。"""
    split = {}
    for item in bill["items"]:
        if not item["currency"]:
            continue
        group = item["item_id"] if item.get("business_key") else "整单"
        payers = bill["item_payers"].get(group) or bill["payers"]
        amount = Decimal(item["amount"])
        account = account_for(item, bill["accounts"])
        for payer, share in zip(payers, split_equally(amount, len(payers))):
            key = (payer, item["currency"])
            s = split.setdefault(key, {"payer": payer, "currency": item["currency"], "subtotal": Decimal(0),
                                       "customs_amount": Decimal(0), "non_customs_amount": Decimal(0),
                                       "payments": {}})
            category = "customs_amount" if item["category"] == "报关" else "non_customs_amount"
            s["subtotal"] += share
            s[category] += share
            idx = account["index"] if account else None
            payment = s["payments"].setdefault(idx, {"account_index": idx,
                "payee": (account["name"]["v"] if account else None), "amount": Decimal(0), "items": []})
            payment["amount"] += share
            payment["items"].append(item["raw_name"])
    for s in split.values():
        pays = list(s["payments"].values())
        if sum(p["amount"] for p in pays) != s["subtotal"]:
            raise ConservationError("请款金额与逐账户金额不相符")
        s["payments"] = [{**p, "amount": money_text(p["amount"])} for p in pays]
        for k in ("subtotal", "customs_amount", "non_customs_amount"):
            s[k] = money_text(s[k])
    for currency, total in bill["amounts"].items():
        if sum(Decimal(s["subtotal"]) for s in split.values() if s["currency"] == currency) != Decimal(total):
            raise ConservationError("原单原币金额与应付分摊不守恒")
    return list(split.values())
