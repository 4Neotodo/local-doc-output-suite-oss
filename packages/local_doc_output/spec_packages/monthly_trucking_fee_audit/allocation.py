"""按业务行、费用类别及币种分配我方应付，并记录与原费的带符号差额（basis §5.3）。"""
from __future__ import annotations

from contextlib import contextmanager
from contextvars import ContextVar
from decimal import Decimal

from .notices import make
from .recognition import money_text

_CURRENT_SOURCE_NAME: ContextVar[str | None] = ContextVar("allocation_source_name", default=None)


@contextmanager
def bill_source_context(source_name: str | None):
    """为同一张账单的逐行分摊提供原文件名，供无发票号／柜号时的提示在生成处转为通俗位置。"""
    token = _CURRENT_SOURCE_NAME.set(source_name)
    try:
        yield
    finally:
        _CURRENT_SOURCE_NAME.reset(token)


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


def _payment(fee: dict, payment: dict) -> dict:
    item = payment.get(fee["fee_id"], {})
    # col 是识别模型已确定的标准输出列，未提供更细关系的普通账单回放仍使用该分类。
    return {"scope": "报关" if fee["col"] == "报关费" else "非报关", "mode": "待指定",
            "payee": None, "account": None, "candidates": [], **item}


def _fee_groups(row: dict, payment: dict) -> dict:
    """同币种同范围的一组原费；确有私付的内含杂费从承载金额中扣回一次。"""
    groups: dict = {}
    for fee in row["fees"]:
        if fee["amount"] is None:
            continue
        fid = fee["fee_id"]
        currency = fee["currency"]["v"]
        relation = _payment(fee, payment)
        amount = Decimal(fee["amount"])
        parts = [i for i in row.get("instructions", ()) if i.get("fee_id") == fid and i.get("private")
                 and i.get("amount") is not None and i.get("account") is not None
                 and i.get("currency") in (None, currency)]
        # 项目原额与该项目各家承担额可以同时出现。前者只切一次，后者只用于项目内分摊。
        private_amounts = [i for i in parts if not i.get("payer") and not i.get("external")] or parts
        sources = set()
        for part in private_amounts:
            value = Decimal(part["amount"])
            identity = (part["ref"], part.get("quote"), value, part["account"])
            if identity in sources:
                continue
            sources.add(identity)
            target = ("私付杂费", currency, fid, part["account"])
            private_relation = {"mode": "指定", "account": part["account"], "payee": part.get("payee"),
                                "candidates": [], "parent_scope": relation["scope"]}
            groups.setdefault(target, []).append((fid, value, private_relation))
            amount -= value
        inclusive = any(i.get("includes_private") and i.get("scope") == relation["scope"]
                        and i.get("currency") in (None, currency) for i in row.get("instructions", ()))
        if sources and amount == 0 and not inclusive:
            continue  # 整项明确付私，原类别无另列金额。
        key = (relation["scope"], currency, None, None)
        groups.setdefault(key, []).append((fid, amount, relation))
    return groups


def _relation(entries: list) -> dict:
    relations = [{k: rel[k] for k in ("mode", "account", "payee", "candidates")} for _, _, rel in entries]
    if all(item == relations[0] for item in relations):
        return relations[0]
    # 仅有类别总额，若各项目给出的收款关系不同，不能任取一个账户收整类金额。
    indices = sorted({i for rel in relations for i in [rel.get("account"), *rel.get("candidates", [])] if i is not None})
    return {"mode": "待指定", "account": None, "payee": None, "candidates": indices}


def _private_default(balance: Decimal, blank: list, caps: dict, unit: Decimal) -> dict:
    """私付款先均分；有已明确的含私付最终总额时，各方未用额度是其默认私付的上限。"""
    remaining = list(blank)
    amounts = {}
    while remaining:
        shares = dict(zip(remaining, _split_units(balance, len(remaining), unit)))
        capped = [p for p in remaining if p in caps and balance >= 0 and shares[p] > caps[p]]
        if not capped:
            amounts.update(shares)
            break
        for p in capped:
            amounts[p] = caps[p]
            balance -= caps[p]
            remaining.remove(p)
    return amounts


def allocate_row(
    row: dict,
    payment: dict,
    *,
    notices: list[dict] | None = None,
    source_name: str | None = None,
) -> list[dict]:
    """构造范围对账和请款视图。fee_id 为空表示只有类别金额有据，覆盖的原费另存 fee_ids。"""
    payers = list(dict.fromkeys(p["short"] for p in row.get("payers", ()))) or [None]
    groups = _fee_groups(row, payment)
    row["scopes"] = []
    allocations = []
    source_row = row.get("source_row")
    identifiers = []
    for field in ("invoice", "container"):
        val = (row.get("fields", {}).get(field, {}).get("v")
               or row.get("shipment", {}).get(field, {}).get("v"))
        if val:
            identifiers.append(str(val))
    if identifiers:
        label = "／".join(identifiers)
    else:
        from .detail_workbook import format_ref

        bill_name = source_name if source_name is not None else _CURRENT_SOURCE_NAME.get()
        files_by_id = ({row["bill_id"]: {"source_name": bill_name, "role": "月结账单"}}
                       if bill_name and row.get("bill_id") else {})
        label = format_ref(source_row or "", files_by_id, source_name=bill_name,
                           with_file=bool(bill_name), as_row=True)

    def notice(level, text, refs=(), title="账单写的分摊金额对不上"):
        if notices is not None:
            notices.append(make(level, title, f"{label}：{text}",
                                refs=dict.fromkeys(r for r in (source_row, *refs) if r)))

    scoped_instructions: dict = {}
    for instr in row.get("instructions", ()):
        if instr.get("amount") is None or not (instr.get("payer") or instr.get("external")):
            continue
        matches = [key for key in groups if (not instr.get("currency") or instr["currency"] == key[1])
                   and ((instr.get("fee_id") and instr["fee_id"] == key[2]
                         and instr.get("account") in (None, key[3])) or
                        (not instr.get("fee_id") and instr.get("scope") == key[0]))]
        if len(matches) == 1:
            scoped_instructions.setdefault(matches[0], []).append(instr)
        else:
            notice("重要", "后附金额无法对应唯一的费用范围及币种，请核对原账。", [instr.get("ref")])

    # 先算单列私付。含私付的类别总额只能减去本行、同币种同类别的该付款方已承担额。
    private_shares = {}
    ordered = sorted(groups.items(), key=lambda pair: pair[0][0] != "私付杂费")
    for n, (key, entries) in enumerate(ordered, start=1):
        scope, currency, _, _ = key
        scope_id = f"{row['row_id']}.s{n}"
        fee_ids = list(dict.fromkeys(fid for fid, _, _ in entries))
        original = sum((value for _, value, _ in entries), Decimal(0))
        assigned = {}
        external = None
        deductions = {}
        parent = entries[0][2].get("parent_scope")
        seen = set()
        for instr in scoped_instructions.get(key, ()):
            payer = instr.get("payer")
            amount = Decimal(instr["amount"])
            identity = (payer, bool(instr.get("external")), instr.get("ref"), instr.get("quote"), amount)
            if identity in seen:
                continue
            seen.add(identity)
            if instr.get("external"):
                external = (external or Decimal(0)) + amount
            elif payer in payers:
                if instr.get("includes_private") and scope != "私付杂费":
                    paid = private_shares.get((scope, currency, payer), Decimal(0))
                    if paid:
                        deductions[payer] = paid
                        amount -= paid
                        if paid > 0 and amount < 0:
                            notice("重要", f"{scope}（{currency}）已列私付款超过{payer}的明示总额，请核对原账。",
                                   [instr.get("ref")])
                            amount = Decimal(0)
                if payer in assigned and amount != assigned[payer]:
                    notice("重要", f"{scope}的{payer}有互相矛盾的明示金额，请核对原账。", [instr.get("ref")])
                else:
                    assigned[payer] = amount
            else:
                notice("重要", f"{scope}后附金额所列{payer}与出货记录付款抬头不符，请核对。", [instr.get("ref")])

        blank = [payer for payer in payers if payer not in assigned]
        balance = original - sum(assigned.values(), Decimal(0)) - (external or Decimal(0))
        # 没有明确金额时允许按原账分摊贷项。原费为正时不因明示超额给空白方造负数。
        if original >= 0 and balance < 0:
            balance = Decimal(0)
        elif original < 0 and balance > 0:
            balance = Decimal(0)
        totals = dict(assigned)
        precision = min(-2, *(v.normalize().as_tuple().exponent for v in
                              [*(value for _, value, _ in entries), *assigned.values(), external or Decimal(0)]))
        unit = Decimal(1).scaleb(precision)
        if blank:
            if parent:
                gross = scoped_instructions.get((parent, currency, None, None), ())
                caps = {i["payer"]: max(Decimal(0), Decimal(i["amount"]) -
                                        private_shares.get((parent, currency, i["payer"]), Decimal(0)))
                        for i in gross if i.get("includes_private") and i.get("payer") in blank}
                totals.update(_private_default(balance, blank, caps, unit))
            else:
                totals.update(zip(blank, _split_units(balance, len(blank), unit)))
        if parent:
            for payer, subtotal in totals.items():
                pk = (parent, currency, payer)
                private_shares[pk] = private_shares.get(pk, Decimal(0)) + subtotal
        ours = sum(totals.values(), Decimal(0))
        difference = original - ours
        row["scopes"].append({"scope_id": scope_id, "scope": scope, "currency": currency, "fee_ids": fee_ids,
                              "original": money_text(original), "ours": money_text(ours),
                              "external": None if external is None else money_text(external),
                              "difference": money_text(difference)})
        if parent:
            row["scopes"][-1]["parent_scope"] = parent
        if difference or (external is not None and external != difference):
            beyond = difference < 0 if original >= 0 else difference > 0
            contradiction = external is not None and (external > difference if original >= 0 else external < difference)
            reason = "，请核对原账" if beyond or contradiction else "，差额只列明细"
            ext = f"，明示外厂 {money_text(external)}" if external is not None else ""
            notice("重要" if beyond or contradiction else "一般",
                   f"{scope}（{currency or '币种未明'}）原费 {money_text(original)}，我方 {money_text(ours)}，差额 {money_text(difference)}{ext}{reason}。",
                   title="账单写的分摊金额对不上" if beyond or contradiction else "有差额没有进请款单")

        def record(payer, share, fid, relation):
            source = "明示" if payer in assigned else "默认"
            note = ("按账单后附栏金额" if source == "明示" else
                    "未填抬头分配余额" if assigned or external is not None else
                    f"{len(payers)}个付款抬头等分" if len(payers) > 1 else
                    next((p.get("rule") for p in row.get("payers", ()) if p.get("rule")),
                         "单一付款抬头承担" if payer else "付款抬头待定"))
            if payer in deductions:
                note = f"后附总额含私付，已扣单列私付款 {money_text(deductions[payer])} {currency or ''}".rstrip()
            allocations.append({"scope_id": scope_id, "scope": scope, "currency": currency, "fee_id": fid,
                                "fee_ids": [fid] if fid else fee_ids, "payer": payer, "source": source,
                                "share_note": note, "amount": money_text(share), **relation})

        if (assigned or external is not None or parent) and len(entries) > 1:
            # 指示给的是各家的类别总额；各项目的实际承担额没有依据。
            rel = _relation(entries)
            for payer in payers:
                record(payer, totals[payer], fee_ids[0] if len(fee_ids) == 1 else None, rel)
        elif len(entries) == 1:
            rel = _relation(entries)
            for payer in payers:
                record(payer, totals[payer], fee_ids[0], rel)
        else:
            # 按累计应付均分后的增量记每个项目，使多笔零头在同一类别中只分配一次。
            previous = [Decimal(0)] * len(payers)
            subtotal = Decimal(0)
            for fid, value, rel in entries:
                subtotal += value
                shares = _split_units(subtotal, len(payers), unit)
                for payer, share, before in zip(payers, shares, previous):
                    record(payer, share - before, fid, {k: rel[k] for k in ("mode", "account", "payee", "candidates")})
                previous = shares
    return allocations


def totals_by_currency(rows: list[dict]) -> dict[str | None, Decimal]:
    """按币种合计原金额，每笔费用只计一次。"""
    totals: dict[str | None, Decimal] = {}
    for row in rows:
        for fee in row["fees"]:
            if fee["amount"] is not None:
                key = fee["currency"]["v"]
                totals[key] = totals.get(key, Decimal(0)) + Decimal(fee["amount"])
    return totals


def allocation_totals_by_currency(rows: list[dict]) -> dict[str | None, Decimal]:
    totals: dict[str | None, Decimal] = {}
    for row in rows:
        for item in row["allocations"]:
            key = item["currency"]
            totals[key] = totals.get(key, Decimal(0)) + Decimal(item["amount"])
    return totals


def check_conservation(bills: list[dict], rows: list[dict], shared_fees: list[dict]) -> None:
    """V5：各范围原费＝我方合计＋带符号差额；原费、分配和明细按行、币种逐层核对。"""
    fee_ids = [fee["fee_id"] for row in rows for fee in row["fees"]]
    if len(fee_ids) != len(set(fee_ids)):
        raise ConservationError("同一笔费用出现在多行，会被重复计算")
    for group in shared_fees:
        if group["fee_id"] not in fee_ids:
            raise ConservationError(f"共享费 {group['fee_id']} 未在承载行出现")
    for row in rows:
        scopes = {item["scope_id"]: item for item in row["scopes"]}
        assigned = dict.fromkeys(scopes, Decimal(0))
        for entry in row["allocations"]:
            sid = entry["scope_id"]
            if sid not in scopes or entry["currency"] != scopes[sid]["currency"]:
                raise ConservationError("分摊未对应同币种原费范围")
            assigned[sid] += Decimal(entry["amount"])
        originals: dict[str | None, Decimal] = {}
        for sid, scope in scopes.items():
            currency = scope["currency"]
            amount = Decimal(scope["original"])
            if (assigned[sid] != Decimal(scope["ours"])
                    or amount != assigned[sid] + Decimal(scope["difference"])):
                raise ConservationError(f"{row['row_id']} {scope['scope']}分摊合计与原费、差额不符")
            originals[currency] = originals.get(currency, Decimal(0)) + amount
        if originals != totals_by_currency([row]):
            raise ConservationError(f"{row['row_id']} 各币种范围原费与费用明细不符")
    for bill in bills:
        own = [row for row in rows if row["bill_id"] == bill["bill_id"]]
        if Decimal(bill["computed_total"]) != sum(totals_by_currency(own).values(), Decimal(0)):
            raise ConservationError(f"{bill['bill_id']} 复算合计与费用之和不一致")


# 账单把收款账户分成拖车类、报关类分别列出时，明细表、请款单和提示用输出模板的固定标签（明细表模板
# “对应费用／付款说明”列的写法，human_spec §6.3，[U，2026-11-20 裁决]）。哪个账户属于哪一类由模型在账单
# 识别时判断（accounts[].kind），程序只把类别换成标签，不按费用名称或账户说明文字归类。
KIND_LABELS = {"拖车": "拖车及非报关部分", "报关": "报关"}


def account_title(account: dict, accounts=()) -> str | None:
    """账户的类别标题：标了拖车／报关的用模板标签；否则用账单写的用途说明（只是一个合计金额的不算）。
    给了账单全部账户（accounts）、且同类不止一个账户时，标签前加收款方简称（如“示例报关服务”，同模板运输商丙样例），
    用于本行账户已确定的付款说明；分组标题和汇总提示不传 accounts，只用类别标签（[U，2026-11-20 裁决]）。"""
    kind = account.get("kind")
    if kind in KIND_LABELS:
        same = sum(1 for other in accounts if other.get("kind") == kind)
        return ((account.get("payee") or "") if same > 1 else "") + KIND_LABELS[kind]
    covers = account["covers"]["v"]
    if not covers:
        return None
    try:
        Decimal(str(covers).replace(",", ""))
    except ArithmeticError:
        return covers
    return None
