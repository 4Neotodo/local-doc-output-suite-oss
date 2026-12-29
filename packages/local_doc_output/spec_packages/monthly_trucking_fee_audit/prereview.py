"""费用预审核（basis_rule_spec §5.1）、程序校验 2（§5.2）与行结论。

每个有效月结账单一次调用（prompt 05），业务行超过分组阈值时分组，共享同一笔费用的行不拆开。
程序只核对：每笔费用都有结论且 NO 有意见、引用的规则编号存在、付款对应的账户序号存在
（AGENTS §14 ①③）；不通过的条目退回重判，最多 2 次。行结论由程序按 §5.2 末段得出，不改任何原金额。
"""
from __future__ import annotations

import json
import math
import re
from collections import Counter
from decimal import Decimal

from .allocation import allocate_row
from .facts import parse_ref
from .issue_groups import unclear_opinion
from .recognition import (BillRecognition, CallRecord, Problem, as_dict, as_list, ask_with_reask, load_prompt,
                          present)

PROMPT_FILE = "05_费用预审核prompt.txt"
# basis_rule_spec §6 初值 600 秒；识别、关联实测耗时都远超初值估计，同步调到 900 秒。
ATTEMPT_TIMEOUT_SECONDS = 900
GROUP_ROWS = 40  # 单次超过约 40 行时分组
FIELD_LABELS = (("load_date", "装柜日期"), ("invoice", "发票号"), ("order", "订单号"), ("container", "柜号"),
                ("container_type", "柜型"), ("carrier", "船司"), ("load_address", "装货地址"), ("port", "起运港"),
                ("goods", "品名"), ("weight", "货重"), ("weight_unit", "重量单位"), ("invoice_note", "发票备注要求"))


def local_id(full_id: str, bill_id: str) -> str:
    return full_id[len(bill_id) + 1:]


def groups(result: BillRecognition, size: int = GROUP_ROWS) -> list[list[dict]]:
    """按原顺序分组；共享同一笔费用的行合在一组。"""
    linked: dict[str, set[str]] = {}
    for group in result.shared_fees:
        members = set(group["rows"])
        for row_id in members:
            linked.setdefault(row_id, set()).update(members)
    batches: list[list[dict]] = [[]]
    placed: set[str] = set()
    for row in result.rows:
        if row["row_id"] in placed:
            continue
        unit = [item for item in result.rows if item["row_id"] in linked.get(row["row_id"], {row["row_id"]})
                and item["row_id"] not in placed] or [row]
        if batches[-1] and len(batches[-1]) + len(unit) > size:
            batches.append([])
        batches[-1].extend(unit)
        placed.update(item["row_id"] for item in unit)
    return batches


def rule_source(rule: dict, source_names: dict[str, str]) -> str:
    """规则出处“基础档文件名／工作表名”，只由该规则的 refs 确定性得到（basis_rule_spec §5.1）：多处按出现顺序
    去重、用“；”连接；没有 refs、位置读不出或文件名未知的不写。不附单元格原文，不做语义判断。"""
    found: list[str] = []
    for ref in rule.get("refs") or ():
        try:
            parsed = parse_ref(ref)
        except ValueError:
            continue
        name = source_names.get(parsed.file_id)
        text = f"{name}／{parsed.area}" if name else ""
        if text and text not in found:
            found.append(text)
    return "；".join(found)


def weight_unit_text(fields):
    unit = fields.get("weight_unit", {})
    value = unit.get("v") or ""
    return value + ("（账单没写，按约定）" if value and not unit.get("ref") else "")


def build_prompt(result: BillRecognition, rows: list[dict], columns: list[str], rules: list[dict],
                 rule_issues: list[dict], row_notes: dict[str, list[str]],
                 source_names: dict[str, str] | None = None) -> str:
    bill = result.bill
    bid = result.file_id
    lines = [f"拖车行：{bill['vendor']['short'] or '未识别'}（全称 {bill['vendor']['full']['v'] or '未识别'}）；"
             f"账期：{bill['period']['v'] or '未写'}；币种：{bill['currency']['v'] or '未明'}"]
    lines.append("收款账户：" + ("无" if not bill["accounts"] else ""))
    for account in bill["accounts"]:
        lines.append(f"  {account['index']}：收款方 {account['payee'] or '未写'}；户名 {account['name']['v'] or '未写'}；"
                     f"开户行 {account['bank']['v'] or '未写'}；用途说明 {account['covers']['v'] or '未说明'}"
                     + (f"（{account['covers']['ref']}）" if account["covers"]["ref"] else "")
                     + (f"；类别 {account['kind']}类" if account.get("kind") else ""))
    for note in bill["notes"]:
        lines.append(f"整单说明：{note['text']}")
    lines.append("")
    shared = {group["fee_id"]: group for group in result.shared_fees}
    for row in rows:
        rid = local_id(row["row_id"], bid)
        fields = "；".join(f"{label}={weight_unit_text(row['fields']) if key == 'weight_unit' else row['fields'][key]['v']}"
                           for key, label in FIELD_LABELS
                           if row["fields"].get(key, {}).get("v") is not None)
        lines.append(f"【{rid}】{fields}")
        for instruction in row.get("instructions", ()):
            lines.append("  已核实的后附指示 " + json.dumps(instruction, ensure_ascii=False))
        for extra in row["extra"]:
            lines.append(f"  其他字段 {extra['name']}={extra['v']}")
        for remark in row["remarks"]:
            lines.append(f"  备注：{remark['text']}")
        for fee in row["fees"]:
            text = (f"  {local_id(fee['fee_id'], bid)} {fee['item']}（列 {fee['col']}）"
                    f"{fee['amount'] if fee['amount'] is not None else '金额无法核对'} {fee['currency']['v']}")
            if fee["fee_id"] in shared:
                text += "；由 " + "、".join(local_id(item, bid) for item in shared[fee["fee_id"]]["rows"]) + " 共用"
            for part in fee["included"]:
                text += f"；内含构成：{part['parts']}（依据 {part['basis_text']}）"
            lines.append(text)
        lines.append(f"  账单小计 {row['subtotal']['v'] or '未写'}")
        for note in row_notes.get(row["row_id"], ()):
            lines.append(f"  程序核对：{note}")
        shipment = row["shipment"]
        lines.append(f"  出货对应：{shipment['status']}" + (f"（{shipment['why']}）" if shipment["why"] else ""))
        for match in shipment["matches"]:
            values = "；".join(f"{title}={value}" for title, value in zip(columns, match["values"]) if value is not None)
            lines.append(f"    出货行 {match['row_ref']}：{values}")
        if row["payers"]:
            lines.append("  付款抬头：" + "、".join(payer["short"] for payer in row["payers"]))
    rule_lines = []
    for rule in rules:
        item = {key: rule.get(key, "") for key in ("id", "kind", "fee", "scope", "standard", "relations", "needs",
                                                    "unresolved")}
        source = rule_source(rule, source_names or {})
        if source:
            item["source"] = f"出处：{source}"
        rule_lines.append(json.dumps(item, ensure_ascii=False))
    issue_lines = [json.dumps({key: issue.get(key) for key in ("type", "text", "rules")}, ensure_ascii=False)
                   for issue in rule_issues]
    return (f"{load_prompt(PROMPT_FILE)}\n\n【账单与业务行】\n" + "\n".join(lines)
            + "\n\n【规则清单 rules】\n" + ("\n".join(rule_lines) or "（空：没有提供基础档）")
            + "\n\n【规则来源问题 issues】\n" + ("\n".join(issue_lines) or "无"))


def _review_parts(item):
    missing = list(dict.fromkeys(s.strip() for s in as_list(item.get('missing')) if present(s)))
    point = item['point'].strip().rstrip('。？；') if present(item.get('point')) else ''
    return missing, point.removeprefix('请确认')


def _review_opinion(facts, missing, point, tags):
    # §6.5：同一项目、疑点只取一次；留存回答可能已在事实句写明项目。
    parts = [facts] if facts else []
    if '缺票据' in tags:
        parts.append('、'.join(missing) + '缺票据，请向拖车行要票据核对。')
    else:
        projects = [s.removesuffix('标准') or s for s in missing
                    if not (s in facts and any(word in facts for word in ('缺', '没有', '无标准', '无适用')))]
        if projects:
            parts.append('、'.join(projects) + '没有收费标准。')
    if point and '规则未明' in tags:
        parts.append(unclear_opinion(point))
    elif point and point not in facts:
        parts.append('请确认' + point + '。')
    if len(parts) > 1 and not parts[0].endswith(('。', '；')):
        parts[0] += '。'
    return ''.join(parts)


_UNRESTRICTED = '规则没限定装货地'
_PRICE_CLAIM = re.compile(r'[多少]收\s*\d[\d,，]*(?:\.\d+)?\s*元')


def _has_expected(item):
    value = item.get('expected')
    return type(value) is int or (type(value) is float and math.isfinite(value))


def _without_claim(opinion):
    # 去掉含无据差额的分句，不丢同句中的其他收费事实。
    text = re.sub(r'[，,]?[^，,。；;\n]*' + _PRICE_CLAIM.pattern + r'[^，,。；;\n]*', '', opinion)
    return re.sub(r'([。；;])[,，。；;]+', r'\1', text).strip('，,。；; \n')


def _place_checks(fid, item, address, rules, confirmed):
    # §5.2：只回读引用，不判断本行地址是否等同于某地名。
    quoted = item.get('place')
    references = as_list(item.get('rules'))
    for n, rid in enumerate(references):
        if rid not in rules:
            continue
        rule = rules[rid]
        scope, standard = rule.get('scope') or '', rule.get('standard') or ''
        place = quoted[n] if isinstance(quoted, list) and n < len(quoted) else quoted
        if isinstance(quoted, list) and len(references) == 1 and len(quoted) > 1:
            reason = '一条规则只能引用对应本行的一个地名'
        elif place == _UNRESTRICTED:
            if (fid, rid) in confirmed:
                continue
            reason = '请再次确认规则是否确实没限定装货地'
        elif present(place) and re.search(r'[、/／,，;；]|或者', place):
            reason = 'place 并列了多个地名，只能引用与本行对应的一个地名'
        elif present(place) and (place in scope or place in standard):
            continue
        else:
            reason = 'place 缺失或不是所引规则的连续原文'
        yield Problem(('place', fid, rid, place == _UNRESTRICTED),
                      f'{fid} 本行装货地：{address or "未写"}；{rid} 适用范围：{scope}；标准：{standard}。'
                      f'{reason}。适用时给出单个 place；厂名属地不明时撤去引用，按规则未明写“装货地属于基准中的哪个地名”；明确不适用时写明缺项。')


def check_review(result: BillRecognition, rows: list[dict], rules: dict[str, dict], answer: dict, *,
                 confirmed=()) -> list[Problem]:
    bid = result.file_id
    wanted = {local_id(fee["fee_id"], bid): row['fields'].get('load_address', {}).get('v')
              for row in rows for fee in row['fees']}
    amounts = {local_id(fee["fee_id"], bid): Decimal(fee["amount"]) for row in rows for fee in row["fees"]
               if fee["amount"] is not None}
    problems: list[Problem] = []
    seen = set()
    for item in as_list(answer.get("fees")):
        item = as_dict(item)
        fid = item.get("id")
        if fid not in wanted:
            continue
        seen.add(fid)
        if type(item.get("ok")) is not bool:
            problems.append(Problem(("ok", fid), f"{fid} 没有给出 ok（true 或 false）。"))
        elif item["ok"] is False and not present(item.get("opinion")) and not any(_review_parts(item)):
            problems.append(Problem(("opinion", fid), f"{fid} 判为 false，但 opinion 为空，且没有 missing 或 point；请写明依据、差异或缺什么。"))
        elif (item["ok"] is True and amounts.get(fid, 0) != 0 and not as_list(item.get("rules"))
              and not present(item.get("opinion"))):
            # human_spec §5.3：OK 须有依据。实测：费用不在任何规则覆盖范围内，仍判 ok 且未引任何依据
            problems.append(Problem(("basis", fid), f"{fid} 判为 true，但没有引用规则编号，也没有写明本票约定的依据；"
                                                    "有依据请写出，没有依据请判 false 并写明缺什么。"))
        problems.extend(_place_checks(fid, item, wanted[fid], rules, confirmed))
        if _PRICE_CLAIM.search(str(item.get('opinion') or '')) and (
                '价格差异' not in as_list(item.get('tags')) or not _has_expected(item)):
            problems.append(Problem(('price-claim', fid),
                f'{fid} 意见写了多收或少收金额，但没有同时给出价格差异和数字 expected。'
                '请核实批注是否说明整笔是别的收费；没有可比标准时撤去比价和不适用的引用。'))
        unknown = [str(rule) for rule in as_list(item.get("rules")) if rule not in rules]
        if unknown:
            problems.append(Problem(("rules", fid, tuple(unknown)), f"{fid} 引用的规则编号不存在：{'、'.join(unknown)}。"))
    missing = [fid for fid in wanted if fid not in seen]
    if missing:
        problems.append(Problem(("missing", tuple(missing)), f"以下费用没有审核结论：{'、'.join(missing)}。"))
    accounts = len(result.bill["accounts"])
    for item in as_list(answer.get("rows")):
        item = as_dict(item)
        for payment in as_list(item.get("payment")):
            payment = as_dict(payment)
            for account in [payment.get("account"), *as_list(payment.get("candidates"))]:
                if account is not None and (type(account) is not int or not 0 <= account < accounts):
                    problems.append(Problem(("account", item.get("id"), str(account)),
                                            f"{item.get('id')} 的付款对应写了账户序号 {account}，账单上没有这个序号（共 {accounts} 个，从 0 起）。"))
    return problems


def review_bill(service, result: BillRecognition, columns: list[str], rules: list[dict], rule_issues: list[dict], *,
                records: list[CallRecord] | None = None,
                source_names: dict[str, str] | None = None) -> list[tuple[dict, list[Problem]]]:
    by_id = {rule['id']: rule for rule in rules}
    outputs = []
    for index, rows in enumerate(groups(result), start=1):
        prompt = build_prompt(result, rows, columns, rules, rule_issues, result.row_notes, source_names)
        asked, confirmed, pending = set(), set(), []

        def check(value):
            # 同一费用的引文、无据差额分别只问一次；其他错误仍沿用原重问预算。
            pending.clear()
            problems = check_review(result, rows, by_id, value, confirmed=confirmed)
            retry = []
            for problem in problems:
                if problem.key[:2] in asked:
                    pending.append(problem)
                else:
                    retry.append(problem)
            for problem in retry:
                if problem.key[0] in ('place', 'price-claim'):
                    asked.add(problem.key[:2])
                if problem.key[0] == 'place' and problem.key[3]:
                    confirmed.add(problem.key[1:3])
            return retry

        answer, problems = ask_with_reask(service, prompt, check, stage='费用预审核', unit=f'{result.file_id}#{index}',
                                           timeout=ATTEMPT_TIMEOUT_SECONDS, records=records)
        outputs.append((answer, problems + pending))
    return outputs


def replay_bill(result: BillRecognition, rules: list[dict], answers: list[dict]) -> list[tuple[dict, list[Problem]]]:
    by_id = {rule['id']: rule for rule in rules}
    return [(answer, check_review(result, rows, by_id, answer)) for rows, answer in zip(groups(result), answers)]


def _check_weights(rows: list[dict], columns: list[str]) -> None:
    """人类规格 §5.2：预审核及分摊结束后，只给一一对应的行补货重意见。"""
    if "起止地及货重" not in columns:
        return
    index = columns.index("起止地及货重")
    counts = Counter(match["row_ref"] for row in rows for match in row["shipment"]["matches"])
    number = r"\d+(?:\.\d+)?"
    for row in rows:
        shipment = row["shipment"]
        matches = shipment["matches"]
        if shipment["status"] != "对应" or len(matches) != 1 or counts[matches[0]["row_ref"]] != 1:
            continue
        weights = re.findall(rf"({number})\s*吨", matches[0]["values"][index] or "")
        fields = row["fields"]
        weight = fields.get("weight", {}).get("v") or ""
        match = re.fullmatch(rf"\s*({number})\s*(?:千克|公斤|kg|吨)?\s*", weight, re.I)
        source = fields.get("weight_unit", {})
        if len(weights) != 1 or not match or (source.get("ref") and not source.get("v")):
            continue
        weight = match[1]
        unit = (source.get("v") or "").strip()
        tons = Decimal(weight)
        if unit.upper() in ("千克", "公斤", "KG"):
            tons /= 1000
        elif unit not in ("", "吨"):
            continue
        shipped = Decimal(weights[0])
        if tons == shipped:
            continue
        mentioned = {Decimal(value) for value in re.findall(number, row["row_opinion"])}
        if shipped in mentioned and (Decimal(weight) in mentioned or tons in mentioned):
            continue
        label = f" {unit}" if unit else "（没写单位）"
        if unit and not source.get("ref"):
            label += "（账单没写单位，按约定）"
        note = f"账单货重 {weight}{label}，出货记录货重 {weights[0]} 吨，不一致，请确认。"
        for key in ("row_opinion", "opinion"):
            row[key] = "\n".join(filter(None, (row[key], note)))
        row["conclusion"] = "NO"


def candidate_fragment(results: list[BillRecognition], linked: dict) -> dict:
    """T6 负责的候选数据部分：shipment、bills、rows、shared_fees、本阶段提示；须先通过守恒检查。"""
    from .allocation import check_conservation
    eligible = [result for result in results if result.file_id not in linked["blocked"]]
    valid = [result for result in eligible if result.bill is not None and result.file_id not in linked["ignored"]]
    bills = [result.bill for result in valid]
    rows = [row for result in valid for row in result.rows]
    shared = [group for result in valid for group in result.shared_fees]
    check_conservation(bills, rows, shared)
    _check_weights(rows, linked["shipment"]["columns"])
    notices = [notice for result in eligible for notice in result.notices
               if result.file_id not in linked["ignored"]] + linked["notices"]
    return {"shipment": linked["shipment"], "bills": bills, "rows": rows, "shared_fees": shared,
            "notices": sorted(notices, key=lambda notice: notice["level"] != "重要")}


def _payment_relation(accounts: list[dict], scope: str, reviewed: dict, instruction: dict | None,
                      no_tax=False, bill_has_no_tax=False) -> dict:
    """按 §5.4 在本账单内筛选账户，不重排原索引，不改变费用范围。"""
    kind = "报关" if scope == "报关" else "拖车"
    indices = [i for i, account in enumerate(accounts) if not bill_has_no_tax or not account.get("private")]
    if no_tax:
        indices = [i for i, a in enumerate(accounts) if a.get("private") and a.get("kind") in (None, kind)]
        if not indices:
            return dict(scope=scope, mode="指定", account=None, payee="私账（账单没写账户）", candidates=[])
        if instruction and instruction.get("account") in indices:
            indices = [instruction["account"]]
        instruction, reviewed = None, {}
    classified = [i for i in indices if no_tax or accounts[i].get("kind") == kind]
    names = {accounts[i]["name"].get("v") for i in indices}
    same = len(names) == 1 and all(names)
    if same and len(indices) == len(accounts):
        classified = indices
        reviewed = {}
        # 后附栏可能写户名全称，其他费用用简称。未写具体账号时统一关系，避免请款拆成两笔。
        if instruction and instruction.get('payee') in {next(iter(names)), *(a.get('payee') for a in accounts)}:
            number = next((a['number']['v'] for a in accounts if a['index'] == instruction.get('account')), None)
            if not number or number not in instruction.get('quote', ''):
                instruction = None
    if bill_has_no_tax and not no_tax and instruction and instruction.get("account") not in indices:
        if any(a.get("private") and (instruction.get("account") == i or
               instruction.get("payee") and instruction["payee"] in (a.get("payee"), a["name"].get("v")))
               for i, a in enumerate(accounts)):
            instruction = None
    index = reviewed.get("account")
    index = index if type(index) is int and index in indices else None
    candidates = [i for i in indices if i in as_list(reviewed.get("candidates"))]
    mode = reviewed.get("mode")
    payee = (accounts[indices[0]].get("payee") or next(iter(names))) if same else None
    if instruction:
        payee = instruction.get("payee")
        index = instruction.get("account") if instruction.get("account") in indices else None
        if payee:
            matches = [i for i in indices if payee in (accounts[i].get("payee"), accounts[i]["name"].get("v"))]
            if len(matches) == 1:
                index = matches[0]
            elif index not in matches or not (accounts[index]["number"].get("v")
                    and accounts[index]["number"]["v"] in instruction.get("quote", "")):
                if len(matches) > 1:
                    return dict(scope=scope, mode="同类多户", account=None, payee=payee, candidates=matches)
                index = None
        mode, candidates = "指定", []
    elif mode == "指定" and index is not None:
        candidates = []
    elif classified or (mode == "同类多户" and candidates):
        eligible = classified or candidates
        if len(eligible) == 1:
            mode, index, candidates = "唯一", eligible[0], []
        else:
            mode, index, candidates = "同类多户", None, eligible
    elif mode != "待指定" and index is not None and (mode == "唯一" or len(indices) == 1):
        mode, candidates = "唯一", []
    else:
        mode, index, candidates = "待指定", None, indices
    if index is not None and not payee:
        payee = accounts[index]["payee"]
    return {"scope": scope, "mode": mode, "account": index, "payee": payee, "candidates": candidates}


def apply_review(result: BillRecognition, outputs: list[tuple[dict, list[Problem]]], rule_ids: set[str]) -> None:
    """写入各费用审核结果、付款分摊和行结论（basis_rule_spec §5.2）。

    剩余问题：缺结论的费用 NO 并写“未取得审核结论”；无效规则编号去掉并写明；无效账户序号视为对应不明。"""
    bid = result.file_id
    fees_out: dict[str, dict] = {}
    rows_out: dict[str, dict] = {}
    unsupported = {problem.key[1] for _answer, problems in outputs for problem in problems if problem.key[0] == "basis"}
    unbound = {p.key[1] for _, problems in outputs for p in problems if p.key[0] == 'place'}
    unsupported_prices = {p.key[1] for _, problems in outputs for p in problems if p.key[0] == 'price-claim'}
    for answer, _problems in outputs:
        for item in as_list(answer.get("fees")):
            fees_out.setdefault(as_dict(item).get("id"), as_dict(item))
        for item in as_list(answer.get("rows")):
            rows_out.setdefault(as_dict(item).get("id"), as_dict(item))
    accounts = result.bill["accounts"]
    bill_has_no_tax = any(f.get("no_tax") for row in result.rows for f in row["fees"])
    for row in result.rows:
        rid = local_id(row["row_id"], bid)
        notes = list(result.row_notes.get(row["row_id"], ()))
        for fee in row["fees"]:
            item = fees_out.get(local_id(fee["fee_id"], bid))
            if item is None or type(item.get("ok")) is not bool:
                fee["review"] = {"ok": False, "opinion": "未取得审核结论", "rules": [], "tags": ["未取得审核结论"]}
                continue
            rules = [str(rule) for rule in as_list(item.get("rules"))]
            if local_id(fee["fee_id"], bid) in unsupported:  # 重问后仍判成立却无任何依据：不放行
                fee["review"] = {"ok": False, "opinion": "智能服务判为成立，但没有给出依据，待复核", "rules": [],
                                 "tags": ["依据待复核"]}
                continue
            invalid = [rule for rule in rules if rule not in rule_ids]
            # 判成立时的意见是所依据的本票约定等说明（prompt 05 第 2 条），保留以便追溯；行意见只取 NO 的费用
            opinion = str(item.get("opinion") or "").strip()
            ok = item["ok"] and not invalid
            if invalid:
                opinion = "；".join(text for text in (opinion, f"引用的规则编号不存在：{'、'.join(invalid)}") if text)
            missing, point = _review_parts(item)
            tags = [] if ok else [str(tag) for tag in as_list(item.get('tags')) if present(tag)]
            if item['id'] in unsupported_prices:
                opinion = _without_claim(opinion)
                tags = [tag for tag in tags if tag != '价格差异']
                ok = False
            if not ok:
                opinion = _review_opinion(opinion, missing, point, tags) or '未取得审核结论'
            fee["review"] = {"ok": ok, "opinion": opinion, "rules": [rule for rule in rules if rule in rule_ids],
                             "tags": tags}
            if item['id'] in unbound:
                review = fee['review']
                review.update(ok=False, rules=[], opinion=(opinion + ' ' if opinion else '') + '装货地引文无法核对，依据待复核。')
                review['tags'] = [t for t in review['tags'] if t != '价格差异'] + ['依据待复核']
            elif rules and not invalid:
                fee['review']['place'] = item['place']
            if item['id'] not in unbound and item['id'] not in unsupported_prices and _has_expected(item):
                fee["review"]["expected"] = item['expected']
            if not ok and missing:
                fee["review"]["missing"] = missing
                if not {'缺计费依据', '缺票据'}.intersection(fee['review']['tags']):
                    fee['review']['tags'].append('缺计费依据')
            if not ok and point:
                fee["review"]["point"] = point
        row_item = rows_out.get(rid, {})
        row["row_opinion"] = str(row_item.get("opinion") or "").strip()
        reviewed = {f"{bid}.{fid}": item for item in as_list(row_item.get("payment"))
                    if isinstance(item, dict) for fid in as_list(item.get("fees"))}
        payment = {}
        for fee in row["fees"]:
            item = reviewed.get(fee["fee_id"], {})
            scope = item.get("scope")
            if scope not in ("报关", "非报关"):
                scope = "报关" if fee["col"] == "报关费" else "非报关"
            instructions = [fact for fact in row.get("instructions", ()) if fact["scope"] == scope
                            and not fact.get("private") and (not fact.get("currency") or
                            fact["currency"] == fee["currency"]["v"]) and (fact.get("payee") or "account" in fact)]
            payment[fee["fee_id"]] = _payment_relation(accounts, scope, item, instructions[0] if instructions else None,
                                                        fee.get("no_tax", False), bill_has_no_tax)
        # 私付指示只指定该项目金额。保留承载原费的普通收款关系，整笔或内含项目统一由分摊计算切出一次。
        for fact in row.get("instructions", ()):
            if fact.get("private") and (fact.get("payee") or "account" in fact):
                relation = _payment_relation(accounts, fact["scope"], {}, fact)
                fact.pop("account", None)
                if relation["account"] is not None:
                    fact["account"] = relation["account"]
                    if relation["payee"]:
                        fact["payee"] = relation["payee"]
        row["allocations"] = allocate_row(row, payment, notices=result.notices)
        shipment_bad = row["shipment"]["status"] == "未对应"
        failed = [fee for fee in row["fees"] if not fee["review"]["ok"]]
        # 意见已以费用名开头时不再加“费用名：”标签，避免“拖车费：拖车费—…”
        lines = [fee["review"]["opinion"] if fee["review"]["opinion"].startswith(fee["item"])
                 else f"{fee['item']}：{fee['review']['opinion']}" for fee in failed]
        if row["row_opinion"]:
            lines.append(row["row_opinion"])
        if shipment_bad and not row["row_opinion"]:
            lines.append(f"出货对应为未对应：{row['shipment']['why'] or '未找到对应出货记录'}")
        lines.extend(notes)
        row["conclusion"] = "NO" if failed or row["row_opinion"] or shipment_bad or notes else "OK"
        row["opinion"] = "\n".join(lines) if row["conclusion"] == "NO" else ""
