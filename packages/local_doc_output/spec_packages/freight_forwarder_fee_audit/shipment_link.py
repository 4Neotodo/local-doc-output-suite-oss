"""按单号和原格证据落实出货关联。

付款抬头沿用月结拖车 v14 的原格绑定方式。
来源：对应通用模块。
"""
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
from copy import deepcopy
import json
from unicodedata import category

from .candidate import describe_position
from .facts import parse_ref
from .recognition import (Problem, as_dict, as_list, ask_with_reask, bound, compact, day,
                          filename_ref, load_prompt, value_text)
from .notices import notice, read_from

IDENTIFIERS = ("order", "invoice", "so")
ROW_PRIORITY = {"货代": 3, "整柜": 2, "货代或整柜": 2, "国内送货": 1, "不明": 0}
NOTICE_FIELDS = ("payer_conflicts", "bill_identity_conflicts", "external_shares")


def groups(bill):
    per_line = [f for f in bill["items"] if f["business_key"]]
    if len({compact(f["business_key"]["v"]) for f in per_line}) < 2:
        return {"整单": None}
    return {f["item_id"]: f["business_key"] for f in per_line}


def _cell_on_row(ref, row, column):
    try:
        p, r, head = [parse_ref(x) for x in (ref, row, column)]
    except ValueError:
        return False
    return ((p.file_id, p.area) == (r.file_id, r.area) == (head.file_id, head.area)
            and not p.comment and p.position == head.position.rstrip("0123456789") + r.position)


def _column_cell(book, table, row, role):
    ref = table.get(role)
    if ref:
        return next((k for k in book.covered(row) if _cell_on_row(k, row, ref)), None)
    return None


def _same_character_kind(left, right):
    return ((left.isdigit() and right.isdigit())
            or (category(left) in ("Lu", "Ll", "Lt") and category(right) in ("Lu", "Ll", "Lt")))


def _has_exact_identifier(text, value):
    """按首尾编号边界查找完整原格，保留 PDF 的数字到字母粘连。"""
    start = text.find(value)
    while start != -1:
        end = start + len(value)
        if ((start == 0 or not _same_character_kind(text[start - 1], value[0]))
                and (end == len(text) or not _same_character_kind(text[end], value[-1]))):
            return True
        start = text.find(value, start + 1)
    return False


def _verified_match(book, ship, bill, table, item, key):
    fid = bill["bill_id"]
    row = item.get("row")
    if row not in book.file(ship).rows():
        return None
    ref, ship_ref = item.get("source_ref"), item.get("ship_ref")
    source_value, ship_value = item.get("source_value"), item.get("ship_value")
    if (not bound(book, fid, source_value, ref) or not bound(book, ship, ship_value, ship_ref)
            or not any(_cell_on_row(ship_ref, row, table.get(role)) for role in IDENTIFIERS)):
        return None
    if (key and ref != key["ref"]) or ship_ref in table.values():
        return None
    is_filename = filename_ref(fid, ref)
    if source_value == value_text(book.value(ship_ref)):
        source_cells = ([book.file(fid).source_name] if is_filename else
                        [value_text(book.value(cell)) for cell in book.covered(ref)])
        if not any(v and _has_exact_identifier(v, source_value) for v in source_cells):
            return None
    else:
        roles = {entry.get("role") for entry in bill.get("keys", ())
                 if entry.get("ref") == ref and compact(entry.get("v")) == compact(source_value)}
        if roles == {"柜号"} or (not key and not is_filename and roles == {"其他"}):
            return None
    date_ref = _column_cell(book, table, row, "date")
    date_value = value_text(book.value(date_ref)) if date_ref else None
    ship_day = day(date_value)
    payer_ref = _column_cell(book, table, row, "declaration")
    raw_payer = value_text(book.value(payer_ref)) if payer_ref else None
    names = []
    for payer in map(as_dict, as_list(item.get("payers"))):
        short = payer.get("short")
        if (not isinstance(short, str) or not short.strip() or payer.get("ref") != payer_ref
                or payer.get("raw") != raw_payer):
            return None
        names.append("主体甲" if short == "渠道甲" else short)
    if raw_payer is None or not names:
        return None
    payers = list(dict.fromkeys(names))
    invoice_ref = _column_cell(book, table, row, "invoice")
    order_ref = _column_cell(book, table, row, "order")
    trucker_ref = _column_cell(book, table, row, "trucker")
    kind = item.get("row_kind")
    if not isinstance(kind, str) or kind not in ("货代", "整柜", "国内送货", "不明"):
        legacy = item.get("forwarder")
        kind = "货代或整柜" if legacy is True else "国内送货" if legacy is False else "不明"
    return {"row_ref": row, "ship_ref": ship_ref, "source_ref": ref, "source_value": source_value,
            "invoice": value_text(book.value(invoice_ref)), "order": value_text(book.value(order_ref)),
            "date": ship_day.isoformat() if ship_day else date_value, "payers": payers,
            "payer_ref": payer_ref, "payer_raw": raw_payer, "trucker_ref": trucker_ref,
            "trucker": value_text(book.value(trucker_ref)), "row_kind": kind,
            "fields": {k.rsplit("!", 1)[-1]: value_text(book.value(k)) for k in book.covered(row)}}


def _exact_row_sources(book, bill_file, ship_values, key=None):
    """逐格回读所有精确编号。逐行对账的各组仅查各自的原单备注。"""
    if key:
        original = [(ref, value_text(book.value(ref))) for ref in book.covered(key["ref"])]
    else:
        original = [("文件名", bill_file.source_name)]
        original.extend((ref, value_text(fact.value)) for ref, fact in bill_file.facts.items())
    original = [(ref, text) for ref, text in original if text]
    by_identifier = {}
    sources_by_row = {}
    for row, values in ship_values.items():
        sources = []
        for value in values.values():
            if not value or not value.strip():
                continue
            if value not in by_identifier:
                by_identifier[value] = [(ref, value) for ref, text in original if _has_exact_identifier(text, value)]
            sources.extend(by_identifier[value])
        if sources:
            sources_by_row[row] = list(dict.fromkeys(sources))
    return sources_by_row


def _missing_rows(book, bill_file, table, ship_rows, matches, *, ship_values=None, exact_by_row=None):
    """同列同原文和原单明确编号的出货行都不能漏交。"""
    if ship_values is None:
        ship_values = {row: {role: value_text(book.value(_column_cell(book, table, row, role)))
                             for role in IDENTIFIERS} for row in ship_rows}
    if exact_by_row is None:
        exact_by_row = _exact_row_sources(book, bill_file, ship_values)
    given = {m["row_ref"] for m in matches}
    anchored = {role: {ship_values[m["row_ref"]][role] for m in matches
                      if _cell_on_row(m["ship_ref"], m["row_ref"], table.get(role))}
                for role in IDENTIFIERS}
    missing = {}
    for row, values in ship_values.items():
        if row in given:
            continue
        same_column = any(v and v.strip() and v in anchored[role] for role, v in values.items())
        sources = exact_by_row.get(row, [])
        if same_column or sources:
            missing[row] = sources
    return missing


def _missing_text(book, table, missing):
    lines = []
    for row, sources in missing.items():
        trucker = value_text(book.value(_column_cell(book, table, row, "trucker")))
        dispatch = value_text(book.value(_column_cell(book, table, row, "dispatch")))
        evidence = "、".join(
            f"{ref}「{value}」" + (f"（原文「{cell}」）" if (cell := value_text(book.value(ref))) and cell != value else "")
            for ref, value in sources)
        lines.append(f"{row}【拖车】{trucker or '空'}【出货情况】{dispatch or '空'}"
                     + (f"；原单可核对的原文 {evidence}" if evidence else ""))
    return "\n".join(lines)


def _identity_conflict_reason(book, table, fid, matches, missing, exact_by_row):
    """为现有对不上结果列出文件名与正文各自可核对的出货行。"""
    by_row = defaultdict(list)
    for match in matches:
        by_row[match["row_ref"]].append(match)
    filename_only, body_only = [], []
    for row in dict.fromkeys((*by_row, *missing)):
        verified = by_row.get(row, [])
        citations = [*exact_by_row.get(row, ()), *((m["source_ref"], m["source_value"]) for m in verified)]
        filename = [(ref, val) for ref, val in citations if filename_ref(fid, ref)]
        body = [(ref, val) for ref, val in citations if not filename_ref(fid, ref)]
        if filename and body:
            continue
        if not filename and not body:
            continue
        invoice = value_text(book.value(_column_cell(book, table, row, "invoice")))
        order = value_text(book.value(_column_cell(book, table, row, "order")))
        declaration = value_text(book.value(_column_cell(book, table, row, "declaration")))
        # 未交付模型分类的候选只为说明已触发的漏行失败。这里仅展示明确的单一付款抬头映射。
        payer = "、".join(verified[0]["payers"]) if verified else {
            "渠道甲": "主体甲", "渠道乙": "主体戊", "买单": "主体戊",
        }.get(declaration, declaration)
        ref, value = (filename or body)[0]
        label = "文件名" if filename else f"正文 {ref}"
        viewpoint = (f"{label}「{value}」对应第 {parse_ref(row).position} 行"
                     f"（订单号 {order or '空'}、销售 Invoice {invoice or '空'}、付款抬头 {payer or '未明'}）")
        (filename_only if filename else body_only).append((invoice, payer, viewpoint))
    for invoice, payer, title in filename_only:
        for other_invoice, other_payer, details in body_only:
            if ((invoice and other_invoice and invoice != other_invoice)
                    or (payer and other_payer and payer != other_payer)):
                return f"文件名与正文指向不同票：{title}；{details}"
    return None


def _structured_notices(book, table, bill, answer):
    fid = bill["bill_id"]
    by_row = {m["row_ref"]: m for m in bill["shipment"]["matches"]}
    result = []
    conflicts = {}  # （【报关】原文，采用的抬头）→ 原单各处写的抬头；多条出货行写法相同的合成一条
    for event in map(as_dict, as_list(answer.get("payer_conflicts"))):
        row = event.get("row")
        match = by_row.get(row) if isinstance(row, str) else None
        value, ref = event.get("source_value"), event.get("source_ref")
        if match and bound(book, fid, value, ref):
            written, refs = conflicts.setdefault((match["payer_raw"], "、".join(match["payers"])), ({}, []))
            written["文件名" if filename_ref(fid, ref) else "抬头", value] = True
            refs.extend((ref, match["payer_ref"]))
    for (declared, adopted), (written, refs) in conflicts.items():
        result.append(notice(
            "重要", "付款抬头对不上",
            "、".join(f"{place}写的是「{value}」" for place, value in written)
            + f"；出货记录【报关】写的是「{declared}」；请款单按「{adopted}」出的。", refs,
            action="请核对付款抬头；不对的，改好出货记录的【报关】后重新执行。"))
    for event in map(as_dict, as_list(answer.get("bill_identity_conflicts"))):
        body, ref = event.get("source_value"), event.get("source_ref")
        filename = event.get("filename_value")
        if ref != "文件名" and bound(book, fid, body, ref) and bound(book, fid, filename, "文件名"):
            attach = notice("重要", "文件名和正文的单号不是同一票",
                            f"文件名写的是「{filename}」，正文写的是「{body}」{read_from(ref)}，不是同一票。"
                            "两边的销售发票号和付款抬头相同，照常出了请款单。", ["文件名", ref],
                            action="请核对这份原单是哪一票的。")
            if attach not in result:
                result.append(attach)
    for event in map(as_dict, as_list(answer.get("external_shares"))):
        row, ref = event.get("row"), event.get("factory_ref")
        if isinstance(row, str) and row in by_row and ref and ref == _column_cell(book, table, row, "factory"):
            factory = value_text(book.value(ref))
            attach = notice(
                "重要", "可能要和外厂分摊",
                f"对应的出货记录【工厂】写的是「{factory}」，请款单没有扣外厂的部分。", [ref],
                action="请在审核明细“完整数据”页按实际分摊修改该行的“本行我方承担额（原币）”，请款单需要时另行修改。",
            )
            if attach not in result:
                result.append(attach)
    return result


def _shipment_table(book, ship, answer):
    header = answer.get("header")
    table = {role: ref for role, ref in as_dict(answer.get("table")).items()
             if book.exists(ref) and ref in book.covered(header)}
    required = {"order", "invoice", "declaration", "trucker"}
    if not required <= table.keys() or any(parse_ref(ref).file_id != ship for ref in table.values()):
        return {}
    # 旧录音未返回此列的角色，仅在补问中展示明确标注的表头原文。
    if "dispatch" not in table:
        ref = next((x for x in book.covered(header) if book.value(x) == "出货情况"), None)
        if ref:
            table["dispatch"] = ref
    return table


def apply_links(book, ship, bills, answer):
    """旧录音的批次入口与正式按单执行共用同一判定。"""
    table = _shipment_table(book, ship, answer)
    ship_rows = tuple(row for row in book.file(ship).rows() if table
                      and parse_ref(row).area == parse_ref(table["order"]).area
                      and not _cell_on_row(table["order"], row, table["order"]))
    ship_values = {row: {role: value_text(book.value(_column_cell(book, table, row, role)))
                         for role in IDENTIFIERS} for row in ship_rows}
    responses = defaultdict(list)
    for a in map(as_dict, as_list(answer.get("groups"))):
        responses[(str(a.get("bill_id")), str(a.get("group")))].append(a)
    linked, excluded, errors = [], [], []
    if not table:
        errors.append(Problem(("table",), "请引用出货主表表头，以及订单、发票、报关、拖车原格。"))
    for bill in bills:
        fid = bill["bill_id"]
        found, failed, nearby = {}, [], []
        clear_failures, unchecked_failures = [], []
        group_keys = groups(bill)
        has_unmatched_group = False
        for gid, key in group_keys.items():
            records = responses.get((fid, gid), [])
            item = records[0] if len(records) == 1 else {}
            raw_matches = as_list(item.get("matches"))
            verified = [m for raw in map(as_dict, raw_matches)
                        if isinstance(raw.get("row"), str) and raw["row"] in ship_rows
                        if (m := _verified_match(book, ship, bill, table, raw, key))]
            matches = list({m["row_ref"]: m for m in verified}.values())
            failed_binding = bool(raw_matches and not matches)
            if len(records) != 1 or failed_binding:
                errors.append(Problem(("shipment", fid, gid), f"{fid}/{gid} 缺少唯一结果，或所列候选均无法回读原格。"))
            source = book.file(fid)
            exact_by_row = _exact_row_sources(book, source, ship_values, key)
            missing = _missing_rows(book, source, table, ship_rows, verified,
                                    ship_values=ship_values, exact_by_row=exact_by_row)
            if missing:
                errors.append(Problem(("shipment", fid, gid),
                                      f"{fid}/{gid} 漏交以下出货行，请和已交行一并回报并逐行判断类别：\n"
                                      + _missing_text(book, table, missing)))
            elif table and len(records) == 1 and not raw_matches:
                numbers = "；".join(f"{k.get('role') or '单号'}「{k['v']}」（{k['ref']}）"
                                   for k in bill["keys"] if k.get("role") != "柜号")
                scope = f"本组只用本行备注「{key['v']}」（{key['ref']}）核对。" if key else ""
                errors.append(Problem(("shipment", fid, gid),
                                      f"{fid}/{gid} 没有交回对应行。原单已识别的单号：{numbers or '无'}。{scope}"
                                      "合并、省略写法按语义理解，请重新逐行核对出货记录。"
                                      "对得上的在 matches 交回全部对应行；仍对不上的保持空列表，在 why 写明原因。"))
            if matches:
                highest = max(ROW_PRIORITY[m["row_kind"]] for m in matches)
                matches = [m for m in matches if ROW_PRIORITY[m["row_kind"]] in (0, highest)]
            terms = {(m["invoice"], frozenset(m["payers"])) for m in matches}
            if len(records) == 1 and matches and len(terms) == 1 and not missing:
                found[gid] = [
                    {k: v for k, v in match.items() if k != "source_value"}
                    for match in matches
                ]
                continue
            offered = [q.get("row") if isinstance(q, dict) else q for q in as_list(item.get("nearby"))]
            offered += [raw.get("row") for raw in map(as_dict, raw_matches)] + list(missing)
            candidates = [q for q in offered if isinstance(q, str) and q in ship_rows]
            for row in candidates:
                display = [value_text(book.value(_column_cell(book, table, row, key)))
                           for key in ("order", "invoice", "date", "trucker", "declaration")]
                nearby.append(" ".join(str(x) for x in (row, *display) if x))
            src = " ".join((key["ref"], key["v"])) if key else ""
            # 取舍仍按已验证的候选类别执行。与正文冲突的提示只用于已无法输出的原单。
            conflicting = (_identity_conflict_reason(book, table, fid, matches, missing, exact_by_row)
                           if missing or len(terms) > 1 else None)
            location = describe_position(key["ref"]) if key else ""
            subject = f"{location}的单号「{key['v']}」" if key else "这份原单的单号"
            checked_columns = ship_rows and all(role in table for role in IDENTIFIERS)
            confirmed_issue = False
            title = "和出货记录的对应关系没有确认"
            related = []
            if conflicting:
                failure = conflicting
                observed_refs = {ref for citations in exact_by_row.values() for ref, _ in citations}
                observed_refs.update(m["source_ref"] for m in matches)
                user_reason = conflicting.removeprefix("文件名与正文指向不同票：").replace("」对应第", "」对应出货记录第").replace("；正文 ", "；正文")
                for ref in sorted(observed_refs, key=len, reverse=True):
                    if not filename_ref(fid, ref):
                        user_reason = user_reason.replace(ref, describe_position(ref))
                user_reason += "。"
                title = "文件名和正文的单号不是同一票"
                confirmed_issue = True
            elif missing:
                failure = "出货关联仍有漏交行：" + "、".join(missing)
                user_reason = f"出货记录中有与{subject}相同的编号，本次未能确认对应关系。"
            elif len(terms) > 1:
                failure = "候选分属不同销售 Invoice 或付款抬头"
                user_reason = f"{subject}在出货记录中对应到不同的销售发票号或付款抬头，无法确定应使用哪条记录。"
                title = "对应到几条不同的出货记录"
                confirmed_issue = True
                line_date = next((f["business_date"] for f in bill["items"] if key and f["item_id"] == gid), None)
                written = as_dict(line_date or bill.get("bill_date")).get("v") or as_dict(bill.get("business_date")).get("v")
                bill_day = day(written)
                user_reason += f"原单日期：{bill_day.isoformat() if bill_day else written or '没有'}。"
                related = [
                    f"{describe_position(m['row_ref'])}（装柜时间 {m['date'] or '没有'}，销售发票号 {m['invoice'] or '未填写'}，"
                    f"付款抬头 {'、'.join(m['payers'])}）" for m in matches
                ]
            elif failed_binding:
                failure = "模型所列单号或原格未通过核对"
                user_reason = f"未能核实{subject}与出货记录的对应关系。"
            else:
                has_unmatched_group = True
                failure = "未取得可核对的对应行"
                if checked_columns:
                    checked = "出货记录【订单号】【发票号】【SO号】"
                    absence = (f"{key['ref']} 的 {key['v']}：{checked}中没有与它完整相同的编号" if key else
                               f"原单文件名和正文中没有与{checked}完整相同的编号")
                    failure = f"{absence}，也{failure}"
                    user_reason = f"{subject}在出货记录中找不到对应行。"
                    title = "出货记录里找不到"
                    confirmed_issue = True
                else:
                    user_reason = f"未能核实{subject}与出货记录的对应关系。"
            if related:
                user_reason += "对应的出货记录有：" + "；".join(related) + "。"
            visible = clear_failures if confirmed_issue else unchecked_failures
            visible.append((user_reason, location, key["ref"] if key else None, title))
            failed.append((src or "原单运输单号或文件名", failure))
        if failed:
            reasons = [reason for _, reason in failed]
            if has_unmatched_group:
                for gid, matches in found.items():
                    key = group_keys[gid]
                    rows = sorted(int(parse_ref(m["row_ref"]).position) for m in matches)
                    row_numbers = "、".join(map(str, rows))
                    reasons.append(f"同单 {key['ref']} 的 {key['v']} 对应出货第 {row_numbers} 行")
            visible = clear_failures or unchecked_failures
            excluded.append({"bill_id": fid, "source_name": bill["source_name"],
                             "source_line": "；".join(src for src, _ in failed),
                             "reason": "；".join(reasons), "candidates": list(dict.fromkeys(nearby)),
                             "verified_groups": found,
                             "user_title": visible[0][3],
                             "user_reason": "".join(dict.fromkeys(entry[0] for entry in visible)),
                             "user_location": "；".join(dict.fromkeys(entry[1] for entry in visible if entry[1])),
                             "user_refs": list(dict.fromkeys(entry[2] for entry in visible if entry[2])),
                             "user_action": ("请核对原单该行的单号，补写或更正后重新执行。"
                                             if all(entry[2] for entry in visible) else None)})
            continue
        all_matches = {m["row_ref"]: m for entries in found.values() for m in entries}
        matches = list(all_matches.values())
        bill["shipment"] = {"matches": matches, "status": "对应"}
        bill["group_matches"] = {gid: list(rows) for gid, rows in found.items()}
        bill["payers"] = list(dict.fromkeys(p for m in matches for p in m["payers"]))
        bill["item_payers"] = {g: list(dict.fromkeys(p for m in rows for p in m["payers"])) for g, rows in found.items()}
        bill["invoices"] = list(dict.fromkeys(m["invoice"] for m in matches if m["invoice"]))
        bill["pis"] = list(dict.fromkeys(m["order"] for m in matches if m["order"]))
        bill["load_dates"] = sorted({m["date"] for m in matches if m["date"]})
        for gid, rows in found.items():
            if len(rows) > 1:
                key = group_keys[gid]
                bill["bill_notices"].append(notice(
                    "一般", "对应到多条出货记录",
                    (f"单号「{key['v']}」" if key else "") + f"在出货记录里有 {len(rows)} 行，销售发票号和付款抬头都相同，照常出了请款单。",
                    [m["row_ref"] for m in rows], action="请在费用核对明细里查看这些出货记录。"))
            elif rows[0]["row_kind"] == "国内送货" and rows[0]["trucker"]:
                m = rows[0]
                bill["bill_notices"].append(notice(
                    "一般", "出货记录的【拖车】不是货代",
                    f"是货代的原单，但出货记录【拖车】写的是「{m['trucker']}」，照常出了请款单。",
                    [m["trucker_ref"]], action="请核对这笔费用该不该由货代收。"))
        bill["bill_notices"].extend(_structured_notices(book, table, bill, answer))
        linked.append(bill)
    return linked, excluded, errors


def _link_key(item):
    return ("shipment", str(item.get("bill_id")), str(item.get("group")))


def merge_link_reply(previous, reply, problems):
    """按固定组号合并补正，仅替换返回的目标组，保留已核对的组及提示。"""
    targets = {p.key for p in problems}
    merged = dict(previous)
    if ("table",) in targets:
        merged.update({k: reply[k] for k in ("header", "table") if k in reply})
    prior_groups = list(map(as_dict, as_list(previous.get("groups"))))
    prior_by_target = defaultdict(list)
    for group in prior_groups:
        prior_by_target[_link_key(group)].append(group)
    replacements = []
    for patch in map(as_dict, as_list(reply.get("groups"))):
        target = _link_key(patch)
        if target not in targets:
            continue
        earlier = prior_by_target[target]
        if len(earlier) == 1:
            updated = list(map(as_dict, as_list(patch.get("matches"))))
            citations = {(str(m.get("row")), str(m.get("ship_ref"))) for m in updated}
            original = [m for m in map(as_dict, as_list(earlier[0].get("matches")))
                        if (str(m.get("row")), str(m.get("ship_ref"))) not in citations]
            # 补漏行时保留已有的引证，防止换用同一行的另一格而绕开完整性核对。
            # 已有或补回的每条引证仍由 apply_links 回读后才采用。
            patch = {**patch, "matches": original + updated}
        replacements.append(patch)
    replaced = {_link_key(g) for g in replacements}
    merged["groups"] = [g for g in prior_groups if _link_key(g) not in replaced] + replacements
    for field in NOTICE_FIELDS:
        retained = as_list(previous.get(field))
        replacement = as_list(reply.get(field))
        merged[field] = retained + [event for event in replacement if event not in retained]
    return merged


def link_shipments(service, book, ship, bills, records, *, concurrency=1):
    if not bills:
        return [], []
    context = load_prompt("04_shipment_link.txt") + "\n\n【出货记录】\n" + book.file(ship).text

    def link_one(b):
        return _link_one(service, book, ship, b, context)

    linked, excluded = [], []
    with ThreadPoolExecutor(min(concurrency, len(bills))) as pool:
        for accepted, unlinked, local in pool.map(link_one, bills):
            linked.extend(accepted)
            excluded.extend(unlinked)
            records.extend(local)
    return linked, excluded


def _link_one(service, book, ship, b, context):
    sources = {}
    for entry in (*b["keys"], b["bill_no"], b["transport_ref"]):
        ref = as_dict(entry).get("ref")
        if ref and (value := value_text(book.value(ref))):
            sources[ref] = value
    payload = {"bill_id": b["bill_id"], "source_name": b["source_name"], "keys": b["keys"],
                "key_source_cells": sources,
                "filename_clues": b["filename_clues"], "bill_no": b["bill_no"],
                "transport_ref": b["transport_ref"], "bill_to": b["bill_to"],
                "vendor": b["vendor"], "doc_kind": b["doc_kind"], "groups": groups(b)}

    def render_payload(entry):
        return context + "\n\n【待关联原单】\n" + json.dumps(entry, ensure_ascii=False, separators=(",", ":"))

    def repair(previous, problems):
        targeted = {p.key[2] for p in problems if p.key[0] == "shipment"}
        entry = {**payload, "groups": {gid: key for gid, key in payload["groups"].items()
                                      if not targeted or gid in targeted}}
        earlier = [g for g in map(as_dict, as_list(previous.get("groups"))) if g.get("group") in targeted]
        errors = "\n".join(p.text for p in problems)
        text = (render_payload(entry) + "\n\n【需补正组的原回答】\n"
                + json.dumps(earlier, ensure_ascii=False, separators=(",", ":"))
                + "\n\n【需要更正】\n只返回需补正的组，每组返回完整 matches。其他组已有结果。\n" + errors)
        return text, lambda reply: merge_link_reply(previous, reply, problems)

    local = []
    answer, _ = ask_with_reask(service, render_payload(payload),
                               lambda a: apply_links(book, ship, [deepcopy(b)], a)[2],
                               stage="出货关联", unit=b["bill_id"], timeout=360, records=local,
                               repair=repair, max_reasks=1,
                               response_fields=("groups",))
    linked, excluded, _ = apply_links(book, ship, [b], answer)
    return linked, excluded, local
