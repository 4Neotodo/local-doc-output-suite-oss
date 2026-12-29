"""出货关联（basis_rule_spec §4.2）：每批一次调用（prompt 04），含混入文件判定。

模型给出每条月结业务行对应的出货行、对应状态和付款抬头位置，并指出表头行及“业务员”“装柜日期”
两列的表头位置；出货记录的各列由程序按行位置整行带出，模型不抄写。拖车行以出货记录为准
（human_spec §6.1 第 4 列）：模型按月结账单给出出货记录里写明的拖车行简称及所在格；出货记录
未写明时取月结单文件名里的简称；矛盾或都没有时留空（“拖车行未明”）。程序核对简称确实写在
所引格或文件名里。程序只核对位置存在、取值出自所引位置、每条业务行
都有结果（AGENTS §14 ①③），不通过时退回重问，最多 2 次。
"""
from __future__ import annotations

import json
import re

from .facts import FactBook, parse_ref
from .notices import make, without_codes
from .issue_groups import link_groups
from .recognition import (BillRecognition, CallRecord, Problem, _row_key, as_dict, as_list, ask_with_reask,
                          load_prompt, present, value_text)

PROMPT_FILE = "04_出货关联prompt.txt"
# basis_rule_spec §6 初值 300 秒；实测 120 行出货记录＋28 条业务行在 300 秒内未返回（默认、备用模型都超时），调到 900 秒。
ATTEMPT_TIMEOUT_SECONDS = 900
STATUSES = ("对应", "候选", "未对应")
FROM_FILE_NAME = "文件名"  # truckers[].ref 取值依据为月结单文件名时的写法
# 送模预审的核对说明必须保持原样；展示给用户的审核意见另用通俗写法。
PAYER_REF_PROMPT_NOTE = "付款抬头的报关原格或原文无法核对"
PAYER_REF_DISPLAY_NOTE = "付款抬头的报关原表该格或原文无法核对"
ROW_FIELDS = (("invoice", "发票号"), ("order", "订单号"), ("container", "柜号"), ("load_date", "装柜日期"),
              ("port", "起运港"), ("container_type", "柜型"), ("load_address", "装货地址"), ("carrier", "船司"),
              ("declaration", "账单后附报关抬头"))
_CELL = re.compile(r"^([A-Z]{1,3})([1-9][0-9]*)$")


def build_prompt(book: FactBook, ship_file_id: str, results: list[BillRecognition]) -> str:
    prompt = load_prompt(PROMPT_FILE).replace("{S}", ship_file_id)
    clue_lines = []
    for result in results:
        role = "无法识别" if result.unrecognized else result.role
        clues = "；".join(f"{item['from']}{item['kind']} {item['text']}" for item in _clues(result)) or "无"
        clue_lines.append(f"{result.file_id} 文件名 {json.dumps(result.source_name, ensure_ascii=False)}｜识别为 {role}｜线索：{clues}")
    row_lines = []
    for result in results:
        if result.bill is None:
            continue
        vendor = result.bill["vendor"]["short"] or "未识别"
        to = result.bill.get("to") or {}
        if to.get("v"):
            clue_lines.append(f"{result.file_id} 账单 TO／客户 {to['v']}（{to['ref']}）")
        for row in result.rows:
            values = "；".join(f"{label}={row['fields'][key]['v']}" for key, label in ROW_FIELDS
                              if row["fields"].get(key, {}).get("v") is not None)
            if row["fields"].get("declaration", {}).get("ref"):
                values += f"（{row['fields']['declaration']['ref']}）"
            if to.get("ref"):
                values += f"；账单 TO／客户={to['v']}（{to['ref']}）"
            row_lines.append(f"{row['row_id']}｜拖车行 {vendor}｜{values}")
    return (f"{prompt}\n\n【出货记录表】\n{book.file(ship_file_id).text}\n\n【各份单据的线索】\n" + "\n".join(clue_lines)
            + "\n\n【月结业务行】\n" + ("\n".join(row_lines) or "无"))


def _clues(result: BillRecognition) -> list[dict]:
    return [{"from": str(as_dict(item).get("from") or ""), "kind": str(as_dict(item).get("kind") or ""),
             "text": str(as_dict(item).get("text") or "")} for item in as_list(result.answer.get("clues"))]


def _in_file(ref: object, file_id: str) -> bool:
    try:
        return present(ref) and parse_ref(ref).file_id == file_id
    except ValueError:
        return False


def _row_ref(book: FactBook, ref: str) -> str | None:
    """出货行位置规范成整行写法 F6!Sheet1!10；该行须有内容。"""
    key = _row_key(ref)
    if key is None:
        return None
    row = f"{key[0]}!{key[1]}!{key[2]}"
    return row if book.exists(row) else None


def _bound_column(book: FactBook, table: dict, role: str, ref: str, rows: list, ship_file_id: str) -> bool:
    """只采用关联行上指定业务栏的原格；核对原文来自程序回读，规范简称由模型适用业务规则。"""
    if not _in_file(ref, ship_file_id) or book.fact(ref) is None:
        return False
    parsed = parse_ref(ref)
    cell = _CELL.fullmatch(parsed.position)
    if not cell or parsed.comment or _row_key(ref) not in {_row_key(r) for r in rows if present(r)}:
        return False
    header = _row_key(table.get("header_row") or "")
    if not header or header[:2] != (parsed.file_id, parsed.area):
        return False
    header_cell = f"{parsed.file_id}!{parsed.area}!{cell[1]}{header[2]}"
    if present(table.get(role)):
        return table[role] == header_cell and book.fact(header_cell) is not None
    # 历次回答的 table 只给业务员与装柜日；表头原文仍能直接证明【报关】这一列。
    return role == "declaration" and (value_text(book.value(header_cell)) or "").strip() == "报关"


def _same_order(value, left, right):
    # §3.2：只核模型给的完整原文，不拆号、不展开短号。边界排除字母、数字和连字符。
    if not present(value):
        return False
    def independent(text):
        for match in re.finditer(re.escape(value.strip()), text or ''):
            before = text[match.start() - 1] if match.start() else ''
            after = text[match.end():match.end() + 1]
            if not any(c.isalnum() or c == '-' for c in (before, after)):
                return True
        return False

    return independent(left) and independent(right)


def check_link(book: FactBook, ship_file_id: str, results: list[BillRecognition], answer: dict) -> list[Problem]:
    problems: list[Problem] = []
    wanted = {row['row_id']: row for result in results if result.bill is not None for row in result.rows}
    file_ids = {result.file_id for result in results}

    def bad_ref(label: str, ref: object) -> None:
        if present(ref) and not (_in_file(ref, ship_file_id) and book.exists(ref)):
            problems.append(Problem(("ref", label, ref), f"{label} 的位置 {ref} 不在出货记录表中或为空。"))

    table = as_dict(answer.get("table"))
    if not (_in_file(table.get("header_row"), ship_file_id) and _row_ref(book, table["header_row"])):
        problems.append(Problem(("header",), "table.header_row 须写出货记录表表头所在行的位置。"))
    for key in ("salesperson", "load_date", "declaration", "factory", "invoice", "pi", "container", "client_order"):
        bad_ref(f"table.{key}", table.get(key))
    for index, item in enumerate(as_list(answer.get("files"))):
        item = as_dict(item)
        if item.get("file") not in file_ids:
            problems.append(Problem(("file", index), f"files[{index}].file 不是本次的单据序号。"))
        for ref in as_list(item.get("ship_rows")):
            bad_ref(f"files[{index}].ship_rows", ref)
        bad_ref(f"files[{index}].trucker_ref", item.get("trucker_ref"))
    names = {result.file_id: result.source_name for result in results if result.bill is not None}
    for index, item in enumerate(as_list(answer.get("truckers"))):
        item = as_dict(item)
        if item.get("file") not in names:
            problems.append(Problem(("trucker-file", index), f"truckers[{index}].file 不是本次的月结账单序号。"))
        elif (text := _trucker_problem(book, ship_file_id, names[item["file"]], item)) is not None:
            problems.append(Problem(("trucker", index), f"truckers[{index}] {text}。"))
    seen: dict[str, int] = {}
    for item in as_list(answer.get("rows")):
        item = as_dict(item)
        rid = item.get("id")
        seen[rid] = seen.get(rid, 0) + 1
        if rid not in wanted:
            problems.append(Problem(("unknown-row", str(rid)), f"rows 里的 {rid} 不是给出的月结业务行。"))
            continue
        status = item.get("status")
        if status not in STATUSES:
            problems.append(Problem(("status", rid), f"{rid} 的 status 须为 对应、候选、未对应 之一。"))
        ship_rows = as_list(item.get("ship_rows"))
        if status in ("对应", "候选") and not ship_rows:
            problems.append(Problem(("no-ship-rows", rid), f"{rid} 写了“{status}”但没有给出出货行位置。"))
        for ref in ship_rows:
            bad_ref(f"{rid}.ship_rows", ref)
        if status == '对应' and item.get('order_match') == '部分相同' and len(ship_rows) == 1:
            ref = ship_rows[0]
            source = _row_ref(book, ref) if _in_file(ref, ship_file_id) else None
            pi = table.get('pi')
            column = _CELL.fullmatch(parse_ref(pi).position) if _in_file(pi, ship_file_id) else None
            left = wanted[rid]['fields'].get('order', {}).get('v')
            right = _common(book, [source], column[1])['v'] if source and column else None
            if not _same_order(item.get('same_order'), left, right):
                problems.append(Problem(('same-order', rid),
                    f'{rid} 的 same_order 未能在两格中核到独立完整号。账单：{left or "未填"}；出货：{right or "未填"}。'
                    '请核对是否确有多个订单部分相同，照抄共同完整号；仅写法相近的按候选处理。'))
        for index, payer in enumerate(as_list(item.get("payers"))):
            payer = as_dict(payer)
            ref = payer.get("ref")
            if (not _bound_column(book, table, "declaration", ref, ship_rows, ship_file_id)
                    or (present(payer.get("raw")) and payer["raw"] != value_text(book.value(ref)))):
                problems.append(Problem(("payer-ref", rid, index),
                                        f"{rid} 的付款抬头须引用已匹配出货行的报关原格，raw 填该格完整原文。"))
        factory = item.get("external_factory_ref")
        if present(factory) and not _bound_column(book, table, "factory", factory, ship_rows, ship_file_id):
            problems.append(Problem(("factory-ref", rid), f"{rid} 的外厂提示须引用已匹配出货行的工厂原格。"))
    missing = [rid for rid in wanted if rid not in seen]
    if missing:
        problems.append(Problem(("missing", tuple(missing)), f"以下业务行没有结果：{'、'.join(missing)}。每条业务行都要有一项。"))
    repeated = [rid for rid, count in seen.items() if count > 1]
    if repeated:
        problems.append(Problem(("repeated", tuple(repeated)), f"以下业务行出现了多次：{'、'.join(map(str, repeated))}。"))
    return problems


def link(service, book: FactBook, ship_file_id: str, results: list[BillRecognition], *,
         records: list[CallRecord] | None = None) -> tuple[dict, list[Problem]]:
    asked, pending = set(), []

    def check(value):
        pending.clear()
        retry = []
        for problem in check_link(book, ship_file_id, results, value):
            if problem.key in asked:
                pending.append(problem)
            else:
                retry.append(problem)
                if problem.key[0] == 'same-order':
                    asked.add(problem.key)
        return retry

    answer, problems = ask_with_reask(service, build_prompt(book, ship_file_id, results), check,
                                      stage='出货关联', unit=ship_file_id, timeout=ATTEMPT_TIMEOUT_SECONDS,
                                      records=records)
    return answer, problems + pending


def apply_link(book: FactBook, ship_file_id: str, results: list[BillRecognition], answer: dict,
               problems: list[Problem]) -> dict:
    """写入出货关联、付款抬头和拖车行，返回出货表、忽略文件、逐账单的阻断行及提示。

    剩余问题：出错的位置丢弃；没有结果的行按“未对应”并写明；表头位置出错时业务员、装柜日期留空。"""
    bad = {item.key[2] for item in problems if item.key[0] == "ref"}

    def ok(ref: object) -> bool:
        return present(ref) and ref not in bad and _in_file(ref, ship_file_id) and book.exists(ref)

    table = as_dict(answer.get("table"))
    header = _row_ref(book, table["header_row"]) if _in_file(table.get("header_row"), ship_file_id) else None
    columns: list[tuple[str, str]] = []  # （列字母、表头文字）
    invoice_index = None
    header_area = header.rsplit("!", 1)[0] if header else None
    if header is not None:
        for index, cell in enumerate(book.covered(header)):
            if cell == table.get("invoice"):
                invoice_index = index
            columns.append((_CELL.match(parse_ref(cell).position)[1], value_text(book.value(cell)) or ""))
    column_of = {key: _CELL.match(parse_ref(table[key]).position)[1] for key in ("salesperson", "load_date", "invoice", "pi", "container")
                 if ok(table.get(key)) and _CELL.match(parse_ref(table[key]).position)}

    ignored: dict[str, tuple[str, list[str]]] = {}
    verdicts: dict[str, str] = {}
    for item in as_list(answer.get("files")):
        item = as_dict(item)
        refs = [ref for ref in [*as_list(item.get("ship_rows")), item.get("trucker_ref")] if ok(ref)]
        reason = "；".join(text for text in (str(item.get("verdict") or ""), str(item.get("reason") or "")) if text)
        verdicts[item.get("file")] = str(item.get("verdict") or "")
        ignored[item.get("file")] = (reason or "核对出货记录后判为非月结拖车单据", refs)

    # 拖车行只取模型按出货记录（或出货记录未写明时按文件名）核定、且取值核对通过的简称；
    # 留空、矛盾或核对不过时为空（显示“拖车行未明”），不回退到账单正文的出账方。
    names = {result.file_id: result.source_name for result in results if result.bill is not None}
    chosen: dict[str, tuple[str, str | None]] = {}
    for item in as_list(answer.get("truckers")):
        item = as_dict(item)
        short, ref, file_id = str(item.get("short") or "").strip(), item.get("ref"), item.get("file")
        if (short and file_id in names and file_id not in chosen
                and _trucker_problem(book, ship_file_id, names[file_id], item) is None):
            chosen[file_id] = (short, None if ref == FROM_FILE_NAME else ref)
    for result in results:
        if result.bill is not None:
            result.bill["vendor"]["short"], result.bill["vendor"]["short_ref"] = chosen.get(result.file_id, (None, None))

    by_row = {as_dict(item).get("id"): as_dict(item) for item in as_list(answer.get("rows"))}
    ship_source_name = book.file(ship_file_id).source_name
    notices = []
    blocked = {}
    for result in results:
        if result.bill is None or result.file_id in ignored:
            continue
        blocked_rows = []
        for row in result.rows:
            item = by_row.get(row["row_id"], {"status": "未对应", "why": "未取得出货关联结果"})
            shipment = row["shipment"]
            refs = []
            unverified = []
            for ref in as_list(item.get("ship_rows")):
                normalized = _row_ref(book, ref) if ok(ref) else None
                if normalized is None:
                    unverified.append(str(ref))
                elif normalized not in refs:
                    refs.append(normalized)
                    if normalized.rsplit("!", 1)[0] != header_area:
                        unverified.append(normalized)
            status = item.get("status") if item.get("status") in STATUSES else "未对应"
            why = str(item.get("why") or "")
            if status != "未对应" and not refs:
                status, why = "未对应", (why + "；" if why else "") + "出货行位置无法核对"
            if item.get("order_match") in ("相同", "部分相同"):
                shipment["order_match"] = item["order_match"]
            if status == '对应' and item.get('order_match') == '部分相同':
                left = row['fields'].get('order', {}).get('v')
                right = _common(book, refs, column_of.get('pi'))['v']
                if len(refs) != 1 or not _same_order(item.get('same_order'), left, right):
                    status = '候选'
                    why = why or '未能核实共同的完整订单号或唯一的出货行，请核对订单号写法。'
            shipment["status"], shipment["why"] = status, why
            shipment["matches"] = [{"row_ref": _first_cell(book, ref),
                                    "values": [value_text(book.value(f"{ref.rsplit('!', 1)[0]}!{letter}{ref.rsplit('!', 1)[1]}"))
                                               for letter, _title in columns]} for ref in refs]
            for key, letter in column_of.items():
                shipment[key] = _common(book, refs, letter)
            order_ref, invoice = item.get("invoice_order_ref"), item.get("invoice_from_order")
            if (status == "对应" and present(invoice) and not shipment.get("invoice", {}).get("v")
                    and _bound_column(book, table, "client_order", order_ref, refs, ship_file_id)):
                original = value_text(book.value(order_ref))
                if original and invoice.strip() != original and invoice.strip().endswith(original):
                    shipment["invoice"] = {"v": invoice.strip(), "ref": order_ref}
            factory = item.get("external_factory_ref")
            if _bound_column(book, table, "factory", factory, refs, ship_file_id):
                shipment["external_factory"] = {"v": value_text(book.value(factory)), "ref": factory}
            payers = _linked_payers(book, ship_file_id, table, refs, item, status)
            row["payers"] = payers
            reason = _unmatched_reason(row, refs, invoice_index, unverified, ship_file_id,
                                       ship_source_name=ship_source_name, bill_source_name=result.source_name)
            if reason:
                container = (row["fields"].get("container") or {}).get("v")
                blocked_rows.append({"ref": row["source_row"], "text": reason,
                                     "brief": _user_bill_row(row["source_row"], result.source_name, with_file=False)
                                              + (f"（柜号 {container}）" if container else "")})
            conflict = item.get("payer_conflict")
            if present(conflict):
                shipment["payer_conflict"] = without_codes(conflict)
            for problem in problems:
                if problem.key[:2] == ("payer-ref", row["row_id"]):
                    result.row_notes.setdefault(row["row_id"], []).append(PAYER_REF_PROMPT_NOTE)
                    break
        if blocked_rows:
            blocked[result.file_id] = blocked_rows
            notices.append(make(
                "重要", "有账单没有输出",
                f"《{result.source_name}》有 {len(blocked_rows)} 行对不上出货记录，这份账单不进明细，也不出请款单："
                + "、".join(issue["brief"] for issue in blocked_rows) + "。",
                action="请在账单文件名或这些行补上对应的销售 Invoice 和日期，再重新执行。逐行原因见明细表“本批次概览”。",
                refs=[issue["ref"] for issue in blocked_rows]))
    valid = [r for r in results if r.bill and r.file_id not in blocked and r.file_id not in ignored]
    rows = [row for result in valid for row in result.rows]
    context = {"bills": [r.bill for r in valid], "rows": rows, "names": names}
    notices.extend(issue.notice() for issue in link_groups(context, rows))
    for result in results:
        if result.file_id in ignored:
            reason, refs = ignored[result.file_id]
            freight = "货代" in verdicts.get(result.file_id, "")
            notices.append(make(
                "重要", "有文件没有处理",
                f"《{result.source_name}》是货代的单，不是月结拖车账单，没有处理。" if freight
                else f"《{result.source_name}》没有处理：{without_codes(reason)}。",
                action="请放到“货代费用审核与内部请款”处理。" if freight
                else "确实是月结拖车账单的，请在文件名补上对应的销售 Invoice，再重新执行。",
                refs=refs))
        elif result.role != "月结账单":
            kind = f"是{result.role}，" if result.role != "其他" else ""
            notices.append(make("重要", "有文件没有处理", f"《{result.source_name}》{kind}不是月结拖车账单，没有处理。",
                                action="请核对是否放错了文件。"))
    return {"shipment": {"file_id": ship_file_id, "columns": [title for _letter, title in columns]},
            "ignored": ignored, "blocked": blocked, "notices": notices}


def _linked_payers(book, ship_file_id, table, refs, item, status):
    if status == "未对应":
        return []
    payers = {}
    names_by_row = {}
    for payer in map(as_dict, as_list(item.get("payers"))):
        ref, short = payer.get("ref"), payer.get("short")
        if not present(short) or not _bound_column(book, table, "declaration", ref, refs, ship_file_id):
            continue
        raw = value_text(book.value(ref))
        if present(payer.get("raw")) and payer["raw"] != raw:
            continue
        names_by_row.setdefault(_row_key(ref), set()).add(short)
        payers.setdefault(short, {"short": short, "ref": ref, "raw": raw, "rule": str(payer.get("rule") or "")})

    if status == "候选" and len(refs) > 1 and payers:
        # 所有候选必须支持同一组付款人，包括共同分摊的情形；只取交集会把余款错归给一方。
        if any(names != payers.keys() for names in names_by_row.values()):
            return []
        if len(names_by_row) < len(refs):
            # 模型可对完全相同的报关原文只引用一次；原文不同时须逐行给出一致的映射。
            first = next(iter(payers.values()))
            letter = _CELL.fullmatch(parse_ref(first["ref"]).position)[1]
            if not _common(book, refs, letter)["v"]:
                return []
    return list(payers.values())


def _user_ship_row(ref: str, ship_file_id: str | None, ship_source_name: str | None = None) -> str:
    """将出货行位置编号转为经办人可读写法，复用 detail_workbook.format_ref（基于 facts.parse_ref）。"""
    from .detail_workbook import format_ref

    files_by_id = {}
    if ship_file_id:
        files_by_id[ship_file_id] = {"source_name": ship_source_name or "", "role": "出货记录"}
    else:
        try:
            parsed = parse_ref(ref)
        except ValueError:
            parsed = None
        if parsed is not None:
            files_by_id[parsed.file_id] = {"source_name": ship_source_name or "", "role": "出货记录"}
    return format_ref(ref, files_by_id, source_name=ship_source_name, with_file=False, as_row=True)


def _user_bill_row(ref: str, source_name: str, *, with_file: bool = True) -> str:
    """将账单业务行位置编号转为经办人可读写法，复用 detail_workbook.format_ref（基于 facts.parse_ref）。"""
    from .detail_workbook import format_ref

    return format_ref(ref, {}, source_name=source_name or "", with_file=with_file, as_row=True)


def _unmatched_reason(row, refs, invoice_index, unverified, ship_file_id=None,
                      *, ship_source_name: str | None = None, bill_source_name: str | None = None):
    shipment = row["shipment"]
    reasons = []
    if shipment["status"] == "未对应":
        reasons.append("未对应出货记录")
    elif shipment["status"] == "候选":
        if unverified:
            reasons.append("可能对应的出货行位置或所属表头无法核对（"
                           + "、".join(_user_ship_row(r, ship_file_id, ship_source_name) for r in unverified)
                           + "），无法确认共同付款抬头")
        if invoice_index is not None:
            values = (match["values"][invoice_index] for ref, match in zip(refs, shipment["matches"])
                      if ref not in unverified)
            invoices = {value for value in values if present(value)}
            if len(invoices) > 1:
                reasons.append("可能对应的出货行分属不同的销售 Invoice（" + "、".join(sorted(invoices)) + "）")
        if not row["payers"] and not unverified:
            reasons.append("可能对应的出货行无法确定相同的付款抬头")
    if not reasons:
        return None

    source = row["source_row"]
    key = _row_key(source)
    label = f"{key[1]} 原单第{key[2]}行" if key else _user_bill_row(source, bill_source_name or "", with_file=False)
    fields = row["fields"]
    details = [f"{title} {fields[name]['v']}" for name, title in
               (("invoice", "销售 Invoice"), ("order", "订单号"), ("container", "柜号"), ("load_date", "装柜日期"))
               if fields.get(name, {}).get("v")]
    if refs:
        reasons.append("相近的可能对应行 " + "、".join(_user_ship_row(r, ship_file_id, ship_source_name) for r in refs))
    if shipment["why"]:
        reasons.append(shipment["why"])
    return "，".join([label, *details]) + "：" + "；".join(reasons)


def blocked_message(source_name, issues):
    return (f"未输出 {source_name}：{len(issues)} 行对不上出货记录，本账单不进明细、不出请款单。"
            "请在账单文件名或该行补写对应的销售 Invoice 和日期后重新执行。\n"
            + "\n".join(issue["text"] for issue in issues))


def _trucker_problem(book: FactBook, ship_file_id: str, source_name: str, item: dict) -> str | None:
    """拖车行取值绑定（§14①）：简称须写在所引的出货记录那一格里，或写在该月结单的文件名里。两项都留空不算问题。"""
    short, ref = str(item.get("short") or "").strip(), item.get("ref")
    if not short and not present(ref):
        return None
    if not short:
        return f"给了依据 {ref} 但没有写拖车行简称"
    if ref == FROM_FILE_NAME:
        return None if short in (source_name or "") else f"的拖车行“{short}”不在该月结单的文件名里"
    if not present(ref):
        return f"写了拖车行“{short}”，但没有给出依据（出货记录那一格的位置，或“文件名”）"
    if not (_in_file(ref, ship_file_id) and book.exists(ref)):
        return f"的依据位置 {ref} 不在出货记录表中或为空"
    if short not in (value_text(book.value(ref)) or ""):
        return f"的拖车行“{short}”没有写在 {ref} 这一格里"
    return None


def _first_cell(book: FactBook, row_ref: str) -> str:
    cells = book.covered(row_ref)
    return cells[0] if cells else row_ref


def _common(book: FactBook, refs: list[str], letter: str | None) -> dict:
    """各对应／候选行该列的共同值；不一致或缺列时留空，不猜。"""
    if letter is None or not refs:
        return {"v": None, "ref": None}
    cells = [f"{ref.rsplit('!', 1)[0]}!{letter}{ref.rsplit('!', 1)[1]}" for ref in refs]
    values = {value_text(book.value(cell)) for cell in cells}
    if len(values) != 1 or None in values:
        return {"v": None, "ref": None}
    return {"v": values.pop(), "ref": cells[0]}
