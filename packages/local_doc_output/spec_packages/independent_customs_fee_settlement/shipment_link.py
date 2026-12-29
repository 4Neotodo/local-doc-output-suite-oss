# Source: monthly_trucking_fee_audit@adf043d8
"""整批出货对应，按模型指出的物理行带出原字段，并执行规格第三节的单据门禁。"""
from __future__ import annotations

import json
import re
from collections import Counter
from datetime import date, datetime
from pathlib import Path

from .facts import FactBook, parse_ref
from .notices import MISSING_INVOICE, PARTIAL_ACTION, PARTIAL_ORDER, add
from .recognition import Problem, ask_with_reask, format_ref, format_shipment_row_label, value_text

PROMPT_FILE = "04_出货对应prompt.txt"
ATTEMPT_TIMEOUT_SECONDS = 360
CELL = re.compile(r"([A-Z]{1,3})([1-9][0-9]*)")
TABLE_FIELDS = ("invoice", "load_date", "customs", "serial", "order")
BILL_FIELDS = ("row_id", "file_id", "source_name", "source_ref", "seq", "order", "container",
               "business_date", "source_invoice", "remarks", "other", "payer", "amount")


def _items(value):
    return value if isinstance(value, list) else []


def _obj(value):
    return value if isinstance(value, dict) else {}


def _shipment_text(file):
    """按物理行并排给出完整事实，保留每个格、批注和工作表位置。"""
    lines = []
    active_row = None
    for line in file.text.splitlines():
        ref, sep, detail = line.partition("\t")
        if not sep or ref not in file.facts:
            lines.append(line)
            active_row = None
            continue
        point = parse_ref(ref)
        cell = CELL.fullmatch(point.position)
        if cell is None:
            lines.append(line)
            active_row = None
            continue
        row = f"{point.file_id}!{point.area}!{cell[2]}"
        item = point.position + ("#批注" if point.comment else "") + "=" + detail
        if row == active_row:
            lines[-1] += " | " + item
        else:
            lines.append(row + "\t" + item)
            active_row = row
    return "\n".join(lines)


class NameReview:
    """每个名称绑定 03 已回读的原件角色，04 只能在对应名称内选取字号。"""

    def __init__(self, bills):
        self.clues = {}
        self.targets = {}
        for bill in bills:
            evidence = bill.get("evidence", {})

            def add(role, key, targets, sources, full_key=None, full_value=None):
                original = targets[0].get(key)
                for source in sources:
                    proof = evidence.get(source, {})
                    if original and proof.get("text") == original and proof.get("verified", True):
                        slot = f"{bill['file_id']}.{role}"
                        clue = {"original": original, "ref": proof["ref"]}
                        full = evidence.get(full_key, {})
                        if full_value and full.get("text") == full_value and full.get("verified", True):
                            clue["full_name"] = full["text"]
                            clue["full_ref"] = full["ref"]
                        self.clues[slot] = clue
                        self.targets[slot] = bill, key, targets
                        return

            add("payer", "payer", [bill, *bill["rows"]],
                ("doc.filename_payer", "doc.payer", "doc.payer_full", "doc.buyer"), "doc.payer_full", bill.get("payer_full"))
            add("supplier", "supplier", [bill], ("doc.supplier",))
            add("filename_supplier", "filename_supplier", [bill], ("doc.filename_supplier", "doc.supplier"))
            accounts = {}
            for row in bill["rows"]:
                acc = row.get("account", {})
                if "source_index" in acc:
                    accounts.setdefault(acc["source_index"], []).append(acc)
            for index, targets in accounts.items():
                source = f"doc.accounts.{index}"
                add(f"payee_{index + 1}", "payee", targets, (source + ".payee",), source + ".title", targets[0].get("title"))

    def _valid(self, slot, short):
        return (isinstance(short, str) and bool(short) and short == short.strip()
                and short in self.clues[slot]["original"])

    def problems(self, answer):
        if not self.clues:
            return []
        names = answer.get("names")
        if not isinstance(names, dict):
            return [Problem(("names",), "请逐项返回【原单名称】的业务字号，用所给槽位作为 names 的键。")]
        return [Problem(("names", slot), f"{slot} 请从该角色已回读的名称「{clue['original']}」选取业务字号。")
                for slot, clue in self.clues.items() if not self._valid(slot, names.get(slot))]

    def apply(self, answer):
        names = _obj(answer.get("names"))
        for slot, (bill, key, targets) in self.targets.items():
            short = names.get(slot)
            clue = self.clues[slot]
            if self._valid(slot, short):
                for target in targets:
                    target[key] = short
                if short != clue["original"]:
                    bill["evidence"]["names." + slot] = {"ref": clue["ref"], "text": short}
            else:
                label = {"payer": "付款抬头", "supplier": "供应商", "filename_supplier": "文件名供应商",
                         "payee": "收款方"}[key]
                add(bill, "一般", "业务简称待核对", f"{label}字号未确认，暂用原件名称“{clue['original']}”。", "请核对。")


def build_prompt(book, ship_file_id, rows, *, names=None):
    instructions = (Path(__file__).parent / "prompts" / PROMPT_FILE).read_text(encoding="utf-8")
    clues = [{key: row.get(key) for key in BILL_FIELDS} for row in rows]
    names_text = "\n\n【原单名称】\n" + json.dumps(names, ensure_ascii=False) if names else ""
    return (instructions.replace("{S}", ship_file_id) + names_text
            + "\n\n【出货记录表全文】\n" + _shipment_text(book.file(ship_file_id))
            + "\n\n【本批原单收费行】\n" + json.dumps(clues, ensure_ascii=False, default=str))


def _row_ref(book, file_id, ref):
    """接收整行或某个有值的单元格，统一成带文件和工作表的物理行。"""
    if not isinstance(ref, str) or not book.exists(ref):
        return None
    position = parse_ref(ref)
    if position.file_id != file_id or position.comment:
        return None
    cell = CELL.fullmatch(position.position)
    number = cell[2] if cell else position.position
    if not re.fullmatch(r"[1-9][0-9]*", number):
        return None
    return f"{file_id}!{position.area}!{number}"


def _shape(book, file_id, answer):
    table = _obj(answer.get("table"))
    declared = table.get("header_row")
    header = _row_ref(book, file_id, declared)
    if header != declared:
        header = None
    titles = {}
    if header:
        for ref in book.covered(header):
            letter = CELL.fullmatch(parse_ref(ref).position)[1]
            titles[letter] = value_text(book.value(ref)) or ""
    positions = {}
    header_cells = set(book.covered(header)) if header else set()
    for key in TABLE_FIELDS:
        ref = table.get(key)
        if isinstance(ref, str) and ref in header_cells:
            positions[key] = CELL.fullmatch(parse_ref(ref).position)[1]
    return header, titles, positions


def _cell(row_ref, letter):
    prefix, number = row_ref.rsplit("!", 1)
    return f"{prefix}!{letter}{number}"


def _row_value(book, row_ref, letter):
    return book.value(_cell(row_ref, letter)) if letter else None


def _filename_order(book, row, item, refs, letter):
    """原单缺订单时，模型确认标题上的字段角色，程序回读标题和所有候选出货订单原格。"""
    proof = item.get("filename_order")
    if row.get("order") or not refs or not letter:
        return None, [], ""
    cells = [_cell(ref, letter) for ref in refs]
    values = [value_text(book.value(cell)) for cell in cells]
    order = values[0]
    # 单个短编号不能借更长的订单号通过；金额即使独立书写也不是订单。
    title = Path(row["source_name"]).stem
    matches = []
    if order and all(value == order for value in values):
        token = (r"(?:^|\s|[（(【\[]|[-_—–]{2,})(?P<order>" + re.escape(order)
                 + r")(?=$|\s|[）)】\]]|[-_—–]{2,})")
        amounts = [m.span() for m in re.finditer(r"付款\s*[0-9][0-9,.]*\s*元", title)]
        matches = [m for m in re.finditer(token, title)
                   if not any(start <= m.start("order") < end for start, end in amounts)]
    if not matches:
        return None, [], "所报文件名订单未能在独立标题片段及所有已选出货订单格同时回读。" if proof else ""
    allowed_refs = {row["file_id"] + "|filename|name", row["file_id"] + "|filename|" + row["source_name"]}
    if (isinstance(proof, dict) and isinstance(proof.get("ref"), str)
            and proof["ref"] in allowed_refs and proof.get("text") == order):
        return order, cells, ""
    return None, [], f"标题中与{'、'.join(cells)}同文的“{order}”未确认为本原单订单，请核对其业务含义。"


def _candidates(book, file_id, header, item):
    sheet = header.rsplit("!", 1)[0] if header else None
    refs = []
    for value in _items(item.get("ship_rows")):
        ref = _row_ref(book, file_id, value)
        if not ref or ref == header or ref.rsplit("!", 1)[0] != sheet:
            return refs, False
        if ref not in refs:
            refs.append(ref)
    return refs, True


def _customs_entries(book, refs, letter, item):
    """只接受所选出货行【报关】格的原文，换算抬头来自模型。"""
    claims = {}
    problems = []
    for claim in map(_obj, _items(item.get("customs"))):
        ref = claim.get("ref")
        if isinstance(ref, str):
            claims[ref] = claim
        else:
            problems.append("【报关】格位置须来自选中物理行，请重读原格。")
    result = {}
    allowed = set()
    for row_ref in refs:
        if not letter:
            continue
        ref = _cell(row_ref, letter)
        raw = value_text(book.value(ref))
        if not raw:
            continue
        allowed.add(ref)
        claim = claims.get(ref, {})
        if claim.get("raw") != raw:
            problems.append(f"{ref} 的【报关】原文无法核对，请重读该格并给出对应的换算。")
            continue
        result[ref] = tuple(dict.fromkeys(v.strip() for v in _items(claim.get("payers"))
                                          if isinstance(v, str) and v.strip()))
    for ref in claims.keys() - allowed:
        problems.append(f"【报关】依据 {ref} 未指向该收费行选中的出货行的【报关】格。")
    return result, problems


def _date_value(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str) and re.fullmatch(r"\d{4}-\d{2}-\d{2}(?:[T ].+)?", value.strip()):
        try:
            return datetime.fromisoformat(value.strip()).date()
        except ValueError:
            pass
    return None


def _date_errors(book, row, refs, letter, *, user_facing=False):
    business_date = _date_value(row.get("business_date"))
    if not business_date:
        return []
    errors = []
    for ref in refs:
        load_date = _date_value(_row_value(book, ref, letter))
        if load_date:
            days = abs((load_date - business_date).days)
            if days > 3:
                loc = format_ref(ref, shipment=True) if user_facing else f"{ref} "
                errors.append(f"{loc}装柜日期 {load_date} 与原单业务日期 {business_date} 相差 {days} 天，超过三天。")
    return errors


def _payer_priority(book, file_id, row, item, refs, positions, claims, payer):
    """只列已定位销售 Invoice 下仍待模型比较的原件，不替模型解读报关格。"""
    customs = positions.get("customs")
    if not payer or not customs or not refs:
        return ""
    names = {ref: claims.get(_cell(ref, customs)) for ref in refs}
    matching = [ref for ref, values in names.items() if values and payer in values]
    different = [ref for ref, values in names.items() if values and payer not in values]
    if not different:
        return ""
    if matching:
        return (f"已选行中 {'、'.join(matching)} 的换算包含原单抬头“{payer}”，"
                f"{'、'.join(different)} 不包含；请先按报关抬头缩小，重判本收费行。")
    if not all(names.values()) or not positions.get("invoice"):
        return ""
    invoices = {_row_value(book, ref, positions["invoice"]) for ref in refs}
    if len(invoices) != 1 or not all(invoices):
        return ""
    sheet = refs[0].rsplit("!", 1)[0]
    raw_selected = {_row_value(book, ref, customs) for ref in refs}
    excluded = set()
    for entry in map(_obj, _items(item.get("excluded"))):
        cell = entry.get("ref")
        # 判断依据确在该被排除物理行上；归属和语义判断由模型负责。
        if isinstance(cell, str) and book.fact(cell) and value_text(book.value(cell)) == entry.get("text"):
            excluded.add(_row_ref(book, file_id, cell))
    day = _date_value(row.get("business_date"))
    candidates = []
    for ref in book.file(file_id).rows():
        if ref.rsplit("!", 1)[0] != sheet or ref in refs or ref in excluded:
            continue
        if _row_value(book, ref, positions["invoice"]) not in invoices:
            continue
        value = _row_value(book, ref, customs)
        if not value or value in raw_selected:
            continue
        loaded = _date_value(_row_value(book, ref, positions.get("load_date")))
        if day and (not loaded or abs((day - loaded).days) > 3):
            continue
        candidates.append(f"{_cell(ref, customs)}＝{value}")
    if candidates:
        return (f"所选行的报关换算都不含原单抬头“{payer}”。同一销售 Invoice 另有"
                f"{'、'.join(candidates)}。请先按抬头复核；若确属其他业务，给出各排除行的原件格和原文。")
    return ""


def _candidate_dates(book, row, refs, positions, claims, payer):
    """同抬头同票仍列多行时，让模型比较已选各行中同日与仅落在日期窗内的证据。"""
    if len(refs) < 2 or not payer or not (row.get("source_invoice") or row.get("container")):
        return ""
    day = _date_value(row.get("business_date"))
    if not day or not all(positions.get(key) for key in ("customs", "invoice", "load_date")):
        return ""
    invoices = {_row_value(book, ref, positions["invoice"]) for ref in refs}
    if len(invoices) != 1 or not all(invoices):
        return ""
    if not all(payer in claims.get(_cell(ref, positions["customs"]), ()) for ref in refs):
        return ""
    dates = {_cell(ref, positions["load_date"]): _date_value(_row_value(book, ref, positions["load_date"]))
             for ref in refs}
    if None in dates.values() or day not in dates.values() or len(set(dates.values())) == 1:
        return ""
    originals = "、".join(f"{cell}＝{value}" for cell, value in dates.items())
    return (f"原单业务日期 {day}；同票同抬头候选的装柜原值为{originals}。请结合经办人补写、"
            "原单柜及出货情况、拖车比较。若有充分依据请缩小；若仍不能区分，可以保留候选。")


def _order_state(book, row, item, refs, positions, claims, payer):
    """只比较书面原文；组合号是否同一组、是否有完整交集由模型判断。"""
    if not row.get("order") or row.get("source_invoice") or not refs:
        return "", []
    orders = [value_text(_row_value(book, ref, positions.get("order"))) or "" for ref in refs]
    if item.get("order_match") == "部分相同":
        reasons = []
        numbers = "、".join(parse_ref(ref).position for ref in refs)
        if len(refs) != 1:
            reasons.append(f"出货记录第 {numbers} 行都可能对应，定不下来是哪一行")
        if not _date_value(row.get("business_date")):
            reasons.append(f"原单这一行没有日期，无法与出货记录第 {numbers} 行核对")
        customs = positions.get("customs")
        for ref, order in zip(refs, orders):
            loc = format_ref(ref, shipment=True)
            if not order:
                reasons.append(f"{loc}没有订单号")
            if not _date_value(_row_value(book, ref, positions.get("load_date"))):
                reasons.append(f"{loc}没有装柜时间")
            names = claims.get(_cell(ref, customs), ()) if customs else ()
            if not names:
                reasons.append(f"{loc}的报关抬头未能核对")
            elif payer not in names:
                raw = value_text(_row_value(book, ref, customs))
                reasons.append(f"{loc}【报关】是{raw}（{'、'.join(names)}），没有{payer}")
        reasons.extend(msg.rstrip("。") for msg in _date_errors(book, row, refs, positions.get("load_date"), user_facing=True))
        return ("条件不足" if reasons else "部分相同"), reasons

    def normalize(value):
        return "".join(value.split()).replace("，", ",")

    if item.get("order_match") != "相同" and any(normalize(v) != normalize(row["order"]) for v in orders):
        return "待核对", []
    return "", []


def _nearby(book, file_id, header, day, letter):
    if not header or not letter:
        return []
    sheet = header.rsplit("!", 1)[0]
    return [parse_ref(ref).position for ref in book.file(file_id).rows()
            if ref.rsplit("!", 1)[0] == sheet
            and (loaded := _date_value(_row_value(book, ref, letter))) and abs((day - loaded).days) <= 3]


def check_link(book, ship_file_id, rows, answer, *, review=None):
    header, _titles, positions = _shape(book, ship_file_id, answer)
    problems = []
    if not header:
        problems.append(Problem(("table", "header_row"), "请定位本次出货记录中实际有内容的表头行。"))
    for key in TABLE_FIELDS:
        if _obj(answer.get("table")).get(key) and key not in positions:
            problems.append(Problem(("table", key), f"table.{key} 须指向该表头行对应的非空单元格。"))
    wanted = {row["row_id"]: row for row in rows}
    counts = Counter()
    need_order_header = False
    for item in map(_obj, _items(answer.get("rows"))):
        rid = item.get("id")
        if not isinstance(rid, str) or rid not in wanted:
            problems.append(Problem(("unknown", str(rid)), f"移除本批没有的收费行 {rid}。"))
            continue
        counts[rid] += 1
        status = item.get("status")
        refs, valid = _candidates(book, ship_file_id, header, item)
        if status not in ("对应", "候选", "未对应") or not valid or (not refs and status != "未对应"):
            problems.append(Problem(("row", rid, "ship_rows"), f"{rid} 的状态或出货行无法回读，请核对物理行并说明。"))
        row = wanted[rid]
        if status == "未对应" and (day := _date_value(row.get("business_date"))):
            numbers = _nearby(book, ship_file_id, header, day, positions.get("load_date"))
            problems.append(Problem(("row", rid, "unmatched"),
                                    f"{rid}：与业务日期 {day} 相差三天内的装柜行号：{'、'.join(numbers) or '未找到'}。"
                                    "请按组合订单部分相同、报关抬头、整柜与送厂散货及同柜原单的规则再核对一次。"))
        if status != "未对应":
            date_errors = _date_errors(book, wanted[rid], refs, positions.get("load_date"))
            if valid and refs and not wanted[rid].get("order"):
                missing_header = "order" not in _obj(answer.get("table"))
                need_order_header |= missing_header
                _, _, order_issue = _filename_order(book, wanted[rid], item, refs, positions.get("order"))
                if (order_issue and (item.get("filename_order") is not None or "filename_order" not in item)
                        or missing_header and "filename_order" not in item):
                    detail = order_issue or "原单未列订单，检查标题里有无明确订单。"
                    problems.append(Problem(("row", rid, "filename_order"), f"{rid}：{detail} 若成立给 filename_order 原文及文件名引用，否则给 null。"))
            if date_errors:
                problems.append(Problem(("row", rid, "ship_rows"), f"{rid}：" + "；".join(date_errors)))
            claims, errors = _customs_entries(book, refs, positions.get("customs"), item)
            payer = row.get("payer")
            slot = f"{row.get('file_id')}.payer"
            if review and slot in review.clues:
                short = _obj(answer.get("names")).get(slot)
                payer = short if review._valid(slot, short) else None
            state, _ = _order_state(book, row, item, refs, positions, claims, payer)
            if state in ("条件不足", "待核对"):
                issue = ("订单部分相同须有业务日期、三天内装柜日期、报关换算包含原单付款方且唯一对应。条件不齐填未对应。"
                         if state == "条件不足" else "订单原文不同，请按完整单号核对并补填 order_match：相同或部分相同。")
                problems.append(Problem(("row", rid, "order_match"), f"{rid}：{issue}"))
            if errors:
                problems.append(Problem(("row", rid, "customs"), f"{rid}：" + "；".join(errors)))
            elif valid and not date_errors and state != "条件不足":
                issue = _payer_priority(book, ship_file_id, row, item, refs, positions, claims, payer)
                if issue:
                    problems.append(Problem(("row", rid, "payer_priority"), f"{rid}：{issue}"))
                else:
                    comparison = _candidate_dates(book, row, refs, positions, claims, payer)
                    if comparison:
                        problems.append(Problem(("row", rid, "candidate_dates"), f"{rid}：{comparison}"))
    if need_order_header:
        problems.append(Problem(("table", "filename_order_header"), "原单缺订单，请指出 table.order 的订单号表头原格；没有该列时填 null。"))
    for rid in wanted:
        if counts[rid] != 1:
            problems.append(Problem(("row", rid, "id"), f"{rid} 应恰有一次对应结果，当前 {counts[rid]} 次。"))
    return problems


def link(service, book: FactBook, ship_file_id: str, rows, *, records=None, bills=()):
    review = NameReview(bills)
    compared = set()

    def check(answer):
        problems = check_link(book, ship_file_id, rows, answer, review=review) + review.problems(answer)
        # 这是一次有具体证据的业务复核。模型再次保留多候选时，沿用共同字段和一般提示。
        fresh = [p for p in problems if p.key not in compared]
        compared.update(p.key for p in fresh if p.key[-1:] in (("candidate_dates",), ("filename_order",), ("filename_order_header",), ("unmatched",)))
        return fresh

    answer, problems = ask_with_reask(service, build_prompt(book, ship_file_id, rows, names=review.clues), check,
                                      stage="出货对应", unit=ship_file_id, timeout=ATTEMPT_TIMEOUT_SECONDS, records=records)
    review.apply(answer)
    return answer, problems


def _label(row):
    labels = (("柜号", "container"), ("订单号", "order"), ("日期", "business_date"))
    first = f"第 {row['seq']} 行" if row.get("seq") else format_ref(row.get("source_ref"))
    return "，".join(filter(None, [first, *(f"{name} {row[key]}" for name, key in labels if row.get(key))]))


def apply_link(book: FactBook, ship_file_id: str, rows, answer, problems) -> list[str]:
    header, titles, positions = _shape(book, ship_file_id, answer)
    by_id = {}
    for item in map(_obj, _items(answer.get("rows"))):
        if isinstance(item.get("id"), str):
            by_id.setdefault(item["id"], []).append(item)
    bad = {problem.key for problem in problems}
    pending = {p.key[1]: p.text for p in problems if len(p.key) == 3 and p.key[2] == "payer_priority"}
    for row in rows:
        rid = row["row_id"]
        matched = by_id.get(rid, [])
        item = matched[0] if len(matched) == 1 else {}
        refs, valid = _candidates(book, ship_file_id, header, item)
        reason = str(item.get("why") or "")
        row.update(invoice=None, load_date=None, load_dates=[], shipment_rows=[], customs_raw="",
                   expected_payers=[], link_reason=reason, link_error="")
        invoices, dates, raw_values = [], [], []
        missing_serials = []
        for ref in refs:
            number = int(parse_ref(ref).position)
            values = [_row_value(book, ref, letter) for letter in titles]
            serial = positions.get("serial")
            if serial and _row_value(book, ref, serial) is None:
                values[list(titles).index(serial)] = number
                missing_serials.append(str(number))
            elif not serial:
                missing_serials.append(str(number))
            row["shipment_rows"].append({"number": number, "ref": ref, "values": values})
            invoices.append(value_text(_row_value(book, ref, positions.get("invoice"))) or None)
            dates.append(_row_value(book, ref, positions.get("load_date")))
            raw_values.append(value_text(_row_value(book, ref, positions.get("customs"))) or "")
        if missing_serials:
            missing_note = (f"出货记录这一行没有序号，按第 {missing_serials[0]} 行列出"
                            if len(missing_serials) == 1
                            else f"出货记录这几行没有序号，按第 {'、'.join(missing_serials)} 行列出")
            reason = "；".join(filter(None, (reason, missing_note)))
        row["link_reason"] = reason
        candidate_text = "、".join(
            f"{format_shipment_row_label(m, with_prefix=True)}（销售 Invoice {invoice or '空白'}）"
            for m, invoice in zip(row["shipment_rows"], invoices)
        )
        date_errors = _date_errors(book, row, refs, positions.get("load_date"), user_facing=True)
        uncertain = len(refs) > 1 and (None in invoices or len(set(invoices)) != 1)
        claims, errors = _customs_entries(book, refs, positions.get("customs"), item)
        state, reasons = _order_state(book, row, item, refs, positions, claims, row.get("payer"))
        if state == "条件不足":
            row["link_error"] = f"{_label(row)}：两边订单号只有一部分相同。{'；'.join(reasons)}。"
            continue
        if (not header or not valid or len(matched) != 1 or item.get("status") not in ("对应", "候选")
                or not refs or uncertain or date_errors or ("table", "invoice") in bad or ("row", rid, "ship_rows") in bad):
            failure = "出货记录有几行可能对应，无法确定是哪一票" if uncertain else "出货记录里没有对得上的行"
            why = "；".join(filter(None, (*date_errors, candidate_text, str(item.get("why") or ""))))
            row["link_error"] = f"{_label(row)}：{failure}。" + (f"（{why}）" if why else "")
            continue
        row["invoice"] = invoices[0]
        order, cells, order_issue = _filename_order(book, row, item, refs, positions.get("order"))
        order_col = positions.get("order")
        order_title = titles.get(order_col) or "订单号"
        if order:
            row["order"] = order
            evidence = row.setdefault("evidence", {})
            evidence["order.filename"] = {"ref": row["file_id"] + "|filename|name", "text": order}
            for i, ref in enumerate(cells):
                evidence[f"order.shipment.{i}"] = {"ref": ref, "text": order}
            order_locs = [format_ref(cell, shipment=True, column_name=order_title) for cell in cells]
            row["link_reason"] += f"；订单号“{order}”取自原文件名，已与{'、'.join(order_locs)}核对一致。"
        elif order_issue:
            if order_issue.startswith("所报文件名订单") or not order_col:
                user_order_issue = "原文件名里的订单号与所选出货记录不一致。"
            else:
                order_locs = [format_ref(_cell(ref, order_col), shipment=True, column_name=order_title) for ref in refs]
                matched_val = value_text(_row_value(book, refs[0], order_col)) or ""
                user_order_issue = f"原文件名中与{'、'.join(order_locs)}相同的“{matched_val}”未确认为本原单订单。"
            add(row, "一般", "订单号待核对", f"{user_order_issue} 订单号留空。", "请核对原单和出货记录。")
        if state:
            originals = "、".join(f"{format_ref(ref, shipment=True)}是 {value_text(_row_value(book, ref, order_col)) or '未能核对'}"
                                  for ref in refs)
            action = PARTIAL_ACTION if state == "部分相同" else "已按所列出货记录出单，请核对两边的订单号。"
            add(row, "重要", PARTIAL_ORDER, f"原单是 {row['order']}，{originals}", action)
        if not row["invoice"]:
            add(row, "一般", MISSING_INVOICE, f"{format_ref(refs[0], shipment=True)}没填销售 Invoice。", "请在出货记录补填。")
        row["load_dates"] = list(dict.fromkeys(v for v in dates if v is not None))
        if len(set(dates)) == 1:
            row["load_date"] = dates[0]
        expected = [claims.get(_cell(ref, positions["customs"]), ()) for ref in refs] if positions.get("customs") else []
        row["customs_raw"] = "、".join(dict.fromkeys(text for text in raw_values if text))
        if expected and len({frozenset(names) for names in expected}) == 1:
            row["expected_payers"] = list(expected[0])
        if rid in pending:
            row["expected_payers"] = []
            row["link_reason"] += "；所列几行都可能对应，哪个报关抬头优先还需核对。"
            payer = row.get("payer") or ""
            pending_note = (
                f"所列出货行的【报关】与原单付款抬头“{payer}”存在不一致，或同票另有其他报关抬头的出货行。"
                if payer else "所列出货行的报关抬头优先次序待确认。"
            )
            add(row, "一般", "可能对应的出货行待确认", pending_note, "请对照原单和所列出货行确认。")
        if errors or ("table", "customs") in bad or not expected or not all(expected):
            original = row["customs_raw"] or "空白或缺列"
            customs_title = titles.get(positions.get("customs")) or "报关"
            add(row, "一般", "报关抬头待核对", f"【报关】原值“{original}”，换算抬头未能确认。", f"请查看出货记录【{customs_title}】一栏。")
        if ("table", "load_date") in bad:
            add(row, "一般", "装柜日期待核对", "装柜日期列未能核对。", "请查看出货记录。")
        differing = []
        if len(set(dates)) > 1:
            differing.append("装柜日期")
        if rid not in pending and all(expected) and len({frozenset(names) for names in expected}) > 1:
            differing.append("出货记录对应抬头")
        if differing:
            add(row, "一般", "可能对应的几行内容不全相同",
                f"{candidate_text}的{'、'.join(differing)}不一致，已留空。", "请核对所列出货行。")
    return list(titles.values())
