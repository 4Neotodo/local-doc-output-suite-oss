"""工厂采购单号并不唯一：同号、不同销售订单的是两张采购单，内部用销售订单号分开，报表仍写原号。"""
from __future__ import annotations

import json
import re
from decimal import Decimal, InvalidOperation

SHARE_ACTION = ('请先核对各张单各出多少，可以在出货单据该行旁写明采购单号和数量，'
                '或换一份已带出采购单号的 PL，然后重新处理。')
SEPARATOR = "§"
UNKNOWN_SALES = "未写销售订单"
_MARKED = re.compile(re.escape(SEPARATOR) + r"([^\s，。；、“”（）()|]+)")


def printed_no(value):
    """报表、行键和提示用的原号。"""
    return None if value is None else str(value).split(SEPARATOR, 1)[0]


def readable(text):
    return _MARKED.sub(lambda match: f"（{match[1]}）", text)


def is_shared(value):
    return SEPARATOR in str(value or "")


def lacks_sales_order(value):
    return str(value or "").endswith(SEPARATOR + UNKNOWN_SALES)


def unique_line_ids(raw):
    """模型给几张采购单各自从头编行号时补成不重名，配对跟着改；同一张单内部重名仍按格式错误处理。"""
    orders = raw.get("purchase_orders") if type(raw) is dict else None
    if type(orders) is not list or not all(type(order) is dict and type(order.get("lines")) is list for order in orders):
        return raw
    owners = {}
    for index, order in enumerate(orders):
        for line in order["lines"]:
            if type(line) is dict and isinstance(line.get("line_id"), str):
                owners.setdefault(line["line_id"], set()).add(index)
    repeated = {line_id: indexes for line_id, indexes in owners.items() if len(indexes) > 1}
    if not repeated:
        return raw
    for match in raw.get("matches") or []:
        if type(match) is dict and isinstance(match.get("purchase_order_line_id"), str) and match["purchase_order_line_id"] in repeated:
            line_id = match["purchase_order_line_id"]
            found = [index for index in repeated[line_id]
                     if orders[index].get("purchase_order_no") == match.get("purchase_order_no")]
            match["purchase_order_line_id"] = f"{found[0] + 1}-{line_id}" if len(found) == 1 else None
    for line_id, indexes in repeated.items():
        for index in indexes:
            for line in orders[index]["lines"]:
                if type(line) is dict and line.get("line_id") == line_id:
                    line["line_id"] = f"{index + 1}-{line_id}"
    return raw


def fill_missing_bases(core, raw):
    """§5.1 只在已读出的原号间核对，不据此分配货品。"""
    by_number = {}
    for item in [*raw['purchase_orders'], *raw['shipments'],
                 *(block for shipment in raw['shipments'] for block in shipment['blocks'])]:
        if number := item.get('sales_order_no'):
            by_number.setdefault(number, []).append(item)
    shorts = {number: [short for short in by_number if len(short) < len(number)
                       and number.casefold().startswith(short.casefold())
                       and any(char.isdigit() for char in short) and not number[len(short)].isdigit()]
              for number in by_number}
    has_suffix = {short for choices in shorts.values() for short in choices}
    for number, items in by_number.items():
        known = {item['sales_order_base'] for item in items if item.get('sales_order_base')}
        choices = known if len(known) == 1 else shorts[number]
        base = next(iter(choices)) if len(choices) == 1 else number if number in has_suffix else None
        if base:
            for item in items:
                if not item.get('sales_order_base'):
                    item['sales_order_base'] = base


def drop_unwritten_sales_orders(core, raw, materials, item_sources):
    """出货单据只印了发票号时，识别偶尔把发票号的一段当成销售订单号；单元格里没有单独写过的不采用。"""
    cells = {material.source_name: "\n".join(line.split("\t", 1)[1] for line in material.content.splitlines() if "\t" in line)
             for material in materials}
    for shipment in raw.get("shipments") or []:
        invoice = core._order_key(shipment["invoice_no"])
        for item in (shipment, *shipment["blocks"]):
            number = item.get("sales_order_no")
            text = "\n".join(cells.get(name, "") for name in item_sources(item))
            if number and text and core._order_key(number) in invoice and not core._names_order(text, number):
                item.update(sales_order_no=None, sales_order_base=None)


def document_sales_orders(result, source_name, core, item_sources):
    """一份采购单文件写的销售订单；用来区分同号的另一张采购单和同一张的修订版。"""
    return {key for order in result.get("purchase_orders", []) if source_name in item_sources(order)
            if (key := core._order_key(order.get("sales_order_no")))}


def separate_shared_orders(core, *results):
    """就地改写各结果的内部采购单号；同号只有一张时恢复原号。重复调用结果不变。"""
    sales_by_no = {}
    entries = []
    for result in results:
        rows = []
        for order in result.get("purchase_orders") or []:
            if type(order) is not dict:
                continue
            try:
                current = core.normalize_purchase_order_no(order.get("purchase_order_no"))
            except (TypeError, core.ShippedPOValidationError):
                continue
            sales = order.get("sales_order_no")
            key = core._order_key(sales) if isinstance(sales, str) else None
            sales_by_no.setdefault(printed_no(current), set()).add(key)
            rows.append([order, current, key, " ".join(sales.split()) if key else UNKNOWN_SALES])
        entries.append((result, rows))
    for result, rows in entries:
        targets = {}
        for order, current, key, label in rows:
            number = printed_no(current)
            target = number + SEPARATOR + label.upper() if len(sales_by_no[number]) > 1 else number
            targets.setdefault(current, []).append((target, order))
            if target != current:
                order["purchase_order_no"] = target
        if all(target == current for current, items in targets.items() for target, _ in items):
            continue
        blocks = {block.get("block_id"): (block, shipment) for shipment in result.get("shipments") or []
                  if type(shipment) is dict for block in shipment.get("blocks") or [] if type(block) is dict}
        for match in result.get("matches") or []:
            if type(match) is not dict:
                continue
            try:
                options = targets.get(core.normalize_purchase_order_no(match.get("purchase_order_no")))
            except (TypeError, core.ShippedPOValidationError):
                continue
            if not options:
                continue
            if len({target for target, _ in options}) > 1:
                line = match.get("purchase_order_line_id")
                chosen = [item for item in options if line is not None
                          and any(entry.get("line_id") == line for entry in item[1].get("lines") or [])]
                if not chosen and match.get("shipment_block_id") in blocks:
                    shipping = core._shipping_identity(*blocks[match["shipment_block_id"]])
                    chosen = [item for item in options if core._order_agreement(shipping, item[1])]
                if len({target for target, _ in chosen}) != 1:
                    match.update(confidence="unresolved", reason=(
                        f"有不止一张采购单都用 {printed_no(options[0][0])} 这个号，不能确定这部分出货属于哪一张；"
                        "请在出货单据该行旁写明销售订单号"))
                    chosen = chosen or options
                options = chosen
            match["purchase_order_no"] = options[0][0]


def order_for_row(core, normalized, row):
    """报表行只写原号；同号时按该发票的配对找回是哪一张，再按销售订单编号。"""
    number = row.get("采购订单号")
    if number in (None, ""):
        return None
    options = [order for order in normalized.get("purchase_orders", [])
               if printed_no(order["purchase_order_no"]) == str(number)]
    if len(options) < 2:
        return options[0] if options else None
    linked = {match["purchase_order_no"] for match in normalized.get("matches", [])
              if match.get("confidence") == "high" and str(match["invoice_no"]) == str(row.get("发票号"))}
    chosen = [order for order in options if order["purchase_order_no"] in linked]
    if len(chosen) != 1:
        key = core._order_key(row.get("销售订单编号"))
        chosen = [order for order in options if key and core._order_agreement(
            {"sales_order_no": row["销售订单编号"]}, {"sales_order_no": order.get("sales_order_no")})]
    return chosen[0] if len(chosen) == 1 else None


def _row_cells(material):
    """一份原件各行的单元格文字（含公式缓存）。"""
    rows, current = {}, None
    for line in material.content.splitlines():
        if line.startswith("SOURCE_ROW_TOKEN "):
            current = rows.setdefault(line.removeprefix("SOURCE_ROW_TOKEN "), [])
        elif line == "SOURCE_ROW_END":
            current = None
        elif current is not None and "\t" in line:
            kind, text = line.split("\t")[-2:]
            current.append(str(json.loads(text)) if kind in ("STRING", "CACHED_STRING") else text)
    return rows


def _numbers(cells):
    found = []
    for token in re.findall(r"\d[\d,]*(?:\.\d+)?", "\n".join(cells)):
        try:
            found.append(Decimal(token.replace(",", "")))
        except InvalidOperation:
            pass
    return found


def noted(match, line, block, notes):
    """只核对模型指出的备注正文，不扫描整行、备注日期表头或引用位置。"""
    share = match.get('shipped_quantity') or block.get('quantity')
    if not share:
        return False
    number = printed_no(match['purchase_order_no'])
    texts = [text for r in line.get('source_refs', ()) for text in notes.get(r, ())]
    texts.extend(text.replace(number, '') for r in block['source_refs'] for text in notes.get(r, ()) if number in text)
    return any(Decimal(str(share)) in _numbers([re.sub(r'\d+(?:[./-]\d+)*[/\-]\d+|/\d+', '', text)])
               for text in texts)


def anchor_lines(core, raw, materials):
    """识别偶尔把采购明细引到上一行，出货备注就会跟错货。引的不是自己那一行、而货号和采购数量都在的行只有一处时改引那一行。

    返回仍核对不上的明细编号。
    """
    books = {}
    for material in materials:
        rows = _row_cells(material)
        books.update(dict.fromkeys(rows, rows))
    loose = set()
    for order in raw["purchase_orders"]:
        items = {core._order_key(line.get("item_no")) for line in order["lines"]} - {None}

        def written(cells, *numbers):
            return any(number in (core._order_key(cell) or "") for cell in cells for number in numbers)

        for line in order["lines"]:
            cited = [books[ref][ref] for ref in line["source_refs"] if ref in books]
            item, quantity = core._order_key(line.get("item_no")), core._decimal(line.get("quantity"), "$.quantity")
            if not cited or quantity is None or any(
                    quantity in _numbers(cells) and (item and written(cells, item) or not written(cells, *items))
                    for cells in cited):
                continue
            rows = next(books[ref] for ref in line["source_refs"] if ref in books)
            own = [ref for ref, cells in rows.items() if item and written(cells, item) and quantity in _numbers(cells)]
            if len(own) == 1:
                line["source_refs"] = own
            elif not (item and any(written(cells, item) for cells in cited)):
                loose.add(line["line_id"])
    return loose


def gate_new_matches(core, raw, is_new, notes, unavailable):
    """新配对的两项门禁：没写明归属的追加单货不猜；按备注拆出的数量须能在原件行回读。

    只看本次新配对，已保存的配对不因后来补交资料而撤回。返回需要提示的事项。
    """
    orders = {order["purchase_order_no"]: order for order in raw["purchase_orders"]}
    blocks = {block["block_id"]: (block, shipment) for shipment in raw["shipments"] for block in shipment["blocks"]}
    lines = {line["line_id"]: line for order in raw["purchase_orders"] for line in order["lines"]}
    by_block = {}
    for match in raw["matches"]:
        if match["confidence"] == "high":
            by_block.setdefault(match["shipment_block_id"], []).append(match)
    issues = []

    def reject(items, reason):
        for item in items:
            item.update(confidence="unresolved", reason=reason)

    for block_id, matches in by_block.items():
        if block_id not in blocks or not any(is_new(match) for match in matches):
            continue
        block, shipment = blocks[block_id]
        unnamed = [match for match in matches if lacks_sales_order(match["purchase_order_no"])]
        if unnamed:
            reject(unnamed, f"有不止一张采购单都用 {printed_no(unnamed[0]['purchase_order_no'])} 这个号，"
                            "其中一张没有写销售订单号，不能确定这部分出货属于哪一张；请在采购单上写明销售订单号")
            continue
        quantity = core._decimal(block.get("quantity"), "$.quantity")
        shares = [core._decimal(match.get("shipped_quantity"), "$.shipped_quantity") for match in matches]
        if quantity is not None and (len(matches) > 1 or shares[0] not in (None, quantity)):
            issues.extend(_check_noted_shares(core, block, matches, shares, quantity, lines, orders, notes, unavailable, reject))
            continue
        for match in matches:
            refused, notice = _named_order(core, block, shipment, match, orders, lines)
            if refused:
                reject([match], refused)
                continue
            if notice:
                issues.append(notice)
            rivals = _unmarked_addenda(core, block, shipment, match, orders, lines)
            if rivals:
                named = "、".join(f"{printed_no(order['purchase_order_no'])}（{order['sales_order_no']}）" for order in rivals)
                reject([match], f"{named} 都订了“{block.get('item_no') or block.get('description')}”，"
                                f"出货单据这一行 {block.get('quantity')} 没有写明属于哪一张、各多少，暂未计入；"
                                + SHARE_ACTION)
                for order in rivals:
                    _suggest(raw, block, shipment, order["purchase_order_no"], match["reason"])
    return issues


def _suggest(raw, block, shipment, number, reason):
    """记下这一行可能属于的采购单；只用来留占位行，不计数量。"""
    if not any(match["shipment_block_id"] == block["block_id"] and match["purchase_order_no"] == number
               for match in raw["matches"]):
        raw["matches"].append({"invoice_no": shipment["invoice_no"], "shipment_block_id": block["block_id"],
                               "purchase_order_no": number, "purchase_order_line_id": None,
                               "shipped_quantity": None, "confidence": "unresolved", "reason": reason})


def names_purchase_order(written, order):
    """出货单据写的工厂采购单号是不是这一张。采购单上只印了号、它的销售订单带“追加单”等后缀时，后缀写在采购单号后面也算。"""
    from . import implementation as core

    number = printed_no(order["purchase_order_no"])
    if written == number:
        return True
    base, sales = _base_key(core, order), core._order_key(order.get("sales_order_no"))
    suffix = sales[len(base):] if base and sales and sales.startswith(base) else ""
    return bool(suffix) and not suffix.isdigit() and core._order_key(written) == core._order_key(number) + suffix


def _written_order(core, block, shipment, order):
    """出货单据写明的就是这张采购单（写了工厂采购单号的只看它，否则看完整销售订单号）。"""
    if block.get("purchase_order_no"):
        return names_purchase_order(block["purchase_order_no"], order)
    written = core._order_key(core._shipping_identity(block, shipment).get("sales_order_no"))
    return bool(written) and written == core._order_key(order.get("sales_order_no"))


def suggest_written_orders(core, raw, is_new, reasons):
    """没对上的行在单据里写明了订单、该采购单也在：记为可能的采购单。几张都写同一订单时只取订了这项货的。"""
    settled = {match["shipment_block_id"] for match in raw["matches"] if match["confidence"] == "high"}
    for shipment in raw["shipments"]:
        for block in shipment["blocks"]:
            if block["block_id"] in settled:
                continue
            options = core._pi.targets(block, raw['purchase_orders']) if core._pi.keys(block) else []
            named = [order for order, _ in options] or [order for order in raw["purchase_orders"] if _written_order(core, block, shipment, order)]
            item = core._order_key(block.get("item_no"))
            if len(named) > 1 and not options:
                named = [order for order in named
                         if item and any(core._order_key(line.get("item_no")) == item for line in order["lines"])]
            for order in named:
                number = order["purchase_order_no"]
                if is_new({"invoice_no": shipment["invoice_no"], "purchase_order_no": number}):
                    _suggest(raw, block, shipment, number, reasons.get((shipment["invoice_no"], block["block_id"])) or (
                        f"“{block.get('item_no') or block.get('description') or '未写货号'}”这一行还不能确认对应采购单 "
                        f"{printed_no(number)} 的哪项货，暂未计入"))


def waiting_orders(shipment, open_blocks, matches, orders, formal):
    """还没对上的货可能属于的采购单，每张留一行占位。返回采购单号和这些行已经代表的明细。

    单据写明了订单的只认那张，写的是别的订单就不留；同一个号有几张采购单、分不清是哪张的也不留。
    """
    from . import implementation as core

    def contradicted(block, order):
        return bool(block["purchase_order_no"]) or core._order_agreement(core._shipping_identity(block, shipment), order) is False

    found, by_item, bare = {}, {}, []
    for block in open_blocks:
        possible = [match["purchase_order_no"] for match in matches
                    if match["confidence"] != "high" and match["shipment_block_id"] == block["block_id"]]
        written = [number for number in possible if _written_order(core, block, shipment, orders[number])]
        chosen = written or [number for number in possible
                             if not is_shared(number) and not contradicted(block, orders[number])]
        if not chosen:
            bare.append(block)
        for number in chosen:
            found.setdefault(number, set()).add(block["block_id"])
            by_item.setdefault(core._order_key(block.get("item_no")), set()).add(number)
    for block in bare:  # 同一张发票里同一货号的另一行已有可能的采购单，这一行也算。
        item = core._order_key(block.get("item_no"))
        for number in by_item.get(item, ()) if item else ():
            if not contradicted(block, orders[number]) and (not core._pi.keys(block) or
                    core._pi.targets(block, [orders[number]])):
                found[number].add(block["block_id"])
    taken = [printed_no(number) for number in (*found, *formal)]
    waiting = sorted(number for number in found if taken.count(printed_no(number)) == 1)
    return waiting, {block_id for number in waiting for block_id in found[number]}


def _base_key(core, order):
    """基础号；识别时没另给的，原号本身就是基础号。"""
    return core._order_key(order.get("sales_order_base")) or core._order_key(order.get("sales_order_no"))


def _named_order(core, block, shipment, match, orders, lines):
    """出货单据写了前单号、却配到同厂同基础号的另一张单：前单也订了这项货或没提供就不采用，前单确实没订就提示。"""
    written = core._shipping_identity(block, shipment).get("sales_order_no")
    order = orders.get(match["purchase_order_no"])
    key, base = core._order_key(written), _base_key(core, order or {})
    if not key or not base or key != base or key == core._order_key(order.get("sales_order_no")) or block.get("purchase_order_no"):
        return None, None
    item = core._order_key((lines.get(match.get("purchase_order_line_id")) or {}).get("item_no") or block.get("item_no"))
    named = [other for other in orders.values() if core._order_key(other.get("sales_order_no")) == key
             and core._order_key(other.get("supplier_name")) == core._order_key(order.get("supplier_name"))]
    goods, number = block.get("item_no") or block.get("description"), printed_no(order["purchase_order_no"])
    if any(core._order_key(entry.get("item_no")) == item for other in named for entry in other["lines"]):
        return (f"出货单据写的销售订单是“{written}”，这张单（{printed_no(named[0]['purchase_order_no'])}）也订了“{goods}”，"
                f"不能算给 {order['sales_order_no']}（{number}），暂未计入；请核对这一行的销售订单号"), None
    if not named:
        return (f"出货单据写的销售订单是“{written}”，没有看到同一工厂写这个号的采购单，不能算给 {order['sales_order_no']}（{number}），"
                f"“{goods}”{block.get('quantity')} 暂未计入；请补上该单的采购单，或在该行旁写明完整的销售订单号"), None
    found = f"该单的采购单 {'、'.join(printed_no(other['purchase_order_no']) for other in named)} 没有订“{goods}”"
    return None, {"scope": "block", "source_ref": block["block_id"], "notice_level": "important",
                  "notice_category": "identity", "notice_title": "出货单据写的是前单号，已按另一张单计入",
                  "reason": f"出货单据写的销售订单是“{written}”，{found}；“{goods}”{block.get('quantity')} 已按 {order['sales_order_no']}（{number}）计入",
                  "suggested_action": "请核对这一行属于哪张单；如不符，请在出货单据该行旁写明完整的销售订单号后重新处理"}


def _unmarked_addenda(core, block, shipment, match, orders, lines):
    """同厂、同一基础号、同货号还有别的订单，而出货单据没写是哪一张。"""
    if block.get("purchase_order_no") or block.get("quantity_partition"):
        return []
    if core._shipping_identity(block, shipment).get("sales_order_no"):
        return []  # 单据写了哪个号就按哪个号。
    order = orders.get(match["purchase_order_no"])
    base = _base_key(core, order) if order else None
    line = lines.get(match.get("purchase_order_line_id"))
    item = core._order_key((line or {}).get("item_no") or block.get("item_no"))
    if not base or not item or not order.get("supplier_name"):
        return []
    shipped = str(shipment.get("shipment_date") or "")

    def possible(other):
        # 发货早于下单的不可能是它；制单日期比前单还早，说明日期本身写错，不能拿来排除。
        placed, first = str(other.get("order_date") or ""), str(order.get("order_date") or "")
        return not (shipped and placed and first and first <= shipped < placed)

    rivals = [other for other in orders.values() if other is not order
              and _base_key(core, other) == base
              and core._order_key(other.get("sales_order_no")) != core._order_key(order.get("sales_order_no"))
              and core._order_key(other.get("supplier_name")) == core._order_key(order["supplier_name"])
              and any(core._order_key(entry.get("item_no")) == item for entry in other["lines"]) and possible(other)]
    return [order, *rivals] if rivals else []


def _check_noted_shares(core, block, matches, shares, quantity, lines, orders, notes, unavailable, reject):
    from .runtime_contracts import _item_sources
    total = sum((share for share in shares if share is not None), Decimal(0))
    if any(share is None or share <= 0 for share in shares) or total > quantity:
        reject(matches, "同一出货明细对应了多条采购记录，各单数量没有写明或合计超过本行数量，暂未计入；"
                        + SHARE_ACTION)
        return []
    issues = []
    for match, share in zip(matches, shares):
        line = lines.get(match.get("purchase_order_line_id")) or {}
        number = printed_no(match["purchase_order_no"])
        if noted(match, line, block, notes):
            issues.append((match, share, number, "general"))
        elif (sources := _item_sources(line)) and sources <= unavailable:
            issues.append((match, share, number, "important"))
        else:
            # 有依据的份额照计；没有依据的不因为正好等于余数就采用。
            reject([match], f"“{block.get('item_no') or block.get('description')}”这一行共 {core._quantity(quantity)}，其中 {core._quantity(share)} 算给采购单 {number} "
                            "在原件里找不到写明这个数量的备注，暂未计入；" + SHARE_ACTION)
    result = []
    for match, share, number, level in issues:
        sales = orders[match["purchase_order_no"]].get("sales_order_no")
        reason = (f"出货单据“{block.get('item_no') or block.get('description')}”这一行共 {core._quantity(quantity)}，"
                  f"其中 {core._quantity(share)} 按备注算给采购单 {number}" + (f"（{sales}）" if sales else ""))
        if level == "important":
            reason += "；本次没有放入该采购单原件，无法再次核对这处备注"
        result.append({"scope": "field", "source_ref": block["block_id"], "field": "采购出货数量",
                       "row_key": f"{match['invoice_no']}|{number}", "notice_level": level,
                       "notice_category": "quantity", "notice_title": "出货数量按备注拆分", "reason": reason,
                       "suggested_action": "请核对备注中的数量；如不符，请在出货单据该行旁写明各采购单号和数量后重新处理"})
    return result
