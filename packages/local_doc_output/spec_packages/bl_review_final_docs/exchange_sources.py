"""Project existing BL document/row relationships into C1; do not re-recognize a file."""

from collections import defaultdict
from decimal import Decimal, ROUND_FLOOR, ROUND_HALF_UP, localcontext
from .evidence import display_page_region
from .source_refs import references, shipment_quantity
from .exchange_data import BASES, BRANDS, PACK_BASIS, NUMBERS, HEADERS, num, note, present

FIELDS = {
    "PI号": "pi_number",
    "采购PO": "po_number",
    "来源引用": "source_reference",
    "工厂代码": "factory_code",
    "工厂简称": "factory",
    "客户产品型号": "customer_model",
    "英文描述": "english_description",
    "产品数量": "quantity",
    "产品单位": "quantity_unit",
    "箱数": "cartons",
    "包装组托数": "pallet_count",
    "包装组净重kg": "group_net_kg",
    "包装组毛重kg": "group_gross_kg",
    "包装组材积m3": "group_cbm",
    "柜号": "container",
    "报关品名": "product_name",
    "报关单位": "customs_unit",
    "报关数量": "customs_quantity",
    "货源地": "supply_place",
    "海关编码": "hs_code",
    "材质": "material",
    "用途": "use",
    "品牌名称": "brand",
    "包装方式": "packaging",
    "报关型号": "customs_model",
}
REF_FIELDS = {
    "发票号": "invoice_no",
    "发票日期": "invoice_date",
    "PL日期": "pl_date",
    "买方名称": "buyer_name",
    "买方地址": "buyer_address",
    "起运港": "port_of_loading",
    "PL目的地": "final_destination",
    "PL最终目的国": "final_destination_country",
    "成交方式": "trade_term",
    "成交地点": "trade_place",
    "表底唛头原文": "bottom_marks",
    "表底品牌": "bottom_brand",
    "柜号封号": "container_seal",
}
ALLOWED = {
    "invoice": {"PI号", "客户产品型号", "英文描述", "币种"},
    "purchase_order": {"采购PO", "工厂代码", "工厂简称", "包装方式", "报关型号"},
    "product_master": {"报关品名", "报关单位", "货源地", "海关编码", "材质", "用途"},
    "factory_master": {"工厂代码", "工厂简称"},
    "packaging_master": {"包装方式"},
}
ENUMS = {
    "包装组口径": PACK_BASIS,
    "品牌状态": BRANDS,
    "金额口径": BASES,
    "金额作用范围": {"本行", "共享计价组"},
}


def source_location(source, ref, sheet):
    location = source.location(ref, sheet=sheet)
    return source.name + "!" + location.removeprefix(source.name + " / ").replace(" / ", "!")


def bound(source, item, sheet, *, numeric=False):
    if not isinstance(item, dict) or item.get("confirmed") is False:
        return None
    ref = item.get("ref", {})
    if not numeric and not present(item.get("value")):
        if source.workbook is None:
            return None
        fact = source.facts.get((ref.get("sheet", sheet), ref.get("cell")))
        if fact is None:
            return None
        try:
            original = fact.numeric_value()
        except ValueError:
            return None
        # 模型已选择字段与原格；数值型编码照原数值输出为文本，不补位数。
        return format(original, "f"), source_location(source, ref, sheet)
    location = source_location(source, ref, sheet)
    if numeric and source.workbook is not None:
        fact = source.facts.get((ref.get("sheet", sheet), ref.get("cell")))
        if fact is None:
            raise ValueError("数值未定位到来源单元格")
        value = fact.numeric_value()
    else:
        value, _ = source.field_value(item, sheet=sheet)
        if numeric:
            value = num(value)
    if not present(value):
        raise ValueError("来源字段无可读取值")
    return value, location


def decision(item, sources, doc_by_id, default_doc, allowed=None, *, literal=False):
    """Bind a model decision to its source. Literal names must also match the cited text."""
    if not isinstance(item, dict) or item.get("confirmed") is False or not present(item.get("value")):
        return None
    value = item["value"]
    if not isinstance(value, str) or (allowed is not None and value not in allowed):
        return None
    ref = item.get("ref") or {}
    doc = doc_by_id.get(item.get("document_id") or ref.get("document_id") or default_doc["id"])
    if doc is None:
        return None
    source = sources[doc["source_id"]]
    if ref.get("visual") is True:
        page = ref.get("page")
        sheet = ref.get("sheet", doc.get("sheet"))
        observed = getattr(source, "c1_reviewed_images", ())
        if (sheet, page) in observed:
            return value, f"{source.name}!{sheet} 第{page}页 {display_page_region(ref.get('region'))}".rstrip()
        return None
    if literal:
        proof = bound(source, {"value": value, "ref": ref}, doc.get("sheet"))
        return (value, proof[1]) if proof else None
    location = source_location(source, ref, doc.get("sheet"))
    if source.workbook is not None:
        from openpyxl.utils.cell import coordinate_to_tuple
        ws = source.workbook[ref.get("sheet", doc.get("sheet"))]
        cells = ref.get("cells") or [ref["cell"]]
        has_original = False
        for cell in cells:
            row, column = coordinate_to_tuple(cell)
            stored = ws._cells.get((row, column))
            if stored is not None and stored.value is not None:
                has_original = True
            elif any(cell in area and ws.cell(area.min_row, area.min_col).value is not None
                     for area in ws.merged_cells.ranges):
                has_original = True
            if row > ws.max_row or column > ws.max_column:
                return None
        if not has_original:
            return None
    return value, location


def price_cell_conflicts(doc, source):
    """§16.2：只排除属于同单另一商品的计价格；续行和跨行合并原额仍有效。"""
    from openpyxl.utils.cell import coordinate_from_string
    from openpyxl.utils.exceptions import CellCoordinatesException

    if doc.get('role') not in {'purchase_order', 'invoice'} or getattr(source, 'workbook', None) is None:
        return
    rows = [(row, row['anchor']) for row in doc.get('customs_rows') or ()
            if isinstance(row, dict) and isinstance(row.get('anchor'), dict) and isinstance(row.get('fields'), dict)]
    goods = {(a.get('sheet', doc.get('sheet')), a.get('row')) for _, a in rows
             if type(a.get('row')) is int and isinstance(a.get('sheet', doc.get('sheet')), str)}
    for row, anchor in rows:
        sheet, number = anchor.get('sheet', doc.get('sheet')), anchor.get('row')
        if type(number) is not int or sheet not in source.workbook.sheetnames:
            continue
        for key, label in (('complete_unit_price', '单价'), ('customs_amount', '金额'), ('pricing_quantity', '计价数量')):
            item = row['fields'].get(key)
            if not isinstance(item, dict) or item.get('confirmed') is False:
                continue
            ref = item.get('ref')
            if not isinstance(ref, dict) or not isinstance(ref.get('cell'), str):
                continue
            try:
                column, other = coordinate_from_string(ref['cell'])
            except CellCoordinatesException:
                continue
            tab = ref.get('sheet', sheet)
            if not isinstance(tab, str) or (tab, other) == (sheet, number) or (tab, other) not in goods:
                continue
            if tab == sheet and any(ref['cell'] in area and f'{column}{number}' in area
                                    for area in source.workbook[sheet].merged_cells.ranges):
                continue
            yield row, key, (f'《{source.name}》“{sheet}”表第 {number} 行的{label}没有核准，'
                             f'所引的“{tab}”表 {ref["cell"]} 属于第 {other} 行的另一项货物，请核对')


def has_declared_unit_price(row):
    # Even an ordinary price prevents the no-price fallback. Only the distinct
    # complete price role can be used with the confirmed pricing unit to multiply.
    return any(isinstance(row.get("fields", {}).get(key), dict)
               for key in ("unit_price", "complete_unit_price"))


def pricing_method_claim(assessment, selected):
    item = assessment.get("amount_method")
    if (item.get("value") if isinstance(item, dict) else item) != "数量乘单价" or not selected:
        return item
    if isinstance(item, dict) and item.get("ref"):
        return item
    doc, row = selected
    rate = row.get("fields", {}).get("complete_unit_price")
    if isinstance(rate, dict) and isinstance(rate.get("ref"), dict):
        return {"value": "数量乘单价", "document_id": doc["id"], "ref": rate["ref"]}
    return item


def confirmed_target_price(assessment, selected, pl_doc, sources):
    """An already established conversion must be evidenced independently of the number."""
    if not selected or not sources:
        return False
    doc, row = selected
    if doc.get("id") != pl_doc.get("id"):
        # A sales invoice price or a purchase original amount is not a converted PL amount.
        return False
    fields = row.get("fields", {})
    basis = assessment.get("amount_basis")
    scope = assessment.get("amount_scope")
    method = assessment.get("amount_method")
    if (not isinstance(basis, dict) or not isinstance(scope, dict)
            or basis.get("confirmed") is False or scope.get("confirmed") is False
            or (method and (method.get("value") if isinstance(method, dict) else method)
                not in {"本次行额", "共享原额"})):
        return False
    sheet = row.get("anchor", {}).get("sheet", doc.get("sheet"))
    src = sources[doc["source_id"]]
    docs = {doc["id"]: doc}
    try:
        amount_field, currency_field = fields.get("customs_amount"), fields.get("customs_currency")
        amount = bound(src, amount_field, sheet, numeric=True)
        currency = bound(src, currency_field, sheet)
        if not amount or not currency:
            return False
        confirmation = decision(basis, sources, docs, doc, {"已确认目标币"})
        return bool(confirmation and confirmation[1] not in {amount[1], currency[1]}
                    and decision(scope, sources, docs, doc, {"本行", "共享计价组"}))
    except (TypeError, ValueError, KeyError, ArithmeticError):
        return False


def unique(values, key, result):
    values = [pair for pair in values if pair is not None]
    if not values:
        return None
    if len({value for value, _ in values}) != 1:
        note(result, key, "多个来源不一致")
        return None
    return values[0][0], list(dict.fromkeys(location for _, location in values))


def _c1_goods(doc, sources):
    """Keep all source records; only a declared complete same-sheet layout limits C1 members."""
    rows = doc.get("customs_rows", ())
    layout = doc.get("pl_layout")
    if not isinstance(layout, dict):
        return rows
    sheet = doc.get("sheet")
    workbook = getattr(sources.get(doc.get("source_id")), "workbook", None)
    numbers = layout.get("rows")
    if (workbook is None or not isinstance(sheet, str) or sheet not in workbook.sheetnames
            or layout.get("sheet", sheet) != sheet or not isinstance(numbers, list) or not numbers
            or not all(type(n) is int and 1 <= n <= workbook[sheet].max_row for n in numbers)):
        return rows
    selected = set(numbers)
    return [row for row in rows if row["anchor"].get("sheet", sheet) != sheet
            or row["anchor"]["row"] in selected]


def rejected_product_match(link):
    """只按模型明确给出的否定或不确定判断排除该商品档，未给判断时沿用原关联。"""
    claim = link.get("assessment")
    match = claim.get("goods_match") if isinstance(claim, dict) else None
    return (match.get("value") if isinstance(match, dict) else match) in ("不同", "不明确")


def different_goods_rows(link):
    """§16.2：同号不同货由模型按规格和描述指出，客户货号与工厂货号不必同文。"""
    rows = link.get('different_goods_rows')
    return {rid for rid in rows if isinstance(rid, str)} if isinstance(rows, list) else set()


def declared_source_rows(link):
    """One explicit row reference need not be repeated in two relation fields."""
    rows = link.get("source_rows") or []
    rows = rows if isinstance(rows, list) else []
    claim = link.get("assessment")
    amount_row = claim.get("amount_row_id") if isinstance(claim, dict) else None
    return list(dict.fromkeys(rid for rid in [*rows, amount_row]
                             if isinstance(rid, str) and rid))


def row_fact_cell(doc, item, *, sheet=None):
    if not isinstance(item, dict) or item.get("confirmed") is False:
        return None
    ref = item.get("ref")
    if not isinstance(ref, dict) or not isinstance(ref.get("cell"), str) or ref.get("cells"):
        return None
    if ref.get("document_id", doc["id"]) != doc["id"] or item.get("document_id", doc["id"]) != doc["id"]:
        return None
    return doc["source_id"], ref.get("sheet", sheet or doc.get("sheet")), ref["cell"]


def selected_unit_reference(claim, applicable, docs):
    if not isinstance(claim, dict):
        return False
    ref = claim.get("ref")
    if not isinstance(ref, dict):
        return False
    explicit = claim.get("document_id") or ref.get("document_id")
    candidates = [cell for owner, row in applicable
                  if (cell := row_fact_cell(owner, row.get("fields", {}).get("customs_unit"),
                                           sheet=row.get("anchor", {}).get("sheet"))) is not None
                  and (not explicit or owner["id"] == explicit)]
    # Some older link replies omitted the document ID. Accept only the one
    # actually selected source cell matching that fully supported row fact.
    if explicit and explicit not in docs:
        return False
    sheet = ref.get("sheet")
    if not sheet and explicit:
        sheet = docs[explicit].get("sheet")
    return len({cell for cell in candidates if cell[2] == ref.get("cell") and (not sheet or sheet == cell[1])}) == 1


def _line_refs(doc, row, sources):
    return references(sources.get(doc.get('source_id')), doc, row).keys


def row_match_notes(doc, row, linked, by_ref, sources):
    """行对应依据：引用优先。返回（提示列表，是否矛盾，引用指向的 Invoice 行 id）。linked 为已关联的 Invoice 行。"""
    here_refs = references(sources.get(doc.get('source_id')), doc, row)
    refs = here_refs.keys
    here = f'{row["anchor"].get("sheet", doc.get("sheet"))}!{row["anchor"]["row"]}'
    candidates = {ident: place for ref in refs for ident, place in by_ref.get(ref, {}).items()}
    # Invoice／PL 合一表：引用格在同一物理行，Invoice 行就是本行，不需要另行关联。
    expected = {ident: place for ident, place in candidates.items()
                if place != (doc.get("source_id"), here)}
    if candidates and not expected:
        return [], False, set()
    expected = {ident: place[1] for ident, place in expected.items()}
    actual = {r["id"]: f'{r["anchor"].get("sheet", d.get("sheet"))}!{r["anchor"]["row"]}' for d, r in linked}
    if any(shipment_quantity(sources[d['source_id']], r) == 0 for d, r in linked):
        return ['发票写 0，箱单有货，请核对实际出货数量'], True, set(expected)
    if here_refs.fixed and any(len(by_ref.get(ref, {})) > 1 for ref in here_refs.fixed):
        return ['发票同一来源编号重复，无法确定计价行'], True, set(expected)
    if expected:
        other = sorted(place for ident, place in actual.items() if ident not in expected)
        if other:
            return [f'PI引用{"、".join(sorted(refs))}指向Invoice {"、".join(sorted(expected.values()))}，'
                    f'关系识别对应到Invoice {"、".join(other)}，二者矛盾，保留双方待确认'], True, set(expected)
        if not actual:
            return [f'PI引用{"、".join(sorted(refs))}指向Invoice {"、".join(sorted(expected.values()))}，'
                    '关系识别未关联该行'], False, set(expected)
        # 同一个旧位置可覆盖多行套件，不能要求每行都引用整套发票明细。
        if len(refs) > 1 and any(not actual.keys() & by_ref.get(ref, {}).keys() for ref in refs):
            return ['一行有多个来源，发票没有逐项对全，请核对各项数量'], True, set(expected)
        return [], False, set(expected)
    if actual:
        their_fixed = {key for d, r in linked for key in references(sources[d['source_id']], d, r).fixed}
        if here_refs.fixed and their_fixed:
            return ['发票与箱单的来源 PI 号或固定编号不同'], True, set()
        if (here_refs.fixed or their_fixed) and len(actual) == 1:
            return [], False, set()
        reason = "PI行引用在Invoice中找不到" if refs else "本行没有PI行引用"
        return [f'{reason}，按型号兜底对应Invoice {"、".join(sorted(actual.values()))}，未经引用确认'], False, set()
    return [], False, set()


def _same_model(left, right):
    import unicodedata
    a, b = ("".join(unicodedata.normalize("NFKC", str(v)).split()).casefold() for v in (left, right))
    return bool(a and b) and (a in b or b in a)


def merged_invoice_prices(documents, sources, relations):
    """所选 Invoice 计价行落在纵向合并金额格下部时，整组只认原件首格（§7.3）。"""
    if not sources:
        return {}
    claims = [link.get("assessment") for link in (relations or {}).get("customs_links") or () if isinstance(link, dict)]
    claims.extend(r.get("customs_assessment") for d in documents if d.get("role") == "pl"
                  for r in d.get("customs_rows", ()))
    selected = {c["amount_row_id"] for c in claims if isinstance(c, dict) and isinstance(c.get("amount_row_id"), str)}
    prices = {}
    for doc in documents:
        source = sources.get(doc.get("source_id"))
        if doc.get("role") != "invoice" or getattr(source, "workbook", None) is None:
            continue
        amounts, empty = {}, defaultdict(list)
        for row in doc.get("customs_rows", ()):
            anchor = row.get("anchor") or {}
            sheet, number = anchor.get("sheet", doc.get("sheet")), anchor.get("row")
            if sheet not in source.workbook.sheetnames or not isinstance(number, int):
                continue
            item = row.get("fields", {}).get("customs_amount")
            if not item and row.get("id") in selected:
                empty[sheet].append((number, row["id"]))
            elif point := row_fact_cell(doc, item, sheet=sheet):
                if point[1] == sheet:
                    amounts[sheet, number, point[2]] = row
        for sheet, blanks in empty.items():
            for area in source.workbook[sheet].merged_cells.ranges:
                if area.min_col != area.max_col or area.min_row == area.max_row:
                    continue
                first = amounts.get((sheet, area.min_row, area.start_cell.coordinate))
                if not first:
                    continue
                covered = [rid for number, rid in blanks if area.min_row < number <= area.max_row]
                if not covered:
                    continue
                try:
                    if not bound(source, first["fields"]["customs_amount"], sheet, numeric=True):
                        continue
                except (KeyError, TypeError, ValueError, ArithmeticError):
                    continue
                for rid in [first["id"], *covered]:
                    prices[rid] = dict(amount_row_id=first["id"], amount_scope="共享计价组",
                                       amount_method="共享原额", price_group=f"{sheet}!{area.coord}")
    return prices


def _own_row_price(documents, sources):
    """Combined Invoice/PL sheet: map each anchor to the Invoice row whose amount cell is on that row only."""
    from openpyxl.utils.cell import coordinate_from_string
    found = defaultdict(list)
    for doc in documents:
        workbook = getattr(sources.get(doc.get("source_id")), "workbook", None)
        if doc.get("role") != "invoice" or workbook is None:
            continue
        for row in doc.get("customs_rows", ()):
            anchor, item = row["anchor"], row["fields"].get("customs_amount")
            ref = item.get("ref") if isinstance(item, dict) else None
            sheet = anchor.get("sheet", doc.get("sheet"))
            try:
                if (not isinstance(ref, dict) or ref.get("sheet", sheet) != sheet or sheet not in workbook.sheetnames
                        or coordinate_from_string(ref["cell"])[1] != anchor["row"]
                        or any(ref["cell"] in area and area.min_row != area.max_row
                               for area in workbook[sheet].merged_cells.ranges)):
                    continue
            except (KeyError, TypeError, ValueError):
                continue
            found[(doc["source_id"], sheet, anchor["row"])].append((doc, row))
    return {key: pairs[0] for key, pairs in found.items() if len(pairs) == 1}


def _own_row_brand_evidence(claim, source, doc, sources, docs, sheet, row, status="未知"):
    """A brand decision can cite a nonempty cell in this physical PL row."""
    from openpyxl.utils.cell import coordinate_from_string

    if not isinstance(claim, dict) or claim.get("confirmed") is False or source.workbook is None:
        return False
    ref = claim.get("ref")
    if (not isinstance(ref, dict) or ref.get("sheet", sheet) != sheet or ref.get("cells")
            or any(owner != doc["id"] for owner in (claim.get("document_id", doc["id"]),
                                                    ref.get("document_id", doc["id"])))):
        return False
    try:
        cell = ref["cell"]
        return (coordinate_from_string(cell)[1] == row
                and decision(claim, sources, docs, doc, {status}) is not None)
    except (KeyError, TypeError, ValueError):
        return False


def _brand_footer(doc, source):
    header = doc.get("c1_header")
    footer = header.get("bottom_marks") if isinstance(header, dict) else None
    if not isinstance(footer, dict):
        return None
    ref = footer.get("ref")
    sheet = doc.get("sheet")
    if (not isinstance(ref, dict) or ref.get("sheet", sheet) != sheet
            or footer.get("document_id", doc["id"]) != doc["id"]
            or ref.get("document_id", doc["id"]) != doc["id"]):
        return None
    try:
        return bound(source, footer, sheet)
    except (ValueError, KeyError, TypeError):
        return None


def _brand_uses_footer(doc, claim):
    if (not isinstance(claim, dict) or claim.get("confirmed") is False
            or claim.get("value") not in ("无唛头", "有唛头")):
        return False
    sheet = doc.get("sheet")
    footer = doc["c1_header"]["bottom_marks"]
    ref, original = claim.get("ref"), footer["ref"]
    return (isinstance(ref, dict) and claim.get("document_id", doc["id"]) == doc["id"]
            and ref.get("document_id", doc["id"]) == doc["id"]
            and ref.get("sheet", sheet) == original.get("sheet", sheet)
            and ref.get("cell") == original.get("cell") and ref.get("cells") == original.get("cells"))


def pending_brand_scope(doc, source):
    if not _brand_footer(doc, source):
        return None
    docs, sources = {doc["id"]: doc}, {doc["source_id"]: source}
    pending = []
    rows = doc.get("customs_rows", ())
    sheet = doc.get("sheet")
    anchored = {row["anchor"]["row"]: row for row in rows
                if isinstance(row.get("anchor"), dict)
                and row["anchor"].get("sheet", sheet) == sheet and type(row["anchor"].get("row")) is int}
    previous = {row: prev for prev, row in zip(sorted(anchored), sorted(anchored)[1:])}
    for row in rows:
        claim = row.get("customs_assessment", {}).get("brand_status")
        anchor = row.get("anchor", {})
        sheet = anchor.get("sheet", doc.get("sheet"))
        if sheet != doc.get("sheet") or not row.get("id"):
            continue
        if _own_row_brand_evidence(claim, source, doc, sources, docs, sheet, anchor.get("row")):
            ref = claim["ref"]
            context = {"pl_row": row["id"], "ref": ref, "original": source.workbook[sheet][ref["cell"]].value}
            prior = anchored.get(previous.get(anchor["row"]), {})
            prior_description = prior.get("fields", {}).get("english_description")
            try:
                if prior_description and bound(source, prior_description, sheet):
                    context["previous_pl_description"] = {"ref": prior_description["ref"],
                        "original": prior_description["value"]}
            except (ValueError, KeyError, TypeError):
                pass
            pending.append(context)
        elif _brand_uses_footer(doc, claim):
            original = {}
            fields = row.get("fields", {})
            for key in ("english_description", "packaging", "shipping_mark", "shipping_marks"):
                item = fields.get(key)
                if not isinstance(item, dict) or not item.get("value"):
                    continue
                # Use only a field already selected on this physical row.
                if not _own_row_brand_evidence({**item, "value": "未知"}, source, doc, sources, docs,
                                               sheet, anchor.get("row")):
                    continue
                try:
                    if bound(source, item, sheet):
                        original[key] = item["ref"]
                except (ValueError, TypeError, KeyError):
                    pass
            if original:
                pending.append({"pl_row": row["id"], "footer_only": True, "row_refs": original,
                                "prior_brand_status": claim["value"]})
    if pending:
        return {"document_id": doc["id"], "bottom_marks": doc["c1_header"]["bottom_marks"], "rows": pending}
    return None


def bound_rows(source, documents, sources, relations, *, purchases=None):
    """A3 decisions use the full model-assigned customs row ID; its resolved/conflict fields own procurement."""
    procurement_fields = {"PI号", "采购PO", "工厂代码", "工厂简称", "来源引用"}
    docs = {d["id"]: d for d in documents}
    goods = {r["id"]: (d, r) for d in documents for r in d.get("customs_rows", ())}
    members = {r["id"] for d in documents if d.get("role") == "pl" for r in _c1_goods(d, sources)}
    links = defaultdict(list)
    assessments = defaultdict(list)
    different = defaultdict(set)
    open_product_sources = defaultdict(set)
    priced_members = defaultdict(set)
    merged_prices = merged_invoice_prices(documents, sources, relations)
    wrong_cells = {(row['id'], key): problem for d in documents
                   for row, key, problem in price_cell_conflicts(d, sources.get(d.get('source_id')))}
    for _, (owner, member) in goods.items():
        claim = member.get("customs_assessment", {})
        if member["id"] in members and isinstance(claim, dict) and claim.get("amount_row_id"):
            price = merged_prices.get(claim["amount_row_id"], claim)
            priced_members[price["amount_row_id"]].add(member["id"])
    for link in relations.get("customs_links", ()):
        if isinstance(link, dict) and link.get("pl_row") in members:
            pl_id = link.get("pl_row")
            different[pl_id].update(different_goods_rows(link))
            linked = [goods[k] for k in declared_source_rows(link) if k in goods]
            if rejected_product_match(link):
                linked = [pair for pair in linked if pair[0].get("role") != "product_master"]
            else:
                open_product_sources[pl_id].update(k for k in link.get('_unconfirmed_product_master', ()) if k in goods)
            links[pl_id].extend(linked)
            claim = link.get("assessment")
            if pl_id in goods and isinstance(claim, dict):
                assessments[pl_id].append((claim, tuple(dict.fromkeys(d["id"] for d, _ in linked))))
                if claim.get("amount_row_id"):
                    price = merged_prices.get(claim["amount_row_id"], claim)
                    priced_members[price["amount_row_id"]].add(pl_id)
    own_price = _own_row_price(documents, sources)
    by_ref = defaultdict(dict)
    zero_refs = set()
    for d in documents:
        if d.get("role") == "invoice":
            for row in d.get("customs_rows", ()):
                refs = _line_refs(d, row, sources)
                if shipment_quantity(sources[d['source_id']], row) == 0:
                    zero_refs.update(refs)
                    continue
                for ref in refs:
                    by_ref[ref][row["id"]] = (d.get("source_id"),
                                              f'{row["anchor"].get("sheet", d.get("sheet"))}!{row["anchor"]["row"]}')
    output = []
    for doc in documents:
        if doc.get("source_id") != source.source_id or doc.get("role") != "pl":
            continue
        for r in _c1_goods(doc, sources):
            sheet, number = r["anchor"]["sheet"], r["anchor"]["row"]
            result = {"PL工作表": sheet, "PL行号": number}
            ours = references(source, doc, r)
            if ours.fixed:
                result['_fixed_ref'] = True
            external = {}
            twin = own_price.get((doc["source_id"], sheet, number))
            a3 = purchases.get(r['id'], {}) if purchases is not None else None
            verified = (a3 or {}).get('verified_order_row')
            problem = (a3 or {}).get('reference_problem')
            if verified or problem:
                links[r['id']] = [pair for pair in links[r['id']] if pair[0].get('role') != 'purchase_order']
                if verified and not problem:
                    links[r['id']].append(goods[verified])
            if problem:
                result['_ref_problem'] = problem
                note(result, '来源引用', problem)
            if supplement := (a3 or {}).get('supplement'):
                result['_ref_supplement'] = supplement[0]
            neighbours = list({row["id"]: (owner, row)
                               for owner, row in [(doc, r), *links[r["id"]]]}.values())

            def read_fields(key, semantic_key, subset, *, numeric=False):
                values = []
                for owner, selected in subset:
                    if problem := wrong_cells.get((selected['id'], semantic_key)):
                        result['_price_conflict'] = problem
                        note(result, '报关金额', problem)
                        continue
                    src = sources[owner["source_id"]]
                    item = selected["fields"].get(semantic_key)
                    try:
                        candidate = bound(src, item, selected["anchor"].get("sheet"), numeric=numeric)
                    except (TypeError, ValueError, KeyError, ArithmeticError) as exc:
                        reason = str(exc)
                        if numeric and "not an original number" in reason:
                            # 内核的原因是英文技术用语；这里换成用户能照着改的说法。
                            ref = (item or {}).get("ref") or {} if isinstance(item, dict) else {}
                            place = "!".join(str(v) for v in (src.name, ref.get("sheet") or selected["anchor"].get("sheet"),
                                                              ref.get("cell")) if v)
                            reason = (f'来源格 {place} 里不是纯数字（可能带了单位、币种等文字），未采用；'
                                      '请把该格改成纯数字，单位或币种另列一格，或直接补本字段')
                        note(result, key, reason)
                        continue
                    if candidate is not None:
                        values.append(candidate)
                return values

            def assign(key, values):
                chosen = unique(values, key, result)
                if chosen:
                    if present(result.get(key)) and result[key] != chosen[0]:
                        result[key] = None
                        external.pop(key, None)
                        note(result, key, "已识别的本行依据不一致")
                        return
                    result[key], locations = chosen
                    elsewhere = [loc for loc in locations if not loc.startswith(source.name + "!")]
                    if elsewhere:
                        external[key] = ",".join(elsewhere)

            identity_conflicts = set((a3 or {}).get("conflicts", ())) & {
                "pi_number",
                "po_number",
                "factory_code",
                "factory",
            }
            if a3 is not None:
                result["_show_procurement"] = a3.get("show_procurement", True)
                if purchase_line := a3.get("original_purchase_line"):
                    identifier, reference = purchase_line
                    external["采购明细标识"] = f'{identifier}（{reference.replace(" / ", "!")}）'
                for issue in a3.get("issues", ()):
                    note(result, "采购引用", issue)
            for key, semantic_key in FIELDS.items():
                if a3 is not None and key in procurement_fields:
                    original = a3.get("original", {}).get(semantic_key, [])
                    evidence = a3.get("evidence", {}).get(semantic_key, [])
                    if semantic_key == "source_reference":
                        extra = [v for v, _ in supplement[1]] if supplement else []
                        value = '；'.join(dict.fromkeys([*original, *extra]))
                    else:
                        value = a3.get(semantic_key) or (original[0] if len(original) == 1 else None)
                    if value:
                        result[key] = value
                    locations = []
                    for evidence_value, loc in evidence:
                        if not value or (semantic_key != "source_reference" and str(evidence_value).strip() != str(value).strip()):
                            continue
                        name, sep, rest = loc.partition(" / ")
                        label = name + "!" + rest.replace(" / ", "!") if sep else loc
                        if label not in locations:
                            locations.append(label)
                    if locations:
                        label = "PL原引用" if semantic_key == "source_reference" else key
                        external[label] = ",".join(locations)
                    continue
                subset = [
                    (d, row)
                    for d, row in neighbours
                    if d["id"] == doc["id"] or key in ALLOWED.get(d.get("role"), set())
                ]
                if identity_conflicts and key not in procurement_fields:
                    independent_roles = {"invoice"}
                    if identity_conflicts == {"po_number"}:
                        independent_roles.add("product_master")
                        own_pack = r.get("customs_assessment", {}).get("pack_basis")
                        point = row_fact_cell(doc, own_pack, sheet=sheet)
                        if (key == "包装方式" and point and point[1] == sheet and source.workbook is not None
                                and decision(own_pack, sources, docs, doc, PACK_BASIS)):
                            try:
                                if source.workbook[sheet][point[2]].row == r["anchor"]["row"]:
                                    independent_roles.add("packaging_master")
                            except (KeyError, ValueError):
                                pass
                    subset = [pair for pair in subset
                              if pair[0]["id"] == doc["id"] or pair[0].get("role") in independent_roles]
                if key in {"英文描述", "客户产品型号"}:
                    # C1本行型号和描述优先采用PL原文；Invoice仅补本PL缺项。
                    own = [pair for pair in subset if pair[0]["id"] == doc["id"]]
                    values = read_fields(key, semantic_key, own) or read_fields(
                        key, semantic_key, [pair for pair in subset if pair[0]["id"] != doc["id"]])
                elif key == "包装方式":
                    # 打托类型叫法对应表给出的申报表达优先；没有对应行时才用 PL／PO 上已是申报表达的值。
                    mapped = [pair for pair in subset if pair[0].get("role") == "packaging_master"]
                    values = read_fields(key, semantic_key, mapped) or read_fields(
                        key, semantic_key, [pair for pair in subset if pair[0].get("role") != "packaging_master"])
                elif key == "报关型号":
                    # §16.5：对应采购单行的印刷型号优先，与 PL 型号不同也以采购单为准；没有才用 PL 等其他来源。
                    printed = [pair for pair in subset if pair[0].get("role") == "purchase_order"]
                    values = read_fields(key, semantic_key, printed) or read_fields(
                        key, semantic_key, [pair for pair in subset if pair[0].get("role") != "purchase_order"])
                else:
                    values = read_fields(key, semantic_key, subset, numeric=key in NUMBERS)
                assign(key, values)
            if (
                not present(result.get("报关数量"))
                and result.get("报关单位")
                and result.get("产品单位") == result["报关单位"]
            ):
                result["报关数量"] = result.get("产品数量")
            if not present(result.get("报关型号")) and present(result.get("客户产品型号")):
                result["报关型号"] = result["客户产品型号"]
                note(result, "报关型号", "未经PO核对，取PL型号")
            elif (present(result.get("报关型号")) and "报关型号" not in external
                  and result["报关型号"] == result.get("客户产品型号")):
                # 模型把 PL 的客户产品型号那一格直接交作报关型号：这不是“PL 已明确承接的同义值”，仍是未经 PO 核对。
                cells = [((f or {}).get("ref") or {}) for f in (r.get("fields", {}).get(k) for k in ("customs_model", "customer_model"))
                         if isinstance(f, dict)]
                if len(cells) == 2 and cells[0].get("cell") and (cells[0].get("sheet"), cells[0].get("cell")) == (
                        cells[1].get("sheet"), cells[1].get("cell")):
                    note(result, "报关型号", "未经PO核对，取PL型号")
            decisions = dict(r.get("customs_assessment", {}))
            disputed = set()
            linked_docs = {}
            initial_brand = decisions.get("brand_status")
            pending_brand = (sheet == doc.get("sheet")
                             and _own_row_brand_evidence(initial_brand, source, doc, sources, docs, sheet, number)
                             and _brand_footer(doc, source) is not None)
            footer_brand = (sheet == doc.get("sheet") and _brand_footer(doc, source) is not None
                            and _brand_uses_footer(doc, initial_brand))
            brand_uncertain = pending_brand
            remaining_brand_values = {
                item["brand_status"].get("value") for item, _ in assessments[r["id"]]
                if isinstance(item.get("brand_status"), dict) and isinstance(item["brand_status"].get("value"), str)
            }
            for claim, linked in assessments[r["id"]]:
                for name, value in claim.items():
                    previous = decisions.get(name)
                    old_value = previous.get("value") if isinstance(previous, dict) else previous
                    new_value = value.get("value") if isinstance(value, dict) else value
                    if name == "brand_status" and new_value == "未知":
                        if old_value == "行有logo" or not _own_row_brand_evidence(value, source, doc, sources, docs,
                                                                                 sheet, number):
                            continue
                        before = row_fact_cell(doc, previous, sheet=sheet)
                        after = row_fact_cell(doc, value, sheet=sheet)
                        if (old_value == "无唛头" and before == after
                                and _own_row_brand_evidence(previous, source, doc, sources, docs, sheet, number, old_value)):
                            continue  # Repeating the same reading does not replace a row-level confirmed result.
                        decisions[name] = value
                        brand_uncertain = True
                        continue
                    if (name == "brand_status" and
                            ((pending_brand and old_value == "未知")
                             or (footer_brand and new_value == "行有logo" and old_value in ("有唛头", "无唛头")))):
                        if (new_value in ("无唛头", "行有logo") and remaining_brand_values == {new_value}
                                and _own_row_brand_evidence(value, source, doc, sources, docs, sheet, number, new_value)):
                            logo = claim.get("line_brand")
                            if new_value == "行有logo" and logo:
                                if not isinstance(logo, dict):
                                    continue
                                logo_value = logo.get("value")
                                if not _own_row_brand_evidence(logo, source, doc, sources, docs, sheet, number, logo_value):
                                    continue
                                try:
                                    if not decision(logo, sources, docs, doc, literal=True):
                                        continue
                                except (TypeError, KeyError, ValueError):
                                    continue
                            decisions[name] = value
                        continue
                    if present(old_value) and present(new_value) and old_value != new_value:
                        disputed.add(name)
                    elif present(new_value):
                        decisions[name] = value
                        linked_docs[name] = linked

            def bind_claim(name, allowed, literal=False):
                """Bind in this PL; a relation's ref without document_id may cite a file the same link names."""
                claim = decisions.get(name)
                if not isinstance(claim, dict):
                    return None, doc["id"]
                inner = claim.get("ref").get("document_id") if isinstance(claim.get("ref"), dict) else None
                if "document_id" not in claim and isinstance(inner, str) and inner in docs:
                    claim = {**claim, "document_id": inner}   # 文档编号写在 ref 里的同样接受
                owner_id = claim.get("document_id", doc["id"])
                attempts = [owner_id]
                if "document_id" not in claim:
                    attempts += [d for d in linked_docs.get(name, ()) if d != doc["id"]]
                found = []
                for ident in attempts:
                    try:
                        chosen = decision({**claim, "document_id": ident}, sources, docs, doc, allowed, literal=literal)
                    except (TypeError, KeyError, ValueError):
                        chosen = None
                    if chosen:
                        found.append((chosen, ident))
                    if found and ident == owner_id:
                        break
                return found[0] if len(found) == 1 else (None, owner_id)
            for name in disputed:
                decisions.pop(name, None)
                note(result, "报关依据", "关系识别中字段判断不一致")
            if twin and decisions.get("amount_row_id") in (None, "", twin[1]["id"]):
                # Same physical row of a combined sheet: an amount cell on this row only is this row's
                # own amount (scope). Its basis (sales or purchase) stays the model's business judgement.
                cited = {"ref": twin[1]["fields"]["customs_amount"]["ref"], "document_id": twin[0]["id"]}
                claim = decisions.get("amount_scope")
                if (claim.get("value") if isinstance(claim, dict) else claim) in (None, "", "本行"):
                    decisions["amount_scope"] = {"value": "本行", **cited}
                decisions["amount_row_id"] = twin[1]["id"]
                priced_members[twin[1]["id"]].add(r["id"])
            if not twin and shipment_quantity(source, r) != 0:
                # 原格含义由表头限定，右侧箱单位置不能作为发票行依据。
                cited = goods.get(decisions.get("amount_row_id")) if isinstance(decisions.get("amount_row_id"), str) else None
                invoices = [pair for pair in [*links[r["id"]], *([cited] if cited else [])]
                            if pair[0].get("role") == "invoice" and pair[0]["id"] != doc["id"]]
                messages, contradicted, referenced = row_match_notes(doc, r, invoices, by_ref, sources)
                if (ours.keys & zero_refs) - by_ref.keys():
                    messages, contradicted = ['发票写 0，箱单有货，请核对实际出货数量'], True
                if not contradicted and not referenced and len({line['id'] for _, line in invoices}) == 1:
                    owner, line = invoices[0]
                    theirs = references(sources[owner['source_id']], owner, line)
                    if bool(ours.fixed) != bool(theirs.fixed):
                        result['_ref_supplement'] = source.name if ours.fixed else sources[owner['source_id']].name
                        if not ours.fixed:
                            values = [v for v, _ in theirs.originals]
                            result['来源引用'] = '；'.join(dict.fromkeys(filter(None, [result.get('来源引用'), *values])))
                for message in messages:
                    note(result, "行对应", message)
                own_model = next((v for v, _ in read_fields("行对应", "customer_model", [(doc, r)])), None)
                theirs = [v for v, _ in read_fields("行对应", "customer_model",
                                                    [p for p in invoices if p[1]["id"] in referenced])]
                if not contradicted and ours.fixed and referenced & different[r['id']]:
                    note(result, '行对应', '发票与箱单同一来源编号的货品不同，未取该行金额')
                    contradicted = True
                elif not contradicted and not ours.fixed and present(own_model) and theirs and not any(
                        _same_model(own_model, v) for v in theirs):
                    note(result, "行对应", f'PI引用指向的Invoice行型号{"、".join(dict.fromkeys(theirs))}'
                                        f'与本行型号{own_model}不同，引用与型号矛盾，保留双方待确认')
                    contradicted = True
                if contradicted:
                    result['_ref_problem'] = messages[0] if messages else '发票与箱单同一来源编号的货品不同'
                    decisions.pop("amount_row_id", None)
            # 行对应仍核对模型所选行；只在取钱时归到同一原额，不改变型号、采购等来源。
            amount_row = decisions.get("amount_row_id")
            merged = merged_prices.get(amount_row) if isinstance(amount_row, str) else None
            if merged:
                decisions.update(merged)
                amount_row = merged["amount_row_id"]
            priced_row = goods.get(amount_row) if isinstance(amount_row, str) else None
            if "amount_method" in decisions:
                decisions["amount_method"] = pricing_method_claim(decisions, priced_row)
            amount_ref = priced_row[1]["fields"].get("customs_amount") if priced_row else None
            if isinstance(amount_ref, dict) and isinstance(amount_ref.get("ref"), dict):
                # A pricing judgement given without its own cell rests on the amount row the model chose.
                cited = {"ref": amount_ref["ref"], "document_id": priced_row[0]["id"]}
                for name in ("amount_scope", "amount_method", "price_group"):
                    claim = decisions.get(name)
                    if isinstance(claim, str) and claim:
                        decisions[name] = {"value": claim, **cited}
                    elif isinstance(claim, dict) and present(claim.get("value")) and not claim.get("ref"):
                        decisions[name] = {**claim, **cited}
            raw_basis = decisions.get("amount_basis")
            if ((raw_basis.get("value") if isinstance(raw_basis, dict) else raw_basis) == "已确认目标币"
                    and not confirmed_target_price(decisions, priced_row, doc, sources)):
                for key in ("amount_basis", "amount_scope", "amount_row_id", "amount_method", "price_group"):
                    decisions.pop(key, None)
                note(result, "报关金额", "未取得本次已确认的目标金额、币种和范围，已保留本行金额待确认")
            for key, name in [
                ("包装组口径", "pack_basis"),
                ("品牌状态", "brand_status"),
                ("金额口径", "amount_basis"),
                ("金额作用范围", "amount_scope"),
                ("_declarant_scope", "declarant_scope"),
                ("包装组ID", "physical_group"),
                ("共享计价组ID", "price_group"),
                ("品牌名称", "line_brand"),
            ]:
                claim = decisions.get(name) or {}
                if not isinstance(claim, dict):
                    continue
                if key in {"品牌名称", "品牌状态"}:
                    if key == "品牌名称" and brand_uncertain and result.get("品牌状态") != "行有logo":
                        continue
                    # Brand comes only from the confirmed PL's own row marks and bottom marks.
                    if claim.get("document_id", doc["id"]) != doc["id"]:
                        continue
                    try:
                        chosen, owner_id = decision(claim, sources, docs, doc, ENUMS.get(key),
                                                    literal=(key == "品牌名称")), doc["id"]
                    except (TypeError, KeyError, ValueError):
                        chosen = None
                else:
                    chosen, owner_id = bind_claim(name, ENUMS.get(key))
                if chosen:
                    assign(key, [chosen])
                    if (key == "品牌状态" and (chosen[0] == "未知" or pending_brand)
                            and _own_row_brand_evidence(claim, source, doc, sources, docs, sheet, number, chosen[0])):
                        external[key] = chosen[1]
                    if key in {"包装组ID", "共享计价组ID"}:
                        result[key] = docs[owner_id]["id"] + "#" + chosen[0]
            if (not present(result.get("报关数量")) and present(result.get("报关单位"))
                    and present(result.get("产品数量"))):
                # 产品数量的单位与报关单位是否同一计量单位（SETS／套 这类中英文和写法差异）由模型按语义判断，
                # 程序不维护单位对照表：判为相同才沿用产品数量，判为不同或没有判断都不换算。
                applicable = [(owner, item) for owner, item in neighbours if owner["id"] == doc["id"]
                              or owner.get("role") == "product_master"]
                same = (bind_claim("unit_match", {"相同", "不同", "不明确"})[0]
                        if selected_unit_reference(decisions.get("unit_match"), applicable, docs) else None)
                # 产品单位没取到时无从比较：不论模型判什么都按不明确处理。
                if same and not present(result.get("产品单位")):
                    same = ("不明确", same[1])
                if same and same[0] == "相同":
                    result["报关数量"] = result["产品数量"]
                    external["报关数量"] = same[1]
                elif same:
                    note(result, "报关数量",
                         f'产品单位“{result.get("产品单位") or "未取得"}”与报关单位“{result["报关单位"]}”'
                         f'{"不是同一计量单位" if same[0] == "不同" else "是否同一计量单位不明确"}，未换算；'
                         '请在PL或报关品名信息表统一单位，或直接补报关数量')
            # A purchase amount cannot be read from a sales invoice and vice versa.
            basis = result.get("金额口径")
            roles = {"销售": {"invoice"}, "采购含税原币": {"purchase_order"}, "已确认目标币": set()}.get(
                basis, set()
            )
            money_sources = [
                (d, row) for d, row in neighbours if d["id"] == doc["id"] or d.get("role") in roles
            ]
            if twin and "invoice" in roles and twin[1]["id"] not in {row["id"] for _, row in money_sources}:
                money_sources.append(twin)
            # RELATE names the row whose value covers *this shipment* or shared group. Neither
            # a same-model match nor a total from an entire order establishes amount scope.
            if merged and "invoice" in roles:
                priced = [priced_row]
            else:
                priced = [p for p in money_sources if p[1]["id"] == decisions.get("amount_row_id")]
            if basis == '采购含税原币' and verified and amount_row and amount_row != verified:
                result['_ref_problem'] = '采购计价行与来源编号对应的明细不同，未采用该价格'
                note(result, '报关金额', result['_ref_problem'])
            elif basis == "采购含税原币" and (identity_conflicts or (a3 is not None and not a3.get("usable"))):
                note(result, "报关金额", "采购对应未决，原采购金额不可作为本行已确认金额")
            elif basis in BASES and result.get("金额作用范围") and len(priced) == 1:
                currency = read_fields("币种", "customs_currency", priced)
                owner, priced_row = priced[0]
                if (basis == "采购含税原币" and owner.get("role") == "purchase_order"
                        and "customs_currency" not in priced_row["fields"]):
                    # A selected PO can declare its original currency once at the document head.
                    # Never borrow another document's currency or override a row claim.
                    item = owner.get("fields", {}).get("customs_currency")
                    try:
                        proof = bound(sources[owner["source_id"]], item, owner.get("sheet"))
                    except (KeyError, TypeError, ValueError, ArithmeticError):
                        proof = None
                    if proof:
                        currency.append(proof)
                assign("币种", currency)
                source_row = priced_row["id"]
                result["_price_source"] = source_row
                result["_source_member"] = r["id"]
                method = bind_claim("amount_method", {"本次行额", "共享原额", "同质数量分配", "数量乘单价"})[0]
                # Scope and amount_row_id already identify a directly adopted shipment price.
                # Never infer a multiplication/allocation when a calculation method is absent.
                if method is None and not decisions.get("amount_method"):
                    method = ("共享原额" if result["金额作用范围"] == "共享计价组" else "本次行额", "")
                if method and method[0] == "同质数量分配" and result["金额作用范围"] == "共享计价组":
                    # §7.3：共享范围已确定原额只计一次，算法说明不改变该事实。
                    method = ("共享原额", method[1])
                if (method and method[0] == "数量乘单价"
                        and not has_declared_unit_price(priced[0][1])
                        and isinstance(priced[0][1]["fields"].get("customs_amount"), dict)):
                    # §16.9：模型说“数量乘单价”，但所指计价行没有单价、只有行金额，无从相乘；
                    # 计价行和作用范围已由模型指明，按该行原额取（下面的数量核对照常），并提示。
                    method = ("共享原额" if result["金额作用范围"] == "共享计价组" else "本次行额", method[1])
                    note(result, "报关金额", "关系识别给的算法是数量乘单价，但计价行没有单价，按该计价行的原金额取")
                if method:
                    result["_pricing_method"] = method[0]
                    if method[0] == "数量乘单价":
                        rate = unique(
                            read_fields("报关金额", "complete_unit_price", priced, numeric=True),
                            "报关金额",
                            result,
                        )
                        unit = unique(read_fields("产品单位", "pricing_unit", priced), "计价单位", result)
                        if (
                            rate
                            and unit
                            and unit[0] == result.get("产品单位")
                            and num(result.get("产品数量")) is not None
                        ):
                            result["报关金额"] = num(result["产品数量"]) * rate[0]
                            external["报关金额"] = ",".join(dict.fromkeys([*rate[1], *unit[1]]))
                        elif not result.get('_price_conflict'):
                            note(result, "报关金额", "数量乘单价缺少可核的单价或同一计价单位；请核对本次计价范围及单位，或在报关明细交换补本次金额")
                    else:
                        if not isinstance(priced[0][1]["fields"].get("customs_amount"), dict):
                            note(result, "报关金额", "所选计价行没有金额事实")
                        assign("报关金额", read_fields("报关金额", "customs_amount", priced, numeric=True))
                        if (method[0] == "本次行额" and priced[0][0]["id"] != doc["id"]
                                and result.get("报关金额") is not None):
                            quantity = unique(read_fields("计价数量", "pricing_quantity", priced, numeric=True), "计价数量", result)
                            unit = unique(read_fields("产品单位", "pricing_unit", priced), "计价单位", result)
                            if (quantity and unit and result.get("产品单位") == unit[0] and
                                    result.get("产品数量") is not None and result["产品数量"] != quantity[0]):
                                result["报关金额"] = None
                                note(result, "报关金额", "原计价数量与本行同单位的出货数量不同，未采用整行原额")
                        if method[0] == "同质数量分配":
                            basis_qty = unique(
                                read_fields("计价数量", "pricing_quantity", priced, numeric=True),
                                "计价数量",
                                result,
                            )
                            basis_unit = unique(
                                read_fields("计价单位", "pricing_unit", priced), "计价单位", result
                            )
                            precision = unique(
                                read_fields("最小币位", "currency_decimals", priced, numeric=True),
                                "最小币位",
                                result,
                            )
                            result["_pricing_qty"] = basis_qty[0] if basis_qty else None
                            result["_pricing_unit"] = basis_unit[0] if basis_unit else None
                            result["_currency_decimals"] = precision[0] if precision else None
                else:
                    note(result, "报关金额", "未确定原计价行与本次出货的金额覆盖关系")
            if result.get('_price_conflict'):
                # 计价数量在原额之后读取，核不准时也不能沿用整行原额。
                result['报关金额'] = None
                external.pop('报关金额', None)
            if pending := open_product_sources.get(r['id']):
                alternatives = [goods[ident] for ident in sorted(pending)
                                if goods[ident][0].get('role') == 'product_master']
                places = '、'.join(f"{owner['source_name']} / {item['anchor']['sheet']} 第{item['anchor']['row']}行"
                                 for owner, item in alternatives)
                for key in (field for field in FIELDS if field in ALLOWED['product_master']):
                    original = read_fields(key, FIELDS[key], [(doc, r)])
                    if original:
                        continue
                    refs = read_fields(key, FIELDS[key], alternatives)
                    if refs:
                        note(result, key, f'商品主档原记录待复核，请按本行货描核对 {places}')
            result["字段来源"] = "；".join(
                f"{key}={value}" for key, value in external.items() if not key.startswith("_")
            )
            output.append(result)
    zero_ids = {row['_source_member'] for row in output if row.get('产品数量') == 0 and row.get('_source_member')}
    if zero_ids:
        for ids in priced_members.values():
            ids.difference_update(zero_ids)
    reconcile_prices([row for row in output if row.get('产品数量') != 0], priced_members)
    return output


def reconcile_prices(output, claimed):
    """Only partition the full source price when homogeneous shipped quantities close."""
    groups = defaultdict(list)
    for r in output:
        if r.get("_price_source"):
            groups[r["_price_source"]].append(r)
    for gid, members in groups.items():
        all_ids = claimed[gid]
        methods = {r.get("_pricing_method") for r in members}
        if methods == {"本次行额"} and len(all_ids) == 1 and members[0].get("金额作用范围") == "本行":
            continue
        if (
            methods == {"共享原额"}
            and len({r.get("共享计价组ID") for r in members}) == 1
            and all(r.get("共享计价组ID") and r.get("金额作用范围") == "共享计价组" for r in members)
            and ({r.get("_source_member") for r in members} == all_ids)
        ):
            continue
        if methods == {"数量乘单价"} and all(r.get("金额作用范围") == "本行" for r in members):
            continue
        values = {r.get("报关金额") for r in members}
        units = {r.get("_pricing_unit") for r in members} | {r.get("产品单位") for r in members}
        sources = {r.get("_pricing_qty") for r in members}
        places = {r.get("_currency_decimals") for r in members}
        currency = {r.get("币种") for r in members}
        if places == {None} and currency in ({"USD"}, {"CNY"}):
            places = {2}
        q = [num(r.get("产品数量")) for r in members]
        if (
            methods == {"同质数量分配"}
            and all(r.get("金额作用范围") == "本行" for r in members)
            and {r.get("_source_member") for r in members} == all_ids
            and all(len(s) == 1 and None not in s for s in (values, units, sources, places, currency))
            and all(x is not None and x >= 0 for x in q)
            and sum(q) > 0
            and sum(q) == next(iter(sources))
        ):
            p = next(iter(places))
            if 0 <= p <= 6 and p == int(p):
                quantum = Decimal(1).scaleb(-int(p))
                with localcontext() as ctx:
                    ctx.prec = 60
                    coins = (next(iter(values)) / quantum).quantize(Decimal(1), rounding=ROUND_HALF_UP)
                    quota = [coins * v / sum(q) for v in q]
                    floor = [v.to_integral_value(rounding=ROUND_FLOOR) for v in quota]
                    order = sorted(
                        range(len(q)),
                        key=lambda i: (-(quota[i] - floor[i]), members[i]["PL工作表"], members[i]["PL行号"]),
                    )
                    for i in order[: int(coins - sum(floor))]:
                        floor[i] += 1
                    for r, quantity in zip(members, floor):
                        r["报关金额"] = quantity * quantum
                continue
        for r in members:
            r["报关金额"] = None
            note(r, "报关金额", "同一源计价行的本批归属或数量未闭合，保留来源不分摊")


def _trade_cell(doc, claim, sources):
    if not isinstance(claim, dict) or claim.get('confirmed') is False:
        return None
    ref = claim.get('ref')
    if not isinstance(ref, dict) or ref.get('cells') or ref.get('visual') or ref.get('document_id'):
        return None
    sheet, cell = ref.get('sheet', doc.get('sheet')), ref.get('cell')
    src = sources[doc['source_id']]
    if src.workbook is None or sheet != doc.get('sheet') or not isinstance(cell, str):
        return None
    try:
        raw = src.workbook[sheet][cell].value
        proof = bound(src, claim, sheet)
    except (KeyError, TypeError, ValueError, AttributeError):
        return None
    return (sheet, cell, raw, proof) if isinstance(raw, str) and proof and proof[0] in raw else None


def _same_scope_trade_evidence(docs, sources, relations):
    """Reuse two separately bound roles only for identical whole clauses within one confirmed pair."""
    result = defaultdict(list)
    for group in relations.get('groups', ()):
        invoices = group.get('invoice_ids') or []
        packings = group.get('pl_ids') or []
        if len(invoices) != 1 or len(packings) != 1:
            continue
        invoice, packing = docs.get(invoices[0]), docs.get(packings[0])
        if not invoice or not packing or invoice.get('source_id') != packing.get('source_id'):
            continue
        for precise, other in ((invoice, packing), (packing, invoice)):
            if {precise.get('role'), other.get('role')} != {'invoice', 'pl'}:
                continue
            declared = precise.get('c1_header') or {}
            term, place = (_trade_cell(precise, declared.get(key), sources) for key in ('trade_term', 'trade_place'))
            earlier = _trade_cell(precise, (precise.get('fields') or {}).get('trade_term'), sources)
            target = _trade_cell(other, (other.get('fields') or {}).get('trade_term'), sources)
            if not all((term, place, earlier, target)) or term[:2] != place[:2] or term[:2] != earlier[:2]:
                continue
            # Both documents already identify the same complete business clause in their own cells.
            # Printed labels may differ, so compare their exact, literal bound clauses.
            raw = earlier[3][0]
            if raw != target[3][0] or earlier[2].count(raw) != 1 or target[2].count(raw) != 1:
                continue
            term_value, place_value = term[3][0], place[3][0]
            if term_value == place_value or raw.count(term_value) != 1 or raw.count(place_value) != 1:
                continue
            term_start, place_start = raw.index(term_value), raw.index(place_value)
            if not (term_start + len(term_value) <= place_start or place_start + len(place_value) <= term_start):
                continue
            # Keep a separately declared contrary term at its own authority and original location.
            for key, value in (('trade_term', term_value), ('trade_place', place_value)):
                result[(other['id'], key)].append((value, target[3][1]))
    return result


def header_values(source, documents, sources, updates, relations):
    """Use original facts; substitute only a verified, actually written BL header."""
    from .business import container_seal_contains_own_type

    docs = {d["id"]: d for d in documents}
    local = [d for d in documents if d.get("source_id") == source.source_id and d.get("role") == "pl"]
    linked = set()
    for group in relations.get("groups", ()):
        if set(group.get("pl_ids", ())) & {d["id"] for d in local}:
            linked.update(group.get("invoice_ids", ()))
    def invoice_number_facts(doc):
        candidates = [doc.get('fields', {}).get('invoice_no'), (doc.get('c1_header') or {}).get('invoice_no')]
        if doc.get('role') == 'invoice' and doc.get('identity') and isinstance(doc.get('identity_ref'), dict):
            # The audit split's original, explicitly identified Invoice is an
            # independent source for the same header, even if C1 cited a wrong cell.
            declared = doc.get('invoice_numbers')
            if not isinstance(declared, list) or len({str(number).strip() for number in declared if number}) <= 1:
                candidates.append({'value': doc['identity'], 'ref': doc['identity_ref']})
        facts = []
        for candidate in candidates:
            ref = candidate.get('ref') if isinstance(candidate, dict) else None
            sheet = doc.get('sheet')
            if not isinstance(ref, dict) or ref.get('sheet', sheet) != sheet or ref.get('document_id', doc['id']) != doc['id']:
                continue
            try:
                fact = bound(sources[doc['source_id']], candidate, sheet)
            except (KeyError, ValueError, TypeError):
                continue
            if fact and fact not in facts:
                facts.append(fact)
        return facts

    def original_invoice_no(doc):
        facts = {str(value).strip().casefold() for value, _ in invoice_number_facts(doc)}
        return next(iter(facts)) if len(facts) == 1 else None

    local_sheets = {d["sheet"] for d in local if d.get("sheet")}
    local_numbers = {value for d in local if (value := original_invoice_no(d))}
    local_invoices = set()
    numbered = defaultdict(list)
    for d in documents:
        if d.get("role") != "invoice":
            continue
        if d.get("source_id") == source.source_id and d.get("sheet") in local_sheets:
            local_invoices.add(d["id"])
        elif (number := original_invoice_no(d)) in local_numbers:
            numbered[number].append(d["id"])
    local_invoices.update(ids[0] for ids in numbered.values() if len(ids) == 1)
    invoices = [
        docs[k] for k in sorted(linked | local_invoices) if k in docs and docs[k].get("role") == "invoice"
    ]
    trade_equivalent = _same_scope_trade_evidence(docs, sources, relations)
    headers = {}
    updated = []
    for label, key in REF_FIELDS.items():
        include_invoice = label in {"发票号", "发票日期", "买方名称", "买方地址", "成交方式", "成交地点"}
        facts = []
        trade_by_location = defaultdict(list)
        for doc in [*local, *(invoices if include_invoice else [])]:
            source_for_doc = sources[doc["source_id"]]
            if key == 'invoice_no':
                facts.extend(invoice_number_facts(doc))
                continue
            try:
                descriptive = (doc.get("c1_header") or {}).get(key)
                if not isinstance(descriptive, dict):
                    descriptive = None      # 没有原格依据的裸文字不作为表头事实
                raw_field = doc.get("fields", {}).get(key)
                candidate_field = descriptive or (raw_field if isinstance(raw_field, dict) else None)
                if key in {"trade_term", "trade_place"}:
                    # Precise declarations from an identical same-scope clause retain the local cell reference.
                    for value, locator in trade_equivalent.get((doc["id"], key), ()):
                        trade_by_location[(doc["source_id"], locator)].append((0, (value, locator)))
                    # A failed C1 reference cannot mask a corrected ordinary field from this same document.
                    for precedence, field in enumerate((descriptive, raw_field)):
                        if not isinstance(field, dict) or field.get("confirmed") is False:
                            continue
                        try:
                            if (field.get("ref") or {}).get("visual"):
                                original = decision(field, sources, docs, doc, literal=True)
                            else:
                                original = bound(source_for_doc, field, doc.get("sheet"))
                        except (ValueError, KeyError, TypeError):
                            continue
                        if original:
                            trade_by_location[(doc["source_id"], original[1])].append((precedence, original))
                    continue
                if key == "container_seal" and candidate_field:
                    fields = dict(doc.get("fields", {}), container_seal=candidate_field)
                    explicit_type = doc.get("c1_header", {}).get("container_type")
                    if "container_type" not in fields and isinstance(explicit_type, dict):
                        fields["container_type"] = explicit_type
                    if container_seal_contains_own_type(dict(doc, fields=fields), source_for_doc):
                        continue
                if descriptive and (descriptive.get("ref") or {}).get("visual"):
                    original = decision(descriptive, sources, docs, doc, literal=True)
                elif key == "final_destination_country" and candidate_field:
                    try:
                        original = bound(
                            source_for_doc,
                            {"value": candidate_field.get("value"), "ref": candidate_field.get("ref")},
                            doc.get("sheet"),
                        )
                    except (ValueError, KeyError, TypeError):
                        original = None
                    quote = candidate_field.get("quote")
                    if original is None and isinstance(quote, str) and any(
                        "\u3400" <= c <= "\u9fff" for c in quote
                    ):
                        proof = bound(
                            source_for_doc,
                            {"value": quote, "ref": candidate_field.get("ref")},
                            doc.get("sheet"),
                        )
                        original = (
                            (candidate_field.get("value"), proof[1])
                            if proof and candidate_field.get("value")
                            else None
                        )
                elif descriptive and descriptive.get("quote") and key == "port_of_loading":
                    # The prescribed English port can be a translation; retain its original words.
                    proof = bound(source_for_doc, {"value": descriptive["quote"], "ref": descriptive.get("ref")},
                                  doc.get("sheet"))
                    original = (descriptive.get("value"), proof[1]) if proof and descriptive.get("value") else None
                else:
                    original = bound(
                        source_for_doc, descriptive or raw_field, doc.get("sheet")
                    )
            except (ValueError, KeyError, TypeError):
                continue
            if original:
                facts.append(original)
        for declarations in trade_by_location.values():
            # When both describe one original cell, keep the dedicated C1 value
            # for its role. Independently bound positions still surface conflicts.
            best = min(precedence for precedence, _ in declarations)
            facts.extend(fact for precedence, fact in declarations if precedence == best)
        changed = []
        compound = False
        for edit in updates:
            if (
                edit.get("source_id") == source.source_id
                and edit.get("status") == "已写入"
                and key in edit.get("_fields", ())
                and len(edit["_fields"]) > 1
            ):
                compound = True
            if (
                edit.get("source_id") == source.source_id
                and edit.get("status") == "已写入"
                and edit.get("_fields") == [key]
                and edit.get("_patch")
                and not edit["_patch"].get("customs_extension")
            ):
                changed.append((edit["_patch"]["replacement"], edit.get("sources", "")))
        if compound and not changed:
            headers[label] = (None, "BL 已更新组合表头，未单独确认该字段的新值")
            updated.append(label)
            continue
        if changed:
            facts = changed
        # 首尾空白是来源呈现差异，不构成地址等字段的业务冲突；保留原输出。
        distinct = {v.strip() if isinstance(v, str) else v for v, _ in facts}
        if len(distinct) == 1:
            headers[label] = (facts[0][0], "；".join(dict.fromkeys(loc for _, loc in facts if loc)))
            if changed:
                updated.append(label)
        else:
            headers[label] = (None, "多来源冲突" if facts else None)
    port, loc = headers.get("起运港", (None, None))
    if port:
        parts = str(port).rsplit(",", 1)
        if len(parts) != 2 or not all(p.strip() and any("A" <= c.upper() <= "Z" for c in p) for p in parts):
            headers["起运港"] = (None, "原件未明确英文港口与国家" + ("；" + loc if loc else ""))
    country, country_loc = headers.get("PL最终目的国", (None, None))
    if country is not None:
        text = str(country).strip()
        if (
            not text
            or not any("A" <= c.upper() <= "Z" for c in text)
            or any("\u3000" <= c <= "\u303f" or "\u3400" <= c <= "\u9fff" or "\uff00" <= c <= "\uffef" for c in text)
        ):
            headers["PL最终目的国"] = (None, "原件未明确英文国家名" + ("；" + country_loc if country_loc else ""))
        else:
            headers["PL最终目的国"] = (text, country_loc)
    headers["BL更新字段"] = ("、".join(updated) or None, None)
    return [(name, *headers.get(name, (None, None))) for name in HEADERS]


def coverage_notes(source, documents, sources, groups, logical):
    """Compare complete like-unit C1 rows with an explicitly identified whole-document source total."""
    from .audits import _whole_scopes, _metric_unit

    notes = []
    docs = {doc["id"]: doc for doc in documents}
    for pl in documents:
        if pl.get("source_id") != source.source_id or pl.get("role") != "pl":
            continue
        anchors = {(row["anchor"]["sheet"], row["anchor"]["row"]) for row in pl.get("customs_rows", ())}
        rows = [row for row in logical if row.get('产品数量') != 0 and (row["PL工作表"], row["PL行号"]) in anchors]
        if not rows:
            continue
        totals = [pl]
        for group in groups:
            if set(group.get("pl_ids", ())) == {pl["id"]} and len(group.get("invoice_ids", ())) == 1:
                invoice = docs.get(group["invoice_ids"][0])
                if invoice and invoice.get("role") == "invoice" and invoice not in totals:
                    totals.append(invoice)
        for doc in totals:
            src = sources[doc["source_id"]]
            for item in doc.get("metrics", ()):
                if item.get("kind") != "quantity" or item.get("aggregation") != "total":
                    continue
                if not item.get("scope") or item["scope"] not in _whole_scopes(doc, "quantity", _metric_unit(item)):
                    continue
                try:
                    total = src.measurement(item, sheet=doc.get("sheet"))
                except (KeyError, TypeError, ValueError, ArithmeticError):
                    continue
                if total["unit"] == "quantity:carton":
                    field = "箱数"
                elif all(str(row.get("产品单位") or "").strip().casefold() == total["original_unit"].strip().casefold()
                         for row in rows):
                    field = "产品数量"
                else:
                    continue
                amounts = [row.get(field) for row in rows]
                if all(amount is not None for amount in amounts) and sum(amounts) != total["value"]:
                    where = '' if doc is pl else '（Invoice 上写的）'
                    msg = (f'箱单《{source.name}》各行的{field}加起来是 {sum(amounts)} {total["original_unit"]}，'
                           f'整票合计写的是 {total["value"]}{where}。')
                    if msg not in notes:
                        notes.append(msg)
    return notes
