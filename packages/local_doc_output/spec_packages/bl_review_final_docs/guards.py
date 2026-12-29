"""P1 公共机制在 BL 目的三／四的接入点（识别抽取路线 v1.2 第 6 节第 1、2、8 项）。

只做检测、汇总和提示，不替模型决定语义，也不改任何取值：

- 合并单元格展开视图：报关、包装交接目的的首轮材料补“继承自锚格”的记录；
- PL 货物行格级覆盖：每个已声明货物行（含合并区域继承的格）里的非空原格，要么被某个
  字段、包装组或包装观察引用，要么由模型在 ``pl_layout.unused_columns`` 声明与 C1 无关
  并给理由。未覆盖的按列归并，交已有的一次来源复核；
- Invoice 计价行守恒：已提取金额的 Invoice 计价行，须被至少一个 PL 行作为本行或共享
  计价引用，否则交已有的一次关系复核；
- 字段状态：把 C1 每行每个字段投影到公共字段状态合同，守卫仍未闭合的行记待复核。

真实触发例（A7 @ ba083a8f）：F901 第 2 轮 20 个托组行全部未建包装组且未触发复核；
B901 第 2 轮 Invoice 第 21 行 2933.28 没有任何 PL 行引用，合计少 2933.28。
"""
from __future__ import annotations

from copy import deepcopy

from local_doc_output.extraction.completeness import (CoverageDeclarations, header_text_above,
                                                      parse_coverage_declarations, uncovered_by_column,
                                                      worksheet_row_cells)
from local_doc_output.extraction.field_state import FieldState, FieldStateBook, FieldStatus, SourceKind, decide_status
from local_doc_output.extraction.merged_view import MERGED_VIEW_PROMPT_NOTE, expand_merged_cells, merged_anchor_map
from local_doc_output.source_materials import AITextMaterial

C1_PURPOSES = frozenset({"customs_workbooks", "packing_handoff"})
COVERAGE_CODE = "PL_ROW_CELLS_NOT_CITED"
UNCLAIMED_CODE = "INVOICE_AMOUNT_NOT_CLAIMED"


def with_merged_view(material, source, purposes):
    """首轮与复核材料加展开视图；只用于 C1 相关目的，其他目的材料不变。"""
    if getattr(source, "workbook", None) is None or not set(purposes) & C1_PURPOSES:
        return material, None
    try:
        content, stats = expand_merged_cells(material.content)
    except ValueError:
        return material, None
    if not stats.records_added:
        return material, stats
    return AITextMaterial(material.source_name, content + "\n" + MERGED_VIEW_PROMPT_NOTE, material.images), stats


def _cited(node, sheet):
    """一个货物行（或文档级字段）引用到的同表原格坐标。"""
    found = set()

    def walk(item):
        if isinstance(item, dict):
            ref = item.get("ref")
            if isinstance(ref, dict) and ref.get("sheet", sheet) == sheet and not ref.get("visual"):
                cells = ref.get("cells") if isinstance(ref.get("cells"), list) else [ref.get("cell")]
                found.update(c.replace("$", "").upper() for c in cells if isinstance(c, str))
            for value in item.values():
                walk(value)
        elif isinstance(item, list):
            for value in item:
                walk(value)

    walk(node)
    return found


def pl_coverage_gaps(documents, source):
    """模型首轮（或复核）声明后，PL 货物行里既未被引用、也未声明无关的原格，按列归并。"""
    if getattr(source, "workbook", None) is None:
        return []
    from .source_layout import apply_pl_layout
    from .source_refs import shipment_quantity
    raw = list(documents)
    try:
        laid = apply_pl_layout(deepcopy(raw), source)
    except (TypeError, ValueError, KeyError, AttributeError):
        return []
    # 同一物理行在 Invoice 与 PL 两个角色下的引用合并计算（合一表的金额只归 Invoice 角色）。
    cites = {}
    for doc in laid:
        if not isinstance(doc, dict):
            continue
        for row in doc.get("customs_rows") or []:
            anchor = row.get("anchor") if isinstance(row, dict) else None
            if isinstance(anchor, dict) and type(anchor.get("row")) is int:
                sheet = anchor.get("sheet", doc.get("sheet"))
                cites.setdefault((sheet, anchor["row"]), set()).update(_cited(row, sheet))
    found = []
    for index, doc in enumerate(laid):
        if not isinstance(doc, dict) or doc.get("role") != "pl":
            continue
        position = index if index < len(raw) else next(
            (i for i, d in enumerate(raw) if isinstance(d, dict) and isinstance(d.get("pl_layout"), dict)
             and d["pl_layout"].get("sheet", d.get("sheet")) == doc.get("sheet")), None)
        if position is None:
            continue
        owner = raw[position]
        layout = owner.get("pl_layout") if isinstance(owner.get("pl_layout"), dict) else {}
        sheet = layout.get("sheet", doc.get("sheet"))
        if not isinstance(sheet, str) or sheet not in source.workbook.sheetnames:
            continue
        declarations = parse_coverage_declarations(layout.get("unused_columns"), sheet, CoverageDeclarations())
        numbers = sorted({r["anchor"]["row"] for r in doc.get("customs_rows") or []
                          if isinstance(r, dict) and isinstance(r.get("anchor"), dict)
                          and r["anchor"].get("sheet", sheet) == sheet and type(r["anchor"].get("row")) is int
                          and shipment_quantity(source, r) != 0})
        if not numbers:
            continue
        ws = source.workbook[sheet]
        anchors = merged_anchor_map(ws)
        cells = {n: worksheet_row_cells(ws, n, anchors) for n in numbers}
        referenced = {n: cites.get((sheet, n), set()) for n in numbers}
        shared = _cited(owner.get("fields") or {}, sheet) | _cited(layout.get("columns") or {}, sheet)
        first = numbers[0]
        found.extend(uncovered_by_column(
            document=str(position + 1), sheet=sheet, rows=cells, referenced=referenced, declarations=declarations,
            shared_referenced=shared, header_of=lambda column: header_text_above(ws, column, first, anchor_map=anchors)))
    return found


def coverage_feedback(documents, source):
    """交一次来源复核的反馈条目（与既有 source_feedback 同形）。"""
    return [dict(document=int(gap.document), code=COVERAGE_CODE, sheet=gap.sheet, column=gap.column,
                 source_rows=list(gap.rows), samples=list(gap.samples), header=gap.header,
                 problem=('这些已声明的PL货物行在本列有非空原格，既没有被任何字段、包装组或包装观察引用，'
                          '也没有在pl_layout.unused_columns声明与C1无关。请依据原表含义判断：属于托号、托组总值、'
                          '工厂、PI/PO、型号等C1字段的，补到columns、groups或对应字段；确与C1无关的（如每箱装量、'
                          '纸箱尺寸），在pl_layout.unused_columns给{"columns":["列"],"reason":"理由"}。不猜值。'))
            for gap in pl_coverage_gaps(documents, source)]


def coverage_notices(gaps):
    """复核后仍未闭合的列：每列一条行位置提示。"""
    return [f'来源待确认：{gap.sheet}!{gap.column}列（{len(gap.rows)}行，如：{"、".join(gap.samples)}）'
            f'未写入任何C1字段，也未声明无关；请核对是否漏了托组、工厂或型号等信息。'
            for gap in gaps]


def unclaimed_invoice_amounts(documents, relations, *, sources=None):
    """已提取金额的 Invoice 计价行没有被任何 PL 行引用（守恒：本批明细金额应覆盖 Invoice 各计价行）。"""
    rows = {r.get("id"): (d, r) for d in documents if isinstance(d, dict)
            for r in d.get("customs_rows", ()) if isinstance(r, dict)}

    def place(pair):
        doc, row = pair
        anchor = row.get("anchor") if isinstance(row.get("anchor"), dict) else {}
        return doc.get("source_id"), anchor.get("sheet", doc.get("sheet")), anchor.get("row")

    def amount(pair):
        item = (pair[1].get("fields") or {}).get("customs_amount")
        return item if isinstance(item, dict) else None

    priced = {i: p for i, p in rows.items() if isinstance(i, str) and p[0].get("role") == "invoice" and amount(p)}
    if not priced:
        return []
    pl_places = {place(p) for p in rows.values() if p[0].get("role") == "pl"}
    claimed = set()
    for link in (relations or {}).get("customs_links") or ():
        claim = link.get("assessment") if isinstance(link, dict) else None
        if isinstance(claim, dict) and isinstance(claim.get("amount_row_id"), str):
            claimed.add(claim["amount_row_id"])
        basis = claim.get("amount_basis") if isinstance(claim, dict) else None
        if (basis.get("value") if isinstance(basis, dict) else basis) == "采购含税原币":
            # 按采购含税金额报关的货物（主体丙），对应的 Invoice 销售金额本来就不用于报关。
            claimed.update(i for i in link.get("source_rows") or () if isinstance(i, str))
    for _, row in rows.values():
        claim = row.get("customs_assessment") if isinstance(row.get("customs_assessment"), dict) else {}
        if isinstance(claim.get("amount_row_id"), str):
            claimed.add(claim["amount_row_id"])
    if priced.keys() - claimed and sources:
        from .exchange_sources import merged_invoice_prices
        merged = merged_invoice_prices(documents, sources, relations)
        claimed.update(merged[rid]["amount_row_id"] for rid in claimed.intersection(merged))
    missing = []
    for ident, pair in sorted(priced.items()):
        if ident in claimed or place(pair) in pl_places:
            continue  # 合一表同一物理行的本行金额由执行器确定
        item = amount(pair)
        value = item.get("value")
        if value not in (None, "") and str(value).strip().strip("0.") == "":
            continue  # 原件金额为 0 的行（如“这次不出”）不要求引用
        missing.append(dict(row=ident, ref=item.get("ref")))
    if not missing:
        return []
    return [dict(code=UNCLAIMED_CODE, customs_link={"amount_rows": missing},
                 problem=('这些Invoice计价行已有金额事实，但没有任何PL行在customs_links中以amount_row_id引用它们，'
                          '本批报关金额合计会少这些金额。请依据原件判断它们覆盖哪些PL行：一行对一行用本行；'
                          '同一原额覆盖多行（如成对或成套货物）用共享计价组并给price_group；确实不属于本批的说明原因。不猜值。'))]


# ---------------------------------------------------------------- 字段状态

ENRICHED_FIELDS = frozenset({"报关品名", "报关单位", "货源地", "海关编码", "材质", "用途", "包装方式"})
CALCULATED_FIELDS = frozenset({"报关数量", "报关金额"})
KEY_FIELDS = frozenset({"产品数量", "箱数", "报关金额", "包装组托数", "包装组净重kg", "包装组毛重kg",
                        "包装组材积m3", "工厂简称", "品牌状态", "报关品名", "海关编码"})
SKIP = frozenset({"行ID", "PL工作表", "PL行号", "待补与冲突", "字段来源", "报关区块ID"})


def _notes(row):
    result = {}
    for part in str(row.get("待补与冲突") or "").split("；"):
        key, _, reason = part.partition(":")
        if key and reason:
            result.setdefault(key.strip(), []).append(reason.strip())
    return result


def c1_field_states(logical, *, open_rows=frozenset(), source_name=""):
    """C1 每行每个字段的状态台账。open_rows 为守卫复核后仍未闭合的 PL 行号。"""
    book = FieldStateBook()
    for row in logical:
        if row.get('产品数量') == 0:
            continue
        notes = _notes(row)
        external = str(row.get("字段来源") or "")
        number = row.get("PL行号")
        findings = ["coverage_open"] if number in open_rows else []
        for key, value in row.items():
            if key in SKIP or key.startswith("_"):
                continue
            present = value not in (None, "")
            source = (SourceKind.CALCULATED if key in CALCULATED_FIELDS
                      else SourceKind.ENRICHED if key in ENRICHED_FIELDS or f"{key}=" in external
                      else SourceKind.EXTRACTED)
            reasons_text = notes.get(key, [])
            conflict = any("冲突" in r or "不一致" in r for r in reasons_text)
            status, reasons = decide_status(source=source, value_present=present, required=bool(reasons_text),
                                            conflict=conflict, open_findings=findings if present else ())
            if present and reasons_text and status is FieldStatus.PASSED:
                status, reasons = FieldStatus.REVIEW, tuple(f"note:{r}" for r in reasons_text)
            book.add(FieldState(f"{source_name}!{row.get('行ID')}.{key}", status, source, key in KEY_FIELDS,
                                None if not present else str(value), (), (), reasons))
    return book


def unpriced_rows(logical):
    """货物行没有报关金额、也不在已有金额的共享计价组里：整单金额合计不完整（§15.5 第 4 条）。"""
    from decimal import Decimal, InvalidOperation
    priced_groups = {row.get('共享计价组ID') for row in logical
                     if row.get('共享计价组ID') and row.get('报关金额') not in (None, '')}
    found = []
    for row in logical:
        if row.get('报关金额') not in (None, ''):
            continue
        if row.get('共享计价组ID') in priced_groups:
            continue
        try:
            if row.get('产品数量') not in (None, '') and Decimal(str(row['产品数量'])) == 0:
                continue      # 数量为 0 的货物行本来就没有本次金额
        except (InvalidOperation, ValueError):
            pass
        found.append(row)
    return found

