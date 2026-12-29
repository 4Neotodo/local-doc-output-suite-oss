"""User attention metadata aligned with confirmed two-tier grading (SP-1..SP-12)."""
from __future__ import annotations

from local_doc_output.phase_b.user_notices import (
    CATEGORIES,
    LEVELS,
    notice,
    report,
    source_location,
)
from local_doc_output.source_materials import parse_canonical_source_row_token

from . import implementation as core
from .order_identity import is_shared, printed_no

KINDS = frozenset({
    "missing",
    "conflict",
    "total_difference",
    "uncertain",
    "normalization",
    "location",
    "info",
})

# Confirmed SP-Q2=A (SP-11): pure manual maintenance fields stay blank with NO missing notice.
SILENT_BLANK_MANUAL_FIELDS = frozenset({"打托费用RMB", "采购其他费用RMB", "实际付款日期"})

_GENERAL_FIELD_HINTS = (
    "下单日期",
    "order_date",
    "产品",
    "product_short_name",
    "制单日期",
    "shipment_date",
    "报关公司类型",
    "company_type",
)
_IMPORTANT_RISK_HINTS = (
    "冲突",
    "不一致",
    "conflict",
    "供应商",
    "supplier",
    "含税",
    "tax",
    "采购数量",
    "采购金额",
    "出货数量",
    "出货金额",
    "单价",
    "币种",
    "currency",
    "装柜",
    "loading",
    "报关公司抬头",
    "报关抬头",
    "付款",
    "到期",
    "预付",
    "应付",
    "超",
)


def _location(ref: object):
    try:
        value = parse_canonical_source_row_token(str(ref))
    except (ValueError, TypeError):
        return None
    return source_location(value.source_name, sheet=value.worksheet_name, row=value.physical_row)


def _infer_level(issue: dict[str, object]) -> str:
    explicit = issue.get("notice_level")
    if explicit in LEVELS:
        return str(explicit)
    if issue.get("scope") == "field":
        reason = str(issue.get("reason") or "")
        lowered = reason.casefold()
        if any(token in reason or token in lowered for token in _IMPORTANT_RISK_HINTS):
            return "important"
        if any(token in reason or token in lowered for token in _GENERAL_FIELD_HINTS):
            return "general"
        if ("销售订单" in reason or "sales_order_no" in lowered or "销售" in reason or "salesperson" in lowered):
            return "general"
    return "important"


def _safe_category(raw_category: object, scope: object) -> str:
    if isinstance(raw_category, str) and raw_category in CATEGORIES:
        return raw_category
    if scope in {"block", "match", "document", "file"}:
        return "identity"
    return "supplement"


_TITLE_FIELD_MAP = {
    "装柜时间留空": "装柜时间",
    "销售归属待核": "销售",
    "报关抬头待核": "报关公司抬头",
    "报关公司类型留空": "报关公司类型",
    "报关公司类型待核": "报关公司类型",
    "应付到期日留空": "应付到期日",
    "应付到期日无法确定": "应付到期日",
    "付款规则未匹配": "付款条款",
    "采购币种缺失或冲突": "币种1",
    "预付币种缺失或与出货币种不一致": "应付货款",
}


def _safe_kind(raw_kind: object, *, default: str = "uncertain") -> str:
    if isinstance(raw_kind, str) and raw_kind in KINDS:
        return raw_kind
    return default


def build_notices(normalized: dict[str, object], data: dict[str, object]) -> dict[str, object]:
    refs: dict[str, list[str]] = {}
    known_files = {str(doc["source_name"]) for doc in normalized.get("documents", []) if "source_name" in doc}
    for shipment in normalized.get("shipments", []):
        refs[str(shipment["invoice_no"])] = list(shipment.get("source_refs", []))
        for block in shipment.get("blocks", []):
            refs[str(block["block_id"])] = list(block.get("source_refs", []))
    for po in normalized.get("purchase_orders", []):
        refs[str(po["purchase_order_no"])] = list(po.get("source_refs", []))
        refs.setdefault(printed_no(po["purchase_order_no"]), []).extend(
            po.get("source_refs", []) if is_shared(po["purchase_order_no"]) else ())
        for line in po.get("lines", []):
            refs[str(line["line_id"])] = list(line.get("source_refs", []))

    def sources(key: object) -> list[dict[str, object]]:
        text_key = str(key or "")
        values = [text_key] + refs.get(text_key, [])
        for part in text_key.split("|"):
            values.extend(refs.get(part, []))
        result = []
        for value in values:
            loc = _location(value)
            if loc and loc not in result:
                result.append(loc)
        if not result and text_key in known_files:
            result.append(source_location(text_key))
        return result

    items: list[dict[str, object]] = []
    titles_by_ref: dict[str, set[str]] = {}
    for issue in data.get("unresolved", []):
        scope = issue.get("scope")
        ref_key = str(issue.get("source_ref", ""))
        level = _infer_level(issue)
        category = _safe_category(issue.get("notice_category"), scope)
        kind = _safe_kind(issue.get("notice_kind"), default="uncertain")
        title = str(
            issue.get("notice_title")
            or ("货物对应需要核对" if scope in {"block", "match"} else "未决问题：影响待核对")
        )
        field = str(issue.get("field") or _TITLE_FIELD_MAP.get(title, ""))
        titles_by_ref.setdefault(issue.get("row_key") or ref_key, set()).add(title)
        for block_id in issue.get('related_blocks', ()):
            titles_by_ref.setdefault(block_id, set()).add(title)
        action_raw = issue.get("suggested_action") or core._default_unresolved_action(issue, normalized)
        items.append(
            notice(
                level=level,
                category=category,
                kind=kind,
                field=field,
                title=title,
                message=core._user_issue_text(issue.get("reason")),
                action=core._user_issue_text(action_raw),
                sources=[loc for key in issue.get('related_blocks', [ref_key]) for loc in sources(key)],
            )
        )

    # 已逐条说明过没对上原因的发票，不再重复一条笼统的“尚未关联”。
    unformed_invoices = {str(shipment["invoice_no"]) for shipment in normalized.get("shipments", [])
                         if any(titles_by_ref.get(str(block["block_id"]), set()) - {"出货数量按备注拆分"}
                                for block in shipment.get("blocks", []))}
    for entry in data.get("block_dispositions", []):
        if entry.get("disposition") != "not-formed":
            continue
        if entry.get("invoice_no"):
            unformed_invoices.add(str(entry["invoice_no"]))
        if titles_by_ref.get(str(entry.get("block_id"))):
            continue  # 这条明细为什么没对上，前面已具体说明。
        items.append(
            notice(
                level="important",
                category="identity",
                kind="uncertain",
                title="出货明细尚未形成报表行",
                message=core._user_issue_text(entry.get("reason")),
                action=core._user_issue_text(entry.get("suggested_action")),
                sources=sources(entry.get("block_id", "")),
            )
        )

    rows = list(data.get("output_one_rows", []))
    kinds = (data.get("state") or {}).get("rows", {})
    waiting = {key for row in rows for key in [core._row_key(row)]
               if core.row_type(row, kinds.get(key, {}).get("row_type")) == "placeholder"}
    formal_invoices = {str(row.get("发票号")) for row in rows if core._row_key(row) not in waiting}
    # SP-1: PL/Invoice absent when cumulative rows exist -> general notice.
    if rows and not normalized.get("shipments") and not data.get('shipping_status'):
        items.append(
            notice(
                level="general",
                category="supplement",
                kind="info",
                title="当前未提供出货单据原件",
                message="当前未提供 PL／Invoice 出货单据原件，本次仅基于已有累计记录或基础资料生成报表。",
                action="如需新增出货记录，可在“工作”页的“PL／Invoice 出货单据”入口添加文件后重新开始。",
            )
        )

    # Row-level missing field coverage for SP-2..SP-10 (SP-11 manual fields intentionally silent).
    logistics_missing_titles = {
        "未找到物流记录",
        "未提供物流出货记录表",
        "物流信息已失去当前依据",
        "物流出货记录表有多个当前版本",
    }
    waiting_orders: dict[str, list[str]] = {}
    for row in rows:
        if core._row_key(row) in waiting and row.get("采购订单号") not in (None, ""):
            waiting_orders.setdefault(str(row["发票号"]), []).append(str(row["采购订单号"]))
    for invoice, numbers in waiting_orders.items():
        items.append(
            notice(
                level="important",
                category="identity",
                kind="missing",
                field="采购出货数量",
                title="可能的采购订单先留了占位行",
                message=(f"发票“{invoice}”还有货没有对上采购订单明细，先为可能的采购订单 {'、'.join(numbers)} 留了占位行（每张一行）："
                         "采购订单和整票的信息已填，产品、采购出货数量和金额留空，不计入应付货款。"),
                action=("请核对所列采购订单是否属于这张发票；在出货单据对应行旁写明采购单号和数量后重新处理，会在原行补齐。"
                        "也可以先在表里补填留空的格。"),
                sources=sources(invoice),
            )
        )
    global_logistics_blocked = "物流出货记录表有多个当前版本" in titles_by_ref.get("物流出货记录表", set())
    for row in rows:
        invoice = str(row.get("发票号") or "")
        po_no = row.get("采购订单号")
        row_key = core._row_key(row)
        row_label = core._user_row_identity(row_key)
        seen_titles = titles_by_ref.get(row_key, set())
        row_sources = sources(row_key)

        if po_no in (None, ""):
            # SP-2: Invoice placeholder without matched PO -> important.
            if invoice not in unformed_invoices and invoice not in data.get('paused_invoices', ()):
                items.append(
                    notice(
                        level="important",
                        category="identity",
                        kind="missing",
                        field="采购订单号",
                        title="采购订单缺失或尚未关联",
                        message=(f"发票“{invoice}”还有货没有关联到工厂采购订单，另留了一条占位行；已关联的行照常输出。"
                                 if invoice in formal_invoices else
                                 f"发票“{invoice}”尚未关联到工厂采购订单，已保留发票占位行，采购与应付字段留空。"),
                        action=("请在“工作”页的“采购订单 PO”入口补充对应采购订单，或核对单号对应关系后重新开始。"
                                "也可以先在这一行写上采购订单号和其他内容，以后处理会保留。"),
                        sources=sources(invoice),
                    )
                )
            continue
        if row_key in waiting:
            continue  # 上面已按发票统一说明。

        def add_missing(field_name: str, *, level: str, category: str, title: str, impact: str, slot_hint: str) -> None:
            assert field_name not in SILENT_BLANK_MANUAL_FIELDS
            items.append(
                notice(
                    level=level,
                    category=category,
                    kind="missing",
                    field=field_name,
                    title=title,
                    message=f"{row_label}：缺少“{field_name}”，{impact}。",
                    action=slot_hint,
                    sources=row_sources,
                )
            )

        # SP-3a: Supplier name / tax_included missing -> important
        if row.get("供应商名称") in (None, ""):
            add_missing(
                "供应商名称",
                level="important",
                category="identity",
                title="供应商名称缺失",
                impact="影响物流工厂对应、付款条款匹配及应付核对",
                slot_hint="请核对对应采购订单中的供应商信息后，在“工作”页重新处理。",
            )
        if row.get("是否含税") in (None, ""):
            add_missing(
                "是否含税",
                level="important",
                category="supplement",
                title="是否含税缺失",
                impact="影响税费计算及后续报表核对",
                slot_hint="请在对应采购订单中确认含税或未税信息后，在“工作”页重新处理。",
            )

        # SP-3b: Order date / sales order no / product short name missing -> general
        if row.get("下单日期") in (None, ""):
            add_missing(
                "下单日期",
                level="general",
                category="supplement",
                title="下单日期缺失",
                impact="该字段留空，不影响货款与应付计算",
                slot_hint="如需补齐，请在对应采购订单中补充下单日期后在“工作”页重新处理。",
            )
        if row.get("销售订单编号") in (None, "") and "销售订单编号待核" not in seen_titles:
            add_missing(
                "销售订单编号",
                level="general",
                category="identity",
                title="销售订单编号缺失",
                impact="该字段留空，不影响本行采购应付计算",
                slot_hint="如需补齐，请核对采购订单或出货单据中的销售订单编号后在“工作”页重新处理。",
            )
        if row.get("产品") in (None, ""):
            add_missing(
                "产品",
                level="general",
                category="supplement",
                title="产品简称缺失",
                impact="该展示字段留空，不影响货款计算",
                slot_hint="如需补齐，请核对采购订单明细品名描述后在“工作”页重新处理。",
            )

        # SP-4: Order quantity / order amount / currency1 missing -> important
        currency_missing_reported = "采购币种缺失或冲突" in seen_titles
        if row.get("采购数量") in (None, ""):
            add_missing(
                "采购数量",
                level="important",
                category="quantity",
                title="采购数量缺失",
                impact="无法核对整单采购总量",
                slot_hint="请核对对应采购订单的整单数量后，在“工作”页重新处理。",
            )
        if row.get("采购金额") in (None, "") and not currency_missing_reported:
            add_missing(
                "采购金额",
                level="important",
                category="amount",
                title="采购金额缺失",
                impact="无法核对整单采购金额",
                slot_hint="请核对对应采购订单的整单金额及币种后，在“工作”页重新处理。",
            )
        if row.get("币种1") in (None, "") and not currency_missing_reported:
            add_missing(
                "币种1",
                level="important",
                category="amount",
                title="采购币种缺失",
                impact="采购金额与应付货款留空",
                slot_hint="请在对应采购订单中确认币种后，在“工作”页重新处理。",
            )

        # SP-5: Shipped quantity / shipped amount / currency2 missing -> important
        if row.get("采购出货数量") in (None, ""):
            add_missing(
                "采购出货数量",
                level="important",
                category="quantity",
                title="采购出货数量缺失",
                impact="无法计算本票采购出货金额与应付货款",
                slot_hint="请核对出货单据与采购订单明细的出货数量后，在“工作”页重新处理。",
            )
        if row.get("采购出货金额") in (None, "") and not currency_missing_reported:
            add_missing(
                "采购出货金额",
                level="important",
                category="amount",
                title="采购出货金额缺失",
                impact="应付货款留空",
                slot_hint="请核对采购订单明细单价、行金额及币种后，在“工作”页重新处理。",
            )

        # SP-6 / SP-7 / SP-8a / SP-8b / SP-9 / SP-10 row-level fallback when not already explained
        has_row_logistics_notice = bool(seen_titles & logistics_missing_titles) or global_logistics_blocked
        factory_unresolved = "物流工厂对应待核" in seen_titles or "物流记录尚未完成工厂对应" in titles_by_ref.get(invoice, set())
        if not has_row_logistics_notice:
            if row.get("装柜时间") in (None, "") and not factory_unresolved and "装柜时间留空" not in seen_titles:
                add_missing(
                    "装柜时间",
                    level="important",
                    category="supplement",
                    title="装柜时间缺失",
                    impact="依赖实际装柜时间的应付到期日无法计算",
                    slot_hint="请在“工作”页更新物流出货记录表中的实际装柜时间后重新处理。",
                )
            if row.get("销售") in (None, "") and "销售归属待核" not in seen_titles:
                add_missing(
                    "销售",
                    level="general",
                    category="supplement",
                    title="销售缺失",
                    impact="销售归属留空，不影响货款计算",
                    slot_hint="如需补齐，请在物流出货记录表中补充该发票对应的销售后在“工作”页重新处理。",
                )
            if row.get("报关公司抬头") in (None, "") and not factory_unresolved and "报关抬头待核" not in seen_titles:
                add_missing(
                    "报关公司抬头",
                    level="important",
                    category="supplement",
                    title="报关公司抬头缺失",
                    impact="报关主体及下游报表分类留空",
                    slot_hint="请在物流出货记录表中补充该发票对应的报关信息后，在“工作”页重新处理。",
                )
            if (
                row.get("报关公司抬头") not in (None, "")
                and row.get("报关公司类型") in (None, "")
                and not (seen_titles & {"报关公司类型留空", "报关公司类型待核"})
            ):
                add_missing(
                    "报关公司类型",
                    level="general",
                    category="supplement",
                    title="报关公司类型留空",
                    impact="下游分类留空，不影响采购应付计算",
                    slot_hint="请在报关公司抬头与类型对应表中补充对应条目或兜底规则后，在“工作”页重新处理。",
                )

        payment_explained = bool(
            seen_titles & {"付款规则未匹配", "应付到期日无法确定", "应付到期日留空"}
        ) or has_row_logistics_notice or factory_unresolved
        if (row.get("付款条款") in (None, "") or row.get("应付到期日") in (None, "")) and not payment_explained:
            missing_pay_label = "付款条款" if row.get("付款条款") in (None, "") else "应付到期日"
            add_missing(
                missing_pay_label,
                level="important",
                category="supplement",
                title="付款条款或应付到期日缺失",
                impact="无法确定本行应付到期日",
                slot_hint="请核对付款条款和应付到期日计算对应表及实际装柜时间后，在“工作”页重新处理。",
            )

    for document in normalized.get("documents", []):
        for observation in document.get("issues", []):
            items.append(
                notice(
                    level="important" if document.get("role") == "unrecognized" else "explanation",
                    category="identity" if document.get("role") == "unrecognized" else "recognition",
                    kind="info",
                    title="来源识别说明",
                    message=core._user_issue_text(observation),
                    sources=[source_location(str(document["source_name"]))],
                )
            )
    return report(items, overview="结果已生成；请先核对重要提示，再查看一般提示与识别说明。")
