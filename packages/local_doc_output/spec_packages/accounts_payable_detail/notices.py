"""应付事项明细、最终行号与页面汇总，共用同一份记录。"""
from __future__ import annotations

import json
import re
from collections import OrderedDict
from datetime import datetime
from zoneinfo import ZoneInfo

from openpyxl.cell.cell import MergedCell
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from local_doc_output.phase_b.user_notices import notice, report
from .business import FIELDS, HEADERS, fee, norm, text, currency
from .workbook import mark_cell

DETAIL_HEADERS = (
    "序号", "批次", "级别", "事项", "表内行号", "涉及列", "说明", "建议操作",
    "来源邮件", "原文位置与摘录", "定位信息", "处理情况",
)
FIELD_LABELS = dict(zip(FIELDS, HEADERS))
_FIELD_KEY = re.compile(r"(?<![A-Za-z0-9_])(" + "|".join(FIELDS) + r")(?![A-Za-z0-9_])")


_USER_PHRASES = (
    ("字段映射未完成，无法充分查重；已保留原表及可直接核对的唯一标准列，请重新执行布局识别或对照原表核对",
     "历史表部分列未能自动对应，已保留原表内容及可直接识别的标准列，自动查重可能不完整。"),
    ("字段映射未完成，无法充分查重", "历史表部分列未能自动对应，自动查重可能不完整"),
    ("公式无原始缓存，仅保留公式", " 的公式未保存计算结果，已原样保留公式"),
    ("含外币文字线索但未能从原表回读确认外币，已按默认 CNY 处理，请核对。",
     "含外币字样但未能自动确认币别，暂按 CNY 导入，请对照原表核对。"),
)


def _finance_message(message):
    rendered = _FIELD_KEY.sub(lambda match: FIELD_LABELS[match[1]], text(message))
    for technical, plain in _USER_PHRASES:
        rendered = rendered.replace(technical, plain)
    return rendered


ROLE_LABELS = {"supplier": "工厂", "sales_order": "销售订单号", "payment_header": "付款抬头"}
# 用户 2026-11-22 列出的惯用付款抬头；只用于提示陌生抬头，不改写取值。
KNOWN_PAYMENT_HEADERS = frozenset({"主体甲", "主体乙", "主体丙", "主体丁", "私账", "香港账户", "香港USD"})
LEVEL_ORDER = {"important": 0, "general": 1, "explanation": 2}
LEVEL_LABELS = {"important": "重要", "general": "一般", "explanation": "说明"}
CRITICAL_FIELDS = frozenset({"amount", "currency", "account", "payee", "bank", "branch"})
EMPTY_FIELDS = frozenset({"amount", "currency", "account", "payee"})
DISPOSITION_LABELS = {
    "request": "新增请款", "uncertain": "请款关联待核对", "no_new_request": "无新增请款",
    "skipped": "已处理而跳过", "failed": "邮件未完成", "history": "历史表导入",
    "review_only": "已保存邮件补复核", "review_pending": "复核未完成",
}


def _rows(item):
    # 补复核结果只按邮件与复核序定位；其中的行号不能映射到用户已编辑的正式表。
    if item.get("review_only"):
        return []
    values = item.get("_excel_rows", ())
    if not values and item.get("_excel_row"):
        values = (item["_excel_row"],)
    return list(dict.fromkeys(v for v in values if type(v) is int and v > 0))


def row_text(numbers):
    """行号连续三行以上写成区间（10～18），避免历史表几百个行号铺满一格。"""
    numbers = sorted(dict.fromkeys(numbers))
    parts, start = [], 0
    for i in range(1, len(numbers) + 1):
        if i == len(numbers) or numbers[i] != numbers[i - 1] + 1:
            run = numbers[start:i]
            parts.append(f"{run[0]}～{run[-1]}" if len(run) >= 3 else "、".join(str(x) for x in run))
            start = i
    return "、".join(parts)


def row_label(numbers):
    if not numbers:
        return ""
    return "表内第" + row_text(numbers) + "行"


def _excerpt(value):
    """仅展示原件位置与原文，保留多条依据各自的对应关系。"""
    if isinstance(value, str) and value.lstrip().startswith(("{", "[")):
        try:
            value = json.loads(value)
        except ValueError:
            return text(value)
    if isinstance(value, list):
        return "；".join(filter(None, map(_excerpt, value)))
    if isinstance(value, dict):
        return "｜".join(filter(None, (_excerpt(value.get(key)) for key in ("source", "location", "quote"))))
    return text(value)


def _record(*, title, message, level="general", fields=(), item=None,
            action="请对照原件核对，必要时在正式表中人工补充。", source="", quote="",
            location="", category="recognition", kind="uncertain"):
    item = item or {}
    row = item.get("row", {})
    source = text(source or item.get("source_name"))
    locator = "｜".join(x for x in (text(row.get("payee")),
        (text(row.get("amount")) + " " + text(row.get("currency"))).strip()) if x)
    if item.get("review_only"):
        review_locator = f"{source}｜复核第{item['review_index']}条"
        locator = "｜".join(value for value in (review_locator, locator) if value)
        message = "本次补复核记录：" + text(message)
        action = (f"请按“{review_locator}”对照原件，在正式表中人工定位和核对；"
                  "本次未追加或覆盖正式行。" + text(action))
    return {
        "level": level if level in LEVEL_ORDER else "general", "title": title,
        "fields": list(dict.fromkeys(fields)), "message": text(message), "action": text(action),
        "entry_id": "" if item.get("review_only") else item.get("id", ""), "row_numbers": _rows(item),
        "source": source,
        "email_subject": text(row.get("email_subject") or item.get("email_subject")),
        "quote": _excerpt(quote), "location": _excerpt(location),
        "locator": locator, "review_only": bool(item.get("review_only")),
        "review_index": item.get("review_index"),
        "is_history": bool(item.get("is_history")), "category": category, "kind": kind,
    }


def _attachment_header(row):
    """模型在付款抬头依据中报告的附件付款方；裁决依据优先。"""
    evidence = row.get("_evidence") or {}
    for key in ("resolution_payment_header", "field_payment_header"):
        try:
            proof = json.loads(evidence.get(key) or "{}")
        except (TypeError, ValueError):
            continue
        differs = proof.get("differs") if isinstance(proof, dict) else None
        if isinstance(differs, dict) and text(differs.get("value")):
            return differs
    return None


def build_records(entries, source):
    """只消费已确定的字段与状态，不从过程说明中推断业务风险。"""
    records = []
    pending_statuses = {"review_pending", "failed"}
    pending_codes = {"stage_incomplete", "request_without_rows"}
    pending_by_source = {text(value.get("source_name")): value
        for value in source.get("dispositions", ()) if value.get("disposition") in pending_statuses
        and text(value.get("source_name"))}
    diagnosed_pending = {text(value.get("source_name"))
        for value in source.get("pipeline_warnings", ()) if isinstance(value, dict)
        and value.get("code") in pending_codes and text(value.get("stage"))
        and text(value.get("source_name"))}
    for err in source.get("attachment_errors", ()):
        records.append(_record(title="邮件附件部分内容未能读取", level="important",
            message=err.get("reason", ""), source=err.get("source_name", ""),
            location="邮件附件", action="请打开对应原邮件核对未读附件，在正式表中补齐受影响信息。"))
    for disp in source.get("dispositions", ()):
        status = disp.get("disposition")
        if status in pending_statuses and text(disp.get("source_name")) in diagnosed_pending:
            # 通用状态并入同一邮件的具体未完成阶段；不同邮件、阶段仍各有事项。
            continue
        if status in {"skipped", "no_new_request", "failed", "review_only", "review_pending", "uncertain"}:
            reasons = {
                "skipped": "相同邮件或历史文件已处理，未再次追加。",
                "no_new_request": "这封邮件没有新的付款要求。",
                "failed": "本封未取得可用结果，未登记为已处理；重新执行可补本封。",
                "review_only": "该邮件以前已保存，本次只补复核并输出核对结果，未追加或覆盖原行。",
                "review_pending": "已保留可用结果，复核尚未完成；重新执行只补未完成步骤。",
                "uncertain": "本封邮件的请款对应关系仍需确认，请对照原邮件核对本次列出的条目后选择。",
            }
            records.append(_record(title=DISPOSITION_LABELS[status],
                level="important" if status in {"failed", "review_pending", "uncertain"} else "general",
                message=disp.get("reason") or reasons[status], source=disp.get("source_name", ""),
                item={"email_subject": disp.get("email_subject", "")},
                action=("请重新运行一次，系统会自动续跑未完成部分。" if status in {"failed", "review_pending"}
                        else "如果这笔款还没有记到应付明细表，请导入当时的请款邮件；已经在表里的，请更新“付款情况”。"
                        if status == "no_new_request"
                        else "无需操作；如需重新识别该文件，请在“工作区管理 → 在新位置全新开始”新建工作区后导入。"
                        if status == "skipped"
                        else "请打开对应原邮件核对，必要时在正式表中人工处理。")))
    for hist in source.get("history_missing", ()):
        missing = hist.get("missing_headers", ())
        if missing:
            records.append(_record(title="历史表部分列未对应",
                message="原历史表缺少或未能自动对应以下列：" + "、".join(missing) + "；已按新版表头补齐列位，未对应列留空（币别按规则补填）。",
                source=hist.get("source_name", ""), fields=missing, location="原历史表首表表头",
                action="不影响本次付款；如需补充这些列的历史数据，可在正式表中人工填写。",
                item={"is_history": True}))
    # 这些来自有明确结构的程序诊断；自由文字 issues 留在处理说明。
    for family in ("pipeline_warnings", "map_warnings"):
        for warning in source.get(family, ()):
            if isinstance(warning, str):
                warning = {"message": warning}
            message = _finance_message(warning.get("message") or warning.get("reason", ""))
            pending = (pending_by_source.get(text(warning.get("source_name")))
                if family == "pipeline_warnings" and warning.get("code") in pending_codes
                and text(warning.get("stage")) else None)
            if pending is not None:
                reason = text(pending.get("reason"))
                if reason and reason not in message:
                    message += "；" + reason
                if pending["disposition"] == "failed" and "未登记为已处理" not in message:
                    message += "本封未取得可入表结果，未登记为已处理。"
                if "只补未完成" not in message:
                    message += "重新执行时只补未完成步骤。"
                action = "请重新运行一次，自动补全未完成部分；已完成部分不重做。" + text(warning.get("action"))
            is_history = warning.get("is_history") if "is_history" in warning else (
                family == "map_warnings"
                and warning.get("title") not in {"人工公式或合并格需核对更正", "已按更正邮件更新原明细"}
            )
            level = warning.get("level", "important" if family == "pipeline_warnings" else "general")
            if pending is None:
                action = warning.get("action") or (
                    "不影响本次付款；如需按单行核对或查重，请在原历史表核实后补充。"
                    if is_history and level == "general"
                    else "请对照原始邮件或历史表核对，必要时在正式表中人工修改或补充。"
                )
            default_title = (
                "请款识别待核对" if family == "pipeline_warnings"
                else "历史表合并金额说明" if "合并金额" in message
                else "历史表导入说明"
            )
            rec = _record(title=warning.get("title") or default_title,
                message=message,
                level=level,
                fields=warning.get("fields", ()), source=warning.get("source_name", ""),
                action=action, kind=warning.get("kind", "uncertain"),
                location=warning.get("location", ""), quote=warning.get("quote", ""),
                item={"is_history": bool(is_history)})
            for key in ("code", "stage", "timeout", "error_type"):
                if key in warning:
                    rec[key] = warning[key]
            if pending is not None:
                rec["disposition"] = pending["disposition"]
                rec["email_subject"] = text(pending.get("email_subject"))
            records.append(rec)

    requesters_missing = []
    checked_items = list(entries)
    for review_number, review in enumerate(source.get("review_results", ()), 1):
        result = review.get("result", {})
        for index, row in enumerate(result.get("rows", ()), 1):
            checked_items.append({"id": f"review:{review_number}:{index}", "row": row,
                "source_name": review.get("source_name", ""), "email_subject": result.get("email_subject", ""),
                "review_only": True, "review_index": index})
    for item in checked_items:
        row = item["row"]
        history = bool(item.get("is_history"))
        if item.get("_unlocated_correction"):
            records.append(_record(item=item, title="更正邮件未找到唯一原记录", level="important",
                message=item["_unlocated_correction"], action="请按上述三种情况确认是否勾选。"))
        if item.get("_history_not_selected"):
            records.append(_record(item=item, title="更正行已新增", message="原历史行未选入表，已直接新增本封更正行。"))
        field_issues = row.get("_field_issues", ())
        if history and item.get("level") == "yellow":
            # 用户 2026-11-24：历史表行与行之间的疑似重复不影响本次付款，降为一般，按历史文件汇总为一条。
            records.append(_record(item=item, title="历史表内疑似重复", level="general",
                category="identity", kind="uncertain",
                message="历史表中这些记录与其他历史记录有相同凭证等关联，可能是旧的重复或更正；不影响本批请款。",
                action="不必在本次处理；需要清理历史账时，可按所列行号核对原件。"))
        elif item.get("level") in {"red", "yellow"} and item.get("matches"):
            red = item["level"] == "red"
            records.append(_record(item=item, title="重复请款" if red else "疑似重复或关联待核对",
                level="important", category="identity", kind="conflict" if red else "uncertain",
                message="；".join(text(m.get("matched")) + "：" + text(m.get("reason")) for m in item.get("matches", ())),
                action="请选择要输出的条目。请先核对原件和已对应的记录，确认重复的条目可以取消勾选。"))
        # 组只决定选择粒度；组内非首条记录的缺失仍必须提示。
        compared = item.get("group_rows") or [row]
        amount_conflicts = [value for value in compared if "amount" in value.get("_conflicting_fields", ())]
        missing_amount = [value for value in compared if "amount" not in value.get("_conflicting_fields", ())
                          and (not text(value.get("amount")) or value.get("_amount_issue"))]
        missing_currency = [value for value in compared if not currency(value.get("currency")) or "currency" in value.get("_comparison_unknown", ())]
        def affected_item(affected):
            if item.get("review_only"):
                return item
            numbers = [value.get("_excel_row") for value in affected if type(value.get("_excel_row")) is int]
            return {**item, "_excel_rows": numbers or _rows(item)}
        if amount_conflicts:
            records.append(_record(item=affected_item(amount_conflicts), title="转账金额存在冲突待核对",
                level="important", fields=("amount",), category="amount", kind="conflict",
                message="；".join(dict.fromkeys(value.get("_amount_issue") or "转账金额存在冲突待核对，金额留空"
                                               for value in amount_conflicts)),
                action="请对照原文金额和明细逐项核实，确认后再填写转账金额。"))
        if missing_amount:
            # 历史表的缺项是旧数据状况，不是本批要付的款：按 AP-6 一般提示，同一历史文件汇总为一条。
            records.append(_record(item=affected_item(missing_amount), title="转账金额缺失或明细合计待核对",
                level="general" if history else "important",
                fields=("amount",), category="amount", kind="total_difference" if any(value.get("_amount_issue") for value in missing_amount) else "missing",
                message="；".join(dict.fromkeys(text(value.get("_amount_issue")) for value in missing_amount if value.get("_amount_issue"))) or (
                    "历史表中这些记录的金额为空或未拆到单行；原表金额、合并格和公式均已保留，自动查重时这些行的金额按未知处理，不当作 0。"
                    if history else "原件未能唯一确定转账金额，金额留空待核对。"),
                action="不必逐行补填；需要更准确查重时，可在正式表补上这些记录的金额。" if history
                    else "请对照原件核对，必要时在正式表中人工补充。"))
        conflict = row.get("_currency_conflict")
        if conflict:
            records.append(_record(item=item, title="币别与原文存在冲突", level="important",
                fields=("currency",), category="amount", kind="conflict",
                message=f"识别币别 {conflict['value']} 与所引原文币别 {conflict['codes']} 不符，币别留空待核对。",
                location=conflict["source"], quote=conflict["quote"],
                action="请核对原件中本笔实际结算币别，确认后再填写。"))
        elif missing_currency:
            records.append(_record(item=affected_item(missing_currency), title="币别缺失或存在冲突",
                level="general" if history else "important",
                fields=("currency",), category="amount", kind="missing",
                message="历史表中这些记录没有可用的币别（原表没有币别列或该格为空）；原值保留，查重时币别按未知处理，不能保证没有重复。" if history
                    else "本笔结算币别缺少明确依据，保持空白，不按其他行或符号默认填充。",
                action="不必逐行补填；需要更准确查重时，可在正式表补上这些记录的币别。" if history
                    else "请对照原件核对，必要时在正式表中人工补充。"))
        if history:
            incomplete = [value for value in compared if not text(value.get("fee_type"))
                          or not any(text(value.get(field)) for field in ("po", "sales_order", "invoice", "_business_voucher"))
                          or not any(text(value.get(field)) for field in ("payee", "supplier"))]
            if incomplete:
                records.append(_record(item=affected_item(incomplete), title="历史查重依据不足", level="general",
                    message="这些记录的实际费用类型、业务凭证或收款方/供应商依据不完整，不能保证已充分查重；历史原值未改写。"))
        conflicts = [k for k in row.get("_conflicting_fields", ()) if k not in ("amount", "currency")]
        if row.get("_account_status") == "conflict":
            conflicts.append("account")
        if conflicts:
            records.append(_record(item=item, title="收款账户或开户信息存在冲突", level="important",
                fields=conflicts, category="identity", kind="conflict",
                message="原件收款信息存在冲突或没有适用账户；请核实本次实际收款对象。"))
        elif not history:
            others = row.get('_other_accounts', ())
            if others:
                choices = '；'.join(' '.join(filter(None, (a['payee'], a['account'], a['bank'] + a['branch'])))
                                   for a in others)
                records.append(_record(item=item, title='收款账户有多个可选', level='important',
                    fields=('account', 'payee', 'bank', 'branch'), category='identity', kind='uncertain',
                    message=f'原件列有 {len(others)+1} 个收款账户，没有指明用哪个，已按第一个填写。其他账户：{choices}。',
                    action='如要改用，请直接修改本行的收款账户、户名、银行和支行。'))
            saved = item.get("saved_values", row)
            missing = [f for f in ("account", "payee", "bank", "branch") if not text(saved.get(f))]
            if missing:
                records.append(_record(item=item, title="收款账户或银行信息缺失", level="important",
                    fields=missing, category="identity", kind="missing",
                    message="缺少" + "、".join(FIELD_LABELS[f] for f in missing) + "；对应格保持空白，打款前须核实。"))
        if not history:
            missing = [f for f in ("payment_header", "fee_type") if not text(row.get(f))]
            if missing:
                records.append(_record(item=item, title="付款抬头或费用类型缺失", level="important",
                    fields=missing, category="identity", kind="missing",
                    message=("付款抬头存在未决分歧，" if row.get("_header_unresolved") else "")
                            + "缺少" + "、".join(FIELD_LABELS[f] for f in missing) + "，须核实付款主体与费用归属。"))
            if not text(row.get("supplier")) and (fee(row.get("fee_type")) in {"货款", "打托费"} or any(w in text(row.get("fee_type")) for w in ("模具", "开版"))):
                records.append(_record(item=item, title="采购类请款缺少工厂", fields=("supplier",), level="important",
                    category="identity", kind="missing", message="本笔采购类费用未能确认工厂，保留空白供核对。"))
            if all(not text(row.get(f)) for f in ("sales_order", "invoice", "po")):
                records.append(_record(item=item, title="本方单号全部为空", fields=("sales_order", "invoice", "po"),
                    category="identity", kind="missing", message="未取得本方销售订单号、INVOICE号或PO号；不使用外方单号代填。"))
            missing = [f for f in ("requested_at", "email_subject", "source_mailbox") if not text(row.get(f))]
            if missing:
                records.append(_record(item=item, title="请款时间或邮件信息缺失", fields=missing,
                    kind="missing", message="缺少" + "、".join(FIELD_LABELS[f] for f in missing) + "，保留空白。"))
            if not text(row.get("requester")):
                requesters_missing.append(item)
        # 模型显式报告的角色疑点独立于摘录能否回读；不从自由说明猜角色。
        for issue in field_issues:
            fields = issue["fields"]
            message = _finance_message(issue["reason"])
            labels = "、".join(ROLE_LABELS.get(field, FIELD_LABELS.get(field, field)) for field in fields)
            columns = "、".join(FIELD_LABELS[field] for field in fields)
            # 分级表 AP-9～AP-12：付款金额、币别、收款资料、付款主体、费用类型为重要；单号、付款时间等为一般。
            important = bool(set(fields) & {"payment_header", "amount", "currency", "account", "payee", "bank", "branch", "fee_type"}) or (
                "supplier" in fields and (fee(row.get("fee_type")) in {"货款", "打托费"} or any(w in text(row.get("fee_type")) for w in ("模具", "开版"))))
            records.append(_record(item=item, title=labels + "待核对", level="important" if important else "general",
                fields=fields, category="identity", kind="uncertain",
                message=message, location=issue.get("source", ""), quote=issue.get("quote", ""),
                action=f"请打开来源邮件核对本笔的{labels}，在正式表“{columns}”列补填或更正。"))
            if fields in (["payee"], ["account"]):
                records[-1]["_payment_identity"] = (text(row.get("payee")), text(row.get("account")))
        disagreement = row.get("_order_disagreement")
        if isinstance(disagreement, dict) and text(row.get("sales_order")) == text(disagreement.get("value")):
            first, second = (list(disagreement.get("readings") or ()) + ["", ""])[:2]
            records.append(_record(item=item, title="销售订单号两次识别不一致", fields=("sales_order",),
                category="identity", kind="uncertain",
                message=(f"程序认了两次，一次是“{text(first) or '空'}”，另一次是“{text(second) or '空'}”，"
                         f"表里填的是“{text(row.get('sales_order'))}”。"),
                location=text(disagreement.get("source")), quote=text(disagreement.get("quote")),
                action="请打开来源邮件核对订单号，填错了就在正式表“" + FIELD_LABELS["sales_order"] + "”列更正。"))
        header = text(row.get("payment_header"))
        if header and not history:
            key = (text(item.get("source_name")), text(row.get("email_subject")), header)
            if header not in KNOWN_PAYMENT_HEADERS:
                records.append(_record(item=item, title="付款抬头不在常用名单", level="important",
                    fields=("payment_header",), category="identity", kind="uncertain",
                    message=f"付款抬头“{header}”不在常用名单里，可能是新的付款方，也可能是邮件笔误。",
                    action="请核对邮件标题里的付款方，有误时在正式表“" + FIELD_LABELS["payment_header"] + "”列更正。"))
            differs = _attachment_header(row)
            if differs:
                records.append(_record(item=item, title="付款抬头与附件不一致", level="important",
                    fields=("payment_header",), category="identity", kind="conflict",
                    message=(f"邮件标题或正文写的付款方是“{header}”，附件写的是“"
                             f"{text(differs.get('value'))}”，表里按标题或正文填写。"),
                    location=text(differs.get("source")), quote=text(differs.get("quote")),
                    action="请确认这笔由谁付款，有误时在正式表“" + FIELD_LABELS["payment_header"] + "”列更正。"))
        for warning in row.get("_source_warnings", ()):
            fields = warning.get("fields", ())
            rec = _record(item=item, title="关键付款字段疑似原文笔误" if set(fields) & CRITICAL_FIELDS else "疑似原文笔误",
                level="important" if set(fields) & CRITICAL_FIELDS else "general", fields=fields,
                message=_finance_message(warning.get("reason", "")), location=warning.get("source", ""), quote=warning.get("quote", ""),
                action="保留原字；请核实原始资料，取得更正依据后再修改。")
            rec["source_typo"] = True
            records.append(rec)
        for warning in row.get("_evidence_warnings", ()):
            fields = warning.get("fields") or [warning.get("field", "")]
            fields = [f for f in fields if f]
            records.append(_record(item=item, title="图片或原件依据待核对",
                level="important" if set(fields) & (CRITICAL_FIELDS | {"payment_header"}) else "general", fields=fields,
                message=warning.get("reason") or "该项来自图片或未在正文文字中直接匹配到原字，已保留识别结果，请对照原件或图片确认。",
                location=warning.get("source", ""), quote=warning.get("quote", ""),
                action="请对照原件或图片核实该字段；不要将本条视为字段已经核验通过。"))

    for missing, has_file, field, title, action in (
        (requesters_missing, source.get("has_requester_file", True), "requester", "请款人邮箱", "可在“项目与材料 → 请款人邮箱基础档”补充该邮箱与姓名对应关系，或在正式表中人工填写。"),
    ):
        if not missing:
            continue
        # 补复核逐条保留来源和复核序，不能与正式行或其他复核记录按对象合并。
        for item in (value for value in missing if value.get("review_only")):
            records.append(_record(item=item, title=title + ("未匹配" if has_file else "基础档未提供"),
                fields=(field,), kind="missing", category="supplement",
                message=("未能从基础档唯一取得" if has_file else "本批未提供") + title + "，本次复核记录中该字段为空。",
                action=action))
        missing = [value for value in missing if not value.get("review_only")]
        if not missing:
            continue
        if not has_file:
            records.append(_record(title=title + "基础档未提供", fields=(field,), kind="missing", category="supplement",
                message="本批未提供" + title + "基础档，对应新增字段留空。", action=action))
            continue
        groups = OrderedDict()
        for item in missing:
            row = item["row"]
            who = text(row.get("source_mailbox"))
            # 未识别对象不合并成一个虚构的“共同收款人”。
            key = norm(who) if who else item["id"]
            groups.setdefault(key, [who, []])[1].append(item)
        for who, group in groups.values():
            rec = _record(title=title + "未匹配", fields=(field,), kind="missing", category="supplement",
                message=(who or "对象未确定") + "未能在基础档中唯一匹配；" + row_label(sorted({r for x in group for r in _rows(x)})),
                action=action, source="；".join(dict.fromkeys(text(x.get("source_name")) for x in group)))
            # 去重的对象事项属于跨行事项；保留行号供跳转及数量核对。
            rec["row_numbers"] = sorted({r for x in group for r in _rows(x)})
            rec["email_subject"] = "；".join(dict.fromkeys(text(x["row"].get("email_subject")) for x in group if text(x["row"].get("email_subject"))))
            rec["locator"] = who
            rec["entry_ids"] = [x["id"] for x in group]
            records.append(rec)
    # 同级内本批邮件的提示排在历史表提示前面（S2：本批重要提示曾排到第986条）。
    return sorted(_merge_same_mail(records), key=lambda x: (LEVEL_ORDER[x["level"]], bool(x["is_history"])))


def _merge_same_mail(records):
    """同一封邮件里事项、说明和原文都相同的逐行提示只留一条，行号合并（M069、M072 每行重复）。"""
    merged, seen = [], {}
    for record in records:
        key = None
        payment = record.pop("_payment_identity", None)
        if record["entry_id"] and record["row_numbers"] and not record["review_only"]:
            # 历史表各行邮件标题不同，按历史文件汇总。
            subject = "" if record["is_history"] else record["email_subject"]
            message = record["message"]
            # 同一原件位置、同一收款疑点，仅附加说明不同。差异文字仍保留。
            if payment and all(payment) and not record["is_history"] and record["quote"] and record["location"]:
                message = (payment, re.split("[，；]", message, maxsplit=1)[0])
            key = (record["is_history"], record["source"], subject, record["level"], record["title"],
                   tuple(record["fields"]), message, record["action"], record["location"], record["quote"])
        first = seen.get(key) if key else None
        if first is None:
            if key:
                seen[key] = record
            merged.append(record)
            continue
        if first["message"] != record["message"]:
            details = re.split("[，；]", first["message"] + "；" + record["message"])
            first["message"] = "；".join(dict.fromkeys(filter(None, details)))
        first["row_numbers"] = list(dict.fromkeys(first["row_numbers"] + record["row_numbers"]))
        first["entry_ids"] = list(dict.fromkeys(first.get("entry_ids", [first["entry_id"]]) + [record["entry_id"]]))
        first["locator"] = ""  # 合并后单行的收款方金额不再代表整条。
        if first["email_subject"] != record["email_subject"]:
            first["email_subject"] = ""  # 改显示来源文件名。
    return merged


def format_record_detail(record):
    """完整说明与Excel使用同一事项，保留级别、定位、依据和操作路径。"""
    heading = [f"提示明细第{record['detail_number']}条", LEVEL_LABELS[record["level"]], record["title"]]
    heading.extend(value for value in (row_label(record["row_numbers"]), record.get("locator")) if value)
    lines = ["｜".join(heading), "  说明：" + record["message"]]
    if record["fields"]:
        lines.append("  涉及列：" + "、".join(FIELD_LABELS.get(field, field) for field in record["fields"]))
    source = "｜".join(dict.fromkeys(value for value in (record.get("source"), record.get("email_subject")) if value))
    if source:
        lines.append("  来源邮件：" + source)
    if record.get("location") or record.get("quote"):
        lines.append("  原文：" + "｜".join(value for value in (record.get("location"), record.get("quote")) if value))
    lines.append("  建议操作：" + record["action"])
    return "\n".join(lines)


def _last_data_row(sheet):
    last = 1
    for row in sheet:
        if any(cell.value is not None for cell in row):
            last = row[0].row
    return last


def _unique_sheet_name(book):
    name, number = "提示明细", 2
    while name in book.sheetnames:
        name = f"提示明细({number})"
        number += 1
    return name


def _internal_link(sheet_name, coordinate):
    return "#'" + sheet_name.replace("'", "''") + "'!" + coordinate


def _append_comment(cell, message):
    previous = cell.comment.text if cell.comment else ""
    if message not in previous:
        cell.comment = Comment((previous + "\n\n" + message).strip(), "应付明细")


def render_notices(book, sheet, columns, records, *, owned_sheet=None, batch=None):
    """累计写辅助表。返回实际记录（含同名保护提示），供页面使用。"""
    records = list(records)
    details = book[owned_sheet] if owned_sheet and owned_sheet in book.sheetnames else None
    valid = (details is not None and details is not sheet
        and tuple(details.cell(1, col).value for col in range(1, len(DETAIL_HEADERS) + 1)) == DETAIL_HEADERS
        and not any(rng.min_col <= len(DETAIL_HEADERS) for rng in details.merged_cells.ranges))
    if not valid:
        name = _unique_sheet_name(book)
        old = details.title if details is not None else ("提示明细" if "提示明细" in book.sheetnames else "")
        details = book.create_sheet(name)
        details.append(DETAIL_HEADERS)
        for cell in details[1]:
            cell.fill = PatternFill("solid", fgColor="17365D")
            cell.font = Font(name="微软雅黑", size=10, color="FFFFFF", bold=True)
            cell.alignment = Alignment(wrap_text=True, vertical="center")
        for i, width in enumerate((8, 22, 10, 32, 20, 24, 65, 55, 50, 65, 42, 30), 1):
            details.column_dimensions[get_column_letter(i)].width = width
        details.row_dimensions[1].height = 28
        if old:
            records.append(_record(title="提示明细使用新表", message=f"原有《{old}》按用户内容保留；本批提示写入《{name}》。",
                action=f"请查看《{name}》；以前的处理情况仍保留在原表中。"))
    records.sort(key=lambda x: (LEVEL_ORDER.get(x["level"], 1), bool(x.get("is_history"))))
    batch = batch or datetime.now(ZoneInfo("Asia/Taipei")).isoformat(timespec="seconds")
    start_row = _last_data_row(details) + 1
    old_numbers = [details.cell(i, 1).value for i in range(2, start_row)]
    sequence = max((x for x in old_numbers if type(x) is int), default=0)
    first_by_main_row = {}
    for offset, record in enumerate(records):
        position, number = start_row + offset, sequence + offset + 1
        row_numbers = record["row_numbers"]
        values = (number, batch, LEVEL_LABELS[record["level"]], record["title"],
            row_text(row_numbers) or None,
            "、".join(FIELD_LABELS.get(f, f) for f in record["fields"]), record["message"],
            record["action"], record["email_subject"] or record["source"],
            "\n".join(s for s in (record["location"], record["quote"]) if s), record["locator"], None)
        for col, value in enumerate(values, 1):
            cell = details.cell(position, col, value)
            if isinstance(value, str):
                cell.data_type = "s"
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.font = Font(name="微软雅黑", size=10, color="202C39")
            if record["level"] == "important":
                cell.fill = PatternFill("solid", fgColor="FCE4D6")
        if row_numbers:
            details.cell(position, 5).hyperlink = _internal_link(sheet.title, f"A{row_numbers[0]}")
        record["detail_number"] = number
        record["detail_row"] = position
        if record["is_history"]:
            continue
        for rownum in row_numbers:
            first_by_main_row.setdefault(rownum, position)
            for field in record["fields"]:
                if field not in columns:
                    continue
                cell = sheet.cell(rownum, columns[field])
                if isinstance(cell, MergedCell):
                    continue
                is_empty = not text(cell.value)
                note = ("待补：" if is_empty and field in EMPTY_FIELDS else "待核对：") + record["title"] + "\n" + record["message"]
                note += f"\n见《{details.title}》提示明细第 {number} 条。"
                _append_comment(cell, note)
                if is_empty and field in EMPTY_FIELDS:
                    mark_cell(cell, 'yellow')
                if record.get("source_typo"):
                    mark_cell(cell, 'red')
    for rownum, position in first_by_main_row.items():
        if "email_subject" not in columns:
            continue
        cell = sheet.cell(rownum, columns["email_subject"])
        if not isinstance(cell, MergedCell) and text(cell.value):
            cell.hyperlink = _internal_link(details.title, f"A{position}")
    details.freeze_panes = "A2"
    details.auto_filter.ref = f"A1:L{max(1, start_row + len(records) - 1)}"
    return {"sheet_name": details.title, "first_detail_row": start_row,
        "last_detail_row": start_row + len(records) - 1, "count": len(records), "records": records}


def summary_report(records, actual_sheet_name, overview=""):
    """计数按事项数，主表行数另列，避免同一行多事项被吞掉。"""
    groups = OrderedDict()
    for record in sorted(records, key=lambda r: (LEVEL_ORDER.get(r["level"], 1), bool(r.get("is_history")))):
        groups.setdefault((record["level"], record["title"]), []).append(record)
    items = []
    for (level, title), group in groups.items():
        rows = sorted({r for record in group for r in record["row_numbers"]})
        shown = "、".join(str(x) for x in rows[:10])
        where = ("；表内第" + shown + "行" + (f"等 {len(rows)} 行" if len(rows) > 10 else "")) if rows else "；整批或整封事项"
        item = notice(level=level, category=group[0].get("category", "recognition"), kind="info", title=title,
            message=f"{len(group)} 条事项" + where,
            action=f"逐条说明见工作簿《{actual_sheet_name}》。",
            group_key="ap-summary:" + level + ":" + title)
        item["count"] = len(group)
        item["row_numbers"] = rows
        items.append(item)
    guide = f"逐条说明见应付明细表工作簿的《{actual_sheet_name}》表，可按级别筛选、点击行号跳转。"
    result = report(items, overview=(overview + "\n" + guide).strip())
    result["detail_count"] = len(records)
    return result
