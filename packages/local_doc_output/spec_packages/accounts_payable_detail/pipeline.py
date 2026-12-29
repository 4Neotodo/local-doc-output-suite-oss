"""应付单封邮件的有界阶段执行与可恢复检查点。"""
from __future__ import annotations

import copy
from concurrent.futures import ThreadPoolExecutor
from dataclasses import replace
from decimal import Decimal, InvalidOperation
from functools import partial
from uuid import uuid4

from local_doc_output.ai_structuring import StructuredResultError, safe_failure_diagnostic, structure_business_input
from local_doc_output.extraction.reask import is_cancel, is_timeout
from local_doc_output.phase_b.errors import request_diagnostic_context

from .business import fee, text
from .field_review import PayableFieldReview, PayableNumberResolution
from . import table_reading

CHECKPOINT_SCHEMA = "accounts-payable-email-pipeline:v1"
REQUEST_CAP_SECONDS = 300
STAGE_LABELS = {"draft": "请款识别", "source": "原文复核", "fields": "字段核验", "number": "单号分歧核对"}
FORMAT_HINT = (
    "上次返回未通过JSON合同检查。请依据相同材料返回完整对象，包含decision、rows和issues；"
    "decision只使用request/no_new_request/uncertain，不省略最终rows。"
)


def _request_timeout(error):
    if is_timeout(error):
        return True
    # 直连适配器会以 failure_kind 保留超时事实，且清除原生异常链。
    seen = set()
    while error is not None and id(error) not in seen and len(seen) < 12:
        seen.add(id(error))
        if getattr(error, "failure_kind", None) == "timeout":
            return True
        error = error.__cause__ or error.__context__
    return False


def _output_limit(error):
    """推理或输出触顶未完成时，共用层报 PROVIDER_INCOMPLETE。"""
    return safe_failure_diagnostic(error).code == "PROVIDER_INCOMPLETE"


def _transport_failure(error):
    # 直连服务将 HTTP 限流、连接和服务器故障归入传输失败；鉴权错误不重发。
    seen = set()
    while error is not None and id(error) not in seen and len(seen) < 12:
        seen.add(id(error))
        if isinstance(error, ConnectionError):
            return True
        if getattr(getattr(error, 'safe_diagnostic', None), 'code', None) == 'PROVIDER_TRANSPORT_FAILED':
            return getattr(error, 'operation_diagnostic', {}).get('category') != 'authentication_or_permission'
        error = error.__cause__ or error.__context__
    return False


class _StageRequest:
    def __init__(self, package, *, extra_hint="", repair=False, degraded=False, allow_fallback=False):
        self.package = package
        self.descriptor = package.descriptor
        self.extra_hint = extra_hint
        self.repair = repair
        self.degraded = degraded
        self.allow_fallback = allow_fallback

    def build_ai_request(self, materials):
        original = self.package.build_ai_request(materials)
        hints = [self.extra_hint] if self.extra_hint else []
        if self.repair:
            hints.append(getattr(self.package, "format_retry_hint", FORMAT_HINT))
        cap = original.attempt_timeout_seconds
        changes = {}
        if self.degraded:
            # 初识本身已用 low，原样重发会再次耗尽推理额度。仅已支持的适配器采纳此提示。
            changes["reasoning_effort"] = "low"
        if self.degraded and original.thinking_policy is None:
            changes["thinking_policy"] = "disabled"
        return replace(
            original,
            model_role=None if self.degraded or self.allow_fallback else 'primary',
            prompt=original.prompt + ("\n\n" + "\n".join(hints) if hints else ""),
            attempt_timeout_seconds=min(REQUEST_CAP_SECONDS, cap) if cap is not None else REQUEST_CAP_SECONDS,
            **changes,
        )

    def parse_ai_response(self, response):
        return self.package.parse_ai_response(response)


class _Recorded:
    """保留最后一次通过解析的答复，供复核未改行时在复核结果上重放字段核验。"""

    def __init__(self, adapter):
        self.adapter = adapter
        self.response = None

    def __getattr__(self, name):
        return getattr(self.adapter, name)

    def build_ai_request(self, materials):
        return self.adapter.build_ai_request(materials)

    def parse_ai_response(self, response):
        value = self.adapter.parse_ai_response(response)
        self.response = response
        return value


def _field_targets(value):
    """字段核验按行核对的对象；复核改了其中任一项（费用类型按业务大组比较），并行答复就不再适用。"""
    return [
        (
            text(row.get("amount")),
            fee(row.get("fee_type")),
            text(row.get("account")),
            text(row.get("payee")),
            text(row.get("_account_status")),
            tuple(row.get("_conflicting_fields", [])),
        )
        for row in value.get("rows", [])
    ]


def invoke_stage(package, service, materials, *, hint="", source_review=False, format_retry=True):
    """首发仅主模型。超时或触顶先关推理，连接故障保持原配置，重试才允许备用。"""
    timeout_used = format_used = transport_used = False
    for attempt in range(3):
        try:
            request = _StageRequest(package, extra_hint=hint, repair=format_used, degraded=timeout_used,
                                    allow_fallback=transport_used)
            snapshot = getattr(service, 'operational_snapshot', None)
            if not (source_review and timeout_used and callable(snapshot)):
                return structure_business_input(request, service, materials)
            # AP-3：关闭推理只是请求建议。按本次重试的实际成功请求判断，不能误取并行核验或备用模型。
            group = 'ap-review-' + uuid4().hex
            with request_diagnostic_context(group_id=group):
                result = structure_business_input(request, service, materials)
            if any(a.get('group_id') == group and a.get('outcome') == 'succeeded'
                   and a.get('attempt') == 1 and a.get('requested_thinking_policy') == 'disabled'
                   for a in snapshot().get('attempts', ())):
                result['_review_without_thinking'] = True
            return result
        except Exception as error:
            if is_cancel(error) or attempt == 2:
                raise
            if _request_timeout(error) or _output_limit(error):
                if timeout_used:
                    raise
                timeout_used = True
                continue
            if not (timeout_used or transport_used) and _transport_failure(error):
                transport_used = True
                continue
            if format_retry and isinstance(error, StructuredResultError) and not format_used:
                format_used = True
                continue
            raise
    raise AssertionError("有界阶段执行未产生终态")


def amount_summary(value):
    """已知金额精确合计；没有缓存/数值的金额和未知币别单独记数。"""
    totals = {}
    unknown_currency_rows = 0
    for row in value.get("rows", []):
        currency = text(row.get("currency")) or "unknown"
        unknown_currency_rows += currency == "unknown"
        bucket = totals.setdefault(currency, {"known": Decimal(0), "known_rows": 0, "unknown_amount_rows": 0})
        try:
            raw = text(row.get("amount"))
            if not raw:
                raise InvalidOperation
            number = Decimal(raw.replace(",", ""))
            if not number.is_finite():
                raise InvalidOperation
        except (ValueError, InvalidOperation):
            bucket["unknown_amount_rows"] += 1
        else:
            bucket["known"] += number
            bucket["known_rows"] += 1
    return {
        "row_count": len(value.get("rows", [])),
        "unknown_currency_rows": unknown_currency_rows,
        "by_currency": {
            key: {
                "known_amount": format(bucket["known"].normalize(), "f") if bucket["known_rows"] else None,
                "known_amount_rows": bucket["known_rows"],
                "unknown_amount_rows": bucket["unknown_amount_rows"],
            }
            for key, bucket in sorted(totals.items())
        },
    }


def _summary_text(summary):
    values = []
    for currency, bucket in summary["by_currency"].items():
        label = "币别没读出的" if currency == "unknown" else currency
        known = bucket["known_amount"]
        part = f"{label}合计 {known}" if known is not None else f"{label}金额没读出"
        if bucket["unknown_amount_rows"] and known is not None:
            part += f"（另有{bucket['unknown_amount_rows']}行金额没读出）"
        values.append(part)
    return f"共{summary['row_count']}行，" + ("，".join(values) or "没有可合计的金额")


def _new_checkpoint():
    return {
        "schema": CHECKPOINT_SCHEMA, "draft": None, "source": None, "fields": None, "number": None,
        "next_stage": "draft", "zero_retry_done": False, "completed": False, "warnings": [],
    }


def _source_value(checkpoint):
    source = checkpoint.get("source")
    if source is None:
        return checkpoint.get("draft")
    draft = checkpoint["draft"]
    if draft.get("rows") and not source.get("rows"):
        result = copy.deepcopy(draft)
        result["decision"] = "uncertain"
        result["issues"] = list(result.get("issues", [])) + list(source.get("issues", []))
    else:
        result = copy.deepcopy(source)
    result["source_review_completed"] = True
    return result


def source_correction(reviewed):
    """Read a Source correction after model execution, without changing its response or requests."""
    correction = reviewed.get("correction")
    rows = reviewed.get("rows", ())
    if correction in (None, {}) and len(rows) == 1:
        return rows[0].get("_source_correction")
    return correction


def _result(checkpoint):
    value = checkpoint.get("number") or checkpoint.get("fields") or _source_value(checkpoint)
    value = copy.deepcopy(value or {"decision": "uncertain", "rows": [], "issues": []})
    warnings = copy.deepcopy(checkpoint.get("warnings", []))
    warnings.extend(value.pop('table_warnings', []))
    if (checkpoint.get('source') or {}).get('_review_without_thinking'):
        warnings.append({
            'code': 'stage_incomplete', 'stage': 'source', 'level': 'important', 'kind': 'uncertain',
            'title': '原文复核未完成', 'fields': [],
            'message': '本封邮件内容较多，对照原件复查时没有正常完成，表里的行数、金额和收款账户可能不全或有误，请逐行对照原件后再付款。',
            'action': '请逐行对照原件后再付款。',
        })
    if checkpoint.get("pending_failure"):
        warnings.append(copy.deepcopy(checkpoint["pending_failure"]))
        if checkpoint["next_stage"] == "number":
            # 只处理返回副本。保留两次原始读值供断点续核，未决主体和币别不得落表。
            for before, row in zip(_source_value(checkpoint)["rows"], value["rows"]):
                if row.get("_header_unresolved") or before.get("payment_header") != row.get("payment_header"):
                    row["payment_header"] = ""
                    row["_header_unresolved"] = True
                if row.get("_field_review_dropped_currency") or before.get("currency") != row.get("currency"):
                    row["currency"] = ""
        claim = source_correction(checkpoint.get("source") or {})
        if isinstance(claim, dict) and claim.get("scope") in ("whole_request", "selected_charges"):
            for row in value.get("rows", []):
                row.setdefault("_field_issues", []).append({"fields": ["sales_order"],
                    "reason": "更新请款的销售主订单定向核对尚未完成。请对照两版邮件标题与所附费用账单，核实本方订单与本笔收费的对应。"
                              + ("当前候选：" + text(row.get("sales_order")) if row.get("sales_order") else ""),
                    "source": "更新邮件标题、被引旧件及对应收费区块", "quote": text(claim.get("instruction_quote"))})
                row["sales_order"] = ""
    value.update(
        pipeline_completed=bool(checkpoint["completed"]),
        pipeline_usable=bool(value.get("rows")) or value.get("decision") == "no_new_request",
        next_stage=checkpoint["next_stage"],
        pipeline_warnings=warnings,
        stage_checkpoint=copy.deepcopy(checkpoint),
        attachment_errors=copy.deepcopy(checkpoint.get("attachment_errors", [])),
    )
    return value


def process_email(package, service, material_factory, metadata, checkpoint=None, persist=None, *, source_review_factory=None, attachment_errors=(), peer_materials=(), peer_context="", parallel_review=False, table_sources=None):
    """只处理一封邮件；是否已保存以及是否允许追加由调用方独立决定。

    ``parallel_review`` 时原文复核与字段核验同时请求；复核改了行（行数、金额、费用大组、
    账户、户名）则丢弃并行答复，按顺序在复核结果上重做字段核验。

    ``persist`` 接收可JSON序列化的检查点深拷贝。初识连续两次0行后保留
    next_stage=draft；以后明确重跑可重新初识，但不无限自动重判同一空结果。
    """
    checkpoint = copy.deepcopy(checkpoint) if checkpoint is not None else _new_checkpoint()
    if checkpoint.get("schema") != CHECKPOINT_SCHEMA:
        raise ValueError("邮件阶段检查点版本不匹配")
    checkpoint["attachment_errors"] = list(dict.fromkeys(list(checkpoint.get("attachment_errors", [])) + list(attachment_errors)))
    if checkpoint["completed"]:
        return _result(checkpoint)
    if source_review_factory is None:
        from .implementation import PayableSourceReview
        source_review_factory = partial(PayableSourceReview, metadata=metadata, peer_context=peer_context)
    materials = None

    def save():
        if persist is not None:
            persist(copy.deepcopy(checkpoint))

    def call(adapter, *, hint="", related=(), source_review=False):
        nonlocal materials
        if materials is None:
            materials = tuple(material_factory())
        return invoke_stage(adapter, service, (*materials, *related), hint=hint, source_review=source_review)

    def run_stage(stage, adapter, *, hint="", related=()):
        return settle(stage, lambda: call(adapter, hint=hint, related=related, source_review=stage == 'source'))

    def settle(stage, outcome):
        checkpoint["next_stage"] = stage
        try:
            value = outcome()
        except Exception as error:
            if is_cancel(error):
                raise
            label = STAGE_LABELS[stage]
            timed_out = _request_timeout(error)
            checkpoint["pending_failure"] = {
                "code": "stage_incomplete", "stage": stage, "level": "important", "kind": "uncertain",
                "title": f"{label}未完成", "fields": [], "error_type": type(error).__name__,
                "timeout": timed_out,
                "message": f"本封{label}{'等待超时' if timed_out else '未取得可用结果'}，已保留此前可用结果。重新执行时只补未完成步骤。",
            }
            save()
            return None
        checkpoint.pop("pending_failure", None)
        checkpoint[stage] = value
        save()
        return value

    def initial_read():
        nonlocal materials
        if table_sources is not None and not peer_materials and not checkpoint.get('table_tried') and table_reading.eligible(table_sources):
            materials = tuple(material_factory())
            try:
                raw = invoke_stage(table_reading.TableRequest(package), service, materials, format_retry=False)
            except StructuredResultError:
                # 短表、非表格回答或缺键：必须重新初识，不能用试读结论登记邮件。
                checkpoint['table_tried'] = True
            else:
                value, errors, _ = table_reading.expand(raw, table_sources)
                checkpoint['table'] = {'reading': raw, 'retries': 0}
                return table_reading.mark_problems(dict(value, reading=raw), errors)
        return call(package)

    if checkpoint["next_stage"] == "draft":
        retained = checkpoint.get("draft")
        draft = retained if retained and (retained.get("rows") or retained.get("decision") == "no_new_request") else settle('draft', initial_read)
        if draft is None:
            return _result(checkpoint)
        if draft["decision"] in {"request", "uncertain"} and not draft["rows"]:
            if not checkpoint["zero_retry_done"]:
                checkpoint["zero_retry_done"] = True
                save()
                draft = run_stage(
                    "draft", package,
                    hint="上一识别结论为有请款或待确认，却没有任何明细。请再次核对同一原件：有据请款须返回明细；确无新增请款才返回no_new_request。不要猜补字段。",
                )
                if draft is None:
                    return _result(checkpoint)
            if draft["decision"] in {"request", "uncertain"} and not draft["rows"]:
                checkpoint["pending_failure"] = {
                    "code": "request_without_rows", "stage": "draft", "level": "important", "kind": "uncertain",
                    "title": "有请款结论但未生成明细", "fields": [],
                    "message": "本封识别为有请款或待确认，但重判后仍无明细；未登记为完成，请核对原邮件后重新执行。",
                }
                save()
                return _result(checkpoint)
        checkpoint["next_stage"] = "done" if draft["decision"] == "no_new_request" and not peer_materials else "source"
        checkpoint["completed"] = checkpoint["next_stage"] == "done"
        save()

    if checkpoint.get('table'):
        def review():
            return table_reading.review_table(package, service, materials or tuple(material_factory()),
                                              table_sources, checkpoint['table'], save, invoke_stage)
        reviewed = checkpoint.get('source') or settle('source', review)
        if reviewed is not None:
            reviewed.update(source_review_completed=True, field_review_completed=True)
            checkpoint.update(fields=reviewed, number=reviewed, completed=True, next_stage='done')
            checkpoint.pop('table')
            save()
        return _result(checkpoint)

    def review_in_parallel():
        nonlocal materials
        draft = checkpoint["draft"]
        try:
            if materials is None:
                materials = tuple(material_factory())
        except Exception:
            return run_stage("source", source_review_factory(package, draft), related=peer_materials), None
        recorded = _Recorded(PayableFieldReview(package, draft, metadata))
        with ThreadPoolExecutor(max_workers=2) as pool:
            source_future = pool.submit(call, source_review_factory(package, draft), related=peer_materials, source_review=True)
            field_future = pool.submit(call, recorded, related=peer_materials)
            field_error = field_future.exception()
            source_future.exception()
        if field_error is not None and is_cancel(field_error):
            raise field_error
        return settle("source", source_future.result), (recorded.response if field_error is None else None)

    def fields_from_parallel(response):
        # 并行答复只在复核未改行时重放到复核结果上；不另发请求。
        if response is None or _field_targets(_source_value(checkpoint)) != _field_targets(checkpoint["draft"]):
            return None
        adapter = PayableFieldReview(package, _source_value(checkpoint), metadata)
        try:
            adapter.build_ai_request((*materials, *peer_materials))
            value = adapter.parse_ai_response(response)
        except Exception as error:
            if is_cancel(error):
                raise
            return None
        checkpoint["fields"] = value
        save()
        return value

    parallel_fields = None
    if checkpoint["next_stage"] == "source":
        if (parallel_review and checkpoint.get("source") is None and checkpoint.get("fields") is None
                and checkpoint["draft"].get("rows")):
            reviewed, parallel_fields = review_in_parallel()
        else:
            reviewed = checkpoint.get("source") or run_stage("source", source_review_factory(package, checkpoint["draft"]),
                                                             related=peer_materials)
        if reviewed is None:
            return _result(checkpoint)
        before, after = amount_summary(checkpoint["draft"]), amount_summary(reviewed)
        checkpoint["warnings"] = [x for x in checkpoint["warnings"] if x.get("code") not in {"review_totals_changed", "review_removed_all_rows"}]
        if before != after:
            checkpoint["warnings"].append({
                "code": "review_totals_changed", "stage": "source", "level": "important", "kind": "total_difference",
                "title": "两次读取的明细或金额不同", "fields": ["amount", "currency"], "before": before, "after": after,
                "message": f"第一次读出{_summary_text(before)}；对照原件再查一遍后{_summary_text(after)}。表里按第二次填写，请对照原件核对行数和金额。",
            })
        if checkpoint["draft"]["rows"] and not reviewed["rows"]:
            checkpoint["warnings"].append({
                "code": "review_removed_all_rows", "stage": "source", "level": "important", "kind": "uncertain",
                "title": "再查一遍后没有保留请款明细", "fields": [],
                "message": "第一次读出了请款明细，对照原件再查一遍后一行都没有保留；表里保留第一次读出的明细，请对照原件确认这笔是否要付。",
                "decision_before": checkpoint["draft"]["decision"], "decision_after": reviewed["decision"],
            })
        confirmed_no_request = not checkpoint["draft"]["rows"] and reviewed["decision"] == "no_new_request"
        checkpoint["next_stage"] = "done" if confirmed_no_request else "fields"
        checkpoint["completed"] = confirmed_no_request
        save()

    if checkpoint["next_stage"] == "fields":
        value = (checkpoint.get("fields") or fields_from_parallel(parallel_fields)
                 or run_stage("fields", PayableFieldReview(package, _source_value(checkpoint), metadata), related=peer_materials))
        if value is None:
            return _result(checkpoint)
        checkpoint["next_stage"] = "number"
        save()

    if checkpoint["next_stage"] == "number":
        adapter = PayableNumberResolution(package, _source_value(checkpoint), checkpoint["fields"], metadata)
        if adapter.correction:
            adapter.peer_context = peer_context
        if (adapter.targets and checkpoint.get("number") is None and
                run_stage("number", adapter, related=peer_materials) is None):
            return _result(checkpoint)
        checkpoint["next_stage"] = "done"
        checkpoint["completed"] = True
        checkpoint.pop("pending_failure", None)
        save()
        return _result(checkpoint)

    return _result(checkpoint)
