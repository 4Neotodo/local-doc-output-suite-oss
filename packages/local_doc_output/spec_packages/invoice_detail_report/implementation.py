"""Use Phase B's immutable materials, candidate, commit and recovery contracts."""
from __future__ import annotations

import copy
import json
import shutil
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

from local_doc_output.ai_structuring import AITextRequest
from local_doc_output.phase_b.canonical_json import parse_canonical_json_bytes
from local_doc_output.phase_b.errors import PhaseBError
from local_doc_output.phase_b.runtime import CandidateArtifact, PackageExecutionResult
from local_doc_output.phase_b.user_notices import notice, report, source_location
from local_doc_output.phase_b.workspaces import WorkspaceLayout
from local_doc_output.source_materials import validate_ai_images

from .business import (BUSINESS_CONTRACT, OUTPUT_NAME, business_value, digest, empty_state,
                       merge_documents, select_incoming, valid_payload, validate_state, _replacement_key)
from .fixed_contract import CONTRACT
from .content_identity import ALGORITHM, content_fingerprint
from .extraction import BusinessIssuesError, VisualReviewRequired, bind_layout, source_inventory, text_material
from .history import history_requires_model, read_history, read_history_workbook
from .workbook import write_workbook
from .user_messages import change_text, display_issue, failure_message, grade_issue, issue_text, merge_issues, warning_action

RECOGNITION_CONTRACT = "invoice-detail-recognition:fixed-v14"
ATTEMPT_TIMEOUT_SECONDS = 240.0


def _decode_state(state_bytes):
    if state_bytes is None:
        return None, None
    try:
        return validate_state(parse_canonical_json_bytes(state_bytes)), None
    except (PhaseBError, ValueError, TypeError, KeyError, AttributeError) as exc:
        return None, type(exc).__name__


def _planning_state(state_bytes, snapshots, workspace):
    state, damaged = _decode_state(state_bytes)
    existing = (workspace.formal_output_current / OUTPUT_NAME).exists()
    history_present = any(item.role == "current_state_import" for item in snapshots)
    if (damaged or state is None and existing) and not history_present:
        raise ValueError("已有报表的累计登记缺失或损坏。请前往“结果 → 历史版本与恢复”恢复备份，或通过历史导入（将合法历史明细表放入“历史明细表”文件夹）后重试；原文件保持不变。")
    if state is None:
        state = empty_state()
    if not state["documents"] and not snapshots:
        raise ValueError("首次建表至少需要一张有效最终 Invoice 或合法历史明细表，不能保存空表；请将文件放入“Invoice最终版”或“历史明细表”文件夹后重试。")
    return state


def plan_materials(snapshots, state):
    """Deduplication removes decoding cost, never the material's current authority."""
    records = [record for record in state["materials"].values()
               if isinstance(record, dict) and record.get("payload_contract") == BUSINESS_CONTRACT
               and record.get("recognition_contract") == RECOGNITION_CONTRACT
               and valid_payload(record.get("payload"))]
    planned, seen = [], {}
    for snapshot in snapshots:
        exact = next((r for r in records if r.get("sha256") == snapshot.sha256
                      and r.get("role") == snapshot.role), None)
        fingerprint = exact.get("fingerprint") if exact else content_fingerprint(snapshot.snapshot_path)
        equivalent = None if exact or not fingerprint else next(
            (r for r in records if r.get("role") == snapshot.role and r.get("algorithm") == ALGORITHM
             and r.get("fingerprint") == fingerprint), None)
        retained = exact or equivalent
        identity = (snapshot.role, fingerprint or snapshot.sha256)
        leader = seen.get(identity, len(planned))
        duplicate = retained is not None or leader != len(planned)
        reason = ("已保存的相同文件，复用该版本完整结果" if exact else
                  "完整工作簿内容相同，复用该版本完整结果" if equivalent else
                  "本次文件内容相同，沿用同一份处理结果" if duplicate else "新增或变化材料")
        planned.append({"snapshot": snapshot, "fingerprint": fingerprint, "leader": leader,
                        "duplicate": duplicate, "reason": reason,
                        "payload": copy.deepcopy(retained["payload"]) if retained else None})
        seen.setdefault(identity, len(planned) - 1)
    return planned


def _history_payloads(plans):
    results = {}
    for index, plan in enumerate(plans):
        if plan["snapshot"].role != "current_state_import":
            continue
        if plan["payload"] is not None:
            results[index] = plan["payload"]
        elif plan["leader"] != index:
            if plan["leader"] in results:
                results[index] = results[plan["leader"]]
        elif not history_requires_model(plan["snapshot"]):
            try:
                results[index] = read_history(plan["snapshot"])
            except ValueError as error:
                error.source_name = plan["snapshot"].source_name
                raise
    return results


def _projection(documents):
    return {doc["key"]: digest(business_value(doc)) for doc in documents}


def _history_coverage(documents, existing):
    # Reuse the same unique replacement rule as accumulation; do not require
    # an unchanged seller-derived key for an explicitly imported revision.
    covered = {doc["key"] for doc in documents}
    for doc in documents:
        previous = _replacement_key(doc, existing)
        if previous is not None:
            covered.add(previous)
    return covered


def prepare_state(state_bytes, workspace, snapshots=()):
    planning = _planning_state(state_bytes, snapshots, workspace)
    original, damaged = _decode_state(state_bytes)
    formal = workspace.formal_output_current / OUTPUT_NAME
    formal_docs, formal_problem = None, None
    if formal.exists():
        try:
            formal_docs = read_history_workbook(formal)
            if not valid_payload(formal_docs):
                raise ValueError("正式报表不含可核对完整票据")
        except Exception as exc:
            # Invalid ZIP/XML/image data is also a recoverable old-baseline failure.
            # Do not turn a corrupt formal file into a pre-history parsing barrier.
            formal_problem = type(exc).__name__
    elif original and original["documents"]:
        formal_problem = "FORMAL_WORKBOOK_MISSING"
    histories = [item for item in snapshots if item.role == "current_state_import"]
    expected = _projection(list(original["documents"].values())) if original else {}
    observed = _projection(formal_docs) if formal_docs is not None else {}
    inconsistent = bool(original and (formal_problem or expected != observed))
    recovering = bool(damaged or original is None and formal.exists() or inconsistent)
    payloads, affected = {}, set()
    if recovering:
        if not histories:
            raise ValueError("正式报表与累计登记的业务内容不一致或无法读取。请将当前报表的确认副本放入“历史明细表”文件夹核对基线，或在“结果 → 历史版本与恢复”恢复旧版（如需从头开始可在“工作区管理”新建工作区）；不能以登记静默覆盖业务手改。")
        plans = plan_materials(snapshots, planning)
        payloads = _history_payloads(plans)
        incoming = [doc for docs in payloads.values() for doc in docs]
        pending = any(p["snapshot"].role == "current_state_import" and i not in payloads for i, p in enumerate(plans))
        if not pending and not valid_payload(incoming):
            raise ValueError("旧表里没有读到完整的发票，原来的报表没有改动。")
        imported_keys = _history_coverage(incoming, (original or planning)["documents"])
        if original and inconsistent:
            affected = {key for key in set(expected) | set(observed) if expected.get(key) != observed.get(key)}
            if not pending and not affected <= imported_keys:
                raise ValueError("历史导入未覆盖正式报表中全部不一致票据。请将当前报表的完整副本或包含这些票据的合法历史明细表放入“历史明细表”文件夹。")
        if original is None:
            # Keep unaffected, readable current tickets during an explicit history repair.
            planning = empty_state()
            if formal_docs:
                planning, _, _ = merge_documents(planning, formal_docs)
    if recovering or payloads:
        planning = copy.deepcopy(planning)
        planning["_preparation"] = {
            "recovering": recovering, "comparison_complete": formal_docs is not None,
            "comparison_documents": formal_docs or [], "reason": damaged or formal_problem or "BUSINESS_MISMATCH",
            "history_payloads": {str(key): value for key, value in payloads.items()},
            "required_history_keys": sorted(affected),
        }
    return planning


class InvoiceDetailPackage:
    def __init__(self, descriptor):
        self.descriptor = descriptor

    def prepare_current_state(self, *, state_bytes, material_snapshots, workspace):
        return prepare_state(state_bytes, workspace, material_snapshots)

    def required_material_content(self, *, material_snapshots, state_bytes, workspace):
        # Historical XLS is materialized before validation. This hook never invokes a model.
        state = _planning_state(state_bytes, material_snapshots, workspace)
        return frozenset((p["snapshot"].material_id, p["snapshot"].source_name)
                         for index, p in enumerate(plan_materials(material_snapshots, state))
                         if p["payload"] is None and p["leader"] == index)

    def build_ai_request(self, source_materials):
        prompt = Path(__file__).with_name("prompt.txt").read_text(encoding="utf-8")
        contract = {key: CONTRACT[key] for key in (
            "template_id", "sheet_name", "unknown_field_policy", "source_scope", "context_policy", "columns")}
        # 识别抽取路线 v1.2 §6.9：首轮结构标注采用低推理并设单次尝试等待上限，兼顾语义边界辨识与防长思考截断。
        return AITextRequest(
            prompt + "\nFIXED_OUTPUT_CONTRACT " + json.dumps(contract, ensure_ascii=False)
            + "\n" + "\n".join(m.content for m in source_materials),
            reasoning_effort="low",
            attempt_timeout_seconds=ATTEMPT_TIMEOUT_SECONDS,
        )

    def parse_ai_response(self, response):
        text = response.content.strip()
        fence = chr(96) * 3
        if text.startswith(fence):
            lines = text.splitlines()
            if len(lines) < 3 or lines[-1].strip() != fence:
                raise ValueError("Invoice 结构标注代码块不完整。")
            text = "\n".join(lines[1:-1])
        try:
            value = json.loads(text)
        except (ValueError, TypeError) as exc:
            raise ValueError("未取得完整、单一的 Invoice 结构标注。") from exc
        if not isinstance(value, dict):
            raise ValueError("Invoice 结构标注必须为对象。")
        return value

    def describe_failure(self, error):
        # Extraction failures only. Commit/settlement dispositions are kernel-owned.
        return failure_message(error)

    def _extract_final(self, plan, services):
        snapshot = plan["snapshot"]
        service = services.get("ai.text.generate")
        if service is None:
            raise ValueError("缺少应用提供的识别服务。")
        material = text_material(snapshot)
        request = self.build_ai_request((material,))
        inventory = source_inventory(snapshot)
        source_context = ("\n来源定位（不作业务取值）: " + snapshot.source_name
                  + "\nMATERIAL_ROLE " + snapshot.role
                  + "\nWORKBOOK_INVENTORY " + json.dumps(inventory, ensure_ascii=False))
        prompt = request.prompt + source_context
        images, covered = (), set()

        def source_visuals(sheets):
            visual_service = services.get("workbook.visuals.on-demand")
            if not callable(visual_service):
                raise ValueError("需要核对图片或版式归属，但应用按需视觉服务不可用：" + snapshot.source_name)
            selected = tuple(item["sheet"] for item in inventory if item["sheet"] in sheets)
            visuals = validate_ai_images(tuple(visual_service(snapshot.source_name, selected)))
            if (any(image.source_name != snapshot.source_name or image.source_sha256 != snapshot.sha256
                    or image.worksheet_name not in selected for image in visuals)
                    or {image.worksheet_name for image in visuals} != set(sheets)):
                raise ValueError("页面来源不匹配或未覆盖需要核对的工作表。")
            return visuals, set(selected)

        image_sheets = {item["sheet"] for item in inventory if item["images"]}
        if image_sheets:
            # Existing source-bound visual service enforces page/byte limits and caching.
            # Prepare actual pages before the first model call; never fall back to text.
            images, covered = source_visuals(image_sheets)
        current_prompt, previous_error = prompt, None
        contract_repairs, visual_repairs = 0, 0
        while True:
            layout = None
            try:
                layout = self.parse_ai_response(service.generate_text(
                    AITextRequest(
                        current_prompt,
                        images=images,
                        reasoning_effort=request.reasoning_effort,
                        attempt_timeout_seconds=request.attempt_timeout_seconds,
                    )))
                return bind_layout(layout, snapshot, visual_evidence=covered)
            except VisualReviewRequired as problem:
                if visual_repairs >= 1:
                    raise
                images, covered = source_visuals(covered | set(problem.sheets))
                visual_repairs += 1
                reason = str(problem.reason)
            except BusinessIssuesError:
                raise
            except ValueError as problem:
                reason = str(problem)
                if contract_repairs >= 2 or reason == previous_error:
                    raise
                contract_repairs += 1
            previous_error = reason
            current_prompt = (prompt + "\nVALIDATION_ERROR " + reason
                + "\n请仅修正上述结构或来源引用错误，保留其余已确认内容（含已由整票合同、行PI或行订单/追加单备注确认的 customer_code，单买方整票统一代码可直接放入 fields）并返回完整识别结果。"
                  "仅Invoice号必须确认；其他无法取得的字段留空，不猜填，不删真实明细。"
                  "图像只在本请求实际随附时视为已经查看。"
                + "\nPREVIOUS_LAYOUT " + json.dumps(layout, ensure_ascii=False))

    def execute(self, context):
        state = copy.deepcopy(context.current_state or empty_state())
        preparation = state.pop("_preparation", {})
        validate_state(state)
        plans = plan_materials(context.material_snapshots, state)
        results = {}
        for index, plan in enumerate(plans):
            payload = preparation.get("history_payloads", {}).get(str(index), plan["payload"])
            if payload is not None:
                results[index] = payload
        leaders = [index for index, plan in enumerate(plans) if index not in results and plan["leader"] == index]

        model_indexes = {i for i in leaders if plans[i]["snapshot"].role != "current_state_import"
                         or history_requires_model(plans[i]["snapshot"])}

        def extract(index):
            plan = plans[index]
            try:
                documents = (self._extract_final(plan, context.services.services) if index in model_indexes
                             else read_history(plan["snapshot"]))
            except ValueError as error:
                error.source_name = plan["snapshot"].source_name
                raise
            if not valid_payload(documents):
                raise ValueError("本次没有取得完整且可对照原件核对的发票结果：" + plan["snapshot"].source_name)
            return index, documents

        concurrency = max(1, min(int(context.services.services.get("run.model_concurrency", 1)), len(leaders) or 1))
        if concurrency > 1:
            with ThreadPoolExecutor(max_workers=concurrency) as executor:
                results.update(executor.map(extract, leaders))
        else:
            results.update(extract(index) for index in leaders)
        for index, plan in enumerate(plans):
            if index not in results:
                results[index] = results[plan["leader"]]
        historical = [doc for index, p in enumerate(plans) if p["snapshot"].role == "current_state_import" for doc in results[index]]
        finals = [doc for index, p in enumerate(plans) if p["snapshot"].role != "current_state_import" for doc in results[index]]
        if preparation.get("recovering"):
            if not valid_payload(historical):
                raise ValueError("旧表里没有读到完整的发票，原来的报表没有改动。")
            if not set(preparation.get("required_history_keys", [])) <= _history_coverage(historical, state["documents"]):
                raise ValueError("历史导入未覆盖正式报表中全部不一致票据。请导入当前报表的完整副本。")
        selected, protected, selection_issues = select_incoming(state, historical, finals)
        combined, _, _ = merge_documents(state, selected)
        if not combined["documents"]:
            if selection_issues:
                error = ValueError("本次票据版本或对象未确定，未生成空报表。")
                error.user_issues = selection_issues
                raise error
            raise ValueError("本次没有可接纳的完整 Invoice，不能保存空报表。")
        comparison = state
        if preparation.get("recovering"):
            comparison = empty_state()
            if preparation.get("comparison_complete"):
                comparison, _, _ = merge_documents(comparison, preparation["comparison_documents"])
        _, changes, summary = merge_documents(comparison, list(combined["documents"].values()))
        next_state = combined
        dispositions = []
        for index, plan in enumerate(plans):
            snapshot = plan["snapshot"]
            if any((doc["key"], doc["business_hash"]) in protected for doc in results[index]):
                # A rejected ticket never makes the containing material a
                # newly saved reusable payload. Do not create a partial cache.
                dispositions.append({"source_name": snapshot.source_name, "sha256": snapshot.sha256,
                                     "recognized": index in model_indexes, "reason": "相关票据版本或对象未确定，本次未登记为已保存材料"})
                continue
            next_state["materials"][snapshot.role + ":" + snapshot.sha256] = {
                "sha256": snapshot.sha256, "source_name": snapshot.source_name, "role": snapshot.role,
                "algorithm": ALGORITHM, "fingerprint": plan["fingerprint"],
                "payload_contract": BUSINESS_CONTRACT, "recognition_contract": RECOGNITION_CONTRACT,
                "payload": copy.deepcopy(results[index])}
            recognized = index in model_indexes
            dispositions.append({"source_name": snapshot.source_name, "sha256": snapshot.sha256,
                                 "recognized": recognized,
                                 "reason": "普通历史表按原字段识别" if recognized and snapshot.role == "current_state_import" else
                                 "本包原生历史表按唯一列名直接读取" if index in leaders and not recognized else plan["reason"]})
        skipped = sum(plan["duplicate"] for plan in plans)
        summary_text = f"报表已生成，请核对后保存：新增 {summary['added']} 张发票，更新 {summary['revised']} 张，内容相同 {summary['unchanged']} 张；{skipped} 份重复文件无需再次识别。"
        lines = [summary_text, "确认保存后才生效；有变化的发票将用本次完整明细更新，旧报表保留在历史记录中。",
                 "", "整单总计随明细重复展示，不可按明细列求和。", "", "本次差异："]
        notices = []
        issue_lines_important, issue_lines_general = [], []

        def add_notice_item(item_notice, detail_line=None):
            normalized_level = "important" if item_notice["level"] == "important" else "general"
            item_notice = {**item_notice, "level": normalized_level}
            notices.append(item_notice)
            if detail_line:
                (issue_lines_important if normalized_level == "important" else issue_lines_general).append(detail_line)

        for issue in selection_issues:
            issue = display_issue(grade_issue(issue, version_conflict=True))
            add_notice_item(
                notice(level=issue["level"], category=issue["category"], kind=issue["kind"],
                       title=issue["title"], message=issue["problem"], effect=issue["effect"],
                       action=issue["action"], sources=issue["locations"], field=issue["field"]),
                issue_text(issue),
            )
        if preparation.get("recovering"):
            recovery_text = ("已根据历史表生成待确认结果，下方显示与原报表的差异。"
                             if preparation.get("comparison_complete") else
                             "旧报表无法完整读取，不能逐项比较前后差异；请核对本次从历史表及最终发票重新整理的全部明细。")
            lines.append(recovery_text)
            add_notice_item(notice(level="important", category="supplement", kind="info",
                                   title="请核对从历史表恢复的结果", message=recovery_text,
                                   effect="确认保存前，原报表和保存记录保持不变。", action="请打开待确认报表，核对全部发票和明细后再保存。"))
        for change in changes:
            lines.append(change_text(change))
            if change.get("type") == "whole_ticket":
                lines.append("待确认文件内包含修改前、修改后的完整明细，请对照核对。")
        if summary["revised"]:
            add_notice_item(notice(level="important", category="supplement", kind="info", title="已有发票的明细发生变化",
                                   message=f"本次有 {summary['revised']} 张已有发票需要更新，请查看变化内容和前后完整明细。",
                                   effect="确认保存后，用本次完整明细更新对应发票，旧报表仍可在“结果 → 历史版本与恢复”中查看。",
                                   action="核对无误后点击“确认并保存”；不采用本次结果时点击“放弃本次结果”。"))
        elif not preparation.get("recovering"):
            lines.append("无已存票据修订。")
        if not any(plan["snapshot"].role != "current_state_import" for plan in plans):
            iv1_sources = [source_location(plan["snapshot"].source_name, relation="context")
                           for plan in plans if plan["snapshot"].role == "current_state_import"]
            iv1_message = "“Invoice最终版”文件夹本次没有放入新的发票文件，已根据合法历史明细表或已保存的累计记录生成待确认报表。"
            add_notice_item(
                notice(level="general", category="supplement", kind="info",
                       title="本次未放入新的 Invoice 最终版",
                       message=iv1_message,
                       effect="合法历史明细或已存累计发票正常保留。",
                       action="如只需核对当前累计或历史导入结果，确认无误后点击“确认并保存”；如需新增或更新发票，请放入“Invoice最终版”文件夹后重新点击“点我干活”。",
                       sources=iv1_sources),
                f"问题：{iv1_message}\n\n建议处理：如只需核对当前累计或历史导入结果，确认无误后点击“确认并保存”；如需新增或更新发票，请放入“Invoice最终版”文件夹后重新点击“点我干活”。",
            )
        seen_warnings = set()
        for documents in results.values():
            for doc in documents:
                for issue in merge_issues(doc):
                    issue = display_issue(issue)
                    key = digest(issue)
                    if key in seen_warnings:
                        continue
                    seen_warnings.add(key)
                    add_notice_item(
                        notice(level=issue["level"], category=issue["category"], kind=issue["kind"],
                               title=issue["title"], message=issue["problem"], effect=issue["effect"],
                               action=issue["action"], sources=issue["locations"],
                               field=", ".join(issue["field"]) if isinstance(issue.get("field"), list) else issue.get("field", "")),
                        issue_text(issue),
                    )
                for warning in doc.get("warnings", []):
                    key = (doc["key"], warning)
                    if key in seen_warnings:
                        continue
                    seen_warnings.add(key)
                    sheets = list(dict.fromkeys(row.get("source", {}).get("sheet") for row in doc["rows"]
                                                if row.get("source", {}).get("sheet")))
                    location = doc["source"]["file"] + " / " + "、".join(sheets) + " / 发票 " + doc["identity"]["invoice_no"]
                    action = warning_action(warning)
                    add_notice_item(
                        notice(level="important", category="identity", kind="missing",
                               title=f"{warning} 来源：{location}。",
                               action=action, effect=action,
                               sources=[source_location(doc["source"]["file"], sheet=name, relation="context")
                                        for name in sheets]),
                        f"问题：{warning}\n来源范围：{location}。\n建议处理：{action}",
                    )
        notices.sort(key=lambda item: 0 if item["level"] == "important" else 1)
        if issue_lines_important:
            lines += ["", "重要提醒："] + issue_lines_important
        if issue_lines_general:
            lines += ["", "一般提示："] + issue_lines_general
        lines += ["", "材料处理："] + [f"{d['source_name']}：{d['reason']}。" for d in dispositions]
        detail = "\n".join(lines)
        workbook_path = context.candidate_directory / OUTPUT_NAME
        current = context.workspace.formal_output_current / OUTPUT_NAME
        if not plans and not preparation and current.is_file():
            shutil.copyfile(current, workbook_path)
        else:
            write_workbook(next_state, changes, workbook_path)
        report_path = context.candidate_directory / "处理说明.txt"
        report_path.write_text(detail, encoding="utf-8")
        return PackageExecutionResult(
            artifacts=(CandidateArtifact("invoice_detail_workbook", workbook_path), CandidateArtifact("user_detail_report", report_path)),
            state_value=next_state, user_summary=summary_text, user_detail=detail,
            machine_diagnostics={"summary": summary, "source_dispositions": dispositions,
                                 "recognition_materials": [d["source_name"] for d in dispositions if d["recognized"]],
                                 "revision_changes": changes,
                                 "recovery": {key: value for key, value in preparation.items()
                                              if key not in {"comparison_documents", "history_payloads"}},
                                 "user_notices": report(notices, overview=summary_text),
                                 "content_identity_algorithm": ALGORITHM})


def validate_state_compatibility_v1(request):
    if request.get("provider_call_budget") != 0 or request.get("package_id") != "invoice_detail_report":
        raise ValueError("不适用的规格包状态兼容检查。")
    workspace = WorkspaceLayout.at(Path(request["staged_workspace"]))
    path = workspace.state_current / "current_state.json"
    state, problem = _decode_state(path.read_bytes() if path.exists() else None)
    continuation = ("INVOICE_DETAIL_STATE_READABLE" if state is not None else
                    "INVOICE_DETAIL_REQUIRES_EXPLICIT_HISTORY" if problem or
                    (workspace.formal_output_current / OUTPUT_NAME).exists() else "INVOICE_DETAIL_EMPTY")
    return {"schema_version": "phase-b-state-compatibility-result:v1", "compatible": True,
            "continuation": continuation}
