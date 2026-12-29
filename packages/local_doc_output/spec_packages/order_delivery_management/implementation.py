"""新包业务适配；沿用 Phase B 材料规划、模型服务与累计事务。"""
from __future__ import annotations

import copy
import json
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass
from pathlib import Path
from time import perf_counter

from local_doc_output.ai_structuring import AITextRequest, structure_business_input
from local_doc_output.phase_b.canonical_json import parse_canonical_json_bytes
from local_doc_output.phase_b.errors import PhaseBError
from local_doc_output.phase_b.runtime import CandidateArtifact, PackageExecutionResult
from local_doc_output.phase_b.user_notices import notice, source_location
from local_doc_output.phase_b.workspaces import WorkspaceLayout, ensure_regular_file
from local_doc_output.source_materials import AITextMaterial, AIImageMaterial

from .business import (AUTO_FIELDS, FIELDS, HEADERS, OUTPUT_NAME, STATE_SCHEMA,
                       OrderDeliveryBlockedError, has_unlocated_uncertain_sales_mapping,
                       json_value, merge_rows, normalize_payload, row_key, stable,
                       verify_blank_effective_dates)
from .content_identity import ALGORITHM, content_fingerprint
from .workbook import read_rows, read_rows_with_meta, write_workbook
from .notice_adapter import IMPORTANT_WARNING_FIELDS, build_notices, bind_source_locations
from .cross_source_review import IMAGE_ONLY_PLACEHOLDER, review_customer_mapping

FOLDER_LABELS = {
    "order_updates": "采购订单",
    "business_references": "销售基础资料",
    "historical_state_import": "历史状态导入",
}
RECOVERY_GUIDE = (
    "请到“结果”页的“历史版本与恢复”恢复保存后的完整备份，或将可用的历史表放入“历史状态导入”文件夹后重新处理"
    "（也可在“工作区管理”新建工作区后导入历史表）。"
)


def empty_state():
    return {"schema_version": STATE_SCHEMA, "materials": {}, "saved_rows": [], "facts": {}, "sales_mappings": []}


def validate_state(state):
    if (not isinstance(state, dict) or state.get("schema_version") != STATE_SCHEMA
            or not isinstance(state.get("materials"), dict)
            or not isinstance(state.get("saved_rows"), list)
            or not isinstance(state.get("facts"), dict)
            or not isinstance(state.get("sales_mappings"), list)):
        raise OrderDeliveryBlockedError(f"订单交期登记缺失或损坏；{RECOVERY_GUIDE}")
    if any(not isinstance(row, dict) or row_key(row) is None for row in state["saved_rows"]):
        raise OrderDeliveryBlockedError(f"订单交期的已有记录缺少销售订单号或采购订单号；{RECOVERY_GUIDE}")
    for item in state["materials"].values():
        if not isinstance(item, dict) or not isinstance(item.get("payload"), dict) or not item.get("sha256"):
            raise OrderDeliveryBlockedError(f"订单交期材料登记损坏；{RECOVERY_GUIDE}")
    return state


def material_key(snapshot):
    # 定位键仅用于追踪材料版本；业务身份始终来自正文复合键。
    return stable([snapshot.material_id, snapshot.source_name])


def history_rows(snapshots):
    histories = [item for item in snapshots if item.role == "current_state_import"]
    if not histories:
        return None, [], []
    target = histories[0]
    if target.content_view.error_code is not None:
        raise OrderDeliveryBlockedError(
            f"「历史状态导入」文件夹中的文件「{target.source_name}」损坏或内容无法读取，无法导入历史状态；请修复或替换文件后重试。"
        )
    rows, missing_optional = read_rows_with_meta(
        target.snapshot_path,
        allow_missing_optional=True,
        source_label=f"「历史状态导入」文件「{target.source_name}」",
    )
    return target, rows, missing_optional


def prepare_state(state_bytes, snapshots, workspace):
    state, damaged = None, False
    if state_bytes is not None:
        try:
            state = validate_state(parse_canonical_json_bytes(state_bytes))
        except (PhaseBError, ValueError, TypeError, KeyError):
            damaged = True
    present_output = (workspace.formal_output_current / OUTPUT_NAME).exists()
    if damaged or (state is None and present_output):
        histories = [item for item in snapshots if item.role == "current_state_import"]
        if not histories:
            raise OrderDeliveryBlockedError(f"订单交期登记缺失或损坏；{RECOVERY_GUIDE}")
        history, rows, _ = history_rows(snapshots)
        state = empty_state()
        state["saved_rows"] = rows
        state["recovered_from_history"] = history.source_name
    return state


@dataclass
class PlannedMaterial:
    snapshot: object
    fingerprint: str | None
    reused: dict | None
    reason: str
    alias: str | None = None
    isolated_error: str | None = None


def _record_reusable(record):
    if not record.get("reusable", True):
        return False
    if record.get("role") == "reference" and has_unlocated_uncertain_sales_mapping(record.get("payload")):
        return False
    return True


def plan_materials(snapshots, state):
    retained = (state or empty_state())["materials"]
    records = list(retained.values())
    planned, seen = [], {}
    for snapshot in snapshots:
        key = material_key(snapshot)
        if snapshot.role == "current_state_import":
            planned.append(PlannedMaterial(snapshot, None, retained.get(key), "历史表直接读取"))
            continue
        if snapshot.content_view.error_code is not None:
            planned.append(PlannedMaterial(
                snapshot, None, None,
                "文件损坏或内容无法读取，本次未处理",
                isolated_error=snapshot.content_view.error_code,
            ))
            continue
        exact = next((record for record in records if record.get("role") == snapshot.role
                      and record["sha256"] == snapshot.sha256 and _record_reusable(record)), None)
        if exact is not None:
            planned.append(PlannedMaterial(snapshot, exact.get("fingerprint"), exact, "已成功保存的相同文件内容"))
            continue
        fingerprint = content_fingerprint(snapshot.snapshot_path)
        same_content = next((record for record in records if fingerprint and
            record.get("role") == snapshot.role and record.get("fingerprint_algorithm") == ALGORITHM
            and record.get("fingerprint") == fingerprint and _record_reusable(record)), None)
        if same_content is not None:
            planned.append(PlannedMaterial(snapshot, fingerprint, same_content, "文件封装不同，完整工作簿内容相同"))
            continue
        batch_identity = (snapshot.role, fingerprint or snapshot.sha256)
        if batch_identity in seen:
            planned.append(PlannedMaterial(snapshot, fingerprint, None, "本批相同内容材料", seen[batch_identity]))
        else:
            seen[batch_identity] = key
            planned.append(PlannedMaterial(snapshot, fingerprint, None, "新增或变化材料"))
    return planned


def as_text_material(snapshot):
    parts = [(f"第 {part.page_number} 页正文：\n{part.text}" if part.page_number else part.text)
             for part in snapshot.content_view.parts if part.text is not None]
    images = tuple(AIImageMaterial(snapshot.source_name, snapshot.sha256, part.media_type, part.binary,
                                   part.worksheet_name, part.page_number or part.index + 1)
                   for part in snapshot.content_view.parts if part.binary is not None)
    if not parts and not images:
        raise ValueError("变化材料缺少本次内容视图，请重新检查输入")
    if not parts:
        parts = [IMAGE_ONLY_PLACEHOLDER]
    return AITextMaterial(snapshot.source_name, "\n\n".join(parts), images=images)


class OrderDeliveryPackage:
    def __init__(self, descriptor):
        self.descriptor = descriptor

    def build_ai_request(self, source_materials):
        prompt = Path(__file__).with_name("prompt.txt").read_text(encoding="utf-8")
        sections = [prompt]
        images = []
        for material in source_materials:
            sections.extend((f"\n来源定位（不作业务取值）: {material.source_name}", material.content))
            images.extend(material.images)
        # 同 Invoice/PL：常规事实抽取建议快速模式，适配器仍尊重用户配置和模型能力。
        return AITextRequest("\n".join(sections), images=tuple(images),
                             reasoning_effort="low", thinking_policy="disabled")

    def reread_unanswered(self, service, material, payload):
        """一份材料什么都没读到、模型也没说它不是订单时重读，最多两次（AGENTS §14 完整性守卫）。"""
        for _ in range(2):
            if payload["orders"] or payload["sales_mappings"] or payload["role"] == "unrecognized":
                break
            payload = structure_business_input(self, service, (material,))
        return payload

    def parse_ai_response(self, response):
        text = response.content.strip()
        # 接受常见 JSON 代码围栏和说明前缀；不把表达形式当业务失败。
        start = text.find("{")
        if start < 0:
            raise ValueError("模型未返回可读取的订单 JSON")
        raw, _ = json.JSONDecoder().raw_decode(text[start:])
        return normalize_payload(raw)

    def prepare_current_state(self, *, state_bytes, material_snapshots, workspace):
        return prepare_state(state_bytes, material_snapshots, workspace)

    def required_material_content(self, *, material_snapshots, state_bytes, workspace):
        state = prepare_state(state_bytes, material_snapshots, workspace)
        return frozenset((item.snapshot.material_id, item.snapshot.source_name)
                         for item in plan_materials(material_snapshots, state)
                         if item.snapshot.role != "current_state_import"
                         and item.isolated_error is None
                         and item.reused is None
                         and item.alias is None)

    def describe_failure(self, error):
        if isinstance(error, OrderDeliveryBlockedError) and str(error).strip():
            msg = str(error).strip()
            if "保持不变" not in msg:
                msg += " 此前已保存的正式报表保持不变。"
            return msg
        return ("本次未能完成订单及交期处理，此前已保存的正式报表保持不变。"
                f"请查看本次报告；若订单交期登记损坏，{RECOVERY_GUIDE}")

    def execute(self, context):
        started = perf_counter()
        state = copy.deepcopy(context.current_state or empty_state())
        validate_state(state)
        current_path = context.workspace.formal_output_current / OUTPUT_NAME
        if current_path.exists():
            ensure_regular_file(context.workspace.root, current_path, must_exist=True)
            current = read_rows(
                current_path,
                allow_missing_optional=False,
                source_label=f"当前正式报表「{OUTPUT_NAME}」",
            )
        else:
            current = []
        history, imported, history_missing_optional = history_rows(context.material_snapshots)
        plans = plan_materials(context.material_snapshots, state)
        had_prior_rows = bool(current or state["saved_rows"])
        if not plans and not had_prior_rows:
            raise OrderDeliveryBlockedError(
                "未发现可处理的业务材料；请将采购订单放入“采购订单”文件夹，或将合法历史报表放入“历史状态导入”文件夹后再开始处理。"
            )
        corrupted_plans = [item for item in plans if item.isolated_error is not None]
        changed, materials = [], {}
        for item in plans:
            if (item.snapshot.role == "current_state_import"
                    or item.isolated_error is not None
                    or item.reused is not None
                    or item.alias is not None):
                continue
            try:
                materials[material_key(item.snapshot)] = as_text_material(item.snapshot)
                changed.append(item)
            except ValueError:
                item.isolated_error = "EMPTY_CONTENT_VIEW"
                item.reason = "文件损坏或缺少可读取正文与图像，本次未处理"
                corrupted_plans.append(item)
        if plans and len(corrupted_plans) == len(plans) and not current:
            bad_names = "、".join(
                f"「{FOLDER_LABELS.get(item.snapshot.material_id, item.snapshot.material_id)}/{item.snapshot.source_name}」"
                for item in corrupted_plans
            )
            raise OrderDeliveryBlockedError(
                f"本次提供的输入材料均损坏或无法读取（{bad_names}），且当前无可用订单记录，无法生成报表；请修复或更换文件后重试。"
            )
        history_changed = False
        if history is not None:
            prior_history = state["materials"].get(material_key(history))
            history_changed = (prior_history is None or
                               stable(prior_history["payload"].get("historical_rows", [])) != stable(imported)
                               or bool(state.get("recovered_from_history")))
        service = context.services.services.get("ai.text.generate")
        if materials and service is None:
            raise ValueError("应用未提供智能服务")
        model_concurrency = context.services.services.get("run.model_concurrency", 1)
        concurrency = max(1, min(int(model_concurrency), len(changed) or 1))

        def extract(item):
            material = materials[material_key(item.snapshot)]
            began = perf_counter()
            payload = structure_business_input(self, service, (material,))
            payload = self.reread_unanswered(service, material, payload)
            if item.snapshot.role == "update_input" and not (payload["orders"] or payload["sales_mappings"] or payload["issues"]):
                payload["issues"].append({"level": "important", "category": "recognition", "kind": "missing",
                                          "title": "没有读到订单，本文件未写入报表",
                                          "reason": "这份文件中没有读到采购订单内容，未写入报表",
                                          "action": "请打开文件核对；确认是采购订单的，请重新处理一次",
                                          "program_generated": True})
            payload = verify_blank_effective_dates(payload, material)
            return material_key(item.snapshot), (bind_source_locations(payload, material),
                {"source_name": material.source_name, "elapsed_seconds": round(perf_counter() - began, 3),
                 "image_count": len(material.images), "request_policy": "fast-extraction:v1"})

        # 同源材料完整识别；并发沿用应用显式设置和内核调用计数。
        recognition_started = perf_counter()
        preparation_seconds = recognition_started - started
        if concurrency > 1:
            with ThreadPoolExecutor(max_workers=concurrency) as executor:
                extracted = dict(executor.map(extract, changed))
        else:
            extracted = dict(extract(item) for item in changed)
        recognition_seconds = perf_counter() - recognition_started
        extraction_metrics = [value[1] for value in extracted.values()]
        extracted = {key: value[0] for key, value in extracted.items()}
        active_payloads, dispositions, records = {}, [], copy.deepcopy(state["materials"])
        for item in plans:
            snapshot, key = item.snapshot, material_key(item.snapshot)
            if item.isolated_error is not None:
                dispositions.append({
                    "source_name": snapshot.source_name,
                    "sha256": snapshot.sha256,
                    "disposition": "corrupted",
                    "reason": item.reason,
                })
                continue
            if snapshot.role == "current_state_import":
                payload = {"historical_rows": imported}
            elif item.reused is not None:
                payload = copy.deepcopy(item.reused["payload"])
            elif item.alias is not None:
                payload = copy.deepcopy(extracted.get(item.alias, active_payloads.get(item.alias)))
            else:
                payload = extracted[key]
            active_payloads[key] = payload
            reusable = (snapshot.role == "current_state_import"
                        or bool(payload.get("orders") or payload.get("sales_mappings") or payload.get("role") == "sales_mapping"))
            if reusable and snapshot.role == "reference" and has_unlocated_uncertain_sales_mapping(payload):
                reusable = False
            records[key] = {"role": snapshot.role, "source_name": snapshot.source_name,
                            "sha256": snapshot.sha256, "fingerprint_algorithm": ALGORITHM,
                            "fingerprint": item.fingerprint, "payload": payload,
                            "reusable": reusable}
            dispositions.append({"source_name": snapshot.source_name, "sha256": snapshot.sha256,
                                 "disposition": "reused" if item.reused or item.alias else
                                                "history" if snapshot.role == "current_state_import" else "recognized",
                                 "reason": item.reason})
        mapping_payloads = [payload for payload in active_payloads.values()
                            if payload.get("role") in {"sales_mapping", "mixed"} or payload.get("sales_mappings")]
        mappings = ([entry for payload in mapping_payloads for entry in payload.get("sales_mappings", [])]
                    if mapping_payloads else state["sales_mappings"])
        review_started = perf_counter()
        customer_review = review_customer_mapping(
            active_payloads, records, materials, mappings, service,
            concurrency=model_concurrency,
        )
        review_seconds = perf_counter() - review_started
        output_started = perf_counter()
        # Same-content aliases share the reviewed result, without a second call.
        for item in plans:
            if item.isolated_error is None and item.alias is not None:
                key = material_key(item.snapshot)
                active_payloads[key] = copy.deepcopy(active_payloads[item.alias])
                records[key]["payload"] = active_payloads[key]
        orders = [order for payload in active_payloads.values() for order in payload.get("orders", [])]
        rows, facts, warnings, summary = merge_rows(
            current, state["saved_rows"], state["facts"], orders, mappings, state["sales_mappings"],
            imported if history_changed else ())
        valid_po_plans = [item for item in plans if item.snapshot.role == "update_input" and item.isolated_error is None]
        if not rows and not had_prior_rows:
            if corrupted_plans and not valid_po_plans and history is None:
                bad_names = "、".join(item.snapshot.source_name for item in corrupted_plans)
                raise OrderDeliveryBlockedError(
                    f"未发现可用的采购订单记录（损坏未处理文件：{bad_names}），无法生成空报表；请修复或补充采购订单后重试。"
                )
            if not valid_po_plans and history is None:
                raise OrderDeliveryBlockedError(
                    "当前仅提供了销售基础资料，未发现可生成报表的采购订单或历史状态导入表；请将采购订单放入“采购订单”文件夹或将历史报表放入“历史状态导入”文件夹后再处理。"
                )
            if history is not None and not imported and not valid_po_plans:
                raise OrderDeliveryBlockedError(
                    f"「历史状态导入」文件「{history.source_name}」不包含任何订单数据行，且未提供采购订单，未生成空报表；请检查文件内容后重试。"
                )
            raise OrderDeliveryBlockedError(
                "本次材料中没有找到同时有销售订单号和采购订单号的有效订单，未生成报表。请核对输入文件后重新处理。"
            )
        # 行暂时被删除且来源不在时不恢复，但保留其最后成功保存的人工内容。
        registered_rows = {row_key(row): row for row in state["saved_rows"]}
        registered_rows.update({row_key(row): row for row in rows})
        next_state = {"schema_version": STATE_SCHEMA, "materials": records, "saved_rows": list(registered_rows.values()),
                      "facts": facts, "sales_mappings": mappings}
        source_by_key = {}
        for key, payload in active_payloads.items():
            for order in payload.get("orders", []):
                source_by_key.setdefault(row_key(order), []).append(records[key]["source_name"])
        for warning in warnings:
            warning["sources"] = list(dict.fromkeys(source_by_key.get(warning["key"], [])))
            if warning["field"] == "salesperson" and not mappings:
                warning["group_key"] = "salesperson:no_sales_reference"
        issues = [{"source_name": records[key]["source_name"], "issue": issue,
                   "locations_verified": payload.get("_notice_locations_verified") is True}
                  for key, payload in active_payloads.items() for issue in payload.get("issues", [])]
        extra_notices = []
        important_report_lines, general_report_lines = [], []
        for item in corrupted_plans:
            folder = FOLDER_LABELS.get(item.snapshot.material_id, item.snapshot.material_id)
            msg = f"「{folder}」文件夹中的文件「{item.snapshot.source_name}」损坏或内容无法读取，本次未处理该文件。"
            extra_notices.append(notice(
                level="important",
                category="recognition",
                kind="uncertain",
                field="",
                title="输入材料损坏未能处理",
                message=msg,
                effect="已跳过该损坏文件，其余完好材料与已有有效记录照常生成报表。",
                action=f"请检查并替换「{folder}」文件夹中的「{item.snapshot.source_name}」后重新执行。",
                sources=[source_location(item.snapshot.source_name)],
                group_key=f"corrupted:{item.snapshot.material_id}:{item.snapshot.source_name}",
            ))
            important_report_lines.append(
                f"- 【重要】{item.snapshot.source_name}｜文件损坏未处理：{msg}请替换后重新执行。"
            )
        if history is not None and history_missing_optional:
            missing_cols_text = "、".join(history_missing_optional)
            extra_notices.append(notice(
                level="general",
                category="supplement",
                kind="missing",
                field="",
                title="历史状态导入缺少选填列",
                message=f"「历史状态导入」文件「{history.source_name}」未包含选填列：{missing_cols_text}。",
                effect="缺少的选填列已按留空读取，输出报表已补齐完整十三列表头。",
                action="如需补充这些列的历史值，可在正式报表或历史状态表中填写。",
                sources=[source_location(history.source_name)],
                group_key=f"history_missing_optional:{history.source_name}",
            ))
            general_report_lines.append(
                f"- 【一般】{history.source_name}｜历史状态导入缺少选填列（{missing_cols_text}）：对应列已按留空导入。"
            )
        if rows and not mappings and not any(w["field"] == "salesperson" for w in warnings):
            extra_notices.append(notice(
                level="general",
                category="supplement",
                kind="missing",
                field="salesperson",
                title="未提供销售基础资料",
                message="当前未提供「销售基础资料」，无法根据客户代码与下单日期自动派生「销售」列。",
                effect="未填写销售人员的订单行保持为空，已有值保持不变。",
                action="如需自动派生销售人员，请将对应表放入「销售基础资料」文件夹后重新执行。",
                sources=[],
                group_key="salesperson:no_sales_reference",
            ))
            general_report_lines.append(
                "- 【一般】销售基础资料｜当前未提供「销售基础资料」，「销售」列未自动派生。"
            )
        if not valid_po_plans:
            extra_notices.append(notice(
                level="general",
                category="supplement",
                kind="info",
                field="",
                title="本次无新增 PO",
                message="本次未在「采购订单」文件夹提供可处理的新增采购订单，已按当前历史状态导入、销售基础资料或既有累计记录生成报表。",
                effect="未新增采购订单行，既有有效记录及人工维护列保持不变。",
                action="如需新增或更新订单，请将采购订单放入「采购订单」文件夹后重新执行。",
                sources=[],
                group_key="batch:no_new_po",
            ))
            general_report_lines.append(
                "- 【一般】批次提示｜本次无新增 PO，已按当前历史状态导入、销售基础资料或既有累计记录生成报表。"
            )
        elif all(item.reused is not None for item in valid_po_plans) and summary["added"] == 0:
            extra_notices.append(notice(
                level="general",
                category="supplement",
                kind="info",
                field="",
                title="本次无新增 PO",
                message="「采购订单」文件夹中的材料此前均已处理保存，本次无新增采购订单。",
                effect="已跳过重复采购订单识别，按当前有效记录生成报表。",
                action="",
                sources=[],
                group_key="batch:no_new_po",
            ))
            general_report_lines.append(
                "- 【一般】批次提示｜本次无新增 PO，「采购订单」文件夹中的材料此前均已处理保存。"
            )
        skipped = sum(item["disposition"] == "reused" for item in dispositions)
        totals = f"新增 {summary['added']}，更新 {summary['updated']}，恢复 {summary['restored']}；重复材料跳过 {skipped}。"
        no_changes = not any(summary.values())
        summary_text = ("无新增或更新。" if no_changes else "订单及交期结果已生成。") + totals
        if corrupted_plans:
            bad_list = "、".join(item.snapshot.source_name for item in corrupted_plans)
            summary_text += f" 另有 {len(corrupted_plans)} 份损坏材料未处理（{bad_list}），请优先核对重要提醒。"
        for warning in warnings:
            sales, purchase = json.loads(warning["key"])
            label = HEADERS[FIELDS.index(warning["field"])]
            locator = "、".join(warning["sources"]) or "已有历史行"
            is_imp = warning["field"] in IMPORTANT_WARNING_FIELDS
            tag = "【重要】" if is_imp else "【一般】"
            entry_line = f"- {tag}{locator}｜销售订单 {sales}｜采购订单 {purchase}｜{label}：{warning['reason']}；{warning['action']}。"
            if is_imp:
                important_report_lines.append(entry_line)
            else:
                general_report_lines.append(entry_line)
        unresolved_count = len(warnings) + len(corrupted_plans)
        # 沿用共用界面既有报告约定，重要事项排在一般事项之前，使检查和保存后都清晰可见。
        lines = [summary_text,
                 f"- 识别文件：{len(changed)}", f"- 未识别文件：{len(corrupted_plans)}",
                 f"- 新增行：{summary['added']}", f"- 更新行：{summary['updated']}",
                 f"- 未解决项：{unresolved_count}",
                 "", "## 需要复核的事项", ""]
        review_lines = important_report_lines + general_report_lines
        if not review_lines:
            lines.append("无。")
        else:
            lines.extend(review_lines)
        lines.extend(("", "## 材料处理", "", "保存成功后，本次完好材料与订单登记才成为有效基线；损坏未处理材料不会登记为已完成。"))
        for item in dispositions:
            lines.append(f"材料：{item['source_name']}；{item['reason']}。")
        if issues:
            lines.extend(("", "## 来源识别说明", "", "以下为单份资料的识别说明；销售等字段的最终处理以上述复核事项和报表为准。"))
        for issue in issues:
            raw_issue = issue["issue"]
            text_issue = (raw_issue.get("reason") or raw_issue.get("message") or str(raw_issue)) if isinstance(raw_issue, dict) else raw_issue
            lines.append(f"{issue['source_name']}：{text_issue}")
        if summary["restored"]:
            lines.append(f"已按当前仍存在的PO来源恢复 {summary['restored']} 行；人工值仅恢复此前已保存内容。")
        if state.get("recovered_from_history"):
            lines.append("已从「历史状态导入」文件夹中用户提供的合法历史表建立恢复结果，等待确认保存。")
        workbook_path = context.candidate_directory / OUTPUT_NAME
        report_path = context.candidate_directory / "处理说明.txt"
        write_workbook(rows, workbook_path)
        timings = {"package_preparation_seconds": round(preparation_seconds, 3),
                   "recognition_seconds": round(recognition_seconds, 3),
                   "review_seconds": round(review_seconds, 3),
                   "merge_and_workbook_seconds": round(perf_counter() - output_started, 3)}
        lines.extend(("", "## 本次处理用时", "",
                      f"订单识别 {timings['recognition_seconds']:.2f} 秒；必要复核 {timings['review_seconds']:.2f} 秒；"
                      f"累计合并与报表生成 {timings['merge_and_workbook_seconds']:.2f} 秒。",
                      "以上时间从开始处理材料算到生成本次结果。准备材料和确认保存的时间另计，智能服务用时随材料和响应时间变化。"))
        detail = "\n".join(lines)
        report_path.write_text(detail, encoding="utf-8")
        return PackageExecutionResult(
            artifacts=(CandidateArtifact("management_workbook", workbook_path),
                       CandidateArtifact("user_detail_report", report_path)),
            state_value=json_value(next_state), user_summary=summary_text,
            user_detail=detail, machine_diagnostics={
                "summary": summary, "source_dispositions": dispositions,
                "corrupted_materials": [item.snapshot.source_name for item in corrupted_plans],
                "history_missing_optional_headers": history_missing_optional,
                "user_notices": build_notices(warnings, issues, active_payloads, records,
                                              summary_text, extra_notices=extra_notices),
                "field_issues": warnings, "source_issues": issues,
                "customer_mapping_review": customer_review,
                "stage_timings": json_value(timings), "extraction_metrics": json_value(extraction_metrics),
                "recognition_materials": [item.snapshot.source_name for item in changed],
                "content_identity_algorithm": ALGORITHM,
            })


def validate_state_compatibility_v1(request):
    if request.get("provider_call_budget") != 0 or request.get("package_id") != "order_delivery_management":
        raise ValueError("不适用的规格包状态兼容检查")
    workspace = WorkspaceLayout.at(Path(request["staged_workspace"]))
    state_path = workspace.state_current / "current_state.json"
    if state_path.exists():
        validate_state(parse_canonical_json_bytes(state_path.read_bytes()))
    output_path = workspace.formal_output_current / OUTPUT_NAME
    if output_path.exists():
        read_rows(output_path)
        if not state_path.exists():
            raise ValueError("已有订单表缺少配套登记")
    return {"schema_version": "phase-b-state-compatibility-result:v1", "compatible": True,
            "continuation": "ORDER_DELIVERY_STATE_AND_OUTPUT_READABLE"}
