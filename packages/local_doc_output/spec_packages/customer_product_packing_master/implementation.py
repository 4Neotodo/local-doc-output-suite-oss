"""独立规格包适配器，沿用材料快照、转换前规划、候选确认及内核原子累计事务。"""
from __future__ import annotations
import copy
from concurrent.futures import ThreadPoolExecutor
from contextvars import copy_context
from datetime import date
from collections import defaultdict
from pathlib import Path
from time import perf_counter
from local_doc_output.ai_structuring import AIStructuringError, structure_business_input
from local_doc_output.phase_b.canonical_json import parse_canonical_json_bytes
from local_doc_output.phase_b.runtime import CandidateArtifact, PackageExecutionResult
from local_doc_output.phase_b.workspaces import WorkspaceLayout
from local_doc_output.phase_b.user_notices import report, render_text
from .business import (empty_state, validate_state, add_observation, apply_confirmations,
                       summaries, customer_filename)
from .handoff import exchange_batch, committed_handoff_receipt
from .identity import fingerprint, ALGORITHM
from .workbook import is_exchange, is_blank_exchange_workbook, read_exchange, read_confirmations, write_customer, write_review
from .extraction import Extractor, material_for, extract_observations
from .factory_reference import MATERIAL_ID as FACTORY_REFERENCE_ID, FactoryReferenceExtractor, apply_factory_references
from .maintenance import consume_current, current_observations
from .notices import build_notices, is_counted, left_out_reasons, model_remarks, observation_location

REVIEW_NAME = "待确认与导入记录.xlsx"
METHODS = {"semantic": "已识别", "exchange": "按导入模板读取", "reused": "以前导入过，没有重复计入",
           "batch_duplicate": "与本次另一份内容相同，没有重复计入", "factory_reference": "已读取工厂资料",
           "factory_reused": "沿用上次读取的工厂资料"}


def recognize_plans(plans, descriptor, services):
    work = [(i, item) for i, item in enumerate(plans) if item["kind"] in {"semantic", "factory_reference"}]
    if not work:
        return {}, 0
    service = services.get("ai.text.generate")
    if service is None and any(plan["kind"] == "semantic" for _, plan in work):
        raise ValueError("读取普通历史箱单需要使用智能服务，按交换模板填写的文件可以直接读取")
    configured = services.get("run.model_concurrency", 1)
    concurrency = min(len(work), configured if type(configured) is int and configured > 0 else 1)
    def recognize(job):
        index, plan = job
        snapshot = plan["snapshot"]
        before = perf_counter()
        if plan["kind"] == "factory_reference":
            size = 0
            try:
                material = material_for(snapshot)
                size = len(material.content)
                extractor = FactoryReferenceExtractor(descriptor, snapshot)
                reference = structure_business_input(extractor, service, (material,))
                rows, issues = reference["rows"], reference["issues"]
            except (AIStructuringError, ValueError):
                rows, issues = None, ["这份表没读出工厂代码和简称的对应关系，本次没有用它补工厂信息。"]
            return index, (rows, issues, round((perf_counter() - before) * 1000), size)
        material = material_for(snapshot)
        extractor = Extractor(descriptor)
        payload = structure_business_input(extractor, service, (material,))
        observations = extract_observations(payload, snapshot, extractor.facts)
        return index, (observations, payload.get("issues", []),
                       round((perf_counter() - before) * 1000), len(material.content))
    if concurrency == 1:
        return dict(recognize(job) for job in work), 1
    # Context contains the normal kernel budget/diagnostics and development resource scope.
    # Join every worker before returning; only this caller mutates cumulative state.
    with ThreadPoolExecutor(max_workers=concurrency, thread_name_prefix="packing-master") as executor:
        futures = [executor.submit(copy_context().run, recognize, job) for job in work]
        return dict(future.result() for future in futures), concurrency


def overview(plans, observations, added, duplicates, confirmations, manual_changes):
    files = sum(plan["snapshot"].material_id == "historical_packing_lists" for plan in plans)
    total, counted = len(observations), [item for item in observations if is_counted(item)]
    customers = len({item["values"]["customer_code"] for item in counted})
    parts = [f"本次放入 {files} 份箱单，新增 {added} 条包装记录" + (f"，{duplicates} 份以前导入过" if duplicates else "")]
    if added != total:
        parts.append(f"连同以前的共 {total} 条")
    reasons = left_out_reasons(observations)
    if not counted:
        parts.append(f"都没有计入基础表：{reasons}")
    else:
        parts.append(f"{len(counted)} 条计入 {customers} 个客户的基础表"
                     + (f"，{total - len(counted)} 条没有计入：{reasons}" if reasons else ""))
    if confirmations or manual_changes:
        parts.append("已采用你" + "、".join(text for text in (
            f"填的 {confirmations} 条身份确认" if confirmations else "",
            f"在基础表里改的 {manual_changes} 条记录" if manual_changes else "") if text))
    return "；".join(parts) + "。"


def prepare_state(state_bytes, workspace):
    if state_bytes is None:
        if any(workspace.formal_output_current.glob("*.xlsx")):
            raise ValueError("已有基础表但累计登记缺失，请在“结果”页的“历史版本与恢复”或“工作区管理”中恢复备份，不能空表覆盖历史")
        return None
    return validate_state(parse_canonical_json_bytes(state_bytes))


def plan_inputs(snapshots, state):
    retained = (state or empty_state())["materials"]
    by_fingerprint = {item["fingerprint"]: item for item in retained.values() if item.get("fingerprint")}
    plans, seen = [], {}
    reference_files = (state or {}).get("factory_reference_files", {})
    seen_references = set()
    for snapshot in snapshots:
        if snapshot.material_id == FACTORY_REFERENCE_ID:
            known = snapshot.sha256 in reference_files or snapshot.sha256 in seen_references
            plans.append({"snapshot": snapshot, "kind": "factory_reused" if known else "factory_reference"})
            seen_references.add(snapshot.sha256)
            continue
        if snapshot.material_id == "identity_confirmations":
            plans.append({"snapshot": snapshot, "kind": "confirmation"})
            continue
        prior = retained.get(snapshot.sha256)
        content_id = prior.get("fingerprint") if prior else fingerprint(snapshot.snapshot_path)
        prior = prior or by_fingerprint.get(content_id)
        key = content_id or snapshot.sha256
        if prior:
            kind = "reused"
        elif key in seen:
            kind = "batch_duplicate"
        else:
            if is_exchange(snapshot.snapshot_path):
                kind = "exchange"
            elif is_blank_exchange_workbook(snapshot.snapshot_path):
                kind = "blank"
            else:
                kind = "semantic"
        plans.append({"snapshot": snapshot, "kind": kind, "prior": prior, "fingerprint": content_id,
                      "alias": seen.get(key)})
        seen.setdefault(key, snapshot.sha256)
    return plans


class PackingMasterPackage:
    def __init__(self, descriptor):
        self.descriptor = descriptor

    def prepare_current_state(self, *, state_bytes, material_snapshots, workspace):
        return prepare_state(state_bytes, workspace)

    def required_material_content(self, *, material_snapshots, state_bytes, workspace):
        state = prepare_state(state_bytes, workspace)
        return frozenset((item["snapshot"].material_id, item["snapshot"].source_name)
                         for item in plan_inputs(material_snapshots, state) if item["kind"] in {"semantic", "factory_reference"})

    def describe_failure(self, error):
        return "本次基础表未保存。请查看处理说明，核对材料及确认表；已有基础表和历史保持不变，如需恢复旧版本可前往“结果”页的“历史版本与恢复”或“工作区管理”。"

    def execute(self, context):
        started = perf_counter()
        state = copy.deepcopy(context.current_state or empty_state())
        validate_state(state)
        manual_changes = consume_current(state, context.workspace)
        plans = plan_inputs(context.material_snapshots, state)
        if not state["observations"] and not any(plan["snapshot"].material_id == "historical_packing_lists" for plan in plans):
            raise ValueError("请先放入历史客户箱单或填写产品包装明细模板")
        added, recognized, duplicates, commands = 0, 0, 0, []
        source_records, durations, extraction_issues, reference_rows = [], [], [], []
        committed_batches = state.get("handoff_batches", {}).copy()
        original_receipts = {}
        seen_batch_by_material = {}
        recognition, concurrency = recognize_plans(plans, self.descriptor, context.services.services)
        for index, plan in enumerate(plans):
            snapshot, kind = plan["snapshot"], plan["kind"]
            before = perf_counter()
            if kind == "blank":
                raise ValueError(f"{snapshot.source_name}：工作簿为空，没有可导入的包装记录，未生成文件")
            if kind == "confirmation":
                commands.extend(read_confirmations(snapshot))
                continue
            if kind in {"factory_reference", "factory_reused"}:
                cache = state.setdefault("factory_reference_files", {})
                if kind == "factory_reference":
                    rows, issues, elapsed, size = recognition[index]
                    extraction_issues.extend({"source": snapshot.source_name, "kind": kind, "issue": issue} for issue in issues)
                    if rows is not None:
                        cache[snapshot.sha256] = {"rows": rows, "issues": issues}
                    durations.append({"file": snapshot.source_name, "method": kind, "elapsed_ms": elapsed, "input_characters": size})
                else:
                    retained = cache.get(snapshot.sha256, {})
                    rows = retained.get("rows", [])
                    extraction_issues.extend({"source": snapshot.source_name, "kind": kind, "issue": issue}
                                             for issue in retained.get("issues", []))
                reference_rows.extend(rows or [])
                source_records.append({"source_name": snapshot.source_name, "sha256": snapshot.sha256,
                                       "method": kind, "observations": 0, "factory_relations": len(rows or [])})
                continue
            prior = plan.get("prior")
            batch = prior.get("handoff_batch") if prior else seen_batch_by_material.get(plan.get("alias"))
            if kind == "exchange":
                batch = exchange_batch(snapshot.snapshot_path)
            if batch:
                seen_batch_by_material[snapshot.sha256] = batch
                if batch in committed_batches:
                    if batch not in original_receipts:
                        original_receipts[batch] = committed_handoff_receipt(context.workspace, batch)
                    duplicates += 1
                    source_records.append({"source_name": snapshot.source_name, "sha256": snapshot.sha256,
                                           "method": "交接批次已提交", "observations": 0})
                    continue
                state.setdefault("handoff_batches", {})[batch] = context.run_id
            if kind in {"reused", "batch_duplicate"}:
                prior = plan["prior"] or state["materials"][plan["alias"]]
                ids = list(prior["observation_ids"])
                duplicates += 1
                for oid in ids:
                    original_transport = next(entry for entry in state["observations"][oid]["transports"]
                                              if entry["sha256"] == prior["sha256"])
                    transport = {**original_transport, "file": snapshot.source_name, "sha256": snapshot.sha256}
                    if transport not in state["observations"][oid]["transports"]:
                        state["observations"][oid]["transports"].append(transport)
            else:
                if kind == "exchange":
                    observations = read_exchange(snapshot)
                else:
                    observations, issues, _, _ = recognition[index]
                    extraction_issues.extend({"source": snapshot.source_name, "kind": kind, "issue": str(issue)} for issue in issues)
                    recognized += 1
                ids = []
                for observation in observations:
                    if batch:
                        observation["updated_on"] = date.today().isoformat()
                    added += int(add_observation(state, observation))
                    ids.append(observation["id"])
            state["materials"][snapshot.sha256] = {"source_name": snapshot.source_name, "sha256": snapshot.sha256,
                "fingerprint": plan["fingerprint"], "fingerprint_algorithm": ALGORITHM, "observation_ids": sorted(set(ids))}
            if batch:
                state["materials"][snapshot.sha256]["handoff_batch"] = batch
            source_records.append({"source_name": snapshot.source_name, "sha256": snapshot.sha256, "method": kind, "observations": len(set(ids))})
            durations.append({"file": snapshot.source_name, "method": kind,
                "elapsed_ms": recognition[index][2] if kind == "semantic" else round((perf_counter() - before) * 1000),
                "input_characters": recognition[index][3] if kind == "semantic" else 0})
        if not state["observations"]:
            raise ValueError("本次没有可用的包装记录，未生成文件")
        confirmations = apply_confirmations(state, commands)
        apply_factory_references(state, reference_rows)
        all_observations = sorted(current_observations(state), key=lambda item: item["id"])
        customers = defaultdict(list)
        for item in all_observations:
            customer = item["values"]["customer_code"]
            if customer:
                customers[customer].append(item)
        output_started = perf_counter()
        artifacts, conflicts, variant_count = [], [], 0
        for customer in sorted(customers):
            observations = customers[customer]
            variants = summaries(observations)
            variant_count += len(variants)
            conflicts.extend((customer, entry) for entry in variants if entry["conflict"])
            path = context.candidate_directory / customer_filename(customer)
            write_customer(path, customer, variants, [item for item in observations if item["values"].get("basis") != "mixed_pallet"])
            artifacts.append(CandidateArtifact("customer_workbooks", path))
        pending = sum(not is_counted(item) for item in all_observations)
        notices = build_notices(state, all_observations, plans, [
            (issue["source"], issue["issue"]) for issue in extraction_issues if issue["kind"] != "semantic"], conflicts)
        review = context.candidate_directory / REVIEW_NAME
        write_review(review, all_observations, state["confirmation_history"], state["manual_history"])
        artifacts.append(CandidateArtifact("review_workbook", review))
        summary = overview(plans, all_observations, added, duplicates, confirmations, manual_changes)
        notice_report = report(notices, overview=summary)
        detail = render_text(notice_report) + "\n\n材料处理\n" + "\n".join(
            f"{item['source_name']}：{METHODS.get(item['method'], item['method'])}"
            + (f"，{item['observations']} 条包装记录" if item["observations"] else "") for item in source_records)
        remarks = [f"{issue['source']}：{issue['issue']}" for issue in extraction_issues if issue["kind"] == "semantic"]
        read_now = {item["sha256"] for item in source_records if item["method"] == "semantic"}
        for item in all_observations:
            origin = item["origin"]
            if origin.get("sha256") not in read_now:
                continue
            remarks.extend(f"{origin['file']} {origin['sheet']} 第{origin['row']}行：{text}" for text in model_remarks(item))
        if remarks:
            detail += "\n\n识别时的说明（供核对，不用处理）\n" + "\n".join(remarks)
        detail += "\n\n同一份箱单重复导入不会重复计入。空白表示不知道，不是零。"
        detail += "\n只有点击确认并保存后，才会更新基础表；如需查看或恢复历史版本，请前往“结果”页的“历史版本与恢复”或“工作区管理”。"
        detail += "\n已读取你在当前基础表里的修改。内容完全相同的记录合并成一行。"
        if original_receipts:
            detail += f"\n其中 {len(original_receipts)} 批包装交接资料以前已保存，本次未重复导入。"
        report_path = context.candidate_directory / "处理说明.txt"
        report_path.write_text(detail, encoding="utf-8")
        artifacts.append(CandidateArtifact("user_detail_report", report_path))
        return PackageExecutionResult(artifacts=tuple(artifacts), state_value=state, user_summary=summary,
            user_detail=detail, machine_diagnostics={"user_notices": notice_report, "source_dispositions": source_records,
                "committed_handoff_receipts": original_receipts,
                "new_observations": added, "semantic_files": recognized, "duplicate_files": duplicates,
                "customers": len(customers), "reference_variants": variant_count, "conflicting_variants": len(conflicts),
                "pending_observations": pending, "confirmation_changes": confirmations,
                "manual_changes": manual_changes,
                "effective_concurrency": concurrency,
                "source_timings": durations, "output_ms": round((perf_counter() - output_started) * 1000),
                "package_total_ms": round((perf_counter() - started) * 1000)})


def validate_state_compatibility_v1(request):
    if request.get("provider_call_budget") != 0 or request.get("package_id") != "customer_product_packing_master":
        raise ValueError("不适用的规格包状态检查")
    workspace = WorkspaceLayout.at(Path(request["staged_workspace"]))
    state = workspace.state_current / "current_state.json"
    prepare_state(state.read_bytes() if state.exists() else None, workspace)
    return {"schema_version": "phase-b-state-compatibility-result:v1", "compatible": True,
            "continuation": "PACKING_OBSERVATIONS_AND_CONFIRMATIONS_READABLE"}
