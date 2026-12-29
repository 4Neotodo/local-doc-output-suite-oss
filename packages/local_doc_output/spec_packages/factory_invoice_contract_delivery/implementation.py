"""购销合同和送货单（工厂开票）v0.2.0 执行编排。"""
from __future__ import annotations

import json
import time

from local_doc_output.extraction.replay import RecordingAIService, ReplayLog
from local_doc_output.phase_b.runtime import CandidateArtifact, PackageExecutionResult, PackageRunContext
from local_doc_output.spec_packages import SpecificationPackageDescriptor

from .business import run_business_stage
from .declarations import recognize_declarations
from .facts import collect_batch_facts, load_policy
from .ledger import run_ledger_stage
from .notice_adapter import format_user_detail, merge_candidate_notices, sanitize_business_text
from .relate import run_relate_stage
from .report import write_check_report
from .workbooks import render_candidate_workbooks


class NoUsableContractsError(ValueError):
    """无任何可用合同时的受控阻断异常。"""

    def __init__(self, message, *, report_path, unassigned, notices=()) -> None:
        self.report_path = report_path
        self.unassigned = unassigned
        self.notices = tuple(notices)
        super().__init__(message)


class FactoryInvoiceContractPackage:
    """购销合同和送货单（工厂开票）Phase B 规格包执行器。"""

    def __init__(self, descriptor: SpecificationPackageDescriptor) -> None:
        self.descriptor = descriptor
        self.policy = load_policy()

    def execute(self, context: PackageRunContext) -> PackageExecutionResult:
        replay = ReplayLog(prompt_version=self.descriptor.package_version)
        service = RecordingAIService(context.services.services["ai.text.generate"], replay)
        diagnostics = context.candidate_directory.parent / "diagnostics"
        diagnostics.mkdir(exist_ok=True)
        try:
            return self._execute_batch(context, service, diagnostics)
        finally:
            replay.write(diagnostics / "replay_log.json")

    def _execute_batch(self, context, service, diagnostics) -> PackageExecutionResult:
        concurrency = context.services.services.get("run.model_concurrency")
        started = time.monotonic()
        facts = collect_batch_facts(context.material_snapshots, policy=self.policy)
        s1_seconds = round(time.monotonic() - started, 3)
        ledger_result = run_ledger_stage(facts, service, policy=self.policy, descriptor=self.descriptor)
        declaration_result = recognize_declarations(
            facts.declarations if not ledger_result.blocked else (),
            service, policy=self.policy, descriptor=self.descriptor, max_concurrency=concurrency,
        )
        relate_result = run_relate_stage(
            ledger_result=ledger_result, declaration_result=declaration_result,
            batch_facts=facts, ai_service=service, policy=self.policy,
            descriptor=self.descriptor, max_concurrency=concurrency,
        )
        candidate = run_business_stage(
            batch_facts=facts, ledger_result=ledger_result, declaration_result=declaration_result,
            relate_result=relate_result, policy=self.policy,
        )

        render_started = time.monotonic()
        records = render_candidate_workbooks(candidate, context.candidate_directory)
        report_path = write_check_report(
            candidate, context.candidate_directory / "制作检查报告.xlsx", render_records=records,
        )
        stage_seconds = candidate["batch"]["stage_seconds"]
        stage_seconds.update(S1=s1_seconds, S7=round(time.monotonic() - render_started, 3))
        (diagnostics / "candidate.json").write_text(
            json.dumps(candidate, ensure_ascii=False, indent=2, allow_nan=False), encoding="utf-8",
        )
        if candidate["blocked"]:
            raise NoUsableContractsError(
                candidate["block_reason"] or "无可用合同",
                report_path=report_path,
                unassigned=candidate["unassigned"],
                notices=merge_candidate_notices(candidate),
            )

        artifacts = [CandidateArtifact("contract_workbooks", record.path) for record in records]
        artifacts.append(CandidateArtifact("check_report", report_path))
        summary, detail, notices = format_user_detail(candidate)
        ledger_fields = ledger_result.to_dict()
        relate_diagnostics = json.loads(
            json.dumps(dict(relate_result.diagnostics or {}), ensure_ascii=False, allow_nan=False)
        )
        return PackageExecutionResult(
            artifacts=tuple(artifacts),
            state_value=None,
            user_summary=summary,
            user_detail=detail,
            machine_diagnostics={
                "user_notices": notices,
                "stage_ms": {stage: round(seconds * 1000) for stage, seconds in stage_seconds.items()},
                "model_calls": candidate["batch"]["provider_calls"],
                "replay_summary": service.replay_log.summary(),
                "ledger": {k: ledger_fields[k] for k in ("records", "shared_amounts", "unassigned")},
                "relate": relate_diagnostics,
            },
        )

    def required_material_content(self, *, material_snapshots, state_bytes, workspace):
        """同槽同哈希字节文件只解码一次；不跳过有效快照。"""
        seen: set[tuple[str, str]] = set()
        selected: set[tuple[str, str]] = set()
        for snap in material_snapshots:
            key = (snap.material_id, snap.sha256)
            if key not in seen:
                seen.add(key)
                selected.add((snap.material_id, snap.source_name))
        return frozenset(selected)

    def describe_failure(self, error: Exception) -> str:
        if isinstance(error, NoUsableContractsError):
            lines: list[str] = [sanitize_business_text(str(error))]
            seen_lines: set[str] = {lines[0]}
            for item in error.notices:
                if not isinstance(item, dict):
                    continue
                title = sanitize_business_text(str(item.get("title") or ""))
                msg = sanitize_business_text(str(item.get("message") or ""))
                action = sanitize_business_text(str(item.get("action") or ""))
                parts: list[str] = []
                if title and msg and title not in msg:
                    parts.append(f"{title}：{msg}")
                elif msg:
                    parts.append(msg)
                elif title:
                    parts.append(title)
                if action:
                    parts.append(f"建议：{action}")
                entry = " ".join(parts).strip()
                if entry and entry not in seen_lines:
                    seen_lines.add(entry)
                    lines.append(entry)
            existing_text = "\n".join(lines)
            for item in error.unassigned:
                location = item.get("contract_no") or f"《{item['source_name']}》{item['sheet']}第 {item['row']} 行"
                reason = sanitize_business_text(str(item.get("reason") or ""))
                entry = f"{location}未生成。{reason}".strip()
                if entry and entry not in seen_lines and not (reason and reason in existing_text and str(location) in existing_text):
                    seen_lines.add(entry)
                    lines.append(entry)
            return "\n".join(lines)[:1950]
        return "本次处理未完成，已保存的文件保持原样。请核对输入材料后重新处理。若仍无法完成，请到技术维护页下载处理记录，交给维护人员排查。"
