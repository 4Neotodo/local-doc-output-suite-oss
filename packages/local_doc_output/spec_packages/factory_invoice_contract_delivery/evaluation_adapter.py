"""通过共用评测器运行开票记录识别阶段。"""
from __future__ import annotations

from local_doc_output.extraction.replay import RecordingAIService, ReplayLog
from local_doc_output.phase_b.runtime import PackageExecutionResult
from local_doc_output.spec_packages import SpecificationPackageDescriptor

from .facts import collect_batch_facts, load_policy
from .ledger import ledger_eval_fields, run_ledger_stage


class LedgerEvaluationPackage:
    """只执行 S1–S3，并提供正式识别代码生成的计分字段。"""

    def __init__(self, descriptor: SpecificationPackageDescriptor, manifest: dict) -> None:
        self.descriptor = descriptor
        self.evaluation_manifest = manifest
        self.policy = load_policy()

    def execute(self, context) -> PackageExecutionResult:
        replay = ReplayLog(prompt_version=self.descriptor.package_version)
        service = RecordingAIService(context.services.services["ai.text.generate"], replay)
        try:
            facts = collect_batch_facts(context.material_snapshots, policy=self.policy)
            ledger = run_ledger_stage(facts, service, policy=self.policy, descriptor=self.descriptor)
        finally:
            replay.write(context.candidate_directory.parent / "replay_log.json")

        summary = f"本次选中 {len(ledger.selected_rows)} 行，识别 {len(ledger.records)} 行。"
        return PackageExecutionResult(
            artifacts=(),
            state_value=None,
            user_summary=summary,
            user_detail=summary,
            machine_diagnostics={"ledger": ledger.to_dict()},
        )


__all__ = ["LedgerEvaluationPackage", "ledger_eval_fields"]
