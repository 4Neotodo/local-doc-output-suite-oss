"""评测运行器：固定样本集 × 每案多次运行，收集字段与计时，交 ``evaluation`` 计分。

用法（仓库受控解释器）::

    python -I -B -m local_doc_output.extraction.eval_runner run   --cases cases.json --runs 3 \
        --package-dir <规格包目录> --adapter <模块:函数> --provider app-config --out <输出目录>
    python -I -B -m local_doc_output.extraction.eval_runner score --out <输出目录> [--gold gold.json] \
        [--baseline <基线输出目录>/report.json] [--key-fields quantity,amount]

- ``--package-dir`` 可指向导出的基线规格包（例如报关 P0 ``1ef0700c``），运行器在包外统一计时，
  基线与候选用同一口径；
- ``--provider fixture:<answers.json>`` 用模拟回答回放（零 Provider）；``app-config`` 用本机应用
  配置的真实 Provider，**每次使用都必须先取得用户明确授权**，并用 ``--call-budget`` 限定物理调用上限；
- ``--dry-run`` 只核对样本与包能否加载并打印计划，不调用任何模型。

cases.json::

    [{"case_id": "F901", "document_date": "2026-11-07", "rates": {...可选...},
      "materials": [{"path": "D:/.../a.xlsx", "material_id": "regular_shipments"}]}]

运行产物（机器诊断、字段、计时）写到 ``--out``，属于本地运行证据，不进仓库。
"""
from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import importlib
import importlib.util
import json
import sys
import time
from dataclasses import dataclass, field
from pathlib import Path
from types import SimpleNamespace
from typing import Callable, Mapping, Sequence

from . import evaluation
from .replay import RecordingAIService, ReplayLog

MEDIA_TYPES = {
    ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    ".xls": "application/vnd.ms-excel",
    ".pdf": "application/pdf",
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    ".eml": "message/rfc822",
}


@dataclass
class CaseSpec:
    case_id: str
    materials: list[tuple[Path, str]]
    document_date: dt.date
    rates: Mapping[str, object] | None = None

    @classmethod
    def from_dict(cls, value: Mapping[str, object]) -> "CaseSpec":
        return cls(str(value["case_id"]), [(Path(m["path"]), str(m.get("material_id", "regular_shipments")))
                                           for m in value["materials"]],
                   dt.date.fromisoformat(str(value.get("document_date") or dt.date.today().isoformat())),
                   value.get("rates"))


def load_cases(path: Path) -> list[CaseSpec]:
    return [CaseSpec.from_dict(item) for item in json.loads(path.read_text(encoding="utf-8"))]


DEFAULT_LIBREOFFICE = Path(r"C:/Program Files/LibreOffice/program/soffice.com")


def content_options(manifest: Mapping[str, object] | None) -> dict[str, object]:
    """与应用一致的内容视图选项：包声明的内容策略能力，加 .xls/.doc 的 LibreOffice 转换器（如本机已装）。"""
    import os
    from ..phase_b.materials import CONTENT_POLICY_CAPABILITIES, LibreOfficeDocumentConverter
    from ..workbook_materialization import LibreOfficeWorkbookConverter

    declared = set((manifest or {}).get("required_kernel_capabilities", ()))
    options: dict[str, object] = {option: True for capability, option in CONTENT_POLICY_CAPABILITIES.items()
                                  if capability in declared}
    executable = Path(os.environ.get("LDOS_LIBREOFFICE", str(DEFAULT_LIBREOFFICE)))
    if executable.is_file():
        options["legacy_workbook_converter"] = LibreOfficeWorkbookConverter(executable)
        options["legacy_document_converter"] = LibreOfficeDocumentConverter(executable)
        if options.get("recover_formula_results"):
            options["xlsx_formula_recalculator"] = LibreOfficeWorkbookConverter(executable)
    return options


def build_snapshots(case: CaseSpec, options: Mapping[str, object] | None = None):
    from ..phase_b.materials import MaterialSnapshot, build_content_view

    options = dict(options or {})
    snapshots = []
    for path, material_id in case.materials:
        media = MEDIA_TYPES.get(path.suffix.lower())
        if media is None:
            raise ValueError(f"unsupported sample type: {path.name}")
        data = path.read_bytes()
        snapshots.append(MaterialSnapshot(material_id, "update_input", path.name, media, len(data),
                                          hashlib.sha256(data).hexdigest(), path,
                                          build_content_view(path, media, source_name=path.name, **options)))
    return snapshots


def load_package(package_dir: Path, descriptor_version: str | None = None):
    """从目录加载规格包（可为导出的基线目录），返回 (包对象, 描述符)。"""
    from ..spec_packages import SpecificationPackageDescriptor

    manifest = json.loads((package_dir / "spec_package.json").read_text(encoding="utf-8"))
    name = "ldos_eval_pkg_" + hashlib.sha256(str(package_dir.resolve()).encode("utf-8")).hexdigest()[:12]
    spec = importlib.util.spec_from_file_location(name, package_dir / "__init__.py",
                                                  submodule_search_locations=[str(package_dir)])
    module = importlib.util.module_from_spec(spec)
    sys.modules[name] = module
    spec.loader.exec_module(module)
    implementation = importlib.import_module(name + ".implementation")
    descriptor = SpecificationPackageDescriptor(1, manifest["package_id"], descriptor_version or manifest["package_version"],
                                                manifest["display_name"], ("ai.text.generate",), tuple(manifest["provided_business_capabilities"]))
    factory = next(getattr(implementation, n) for n in dir(implementation) if n.endswith("Package") and isinstance(getattr(implementation, n), type))
    package = factory(descriptor)
    package.evaluation_manifest = manifest
    return package, descriptor


class FixtureService:
    """零 Provider：按 {case_id: [回答...]} 依次回放；每次运行从头开始。"""

    capabilities = frozenset({"ai.text.generate"})
    provider_call_cost = 0

    def __init__(self, answers: Sequence[object]):
        from ..ai_structuring import AITextResponse, AITextUsage
        self._answers, self._response, self._usage = list(answers), AITextResponse, AITextUsage

    def generate_text(self, request):
        if not self._answers:
            raise RuntimeError("fixture answers exhausted")
        answer = self._answers.pop(0)
        text = answer if isinstance(answer, str) else json.dumps(answer, ensure_ascii=False)
        return self._response(text, self._usage(len(request.prompt) // 4 or 1, max(1, len(text) // 4), None))


def app_config_service(call_budget: int, manifest: Mapping[str, object] | None = None):
    """本机应用配置的真实 Provider。仅在用户明确授权后由命令行显式选择。

    与应用一致：规格包声明的 model_defaults（模型、备用模型、输出上限、并发、温度）覆盖应用设置。"""
    from dataclasses import replace
    from local_doc_output_app.config import load_config
    from local_doc_output_app.provider import build_provider_service, provider_plan

    config = load_config()
    defaults = dict((manifest or {}).get("model_defaults") or {})
    config = replace(config, **{target: defaults[key] for key, target in (
        ("model", "model"), ("fallback_model", "fallback_model"), ("max_tokens", "provider_max_tokens"),
        ("model_concurrency", "model_concurrency")) if key in defaults})
    plan = provider_plan(config, requires_ai=True, planned_call_budget=call_budget,
                         model_temperatures=defaults.get("model_temperatures"))
    return build_provider_service(plan), plan.model_concurrency


@dataclass
class RunOutcome:
    record: evaluation.RunRecord
    diagnostics_path: Path | None = None
    log: dict[str, object] = field(default_factory=dict)


def run_case(package, case: CaseSpec, service, run_index: int, out_dir: Path, *,
             adapter: Callable[[Mapping[str, object]], Mapping[str, evaluation.FieldResult]],
             concurrency: int = 1, prompt_version: str | None = None, snapshots=None) -> RunOutcome:
    log = ReplayLog(prompt_version=prompt_version, keep_text=False)  # 包内另有完整回放；这里只做统一计时
    timed = RecordingAIService(service, log)
    run_id = f"run-eval{run_index:02d}{hashlib.sha256(case.case_id.encode()).hexdigest()[:6]}"
    target = out_dir / case.case_id / f"run{run_index}"
    candidate = target / "candidate"
    candidate.mkdir(parents=True, exist_ok=True)
    rates = dict(case.rates or {})
    context = SimpleNamespace(
        current_state=None, material_snapshots=list(snapshots) if snapshots is not None
        else build_snapshots(case, content_options(getattr(package, "evaluation_manifest", None))),
        services=SimpleNamespace(services={"ai.text.generate": timed, "run.document_date": case.document_date,
                                           "run.model_concurrency": concurrency,
                                           "run.request-options": lambda request: rates}),
        authorization=SimpleNamespace(config_identity="evaluation"),
        workspace=SimpleNamespace(formal_output_current=target / "formal"), candidate_directory=candidate, run_id=run_id)
    started = time.monotonic()
    from ..phase_b.errors import request_diagnostic_context
    try:
        # 共用的 Provider 服务按本次运行分组记录物理请求（并行评测时各运行互不混入）。
        with request_diagnostic_context(run_group=f"{run_id}:{target.parent.parent.name}"):
            result = package.execute(context)
    except Exception as exc:
        elapsed = round((time.monotonic() - started) * 1000)
        summary = log.summary()
        (target / "failure.json").write_text(json.dumps({"exception": type(exc).__name__, "timing": summary},
                                                        ensure_ascii=False, indent=1), encoding="utf-8")
        return RunOutcome(evaluation.RunRecord(case.case_id, run_index, {}, elapsed, summary["calls"], summary["timeouts"],
                                               summary["tokens_per_second_median"], True, type(exc).__name__), None, log.to_dict())
    elapsed = round((time.monotonic() - started) * 1000)
    summary = log.summary()
    path = target / "machine_diagnostics.json"
    path.write_text(json.dumps(result.machine_diagnostics, ensure_ascii=False, indent=1, default=str), encoding="utf-8")
    (target / "timing.json").write_text(json.dumps(log.to_dict(), ensure_ascii=False, indent=1), encoding="utf-8")
    fields = adapter(result.machine_diagnostics)
    (target / "fields.json").write_text(json.dumps({k: [v.value, v.status] for k, v in fields.items()}, ensure_ascii=False,
                                                   indent=1), encoding="utf-8")
    return RunOutcome(evaluation.RunRecord(case.case_id, run_index, dict(fields), elapsed, summary["calls"], summary["timeouts"],
                                           summary["tokens_per_second_median"]), path, log.to_dict())


def save_records(out_dir: Path, records: Sequence[evaluation.RunRecord]) -> Path:
    path = out_dir / "runs.json"
    path.write_text(json.dumps([{"case_id": r.case_id, "run_index": r.run_index, "elapsed_ms": r.elapsed_ms, "calls": r.calls,
                                 "timeouts": r.timeouts, "tokens_per_second_median": r.tokens_per_second_median,
                                 "failed": r.failed, "failure": r.failure,
                                 "fields": {k: [v.value, v.status] for k, v in r.fields.items()}} for r in records],
                               ensure_ascii=False, indent=1), encoding="utf-8")
    return path


def load_records(out_dir: Path) -> list[evaluation.RunRecord]:
    rows = json.loads((out_dir / "runs.json").read_text(encoding="utf-8"))
    return [evaluation.RunRecord(r["case_id"], r["run_index"], {k: evaluation.FieldResult(v[0], v[1]) for k, v in r["fields"].items()},
                                 r["elapsed_ms"], r["calls"], r["timeouts"], r["tokens_per_second_median"], r["failed"], r["failure"])
            for r in rows]


def score(out_dir: Path, *, gold: Mapping[str, Mapping[str, object]] | None = None, key_fields: Sequence[str] = (),
          baseline_report: Mapping[str, object] | None = None, title: str = "识别抽取评测报告") -> dict[str, object]:
    records = load_records(out_dir)
    baseline = evaluation.baseline_from_report(baseline_report) if baseline_report else None
    report = evaluation.evaluate(records, gold, key_fields=key_fields, baseline=baseline)
    if baseline_report:
        report["comparison"] = evaluation.compare_reports(report, baseline_report)
    (out_dir / "report.json").write_text(json.dumps(report, ensure_ascii=False, indent=1), encoding="utf-8")
    (out_dir / "report.md").write_text(evaluation.render_markdown(report, title=title), encoding="utf-8")
    return report


class Ledger:
    """评测额度台账：物理调用硬上限与失败试错上限；线程安全，每次运行后写 progress.json。"""

    def __init__(self, out_dir: Path, *, call_limit: int, failure_limit: int, service=None):
        import threading
        self.out_dir, self.call_limit, self.failure_limit, self.service = out_dir, call_limit, failure_limit, service
        self.lock = threading.Lock()
        self.done: list[dict[str, object]] = []
        self.run_retries = 0

    def provider_counts(self) -> tuple[int, int]:
        snapshot = getattr(self.service, "operational_snapshot", None)
        if not callable(snapshot):
            return 0, 0
        value = snapshot()
        attempts = [a for a in value.get("attempts", []) if isinstance(a, Mapping)]
        failed = sum(a.get("outcome") not in {"succeeded", "in_flight"} for a in attempts)
        return int(value.get("provider_calls_used") or 0), failed

    def stop_reason(self, reserve_calls: int = 0) -> str | None:
        used, failed = self.provider_counts()
        if used + reserve_calls > self.call_limit:
            return f"call_limit:{used}/{self.call_limit}"
        if failed + self.run_retries >= self.failure_limit:
            return f"failure_limit:{failed}+{self.run_retries}/{self.failure_limit}"
        return None

    def record(self, row: Mapping[str, object]) -> None:
        with self.lock:
            self.done.append(dict(row))
            used, failed = self.provider_counts()
            (self.out_dir / "progress.json").write_text(json.dumps({
                "runs_finished": len(self.done), "runs_failed": sum(bool(r.get("failed")) for r in self.done),
                "run_retries": self.run_retries, "provider_calls_used": used, "provider_failed_attempts": failed,
                "call_limit": self.call_limit, "failure_limit": self.failure_limit, "runs": self.done},
                ensure_ascii=False, indent=1), encoding="utf-8")


def export_package(repository: Path, ref: str, package_path: str, destination: Path) -> Path:
    """从 git 精确导出某提交的规格包目录（用于基线），不改工作区。"""
    import io
    import subprocess
    import tarfile
    data = subprocess.run(["git", "-C", str(repository), "archive", "--format=tar", ref, package_path],
                          check=True, capture_output=True).stdout
    destination.mkdir(parents=True, exist_ok=True)
    with tarfile.open(fileobj=io.BytesIO(data)) as archive:
        for member in archive.getmembers():
            if member.name.startswith("/") or ".." in Path(member.name).parts:
                raise ValueError("unsafe archive member")
        archive.extractall(destination)
    commit = subprocess.run(["git", "-C", str(repository), "rev-parse", ref], check=True,
                            capture_output=True, text=True).stdout.strip()
    (destination / "EXPORTED_FROM.json").write_text(json.dumps({"ref": ref, "commit": commit, "path": package_path}),
                                                    encoding="utf-8")
    return destination / package_path


def _load_run_records(directory: Path, cases: Sequence[CaseSpec], rounds: int) -> list[evaluation.RunRecord]:
    records = []
    for case in cases:
        for index in range(1, rounds + 1):
            run_dir = directory / case.case_id / f"run{index}"
            if (run_dir / "fields.json").is_file():
                timing = json.loads((run_dir / "timing.json").read_text(encoding="utf-8"))["summary"]
                fields = json.loads((run_dir / "fields.json").read_text(encoding="utf-8"))
                records.append(evaluation.RunRecord(
                    case.case_id, index, {k: evaluation.FieldResult(v[0], v[1]) for k, v in fields.items()},
                    timing.get("wall_elapsed_ms"), timing["calls"], timing["timeouts"], timing["tokens_per_second_median"]))
            elif (run_dir / "failure.json").is_file():
                failure = json.loads((run_dir / "failure.json").read_text(encoding="utf-8"))
                records.append(evaluation.RunRecord(case.case_id, index, {}, failure["timing"].get("wall_elapsed_ms"),
                                                    failure["timing"]["calls"], failure["timing"]["timeouts"], None, True,
                                                    failure["exception"]))
    return records


def run_pairs(cases: Sequence[CaseSpec], *, versions: Mapping[str, object], service, out_dir: Path, rounds: int,
              adapter, workers: int, concurrency: int, ledger: Ledger, max_retries_per_run: int = 2,
              reserve_calls: int = 8) -> list[dict[str, object]]:
    """每轮同一案的各版本同时跑（负载一致，耗时比才公平），各案之间并行；已完成的运行跳过（续跑）。"""
    from concurrent.futures import ThreadPoolExecutor
    options = content_options(getattr(next(iter(versions.values())), "evaluation_manifest", None))
    prepared = {case.case_id: build_snapshots(case, options) for case in cases}  # 本地转换只做一次，串行
    jobs = [(index, case, name) for index in range(1, rounds + 1) for case in cases for name in versions]

    def one(job):
        index, case, name = job
        target = out_dir / name
        if (target / case.case_id / f"run{index}" / "fields.json").is_file():
            return {"version": name, "case_id": case.case_id, "run": index, "skipped": "already_done"}
        attempts = 0
        while True:
            reason = ledger.stop_reason(reserve_calls)
            if reason:
                row = {"version": name, "case_id": case.case_id, "run": index, "skipped": reason}
                ledger.record(row)
                return row
            record = run_case(versions[name], case, service, index, target, adapter=adapter,
                              concurrency=concurrency, snapshots=prepared[case.case_id]).record
            row = {"version": name, "case_id": case.case_id, "run": index, "failed": record.failed,
                   "failure": record.failure, "elapsed_ms": record.elapsed_ms, "calls": record.calls,
                   "timeouts": record.timeouts, "retries": attempts}
            if not record.failed or attempts >= max_retries_per_run:
                ledger.record(row)
                return row
            attempts += 1
            with ledger.lock:
                ledger.run_retries += 1

    with ThreadPoolExecutor(max_workers=max(1, workers)) as pool:
        rows = list(pool.map(one, jobs))
    for name in versions:
        directory = out_dir / name
        directory.mkdir(parents=True, exist_ok=True)
        save_records(directory, _load_run_records(directory, cases, rounds))
    return rows


class RoutedFixtureService:
    """零 Provider：按提示词中出现的样本文件名找案，每次运行从头取该案回答序列（线程本地）。"""

    capabilities = frozenset({"ai.text.generate"})
    provider_call_cost = 0

    def __init__(self, cases: Sequence[CaseSpec], answers: Mapping[str, Sequence[object]]):
        import threading
        self.cases, self.answers, self.local = list(cases), answers, threading.local()

    def generate_text(self, request):
        queue = getattr(self.local, "queue", None)
        if queue is None:
            case = next(c.case_id for c in self.cases if any(p.name in request.prompt for p, _ in c.materials))
            queue = self.local.queue = FixtureService(self.answers[case])
        response = queue.generate_text(request)
        if not queue._answers:
            self.local.queue = None
        return response


def _adapter(spec: str):
    module, _, name = spec.partition(":")
    return getattr(importlib.import_module(module), name)


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="eval_runner")
    sub = parser.add_subparsers(dest="command", required=True)
    run = sub.add_parser("run")
    run.add_argument("--cases", type=Path, required=True)
    run.add_argument("--runs", type=int, default=3)
    run.add_argument("--package-dir", type=Path, required=True)
    run.add_argument("--adapter", required=True)
    run.add_argument("--provider", required=True, help="fixture:<answers.json> | app-config")
    run.add_argument("--call-budget", type=int, default=0)
    run.add_argument("--out", type=Path, required=True)
    run.add_argument("--dry-run", action="store_true")
    pair = sub.add_parser("pair", help="候选与基线成对并行评测（推荐）")
    pair.add_argument("--cases", type=Path, required=True)
    pair.add_argument("--rounds", type=int, default=3)
    pair.add_argument("--candidate-dir", type=Path, required=True)
    pair.add_argument("--baseline-dir", type=Path, required=True)
    pair.add_argument("--adapter", required=True)
    pair.add_argument("--provider", required=True, help="fixture:<answers.json> | app-config")
    pair.add_argument("--call-limit", type=int, default=0, help="整次评测物理调用硬上限（真实 Provider 必填）")
    pair.add_argument("--failure-limit", type=int, default=120)
    pair.add_argument("--workers", type=int, default=12)
    pair.add_argument("--out", type=Path, required=True)
    export = sub.add_parser("export-package", help="从 git 精确导出基线规格包")
    export.add_argument("--repository", type=Path, required=True)
    export.add_argument("--ref", required=True)
    export.add_argument("--path", required=True)
    export.add_argument("--out", type=Path, required=True)
    scoring = sub.add_parser("score")
    scoring.add_argument("--out", type=Path, required=True)
    scoring.add_argument("--gold", type=Path)
    scoring.add_argument("--baseline", type=Path)
    scoring.add_argument("--key-fields", default="")
    scoring.add_argument("--title", default="识别抽取评测报告")
    args = parser.parse_args(argv)
    if args.command == "export-package":
        print(export_package(args.repository, args.ref, args.path, args.out))
        return 0
    if args.command == "pair":
        cases = load_cases(args.cases)
        versions = {"candidate": load_package(args.candidate_dir)[0], "baseline": load_package(args.baseline_dir)[0]}
        args.out.mkdir(parents=True, exist_ok=True)
        if args.provider.startswith("fixture:"):
            answers = json.loads(Path(args.provider[len("fixture:"):]).read_text(encoding="utf-8"))
            service, concurrency, limit = RoutedFixtureService(cases, answers), 1, args.call_limit or 10 ** 6
        elif args.provider == "app-config":
            if args.call_limit <= 0:
                raise SystemExit("--call-limit is required for a real Provider run (user authorization first)")
            service, concurrency = app_config_service(args.call_limit,
                                                      getattr(versions["candidate"], "evaluation_manifest", None))
            limit = args.call_limit
        else:
            raise SystemExit("unknown provider")
        ledger = Ledger(args.out, call_limit=limit, failure_limit=args.failure_limit, service=service)
        rows = run_pairs(cases, versions=versions, service=service, out_dir=args.out, rounds=args.rounds,
                         adapter=_adapter(args.adapter), workers=args.workers, concurrency=concurrency, ledger=ledger)
        used, failed = ledger.provider_counts()
        limited = [r for r in rows if str(r.get("skipped", "")).startswith(("call_limit", "failure_limit"))]
        summary = {"runs": len(rows), "failed": sum(bool(r.get("failed")) for r in rows), "skipped_for_limits": limited,
                   "provider_calls_used": used, "provider_failed_attempts": failed, "run_retries": ledger.run_retries}
        (args.out / "summary.json").write_text(json.dumps(summary, ensure_ascii=False, indent=1), encoding="utf-8")
        print(json.dumps({**summary, "skipped_for_limits": len(limited)}, ensure_ascii=False))
        return 0
    if args.command == "score":
        report = score(args.out, gold=json.loads(args.gold.read_text(encoding="utf-8")) if args.gold else None,
                       key_fields=[k for k in args.key_fields.split(",") if k],
                       baseline_report=json.loads(args.baseline.read_text(encoding="utf-8")) if args.baseline else None,
                       title=args.title)
        print(json.dumps(report["summary"], ensure_ascii=False))
        return 0
    cases = load_cases(args.cases)
    package, descriptor = load_package(args.package_dir)
    adapter = _adapter(args.adapter)
    for case in cases:
        for path, _ in case.materials:
            if not path.is_file():
                raise SystemExit(f"missing sample: {path}")
    if args.dry_run:
        # 只做本地解析（含 .xls 转换），不调用模型：确认样本可读并给出送模字数。
        options = content_options(getattr(package, "evaluation_manifest", None))
        plan = []
        for case in cases:
            snapshots = build_snapshots(case, options)
            plan.append({"case_id": case.case_id, "files": len(snapshots),
                         "text_characters": sum(len(p.text or "") for s in snapshots for p in s.content_view.parts),
                         "images": sum(p.binary is not None for s in snapshots for p in s.content_view.parts)})
        print(json.dumps({"runs_per_case": args.runs, "package": descriptor.package_version,
                          "package_dir": str(args.package_dir), "cases": plan}, ensure_ascii=False))
        return 0
    args.out.mkdir(parents=True, exist_ok=True)
    records = []
    if args.provider.startswith("fixture:"):
        answers = json.loads(Path(args.provider[len("fixture:"):]).read_text(encoding="utf-8"))
        for case in cases:
            for index in range(1, args.runs + 1):
                records.append(run_case(package, case, FixtureService(answers[case.case_id]), index, args.out, adapter=adapter).record)
    elif args.provider == "app-config":
        if args.call_budget <= 0:
            raise SystemExit("--call-budget is required for a real Provider run (user authorization first)")
        service, concurrency = app_config_service(args.call_budget, getattr(package, "evaluation_manifest", None))
        for index in range(1, args.runs + 1):
            for case in cases:
                records.append(run_case(package, case, service, index, args.out, adapter=adapter, concurrency=concurrency).record)
                save_records(args.out, records)
    else:
        raise SystemExit("unknown provider")
    save_records(args.out, records)
    print(json.dumps({"runs": len(records), "failed": sum(r.failed for r in records)}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
