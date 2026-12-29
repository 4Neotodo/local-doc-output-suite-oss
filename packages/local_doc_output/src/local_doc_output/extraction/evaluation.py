"""评测与门禁（识别抽取路线 v1.1 第 6 节第 8、9 项）。

固定样本集，每案多跑几次，按字段计分：
- 正确（correct）、缺失（missing）、误填（wrong）、正确留空（correct_empty）、冲突（conflict）；
- 静默错误：误填或缺失，而该字段状态仍是“通过”（程序没有提示）。关键字段静默错误为 0
  才允许进入验收；
- 待复核率、跨次波动（同一字段跨次取值不同的比例）、调用数、耗时；
- 耗时与基线的比值和当次输出速度：输出速度正常而耗时超过基线 1.5 倍，按代码退化查原因；
  输出速度明显下降（低于基线 0.7 倍）注明“模型慢”，不算退化。

没有金标准时仍可算跨次波动、待复核率和耗时；准确率与静默错误需要金标准（须来自已确认的
真实或脱敏样本，不得用期望输出反推）。
"""
from __future__ import annotations

import json
import statistics
from collections import Counter
from dataclasses import dataclass, field
from typing import Iterable, Mapping, Sequence

from .evidence import normalize_text

CORRECT, MISSING, WRONG, CORRECT_EMPTY, CONFLICT = "correct", "missing", "wrong", "correct_empty", "conflict"
SCORES = (CORRECT, MISSING, WRONG, CORRECT_EMPTY, CONFLICT)
REGRESSION_RATIO = 1.5
SLOW_MODEL_RATIO = 0.7


@dataclass(frozen=True, slots=True)
class FieldResult:
    value: str | None
    status: str = "passed"  # passed | review | missing | conflict


@dataclass
class RunRecord:
    case_id: str
    run_index: int
    fields: dict[str, FieldResult]
    elapsed_ms: int | None = None
    calls: int | None = None
    timeouts: int | None = None
    tokens_per_second_median: float | None = None
    failed: bool = False
    failure: str | None = None


def _empty(value: object) -> bool:
    return value is None or normalize_text(value) == ""


def score_field(expected: object, actual: FieldResult | None) -> str:
    actual = actual or FieldResult(None, "missing")
    if actual.status == "conflict":
        return CONFLICT
    if _empty(expected):
        return CORRECT_EMPTY if _empty(actual.value) else WRONG
    if _empty(actual.value):
        return MISSING
    return CORRECT if _same(actual.value, expected) else WRONG


def _same(actual: object, expected: object) -> bool:
    """数值按大小比较（0 与 0.00 相等），其他按回读口径的文字比较。"""
    try:
        from decimal import Decimal
        return Decimal(str(actual).replace(",", "")) == Decimal(str(expected).replace(",", ""))
    except Exception:
        return normalize_text(actual) == normalize_text(expected)


def is_silent(score: str, actual: FieldResult | None) -> bool:
    status = (actual.status if actual else "missing")
    return score in {WRONG, MISSING} and status == "passed"


@dataclass
class CaseReport:
    case_id: str
    runs: int
    failed_runs: int
    scores: dict[str, int]
    silent_errors: int
    key_silent_errors: int
    review_rate: float | None
    variance: float | None
    unstable_fields: list[str]
    elapsed_ms: list[int]
    elapsed_median_ms: float | None
    baseline_elapsed_ms: float | None
    elapsed_ratio: float | None
    tokens_per_second_median: float | None
    baseline_tokens_per_second: float | None
    timing_verdict: str
    calls: list[int]
    timeouts: int
    silent_detail: list[dict[str, object]] = field(default_factory=list)

    def to_dict(self) -> dict[str, object]:
        return dict(self.__dict__)


def _median(values: Iterable[float]) -> float | None:
    values = [v for v in values if isinstance(v, (int, float))]
    return round(statistics.median(values), 1) if values else None


def timing_verdict(ratio: float | None, speed: float | None, baseline_speed: float | None) -> str:
    if ratio is None:
        return "no_baseline"
    if speed is not None and baseline_speed and speed < baseline_speed * SLOW_MODEL_RATIO:
        return "model_slow" if ratio > 1 else "ok_model_slow"
    if ratio > REGRESSION_RATIO:
        return "code_regression_suspect"
    return "ok" if ratio <= 1.0 else "slower_within_tolerance"


def evaluate_case(case_id: str, runs: Sequence[RunRecord], gold: Mapping[str, object] | None = None, *,
                  key_fields: Iterable[str] = (), baseline: Mapping[str, object] | None = None) -> CaseReport:
    ok_runs = [r for r in runs if not r.failed]
    keys = set(key_fields)
    scores: Counter[str] = Counter()
    silent = key_silent = 0
    silent_detail: list[dict[str, object]] = []
    if gold is not None:
        for run in ok_runs:
            for path, expected in gold.items():
                actual = run.fields.get(path)
                score = score_field(expected, actual)
                scores[score] += 1
                if is_silent(score, actual):
                    silent += 1
                    is_key = path in keys or any(path.endswith("." + k) for k in keys)
                    key_silent += is_key
                    silent_detail.append({"run": run.run_index, "path": path, "score": score, "key": is_key,
                                          "expected": expected, "actual": actual.value if actual else None})
    paths = sorted({p for r in ok_runs for p in r.fields} | set(gold or {}))
    unstable = [p for p in paths if len({normalize_text((r.fields.get(p) or FieldResult(None)).value) for r in ok_runs}) > 1]
    statuses = [f.status for r in ok_runs for f in r.fields.values()]
    elapsed = [r.elapsed_ms for r in runs if isinstance(r.elapsed_ms, int)]
    median_elapsed = _median(elapsed)
    speed = _median(r.tokens_per_second_median for r in ok_runs)
    base_elapsed = (baseline or {}).get("elapsed_median_ms")
    base_speed = (baseline or {}).get("tokens_per_second_median")
    ratio = round(median_elapsed / base_elapsed, 2) if median_elapsed and base_elapsed else None
    return CaseReport(case_id, len(runs), len(runs) - len(ok_runs), {k: scores.get(k, 0) for k in SCORES},
                      silent, key_silent,
                      round(sum(s == "review" for s in statuses) / len(statuses), 3) if statuses else None,
                      round(len(unstable) / len(paths), 3) if paths and len(ok_runs) > 1 else None,
                      unstable, elapsed, median_elapsed, base_elapsed, ratio, speed, base_speed,
                      timing_verdict(ratio, speed, base_speed),
                      [r.calls for r in runs if isinstance(r.calls, int)], sum(r.timeouts or 0 for r in runs), silent_detail)


def evaluate(runs: Sequence[RunRecord], gold: Mapping[str, Mapping[str, object]] | None = None, *,
             key_fields: Iterable[str] = (), baseline: Mapping[str, Mapping[str, object]] | None = None) -> dict[str, object]:
    by_case: dict[str, list[RunRecord]] = {}
    for run in runs:
        by_case.setdefault(run.case_id, []).append(run)
    keys = tuple(key_fields)
    cases = [evaluate_case(case, rows, (gold or {}).get(case), key_fields=keys, baseline=(baseline or {}).get(case))
             for case, rows in sorted(by_case.items())]
    total = Counter()
    for case in cases:
        total.update(case.scores)
    scored = sum(total[k] for k in SCORES)
    variances = [c.variance for c in cases if c.variance is not None]
    ratios = [c.elapsed_ratio for c in cases if c.elapsed_ratio is not None]
    summary = {
        "cases": len(cases), "runs": len(runs), "failed_runs": sum(c.failed_runs for c in cases),
        "scores": {k: total[k] for k in SCORES},
        "field_accuracy": round((total[CORRECT] + total[CORRECT_EMPTY]) / scored, 4) if scored else None,
        "silent_errors": sum(c.silent_errors for c in cases),
        "key_silent_errors": sum(c.key_silent_errors for c in cases),
        "variance_mean": round(statistics.mean(variances), 4) if variances else None,
        "elapsed_ratio_median": _median(ratios),
        "timing_verdicts": dict(Counter(c.timing_verdict for c in cases)),
        "gate_key_silent_zero": all(c.key_silent_errors == 0 for c in cases) if gold else None,
    }
    return {"summary": summary, "cases": [c.to_dict() for c in cases]}


def baseline_from_report(report: Mapping[str, object]) -> dict[str, dict[str, object]]:
    """把一份评测报告转成下一次评测的耗时基线：每案耗时中位数与输出速度中位数。"""
    return {c["case_id"]: {"elapsed_median_ms": c["elapsed_median_ms"],
                           "tokens_per_second_median": c["tokens_per_second_median"]}
            for c in report.get("cases", []) if isinstance(c, Mapping)}


def compare_reports(candidate: Mapping[str, object], baseline: Mapping[str, object]) -> dict[str, object]:
    """候选相对基线：跨次波动是否下降、静默错误、耗时比。"""
    c, b = candidate["summary"], baseline["summary"]
    return {
        "variance_candidate": c.get("variance_mean"), "variance_baseline": b.get("variance_mean"),
        "variance_decreased": (c.get("variance_mean") is not None and b.get("variance_mean") is not None
                               and c["variance_mean"] < b["variance_mean"]),
        "silent_errors_candidate": c.get("silent_errors"), "silent_errors_baseline": b.get("silent_errors"),
        "key_silent_zero": c.get("key_silent_errors") == 0 if c.get("key_silent_errors") is not None else None,
        "elapsed_ratio_median": c.get("elapsed_ratio_median"),
    }


def render_markdown(report: Mapping[str, object], *, title: str = "识别抽取评测报告") -> str:
    s = report["summary"]
    lines = [f"# {title}", "",
             f"- 样本 {s['cases']} 案，运行 {s['runs']} 次，失败 {s['failed_runs']} 次",
             f"- 字段计分：" + "，".join(f"{k} {v}" for k, v in s["scores"].items()),
             f"- 字段准确率：{s['field_accuracy']}；静默错误 {s['silent_errors']}（关键字段 {s['key_silent_errors']}）",
             f"- 跨次波动均值：{s['variance_mean']}；耗时比中位数：{s['elapsed_ratio_median']}；"
             f"耗时判定：{json.dumps(s['timing_verdicts'], ensure_ascii=False)}", "",
             "| 案 | 次数 | 失败 | 静默错误 | 待复核率 | 波动 | 耗时中位(秒) | 基线(秒) | 比值 | token/秒 | 判定 |",
             "|---|---|---|---|---|---|---|---|---|---|---|"]
    for c in report["cases"]:
        sec = lambda v: "" if v is None else round(v / 1000, 1)
        lines.append(f"| {c['case_id']} | {c['runs']} | {c['failed_runs']} | {c['silent_errors']} | {c['review_rate']} | "
                     f"{c['variance']} | {sec(c['elapsed_median_ms'])} | {sec(c['baseline_elapsed_ms'])} | {c['elapsed_ratio']} | "
                     f"{c['tokens_per_second_median']} | {c['timing_verdict']} |")
    return "\n".join(lines) + "\n"
