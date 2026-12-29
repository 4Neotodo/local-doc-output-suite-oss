"""月结拖车费核对：包入口（basis_rule_spec §1 总流程）。

基础档复用或整理 → 账单识别 → 出货关联 → 校验 1 → 预审核 → 校验 2 → 分摊 → 候选数据 → 三项交付物渲染。
三项交付物各占正式输出下的一个目录（目录名即交付物显示名），按目的分别保存：明细表、请款单，
尚未导出的整理稿可随批次保存。保存由内核完成，不调用模型。

本模块只做编排和汇总提示；识别、关联、预审核的模型调用与程序校验在各自模块中。
"""
from __future__ import annotations

import json
import re
import time
from concurrent.futures import ThreadPoolExecutor
from dataclasses import asdict
from datetime import datetime, timezone
from decimal import Decimal
from pathlib import Path

from local_doc_output.ai_structuring import AI_TEXT_GENERATION_CAPABILITY
from local_doc_output.phase_b.errors import WorkspaceContractError
from local_doc_output.phase_b.runtime import CandidateArtifact, PackageExecutionResult
from local_doc_output.phase_b.user_notices import notice as user_notice, report as notice_report, source_location

from .notices import make
from . import candidate as candidate_io
from . import allocation, prereview, recognition, shipment_link
from .allocation import ConservationError
from .basis import BasisError, basis_key, organize_basis, ordered
from .basis_workbook import DIGEST_FILENAME, cache_basis, read_cached_basis, read_stored_basis, render_digest
from .detail_workbook import detail_filename, render_detail_workbook
from .issue_groups import groups
from .facts import build_fact_book, parse_ref
from .recognition import StageFailure, money_text
from .request_forms import render_request_forms

SPEC_VERSION = "human_spec v1.9／basis_rule_spec v1.3"
# 人类规格 §5.2，只用出货关联核定的简称。
DEFAULT_WEIGHT_UNITS = {"运输商甲": "千克", "运输商丙": "千克", "运输商乙": "吨"}


def _fill_weight_units(result):
    unit = DEFAULT_WEIGHT_UNITS.get(result.bill["vendor"]["short"])
    if unit:
        for row in result.rows:
            fields = row["fields"]
            source = fields.get("weight_unit", {})
            if fields.get("weight", {}).get("v") and not source.get("v") and not source.get("ref"):
                fields["weight_unit"] = {"v": unit, "ref": None}

BILLS, SHIPMENT, BASIS = "monthly_bills", "shipment_record", "basis_user"
DETAIL_ID, FORMS_ID, DIGEST_ID = "fee_audit_workbook", "payment_requests", "basis_ai_digest"
_CELL = re.compile(r"[A-Z]{1,3}[1-9][0-9]*(?::[A-Z]{1,3}[1-9][0-9]*)?")
# 识别校验 1 写入 row_notes 的 7 种固定程序说明（recognition.py:499/526/535/544/560/573/576）：
# 送模 row_notes 原样不动；仅在全部预审核调用结束后，由 _apply_review_for_display 整条匹配转为展示句。
_FIELD_LABELS = {**dict(shipment_link.ROW_FIELDS), **dict(prereview.FIELD_LABELS)}
_DOC_REF_LABELS = {
    "doc.vendor.full_ref": "出账方全称",
    "doc.vendor.short_ref": "出账方简称",
    "doc.to_ref": "TO／客户",
    "doc.period_ref": "账期",
    "doc.currency.ref": "币种",
    "doc.total_ref": "整单合计",
}
_DOC_NOTE_REF_RE = re.compile(r"^doc\.notes\[\d+\]\.ref$")
_DOC_ACCOUNT_REF_RE = re.compile(r"^doc\.accounts\[\d+\]\.(name_ref|bank_ref|no_ref|covers_ref)$")
_DOC_ACCOUNT_LABELS = {
    "name_ref": "收款账户的户名",
    "bank_ref": "收款账户的开户行",
    "no_ref": "收款账户的账号",
    "covers_ref": "收款账户的适用范围",
}
_INTERNAL_FEE_ID_RE = re.compile(r"^(?:(?:[FB]\d+\.)?r\d+\.f\d+|f\d+|None)$")
_ROW_NOTE_PATTERNS = (
    ("doc", re.compile(r"^整单信息 (doc\.\S+) 出处无法核对（.*）$", re.S)),
    ("row", re.compile(r"^业务行位置无法核对（.*）$", re.S)),
    ("field", re.compile(r"^字段 ([a-z_]+) 出处无法核对（.*）$", re.S)),
    ("fee", re.compile(r"^费用 (.+?) 金额出处无法核对（.*）$", re.S)),
    ("subtotal", re.compile(r"^账单小计出处无法核对（.*）$", re.S)),
    ("instr_amount", re.compile(r"^(报关|非报关)后附金额出处无法核对（.*），按未写明处理$", re.S)),
    ("instr_ref", re.compile(r"^(报关|非报关)后附指示出处无法核对（.*）$", re.S)),
)


class PackageBlocked(RuntimeError):
    """技术上无法形成可用候选（人类规格 §9）：本次运行停止，用户看到的说明即 message。"""


class MonthlyTruckingFeeAuditPackage:
    def __init__(self, descriptor):
        self.descriptor = descriptor

    # 内核在运行失败时取用户说明（runtime._package_failure_feedback）
    def describe_failure(self, error: Exception) -> str | None:
        if isinstance(error, PackageBlocked):
            return str(error)
        if isinstance(error, BasisError):
            if error.step == "读取":
                detail = error.reason.removeprefix("基础档无法读取：")
                return f"基础档无法读取（{detail}），本次没有生成结果，也没有用以前的结果代替。请检查文件后重试。"
            return "整理基础档时智能服务未正常返回，本次没有生成结果，也没有用以前的结果代替。请稍后重试。"
        if isinstance(error, StageFailure):
            return "智能服务返回的内容不完整，本次没有生成结果，请稍后重试。"
        if isinstance(error, ConservationError):
            return "金额合计核对不一致，属于程序异常，本次没有生成结果，请联系维护人员排查。"
        return None

    def execute(self, context) -> PackageExecutionResult:
        run = _Run(context, self.descriptor)
        return run.execute()


class _Run:
    def __init__(self, context, descriptor):
        self.context = context
        self.descriptor = descriptor
        services = context.services.services
        self.ai = services.get(AI_TEXT_GENERATION_CAPABILITY)
        self.concurrency = max(1, int(services.get("run.model_concurrency") or 1))
        self.records: list[recognition.CallRecord] = []
        self.timings: dict[str, int] = {}
        self._shipment_header_row: str | None = None

    def _timed(self, stage: str, started: float) -> None:
        self.timings[stage] = round((time.monotonic() - started) * 1000)

    def execute(self) -> PackageExecutionResult:
        context = self.context
        snapshots = list(context.material_snapshots)
        bills = sorted((s for s in snapshots if s.material_id == BILLS), key=lambda s: (s.source_name, s.sha256))
        ships = [s for s in snapshots if s.material_id == SHIPMENT]
        basis_snaps = [s for s in snapshots if s.material_id == BASIS]
        if len(ships) != 1:
            raise PackageBlocked("需要且只能选择一份出货记录表。")
        if self.ai is None:
            raise PackageBlocked("还没有设置智能服务，请先在应用中设置后重试。")

        # ② 基础档：复用或整理（起稿＋审稿定稿）
        started = time.monotonic()
        outcome, digest = self._prepare_basis(basis_snaps)
        self._timed("基础档", started)

        # ① 事实块：账单 F1…Fn（按文件名），出货记录 Fn+1
        started = time.monotonic()
        book = build_fact_book([*bills, ships[0]])
        ship_id = book.files[-1].file_id
        if book.file(ship_id).error_code is not None:
            raise PackageBlocked("出货记录表无法读取，请检查文件是否损坏或被加密后重试。")
        readable = [item.file_id for item in book.files[:-1] if item.error_code is None]
        unreadable = [item for item in book.files[:-1] if item.error_code is not None]
        if not readable:
            raise PackageBlocked("所选账单全部无法读取，本次没有生成结果，请检查文件后重试。")
        self._timed("事实块", started)

        # ③ 账单识别（每文件一次，并行）＋校验 1
        started = time.monotonic()
        with ThreadPoolExecutor(min(self.concurrency, len(readable))) as pool:
            results = list(pool.map(lambda file_id: recognition.recognize_file(self.ai, book, file_id, records=self.records),
                                    readable))
        self._timed("账单识别", started)
        if not any(item.bill is not None and item.rows for item in results):
            raise PackageBlocked("所选账单里没有识别出月结费用行，本次没有生成结果，请确认选的是月结账单。"
                                 + _ignored_text(results, unreadable))

        # ④ 出货关联（每批一次）
        started = time.monotonic()
        link_answer, link_problems = shipment_link.link(self.ai, book, ship_id, results, records=self.records)
        table = link_answer.get("table") if isinstance(link_answer, dict) else None
        self._shipment_header_row = table.get("header_row") if isinstance(table, dict) else None
        linked = shipment_link.apply_link(book, ship_id, results, link_answer, link_problems)
        self._timed("出货关联", started)
        valid = [item for item in results if item.bill is not None and item.file_id not in linked["ignored"]
                 and item.file_id not in linked["blocked"]]
        if not valid and linked["blocked"]:
            raise PackageBlocked(self._blocked_feedback(results, linked["blocked"]))
        if not valid:
            raise PackageBlocked("所选账单核对出货记录后都不属于月结拖车费（已全部忽略），本次没有生成结果，请确认所选账单。"
                                 + _ignored_text(results, unreadable, linked["ignored"]))

        for item in valid:
            _fill_weight_units(item)
        # ⑥ 费用预审核（每有效账单一次，并行）＋⑦ 校验 2、分摊
        started = time.monotonic()
        rules, issues = outcome.candidate_rules(), outcome.candidate_issues()
        rule_ids = {rule["id"] for rule in rules}
        columns = linked["shipment"]["columns"]
        # 规则出处的基础档文件名取自整理稿自身记录的 sources（复用时同样可得），与规则 refs 的文件序号一致
        source_names = {item["file_id"]: item["source_name"] for item in (outcome.document or {}).get("sources", [])}
        with ThreadPoolExecutor(min(self.concurrency, len(valid))) as pool:
            outputs = list(pool.map(lambda item: prereview.review_bill(self.ai, item, columns, rules, issues,
                                                                       records=self.records,
                                                                       source_names=source_names), valid))
        for item, output in zip(valid, outputs):
            _apply_review_for_display(item, output, rule_ids)
        fragment = prereview.candidate_fragment(results, linked)
        self._timed("费用预审核", started)

        # ⑧ 候选数据与渲染
        started = time.monotonic()
        candidate = self._candidate(book, ship_id, results, linked, fragment, outcome, basis_snaps, unreadable)
        forms = render_request_forms(candidate)
        candidate["notices"] = _ordered(candidate["notices"] + forms.notices)
        detail_bytes = render_detail_workbook(candidate, fact_book=book, shipment_header_row=self._shipment_header_row)
        artifacts = self._write(candidate, detail_bytes, forms, digest)
        self._timed("渲染", started)
        return self._result(candidate, artifacts, forms, outcome)

    def _blocked_feedback(self, results, blocked):
        bills = [(item.source_name, blocked[item.file_id]) for item in results if item.file_id in blocked]
        summary = "所选月结账单均有行对不上出货记录，本次没有生成结果。"
        full = "\n".join([summary, *(shipment_link.blocked_message(name, issues) for name, issues in bills)])
        # 内核只接收至多 2000 字的失败提示；超长时通过本次运行报告保留每一行。
        if len(full) <= 2000:
            return full
        reports = self.context.workspace.run_root(self.context.run_id) / "reports"
        reports.mkdir(exist_ok=True)
        path = reports / "未输出账单行明细.txt"
        path.write_text(full, encoding="utf-8-sig")
        summary += (f"完整逐行原因已写入本次处理报告《{path.name}》。"
                    "请在账单文件名或对应行补写销售 Invoice 和日期后重新执行。")
        for name, issues in bills:
            line = f"\n{name}：{len(issues)} 行对不上出货记录。{issues[0]['text']}"
            if len(summary) + len(line) > 2000:
                line = f"\n{name}：{len(issues)} 行对不上出货记录。"
            if len(summary) + len(line) <= 2000:
                summary += line
        return summary

    def _prepare_basis(self, snapshots):
        if not snapshots:
            return organize_basis(snapshots, self.ai), None

        workspace = self.context.workspace
        key = basis_key(snapshots)
        saved = read_stored_basis(workspace.formal_output_current, key=key)
        cached = read_cached_basis(workspace, key)
        stored = saved or cached
        outcome = organize_basis(snapshots, self.ai, stored=stored)
        content = stored.content if stored else render_digest(outcome.document, outcome.book)
        if cached is None:
            try:
                cache_basis(workspace, key, content)
            except (OSError, WorkspaceContractError):
                if saved is None:
                    outcome.notices.append(make(
                        "一般", "报价整理稿没有自动留存", "报价和收费标准的整理稿没有自动留存，下次会重新整理一遍。",
                        action="保存结果时勾选“基础档AI整理”，下次就能直接用。"))
        return outcome, content if saved is None else None

    # ------------------------------------------------------------------ 候选数据

    def _candidate(self, book, ship_id, results, linked, fragment, outcome, basis_snaps, unreadable) -> dict:
        files = []
        status = {item.file_id: item for item in results}
        for fact_file in book.files[:-1]:
            item = status.get(fact_file.file_id)
            reason = None
            if fact_file.error_code is not None:
                reason = f"无法读取（{fact_file.error_code}）"
            elif fact_file.file_id in linked["ignored"]:
                reason = linked["ignored"][fact_file.file_id][0]
            elif item is not None and item.unrecognized:
                reason = "判为月结账单但没有识别出业务行，按无法识别处理"
            elif item is not None and item.role != recognition.MONTHLY:
                reason = f"账单识别判为{item.role}，不属于月结拖车账单"
            role = "忽略" if reason else "月结账单"
            if fact_file.file_id in linked["blocked"]:
                role = "未输出"
                reason = "\n".join(issue["text"] for issue in linked["blocked"][fact_file.file_id])
            files.append({"file_id": fact_file.file_id, "material_id": fact_file.material_id,
                          "source_name": fact_file.source_name, "sha256": fact_file.sha256,
                          "role": role, "ignored_reason": reason})
        ship = book.file(ship_id)
        files.append({"file_id": ship_id, "material_id": ship.material_id, "source_name": ship.source_name,
                      "sha256": ship.sha256, "role": "出货记录", "ignored_reason": None})
        for index, snap in enumerate(ordered(basis_snaps), start=1):
            files.append({"file_id": f"B{index}", "material_id": snap.material_id, "source_name": snap.source_name,
                          "sha256": snap.sha256, "role": "基础档", "ignored_reason": None})
        notices = [*outcome.notices, *fragment["notices"]]
        for fact_file in unreadable:
            notices.append(make("重要", "有文件没有处理", f"《{fact_file.source_name}》打不开，没有处理。",
                                action="请先重新执行一次；还是打不开的，再检查文件是否损坏或设了密码，换成能打开的。"))
        notices.extend(_summary_notices(fragment["rows"], fragment["bills"],
                                        {item["file_id"]: item["source_name"] for item in files}))
        return {
            "schema_version": candidate_io.SCHEMA_VERSION,
            "batch": {"batch_id": self.context.run_id,
                      "generated_at": datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds"),
                      "spec_version": SPEC_VERSION, "basis": outcome.candidate_basis()},
            "files": files,
            "rules": outcome.candidate_rules(),
            "rule_issues": outcome.candidate_issues(),
            "shipment": fragment["shipment"],
            "bills": fragment["bills"],
            "rows": fragment["rows"],
            "shared_fees": fragment["shared_fees"],
            "notices": _ordered(notices),
        }

    def _write(self, candidate, detail_bytes, forms, digest) -> list[CandidateArtifact]:
        root = Path(self.context.candidate_directory)
        names = {item.deliverable_id: item.display_name for item in self.context.manifest.deliverables}
        artifacts = []

        def put(deliverable_id: str, filename: str, content: bytes) -> None:
            path = root / names[deliverable_id] / filename
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(content)
            artifacts.append(CandidateArtifact(deliverable_id, path))

        put(DETAIL_ID, detail_filename(candidate), detail_bytes)
        for form in forms.forms:
            put(FORMS_ID, form.file_name, form.content)
        if digest is not None:
            put(DIGEST_ID, DIGEST_FILENAME, digest)
        # 中间数据：明细表与请款单都只从它渲染；放在候选目录根部，不是交付物
        (root / candidate_io.FILE_NAME).write_bytes(candidate_io.dumps(candidate))
        return artifacts

    # ------------------------------------------------------------------ 结果与报告

    def _result(self, candidate, artifacts, forms, outcome) -> PackageExecutionResult:
        names = {item.deliverable_id: item.display_name for item in self.context.manifest.deliverables}
        choices = []
        for deliverable_id in (DETAIL_ID, FORMS_ID, DIGEST_ID):
            files = [item.path.name for item in artifacts if item.deliverable_id == deliverable_id]
            if files:
                choices.append({"id": deliverable_id, "description": names[deliverable_id],
                                "source_name": "、".join(files) if len(files) <= 3 else f"{files[0]} 等 {len(files)} 个文件"})
        rows = candidate["rows"]
        no_rows = [row for row in rows if row["conclusion"] == "NO"]
        parts = [f"明细表 1 个", f"请款单 {len(forms.forms)} 张"]
        if any(item["id"] == DIGEST_ID for item in choices):
            parts.append("基础档AI整理稿 1 个")
        summary = (f"本次结果已生成：{'，'.join(parts)}。业务行 {len(rows)} 条，OK {len(rows) - len(no_rows)}、NO {len(no_rows)}。"
                   "可分别勾选保存，稍后再存另一项不会重新识别。")
        detail_lines = [summary, ""]
        for level in ("重要", "一般"):
            items = [item for item in candidate["notices"] if item["level"] == level]
            if items:
                detail_lines.append(f"【{level}】")
                detail_lines.extend(f"- {item['text']}{item.get('action', '')}" for item in items)
        by_stage: dict[str, dict] = {}
        for record in self.records:
            stage = by_stage.setdefault(record.stage, {"calls": 0, "reasks": 0, "input_tokens": 0, "output_tokens": 0,
                                                       "elapsed_ms": 0})
            stage["calls"] += 1
            stage["reasks"] += record.attempt > 0
            stage["input_tokens"] += record.input_tokens or 0
            stage["output_tokens"] += record.output_tokens or 0
            stage["elapsed_ms"] += record.elapsed_ms
        for call in outcome.calls:
            stage = by_stage.setdefault(f"基础档{call.step}", {"calls": 0, "reasks": 0, "input_tokens": 0,
                                                              "output_tokens": 0, "elapsed_ms": 0})
            stage["calls"] += 1
            stage["reasks"] += call.step == "审稿补正"
            stage["input_tokens"] += call.input_tokens or 0
            stage["output_tokens"] += call.output_tokens or 0
            stage["elapsed_ms"] += call.elapsed_ms
        diagnostics = {
            "row_selection": choices,
            "user_notices": self._user_notices(candidate, summary),
            "basis": {"status": outcome.status, "key": outcome.key,
                      "calls": [{"step": c.step, "model": c.model, "model_role": c.model_role,
                                 "input_tokens": c.input_tokens, "output_tokens": c.output_tokens,
                                 "elapsed_ms": c.elapsed_ms} for c in outcome.calls]},
            "stage_ms": self.timings,
            "by_stage": by_stage,
            "calls": [asdict(record) for record in self.records],
            "counts": {"rows": len(rows), "no_rows": len(no_rows), "forms": len(forms.forms),
                       "fees": sum(len(row["fees"]) for row in rows)},
        }
        return PackageExecutionResult(tuple(artifacts), None, summary, "\n".join(detail_lines), diagnostics)

    def _user_notices(self, candidate, overview) -> dict:
        names = {item["file_id"]: item["source_name"] for item in candidate["files"]}
        items = []
        for item in candidate["notices"]:
            sources = []
            for ref in item["refs"]:
                try:
                    parsed = parse_ref(ref)
                except ValueError:
                    continue
                # 共用提示合同要求 row 为正整数、cell_range 为纯单元格地址；不合的整份分级提示会被内核丢弃，
                # 界面退回纯文本（T11 查明：【一般】标题被排进上一条重要提示里）
                file = names.get(parsed.file_id, parsed.file_id)
                region = "批注" if parsed.comment else None
                if parsed.position.isdigit() and int(parsed.position) > 0:
                    sources.append(source_location(file, sheet=parsed.area, row=int(parsed.position), region=region))
                elif _CELL.fullmatch(parsed.position):
                    sources.append(source_location(file, sheet=parsed.area, cell_range=parsed.position, region=region))
                else:
                    sources.append(source_location(file, sheet=parsed.area, region=region))
            text = item["text"]
            items.append(user_notice(level="important" if item["level"] == "重要" else "general",
                                     category="recognition", kind="info", title=item.get("title") or "请核对",
                                     message=text, action=item.get("action", ""), sources=sources))
        return notice_report(items, overview=overview)


def _apply_review_for_display(item, output, rule_ids) -> None:
    """预审核调用结束后写入展示用结论：送模原文保留在 row_notes，展示侧单独使用通俗句，并为分摊提供账单文件名。"""
    def display_note(note: str) -> str:
        if note == shipment_link.PAYER_REF_PROMPT_NOTE:
            return shipment_link.PAYER_REF_DISPLAY_NOTE
        for kind, pattern in _ROW_NOTE_PATTERNS:
            match = pattern.fullmatch(note)
            if match is None:
                continue
            if kind == "doc":
                key = match[1]
                if key in _DOC_REF_LABELS:
                    label = _DOC_REF_LABELS[key]
                elif _DOC_NOTE_REF_RE.fullmatch(key):
                    label = "整单备注"
                elif am := _DOC_ACCOUNT_REF_RE.fullmatch(key):
                    return f"{_DOC_ACCOUNT_LABELS[am[1]]}出处在原件中核对不到"
                else:
                    label = "整单信息"
                return f"{label}的出处在原件中核对不到"
            if kind == "row":
                return "该业务行在原件中的位置核对不到"
            if kind == "field":
                label = _FIELD_LABELS.get(match[1], "该字段")
                return f"{label}的出处在原件中核对不到"
            if kind == "fee":
                raw_item = match[1]
                fee_label = "费用项" if _INTERNAL_FEE_ID_RE.fullmatch(raw_item) else raw_item
                return f"{fee_label}的金额出处在原件中核对不到"
            if kind == "subtotal":
                return "账单小计的出处在原件中核对不到"
            if kind == "instr_amount":
                return f"{match[1]}费用的后附金额出处在原件中核对不到，按未写明处理"
            if kind == "instr_ref":
                return f"{match[1]}费用的后附指示出处在原件中核对不到"
        return note

    saved_notes = item.row_notes
    item.row_notes = {
        rid: [display_note(note) for note in notes]
        for rid, notes in saved_notes.items()
    }
    try:
        with allocation.bill_source_context(item.source_name):
            prereview.apply_review(item, output, rule_ids)
    finally:
        item.row_notes = saved_notes


def _ordered(notices: list[dict]) -> list[dict]:
    seen, result = set(), []
    for item in sorted(notices, key=lambda notice: notice["level"] != "重要"):
        key = (item["level"], item["text"])
        if key not in seen:
            seen.add(key)
            result.append(item)
    return result


def _ignored_text(results, unreadable, ignored=None) -> str:
    names = [item.source_name for item in unreadable]
    names += [item.source_name for item in results if item.bill is None or (ignored and item.file_id in ignored)]
    return f"（已忽略：{'、'.join(names)}）" if names else ""


def _summary_notices(rows: list[dict], bills: list[dict] | None = None, names: dict[str, str] | None = None) -> list[dict]:
    """人类规格 §9 的汇总提示：NO 数量及金额、付款抬头或收款账户未定、账单未写币种、出货对应为候选。"""
    notices = []
    no_rows = [row for row in rows if row["conclusion"] == "NO"]
    if no_rows:
        totals: dict[str, Decimal] = {}
        for row in no_rows:
            for fee in row["fees"]:
                if fee["amount"] is not None:
                    key = fee["currency"]["v"]
                    totals[key] = totals.get(key, Decimal(0)) + Decimal(fee["amount"])
        amount = "、".join(f"{money_text(value)} {key}" for key, value in totals.items()) or "无可核对金额"
        notices.append(make("重要", "有费用标成了 NO",
                            f"{len(rows)} 行里有 {len(no_rows)} 行标成了 NO，涉及原账单金额 {amount}。不影响保存。",
                            action="请看明细表的“审核意见”，逐行确认。"))
    unpaid = [row for row in rows if not row["payers"] and
              any(Decimal(item["amount"]) != 0 for item in row["allocations"])]
    if unpaid:
        notices.append(make("重要", "付款抬头没有确定", "付款抬头未能确定，已单列“付款抬头待定”请款单：" + _row_list(unpaid) + "。",
                            action="请在出货记录的【报关】栏补上抬头，再重新执行。"))
    names = names or {}
    context = {"bills": bills or [], "rows": rows, "names": names}
    notices.extend(issue.notice() for issue in groups(context, rows)
                   if issue.kind in ("account", "factory", "invoice", "candidate", "weight", "date", "row", "receipt"))
    # 账单完全没写币种的按人民币处理（[U，2026-11-19 裁决]）
    assumed: dict[str, int] = {}
    for row in rows:
        if any(fee["currency"].get("assumed") for fee in row["fees"]):
            assumed[row["bill_id"]] = assumed.get(row["bill_id"], 0) + 1
    if assumed:
        listed = "、".join(f"《{names.get(bill_id, bill_id)}》（涉及 {count} 行）" for bill_id, count in assumed.items())
        notices.append(make("一般", "账单没有写币种", f"{listed}没有写币种，按人民币算的。"))
    return notices


def _row_list(rows: list[dict]) -> str:
    labels = []
    for row in rows:
        invoice = row["fields"].get("invoice", {}).get("v")
        container = row["fields"].get("container", {}).get("v")
        label = invoice or "无发票号"
        if container:
            label += f"／{container}"
        if label not in labels:
            labels.append(label)
    return "、".join(labels[:8]) + (f" 等 {len(labels)} 项" if len(labels) > 8 else "")
