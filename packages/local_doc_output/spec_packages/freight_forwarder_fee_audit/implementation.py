"""通过 Phase B 内核识别、关联、审价和保存货代费候选。"""
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
from dataclasses import asdict
from datetime import date, datetime
from decimal import Decimal
import time

from local_doc_output.ai_structuring import AI_TEXT_GENERATION_CAPABILITY
from local_doc_output.phase_b.runtime import CandidateArtifact, PackageExecutionResult

from .allocation import ConservationError
from .audit import _duplicates, audit_bills
from .basis import basis_key, organize_basis
from .basis_workbook import DIGEST_FILENAME, cache_basis, read_cached_basis, read_stored_basis, render_digest
from .candidate import (
    FILE_NAME, ShipmentHeaderObserver, attach_shipment_headers,
    build_user_notices_report, dumps, excluded_action, excluded_message, order_notices,
)
from .facts import XLSX_MEDIA_TYPE, build_fact_book
from .outputs import render_all_outputs
from .recognition import StageFailure, compact, money_text, recognize_bill
from .shipment_link import link_shipments
from .notices import full_text, merge, notice, with_name
from .vendor_short import attach_vendor_shorts

BILLS, SHIPMENT, BASIS = "forwarder_bills", "shipment_record", "basis_user"
AUDIT, PAYMENT, DIGEST = "fee_audit_workbook", "payment_requests", "basis_ai_digest"


class PackageBlocked(RuntimeError):
    pass


def _select_bill_number(bill):
    """仅在核价后使用本票已核实的出货原值，保留所选号码的原文与位置。"""
    own = {compact(value).replace(" ", "") for value in (*bill["pis"], *bill["invoices"])}
    candidates = bill.pop("_number_candidates")
    bill["bill_no"] = next((item for item in candidates if compact(item["v"]).replace(" ", "") not in own),
                           {"v": None, "ref": None})


def _stored(workspace, snapshots):
    key = basis_key(snapshots)
    stored = read_stored_basis(getattr(workspace, "formal_output_current", None), key=key)
    return stored or read_cached_basis(workspace, key)


class FreightForwarderFeeAuditPackage:
    def __init__(self, descriptor):
        self.descriptor = descriptor

    def required_material_content(self, *, material_snapshots, state_bytes, workspace):
        references = [s for s in material_snapshots if s.material_id == BASIS]
        reused = references and _stored(workspace, references)
        return frozenset((s.material_id, s.source_name) for s in material_snapshots
                         if s.media_type != XLSX_MEDIA_TYPE and not (s.material_id == BASIS and reused))

    def describe_failure(self, error):
        if isinstance(error, PackageBlocked):
            return str(error)[:1900]
        if isinstance(error, StageFailure):
            return "智能服务返回的内容不完整或格式不对，本次未生成文件，请稍后重试。"
        if isinstance(error, ConservationError):
            return "本次费用分摊或金额汇总核对不一致，已停止生成文件，请核对原单金额后重试。"
        return None

    def execute(self, context):
        services = context.services.services
        service = services.get(AI_TEXT_GENERATION_CAPABILITY)
        concurrency = max(1, int(services.get("run.model_concurrency") or 1))
        generated = services.get("run.document_date")
        document_date = generated if isinstance(generated, date) else date.today()
        timings = {}

        def stage(name, func, *args, **kwargs):
            start = time.monotonic()
            result = func(*args, **kwargs)
            timings[name] = round((time.monotonic() - start) * 1000)
            return result

        files = list(context.material_snapshots)
        bills = sorted((f for f in files if f.material_id == BILLS), key=lambda f: (f.source_name, f.sha256))
        ships = [f for f in files if f.material_id == SHIPMENT]
        references = [f for f in files if f.material_id == BASIS]
        if service is None:
            raise PackageBlocked("暂时无法读取原单，请检查应用的智能服务设置后重试。")
        if not bills or len(ships) != 1:
            raise PackageBlocked("请选择至少一份货代原单和一份出货记录表，再开始核对。")
        stored = _stored(context.workspace, references) if references else None
        basis = stage("基础档", organize_basis, references, service, stored=stored,
                      concurrency=concurrency)
        digest = None
        if basis.status == "重新整理":  # 有资料没整理成时不保存整理稿，下次执行重新整理
            digest = render_digest(basis.document, basis.book)
            cache_basis(context.workspace, basis.key, digest)
        book = stage("事实块", build_fact_book, [*bills, ships[0]])
        ship = book.files[-1]
        if ship.error_code:
            raise PackageBlocked(f"无法读取出货记录表《{ship.source_name}》。请确认文件能打开后重新选择。")
        readable = [f for f in book.files[:-1] if not f.error_code]
        if not readable:
            names = "、".join(f"《{f.source_name}》" for f in book.files[:-1])
            raise PackageBlocked("重要｜无法读取选中的原单，未生成费用明细和请款单。"
                                 "请选择能打开的原单后重新执行。原单：" + names)
        records = []

        def identify(file):
            local = []
            try:
                bill = recognize_bill(service, book, file.file_id, records=local)
            except StageFailure:
                bill = None
            return bill, local

        def identify_all():
            with ThreadPoolExecutor(min(concurrency, len(readable))) as pool:
                return list(pool.map(identify, readable))

        answers = stage("原单识别", identify_all)
        recognized, incomplete = [], []
        for file, (bill, local) in zip(readable, answers):
            records.extend(local)
            if bill is None:
                incomplete.append({"bill_id": file.file_id, "source_name": file.source_name, "source_line": "文件",
                                   "reason": "原单没有读完整", "candidates": [], "user_location": "文件",
                                   "user_title": "有原单没有读完整",
                                   "user_message": "这份原单没有读完整，没有出请款单。",
                                   "user_action": "请重新执行一次；还是这样的，请手工处理这份原单。"})
            else:
                recognized.append(bill)
        unused_notes = [{"source_name": b["source_name"], **note} for b in recognized for note in b.pop("unused_notes", ())]
        shipment_observer = ShipmentHeaderObserver(service, book, ship.file_id)
        linked, excluded = stage("出货关联", link_shipments, shipment_observer, book, ship.file_id, recognized, records,
                                 concurrency=concurrency)
        excluded.extend(incomplete)
        attach_shipment_headers(book, ship.file_id, linked, header_ref=shipment_observer.header_for)
        for f in book.files[:-1]:
            if f.error_code:
                excluded.append({"bill_id": f.file_id, "source_name": f.source_name, "source_line": "文件",
                                 "reason": f"无法读取（{f.error_code}）", "candidates": [],
                                 "user_title": "原单打不开", "user_reason": "打不开。", "user_location": "文件",
                                 "user_action": "请重新选择一份能打开的原单后再试。"})
        _duplicates(recognized, excluded)
        failures = [
            with_name(notice("重要", e.get("user_title") or "和出货记录的对应关系没有确认", excluded_message(e),
                             e.get("user_refs", ()), action=excluded_action(e)), e["source_name"])
            for e in excluded
        ]
        for failure in failures:
            failure["excluded"] = True
        if not linked:
            reasons = "\n".join(f"重要｜{full_text(entry)}" for entry in failures)
            raise PackageBlocked("本批原单都未生成费用明细和请款单。\n" + reasons)

        records.extend(stage("分组核价", audit_bills, service, linked, basis, concurrency=concurrency))
        records.extend(stage("货代简称", attach_vendor_shorts, service, linked))
        totals = defaultdict(Decimal)
        for b in linked:
            _select_bill_number(b)
            for curr, amount in b["amounts"].items():
                totals[curr] += Decimal(amount)
            b["computed_total"] = next(iter(b["amounts"].values())) if len(b["amounts"]) == 1 else None
            b["currency"] = next(iter(b["amounts"])) if len(b["amounts"]) == 1 else None
        file_identity = [{"file_id": f.file_id, "material_id": f.material_id,
                          "source_name": f.source_name, "sha256": f.sha256} for f in book.files]
        file_identity.extend({**f, "material_id": BASIS} for f in (basis.document or {}).get("sources", []))
        notices = [*basis.notices, *failures,
                   *(with_name(n, b["source_name"]) for b in linked for n in merge(b["bill_notices"]))]
        candidate = {"version": "freight-forwarder:4", "batch_id": context.run_id,
                     "document_date": document_date.isoformat()[:10],
                     "bills": linked, "excluded_bills": excluded, "files": file_identity,
                     "basis": {"status": basis.status, "key": basis.key, "failed": basis.failed,
                               "failed_text": "\n".join(full_text(n) for n in basis.notices if n["level"] == "重要")
                               if basis.failed else ""},
                     "totals": {key: money_text(v) for key, v in totals.items()}, "notices": order_notices(notices)}
        rendered = stage("渲染", render_all_outputs, candidate)
        root = context.candidate_directory
        dirs = {x.deliverable_id: x.display_name for x in context.manifest.deliverables}
        artifacts, rows = [], []
        def publish(key, entries):
            if not entries:
                return
            directory = root / dirs[key]
            directory.mkdir(parents=True, exist_ok=True)
            for entry in entries:
                path = directory / entry.filename
                path.write_bytes(entry.content)
                artifacts.append(CandidateArtifact(key, path))
            label = entries[0].filename + (f" 等 {len(entries)} 个文件" if len(entries) > 1 else "")
            rows.append({"id": key, "description": dirs[key], "source_name": label})

        publish(AUDIT, [rendered.audit_workbook])
        publish(PAYMENT, rendered.payment_requests)
        if digest is not None:
            from .outputs import RenderedFile
            publish(DIGEST, [RenderedFile(DIGEST_FILENAME, digest)])
        (root / FILE_NAME).write_bytes(dumps(candidate))
        summary = f"已审核 {len(linked)} 份，生成 {len(rendered.payment_requests)} 张请款，未输出 {len(excluded)} 份。"
        summary += " 可先保存审核明细，再保存内部请款单。"
        bill_to_outputs = defaultdict(list)
        for entry in rendered.payment_requests:
            bill_to_outputs[entry.bill_id].append(entry.filename)
        diagnostics = {"row_selection": rows, "user_notices": build_user_notices_report(candidate, overview=summary),
                       "basis": {**candidate["basis"], "calls": [asdict(c) for c in basis.calls]},
                       "unused_notes": unused_notes, "stage_ms": timings, "calls": [asdict(c) for c in records],
                       "counts": {"bills": len(linked), "items": sum(len(b["items"]) for b in linked),
                                  "payment_requests": len(rendered.payment_requests),
                                  "logical_calls": len(records) + len(basis.calls)},
                       "bill_to_outputs": dict(bill_to_outputs)}
        detail = "\n".join([summary, *(full_text(n) for n in candidate["notices"])])
        return PackageExecutionResult(artifacts=tuple(artifacts), state_value=None, user_summary=summary,
                                      user_detail=detail, machine_diagnostics=diagnostics)
