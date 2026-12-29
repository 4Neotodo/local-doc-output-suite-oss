# Source: monthly_trucking_fee_audit@adf043d8
"""逐份识别原单，整批对应出货，再从同一组可输出收费行生成明细和请款单。"""
from __future__ import annotations

import json
import time
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
from dataclasses import asdict
from datetime import date, time as clock_time
from decimal import Decimal
from pathlib import Path

from local_doc_output.ai_structuring import AI_TEXT_GENERATION_CAPABILITY
from local_doc_output.phase_b.runtime import CandidateArtifact, PackageExecutionResult
from local_doc_output.phase_b.user_notices import notice, report, source_location

from . import notices, recognition, shipment_link
from .detail_workbook import detail_filename, render_detail_workbook
from .facts import XLSX_MEDIA_TYPE, build_fact_book
from .request_forms import render_request_forms

BILLS, SHIPMENT = "customs_bills", "shipment_record"
DETAIL_ID, FORMS_ID = "fee_audit_workbook", "payment_requests"


class PackageBlocked(RuntimeError):
    """本批无法生成可用文件，消息供经办人查看。"""


def _row_label(row):
    return str(row.get("seq") or row.get("container") or recognition.format_ref(row.get("source_ref")))


def _check_batch(bills, *, received=None):
    """规格第四节：对原单已识别的抬头和费用比对，保留每个收费行。"""
    rows = [row for bill in bills for row in bill["rows"]]
    by_container = defaultdict(list)
    by_shipment = defaultdict(list)
    fee_rows = defaultdict(list)
    # 已收到但整单未输出的原单，仍是同柜已见付款抬头的依据。
    received_rows = rows if received is None else [r for bill in received for r in bill["rows"] if r.get("payer")]
    for row in received_rows:
        if row.get("container"):
            by_container[row["container"]].append(row)
        for match in row.get("shipment_rows", ()):
            by_shipment[row.get("invoice"), match["ref"]].append(row)
    for row in rows:
        container = row.get("container")
        if container:
            for fee in row["fees"]:
                if fee.get("amount") is None:
                    continue
                # 规格列明的同一费用类别可能在两份原单中写作不同名称。
                key = fee["kind"] if fee["kind"] != "other" else fee["name"]
                members = fee_rows[(container, row["payer"], key)]
                if not members or members[-1] is not row:
                    members.append(row)

    for row in rows:
        if row.get("container"):
            related = by_container[row["container"]]
        else:
            related = (member for match in row["shipment_rows"]
                       for member in by_shipment[row.get("invoice"), match["ref"]])
        seen = list(dict.fromkeys(member["payer"] for member in related))
        row["seen_payers"] = seen
        expected = row["expected_payers"]
        raw = row.get("customs_raw") or "空白"
        numbers = "、".join(str(m["number"]) for m in row["shipment_rows"] if "number" in m)
        context = (f"出货记录第 {numbers} 行" if numbers else "出货记录") + f"【报关】是{raw}"
        if expected and row["payer"] not in expected:
            notices.add(row, "一般", "付款抬头和出货记录不同", f"原单是{row['payer']}，{context}", "已按原单请款，请核对。")
        elif missing := [name for name in expected if name not in seen]:
            notices.add(row, "一般", "同一票可能还有原单没收到", f"{context}，这批没有{'、'.join(missing)}的原单",
                        "请确认是否还有原单没收到。")
    for (container, payer, fee_key), members in fee_rows.items():
        if len(members) < 2:
            continue
        locations = "、".join(_row_label(row) for row in members)
        fee_names = list(dict.fromkeys(fee["name"] for row in members for fee in row["fees"]
                                       if (fee["kind"] if fee["kind"] != "other" else fee["name"]) == fee_key))
        message = f"柜号 {container}、付款抬头{payer}的{'／'.join(fee_names)}疑似重复：{locations}。"
        for row in members:
            notices.add(row, "重要", "疑似重复请款", message, "请付款前逐笔核实。")


def _partition(bills):
    valid, blocked = [], []
    for bill in bills:
        reasons = list(dict.fromkeys(row["link_error"] for row in bill["rows"] if row.get("link_error")))
        action = "请在原单这一行或文件名上补写销售 Invoice 和日期，再重新执行。" if reasons else ""
        if bill.get("error"):
            reasons.insert(0, bill["error"])
        elif not bill["rows"]:
            reasons.append("未识别到收费行，请核对原单。")
        if reasons:
            blocked.append({"source_name": bill["source_name"], "reason": "\n".join(reasons), "action": action})
        else:
            valid.append(bill)
    if not valid:
        raise PackageBlocked("本批全部原单均无法输出。\n" + "\n".join(
            _blocked_text(item) for item in blocked))
    _check_batch(valid, received=bills)
    return valid, blocked


def _json_value(value):
    if isinstance(value, Decimal):
        return str(value)
    if isinstance(value, (date, clock_time)):
        return value.isoformat()
    raise TypeError(f"无法写入中间数据的类型：{type(value).__name__}")


def _blocked_text(item):
    return f"{item['source_name']} 没有输出。\n{item['reason']}\n{item['action']}".rstrip()


def _notices(bills):
    return notices.group(n for bill in bills for n in notices.entries(bill, bill["rows"]))


class IndependentCustomsFeeSettlementPackage:
    def __init__(self, descriptor):
        self.descriptor = descriptor

    def required_material_content(self, *, material_snapshots, state_bytes, workspace):
        # XLSX 直接回读内核已校验的快照；旧版表格和 PDF 需要共用转换。
        return frozenset((s.material_id, s.source_name) for s in material_snapshots
                         if s.media_type != XLSX_MEDIA_TYPE)

    def describe_failure(self, error):
        if isinstance(error, (PackageBlocked, recognition.StageFailure)):
            return str(error)
        return None

    def execute(self, context):
        services = context.services.services
        ai = services.get(AI_TEXT_GENERATION_CAPABILITY)
        if ai is None:
            raise PackageBlocked("还没有设置智能服务，请先在应用中设置后重试。")
        snapshots = context.material_snapshots
        bills = sorted((s for s in snapshots if s.material_id == BILLS), key=lambda s: (s.source_name, s.sha256))
        ships = [s for s in snapshots if s.material_id == SHIPMENT]
        if not bills or len(ships) != 1:
            raise PackageBlocked("请选择至少一份独立报关费原单和一份出货记录表。")
        timings = {}
        started = time.monotonic()

        def checkpoint(stage):
            nonlocal started
            now = time.monotonic()
            timings[stage] = round((now - started) * 1000)
            started = now

        book = build_fact_book([*bills, ships[0]])
        ship = book.files[-1]
        if ship.error_code:
            raise PackageBlocked(f"《{ship.source_name}》无法读取，请确认文件能正常打开后重新执行。")
        checkpoint("读取材料")

        def recognize(file):
            records = []
            result = {"file_id": file.file_id, "source_name": file.source_name, "rows": [], "notices": []}
            if file.error_code:
                result["error"] = "无法读取原单，请确认文件能正常打开后重新执行。"
            else:
                try:
                    result = recognition.recognize_file(ai, book, file.file_id, records=records)
                except recognition.StageFailure as error:
                    result["error"] = f"原单识别失败，请核对原件并重新执行。{error}"
            return result, records

        workers = max(1, int(services.get("run.model_concurrency") or 1))
        with ThreadPoolExecutor(min(len(bills), workers)) as pool:
            recognized = list(pool.map(recognize, book.files[:-1]))
        results = [result for result, _ in recognized]
        records = [call for _, calls in recognized for call in calls]
        checkpoint("原单识别")
        rows = [row for bill in results if not bill.get("error") for row in bill["rows"]]
        columns = []
        if rows:
            answer, problems = shipment_link.link(ai, book, ship.file_id, rows, bills=results, records=records)
            columns = shipment_link.apply_link(book, ship.file_id, rows, answer, problems)
        checkpoint("出货对应")
        valid, blocked = _partition(results)
        candidate = {
            "bills": valid, "blocked": blocked, "columns": columns,
            "files": [{"file_id": f.file_id, "source_name": f.source_name, "sha256": f.sha256} for f in book.files],
        }
        checkpoint("分单与核对")

        detail_name = detail_filename(candidate)
        forms = render_request_forms(candidate, detail_name)
        outputs = [(DETAIL_ID, detail_name, render_detail_workbook(candidate)),
                   *((FORMS_ID, name, data) for name, data in forms)]
        root = Path(context.candidate_directory)
        folders = {d.deliverable_id: d.display_name for d in context.manifest.deliverables}
        artifacts = []
        for kind, name, data in outputs:
            path = root / folders[kind] / name
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(data)
            artifacts.append(CandidateArtifact(kind, path))
        (root / "候选数据.json").write_text(
            json.dumps(candidate, ensure_ascii=False, indent=1, default=_json_value), encoding="utf-8")
        checkpoint("渲染输出")

        row_count = sum(len(bill["rows"]) for bill in valid)
        summary = f"已输出 1 份明细、{len(forms)} 张请款单，共 {row_count} 个收费行。"
        details = []
        user_notices = []
        if blocked:
            summary += f"另有 {len(blocked)} 份原单未输出。"
            for item in blocked:
                details.append(_blocked_text(item))
                user_notices.append(notice(level="important", category="identity", kind="conflict",
                                           title=f"{item['source_name']} 没有输出。", message=item["reason"],
                                           action=item["action"], sources=[source_location(item["source_name"])]))
        for n in _notices(valid):
            details.append(notices.text(n))
            user_notices.append(notice(level="important" if n["level"] == "重要" else "general",
                                       category="recognition", kind="info", title=n["category"],
                                       message=n["message"], action=n["action"],
                                       sources=[source_location(s) for s in n["sources"]]))
        choices = [{"id": key, "description": folders[key],
                    "source_name": "、".join(a.path.name for a in artifacts if a.deliverable_id == key)}
                   for key in (DETAIL_ID, FORMS_ID)]
        diagnostics = {"stage_ms": timings, "calls": [asdict(r) for r in records],
                       "call_count": len(records), "row_selection": choices,
                       "user_notices": report(user_notices, overview=summary)}
        read_errors = [{"file_id": f.file_id, "source_name": f.source_name, "error_code": f.error_code}
                       for f in book.files if f.error_code]
        if read_errors:
            diagnostics["read_errors"] = read_errors
        return PackageExecutionResult(tuple(artifacts), None, summary, "\n".join([summary, *details]), diagnostics)
