# Source: independent_customs_fee_settlement@公开候选来源记录
"""执行年月校验、快照识别和明细输出。"""
from __future__ import annotations

import re
import time
from dataclasses import asdict
from datetime import date

from openpyxl.utils.cell import column_index_from_string

from local_doc_output.ai_structuring import AI_TEXT_GENERATION_CAPABILITY
from local_doc_output.phase_b.runtime import CandidateArtifact, PackageExecutionResult
from local_doc_output.phase_b.user_notices import notice, report, source_location

from . import recognition
from .facts import XLSX_MEDIA_TYPE, build_fact_book, parse_ref
from .workbook import render_workbook

MATERIAL_ID = "shipment_record"
DELIVERABLE_ID = "reimbursement_detail"


class PackageBlocked(RuntimeError):
    """没有可保存的明细时，显示阻断原因。"""


def _month(options: dict) -> date:
    value = options.get("execution_month", "")
    if not re.fullmatch(r"[0-9]{2}(?:0[1-9]|1[0-2])", value):
        raise PackageBlocked("请填写四位执行年月 YYMM，例如2609")
    return date(2000 + int(value[:2]), int(value[2:]), 1)


def _notices(source: str, result: recognition.Recognition, blank_rows: tuple[int, ...]):
    def location_text(numbers):
        return f"《{source}》{result.sheet}第{'、'.join(map(str, numbers))}行"

    def locations(numbers, relation="evidence"):
        return [source_location(source, sheet=result.sheet, row=n, relation=relation) for n in numbers]

    def source_field_label(column: str) -> str:
        return str(result.headers[column_index_from_string(column) - 1].value).strip()

    items = []
    if blank_rows:
        items.append(notice(
            level="important", category="amount", kind="missing", title="疑似有待补费用",
            message=f"疑似有待补费用，请查回{location_text(blank_rows)}。以上金额留空，可在明细中补填。",
            sources=locations(blank_rows, "context"),
        ))
    for row in result.included:
        if row.partial:
            entries = []
            for item in row.amount.sources:
                cell = parse_ref(item.ref).position
                column = re.match(r"([A-Z]+)", cell)[1]
                entries.append((column_index_from_string(column), cell, f"原{source_field_label(column)}“{item.value}”"))
            entries.sort(key=lambda item: item[0])
            raw = "、".join(text for _, _, text in entries)
            items.append(notice(
                level="important", category="amount", kind="missing", title="疑似有待补费用",
                message=(f"疑似有待补费用，请查回{location_text((row.number,))}。"
                         f"{raw}，已列入 {row.amount.value:,.2f} 元，其余金额待补。"),
                sources=[source_location(source, sheet=result.sheet, row=row.number, cell_range=cell)
                         for _, cell, _ in entries],
            ))
    if result.unconfirmed_rows:
        items.append(notice(
            level="important", category="recognition", kind="uncertain", title="有出货行待核对",
            message=f"未能确认是否应纳入明细，请核对{location_text(result.unconfirmed_rows)}。",
            sources=locations(result.unconfirmed_rows, "context"),
        ))
    if result.unconfirmed_factory_quotes:
        items.append(notice(
            level="general", category="amount", kind="uncertain", title="排除行的报价待核对",
            message=f"已排除{location_text(result.unconfirmed_factory_quotes)}，请核对这些行的原报价。",
            sources=locations(result.unconfirmed_factory_quotes, "context"),
        ))
    for row in result.factory_quotes:
        trucking_label = source_field_label(row.trucking_column)
        quote_column = re.match(r"([A-Z]+)", parse_ref(row.amount.sources[0].ref).position)[1]
        quote_label = source_field_label(quote_column)
        items.append(notice(
            level="general", category="amount", kind="info", title="工厂自送费用已排除",
            message=(f"{location_text((row.number,))}【{trucking_label}】为“{row.trucking}”，"
                     f"【{quote_label}】{row.amount.value:,.2f} 元，已按规则排除，未计入本表。"),
            sources=locations((row.number,)),
        ))
    return items


class InlandTransportMiscExpensesPackage:
    def __init__(self, descriptor):
        self.descriptor = descriptor

    def required_material_content(self, *, material_snapshots, state_bytes, workspace):
        # xlsx 直接读取已校验的快照；xls 使用共用层转换结果。
        return frozenset((s.material_id, s.source_name) for s in material_snapshots
                         if s.media_type != XLSX_MEDIA_TYPE)

    def describe_failure(self, error):
        if isinstance(error, (PackageBlocked, recognition.StageFailure)):
            return str(error)
        return None

    def execute(self, context):
        services = context.services.services
        month = _month(services["run.declared-options"])
        files = [s for s in context.material_snapshots if s.material_id == MATERIAL_ID]
        if len(files) != 1:
            raise PackageBlocked("请导入一份出货记录表。")
        ai = services.get(AI_TEXT_GENERATION_CAPABILITY)
        if ai is None:
            raise PackageBlocked("还没有设置智能服务，请先在应用中设置后重试。")

        started = time.monotonic()
        stage_ms = {}

        def checkpoint(stage):
            nonlocal started
            now = time.monotonic()
            stage_ms[stage] = round((now - started) * 1000)
            started = now

        book = build_fact_book(files)
        source = book.files[0]
        if source.error_code:
            raise PackageBlocked(f"无法读取《{source.source_name}》，请核对出货记录表。")
        checkpoint("读取材料")

        calls = []
        result = recognition.recognize(
            ai, book, source, month, records=calls,
            workers=int(services.get("run.model_concurrency") or recognition.MAX_SEGMENTS),
        )
        checkpoint("识别及核对")
        if not result.included:
            if result.unconfirmed_rows:
                loc = "、".join(map(str, result.unconfirmed_rows))
                raise PackageBlocked(f"无法确认所选月份的可输出明细，请核对《{source.source_name}》{result.sheet}第{loc}行。")
            raise PackageBlocked("所选月份无可输出明细")

        blank = tuple(row.number for row in result.included if row.amount is None)
        items = _notices(source.source_name, result, blank)
        path = context.candidate_directory / f"内陆运输和杂费报销明细_{month:%y%m}.xlsx"
        path.write_bytes(render_workbook(source.source_name, month, result, items))
        checkpoint("渲染输出")

        summary = f"已生成报销明细，共 {len(result.included)} 条。"
        diagnostics = {
            "stage_ms": stage_ms,
            "calls": [asdict(call) for call in calls],
            "call_count": len(calls),
            "included_rows": [row.number for row in result.included],
            "excluded_rows": list(result.excluded),
            "outside_month_rows": list(result.outside_month),
            "amount_blank_rows": list(blank),
            "amount_partial_rows": [row.number for row in result.included if row.partial],
            "unconfirmed_rows": list(result.unconfirmed_rows),
            "user_notices": report(items, overview=summary),
        }
        detail = "\n".join([summary, *(item["message"] for item in items)])
        return PackageExecutionResult((CandidateArtifact(DELIVERABLE_ID, path),), None, summary, detail, diagnostics)
