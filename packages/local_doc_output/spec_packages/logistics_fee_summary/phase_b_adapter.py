"""Phase B cumulative runner adapter for ``logistics_fee_summary``.

Wires together:
  state validation -> archive discovery (independent two-pass) -> reading new/modified files
  -> exchange-rate reuse / prompts / refill -> overlap detection & calculations
  -> 3-workbook rendering -> check-page summary & structured user notices.
"""

from __future__ import annotations

import time
from collections.abc import Mapping
from datetime import date, datetime
from pathlib import Path
from typing import Any

from local_doc_output.ai_structuring import AI_TEXT_GENERATION_CAPABILITY
from local_doc_output.phase_b.errors import diagnostic_stage
from local_doc_output.phase_b.runtime import (
    CandidateArtifact,
    PackageExecutionResult,
    PackageRunContext,
)
from local_doc_output.phase_b.user_notices import (
    CATEGORIES as NOTICE_CATEGORIES,
    notice as build_user_notice,
    report as build_user_notice_report,
    source_location,
    validate_report,
)

from .discovery import (
    build_discovery_notices,
    classify_archive_files,
    detect_origin_doc_overlaps,
    filter_archive_entries,
)
from .models import (
    ArchiveFileEntry,
    ArchiveRootUnavailableError,
    DELIVERABLE_CUMULATIVE_DETAIL,
    DELIVERABLE_C_WORKBOOK,
    DELIVERABLE_ORIGINAL_CURRENCY,
    DELIVERABLE_USER_DETAIL_REPORT,
    DiscoveryPlan,
    FileReadResult,
    LogisticsSummaryError,
    NOTICE_LEVEL_GENERAL,
    NOTICE_LEVEL_IMPORTANT,
    READ_SCOPE_TEXT,
    SCOPE_ALL,
    SCOPE_INVOLVED,
    SOURCE_ORDER,
    SummaryNotice,
    SummaryState,
    USER_DETAIL_REPORT_FILENAME,
    WorkbookBundleInput,
    build_extra_columns_by_group,
    display_rel_path,
    nfc_text,
    sort_notices,
)
from .page_notices import merge_for_page
from .rates_and_calc import (
    build_check_page_summary,
    calculate_summary_tables,
    resolve_exchange_rates,
)
from .state_store import (
    load_state_from_context,
    prepare_state_for_kernel,
    serialize_state,
)

_SOURCE_ORDER_INDEX = {key: idx for idx, key in enumerate(SOURCE_ORDER)}
_VALID_NOTICE_KINDS = frozenset(
    {"missing", "conflict", "total_difference", "uncertain", "normalization", "location", "info"}
)


def _is_cancellation_error(exc: BaseException) -> bool:
    """Return True for ``RunInputCancelled`` without importing app-layer modules."""
    for cls in type(exc).__mro__:
        if cls.__name__ == "RunInputCancelled":
            return True
    return False


def prepare_current_state(package: Any, *, state_bytes: bytes | None, material_snapshots: Any, workspace: Any) -> dict[str, Any] | None:
    """Kernel pre-claim hook: return sentinel marker on corrupted/missing state, never raise."""
    del package, material_snapshots
    return prepare_state_for_kernel(state_bytes=state_bytes, workspace=workspace)


def required_material_content(package: Any, *, material_snapshots: Any, state_bytes: bytes | None, workspace: Any) -> frozenset[tuple[str, str]]:
    """Archive inputs are read directly from ``archive.list-files``; no snapshot decoding needed."""
    del package, material_snapshots, state_bytes, workspace
    return frozenset()


def describe_failure(package: Any, error: BaseException) -> str:
    """Return plain-Chinese failure message for UI ``user_feedback.json`` and detail report."""
    del package
    current: BaseException | None = error
    seen: set[int] = set()
    while current is not None and id(current) not in seen:
        seen.add(id(current))
        user_message = getattr(current, "user_message", None)
        if isinstance(user_message, str) and user_message.strip():
            return user_message.strip()
        current = current.__cause__ or current.__context__
    return "物流费用汇总未能完成，之前保存的三张表与汇总记录未改变。请检查归档目录和明细文件后重新开始。"


def _collect_all_notices(
    *,
    plan: DiscoveryPlan,
    overlaps: tuple[Any, ...],
    calc_notices: tuple[SummaryNotice, ...],
    active_records: Mapping[str, Any],
) -> tuple[SummaryNotice, ...]:
    """Assemble and deduplicate all run and active-file notices, important first."""
    collected: list[SummaryNotice] = []
    seen_keys: set[tuple[str, str, str, str]] = set()

    def add_one(item: SummaryNotice) -> None:
        dedup_key = (item.level, item.code, item.message, item.source_display)
        if dedup_key not in seen_keys:
            seen_keys.add(dedup_key)
            collected.append(item)

    for n in build_discovery_notices(plan, overlaps):
        add_one(n)
    for n in calc_notices:
        add_one(n)

    ordered_records = sorted(
        active_records.values(),
        key=lambda rec: (_SOURCE_ORDER_INDEX.get(rec.source_key, 99), rec.relative_path),
    )
    for rec in ordered_records:
        for n in rec.notices:
            add_one(n)

    return sort_notices(collected)


def _format_user_detail_with_notices(base_detail: str, notices: tuple[SummaryNotice, ...]) -> str:
    """Append important & general notices to plain-Chinese check-page detail text."""
    lines = [base_detail.strip()]
    merged = merge_for_page(notices)
    important = [pair for pair in merged if pair[0].level == NOTICE_LEVEL_IMPORTANT]
    general = [pair for pair in merged if pair[0].level == NOTICE_LEVEL_GENERAL]

    def line(notice: SummaryNotice, rows: tuple[SummaryNotice, ...]) -> str:
        action = notice.action.strip()
        action = "" if action in notice.message else action
        src = f" [{notice.source_display}]" if len(rows) == 1 and notice.source_display else ""
        return f"- {notice.message}{action}{src}"

    if important:
        lines.append("")
        lines.append(f"重要提示（{len(important)} 项）：")
        lines.extend(line(*pair) for pair in important)
    if general:
        lines.append("")
        lines.append(f"一般提示（{len(general)} 项）：")
        lines.extend(line(*pair) for pair in general)
    return "\n".join(lines).strip()


def _build_kernel_user_notices(
    overview: str,
    notices: tuple[SummaryNotice, ...],
) -> dict[str, Any] | None:
    """Project package ``SummaryNotice`` items into the shared ``ldos-user-notices:v1`` contract."""
    items: list[dict[str, Any]] = []
    for n, rows in merge_for_page(notices):
        category = n.category if n.category in NOTICE_CATEGORIES else "supplement"
        kind = n.kind if n.kind in _VALID_NOTICE_KINDS else "uncertain"
        sources: list[dict[str, Any]] = []
        for row in rows:
            if row.source_file:
                sources.append(
                    source_location(
                        display_rel_path(row.source_file),
                        sheet=row.sheet_name or None,
                        row=row.row_number if (isinstance(row.row_number, int) and row.row_number >= 1) else None,
                    )
                )
        message_text = nfc_text(n.message)
        action_text = nfc_text(n.action)
        if action_text.strip() and action_text.strip() in message_text:
            action_text = ""
        items.append(
            build_user_notice(
                level=n.level,
                category=category,
                kind=kind,
                title=nfc_text(n.title),
                message=message_text,
                action=action_text,
                sources=sources,
            )
        )
    return validate_report(build_user_notice_report(items, overview=nfc_text(overview)))


def _read_new_files_safely(
    *,
    plan: DiscoveryPlan,
    ai_service: Any,
) -> tuple[DiscoveryPlan, dict[str, FileReadResult], int]:
    """Read only ``plan.added_or_modified`` files via ``readers.read_detail_file``.

    If opening/parsing a workbook fails for any reason (file locked, still
    copying/syncing, truncated bytes, or corrupted), gracefully downgrade that
    file to unreadable without deleting prior rows or aborting the batch (Spec §3).
    """
    if not plan.added_or_modified:
        return plan, {}, 0

    from . import readers

    read_results: dict[str, FileReadResult] = {}
    llm_calls_total = 0

    kept_added: list[ArchiveFileEntry] = []
    extra_unreadable_retained = list(plan.unreadable_retained)
    extra_unreadable_new = list(plan.unreadable_new)
    modified_old = dict(plan.modified_old_records)
    removed_list = list(plan.removed_records)

    for entry in plan.added_or_modified:
        try:
            result = readers.read_detail_file(entry, ai_service=ai_service)
        except (OSError, readers.UnreadableDetailWorkbookError):
            downgraded = ArchiveFileEntry(
                relative_path=entry.relative_path,
                path=entry.path,
                size_bytes=entry.size_bytes,
                sha256=None,
                readable=False,
                error="文件暂时无法打开",
                year_month=entry.year_month,
                source_key=entry.source_key,
                package_display_name=entry.package_display_name,
                detail_category_name=entry.detail_category_name,
            )
            prior_rec = modified_old.pop(entry.relative_path, None)
            if prior_rec is not None:
                extra_unreadable_retained.append((downgraded, prior_rec))
                removed_list = [r for r in removed_list if r.relative_path != entry.relative_path]
            else:
                extra_unreadable_new.append(downgraded)
            continue

        kept_added.append(entry)
        read_results[entry.relative_path] = result
        llm_calls_total += int(result.llm_calls_used or 0)

    extra_unreadable_retained.sort(key=lambda pair: pair[0].relative_path)
    extra_unreadable_new.sort(key=lambda item: item.relative_path)

    updated_plan = DiscoveryPlan(
        unchanged=plan.unchanged,
        moved=plan.moved,
        added_or_modified=tuple(kept_added),
        modified_old_records=modified_old,
        removed_records=tuple(removed_list),
        absent_records=plan.absent_records,
        unreadable_retained=tuple(extra_unreadable_retained),
        unreadable_new=tuple(extra_unreadable_new),
        skipped_entries=plan.skipped_entries,
    )
    return updated_plan, read_results, llm_calls_total


def execute_phase_b(package: Any, context: PackageRunContext) -> PackageExecutionResult:
    """Main Phase B execution entrypoint for ``logistics_fee_summary``."""
    t_total_start = time.monotonic()

    if not isinstance(context, PackageRunContext) or context.manifest.package_id != package.descriptor.package_id:
        raise LogisticsSummaryError("PACKAGE_CONTEXT_MISMATCH", "package/context identity mismatch")

    # 1. Validate prior state FIRST (raises StateCorruptedError -> exact recovery wording)
    prior_state, is_first_run = load_state_from_context(context.current_state, context.workspace)

    # 2. Read declared run options & document date
    declared_options = dict(context.services.services.get("run.declared-options") or {})
    c_export_scope = str(declared_options.get("c_export_scope", SCOPE_INVOLVED))
    if c_export_scope not in (SCOPE_INVOLVED, SCOPE_ALL):
        raise LogisticsSummaryError(
            "INVALID_RUN_OPTION",
            f"unsupported c_export_scope: {c_export_scope!r}",
            user_message="C 表导出范围选项无效，请重新选择后再开始。",
        )
    refill_raw = str(declared_options.get("refill_exchange_rates", "no"))
    if refill_raw not in ("no", "yes"):
        raise LogisticsSummaryError(
            "INVALID_RUN_OPTION",
            f"unsupported refill_exchange_rates: {refill_raw!r}",
            user_message="重填汇率选项无效，请重新选择后再开始。",
        )
    refill_exchange_rates = refill_raw == "yes"

    run_date = context.services.services.get("run.document_date")
    if not isinstance(run_date, date):
        run_date = date.today()
    run_date_iso = run_date.isoformat()
    generated_at = f"{run_date_iso} {datetime.now().astimezone().strftime('%H:%M')}"

    # 3. Discover and classify archive files (list + hash + independent two-pass)
    t_list_start = time.monotonic()
    list_files_fn = context.services.services.get("archive.list-files")
    if not callable(list_files_fn):
        raise ArchiveRootUnavailableError("archive.list-files service is not provided")
    try:
        raw_archive_items = list_files_fn()
    except Exception as exc:
        if _is_cancellation_error(exc):
            raise
        raise ArchiveRootUnavailableError(
            f"archive.list-files failed: {type(exc).__name__}"
        ) from exc
    if not isinstance(raw_archive_items, (list, tuple)):
        raise ArchiveRootUnavailableError("archive.list-files did not return a sequence")

    matched_entries, skipped_entries = filter_archive_entries(raw_archive_items)
    plan = classify_archive_files(matched_entries, prior_state, skipped_entries=skipped_entries)
    list_and_hash_ms = round((time.monotonic() - t_list_start) * 1000)

    # 4. Read ONLY new or modified detail files (0 LLM calls for compliant files)
    t_read_start = time.monotonic()
    ai_service = context.services.services.get(AI_TEXT_GENERATION_CAPABILITY)
    with diagnostic_stage("STRUCTURING"):
        plan, read_results, llm_calls_total = _read_new_files_safely(
            plan=plan,
            ai_service=ai_service,
        )
    read_new_files_ms = round((time.monotonic() - t_read_start) * 1000)

    # 5. Resolve exchange rates (reuse queue -> prompt new -> optional refill)
    #    RunInputCancelled MUST NOT be swallowed.
    request_options_fn = context.services.services.get("run.request-options")
    rate_result = resolve_exchange_rates(
        plan=plan,
        read_results=read_results,
        prior_state=prior_state,
        refill_exchange_rates=refill_exchange_rates,
        run_date_iso=run_date_iso,
        request_options_fn=request_options_fn,
    )

    # 6. Duplicate origin document detection & summary table calculations
    newly_read_paths = set(read_results.keys())
    overlaps = detect_origin_doc_overlaps(
        rate_result.active_records,
        newly_read_paths=newly_read_paths,
    )
    calc_result = calculate_summary_tables(
        active_records=rate_result.active_records,
        removed_records=plan.removed_records,
        read_results=read_results,
        refilled_invoices=rate_result.refilled_invoices,
        c_export_scope=c_export_scope,
    )

    # 7. Merge & grade notices (important first, then general)
    all_notices = _collect_all_notices(
        plan=plan,
        overlaps=overlaps,
        calc_notices=calc_result.notices,
        active_records=rate_result.active_records,
    )

    # 8. Render all 3 formal workbooks directly in candidate_directory (first level)
    if is_first_run:
        c_export_scope_label = "全部票（首次汇总）"
    elif c_export_scope == SCOPE_ALL:
        c_export_scope_label = "全部票"
    else:
        c_export_scope_label = "本次涉及的票"

    extra_columns_by_group = build_extra_columns_by_group(
        tuple(rate_result.active_records.values()),
        calc_result.detail_rows,
    )
    bundle = WorkbookBundleInput(
        generated_at=generated_at,
        read_scope_text=READ_SCOPE_TEXT,
        c_export_scope_label=c_export_scope_label,
        detail_rows=calc_result.detail_rows,
        extra_columns_by_group=extra_columns_by_group,
        original_currency_rows=calc_result.original_currency_rows,
        c_rows=calc_result.c_rows,
        notices=all_notices,
        zero_c_invoices=calc_result.zero_c_invoices,
        negative_categories=calc_result.negative_categories,
        duplicate_overlaps=overlaps,
    )

    from . import writers

    t_write_start = time.monotonic()
    with diagnostic_stage("RENDERING"):
        detail_path, orig_path, c_path = writers.write_all_workbooks(
            bundle,
            context.candidate_directory,
        )
    write_workbooks_ms = round((time.monotonic() - t_write_start) * 1000)

    # 9. Build check-page summary, detail report, structured notices & next state
    user_summary, base_detail = build_check_page_summary(
        plan=plan,
        read_results=read_results,
        rate_result=rate_result,
        calc_result=calc_result,
        c_export_scope=c_export_scope,
        is_first_run=is_first_run,
    )
    user_detail = _format_user_detail_with_notices(base_detail, all_notices)
    detail_report_path = context.candidate_directory / USER_DETAIL_REPORT_FILENAME
    detail_report_path.write_text(user_detail + "\n", encoding="utf-8", newline="\n")

    next_state = SummaryState(
        files=rate_result.active_records,
        last_currency_rates=rate_result.last_currency_rates,
    )
    state_payload = serialize_state(next_state)

    total_ms = round((time.monotonic() - t_total_start) * 1000)
    kernel_notices = _build_kernel_user_notices(user_summary, all_notices)

    machine_diagnostics: dict[str, Any] = {
        "schema_version": "logistics-fee-summary-diagnostics:v1",
        "c_export_scope": c_export_scope,
        "refill_exchange_rates": refill_exchange_rates,
        "is_first_run": is_first_run,
        "timings_ms": {
            "list_and_hash_ms": int(list_and_hash_ms),
            "read_new_files_ms": int(read_new_files_ms),
            "write_workbooks_ms": int(write_workbooks_ms),
            "total_ms": int(total_ms),
        },
        "counts": {
            "unchanged_files": len(plan.unchanged),
            "moved_files": len(plan.moved),
            "added_or_modified_files": len(plan.added_or_modified),
            "removed_files": len(plan.removed_records),
            "absent_files": len(plan.absent_records),
            "unreadable_retained_files": len(plan.unreadable_retained),
            "unreadable_new_files": len(plan.unreadable_new),
            "skipped_files": len(plan.skipped_entries),
            "detail_rows": len(calc_result.detail_rows),
            "original_currency_rows": len(calc_result.original_currency_rows),
            "c_rows": len(calc_result.c_rows),
            "involved_invoices": len(calc_result.involved_invoices),
            "reused_rate_rows": rate_result.reused_row_count,
            "refilled_rate_rows": rate_result.refilled_row_count,
            "llm_calls_used": int(llm_calls_total),
            "important_notices": sum(1 for n in all_notices if n.level == NOTICE_LEVEL_IMPORTANT),
            "general_notices": sum(1 for n in all_notices if n.level == NOTICE_LEVEL_GENERAL),
            "duplicate_origin_overlaps": len(overlaps),
        },
        "prompted_new_currencies": list(rate_result.prompted_new_currencies),
        "involved_invoices": sorted(calc_result.involved_invoices),
    }
    if kernel_notices is not None:
        machine_diagnostics["user_notices"] = kernel_notices

    return PackageExecutionResult(
        artifacts=(
            CandidateArtifact(DELIVERABLE_CUMULATIVE_DETAIL, Path(detail_path)),
            CandidateArtifact(DELIVERABLE_ORIGINAL_CURRENCY, Path(orig_path)),
            CandidateArtifact(DELIVERABLE_C_WORKBOOK, Path(c_path)),
            CandidateArtifact(DELIVERABLE_USER_DETAIL_REPORT, detail_report_path),
        ),
        state_value=state_payload,
        user_summary=user_summary,
        user_detail=user_detail,
        machine_diagnostics=machine_diagnostics,
    )
