"""Archive detail file discovery, independent two-pass classification, and
duplicate-origin-document detection (Spec §2, §3; 接口约定 I-1, I-2, 附二).
"""

from __future__ import annotations

import re
from collections.abc import Mapping, Sequence
from pathlib import Path
from typing import Any

from .models import (
    ArchiveFileEntry,
    DiscoveryPlan,
    DuplicateOriginOverlap,
    FileRecord,
    NOTICE_LEVEL_GENERAL,
    NOTICE_LEVEL_IMPORTANT,
    SOURCE_BY_FOLDER_PAIR,
    SOURCE_INLAND,
    SummaryNotice,
    SummaryState,
    display_rel_path,
    nfc_text,
    normalize_rel_path,
)

_YEAR_MONTH_RE = re.compile(r"\A\d{6}\Z")
_SKIPPED_TOP_DIRS = frozenset({"_旧版", "汇总"})
_TEMP_SUFFIXES = frozenset({".tmp", ".part", ".crdownload", ".lock", ".lck"})
_UNREADABLE_DETAIL_ACTION_TEXT = (
    "请等文件复制或同步完成、关闭占用它的程序后，重新运行汇总。"
    "一直读不了的，多半是文件已损坏，请换回上游功能导出的完整明细后再运行。"
)


def is_temp_or_conflict_filename(filename: str) -> str | None:
    """Return a plain-Chinese skip reason if ``filename`` is a temp/lock/conflict file."""
    name = nfc_text(filename).strip()
    lowered = name.casefold()
    if name.startswith("~$") or name.startswith(".~"):
        return "Office 临时锁文件"
    suffix = Path(name).suffix.casefold()
    if suffix in _TEMP_SUFFIXES:
        return "临时文件"
    if "conflicted copy" in lowered or "冲突副本" in name or "conflict copy" in lowered:
        return "同步软件冲突副本"
    return None


def filter_archive_entries(
    raw_items: Sequence[Mapping[str, Any]],
) -> tuple[tuple[ArchiveFileEntry, ...], tuple[tuple[str, str], ...]]:
    """Filter ``archive.list-files`` items to target ``<YYYYMM>/<来源包>/<明细类别>/*.xlsx`` files.

    Returns ``(matched_entries, skipped_entries)`` both sorted by canonical POSIX ``relative_path``.
    Top-level ``_旧版`` and ``汇总`` directories are silently ignored.
    """
    matched: list[ArchiveFileEntry] = []
    skipped: list[tuple[str, str]] = []

    for item in raw_items:
        if not isinstance(item, Mapping):
            continue
        raw_rel = item.get("relative_path")
        if not isinstance(raw_rel, str) or not raw_rel.strip():
            continue
        rel_path = normalize_rel_path(raw_rel)
        parts = rel_path.split("/")
        if not parts:
            continue

        # Top-level _旧版 / 汇总 or any _旧版 archive history folder: silently ignored
        if parts[0] in _SKIPPED_TOP_DIRS or "_旧版" in parts[:-1]:
            continue

        filename = parts[-1]
        temp_reason = is_temp_or_conflict_filename(filename)

        # Must match <YYYYMM>/<来源包>/<明细类别>/<filename>
        if len(parts) < 4 or not _YEAR_MONTH_RE.fullmatch(parts[0]):
            if temp_reason is not None:
                skipped.append((rel_path, temp_reason))
            continue

        year_month, pkg_name, cat_name = parts[0], parts[1], parts[2]
        spec = SOURCE_BY_FOLDER_PAIR.get((pkg_name, cat_name))
        if spec is None:
            # Other sibling categories (e.g. 请款单、原单、出货记录表、基础档)
            if temp_reason is not None:
                skipped.append((rel_path, temp_reason))
            continue

        # Inside a target detail category folder
        if len(parts) > 4:
            skipped.append((rel_path, temp_reason or "子文件夹内非明细文件"))
            continue

        if temp_reason is not None:
            skipped.append((rel_path, temp_reason))
            continue

        if Path(filename).suffix.casefold() != ".xlsx":
            skipped.append((rel_path, "非 .xlsx 明细文件"))
            continue

        raw_path = item.get("path")
        abs_path = raw_path if isinstance(raw_path, Path) else Path(str(raw_path or ""))
        size_bytes = item.get("size_bytes")
        sha256 = item.get("sha256")
        readable = bool(item.get("readable", False))
        error = item.get("error")
        if readable and (not isinstance(sha256, str) or not sha256.strip()):
            readable = False
            error = str(error or "文件正在写入或暂时无法读取")

        matched.append(
            ArchiveFileEntry(
                relative_path=rel_path,
                path=abs_path,
                size_bytes=size_bytes if type(size_bytes) is int else None,
                sha256=sha256.strip().lower() if isinstance(sha256, str) and sha256.strip() else None,
                readable=readable,
                error=nfc_text(error).strip() if error else None,
                year_month=year_month,
                source_key=spec.source_key,
                package_display_name=spec.package_display_name,
                detail_category_name=spec.detail_category_name,
            )
        )

    matched.sort(key=lambda e: e.relative_path)
    skipped.sort(key=lambda pair: pair[0])
    return tuple(matched), tuple(skipped)


def classify_archive_files(
    entries: Sequence[ArchiveFileEntry],
    prior_state: SummaryState,
    *,
    skipped_entries: Sequence[tuple[str, str]] = (),
) -> DiscoveryPlan:
    """Classify archive detail files using strict independent passes (接口约定 附二 ①–④).

    Step ①: Handle ``readable=False`` entries first: if present in prior state, retain
            their previous rows untouched and remove them from the unmatched prior pool.
    Step ② (Pass 1): Scan ALL readable entries to claim exact same-path + same-hash
            unchanged matches first, removing each from the unmatched prior pool.
    Step ③ (Pass 2): For remaining readable entries only, search the remaining unmatched
            prior pool (sorted by old path) for a same-hash (and same-source) move.
            Matched entries reuse prior rows with updated path; unmatched entries are new.
    Step ④: Any remaining records in the unmatched prior pool are removed (split into
            ``modified_old_records`` whose path was overwritten vs ``absent_records``).
    """
    sorted_entries = sorted(entries, key=lambda e: e.relative_path)
    unused_prior: dict[str, FileRecord] = {
        normalize_rel_path(k): v for k, v in prior_state.files.items()
    }

    unreadable_retained: list[tuple[ArchiveFileEntry, FileRecord]] = []
    unreadable_new: list[ArchiveFileEntry] = []
    readable_entries: list[ArchiveFileEntry] = []

    # Step ①: readable=False handled before any readable matching
    for entry in sorted_entries:
        if not entry.readable:
            prior_rec = unused_prior.pop(entry.relative_path, None)
            if prior_rec is not None:
                unreadable_retained.append((entry, prior_rec))
            else:
                unreadable_new.append(entry)
        else:
            readable_entries.append(entry)

    # Step ② (Pass 1): claim ALL exact (same relative_path + same sha256) matches first
    unchanged: list[tuple[ArchiveFileEntry, FileRecord]] = []
    remaining_readable: list[ArchiveFileEntry] = []
    for entry in readable_entries:
        prior_rec = unused_prior.get(entry.relative_path)
        if (
            prior_rec is not None
            and prior_rec.sha256 == entry.sha256
            and prior_rec.source_key == entry.source_key
        ):
            unused_prior.pop(entry.relative_path)
            unchanged.append((entry, prior_rec))
        else:
            remaining_readable.append(entry)

    # Step ③ (Pass 2): match remaining readable entries against remaining prior records by hash
    moved: list[tuple[ArchiveFileEntry, FileRecord]] = []
    added_or_modified: list[ArchiveFileEntry] = []
    for entry in remaining_readable:
        match_old_path: str | None = None
        for old_path in sorted(unused_prior):
            candidate = unused_prior[old_path]
            if candidate.sha256 == entry.sha256 and candidate.source_key == entry.source_key:
                match_old_path = old_path
                break
        if match_old_path is not None:
            prior_rec = unused_prior.pop(match_old_path)
            moved.append((entry, prior_rec.moved_to(entry.relative_path)))
        else:
            added_or_modified.append(entry)

    # Step ④: remaining unmatched prior records are removed
    added_or_modified_paths = {entry.relative_path for entry in added_or_modified}
    removed_records = tuple(unused_prior[p] for p in sorted(unused_prior))
    modified_old_records = {
        rec.relative_path: rec
        for rec in removed_records
        if rec.relative_path in added_or_modified_paths
    }
    absent_records = tuple(
        rec for rec in removed_records if rec.relative_path not in added_or_modified_paths
    )

    return DiscoveryPlan(
        unchanged=tuple(unchanged),
        moved=tuple(moved),
        added_or_modified=tuple(added_or_modified),
        modified_old_records=modified_old_records,
        removed_records=removed_records,
        absent_records=absent_records,
        unreadable_retained=tuple(unreadable_retained),
        unreadable_new=tuple(unreadable_new),
        skipped_entries=tuple(skipped_entries),
    )


def _normalize_origin_key(source_key: str, raw_key: str) -> str:
    cleaned = nfc_text(raw_key).strip()
    if source_key == SOURCE_INLAND:
        # Normalize e.g. "费用所属年月：2026年9月" / "2026-09" / "202609" -> "2026-09"
        match = re.search(r"(\d{4})\D{0,3}(\d{1,2})", cleaned)
        if match:
            return f"{match.group(1)}-{int(match.group(2)):02d}"
    return cleaned.casefold()


def _record_origin_entries(record: FileRecord) -> dict[str, tuple[str, tuple[str, ...]]]:
    """Extract normalized ``{norm_key: (display_label, invoices)}`` for one FileRecord."""
    result: dict[str, tuple[str, set[str]]] = {}
    if record.origin_doc_invoices:
        for raw_key, invs in record.origin_doc_invoices.items():
            stripped = nfc_text(raw_key).strip()
            if not stripped:
                continue
            norm = _normalize_origin_key(record.source_key, stripped)
            label = record.origin_doc_labels.get(raw_key) or stripped
            existing = result.get(norm)
            if existing is None:
                result[norm] = (label, {nfc_text(i).strip() for i in invs if nfc_text(i).strip()})
            else:
                existing[1].update(nfc_text(i).strip() for i in invs if nfc_text(i).strip())
    elif record.source_key != SOURCE_INLAND:
        # Fallback for non-inland records when only row.original_doc_name is set
        for row in record.rows:
            doc = nfc_text(row.original_doc_name).strip()
            if not doc:
                continue
            norm = _normalize_origin_key(record.source_key, doc)
            inv = row.invoice_for_c or row.invoice_raw
            existing = result.get(norm)
            if existing is None:
                result[norm] = (doc, {inv} if inv else set())
            elif inv:
                existing[1].add(inv)
    return {norm: (label, tuple(sorted(invs))) for norm, (label, invs) in result.items()}


def detect_origin_doc_overlaps(
    active_records: Mapping[str, FileRecord],
    *,
    newly_read_paths: set[str] | frozenset[str],
) -> tuple[DuplicateOriginOverlap, ...]:
    """Detect original documents appearing in 2+ active detail files (Spec §3 V1-P6).

    - Freight forwarder / trucking / independent customs: matched by ``原文件名``.
    - Inland transport: matched by ``费用所属年月``.
    """
    # Map (source_key, norm_origin_key) -> (label, list[(rel_path, invoices)])
    grouped: dict[tuple[str, str], tuple[str, list[tuple[str, tuple[str, ...]]]]] = {}

    for rel_path in sorted(active_records):
        rec = active_records[rel_path]
        if rec.skipped_into_summary:
            continue
        for norm_key, (label, invs) in _record_origin_entries(rec).items():
            bucket_key = (rec.source_key, norm_key)
            if bucket_key not in grouped:
                grouped[bucket_key] = (label, [])
            grouped[bucket_key][1].append((rec.relative_path, invs))

    overlaps: list[DuplicateOriginOverlap] = []
    for (source_key, norm_key), (label, entries) in sorted(grouped.items()):
        unique_files = tuple(sorted({p for p, _ in entries}))
        if len(unique_files) < 2:
            continue
        all_invoices = tuple(
            sorted({inv for _, invs in entries for inv in invs if inv})
        )
        involves_new = any(p in newly_read_paths for p in unique_files)
        overlaps.append(
            DuplicateOriginOverlap(
                source_key=source_key,
                origin_doc_key=norm_key,
                origin_doc_label=label,
                files=unique_files,
                invoices=all_invoices,
                involves_new_file=involves_new,
            )
        )
    return tuple(overlaps)


def build_discovery_notices(
    plan: DiscoveryPlan,
    overlaps: Sequence[DuplicateOriginOverlap],
) -> tuple[SummaryNotice, ...]:
    """Build important & general notices arising from file discovery and overlaps (Spec §3, §7)."""
    notices: list[SummaryNotice] = []

    # 1. Absent (removed) detail files -> Important (Spec §3, §7)
    for rec in plan.absent_records:
        disp = display_rel_path(rec.relative_path)
        row_count = len(rec.rows)
        invoices = sorted({r.invoice_for_c for r in rec.rows if r.invoice_for_c})
        inv_text = "、".join(invoices) if invoices else "无关联发票"
        notices.append(
            SummaryNotice(
                level=NOTICE_LEVEL_IMPORTANT,
                code="removed_detail_file",
                title="归档目录中已删去明细文件",
                message=(
                    f"明细文件 {disp} 不在归档目录里了，将删去 {row_count} 行，涉及 {inv_text}。"
                    "确认并保存后生效；如非有意删去，请先放弃本次结果并检查归档目录。"
                ),
                action="确认是否为有意撤销该明细；若误删请放弃本次结果并恢复文件后重新开始。",
                source_display=disp,
                source_file=rec.relative_path,
                category="identity",
                kind="info",
            )
        )

    # 2. Unreadable files -> Important (Spec §3, §7)
    for entry, _prior_rec in plan.unreadable_retained:
        disp = display_rel_path(entry.relative_path)
        reason = f"（{entry.error}）" if entry.error else ""
        notices.append(
            SummaryNotice(
                level=NOTICE_LEVEL_IMPORTANT,
                code="unreadable_detail_retained",
                title="明细文件暂时无法读取，已沿用上次的行",
                message=f"本次未读 {disp}{reason}，已沿用上次的行，请稍后重试。{_UNREADABLE_DETAIL_ACTION_TEXT}",
                action=_UNREADABLE_DETAIL_ACTION_TEXT,
                source_display=disp,
                source_file=entry.relative_path,
                category="supplement",
                kind="uncertain",
            )
        )
    for entry in plan.unreadable_new:
        disp = display_rel_path(entry.relative_path)
        reason = f"（{entry.error}）" if entry.error else ""
        notices.append(
            SummaryNotice(
                level=NOTICE_LEVEL_IMPORTANT,
                code="unreadable_detail_new",
                title="新明细文件暂时无法读取，本次未计入",
                message=f"本次未读 {disp}{reason}，因以前未读入过，本次未计入，请稍后重试。{_UNREADABLE_DETAIL_ACTION_TEXT}",
                action=_UNREADABLE_DETAIL_ACTION_TEXT,
                source_display=disp,
                source_file=entry.relative_path,
                category="supplement",
                kind="uncertain",
            )
        )

    # 3. Duplicate original documents involving at least one newly read file -> Important (Spec §3)
    for overlap in overlaps:
        if not overlap.involves_new_file:
            continue
        files_text = "；".join(display_rel_path(f) for f in overlap.files)
        inv_text = "、".join(overlap.invoices) if overlap.invoices else "无关联发票"
        notices.append(
            SummaryNotice(
                level=NOTICE_LEVEL_IMPORTANT,
                code="duplicate_origin_doc",
                title="原单在两份明细里都出现（两份都会计入）",
                message=(
                    f"原单“{overlap.origin_doc_label}”同时出现在多份明细中，两份都会计入。"
                    f"涉及明细：{files_text}；涉及发票：{inv_text}。"
                    "若存在重复计费，请放弃本次结果，在归档目录中删掉重复的行或多余的那份明细后再运行；"
                    "若确为两笔独立费用，可照常保存。"
                ),
                action="在归档目录打开相关明细核对是否重复，必要时删掉重复行或旧文件后重新运行。",
                source_display=files_text,
                source_file=overlap.files[0],
                category="identity",
                kind="conflict",
            )
        )

    # 4. Skipped temp/non-detail files -> General (Spec §7)
    for rel_path, reason in plan.skipped_entries:
        disp = display_rel_path(rel_path)
        notices.append(
            SummaryNotice(
                level=NOTICE_LEVEL_GENERAL,
                code="skipped_file",
                title="已跳过非明细或临时文件",
                message=f"已跳过 {disp}（{reason}），未纳入本次汇总。",
                action="无需处理；如该文件需纳入汇总，请确认格式为 .xlsx 并放入对应明细文件夹。",
                source_display=disp,
                source_file=rel_path,
                category="supplement",
                kind="info",
            )
        )

    return tuple(notices)
