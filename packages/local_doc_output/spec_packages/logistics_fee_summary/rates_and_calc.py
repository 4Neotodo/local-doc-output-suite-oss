"""Exchange-rate reuse queue, on-demand prompts, refill handling, and
Original-Currency / C-table calculations (Spec §4, §6, §7; 接口约定 I-4).
"""

from __future__ import annotations

from collections import defaultdict
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass
from decimal import Decimal
from typing import Any

from .models import (
    CATEGORY_KEYS,
    CATEGORY_LABELS,
    CRow,
    CurrencyRateRecord,
    DiscoveryPlan,
    ExchangeRateInvalidError,
    FileReadResult,
    FileRecord,
    INCLUSION_INCLUDED,
    INCLUSION_PENDING,
    NOTICE_LEVEL_IMPORTANT,
    NegativeCategoryRecord,
    OriginalCurrencyRow,
    SCOPE_ALL,
    SCOPE_INVOLVED,
    SOURCE_ORDER,
    SummaryNotice,
    SummaryRow,
    SummaryState,
    canonical_decimal_str,
    display_rel_path,
    is_cny_currency,
    parse_decimal,
    round_fen,
    zero_category_amounts,
)

_SOURCE_ORDER_INDEX = {key: idx for idx, key in enumerate(SOURCE_ORDER)}


def format_rate_display(rate: Decimal) -> str:
    """Format exchange rate cleanly (at least 2 decimal places, e.g. 7.20, 7.00, 7.125)."""
    text = canonical_decimal_str(rate) or "0"
    if "." not in text:
        return f"{text}.00"
    decimals = len(text.split(".", 1)[1])
    if decimals < 2:
        return f"{rate:.2f}"
    return text


def format_money_display(amount: Decimal) -> str:
    """Format monetary amount with 2 decimal places for plain-Chinese notices."""
    return f"{round_fen(amount):.2f}"


# ---------------------------------------------------------------------------
# Exchange-Rate Reuse Queue & On-Demand Prompts (Spec §4, V1-P2, V2-P1, I-4)
# ---------------------------------------------------------------------------

@dataclass(frozen=True, slots=True)
class RateResolutionResult:
    """Outcome of exchange-rate reuse + new-rate prompts + optional refill prompts."""

    active_records: dict[str, FileRecord]
    last_currency_rates: dict[str, CurrencyRateRecord]
    reused_row_count: int
    prompted_new_currencies: tuple[str, ...]
    refilled_invoices: frozenset[str]
    refilled_row_count: int


def _collect_removed_rate_queues(
    removed_records: Sequence[FileRecord],
) -> dict[tuple[Any, ...], list[Decimal]]:
    """Build per-business-key queue of old foreign-currency rates from removed rows."""
    queues: dict[tuple[Any, ...], list[Decimal]] = defaultdict(list)
    for rec in sorted(removed_records, key=lambda r: r.relative_path):
        for row in rec.rows:
            if row.is_foreign_currency_row() and row.exchange_rate is not None and row.exchange_rate > 0:
                queues[row.business_rate_key()].append(row.exchange_rate)
    return queues


def _apply_reuse_queue(
    removed_records: Sequence[FileRecord],
    new_rows_by_path: Mapping[str, list[SummaryRow]],
) -> tuple[dict[str, list[SummaryRow]], dict[str, list[Decimal]], int]:
    """Reuse old exchange rates from removed rows by 7-item key + occurrence count.

    Returns ``(rows_needing_rate_by_currency, ambiguous_ref_rates_by_currency, reused_count)``.
    """
    old_queues = _collect_removed_rate_queues(removed_records)

    new_groups: dict[tuple[Any, ...], list[SummaryRow]] = defaultdict(list)
    for rel_path in sorted(new_rows_by_path):
        for row in new_rows_by_path[rel_path]:
            if row.is_foreign_currency_row():
                new_groups[row.business_rate_key()].append(row)

    rows_needing_rate: dict[str, list[SummaryRow]] = defaultdict(list)
    ambiguous_refs: dict[str, list[Decimal]] = defaultdict(list)
    reused_count = 0

    for key, new_rows in new_groups.items():
        old_rates = old_queues.get(key, [])
        m = len(old_rates)
        n = len(new_rows)
        currency = new_rows[0].currency

        if m == 0:
            rows_needing_rate[currency].extend(new_rows)
            continue

        distinct_old = list(dict.fromkeys(old_rates))
        if len(distinct_old) == 1:
            # Unambiguous single historical rate: reuse for first min(m, n) rows
            rate0 = distinct_old[0]
            reuse_n = min(m, n)
            for row in new_rows[:reuse_n]:
                row.exchange_rate = rate0
            reused_count += reuse_n
            if n > m:
                rows_needing_rate[currency].extend(new_rows[m:])
        else:
            # Multiple distinct historical rates for the same 7-item business content
            if n == m:
                for row, old_rate in zip(new_rows, old_rates):
                    row.exchange_rate = old_rate
                reused_count += n
            else:
                # Ambiguous count change with differing old rates -> ask all as new with reference hints
                rows_needing_rate[currency].extend(new_rows)
                for r in distinct_old:
                    if r not in ambiguous_refs[currency]:
                        ambiguous_refs[currency].append(r)

    return rows_needing_rate, ambiguous_refs, reused_count


def build_new_rates_request(
    rows_needing_rate: Mapping[str, Sequence[SummaryRow]],
    ambiguous_refs: Mapping[str, Sequence[Decimal]],
    last_currency_rates: Mapping[str, CurrencyRateRecord],
) -> dict[str, Any]:
    """Construct ``run.request-options`` payload for new foreign-currency rows (接口约定 I-4)."""
    options: list[dict[str, Any]] = []
    for currency in sorted(rows_needing_rate):
        hints: list[str] = []
        refs = ambiguous_refs.get(currency, ())
        if refs:
            refs_text = "、".join(format_rate_display(r) for r in refs)
            hints.append(f"同单同名行原汇率有 {refs_text}")
        last_rec = last_currency_rates.get(currency)
        if last_rec is not None:
            hints.append(f"上次 {currency} {format_rate_display(last_rec.rate)}（{last_rec.updated_date}）")
        elif not hints:
            hints.append("暂无上次汇率参考，请填写本次汇率")

        invoices = sorted({r.invoice_for_c or r.invoice_raw for r in rows_needing_rate[currency] if (r.invoice_for_c or r.invoice_raw)})
        inv_suffix = f"（涉及票：{'、'.join(invoices)}）" if invoices else ""
        options.append(
            {
                "option_id": f"rate_{currency}",
                "label": f"{currency} 汇率（1 {currency} ＝ 人民币）{inv_suffix}",
                "currency": currency,
                "minimum_exclusive": "0",
                "allow_blank": False,
                "hint": "；".join(hints),
            }
        )
    return {
        "title": "填写本次外币汇率",
        "help": "本次新读入外币明细，请填写 1 外币折合人民币的汇率（大于 0）。参考汇率不会自动填入；取消后本次不生成新结果。",
        "allow_skip": False,
        "options": options,
    }


def _collect_refill_groups(
    active_records: Mapping[str, FileRecord],
) -> list[tuple[str, str, Decimal, list[SummaryRow], tuple[str, ...]]]:
    """Group active foreign-currency rows by ``(relative_path, currency, current_rate)`` (Spec §4 V2-P2, M3-A3)."""
    buckets: dict[tuple[str, str, str], tuple[Decimal, list[SummaryRow]]] = {}
    for rel_path in sorted(active_records):
        rec = active_records[rel_path]
        for row in rec.rows:
            if not row.is_foreign_currency_row() or row.exchange_rate is None or row.exchange_rate <= 0:
                continue
            rate_key = canonical_decimal_str(row.exchange_rate) or ""
            bucket_key = (rel_path, row.currency, rate_key)
            if bucket_key not in buckets:
                buckets[bucket_key] = (row.exchange_rate, [])
            buckets[bucket_key][1].append(row)

    groups: list[tuple[str, str, Decimal, list[SummaryRow], tuple[str, ...]]] = []
    # Sort deterministically by (rel_path, currency, rate descending so higher/older order is stable or rate value)
    for (rel_path, currency, _), (rate, rows) in sorted(
        buckets.items(),
        key=lambda item: (item[0][0], item[0][1], item[1][0]),
    ):
        invoices = tuple(
            sorted({r.invoice_for_c or r.invoice_raw for r in rows if (r.invoice_for_c or r.invoice_raw)})
        )
        groups.append((rel_path, currency, rate, rows, invoices))
    return groups


def build_refill_rates_request(
    groups: Sequence[tuple[str, str, Decimal, Sequence[SummaryRow], tuple[str, ...]]],
    last_currency_rates: Mapping[str, CurrencyRateRecord],
) -> dict[str, Any]:
    """Construct ``run.request-options`` payload for ``重填汇率`` (Spec §4, V2-P2, M3-A3, 接口约定 I-4)."""
    options: list[dict[str, Any]] = []
    for idx, (rel_path, currency, rate, _rows, invoices) in enumerate(groups, start=1):
        disp_path = display_rel_path(rel_path)
        rate_str = format_rate_display(rate)
        inv_text = "、".join(invoices) if invoices else "无关联发票"
        hints = [f"留空保持现汇率 {rate_str} 不变"]
        last_rec = last_currency_rates.get(currency)
        if last_rec is not None:
            hints.append(f"上次 {currency} {format_rate_display(last_rec.rate)}（{last_rec.updated_date}）")
        options.append(
            {
                "option_id": f"refill_{idx}",
                "label": f"{disp_path}｜{currency} 现汇率 {rate_str}（{inv_text}）",
                "relative_path": rel_path,
                "currency": currency,
                "current_rate": canonical_decimal_str(rate),
                "invoices": list(invoices),
                "minimum_exclusive": "0",
                "allow_blank": True,
                "hint": "；".join(hints),
            }
        )
    return {
        "title": "重填汇率",
        "help": "请只填写需要改正的新汇率，留空的项保持原汇率不变。取消后本次不生成新结果。",
        "allow_skip": False,
        "options": options,
    }


def _parse_positive_rate(raw: object, *, label: str) -> Decimal:
    if raw is None or isinstance(raw, bool):
        raise ExchangeRateInvalidError(f"missing exchange rate for {label}")
    text = str(raw).strip()
    if not text:
        raise ExchangeRateInvalidError(f"blank exchange rate for {label}")
    val = parse_decimal(text)
    if val is None or val <= 0:
        raise ExchangeRateInvalidError(
            f"invalid exchange rate {raw!r} for {label}",
            user_message=f"“{label}”填写的汇率无效，请填写大于 0 的有效数字后重新开始。",
        )
    return val


def resolve_exchange_rates(
    *,
    plan: DiscoveryPlan,
    read_results: Mapping[str, FileReadResult],
    prior_state: SummaryState,
    refill_exchange_rates: bool,
    run_date_iso: str,
    request_options_fn: Callable[[dict[str, Any]], Mapping[str, Any]] | None,
) -> RateResolutionResult:
    """Apply reuse queue, prompt for new foreign currencies, and handle optional refill.

    Never catches or swallows ``RunInputCancelled``.
    """
    last_rates: dict[str, CurrencyRateRecord] = dict(prior_state.last_currency_rates)

    # Clone newly read rows so we can assign rates cleanly
    new_rows_by_path: dict[str, list[SummaryRow]] = {
        rel_path: [row.clone() for row in res.rows]
        for rel_path, res in read_results.items()
    }

    rows_needing_rate, ambiguous_refs, reused_count = _apply_reuse_queue(
        plan.removed_records,
        new_rows_by_path,
    )

    prompted_new_currencies: tuple[str, ...] = ()
    if rows_needing_rate:
        if not callable(request_options_fn):
            raise ExchangeRateInvalidError(
                "run.request-options service unavailable for foreign currency rates"
            )
        request = build_new_rates_request(rows_needing_rate, ambiguous_refs, last_rates)
        answers = request_options_fn(request)
        if not isinstance(answers, Mapping):
            raise ExchangeRateInvalidError("run.request-options returned non-mapping response")
        prompted_list: list[str] = []
        for option in request["options"]:
            currency = str(option["currency"])
            option_id = str(option["option_id"])
            raw_val = answers.get(option_id)
            if raw_val is None and currency in answers:
                raw_val = answers[currency]
            rate = _parse_positive_rate(raw_val, label=f"{currency} 汇率")
            for row in rows_needing_rate[currency]:
                row.exchange_rate = rate
            last_rates[currency] = CurrencyRateRecord(
                currency=currency,
                rate=rate,
                updated_date=run_date_iso,
            )
            prompted_list.append(currency)
        prompted_new_currencies = tuple(prompted_list)

    # Assemble active FileRecords (cloned rows so refill mutations stay isolated)
    active_records: dict[str, FileRecord] = {}
    for _entry, rec in plan.unchanged:
        active_records[rec.relative_path] = rec.with_rows(tuple(r.clone() for r in rec.rows))
    for _entry, rec in plan.moved:
        active_records[rec.relative_path] = rec.with_rows(tuple(r.clone() for r in rec.rows))
    for _entry, rec in plan.unreadable_retained:
        active_records[rec.relative_path] = rec.with_rows(tuple(r.clone() for r in rec.rows))
    for rel_path, res in read_results.items():
        active_records[rel_path] = FileRecord(
            relative_path=rel_path,
            source_key=res.source_key,
            sha256=res.sha256,
            rows=tuple(new_rows_by_path[rel_path]),
            notices=tuple(res.notices),
            origin_doc_invoices={k: tuple(v) for k, v in res.origin_doc_invoices.items()},
            origin_doc_labels=dict(res.origin_doc_labels),
            skipped_into_summary=bool(res.skipped_into_summary),
            extra_columns_order=tuple(res.extra_columns_order),
        )

    # Handle optional 重填汇率 (Spec §4 V1-P2, V2-P2, M3-A3)
    refilled_invoices: set[str] = set()
    refilled_row_count = 0
    if refill_exchange_rates:
        groups = _collect_refill_groups(active_records)
        if groups:
            if not callable(request_options_fn):
                raise ExchangeRateInvalidError(
                    "run.request-options service unavailable for refill_exchange_rates"
                )
            refill_request = build_refill_rates_request(groups, last_rates)
            answers = request_options_fn(refill_request)
            if not isinstance(answers, Mapping):
                raise ExchangeRateInvalidError("run.request-options returned non-mapping response")
            for option, (rel_path, currency, old_rate, rows, _invs) in zip(
                refill_request["options"], groups
            ):
                option_id = str(option["option_id"])
                raw_val = answers.get(option_id, "")
                if raw_val is None or str(raw_val).strip() == "":
                    continue
                new_rate = _parse_positive_rate(raw_val, label=str(option["label"]))
                if new_rate != old_rate:
                    for row in rows:
                        row.exchange_rate = new_rate
                        if row.invoice_for_c:
                            refilled_invoices.add(row.invoice_for_c)
                    refilled_row_count += len(rows)
                    last_rates[currency] = CurrencyRateRecord(
                        currency=currency,
                        rate=new_rate,
                        updated_date=run_date_iso,
                    )

    return RateResolutionResult(
        active_records=active_records,
        last_currency_rates=last_rates,
        reused_row_count=reused_count,
        prompted_new_currencies=prompted_new_currencies,
        refilled_invoices=frozenset(refilled_invoices),
        refilled_row_count=refilled_row_count,
    )


# ---------------------------------------------------------------------------
# Row Ordering, Involved Invoices, Original Currency & C Calculation (Spec §4)
# ---------------------------------------------------------------------------

@dataclass(frozen=True, slots=True)
class CalculationResult:
    detail_rows: tuple[SummaryRow, ...]
    original_currency_rows: tuple[OriginalCurrencyRow, ...]
    c_rows: tuple[CRow, ...]
    involved_invoices: frozenset[str]
    zero_c_invoices: tuple[tuple[str, str], ...]
    negative_categories: tuple[NegativeCategoryRecord, ...]
    notices: tuple[SummaryNotice, ...]


def sort_detail_rows(records: Mapping[str, FileRecord]) -> tuple[SummaryRow, ...]:
    """Deterministically sort all active cumulative detail rows (matches sample workbook)."""
    rows: list[SummaryRow] = []
    for rec in records.values():
        if rec.skipped_into_summary:
            continue
        rows.extend(rec.rows)
    rows.sort(
        key=lambda r: (
            _SOURCE_ORDER_INDEX.get(r.source_key, 99),
            r.source_detail_file,
            r.source_row,
            r.split_index,
        )
    )
    return tuple(rows)


def compute_involved_invoices(
    *,
    removed_records: Sequence[FileRecord],
    read_results: Mapping[str, FileReadResult],
    refilled_invoices: frozenset[str],
) -> frozenset[str]:
    """Invoices touched by deleted rows, newly read rows, or refilled exchange rates.

    Moved files and unreadable-retained files do NOT count as involved (Spec §4).
    """
    involved: set[str] = set(refilled_invoices)
    for rec in removed_records:
        for row in rec.rows:
            if row.invoice_for_c:
                involved.add(row.invoice_for_c)
    for res in read_results.values():
        if res.skipped_into_summary:
            continue
        for row in res.rows:
            if row.invoice_for_c:
                involved.add(row.invoice_for_c)
    return frozenset(involved)


def _ordered_existing_invoices(detail_rows: Sequence[SummaryRow]) -> list[str]:
    """Order existing invoices: included rows first (in appearance order), then pending-only."""
    ordered: list[str] = []
    seen: set[str] = set()
    for row in detail_rows:
        if row.c_inclusion == INCLUSION_INCLUDED and row.invoice_for_c and row.invoice_for_c not in seen:
            seen.add(row.invoice_for_c)
            ordered.append(row.invoice_for_c)
    for row in detail_rows:
        if row.c_inclusion == INCLUSION_PENDING and row.invoice_for_c and row.invoice_for_c not in seen:
            seen.add(row.invoice_for_c)
            ordered.append(row.invoice_for_c)
    return ordered


def calculate_summary_tables(
    *,
    active_records: Mapping[str, FileRecord],
    removed_records: Sequence[FileRecord],
    read_results: Mapping[str, FileReadResult],
    refilled_invoices: frozenset[str],
    c_export_scope: str,
) -> CalculationResult:
    """Compute sorted detail rows, full Original-Currency table, and scoped C table."""
    detail_rows = sort_detail_rows(active_records)
    involved_invoices = compute_involved_invoices(
        removed_records=removed_records,
        read_results=read_results,
        refilled_invoices=refilled_invoices,
    )
    existing_invoices = _ordered_existing_invoices(detail_rows)
    existing_set = set(existing_invoices)

    # Group detail rows by invoice_for_c
    rows_by_invoice: dict[str, list[SummaryRow]] = defaultdict(list)
    for row in detail_rows:
        if row.invoice_for_c:
            rows_by_invoice[row.invoice_for_c].append(row)

    # 1. Original-Currency table (always full cumulative; deleted invoices excluded; negatives preserved)
    original_currency_rows: list[OriginalCurrencyRow] = []
    for inv in existing_invoices:
        inv_rows = rows_by_invoice[inv]
        currencies = sorted(
            {r.currency for r in inv_rows if r.currency},
            key=lambda c: (0 if is_cny_currency(c) else 1, c),
        )
        for currency in currencies:
            totals = zero_category_amounts()
            for r in inv_rows:
                if r.currency != currency or r.c_inclusion != INCLUSION_INCLUDED:
                    continue
                for cat in CATEGORY_KEYS:
                    val = r.category_amounts.get(cat)
                    if val is not None:
                        totals[cat] += val
            original_currency_rows.append(
                OriginalCurrencyRow(
                    invoice_no=inv,
                    currency=currency,
                    category_amounts=totals,
                )
            )

    # 2. Target invoice list for C table (Spec §4, M3-P1)
    deleted_involved = sorted(involved_invoices - existing_set)
    if c_export_scope == SCOPE_ALL:
        # 全部票 ＝ 汇总表里现有的票 ＋ 本次涉及的票
        c_target_invoices = [*existing_invoices, *deleted_involved]
    else:
        # 本次涉及的票
        c_target_invoices = [
            *[inv for inv in existing_invoices if inv in involved_invoices],
            *deleted_involved,
        ]

    # 3. C table calculation: per-row round-to-fen, sum per invoice/category, clamp negatives to 0
    c_rows: list[CRow] = []
    zero_c_invoices: list[tuple[str, str]] = []
    negative_categories: list[NegativeCategoryRecord] = []
    calc_notices: list[SummaryNotice] = []

    for inv in c_target_invoices:
        inv_rows = rows_by_invoice.get(inv, [])
        included_rows = [r for r in inv_rows if r.c_inclusion == INCLUSION_INCLUDED]
        pending_rows = [r for r in inv_rows if r.c_inclusion == INCLUSION_PENDING]

        rmb_sums = zero_category_amounts()
        orig_by_cat_currency: dict[str, dict[str, Decimal]] = {
            cat: defaultdict(lambda: Decimal("0")) for cat in CATEGORY_KEYS
        }

        for r in included_rows:
            rate = Decimal("1") if is_cny_currency(r.currency) else r.exchange_rate
            if rate is None or rate <= 0:
                raise ExchangeRateInvalidError(
                    f"missing exchange rate for {inv} ({r.currency})"
                )
            for cat in CATEGORY_KEYS:
                orig = r.category_amounts.get(cat)
                if orig is None:
                    continue
                rmb_sums[cat] += round_fen(orig * rate)
                orig_by_cat_currency[cat][r.currency] += orig

        c_amounts = zero_category_amounts()
        clamped_any_negative = False
        for cat in CATEGORY_KEYS:
            total_rmb = rmb_sums[cat]
            if total_rmb < 0:
                clamped_any_negative = True
                c_amounts[cat] = Decimal("0")
                orig_parts = [
                    f"{curr} {format_money_display(amt)}"
                    for curr, amt in sorted(
                        orig_by_cat_currency[cat].items(),
                        key=lambda kv: (0 if is_cny_currency(kv[0]) else 1, kv[0]),
                    )
                    if amt != 0
                ]
                orig_summary = "、".join(orig_parts) or f"RMB {format_money_display(total_rmb)}"
                cat_label = CATEGORY_LABELS[cat]
                negative_categories.append(
                    NegativeCategoryRecord(
                        invoice_no=inv,
                        category_key=cat,
                        category_label=cat_label,
                        rmb_total=total_rmb,
                        original_currency_summary=orig_summary,
                    )
                )
                calc_notices.append(
                    SummaryNotice(
                        level=NOTICE_LEVEL_IMPORTANT,
                        code="negative_category_total",
                        title="某类费用合计为负，C 表已写 0",
                        message=(
                            f"发票 {inv} 的{cat_label}折算人民币合计为 {format_money_display(total_rmb)} 元"
                            f"（原币合计：{orig_summary}），因 C 表不收负数已写 0，原币底表照实列出。"
                        ),
                        action="请核对归档目录中该发票的相关费用及贷项冲减明细。",
                        source_display=f"发票 {inv}（{cat_label}）",
                        category="amount",
                        kind="total_difference",
                    )
                )
            else:
                c_amounts[cat] = total_rmb

        is_all_zero = all(v == 0 for v in c_amounts.values())
        zero_reason = ""
        if is_all_zero:
            if not inv_rows:
                zero_reason = "明细已删去"
            elif not included_rows and pending_rows:
                zero_reason = "只有待补行"
            elif clamped_any_negative:
                zero_reason = "某类合计为负写 0"
            else:
                zero_reason = "金额为 0"
            zero_c_invoices.append((inv, zero_reason))

        c_rows.append(
            CRow(
                invoice_no=inv,
                category_amounts_rmb=c_amounts,
                is_all_zero=is_all_zero,
                zero_reason=zero_reason,
            )
        )

    return CalculationResult(
        detail_rows=detail_rows,
        original_currency_rows=tuple(original_currency_rows),
        c_rows=tuple(c_rows),
        involved_invoices=involved_invoices,
        zero_c_invoices=tuple(zero_c_invoices),
        negative_categories=tuple(negative_categories),
        notices=tuple(calc_notices),
    )


# ---------------------------------------------------------------------------
# Check-Page Summary & Exact 4 No-Add/No-Delete Messages (Spec §4, M3-P2, M4-P3)
# ---------------------------------------------------------------------------

def build_check_page_summary(
    *,
    plan: DiscoveryPlan,
    read_results: Mapping[str, FileReadResult],
    rate_result: RateResolutionResult,
    calc_result: CalculationResult,
    c_export_scope: str,
    is_first_run: bool,
) -> tuple[str, str]:
    """Build plain-Chinese ``user_summary`` and ``user_detail`` for the check page.

    Strictly avoids developer jargon (no run-id, snapshot, diagnostic, hash, or cell letters).
    """
    added_count = len(plan.added_or_modified)
    removed_count = len(plan.removed_records)
    moved_count = len(plan.moved)
    refilled_count = rate_result.refilled_row_count
    c_count = len(calc_result.c_rows)

    no_add_no_delete = (added_count == 0 and removed_count == 0 and refilled_count == 0)

    # Exact 4 wording templates required by Spec §4 (M3-P2, M4-P3)
    if no_add_no_delete:
        if moved_count == 0 and c_export_scope == SCOPE_INVOLVED:
            headline = "没有新的或改过的明细，C 里没有票，不用交给 下游汇总系统"
        elif moved_count > 0 and c_export_scope == SCOPE_INVOLVED:
            headline = f"有 {moved_count} 份明细挪了位置，保存后大表记新位置；C 里没有票，不用交给 下游汇总系统"
        elif moved_count == 0 and c_export_scope == SCOPE_ALL:
            headline = f"C 有 {c_count} 票（全部票）"
        else:
            headline = f"有 {moved_count} 份明细挪了位置，保存后大表记新位置；C 有 {c_count} 票（全部票）"
    else:
        new_rows_total = sum(len(r.rows) for r in read_results.values() if not r.skipped_into_summary)
        removed_rows_total = sum(len(r.rows) for r in plan.removed_records)
        scope_text = "全部票" if c_export_scope == SCOPE_ALL else "本次涉及的票"
        parts: list[str] = []
        if is_first_run:
            parts.append(f"首次汇总完成：新读入 {added_count} 份明细（共 {new_rows_total} 行）")
        else:
            if added_count:
                parts.append(f"新读入 {added_count} 份明细（{new_rows_total} 行）")
            if removed_count:
                parts.append(f"删去 {removed_count} 份旧明细（{removed_rows_total} 行）")
            if moved_count:
                parts.append(f"{moved_count} 份明细挪了位置")
            if refilled_count:
                parts.append(f"重填汇率更新 {refilled_count} 行")
        parts.append(f"C 表导出 {c_count} 票（{scope_text}）")
        headline = "；".join(parts) + "。"

    # Build structured plain-Chinese user_detail
    lines: list[str] = [headline]

    # Absent (deleted) files section (Spec §3, §9)
    if plan.absent_records:
        total_absent_rows = sum(len(rec.rows) for rec in plan.absent_records)
        absent_invs = sorted(
            {row.invoice_for_c for rec in plan.absent_records for row in rec.rows if row.invoice_for_c}
        )
        inv_text = "、".join(absent_invs) if absent_invs else "无关联发票"
        lines.append("")
        lines.append(
            f"以下明细不在归档目录里了，将删去 {total_absent_rows} 行，涉及 {inv_text}："
        )
        for rec in plan.absent_records:
            rec_invs = sorted({row.invoice_for_c for row in rec.rows if row.invoice_for_c})
            rec_inv_text = "、".join(rec_invs) if rec_invs else "无关联发票"
            lines.append(
                f"- {display_rel_path(rec.relative_path)}：将删去 {len(rec.rows)} 行，涉及 {rec_inv_text}"
            )

    # Modified / newly added files section
    if plan.added_or_modified:
        lines.append("")
        lines.append("本次新读入的明细：")
        for entry in plan.added_or_modified:
            res = read_results.get(entry.relative_path)
            new_n = len(res.rows) if res else 0
            old_rec = plan.modified_old_records.get(entry.relative_path)
            if old_rec is not None:
                lines.append(
                    f"- {display_rel_path(entry.relative_path)}（已修改）：删去 {len(old_rec.rows)} 行，读入 {new_n} 行"
                )
            else:
                lines.append(
                    f"- {display_rel_path(entry.relative_path)}（新增）：读入 {new_n} 行"
                )

    # Moved files section
    if plan.moved:
        lines.append("")
        lines.append(f"挪了位置的明细（{moved_count} 份，未重读）：")
        for entry, rec in plan.moved:
            lines.append(f"- {display_rel_path(entry.relative_path)}（沿用 {len(rec.rows)} 行）")

    # Refill exchange rates section
    if rate_result.refilled_invoices:
        lines.append("")
        lines.append(
            f"重填汇率涉及的票（{len(rate_result.refilled_invoices)} 票）："
            + "、".join(sorted(rate_result.refilled_invoices))
        )

    # Involved invoices & C summary
    lines.append("")
    if calc_result.involved_invoices:
        lines.append(
            f"本次涉及的票（{len(calc_result.involved_invoices)} 票）："
            + "、".join(sorted(calc_result.involved_invoices))
        )
    else:
        lines.append("本次涉及的票：无")
    lines.append(
        f"累计汇总明细共 {len(calc_result.detail_rows)} 行；"
        f"原币底表共 {len(calc_result.original_currency_rows)} 行；"
        f"本次 C 表共 {c_count} 票。"
    )
    if calc_result.zero_c_invoices:
        zeros_text = "、".join(f"{inv}（{reason}）" for inv, reason in calc_result.zero_c_invoices)
        lines.append(f"本次 C 写 0 的票：{zeros_text}")

    return headline, "\n".join(lines)
