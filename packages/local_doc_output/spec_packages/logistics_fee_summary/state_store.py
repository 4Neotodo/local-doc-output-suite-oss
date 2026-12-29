"""Cumulative state persistence and recovery-marker validation for ``logistics_fee_summary``.

Follows ``方案/接口约定.md`` 附二:
- ``prepare_state_for_kernel`` never raises on missing or corrupted state.
  When formal outputs already exist without a valid ``current_state.json``, it
  returns a sentinel dict ``{"_corrupted": True, ...}`` so the kernel enters
  ``execute()`` where ``load_state_from_context`` raises ``StateCorruptedError``
  and ``describe_failure`` presents the exact recovery instruction.
"""

from __future__ import annotations

from collections.abc import Mapping
from pathlib import Path
from typing import Any

from local_doc_output.phase_b.canonical_json import (
    parse_canonical_json_bytes,
    stable_json_bytes,
)
from local_doc_output.phase_b.errors import PhaseBError

from .models import (
    CORRUPTED_STATE_MARKER_KEY,
    CORRUPTED_STATE_REASON_KEY,
    FileReadResult,
    FileRecord,
    StateCorruptedError,
    SummaryRow,
    SummaryState,
    normalize_rel_path,
)


def workspace_has_formal_outputs(workspace: Any) -> bool:
    """Return True if the workspace formal output directory contains any file/entry."""
    formal_dir = getattr(workspace, "formal_output_current", None)
    if formal_dir is None:
        return False
    path = Path(formal_dir)
    if not path.exists() or not path.is_dir():
        return False
    try:
        return any(path.iterdir())
    except OSError:
        return True


def prepare_state_for_kernel(
    *,
    state_bytes: bytes | None,
    workspace: Any,
) -> dict[str, Any] | None:
    """Read-only ``prepare_current_state`` hook implementation (接口约定 附二).

    - Clean first run (no state bytes and no formal outputs) -> ``None``.
    - Valid state bytes -> parsed canonical JSON dict.
    - Corrupted state bytes, OR missing state bytes when formal outputs exist
      -> sentinel dict ``{"_corrupted": True, "_corrupted_reason": ...}``.
      Never raises here so the kernel claims the run and delegates failure copy
      to ``describe_failure``.
    """
    has_outputs = workspace_has_formal_outputs(workspace)
    if state_bytes is None:
        if has_outputs:
            return {
                CORRUPTED_STATE_MARKER_KEY: True,
                CORRUPTED_STATE_REASON_KEY: "missing_with_existing_outputs",
            }
        return None
    try:
        parsed = parse_canonical_json_bytes(state_bytes)
        SummaryState.from_dict(parsed)
        return parsed
    except (PhaseBError, ValueError, TypeError, KeyError, OSError):
        return {
            CORRUPTED_STATE_MARKER_KEY: True,
            CORRUPTED_STATE_REASON_KEY: "corrupted_state_bytes",
        }


def load_state_from_context(
    current_state: Mapping[str, Any] | None,
    workspace: Any = None,
) -> tuple[SummaryState, bool]:
    """Decode ``context.current_state`` at the start of ``execute()``.

    Returns ``(state, is_first_run)``.
    Raises ``StateCorruptedError`` if state is marked corrupted/missing or invalid.
    """
    if current_state is None:
        if workspace is not None and workspace_has_formal_outputs(workspace):
            raise StateCorruptedError("current_state.json is missing while formal outputs exist")
        return SummaryState(), True

    if not isinstance(current_state, Mapping):
        raise StateCorruptedError("current_state is not a JSON object")

    if current_state.get(CORRUPTED_STATE_MARKER_KEY) is True:
        reason = str(current_state.get(CORRUPTED_STATE_REASON_KEY) or "corrupted")
        raise StateCorruptedError(f"current_state.json unavailable ({reason})")

    try:
        state = SummaryState.from_dict(current_state)
    except (ValueError, TypeError, KeyError) as exc:
        raise StateCorruptedError(f"current_state.json schema invalid: {exc}") from exc
    return state, False


def serialize_state(state: SummaryState) -> dict[str, Any]:
    """Serialize ``SummaryState`` into a validated ``utf8-json-stable-v1`` dict."""
    payload = state.to_dict()
    # Verify canonical JSON compatibility before handing to the kernel.
    stable_json_bytes(payload)
    return payload


def build_file_record(
    read_result: FileReadResult,
    rows: tuple[SummaryRow, ...],
) -> FileRecord:
    """Create an immutable ``FileRecord`` from a ``FileReadResult`` and finalized rows."""
    return FileRecord(
        relative_path=normalize_rel_path(read_result.relative_path),
        source_key=read_result.source_key,
        sha256=read_result.sha256,
        rows=tuple(rows),
        notices=tuple(read_result.notices),
        origin_doc_invoices={
            k: tuple(v) for k, v in read_result.origin_doc_invoices.items()
        },
        origin_doc_labels=dict(read_result.origin_doc_labels),
        skipped_into_summary=bool(read_result.skipped_into_summary),
        extra_columns_order=tuple(read_result.extra_columns_order),
    )
