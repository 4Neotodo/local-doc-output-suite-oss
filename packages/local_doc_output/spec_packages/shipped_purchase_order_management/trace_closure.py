"""Compatibility entry for the single DEV1 v1.2.3 trace contract."""

from __future__ import annotations

from . import canonical_runtime as canonical
from .code_closure_v1_2_3 import install_v1_2_3_code_closure


def install_trace_closure() -> None:
    """Install the same closure used by the package entry point."""

    install_v1_2_3_code_closure(canonical)
