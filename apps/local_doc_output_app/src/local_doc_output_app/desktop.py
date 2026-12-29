"""Phase C shared desktop shell over the existing Phase B application contracts."""

from __future__ import annotations

import base64
import html
import json
import os
import re
from dataclasses import asdict, dataclass, replace
from datetime import datetime, timezone, timedelta
from functools import cache
from pathlib import Path
from typing import Any, Mapping

from local_doc_output.phase_b.errors import PhaseBError
from local_doc_output.phase_b.manifest import MAX_MATERIAL_BYTES

from local_doc_output_app.activity import (
    bind_active_run_performance,
    collect_activity,
    current_run_performance,
    data_volume_bucket,
    durable_elapsed_seconds,
    estimate_operation,
    prepare_run_performance_context,
    read_pending_performance,
)
from local_doc_output_app.config import (
    AppConfig, check_health, environment_overrides, load_config, save_config,
    DEFAULT_PROVIDER_CALL_BUDGET, MAX_MODEL_CONCURRENCY, validate_config,
    DATA_HOME_ENV, choose_data_location, needs_data_location_choice,
)
from local_doc_output_app.instance import ensure_instance_server_from_environment
from local_doc_output_app.launcher import status as launcher_status
from local_doc_output_app.lifecycle import application_lifecycle_lock
from local_doc_output_app.services import (
    IncomingBatch,
    IncomingFile,
    bind_view_run_performance,
    display_service_text,
    guard_package_install,
    guard_package_uninstall,
    guard_package_update,
    runtime_configuration,
    recommended_model_concurrency,
    scan_incoming,
    snapshot_incoming,
    visible_formal_output_paths,
)

from local_doc_output_app import dependencies
from local_doc_output_app import __version__ as APP_VERSION
from local_doc_output import __version__ as KERNEL_VERSION
RUNTIME_VERSION = f"{KERNEL_VERSION} (phase-b-kernel:v1)"
DESKTOP_CYCLE_LOCK_TIMEOUT_SECONDS = 2.0
PAGE_DEFINITIONS = (
    ("work", "工作", "检查文件并开始处理"),
    ("results", "结果", "正式结果与历史版本"),
    ("settings", "设置", "功能、智能服务和保存位置"),
    ("workspace", "工作区管理", "选择已有工作区或在新位置开始"),
    ("maintenance", "技术维护", "处理记录与本地应用维护"),
)
DESIGN_ROOT = Path(__file__).resolve().parents[2] / "design" / "phase_c"
LOGO_PATH = DESIGN_ROOT / "claude_r2_handoff" / "prototype" / "assets" / "ai_data_toolbox_logo.svg"


@cache
def _logo_data_uri() -> str:
    return "data:image/svg+xml;base64," + base64.b64encode(LOGO_PATH.read_bytes()).decode("ascii")

@dataclass(frozen=True, slots=True)
class MaintenancePackageSnapshot:
    package_id: str
    package_version: str
    package_identity: str
    manifest_identity: str
    workspace_id: str
    reports_path: str
    history_path: str


@dataclass(frozen=True, slots=True)
class MaintenanceSnapshot:
    package: MaintenancePackageSnapshot | None
    run_state: str
    manager_reports_path: str


def page_contract() -> tuple[tuple[str, str, str], ...]:
    return PAGE_DEFINITIONS


def route_from_query(query: Mapping[str, Any]) -> str:
    value = query.get("page", "work")
    if isinstance(value, (list, tuple)):
        value = value[0] if value else "work"
    valid = {item[0] for item in PAGE_DEFINITIONS}
    return value if isinstance(value, str) and value in valid else "work"


def application_operation(config: AppConfig, operation, *, timeout_seconds: float = 0.0):
    """Run one package/runtime/recovery mutation under the single outer lock."""

    if not isinstance(config, AppConfig):
        raise TypeError("config must be an AppConfig")
    if not callable(operation):
        raise TypeError("operation must be callable")
    with application_lifecycle_lock(config.control_path, timeout_seconds=timeout_seconds):
        return operation()


def _css(st) -> None:
    st.markdown(
        """
        <style>
        :root {
            --ldos-paper: #f7f5ef;
            --ldos-surface: #fffefa;
            --ldos-ink: #1f2722;
            --ldos-muted: #687169;
            --ldos-line: #e3e1d8;
            --ldos-green: #176f3a;
            --ldos-green-soft: #e7f2e9;
            --ldos-blue-soft: #eaf2f6;
            --ldos-blue-ink: #31596b;
            --ldos-amber: #9b6a16;
            --ldos-danger: #a23d36;
        }
        html, body, .stApp {
            font-family: "Aptos", "Segoe UI", "Microsoft YaHei UI", sans-serif;
        }
        .stApp, [data-testid="stAppViewContainer"] {
            background: var(--ldos-paper);
            color: var(--ldos-ink);
        }
        [data-testid="stHeader"] { display: none !important; }
        [data-testid="stToolbar"], [data-testid="stDecoration"], [data-testid="stSidebar"] { display: none; }
        .block-container { max-width: 1180px; padding: 0 1.7rem 2.2rem; }
        h1, h2, h3, .ldos-page-title, .ldos-hero-title {
            color: var(--ldos-ink);
            font-family: "Aptos Display", "Segoe UI", "Microsoft YaHei UI", sans-serif;
            letter-spacing: -.025em;
        }
        h2, h3 { letter-spacing: -.012em; }
        code, pre, [data-testid="stCodeBlock"] {
            font-family: "Cascadia Mono", "SFMono-Regular", Consolas, monospace;
        }
        .st-key-ldos_brandbar {
            min-height: 68px;
            margin: 0 -1.7rem 1.9rem;
            padding: 0 1.7rem;
            background: rgba(255, 254, 250, .97);
            border-bottom: 1px solid var(--ldos-line);
        }
        .st-key-ldos_brandbar > div { min-height: 68px; display: flex; align-items: center; }
        .ldos-brand { display: flex; align-items: center; gap: .75rem; min-width: 220px; }
        .ldos-mark {
            width: 34px;
            height: 34px;
            border-radius: 10px;
            display: grid;
            place-items: center;
            color: var(--ldos-green);
            background: #dff0df;
            box-shadow: inset 0 0 0 1px #cce3ce;
        }
        .ldos-mark svg { width: 22px; height: 22px; }
        .ldos-brand-copy strong { display: block; font-size: 1.02rem; letter-spacing: .04em; }
        .ldos-brand-copy span { display: block; color: #879087; font-size: .68rem; letter-spacing: .18em; margin-top: .08rem; }
        .ldos-sr-only {
            position: absolute;
            width: 1px;
            height: 1px;
            padding: 0;
            margin: -1px;
            overflow: hidden;
            clip: rect(0, 0, 0, 0);
            white-space: nowrap;
            border: 0;
        }
        .st-key-ldos_nav {
            justify-content: flex-end;
            gap: .3rem;
            margin-top: -5.15rem;
            margin-bottom: 2.55rem;
            position: relative;
            z-index: 2;
        }
        .st-key-ldos_nav button {
            min-height: 2.35rem;
            color: #424a43 !important;
            font-weight: 650;
            padding: .58rem .85rem;
            border-radius: 999px !important;
            border: 1px solid transparent !important;
            background: transparent !important;
            box-shadow: none !important;
            transition: background-color .16s ease, color .16s ease;
        }
        .st-key-ldos_nav button:hover {
            color: var(--ldos-green) !important;
            background: #f0f1eb !important;
        }
        .st-key-ldos_nav button[kind="primary"] {
            color: var(--ldos-green) !important;
            border-color: #cfe4d3 !important;
            background: var(--ldos-green-soft) !important;
        }
        .st-key-ldos_nav_maintenance button {
            color: var(--ldos-blue-ink) !important;
            background: var(--ldos-blue-soft) !important;
        }
        .st-key-ldos_nav_maintenance button[kind="primary"] {
            border-color: #c9dce5 !important;
            background: #dfeef4 !important;
        }
        .ldos-page-heading { margin: .25rem 0 1.25rem; }
        .ldos-page-title, h1 { margin: 0; font-size: 1.88rem !important; line-height: 1.15; font-weight: 760; }
        .ldos-page-subtitle { color: var(--ldos-muted); font-size: 1rem; margin: .42rem 0 0; }
        .ldos-tech-banner {
            margin: 0 0 1.4rem;
            padding: .92rem 1.15rem;
            border: 1px solid #d5e4eb;
            border-radius: 13px;
            color: var(--ldos-blue-ink);
            background: var(--ldos-blue-soft);
            font-weight: 620;
        }
        .ldos-context {
            position: relative;
            padding: .95rem 1.15rem .95rem 1.35rem;
            border: 1px solid var(--ldos-line);
            border-radius: 14px;
            background: var(--ldos-surface);
            margin-bottom: 1.05rem;
            box-shadow: 0 10px 26px rgba(51, 58, 50, .045);
            overflow: hidden;
        }
        .ldos-context::before {
            content: "";
            position: absolute;
            inset: 0 auto 0 0;
            width: 4px;
            background: var(--ldos-green);
        }
        .ldos-context-main { display: flex; flex-wrap: wrap; align-items: center; gap: .5rem .75rem; }
        .ldos-eyebrow { color: #7a827b; font-size: .8rem; letter-spacing: .06em; }
        .ldos-context-name { font-size: 1.18rem; font-weight: 760; }
        .ldos-context a { color: var(--ldos-green); text-decoration: none; font-weight: 650; }
        .ldos-context-meta { color: var(--ldos-muted); font-size: .86rem; margin-top: .42rem; overflow-wrap: anywhere; }
        .ldos-state-pill {
            display: inline-flex;
            align-items: center;
            gap: .38rem;
            margin-left: auto;
            padding: .3rem .65rem;
            border-radius: 999px;
            color: var(--ldos-green);
            background: var(--ldos-green-soft);
            font-size: .8rem;
            font-weight: 700;
        }
        .ldos-state-pill::before { content: ""; width: 7px; height: 7px; border-radius: 50%; background: currentColor; }
        .ldos-section-heading { display: flex; align-items: center; justify-content: space-between; gap: 1rem; margin: .05rem 0 .35rem; }
        .ldos-section-heading-main { display: flex; align-items: center; gap: .65rem; }
        .ldos-step {
            width: 26px;
            height: 26px;
            display: inline-grid;
            place-items: center;
            flex: 0 0 26px;
            border-radius: 50%;
            background: var(--ldos-green);
            color: white;
            font-size: .82rem;
            font-weight: 760;
        }
        .ldos-section-heading strong { font-size: 1.05rem; }
        .ldos-section-note { color: var(--ldos-green); font-size: .84rem; font-weight: 700; }
        [data-testid="stVerticalBlockBorderWrapper"] {
            background: var(--ldos-surface);
            border-color: var(--ldos-line) !important;
            border-radius: 15px;
            box-shadow: 0 10px 28px rgba(51, 58, 50, .045);
        }
        [data-testid="stVerticalBlockBorderWrapper"] > div { padding: .15rem .25rem; }
        [data-testid="stAlert"] { border-radius: 11px; }
        [data-testid="stExpander"] { border-color: var(--ldos-line); border-radius: 11px; background: #fffefb; }
        .stButton > button, .stDownloadButton > button {
            min-height: 2.55rem;
            border-radius: 9px;
            border-color: #d8dbd2;
            color: #334039;
            background: #fffefa;
            font-weight: 680;
        }
        .stButton > button:hover, .stDownloadButton > button:hover { border-color: var(--ldos-green); color: var(--ldos-green); }
        .stButton > button[kind="primary"] {
            background: var(--ldos-green);
            border-color: var(--ldos-green);
            color: white;
            box-shadow: 0 5px 14px rgba(23, 111, 58, .16);
        }
        .stButton > button[kind="primary"]:hover { background: #115d30; border-color: #115d30; color: white; }
        .stButton > button:focus-visible, .stDownloadButton > button:focus-visible,
        .st-key-ldos_brandbar button:focus-visible, .ldos-footer a:focus-visible {
            outline: 3px solid rgba(23, 111, 58, .28);
            outline-offset: 2px;
        }
        .stTextInput input, .stNumberInput input, [data-baseweb="select"] > div,
        [data-testid="stFileUploaderDropzone"] { border-radius: 9px; border-color: #dcded7; background: #fffefa; }
        .ldos-hero {
            padding: 1.6rem 1.8rem;
            border: 1px solid var(--ldos-line);
            border-radius: 16px;
            background: var(--ldos-surface);
            box-shadow: 0 12px 30px rgba(51, 58, 50, .055);
            margin-bottom: 1.2rem;
        }
        .ldos-hero-kicker { color: var(--ldos-amber); font-size: .83rem; font-weight: 760; letter-spacing: .05em; }
        .ldos-hero-title { font-size: 1.72rem; line-height: 1.2; margin: .35rem 0 .38rem; }
        .ldos-hero p { color: var(--ldos-muted); margin: 0; }
        .ldos-hero-actions { display: flex; gap: .75rem; align-items: center; margin-top: 1rem; }
        .ldos-hero-actions a { text-decoration: none; font-weight: 700; border-radius: 9px; padding: .68rem 1rem; }
        .ldos-hero-primary { color: white !important; background: var(--ldos-green); }
        .ldos-hero-link { color: #3f4b44 !important; }
        .ldos-checklist-row { display: flex; justify-content: space-between; gap: 1rem; padding: .85rem 0; border-bottom: 1px solid #eceae2; }
        .ldos-checklist-row:last-child { border-bottom: 0; }
        .ldos-checklist-copy strong { display: block; }
        .ldos-checklist-copy span { color: var(--ldos-muted); font-size: .86rem; }
        .ldos-status-ok { color: var(--ldos-green); font-weight: 700; }
        .ldos-status-warn { color: var(--ldos-amber); font-weight: 700; }
        .ldos-stage-rail { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: .6rem; margin: 1rem .05rem .1rem; }
        .ldos-stage { position: relative; color: #9ca39c; font-size: .78rem; padding-top: .7rem; border-top: 2px solid #e6e6df; }
        .ldos-stage.is-done, .ldos-stage.is-current { color: #33453a; border-color: var(--ldos-green); }
        .ldos-stage.is-current { font-weight: 760; }
        .ldos-summary-grid { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: .8rem; margin-bottom: 1rem; }
        .ldos-summary-card { min-height: 126px; padding: 1rem; border: 1px solid var(--ldos-line); border-radius: 14px; background: var(--ldos-surface); }
        .ldos-summary-card strong { display: block; margin-bottom: .45rem; }
        .ldos-summary-card p { color: var(--ldos-muted); font-size: .88rem; line-height: 1.55; margin: .15rem 0; overflow-wrap: anywhere; }
        .ldos-footer {
            color: #7b847c;
            font-size: .8rem;
            border-top: 1px solid var(--ldos-line);
            margin-top: 2.2rem;
            padding: 1rem .1rem 0;
            display: flex;
            flex-wrap: wrap;
            justify-content: space-between;
            gap: .8rem 1.4rem;
        }
        .ldos-footer-links { display: flex; flex-wrap: wrap; gap: 1rem; }
        .ldos-footer a { color: #667067; text-decoration: none; font-weight: 620; }
        @media (max-width: 800px) {
            .block-container { padding-left: 1rem; padding-right: 1rem; }
            .st-key-ldos_brandbar { margin-left: -1rem; margin-right: -1rem; padding: .65rem 1rem; position: static; }
            .st-key-ldos_brandbar > div { align-items: center; }
            .st-key-ldos_nav { justify-content: flex-start; overflow-x: auto; flex-wrap: nowrap; margin: -.45rem 0 1.35rem; padding-bottom: .1rem; position: static; }
            .st-key-ldos_nav button { white-space: nowrap; }
            .ldos-summary-grid { grid-template-columns: 1fr; }
            .ldos-state-pill { margin-left: 0; }
        }
        @media (prefers-reduced-motion: reduce) {
            *, *::before, *::after { scroll-behavior: auto !important; transition: none !important; animation: none !important; }
        }
        </style>
        """,
        unsafe_allow_html=True,
    )
    st.markdown(
        """
        <style>
        :root {
            --ldos-paper: #f7f6f1;
            --ldos-surface: #ffffff;
            --ldos-surface-soft: #faf9f4;
            --ldos-ink: #22251f;
            --ldos-muted: #565b50;
            --ldos-quiet: #878c7d;
            --ldos-line: #e4e1d6;
            --ldos-line-soft: #edebe1;
            --ldos-green: #1f6a35;
            --ldos-green-dark: #174f27;
            --ldos-green-soft: #e9f3ea;
            --ldos-green-line: #c4dcc9;
            --ldos-amber: #8a5f07;
            --ldos-amber-soft: #faf3e1;
            --ldos-amber-line: #e7d3a7;
            --ldos-danger: #a83a30;
            --ldos-danger-soft: #faecea;
            --ldos-blue-soft: #eef3f6;
            --ldos-blue-line: #cfdee6;
            --ldos-blue-ink: #33566b;
            --ldos-radius: 14px;
            --ldos-radius-sm: 10px;
            --ldos-shadow: 0 1px 2px rgba(30, 32, 26, .04), 0 14px 34px rgba(30, 32, 26, .06);
        }
        html, body, .stApp {
            font-family: system-ui, -apple-system, "Segoe UI", "Microsoft YaHei", "PingFang SC", sans-serif;
            font-size: 15.5px;
            line-height: 1.6;
        }
        .stApp { background: var(--ldos-paper); color: var(--ldos-ink); }
        [data-testid="stAppViewContainer"] {
            color: var(--ldos-ink);
            background: linear-gradient(to bottom, rgba(255, 255, 255, .92) 0 65px, var(--ldos-paper) 65px);
        }
        [data-testid="stHeader"] { display: none !important; }
        [data-testid="stToolbar"], [data-testid="stDecoration"], [data-testid="stSidebar"] { display: none; }
        .block-container { max-width: 1180px; padding: 0 24px 0; min-height: 100vh; }
        .block-container > div:first-child { min-height: 100vh; display: flex; flex-direction: column; }
        .block-container > .stVerticalBlock { gap: 0 !important; }
        h1, h2, h3, .ldos-page-title, .ldos-hero-title {
            color: var(--ldos-ink);
            font-family: system-ui, -apple-system, "Segoe UI", "Microsoft YaHei", sans-serif;
            letter-spacing: .01em;
        }
        code, pre, [data-testid="stCodeBlock"], .ldos-path {
            font-family: "Cascadia Mono", "SFMono-Regular", Consolas, monospace;
        }
        .st-key-ldos_brandbar {
            height: 64px;
            min-height: 64px;
            margin: 0;
            padding: 0;
            background: transparent;
            border-bottom: 1px solid var(--ldos-line-soft);
        }
        .st-key-ldos_brandbar > div { min-height: 64px; display: flex; align-items: center; }
        .ldos-brand { display: flex; align-items: center; min-width: 0; }
        .ldos-brand-logo { display: block; width: 159px; height: 40px; overflow: hidden; flex: 0 0 auto; }
        .ldos-brand-logo img { display: block; width: 200px; max-width: none !important; height: 50px; margin: -5px 0 0 -18px; }
        .st-key-ldos_nav {
            justify-content: flex-end;
            gap: 4px;
            margin: -55px 0 34px;
            min-height: 46px;
            position: relative;
            z-index: 2;
        }
        .st-key-ldos_nav .stButton { width: auto; }
        .st-key-ldos_nav button {
            min-height: 36px;
            padding: 7px 13px;
            border: 0 !important;
            border-radius: 999px !important;
            background: transparent !important;
            color: var(--ldos-muted) !important;
            box-shadow: none !important;
            font-size: 14.5px;
            font-weight: 550;
        }
        .st-key-ldos_nav button:hover { background: var(--ldos-surface-soft) !important; color: var(--ldos-ink) !important; }
        .st-key-ldos_nav button[kind="primary"] {
            background: var(--ldos-green-soft) !important;
            color: var(--ldos-green-dark) !important;
            font-weight: 650;
        }
        .st-key-ldos_nav_maintenance { border-left: 1px solid var(--ldos-line); margin-left: 8px; padding-left: 8px; }
        .st-key-ldos_nav_maintenance button { color: var(--ldos-quiet) !important; font-weight: 500; }
        .st-key-ldos_nav_maintenance button[kind="primary"] { background: var(--ldos-blue-soft) !important; color: var(--ldos-blue-ink) !important; }
        .st-key-ldos_nav .stMarkdown { width: auto !important; }
        .ldos-nav-links { display: flex; align-items: center; justify-content: flex-end; gap: 4px; }
        .ldos-nav-link {
            display: inline-flex;
            min-height: 36px;
            align-items: center;
            padding: 7px 13px;
            border-radius: 999px;
            color: var(--ldos-muted) !important;
            font-size: 14.5px;
            font-weight: 550;
            line-height: 1;
            text-decoration: none !important;
        }
        .ldos-nav-link:hover { background: var(--ldos-surface-soft); color: var(--ldos-ink) !important; }
        .ldos-nav-link[aria-current="page"] { background: var(--ldos-green-soft); color: var(--ldos-green-dark) !important; font-weight: 650; }
        .ldos-nav-link--technical { border-left: 1px solid var(--ldos-line); border-radius: 0 999px 999px 0; margin-left: 8px; padding-left: 21px; color: var(--ldos-quiet) !important; font-weight: 500; }
        .ldos-nav-link--technical[aria-current="page"] { background: var(--ldos-blue-soft); color: var(--ldos-blue-ink) !important; }
        .ldos-page-heading { margin: 2px 0 22px; }
        .ldos-page-title, h1 { margin: 0 !important; padding: 0 !important; font-size: 24px !important; line-height: 1.3 !important; font-weight: 650; }
        .ldos-page-subtitle { color: var(--ldos-muted); font-size: 15px; margin: 4px 0 0; }
        .ldos-tech-banner {
            margin: 0 0 22px;
            padding: 14px 18px;
            border: 1px solid var(--ldos-blue-line);
            border-radius: var(--ldos-radius);
            color: var(--ldos-blue-ink);
            background: var(--ldos-blue-soft);
            font-size: 13.5px;
            font-weight: 550;
        }
        .ldos-feature-line {
            display: flex;
            align-items: baseline;
            gap: 10px;
            margin: 2px 0 16px;
            color: var(--ldos-quiet);
            font-size: 14.5px;
        }
        .ldos-feature-line strong { color: var(--ldos-ink); font-size: 21px; font-weight: 700; }
        .ldos-feature-line a { color: var(--ldos-green); font-size: 13.5px; text-decoration: none; }
        .st-key-ldos_workspace_card, .st-key-ldos_execution_card { margin-bottom: 18px; }
        .st-key-ldos_workspace_card [data-testid="stVerticalBlockBorderWrapper"],
        .st-key-ldos_execution_card [data-testid="stVerticalBlockBorderWrapper"] {
            background: var(--ldos-surface);
            border: 1px solid var(--ldos-line) !important;
            border-radius: var(--ldos-radius);
            box-shadow: var(--ldos-shadow);
        }
        .st-key-ldos_workspace_card [data-testid="stVerticalBlockBorderWrapper"] > div,
        .st-key-ldos_execution_card [data-testid="stVerticalBlockBorderWrapper"] > div { padding: 14px 22px 16px; }
        .ldos-section-heading { display: flex; align-items: center; justify-content: space-between; gap: 12px; margin: 0 0 12px; }
        .ldos-section-heading-main { display: flex; align-items: center; gap: 10px; }
        .ldos-step { width: 26px; height: 26px; display: grid; place-items: center; border-radius: 50%; background: var(--ldos-green); color: #fff; font-size: 13.5px; font-weight: 700; }
        .ldos-section-heading strong { font-size: 17.5px; font-weight: 650; }
        .ldos-section-note { color: var(--ldos-green-dark); font-size: 13px; font-weight: 600; }
        div[class*="st-key-ldos_folder_"] {
            min-height: 52px;
            padding: 7px 10px 7px 12px;
            border: 1px solid var(--ldos-line-soft);
            border-radius: var(--ldos-radius-sm);
            background: var(--ldos-surface-soft);
        }
        div[class*="st-key-ldos_folder_"] > div { display: grid; grid-template-columns: minmax(0, 1fr) auto; align-items: center; column-gap: 10px; }
        div[class*="st-key-ldos_folder_"] .stMarkdown { min-width: 0; }
        .ldos-folder-copy { display: flex; gap: 9px; align-items: baseline; min-width: 0; }
        .ldos-folder-label { color: var(--ldos-muted); font-size: 13.5px; font-weight: 600; flex: 0 0 auto; }
        .ldos-path { color: var(--ldos-muted); font-size: 12px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
        div[class*="st-key-ldos_folder_"] button { min-height: 32px; padding: 4px 12px; border-color: var(--ldos-green-line); color: var(--ldos-green-dark); }
        .ldos-status-embed {
            padding: 12px 18px;
            border: 1px solid var(--ldos-line-soft);
            border-radius: var(--ldos-radius-sm);
            background: var(--ldos-surface-soft);
        }
        .ldos-status-kicker { display: inline-flex; margin-bottom: 5px; padding: 2px 9px; border-radius: 999px; font-size: 12.5px; font-weight: 600; }
        .ldos-status-kicker.review { color: var(--ldos-amber); background: var(--ldos-amber-soft); border: 1px solid var(--ldos-amber-line); }
        .ldos-status-kicker.formal { color: var(--ldos-green-dark); background: var(--ldos-green-soft); border: 1px solid var(--ldos-green-line); }
        .ldos-status-title { margin: 0 0 4px !important; padding: 0 !important; color: var(--ldos-ink); font-size: 24px !important; line-height: 1.3 !important; font-weight: 650; }
        .ldos-status-desc { margin: 0; color: var(--ldos-muted); font-size: 15px; }
        .ldos-status-error { border-color: #ebc7c2; background: var(--ldos-danger-soft); }
        .ldos-status-busy { border-color: var(--ldos-blue-line); background: var(--ldos-blue-soft); }
        .ldos-status-warning { border-color: var(--ldos-amber-line); background: var(--ldos-amber-soft); }
        .st-key-ldos_status_actions { align-items: center; gap: 8px; margin-top: 8px; }
        .st-key-ldos_status_actions .stButton { width: auto; }
        .st-key-ldos_status_actions button { min-width: 124px; }
        .st-key-ldos_status_actions button[kind="secondary"] { border-color: transparent !important; background: transparent !important; box-shadow: none !important; color: var(--ldos-muted) !important; }
        .ldos-files-heading { margin: 12px 0 3px; color: var(--ldos-muted); font-size: 13.5px; font-weight: 600; }
        .ldos-candidate-grid { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); column-gap: 22px; }
        [data-testid="stFileUploaderDropzone"] { min-height: 52px; padding: 6px 12px; border-color: var(--ldos-line); border-radius: var(--ldos-radius-sm); background: var(--ldos-surface-soft); }
        [data-testid="stFileUploaderDropzone"] > div:not([data-testid]) > span { font-size: 0; line-height: 0; }
        [data-testid="stFileUploaderDropzone"] > div:not([data-testid]) > span::after { content: "松开即可添加"; font-size: 14px; line-height: 1.4; }
        [data-testid="stFileUploaderDropzone"] button[data-testid="stBaseButton-secondary"] [data-testid="stMarkdownContainer"] p { font-size: 0; line-height: 0; }
        [data-testid="stFileUploaderDropzone"] button[data-testid="stBaseButton-secondary"] [data-testid="stMarkdownContainer"] p::after { content: "选择文件"; font-size: 14px; line-height: 1.4; }
        [data-testid="stFileUploaderDropzoneInstructions"] { padding: 0; }
        [data-testid="stFileUploaderDropzoneInstructions"] span { font-size: 0; line-height: 0; white-space: normal; overflow: visible; text-overflow: clip; }
        [data-testid="stFileUploaderDropzoneInstructions"] span::after { content: "点击或将文件拖到这里（单个不超过 {material_limit_mb} MB）"; font-size: 12px; line-height: 1.4; white-space: normal; overflow-wrap: anywhere; color: var(--ldos-quiet); }
        [data-testid="stFileUploaderDropzoneInstructions"] small { display: none; }
        .ldos-plain-report { margin: 0.35rem 0 1.35rem; line-height: 1.6; }
        .st-key-ldos_selected_uploads [data-testid="stExpander"] { margin: 2px 0 5px; }
        .ldos-work-note { margin-top: 8px; padding: 8px 11px; border: 1px solid var(--ldos-line-soft); border-radius: var(--ldos-radius-sm); background: var(--ldos-surface-soft); color: var(--ldos-muted); font-size: 13px; }
        .ldos-stage-rail { display: flex; align-items: center; gap: 12px; margin: 12px 0 0; }
        .ldos-stage { flex: 1; color: var(--ldos-quiet); font-size: 12px; padding-top: 7px; border-top: 1px solid var(--ldos-line); }
        .ldos-stage.is-done, .ldos-stage.is-current { color: var(--ldos-ink); border-color: var(--ldos-green); }
        .ldos-stage.is-current { font-weight: 650; }
        [data-testid="stVerticalBlockBorderWrapper"] { background: var(--ldos-surface); border-color: var(--ldos-line) !important; border-radius: var(--ldos-radius); box-shadow: none; }
        [data-testid="stExpander"] { border-color: var(--ldos-line); border-radius: var(--ldos-radius-sm); background: var(--ldos-surface); }
        [data-testid="stAlert"] { border-radius: var(--ldos-radius-sm); }
        .stButton > button, .stDownloadButton > button {
            min-height: 42px;
            border-radius: var(--ldos-radius-sm);
            border-color: var(--ldos-line);
            color: var(--ldos-ink);
            background: var(--ldos-surface);
            font-weight: 600;
        }
        .stButton > button:hover, .stDownloadButton > button:hover { border-color: var(--ldos-green); color: var(--ldos-green); }
        .stButton > button[kind="primary"], .st-key-ldos-source-import button[kind="primary"] { background: var(--ldos-green); border-color: var(--ldos-green); color: #fff; box-shadow: none; }
        .stButton > button[kind="primary"]:hover, .st-key-ldos-source-import button[kind="primary"]:hover { background: var(--ldos-green-dark); border-color: var(--ldos-green-dark); color: #fff; }
        .stButton > button:disabled, .stDownloadButton > button:disabled,
        .stButton > button[kind="primary"]:disabled, .st-key-ldos-source-import button[kind="primary"]:disabled {
            border-color: var(--ldos-line) !important;
            background: #ecece7 !important;
            color: #9a9e98 !important;
            box-shadow: none !important;
            cursor: not-allowed;
            opacity: 1;
        }
        .stButton > button:focus-visible, .stDownloadButton > button:focus-visible, .ldos-feature-line a:focus-visible {
            outline: 3px solid rgba(31, 106, 53, .35); outline-offset: 2px;
        }
        .ldos-summary-grid { display: grid; grid-template-columns: repeat(5, minmax(0, 1fr)); gap: 8px; margin-bottom: 22px; }
        .ldos-summary-card { min-height: 104px; padding: 13px 14px; border: 1px solid var(--ldos-line); border-radius: var(--ldos-radius); background: var(--ldos-surface); }
        .ldos-summary-card strong { display: block; margin-bottom: 5px; font-size: 14px; }
        .ldos-summary-card p { margin: 2px 0; color: var(--ldos-muted); font-size: 12.5px; line-height: 1.5; overflow-wrap: anywhere; }
        .ldos-kv-list { margin: 0; }
        .ldos-kv-row { display: grid; grid-template-columns: 120px minmax(0, 1fr); gap: 18px; padding: 11px 2px; border-top: 1px solid var(--ldos-line-soft); }
        .ldos-kv-row:first-child { border-top: 0; }
        .ldos-kv-key { color: var(--ldos-muted); font-weight: 600; }
        .ldos-kv-val { min-width: 0; overflow-wrap: anywhere; }
        .ldos-kv-val .ldos-path { white-space: normal; }
        .ldos-panel-title { margin: 0 0 8px; color: var(--ldos-ink); font-size: 19px; font-weight: 650; }
        .ldos-settings-group { margin: 26px 0 10px; }
        .ldos-settings-group h2 { margin: 0 0 3px !important; padding: 0 !important; font-size: 17.5px !important; }
        .ldos-settings-group p { margin: 0 0 12px; color: var(--ldos-muted); }
        div[class*="st-key-ldos_feature_"] { margin-bottom: 10px; }
        div[class*="st-key-ldos_feature_"] [data-testid="stVerticalBlockBorderWrapper"] {
            border-color: var(--ldos-line) !important;
            border-radius: var(--ldos-radius);
            background: var(--ldos-surface);
        }
        div[class*="st-key-ldos_feature_enabled_"] [data-testid="stVerticalBlockBorderWrapper"] { border-color: var(--ldos-green-line) !important; }
        div[class*="st-key-ldos_feature_"] [data-testid="stVerticalBlockBorderWrapper"] > div { padding: 10px 18px; }
        div[class*="st-key-ldos_feature_"] [data-testid="stVerticalBlock"] { gap: 0 !important; }
        .ldos-feature-name { display: flex; align-items: center; gap: 9px; font-size: 15.5px; font-weight: 650; }
        .ldos-pill { display: inline-flex; padding: 2px 8px; border: 1px solid var(--ldos-line); border-radius: 999px; color: var(--ldos-muted); background: var(--ldos-surface-soft); font-size: 11.5px; font-weight: 600; }
        .ldos-pill.on { color: var(--ldos-green-dark); border: 1px solid var(--ldos-green-line); }
        .ldos-feature-desc { margin-top: 3px; color: var(--ldos-muted); font-size: 12.5px; }
        div[class*="st-key-ldos_package_actions_"] { justify-content: flex-end; gap: 1px; flex-wrap: nowrap; }
        div[class*="st-key-ldos_package_actions_"] .stButton,
        div[class*="st-key-ldos_package_actions_"] [data-testid="stPopover"] { width: auto; }
        div[class*="st-key-ldos_package_actions_"] button {
            min-height: 30px;
            padding: 4px 7px;
            border: 0 !important;
            background: transparent !important;
            color: var(--ldos-green) !important;
            box-shadow: none !important;
            font-size: 13px;
        }
        div[class*="st-key-ldos_package_actions_"] [data-testid="stPopover"] button { color: var(--ldos-danger) !important; }
        .st-key-ldos_package_install_toggle { margin-top: 2px; }
        .st-key-ldos_package_install_toggle .stButton { width: auto; }
        .st-key-ldos_package_install_toggle button { min-height: 36px; }
        .ldos-safety-note { margin-top: 9px; padding: 8px 11px; border: 1px solid var(--ldos-line-soft); border-radius: var(--ldos-radius-sm); background: var(--ldos-surface-soft); color: var(--ldos-muted); font-size: 12.5px; }
        .st-key-ldos_package_upload_panel { margin-top: 10px; }
        .ldos-result-banner { margin-bottom: 22px; padding: 20px 24px; border: 1px solid var(--ldos-green-line); border-radius: var(--ldos-radius); background: var(--ldos-surface); box-shadow: var(--ldos-shadow); }
        .ldos-result-banner h2 { margin: 0 0 4px; font-size: 22px; font-weight: 650; }
        .ldos-result-banner p { margin: 0; color: var(--ldos-muted); }
        .section-title { display: flex; align-items: baseline; gap: 10px; margin: 22px 0 10px; color: var(--ldos-ink); font-size: 17px; font-weight: 650; }
        .section-title small { color: var(--ldos-quiet); font-size: 12.5px; font-weight: 500; }
        .ldos-file-row { display: flex; justify-content: space-between; gap: 14px; padding: 10px 2px; border-top: 1px solid var(--ldos-line-soft); }
        .ldos-file-row:first-child { border-top: 0; }
        .ldos-file-row strong { overflow-wrap: anywhere; }
        .ldos-file-row span { color: var(--ldos-quiet); font-size: 12.5px; }
        .ldos-compare-grid { display: grid; grid-template-columns: minmax(0, 1fr) 28px minmax(0, 1fr); align-items: stretch; gap: 9px; margin: 10px 0 7px; }
        .ldos-compare-arrow { display: grid; place-items: center; color: var(--ldos-quiet); font-size: 18px; }
        .ldos-compare-card { padding: 8px 11px; border: 1px solid var(--ldos-line); border-radius: var(--ldos-radius-sm); background: var(--ldos-surface-soft); }
        .ldos-compare-card.after { border-color: var(--ldos-green-line); background: #fbfefb; }
        .ldos-compare-card span { display: block; color: var(--ldos-quiet); font-size: 12px; }
        .ldos-compare-card strong { display: block; margin: 1px 0; font-size: 19px; line-height: 1.3; }
        .ldos-compare-card small { color: var(--ldos-muted); font-size: 12px; }
        .ldos-inclusion-note { margin: 0 0 7px; padding: 7px 10px; border: 1px solid var(--ldos-line-soft); border-radius: var(--ldos-radius-sm); color: var(--ldos-muted); background: var(--ldos-surface-soft); font-size: 12.5px; }
        .ldos-tech-grid { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 14px; margin-bottom: 18px; }
        .ldos-tech-card { min-height: 148px; padding: 18px 20px; border: 1px solid var(--ldos-line); border-radius: var(--ldos-radius); background: var(--ldos-surface); }
        .ldos-tech-card strong { display: block; margin-bottom: 7px; font-size: 15.5px; }
        .ldos-tech-card p { margin: 4px 0; color: var(--ldos-muted); font-size: 13px; overflow-wrap: anywhere; }
        .st-key-ldos_footer { margin-top: auto; padding-top: 28px; }
        .st-key-ldos_footer [data-testid="stExpander"] { border-width: 1px 0 0; border-radius: 0; background: transparent; }
        .ldos-footer-line { display: flex; justify-content: space-between; gap: 18px; padding: 8px 2px 16px; color: var(--ldos-quiet); font-size: 12.5px; }
        .ldos-signature { position: fixed; right: 22px; bottom: 8px; color: #6b705f; opacity: .55; font-size: 10px; z-index: 10; pointer-events: none; }
        @media (max-width: 900px) {
            .ldos-summary-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); }
            .ldos-tech-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); }
        }
        @media (max-width: 700px) {
            .block-container { padding-left: 14px; padding-right: 14px; }
            .st-key-ldos_brandbar { margin-left: -14px; margin-right: -14px; padding: 0 14px; }
            .ldos-brand-logo { width: 132px; }
            .ldos-brand-logo img { transform: scale(.84); transform-origin: left center; }
            .st-key-ldos_nav { justify-content: flex-start; overflow-x: auto; flex-wrap: nowrap; margin: 2px 0 24px; min-height: 42px; }
            .st-key-ldos_nav button { white-space: nowrap; }
            .ldos-nav-links { justify-content: flex-start; white-space: nowrap; }
            .ldos-summary-grid, .ldos-tech-grid, .ldos-candidate-grid { grid-template-columns: 1fr; }
            .ldos-compare-grid { grid-template-columns: 1fr; }
            .ldos-compare-arrow { transform: rotate(90deg); min-height: 18px; }
            .ldos-kv-row { grid-template-columns: 1fr; gap: 2px; }
            div[class*="st-key-ldos_folder_"] > div { grid-template-columns: 1fr; }
            .ldos-footer-line { flex-direction: column; }
        }
        @media (prefers-reduced-motion: reduce) {
            *, *::before, *::after { scroll-behavior: auto !important; transition: none !important; animation: none !important; }
        }
        </style>
        """.replace("{material_limit_mb}", str(MAX_MATERIAL_BYTES // (1024 * 1024))),
        unsafe_allow_html=True,
    )


def _go_to_page(st, target: str) -> None:
    st.query_params["page"] = target
    st.rerun()


def _navigation(st, current: str) -> str:

    with st.container(key="ldos_brandbar"):
        st.markdown(
            f'<div class="ldos-brand"><span class="ldos-brand-logo">'
            f'<img src="{_logo_data_uri()}" alt="AI 数据工具箱"></span></div>',
            unsafe_allow_html=True,
        )
    with st.container(key="ldos_nav", horizontal=True, horizontal_alignment="right"):
        links = []
        for page_id, label, _description in PAGE_DEFINITIONS:
            classes = "ldos-nav-link"
            if page_id == "maintenance":
                classes += " ldos-nav-link--technical"
            current_attr = ' aria-current="page"' if page_id == current else ""
            links.append(
                f'<a class="{classes}" href="?page={page_id}" target="_self"{current_attr}>{html.escape(label)}</a>'
            )
        st.markdown(
            '<span class="ldos-sr-only">主导航</span><nav class="ldos-nav-links" aria-label="主导航">'
            + "".join(links)
            + "</nav>",
            unsafe_allow_html=True,
        )
    return current


def _friendly_run_state(value: Any) -> str:
    state = str(value).upper()
    if state == "PREPARING":
        return "正在检查"
    if state in {"EXECUTING", "VALIDATING", "COMMITTING", "RECOVERING"}:
        return "处理中"
    if state == "AWAITING_COMMIT":
        return "等待你确认"
    if state in {"FAILED", "RECOVERY_REQUIRED", "IDENTITY_UNCONFIRMED"}:
        return "需要处理"
    if state == "SUCCEEDED":
        return "已经完成"
    return "准备文件"


def _page_heading(st, title: str, subtitle: str, *, technical: bool = False) -> None:
    if technical:
        st.markdown(
            '<div class="ldos-tech-banner">技术维护区 · 供安装与维护人员使用，日常办公无需进入这里。</div>',
            unsafe_allow_html=True,
        )
    st.markdown(
        f'<div class="ldos-page-heading" aria-label="{html.escape(title)}">'
        f'<p class="ldos-page-subtitle">{html.escape(subtitle)}</p></div>',
        unsafe_allow_html=True,
    )


def _section_heading(st, number: str, title: str, note: str = "") -> None:
    note_html = f'<span class="ldos-section-note">{html.escape(note)}</span>' if note else ""
    st.markdown(
        f'<div class="ldos-section-heading"><span class="ldos-section-heading-main">'
        f'<span class="ldos-step">{html.escape(number)}</span><strong>{html.escape(title)}</strong>'
        f'</span>{note_html}</div>',
        unsafe_allow_html=True,
    )


def _context(st, view) -> None:
    if view.active_manifest is None:
        function_name = "尚未启用功能"
    else:
        function_name = view.active_manifest.display_name
        if view.active_manifest.lifecycle_mode == "generate_once" and not function_name.endswith("导出"):
            function_name = f"{function_name} 导出"
    version_html = (f'<span>版本 {html.escape(view.active_manifest.package_version)}</span>'
                    if view.active_manifest is not None else "")
    st.markdown(
        f'<div class="ldos-feature-line">当前功能：<strong>{html.escape(function_name)}</strong>'
        f'{version_html}<a href="?page=settings">更换功能 ›</a></div>',
        unsafe_allow_html=True,
    )


def _render_first_use(st, config: AppConfig, view) -> None:
    package_ready = view.active_manifest is not None
    service_ready = bool(config.provider and config.model and config.credential_reference)
    remaining = int(not package_ready) + int(not service_ready)
    count_label = "一步" if remaining == 1 else "两步"
    with st.container(border=True):
        st.markdown('<div class="ldos-hero-kicker">开始之前</div>', unsafe_allow_html=True)
        st.markdown(f'<h2 class="ldos-hero-title">还差{count_label}，就能开始工作</h2>', unsafe_allow_html=True)
        primary, _space = st.columns((1, 5))
        if primary.button("去完成准备", type="primary", use_container_width=True):
            _go_to_page(st, "settings")
    with st.container(border=True):
        st.markdown("### 开始之前的准备")
        package_status = "已安装并启用" if package_ready else "未安装"
        provider_status = "已设置" if service_ready else "未设置"
        st.markdown(
            f'<div class="ldos-checklist-row"><span class="ldos-checklist-copy"><strong>安装并启用一个功能</strong>'
            f'<span>功能决定需要哪些材料、怎样处理以及输出什么。</span></span>'
            f'<span class="{("ldos-status-ok" if package_ready else "ldos-status-warn")}">{package_status}</span></div>'
            f'<div class="ldos-checklist-row"><span class="ldos-checklist-copy"><strong>设置智能服务</strong>'
            f'<span>密钥只保存在这台电脑的系统凭据管理器里，应用不显示密钥。</span></span>'
            f'<span class="{("ldos-status-ok" if service_ready else "ldos-status-warn")}">{provider_status}</span></div>',
            unsafe_allow_html=True,
        )


def _render_stage_rail(st, run_state: Any) -> None:
    state = str(run_state).upper()
    current = 0
    if state == "EXECUTING":
        current = 1
    elif state in {"VALIDATING", "AWAITING_COMMIT"}:
        current = 2
    elif state in {"COMMITTING", "SUCCEEDED"}:
        current = 3
    labels = ("准备文件", "处理", "确认结果", "完成")
    stages = "".join(
        f'<span class="ldos-stage {("is-current" if index == current else "is-done" if index < current else "")}">{label}</span>'
        for index, label in enumerate(labels)
    )
    st.markdown(f'<div class="ldos-stage-rail">{stages}</div>', unsafe_allow_html=True)


def _libreoffice_status() -> tuple[bool, str]:
    from local_doc_output.workbook_materialization import (
        WorkbookMaterializationError,
        discover_libreoffice_executable,
    )

    try:
        executable = discover_libreoffice_executable()
    except WorkbookMaterializationError:
        return False, "未安装；仍可正常处理 .xlsx 文件"
    return False, f"已找到程序文件（{executable.parent}），还需要完成启动和实际转换检查"


def _service_name(value: str) -> str:
    return {
        "": "尚未设置",
        "fixed-response": "本机固定响应（测试）",
        "openai-compatible": "在线智能服务",
    }.get(value, value or "尚未设置")


def _render_settings_status(st, config: AppConfig, view) -> None:
    package = html.escape(view.active_manifest.display_name if view.active_manifest else "尚未启用")
    package_count = len(view.installed_packages)
    service = html.escape(_service_name(config.provider))
    model = html.escape(config.model or "尚未设置")
    service_status = "✓ 已配置" if view.service_readiness.ready else '<strong style="color:#b42318">❌ 需要设置</strong>'
    output_path = html.escape(str(config.data_path))
    libreoffice_detail = _dependency_status_text(config, "libreoffice")
    pdftoppm_detail = _dependency_status_text(config, "pdftoppm")
    st.markdown(
        '<div class="ldos-kv-list">'
        f'<div class="ldos-kv-row"><span class="ldos-kv-key">功能</span><span class="ldos-kv-val">已安装 {package_count} 个 · 当前启用：<strong>{package}</strong></span></div>'
        f'<div class="ldos-kv-row"><span class="ldos-kv-key">智能服务</span><span class="ldos-kv-val">{service_status} · {service} · {model}</span></div>'
        f'<div class="ldos-kv-row"><span class="ldos-kv-key">保存位置</span><span class="ldos-kv-val">✓ 已设置 · <span class="ldos-path">{output_path}</span></span></div>'
        f'<div class="ldos-kv-row"><span class="ldos-kv-key">应用</span><span class="ldos-kv-val">版本 {APP_VERSION} · <span class="ldos-path">{html.escape(str(config.bundle_path))}</span></span></div>'
        f'<div class="ldos-kv-row"><span class="ldos-kv-key">必需转换工具</span><span class="ldos-kv-val">LibreOffice {html.escape(libreoffice_detail)}；PDF 图片工具 {html.escape(pdftoppm_detail)}</span></div>'
        '</div>',
        unsafe_allow_html=True,
    )


def _runtime_context_locked(config: AppConfig):
    """Prepare an immutable page view; no conversion or model invocation."""
    from local_doc_output.phase_b.packages import PhaseBPackageManager
    from local_doc_output.phase_b.runtime import PhaseBKernel
    from local_doc_output.phase_b.ui_model import build_app_view
    manager = PhaseBPackageManager(config.data_path)
    manager.resume_pending_lifecycle()
    active = manager.ensure_default_active()
    try:
        services, authorization, readiness = runtime_configuration(config, active)
        has_active = active is not None
    finally:
        if active is not None:
            active.release_runtime_claim()
    settlement_error = None
    if has_active:
        from local_doc_output.phase_b.errors import PhaseBError, operational_diagnostic
        try:
            PhaseBKernel(manager).resume_pending_settlement()
        except (OSError, PhaseBError) as exc:
            # An expected filesystem/recovery failure must not destroy the page.
            # The existing active authority is retained; no new run is allowed.
            settlement_error = operational_diagnostic(exc, component="transaction", stage="SETTLING")
    view = build_app_view(manager, readiness)
    if settlement_error is not None:
        from dataclasses import replace
        from local_doc_output.phase_b.ui_model import ActionAvailability
        actions = dict(view.actions)
        for name in ("run", "retry", "preflight", "commit_candidate", "discard_candidate", "close_failed_run"):
            actions[name] = ActionAvailability(False, "上次操作仍需恢复确认")
        actions["resume_settlement"] = ActionAvailability(view.run_id is not None, "当前没有处理记录")
        _persist_action_failure(view, settlement_error, "resume")
        view = replace(view, actions=actions, settlement_error=settlement_error)
    if has_active:
        bind_view_run_performance(config, view)
    return manager, view, services, authorization


def _settlement_support_value(record):
    """Project the existing run observation into bounded, non-payload support data."""
    from local_doc_output.phase_b.errors import _safe_chain_rows, safe_diagnostic_text
    if type(record) is not dict or not _valid_report_run_id(record.get("run_id")):
        return None
    observed = record.get("settlement_operation")
    if type(observed) is not dict:
        return None
    operations = {"confirm", "discard", "close_failed", "recover", "resume", "work_action"}
    dispositions = {"COMMITTED", "DISCARDED", "FAILED_CLOSED", "RECOVERED"}
    steps = {"decision_record", "settlement_record", "history_record", "transaction_cleanup",
             "candidate_cleanup", "report_copy", "final_record", "active_claim_release", "resume_validation"}
    value = {"run_id": record["run_id"]}
    for field in ("operation", "disposition"):
        allowed = operations if field == "operation" else dispositions
        if type(observed.get(field)) is str and observed[field] in allowed:
            value[field] = observed[field]
    for field in ("observed_at", "last_successful_step", "file_name", "file_role"):
        text = safe_diagnostic_text(observed.get(field), limit=200)
        if text is not None:
            value[field] = text
    for field in ("formal_identity_confirmed", "formal_result_changed", "active_claim_retained", "settlement_preserves_current"):
        if type(observed.get(field)) is bool:
            value[field] = observed[field]
    for field in ("provider_call_budget", "provider_calls_used"):
        if type(observed.get(field)) is int and 0 <= observed[field] <= 2**63 - 1:
            value[field] = observed[field]
    pending = observed.get("pending_steps", [])
    value["pending_steps"] = [step for step in pending[:16] if type(step) is str and step in steps] if type(pending) is list else []
    identity = observed.get("formal_identity")
    digest = identity.get("identity_sha256") if type(identity) is dict else observed.get("formal_identity_sha256")
    if type(digest) is str and re.fullmatch(r"[a-f0-9]{64}", digest):
        value["formal_identity_sha256"] = digest
    for field in ("operation_diagnostic", "previous_failure"):
        detail = observed.get(field)
        if type(detail) is not dict:
            continue
        context = detail if field == "previous_failure" else {}
        if field == "previous_failure":
            detail = detail.get("operation_diagnostic", {})
        if type(detail) is dict:
            value[field] = {"component": "transaction", "stage": "SETTLING",
                            "exception_chain": _safe_chain_rows(detail.get("exception_chain", []))}
            for context_field in ("observed_at", "file_name", "file_role"):
                text = safe_diagnostic_text(context.get(context_field), limit=200)
                if text is not None:
                    value[field][context_field] = text
    return value


def _persist_action_failure(view, diagnostic, operation):
    """Keep post-generation action failures next to this run's original evidence."""
    from datetime import datetime, timezone
    from local_doc_output.phase_b.errors import PhaseBError
    from local_doc_output.phase_b.workspaces import atomic_write_json
    if view is None or view.workspace_path is None:
        return
    try:
        record = _workspace_json(view, view.workspace_path / ".ldos" / "active_run.json")
        if type(record) is not dict or not _valid_report_run_id(record.get("run_id")):
            return
        identity_error = any(row.get("code") in {
            "FORMAL_IDENTITY_UNCONFIRMED", "FORMAL_IDENTITY_CHANGED", "INVALID_SETTLEMENT_CHECKPOINT"
        } for row in diagnostic.get("exception_chain", []) if type(row) is dict)
        confirmed = (record.get("formal_identity_confirmed") is True
                     and not identity_error and operation != "resume")
        identity = record.get("settlement_formal_identity") or record.get("formal_identity_after")
        observed = {
            "operation": operation, "observed_at": datetime.now(timezone.utc).isoformat(),
            "disposition": record.get("settlement_disposition"),
            "last_successful_step": record.get("settlement_checkpoint") or record.get("state"),
            "formal_identity_confirmed": confirmed,
            "formal_identity": identity,  # Last recorded identity; confirmation flag is separate.
            "active_claim_retained": True,
            "pending_steps": record.get("settlement_pending_steps") or ["resume_validation"],
            "provider_call_budget": record.get("provider_call_budget"),
            "provider_calls_used": record.get("provider_calls_used"),
            "operation_diagnostic": diagnostic,
        }
        if confirmed and type(identity) is dict:
            observed["formal_result_changed"] = identity != record.get("formal_identity_before")
        value = _settlement_support_value({"run_id": record["run_id"], "settlement_operation": observed})
        atomic_write_json(view.workspace_path / "runs" / record["run_id"] / "diagnostics" /
                          "operation_failure.json", value, root=view.workspace_path)
    except (OSError, ValueError, PhaseBError):
        pass  # Do not replace the original failure; it remains visible on the page.


def _render_settlement_notice(st, manager, view, config: AppConfig | None = None):
    """Read-only pages remain available while a durable action needs housekeeping."""
    disposition = getattr(view, "settlement_disposition", None)
    error = getattr(view, "settlement_error", None)
    if not disposition and error is None:
        return
    observation = getattr(view, "settlement_operation", None) or {}
    confirmed = error is None and observation.get("formal_identity_confirmed") is True
    if observation.get("settlement_preserves_current") is True:
        st.warning("已记下你的操作，收尾步骤还没完成；当前已保存的正式文件没有被改动。")
    elif disposition == "COMMITTED" and confirmed:
        st.warning("结果已保存。")
    elif disposition == "DISCARDED" and confirmed:
        st.warning("本次结果已放弃。")
    else:
        st.warning("上次操作尚未完成。")
    diagnostic = error or observation.get("operation_diagnostic") or {}
    locked = any(row.get("winerror") in {32, 33}
                 for row in diagnostic.get("exception_chain", []) if isinstance(row, dict))
    if locked:
        st.caption("请关闭占用文件的 Excel，然后重试。")
    elif error is not None:
        from local_doc_output.phase_b.errors import user_failure_message
        st.caption(user_failure_message(error))
    else:
        st.caption("请确认保存位置的文件夹可以正常写入，然后重试。")
    available = view.actions.get("resume_settlement")
    if st.button("重试", key="resume-settlement-work",
                 disabled=available is None or not available.enabled):
        from local_doc_output.phase_b.runtime import PhaseBKernel
        try:
            PhaseBKernel(manager).resume_pending_settlement()
            if config is not None and disposition == "COMMITTED":
                _run_archive_output_copy(st, config, view)
        except Exception as exc:
            _queue_work_error(st, exc, view=view, operation="resume")
        st.rerun()


def _beijing_filename_timestamp() -> str:
    return datetime.now(timezone(timedelta(hours=8))).strftime("%Y%m%d-%H%M%S")


def _diagnostic_records_zip_bytes(entries: list[tuple[str, bytes]]) -> bytes:
    import io
    import zipfile

    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, mode="w", compression=zipfile.ZIP_DEFLATED) as archive:
        seen: set[str] = set()
        for name, data in entries:
            entry_name = name
            if entry_name in seen:
                stem, suffix = os.path.splitext(name)
                counter = 2
                while f"{stem}_{counter}{suffix}" in seen:
                    counter += 1
                entry_name = f"{stem}_{counter}{suffix}"
            seen.add(entry_name)
            archive.writestr(entry_name, data)
    return buffer.getvalue()


def _render_diagnostic_batch_selector(
    st,
    *,
    prefix: str,
    items: list[dict[str, Any]],
    caption: str,
    download_key: str,
) -> None:
    """Render select-all + per-row checkboxes, zip download, and optional single preview."""
    st.caption(caption)
    state = getattr(st, "session_state", None)
    has_state = isinstance(state, Mapping) or (
        state is not None and hasattr(state, "__getitem__") and hasattr(state, "__setitem__")
    )
    all_key = f"{prefix}-select-all"
    seen_item_keys: dict[str, int] = {}
    item_keys: list[str] = []
    for item in items:
        raw_key = str(item["key"])
        count = seen_item_keys.get(raw_key, 0) + 1
        seen_item_keys[raw_key] = count
        unique_key = raw_key if count == 1 else f"{raw_key}-{count}"
        item_keys.append(f"{prefix}-item-{unique_key}")

    if has_state:
        for item_key in item_keys:
            if item_key not in state:
                state[item_key] = False
        state[all_key] = bool(item_keys) and all(bool(state.get(item_key, False)) for item_key in item_keys)

        def _on_select_all_change() -> None:
            checked = bool(state.get(all_key, False))
            for key_name in item_keys:
                state[key_name] = checked

        def _on_item_change() -> None:
            state[all_key] = bool(item_keys) and all(bool(state.get(key_name, False)) for key_name in item_keys)

        st.checkbox("全选", key=all_key, on_change=_on_select_all_change)
        selected_indices: list[int] = []
        for index, (item, item_key) in enumerate(zip(items, item_keys)):
            if bool(st.checkbox(item["label"], key=item_key, on_change=_on_item_change)):
                selected_indices.append(index)
    else:
        select_all = bool(st.checkbox("全选", value=False, key=all_key))
        selected_indices = []
        for index, (item, item_key) in enumerate(zip(items, item_keys)):
            if bool(st.checkbox(item["label"], value=select_all, key=item_key)):
                selected_indices.append(index)

    selected_count = len(selected_indices)
    zip_data = (
        _diagnostic_records_zip_bytes(
            [(items[index]["file_name"], items[index]["data"]()) for index in selected_indices]
        )
        if selected_indices
        else b""
    )
    st.download_button(
        f"下载选中的记录（{selected_count} 条）",
        data=zip_data,
        file_name=f"LDOS_处理记录_{_beijing_filename_timestamp()}.zip",
        mime="application/zip",
        disabled=selected_count == 0,
        key=download_key,
    )

    preview_key = f"{prefix}-preview"
    preview_options: list[int | None] = [None, *range(len(items))]
    if has_state and preview_key in state and state[preview_key] not in preview_options:
        state[preview_key] = None
    chosen = st.selectbox(
        "查看单条记录内容（可选）",
        preview_options,
        key=preview_key,
        format_func=lambda index: "不查看" if index is None else items[index]["label"],
    )
    if chosen is not None and 0 <= chosen < len(items):
        st.code(items[chosen]["data"]().decode("utf-8"), language="json")


def _render_settlement_diagnostics(st, manager):
    """Display the same persisted action evidence on active and settled runs."""
    from local_doc_output.phase_b.workspaces import read_stable_json, ensure_contained
    from local_doc_output.phase_b.errors import PhaseBError
    records = []

    def latest_detail(record):
        detail = _settlement_support_value(record)
        run_id = record.get("run_id")
        if not _valid_report_run_id(run_id):
            return detail
        path = layout.run_root(run_id) / "diagnostics" / "operation_failure.json"
        try:
            if path.exists():
                ensure_contained(layout.root, path, must_exist=True)
                action = read_stable_json(path, root=layout.root)
                # Sanitize the projection again on read; do not trust disk prose.
                projected = _settlement_support_value({"run_id": run_id, "settlement_operation": action})
                if projected is not None and (detail is None or
                        projected.get("observed_at", "") > detail.get("observed_at", "")):
                    detail = projected
        except (OSError, ValueError, PhaseBError):
            pass
        return detail

    active = manager.active()
    try:
        if active is None:
            return
        layout = active.workspace
        current = None
        if layout.active_run_record.exists():
            current = read_stable_json(layout.active_run_record, root=layout.root)
        if current is not None:
            detail = latest_detail(current)
            if detail is not None:
                detail["active_claim_present_now"] = True
                records.append(detail)
        for directory in sorted(layout.runs.iterdir(), key=lambda path: path.name):
            if directory.is_symlink() or not directory.is_dir():
                continue
            path = directory / "run.json"
            if not path.exists():
                continue
            try:
                ensure_contained(layout.root, path, must_exist=True)
                record = read_stable_json(path, root=layout.root)
                if current is not None and record.get("run_id") == current.get("run_id"):
                    continue
                detail = latest_detail(record)
                if detail is not None:
                    detail["active_claim_present_now"] = False
                    records.append(detail)
            except (OSError, ValueError, PhaseBError):
                continue
    except (OSError, ValueError, PhaseBError):
        st.warning("部分保存或放弃的处理记录暂时无法读取，这不代表刚才的操作已经成功。")
    finally:
        if active is not None:
            active.release_runtime_claim()
    if not records:
        return
    records.sort(key=lambda row: row.get("observed_at", ""), reverse=True)
    operation_labels = {
        "confirm": "保存",
        "discard": "放弃",
        "close_failed": "关闭失败记录",
        "recover": "恢复",
        "resume": "继续收尾",
        "work_action": "操作",
    }
    from local_doc_output_app.backup_reports import _unique_labels
    option_labels = _unique_labels(
        range(len(records)),
        lambda index: (
            f"{_beijing_time_text(records[index].get('observed_at'))} · "
            f"{operation_labels.get(records[index].get('operation', ''), records[index].get('operation', '操作记录'))}"
        ),
    )
    with st.expander("保存、放弃与恢复的处理记录（供维护人员排查）", expanded=False):
        items = [
            {
                "key": records[index]["run_id"],
                "label": option_labels[index],
                "file_name": "LDOS_SETTLEMENT_" + records[index]["run_id"] + ".json",
                "data": (
                    lambda rec=records[index]: (
                        json.dumps(rec, ensure_ascii=False, indent=2) + "\n"
                    ).encode("utf-8")
                ),
            }
            for index in range(len(records))
        ]
        _render_diagnostic_batch_selector(
            st,
            prefix="settlement-diagnostic",
            items=items,
            caption="勾选要导出的记录即可一次打包下载。记录了保存或放弃动作、已完成到哪一步、待处理步骤和系统错误号，不含业务文件内容和智能服务回答，可发给维护人员排查。",
            download_key="download-settlement-diagnostic",
        )


def _maintenance_snapshot_locked(manager) -> MaintenanceSnapshot:
    """Acquire at most one display claim and release it exactly once.

    All values needed by rendering, JSON serialization and recovery-button
    preparation are copied before the explicit ``finally`` release.
    """

    active = manager.active()
    try:
        if active is None:
            return MaintenanceSnapshot(None, "IDLE", str(manager.reports_root))
        from local_doc_output.phase_b.runtime import RunState
        from local_doc_output.phase_b.workspaces import read_stable_json

        record_path = active.workspace.active_run_record
        if record_path.exists() or record_path.is_symlink():
            record = read_stable_json(record_path, root=active.workspace.root)
            run_state = RunState(record["state"]).value
        else:
            run_state = RunState.IDLE.value
        package = MaintenancePackageSnapshot(
            package_id=active.installed.package_id,
            package_version=active.installed.package_version,
            package_identity=active.installed.package_identity,
            manifest_identity=active.installed.manifest_identity,
            workspace_id=active.installed.workspace_id,
            reports_path=str(active.workspace.runs),
            history_path=str(active.workspace.history),
        )
        return MaintenanceSnapshot(package, run_state, str(manager.reports_root))
    finally:
        if active is not None:
            active.release_runtime_claim()


def _maintenance_context_locked(config: AppConfig):
    from local_doc_output.phase_b.packages import PhaseBPackageManager
    manager = PhaseBPackageManager(config.data_path)
    manager.resume_pending_lifecycle()
    active = manager.ensure_default_active()
    if active is not None:
        active.release_runtime_claim()
    return manager, _maintenance_snapshot_locked(manager)


def _snapshot_volume(snapshots: tuple[Any, ...]) -> tuple[int, int]:
    total = 0
    for value in snapshots:
        for name in ("size_bytes", "source_size_bytes", "byte_length"):
            candidate = getattr(value, name, None)
            if type(candidate) is int and candidate >= 0:
                total += candidate
                break
    return total, len(snapshots)


def _function_id(view) -> str | None:
    if view.active_manifest is None:
        return None
    values = tuple(view.active_manifest.provided_business_capabilities)
    return values[0] if values else view.active_manifest.package_id


def _clock_text(seconds: float) -> str:
    value = max(0, int(seconds))
    return f"{value // 60:02d}:{value % 60:02d}"


def _minute_range(lower_seconds: float, upper_seconds: float) -> str:
    lower = max(1, int((lower_seconds + 59) // 60))
    upper = max(lower, int((upper_seconds + 59) // 60))
    return f"{lower} 分钟" if lower == upper else f"{lower}–{upper} 分钟"


def _render_candidate_elapsed(st, config: AppConfig, view) -> None:
    from local_doc_output_app.activity import RUN_PERFORMANCE_FILENAME, _safe_json, completed_candidate_observation
    workspace = getattr(view, "workspace_path", None)
    if not isinstance(workspace, Path) or not _valid_report_run_id(view.run_id):
        return
    root = workspace / "runs" / view.run_id
    timing = _safe_json(root / "diagnostics" / RUN_PERFORMANCE_FILENAME)
    if timing and timing.get("run_id") == view.run_id and timing.get("candidate_ready_at"):
        elapsed = durable_elapsed_seconds(timing)
    else:
        record = _safe_json(root / "run.json")
        if not record or record.get("run_id") != view.run_id:
            return
        observed = completed_candidate_observation(config.control_path, record)
        if observed is None:
            return
        elapsed = observed["elapsed_ms"] / 1000
    st.caption(f"本次执行耗时 {_clock_text(elapsed)}（从点击执行到结果生成；不含等待确认时间）")


def _render_eta(st, config: AppConfig, view, *, run_state: Any | None = None) -> None:
    active_states = {"PREPARING", "EXECUTING", "VALIDATING", "AWAITING_COMMIT", "COMMITTING", "RECOVERING"}
    effective_state = view.run_state if run_state is None else run_state
    running = str(effective_state).upper() in active_states
    performance = current_run_performance(config.data_path / "workspaces") if running else None
    elapsed = None
    package_id = view.active_package_id
    function_id = _function_id(view)
    bucket = None
    stage = "run"
    app_version = APP_VERSION
    runtime_version = RUNTIME_VERSION
    preflight_complete = False
    if performance is not None:
        package_id = str(performance["package_id"])
        function_id = str(performance["function_id"])
        bucket = str(performance["data_bucket"])
        stage = str(performance["stage"])
        app_version = str(performance["app_version"])
        runtime_version = str(performance["runtime_version"])
        preflight_complete = performance.get("preflight_complete") is True
        elapsed = durable_elapsed_seconds(performance)
    else:
        snapshots = st.session_state.get("phase_b_preflight_snapshots")
        if not isinstance(snapshots, tuple) or not snapshots:
            snapshots = st.session_state.get("phase_b_last_snapshots") if running else None
        if isinstance(snapshots, tuple) and snapshots:
            total, count = _snapshot_volume(snapshots)
            bucket = data_volume_bucket(total, count)
            preflight_complete = True
        pending = read_pending_performance(config.control_path)
        if pending is not None and pending.get("package_id") == package_id:
            function_id = str(pending["function_id"])
            bucket = str(pending["data_bucket"])
            stage = str(pending["stage"])
            app_version = str(pending["app_version"])
            runtime_version = str(pending["runtime_version"])
            preflight_complete = True
    if not preflight_complete:
        return
    events = collect_activity(config.control_path, config.data_path / "workspaces")
    estimate = estimate_operation(
        events,
        category="run",
        package_id=package_id,
        function_id=function_id,
        data_bucket=bucket,
        stage=stage,
        app_version=app_version,
        runtime_version=runtime_version,
        preflight_complete=preflight_complete,
        elapsed_seconds=elapsed,
    )
    if not estimate.reliable:
        if elapsed is not None:
            st.caption(f"已用时 {_clock_text(elapsed)}")
    elif elapsed is not None:
        if estimate.overrun:
            st.caption(f"已用时 {_clock_text(elapsed)} · 已超过原预计用时，仍在处理中")
        else:
            st.caption(
                f"已用时 {_clock_text(elapsed)} · 预计剩余 "
                f"{_minute_range(estimate.remaining_lower_seconds, estimate.remaining_upper_seconds)}"
            )
    else:
        st.caption(f"预计 {_minute_range(estimate.lower_seconds, estimate.upper_seconds)}")




def _material_deficits(batch: IncomingBatch) -> tuple[tuple[str, int, int], ...]:
    return tuple(
        (
            item.display_name,
            item.missing,
            item.excess,
        )
        for item in batch.materials
        if item.missing or item.excess
    )


def _material_failure_copy(batch: IncomingBatch) -> tuple[str, str]:
    deficits = _material_deficits(batch)
    missing = [(label, count) for label, count, _excess in deficits if count]
    excess = [(label, count) for label, _missing, count in deficits if count]
    if len(missing) == 1 and not excess:
        label, count = missing[0]
        title = f"还差 {count} 份{label}"
    elif missing and not excess:
        title = f"还差 {sum(count for _label, count in missing)} 份文件"
    else:
        title = "文件数量需要调整"
    details = [f"{label}还需 {count} 份" for label, count in missing]
    details.extend(f"{label}多出 {count} 份" for label, count in excess)
    detail = "；".join(details) or "请按页面标注检查文件数量"
    return title, f"{detail}。请正确调整输入文件夹中的文件，再点击“点我干活”。"


def _render_incoming_files(st, batch: IncomingBatch) -> None:
    by_material: dict[str, list[IncomingFile]] = {}
    for item in batch.files:
        by_material.setdefault(item.material_id, []).append(item)
    rows: list[str] = []
    for material in batch.materials:
        label = material.display_name
        names = by_material.get(material.material_id, [])
        if names:
            detail = "、".join(item.source_name for item in names)
            status = f"{len(names)} 份"
        elif material.minimum == 0:
            detail = "没有放"
            status = "可选"
        else:
            detail = "尚未放入文件"
            status = f"还需 {material.missing} 份"
        rows.append(
            f'<div class="ldos-file-row"><strong>{html.escape(label)}</strong>'
            f'<span title="{html.escape(detail)}">{html.escape(detail)} · {html.escape(status)}</span></div>'
        )
    st.markdown("".join(rows), unsafe_allow_html=True)


def _workspace_json(view, path: Path) -> Mapping[str, Any] | None:
    from local_doc_output.phase_b.errors import RunContractError, WorkspaceContractError
    from local_doc_output.phase_b.workspaces import read_stable_json

    root = view.workspace_path
    if root is None or not path.exists() or path.is_symlink():
        return None
    try:
        value = read_stable_json(path, root=root)
    except (OSError, UnicodeError, ValueError, TypeError, RunContractError, WorkspaceContractError):
        return None
    return value if type(value) is dict else None


def _cumulative_state_comparison(view) -> tuple[int, int, int, int] | None:
    manifest = view.active_manifest
    root = view.workspace_path
    if (
        manifest is None
        or manifest.lifecycle_mode != "cumulative_update"
        or root is None
        or not view.run_id
    ):
        return None
    current = _workspace_json(view, root / "state" / "current" / "current_state.json")
    candidate = _workspace_json(view, root / "runs" / view.run_id / "candidate" / "current_state.json")
    if current is None or candidate is None:
        return None
    current_rows = current.get("rows")
    candidate_rows = candidate.get("rows")
    if type(current_rows) is not dict or type(candidate_rows) is not dict:
        return None
    current_keys = set(current_rows)
    candidate_keys = set(candidate_rows)
    added = len(candidate_keys - current_keys)
    changed = sum(
        1
        for key in current_keys & candidate_keys
        if current_rows[key] != candidate_rows[key]
    )
    return len(current_rows), len(candidate_rows), added, changed


@dataclass(frozen=True, slots=True)
class PackageReportSignals:
    present: bool
    metrics: Mapping[str, int]
    attention: tuple[str, ...]


def _package_report_signals(paths: tuple[Path, ...]) -> PackageReportSignals:
    metric_names = ("识别文件", "未识别文件", "新增行", "更新行", "未解决项")
    for path in reversed(paths):
        if path.suffix.casefold() != ".txt" or path.is_symlink() or not path.is_file():
            continue
        try:
            text = path.read_text(encoding="utf-8")
        except (OSError, UnicodeError):
            continue
        metrics = {
            name: int(match.group(1))
            for name in metric_names
            if (match := re.search(rf"(?m)^-\s*{re.escape(name)}：\s*(\d+)\s*$", text)) is not None
        }
        attention: list[str] = []
        section = re.search(r"(?ms)^##\s*需要复核的事项\s*$\s*(.*?)(?=^##\s|\Z)", text)
        if section is not None:
            for line in section.group(1).splitlines():
                clean = line.strip().removeprefix("-").strip()
                if not clean or clean in {"无", "无。"}:
                    continue
                ordinary = _ordinary_report_text(clean)
                if ordinary:
                    attention.append(ordinary)
        if metrics or section is not None:
            return PackageReportSignals(True, metrics, tuple(attention))
    return PackageReportSignals(False, {}, ())


def _report_paths_for_run(view, run_id: str | None) -> tuple[Path, ...]:
    if not run_id:
        return ()
    return tuple(path for path in view.report_paths if path.parent.parent.name == run_id)


def _valid_report_run_id(value: object) -> bool:
    return type(value) is str and re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9_-]{0,127}", value) is not None


def _run_histories(view) -> tuple[tuple[Path, Mapping[str, Any]], ...]:
    """History chronology is its persisted record time, never UUID ordering."""
    values: list[tuple[Path, Mapping[str, Any]]] = []
    for path in view.history_paths:
        record = _workspace_json(view, path)
        if (record is not None and _valid_report_run_id(record.get("run_id"))
                and path.stem == record["run_id"]
                and record.get("package_id") == view.active_package_id
                and record.get("disposition") in {"COMMITTED", "FAILED", "FAILED_CLOSED", "DISCARDED", "RECOVERED", "RECOVERING", "RECOVERY_FAILED"}):
            # Phase B deliberately retains the original FAILED history entry.
            # Read its existing settlement/run records to display closure; do
            # not rewrite history or introduce a new persistence schema.
            run = _report_run_record(view, record["run_id"])
            settlement = _workspace_json(view, view.workspace_path / "runs" / record["run_id"] / "settlement.json")
            if (record["disposition"] == "FAILED" and run is not None and settlement is not None
                    and run.get("state") == "IDLE" and run.get("settlement_disposition") == "FAILED_CLOSED"
                    and settlement.get("run_id") == record["run_id"] and settlement.get("disposition") == "FAILED_CLOSED"):
                record = {**record, "disposition": "FAILED_CLOSED"}
            values.append((path, record))
    values.sort(key=lambda item: (item[0].stat().st_mtime_ns, item[0].name), reverse=True)
    return tuple(values)


def _committed_histories(view) -> tuple[tuple[Path, Mapping[str, Any]], ...]:
    return tuple(item for item in _run_histories(view) if item[1]["disposition"] == "COMMITTED")


def _report_run_record(view, run_id: str | None) -> Mapping[str, Any] | None:
    if view.workspace_path is None or not _valid_report_run_id(run_id):
        return None
    record = _workspace_json(view, view.workspace_path / "runs" / run_id / "run.json")
    if (record is None or record.get("run_id") != run_id
            or record.get("package_id") != view.active_package_id):
        return None
    return record


def _run_safe_failure(view, run_id: str | None):
    """Read only a bounded catalog diagnostic in the selected, identity-bound run."""
    from local_doc_output.ai_structuring import diagnostic_from_value

    if _report_run_record(view, run_id) is None:
        return None
    path = view.workspace_path / "runs" / run_id / "diagnostics" / "safe_failure.json"
    try:
        if path.is_symlink() or not path.is_file() or path.stat().st_size > 8192:
            return None
        return diagnostic_from_value(_workspace_json(view, path))
    except OSError:
        return None


def _formal_identity_unknown(view, run_id: str | None = None) -> bool:
    """Use one identity/recovery decision for all ordinary-page assurances.

    An older selected report cannot override an uncertain current run. After
    settlement/restart, the newest persisted history supplies the current run;
    a new, empty idle workspace has no previous result to vouch for.
    """
    state = str(view.run_state).upper()
    if state in {"IDENTITY_UNCONFIRMED", "RECOVERY_REQUIRED", "RECOVERING"}:
        return True
    current_run_id = view.run_id
    if current_run_id is None:
        histories = _run_histories(view)
        current_run_id = histories[0][1]["run_id"] if histories else None
    if current_run_id is None and state != "IDLE":
        return True
    for identity in {current_run_id, run_id} - {None}:
        record = _report_run_record(view, identity)
        if (record is None or record.get("recovery_required") is True
                or (record.get("formal_identity_confirmed") is not True
                    and not record.get("settlement_preserves_current"))):
            return True
    return False


def _failure_impact(view, run_id: str | None) -> str:
    record = _report_run_record(view, run_id)
    if record and record.get("settlement_preserves_current") and not record.get("recovery_required"):
        return "本次结束操作未改写当前文件。请核对当前文件后再开始。"
    if (_report_run_record(view, run_id) is not None
            and not _formal_identity_unknown(view, run_id)):
        return "之前保存的结果未改变。请按下方提示处理。"
    return "之前保存的结果还需恢复确认。请先按页面提示恢复；如无法完成，请联系维护人员。"


def _run_user_failure(view, run_id: str | None) -> str | None:
    if _report_run_record(view, run_id) is None:
        return None
    from local_doc_output.phase_b.workspaces import ensure_regular_file
    path = view.workspace_path / "runs" / run_id / "reports" / "user_feedback.json"
    try:
        ensure_regular_file(view.workspace_path, path)
        if path.stat().st_size > 16384:
            return None
        value = json.loads(path.read_text(encoding="utf-8"))
        message = value.get("message") if type(value) is dict else None
        return message if type(message) is str and 0 < len(message) <= 2000 else None
    except (OSError, ValueError, TypeError):
        return None


def _render_safe_failure(st, diagnostic, *, user_message: str | None = None) -> None:
    from local_doc_output.phase_b.errors import user_failure_message
    st.error(user_message or user_failure_message(diagnostic.as_dict()))


def _render_work_failure(st, view) -> None:
    from local_doc_output.ai_structuring import diagnostic_from_value

    persisted = _run_safe_failure(view, view.run_id)
    if persisted is not None:
        _render_safe_failure(st, persisted, user_message=_run_user_failure(view, view.run_id))
    _render_save_refused(st, view)
    queued = st.session_state.pop(_WORK_ERROR_KEY, None)
    if type(queued) is dict:
        if queued.get("changed_formal_paths"):
            return  # Shown by _render_save_refused for as long as this result awaits a decision.
        diagnostic = diagnostic_from_value(queued.get("diagnostic"))
        if diagnostic is not None:
            from local_doc_output.phase_b.errors import user_failure_message
            st.caption("刚才的操作未完成，请按下方提示处理。")
            _render_safe_failure(st, diagnostic, user_message=user_failure_message(queued.get("diagnostic")))
    elif type(queued) is str and queued:
        # A queue retained from an older application build is not a trusted text source.
        st.error("刚才的操作未完成。请到技术维护页下载本次处理记录，交给维护人员排查。")


def _render_plain_report(st, value: str) -> None:
    """Business text is literal, including dimensions, identifiers and newlines.

    Markdown ends a ``<div>`` HTML block at the first blank line and parses the
    rest as Markdown ("- " lines became list items and a following "【一般】"
    became their continuation). Newlines are written as character references so
    the whole report stays one HTML block; ``pre-wrap`` shows them as line breaks.
    """
    body = html.escape(value.replace("\r\n", "\n").replace("\r", "\n")).replace("\n", "&#10;")
    st.markdown('<div class="ldos-plain-report" style="white-space:pre-wrap;overflow-wrap:anywhere">'
                + body + '</div>', unsafe_allow_html=True)


def _render_selected_run_report(st, view, histories, *, current_only: bool = False) -> None:
    from local_doc_output_app.app import _user_report_entries

    options = []
    if _valid_report_run_id(view.run_id):
        options.append(view.run_id)
    options.extend(record["run_id"] for _path, record in histories if record["run_id"] not in options)
    if not options:
        return
    labels = {record["run_id"]: record["disposition"] for _path, record in histories}
    if view.run_id:
        labels.setdefault(view.run_id, getattr(view, "settlement_disposition", None) or "当前运行")
    # A new active run resets the default. When idle, the newest persisted history
    # is selected. The user can explicitly select any older success or failure.
    key = f"ldos_report_run:{view.active_package_id}:{view.run_id or options[0]}"
    if st.session_state.get(key) not in options:
        st.session_state.pop(key, None)
    status_text = {"COMMITTED": "已完成", "FAILED": "未完成", "FAILED_CLOSED": "未完成",
                   "DISCARDED": "已放弃", "RECOVERED": "已恢复", "RECOVERING": "正在恢复",
                   "RECOVERY_FAILED": "恢复未完成", "当前运行": "本次处理"}
    dates = {record["run_id"]: _history_time_text(path, None) for path, record in histories}
    if current_only:
        selected = view.run_id
        if selected not in options:
            return
    else:
        selected = st.selectbox("查看处理记录", options, index=0,
                                format_func=lambda value: f"第 {len(options) - options.index(value)} 次 · "
                                    f"{dates.get(value, '本次')} · {status_text.get(labels[value], '待处理')}", key=key)
    diagnostic = _run_safe_failure(view, selected)
    if diagnostic is not None:
        with st.container(border=True):
            st.markdown("#### 未完成的原因和下一步")
            _render_safe_failure(st, diagnostic, user_message=_run_user_failure(view, selected))
            st.write(_failure_impact(view, selected))
        return
    if labels.get(selected) in {"FAILED", "FAILED_CLOSED", "RECOVERY_FAILED", "RECOVERING"} or (
            selected == view.run_id and str(view.run_state).upper() in {"FAILED", "RECOVERY_REQUIRED", "IDENTITY_UNCONFIRMED"}):
        st.warning("这次处理未完成，暂时无法读取具体原因。请前往技术维护页下载处理记录交给维护人员。")
        st.write(_failure_impact(view, selected))
        return
    # Read only the explicitly selected run, including older runs while an active
    # run exists (the kernel view intentionally exposes only active-run reports).
    if _report_run_record(view, selected) is None:
        st.warning("无法读取这次处理记录。请前往技术维护。")
        return
    if _formal_identity_unknown(view, selected):
        st.warning("这是历史记录。当前已保存文件仍需恢复确认，请暂勿使用。")
        st.write(_failure_impact(view, selected))
        return
    from local_doc_output.phase_b.workspaces import ensure_regular_file
    from local_doc_output.phase_b.errors import PhaseBError
    root = view.workspace_path / "runs" / selected / "reports"
    paths = []
    try:
        for name in ("user_summary.txt", "user_detail.txt"):
            path = root / name
            if path.exists():
                ensure_regular_file(view.workspace_path, path)
                if path.stat().st_size > 4 * 1024 * 1024:
                    raise ValueError("report exceeds ordinary display limit")
                paths.append(path)
        entries = _user_report_entries(tuple(paths))
        # Settlement text describes the transaction; the package's retained
        # report still owns business warnings after saving or discarding.
        package_detail = root / "package_candidate_detail.txt"
        if labels.get(selected) in {"COMMITTED", "DISCARDED"} and package_detail.exists():
            ensure_regular_file(view.workspace_path, package_detail)
            if package_detail.stat().st_size > 4 * 1024 * 1024:
                raise ValueError("report exceeds ordinary display limit")
            retained = package_detail.read_text(encoding="utf-8").strip()
            if retained:
                entries = tuple((identity, summary, retained) for identity, summary, _detail in entries)
    except (OSError, UnicodeError, ValueError, PhaseBError):
        st.warning("暂时无法读取这次处理报告。请前往技术维护。")
        return
    from local_doc_output_app.notice_view import render_notice_report
    if render_notice_report(st, root, view.workspace_path, selected):
        return
    for _run_id, summary, detail in entries:
        # The work card already names the current outcome; show its package
        # detail before confirmation, without a history picker or duplicate title.
        parts = (("detail", detail),) if current_only else (("summary", summary), ("detail", detail))
        for report_kind, value in parts:
            ordinary = _ordinary_report_text(value)
            if ordinary and labels.get(selected) in {"COMMITTED", "DISCARDED"}:
                # Retain historical business warnings; remove only the two
                # obsolete lifecycle instructions emitted by older Invoice packages.
                ordinary = ordinary.replace("，请打开检查后确认保存。", "。")
                ordinary = ordinary.replace("；确认保存前，之前保存的结果不会改变。", "。")
            if ordinary:
                if len(ordinary) <= 4000:
                    _render_plain_report(st, ordinary)
                else:
                    preview = ordinary[:1000].rsplit("\n", 1)[0] or ordinary[:1000]
                    _render_plain_report(st, preview + "\n\n…")
                    with st.expander("查看完整处理说明"):
                        _render_plain_report(st, ordinary)
                        st.download_button("下载处理说明", data=ordinary,
                                           file_name="处理说明.txt", mime="text/plain",
                                           key=f"ldos_report_download:{selected}:{report_kind}",
                                           on_click="ignore")


def _render_cumulative_review_layout(st) -> None:
    """Keep the cumulative confirmation task visible without compressing other pages."""

    st.markdown(
        """
        <style>
        @media (min-width: 901px) {
            .st-key-ldos_nav { margin-bottom: 28px; }
            .ldos-feature-line { margin-bottom: 10px; }
            .st-key-ldos_workspace_card, .st-key-ldos_execution_card { margin-bottom: 12px; }
            .st-key-ldos_workspace_card [data-testid="stVerticalBlockBorderWrapper"] > div,
            .st-key-ldos_execution_card [data-testid="stVerticalBlockBorderWrapper"] > div { padding: 12px 18px 13px; }
            .ldos-section-heading { margin-bottom: 8px; }
            .st-key-ldos_footer { padding-top: 12px; }
        }
        @media (min-width: 901px) and (max-height: 800px) {
            .st-key-ldos_nav { margin-bottom: 8px; }
            .ldos-feature-line { margin-bottom: 6px; }
            .st-key-ldos_workspace_card, .st-key-ldos_execution_card { margin-bottom: 6px; }
            .st-key-ldos_workspace_card [data-testid="stVerticalBlockBorderWrapper"] > div,
            .st-key-ldos_execution_card [data-testid="stVerticalBlockBorderWrapper"] > div { padding: 7px 14px 8px; }
            .st-key-ldos_workspace_card [data-testid="stVerticalBlock"],
            .st-key-ldos_execution_card [data-testid="stVerticalBlock"] { gap: 4px !important; }
            .ldos-section-heading { margin-bottom: 4px; }
            .ldos-step { width: 24px; height: 24px; font-size: 12.5px; }
            .ldos-section-heading strong { font-size: 16.5px; }
            div[class*="st-key-ldos_folder_"] { min-height: 38px; padding: 2px 7px 2px 9px; }
            div[class*="st-key-ldos_folder_"] button { min-height: 28px; padding: 2px 9px; }
            .ldos-folder-label { font-size: 12.5px; }
            .ldos-path { font-size: 11.5px; }
            .ldos-status-embed { padding: 7px 12px; }
            .ldos-status-kicker { margin-bottom: 2px; padding: 1px 7px; font-size: 11.5px; }
            .ldos-status-title { margin-bottom: 1px !important; font-size: 22px !important; line-height: 1.2 !important; }
            .ldos-status-desc { font-size: 14px; line-height: 1.35; }
            .st-key-ldos_status_actions { margin-top: 2px; }
            .st-key-ldos_status_actions button { min-height: 34px; padding-top: 3px; padding-bottom: 3px; }
            .ldos-compare-grid { margin: 3px 0; }
            .ldos-compare-card { padding: 4px 8px; }
            .ldos-compare-card strong { font-size: 18px; line-height: 1.2; }
            .ldos-inclusion-note { margin-bottom: 2px; padding: 4px 8px; font-size: 12px; line-height: 1.35; }
            .ldos-files-heading { margin: 3px 0 1px; font-size: 12.5px; }
            .ldos-file-row { padding: 3px 1px; font-size: 13px; }
            .ldos-file-row span { font-size: 11.5px; }
            .ldos-work-note { margin-top: 2px; padding: 4px 8px; font-size: 12px; line-height: 1.35; }
            .ldos-stage-rail { margin-top: 3px; gap: 8px; }
            .ldos-stage { padding-top: 3px; font-size: 11px; }
            .st-key-ldos_footer { padding-top: 4px; }
            .st-key-ldos_footer [data-testid="stExpander"] summary { min-height: 34px; padding-top: 2px; padding-bottom: 2px; }
            .ldos-footer-line { padding: 3px 2px 6px; font-size: 11px; }
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def _render_cumulative_comparison(st, view) -> None:
    comparison = _cumulative_state_comparison(view)
    signals = _package_report_signals(_report_paths_for_run(view, view.run_id))
    if comparison is not None:
        current_count, after_count, added, changed = comparison
        st.markdown(
            '<div class="ldos-compare-grid">'
            f'<div class="ldos-compare-card"><span>当前有效版本</span><strong>{current_count} 条记录</strong>'
            '<small>确认前保持不变</small></div>'
            '<div class="ldos-compare-arrow">→</div>'
            f'<div class="ldos-compare-card after"><span>本次更新后（待确认）</span><strong>{after_count} 条记录</strong>'
            f'<small>新增 {added} 条 · 修改 {changed} 条</small></div></div>',
            unsafe_allow_html=True,
        )
    metrics = signals.metrics
    if signals.present:
        inclusion = (
            f"本次识别 {metrics.get('识别文件', 0)} 份；未识别 {metrics.get('未识别文件', 0)} 份、"
            f"未解决 {metrics.get('未解决项', 0)} 项。未识别或未解决内容不会写入正式结果。"
        )
    else:
        inclusion = "只会把已完成检查的内容纳入；未识别或未解决内容不会写入正式结果。"
    st.markdown(f'<div class="ldos-inclusion-note">ⓘ {html.escape(inclusion)}</div>', unsafe_allow_html=True)


def _render_workspace_card(st, view, batch: IncomingBatch) -> None:
    from local_doc_output_app.app import _open_local_path, _show_error

    assert view.active_manifest is not None
    root = view.workspace_path
    ready = root is not None and root.exists() and not root.is_symlink()
    rows: list[tuple[str, Path | None]] = [("输入文件夹", batch.incoming_root)]
    references = tuple(
        item
        for item in batch.materials
        if item.role == "reference"
        and getattr(item, "source_kind", "directory") in {"directory", "fixed_reference_directory"}
    )
    # With several declared, the one in use this time would look like the place for everything.
    declared = sum(item.role == "reference" for item in view.active_manifest.materials)
    if len(references) == 1 and (declared == 1 or getattr(references[0], "source_kind", "") == "fixed_reference_directory"):
        rows.append((references[0].display_name, references[0].directory))
    rows.append(("输出文件夹", None if root is None else root / "outputs" / "current"))
    with st.container(border=True, key="ldos_workspace_card"):
        _section_heading(st, "1", "检查工作区", "✓ 工作区正常" if ready else "需要检查")
        columns = st.columns(len(rows))
        for index, ((label, path), column) in enumerate(zip(rows, columns)):
            available = path is not None and path.exists() and not path.is_symlink()
            with column:
                with st.container(key=f"ldos_folder_{index}"):
                    path_text = "尚未生成" if path is None else str(path)
                    st.markdown(
                        f'<div class="ldos-folder-copy"><span class="ldos-folder-label">{html.escape(label)}</span>'
                        f'<span class="ldos-path" title="{html.escape(path_text)}">{html.escape(path_text)}</span></div>',
                        unsafe_allow_html=True,
                    )
                    if st.button("打开", key=f"open-workspace:{index}", disabled=not available):
                        try:
                            assert path is not None
                            _open_local_path(path)
                        except Exception as exc:
                            _show_error(exc)


def _render_status_copy(st, *, title: str, description: str = "", tone: str = "", flag: str = "") -> None:
    flag_html = ""
    if flag:
        flag_class = "formal" if "正式" in flag else "review"
        flag_html = f'<span class="ldos-status-kicker {flag_class}">{html.escape(flag)}</span>'
    description_html = f'<p class="ldos-status-desc">{html.escape(description)}</p>' if description else ""
    st.markdown(
        f'<div class="ldos-status-embed {html.escape(tone)}">{flag_html}'
        f'<h2 class="ldos-status-title">{html.escape(title)}</h2>{description_html}</div>',
        unsafe_allow_html=True,
    )


def _render_ready_batch_status(st, batch: IncomingBatch, manifest) -> None:
    if batch.state == "processed":
        description = "可按已保留的识别结果重新生成，累计记录不会重复。"
        if manifest.lifecycle_mode == "generate_once":
            description = "可以重新生成，确认保存后再替换旧结果。"
            primary_names = "、".join(
                item.display_name for item in manifest.materials if item.role == "primary_input"
            )
            if primary_names:
                description += f"处理下一批前，请先在“检查工作区”打开输入文件夹，把这批{primary_names}移走。"
        _render_status_copy(st, title="本批文件已处理", description=description)
    elif batch.state in {"pending", "retryable"} and batch.previously_saved:
        by_material: dict[str, list[str]] = {}
        for item in batch.previously_saved[:5]:
            by_material.setdefault(item.display_name, []).append(item.source_name)
        listed = "；".join(f"{name}：{'、'.join(names)}" for name, names in by_material.items())
        total = len(batch.previously_saved)
        if total > 5:
            listed += f"等 {total} 份"
        _render_status_copy(
            st,
            title=f"这批有 {total} 份文件以前已处理并保存过",
            description=(
                f"{listed}。如果是有意重新生成这些文件，可以直接开始；"
                "如果要处理新的一批，请先在“检查工作区”打开输入文件夹，把这些文件移走。"
            ),
            tone="ldos-status-warning",
        )
    elif batch.state == "retryable":
        _render_status_copy(st, title="可以重新处理")
    elif not batch.files:
        from local_doc_output_app.archive_io import ARCHIVE_ROOT_CAPABILITY
        if ARCHIVE_ROOT_CAPABILITY in getattr(manifest, "required_kernel_capabilities", ()):
            _render_status_copy(st, title="归档根目录已就位，可以开始")
        else:
            _render_status_copy(st, title="当前没有本次材料")
    elif batch.ready:
        _render_status_copy(st, title="文件已就位，可以开始")
    else:
        raise AssertionError("incoming batch state is inconsistent")


def _handoff_declared(view, manager=None) -> bool:
    from local_doc_output_app.packing_handoff import declared
    return (
        declared(
            getattr(view, "active_manifest", None),
            manager=manager,
            workspace=getattr(view, "workspace_path", None),
        )
        is not None
    )


def _saved_purpose_names(view):
    if not getattr(view, "run_id", None) or not getattr(view, "workspace_path", None):
        return []
    record = _workspace_json(view, view.workspace_path / ".ldos" / "active_run.json") or {}
    if record.get("run_id") != view.run_id:
        return []
    states = record.get("purpose_saves", {})
    return [item["description"] for item in record.get("row_selection", ())
            if states.get(item["id"], {}).get("state") == "saved"]


def _render_candidate_names(st, view) -> None:
    from local_doc_output_app.app import _open_local_path, _show_error
    from local_doc_output.phase_b.workspaces import ensure_regular_file
    assert view.active_manifest is not None
    formal_ids = {item.deliverable_id for item in view.active_manifest.deliverables if item.formal}
    artifacts = tuple(item for item in view.candidate_artifacts if item.deliverable_id in formal_ids)
    if not artifacts:
        st.caption("待确认文件正在整理，请稍后刷新。")
        return
    st.markdown('<div class="ldos-files-heading">待确认文件</div>', unsafe_allow_html=True)
    for index, artifact in enumerate(artifacts):
        copy, action = st.columns((8, 2))
        copy.markdown(f"**{html.escape(artifact.path.name)}**")
        if action.button("打开检查", key=f"open-candidate:{index}"):
            try:
                ensure_regular_file(view.workspace_path, artifact.path)
                _open_local_path(artifact.path)
            except Exception as exc:
                _show_error(exc)






_WORK_ERROR_KEY = "ldos_work_error"
_SAVE_REFUSED_KEY = "ldos_save_refused"
_ARCHIVE_COPY_NOTICE_KEY = "ldos_archive_copy_notice"
_PREFLIGHT_FAILURE_IDENTITY_KEY = "phase_b_preflight_failure_identity"
_PREFLIGHT_FAILURE_COPY_KEY = "phase_b_preflight_failure_copy"


def _run_archive_output_copy(st, config: AppConfig, view) -> None:
    """正式保存成功后按包声明另存副本；失败只存一般提示，不阻断不撤销保存。"""
    manifest = getattr(view, "active_manifest", None)
    workspace_path = getattr(view, "workspace_path", None)
    if getattr(manifest, "output_distribution", None):
        from local_doc_output_app.output_distribution import status
        status(workspace_path, manifest, place=True)
    declaration = getattr(manifest, "archive_output_copy", None)
    if manifest is None or workspace_path is None or not isinstance(declaration, dict):
        return
    from local_doc_output_app.archive_io import copy_archive_outputs
    result = copy_archive_outputs(
        getattr(config, "archive_root", ""),
        manifest,
        workspace_path / "outputs" / "current",
    )
    package_id = getattr(view, "active_package_id", None) or getattr(manifest, "package_id", None)
    if result.succeeded:
        existing = st.session_state.get(_ARCHIVE_COPY_NOTICE_KEY)
        if isinstance(existing, dict) and existing.get("package_id") == package_id:
            st.session_state.pop(_ARCHIVE_COPY_NOTICE_KEY, None)
    elif result.notice:
        st.session_state[_ARCHIVE_COPY_NOTICE_KEY] = {
            "package_id": package_id,
            "notice": result.notice,
        }


def _render_archive_copy_notice(st, view) -> None:
    """在结果页展示最近一次保存后副本复制的一般提示。"""
    entry = st.session_state.get(_ARCHIVE_COPY_NOTICE_KEY)
    if (
        isinstance(entry, dict)
        and entry.get("package_id") == getattr(view, "active_package_id", None)
        and isinstance(entry.get("notice"), str)
        and entry["notice"]
    ):
        st.info(entry["notice"])


def _preflight_gate_identity(
    batch: IncomingBatch,
    config: AppConfig | None = None,
) -> tuple[object, ...]:
    """Bind content preflight to exact bytes and the selected visual requirement."""

    identity = batch.package_id, str(batch.workspace_root), batch.identity, False if config is None else config.workbook_visuals
    return identity if config is None else (*identity, dependencies.preflight_dependency_identity(config, batch))


def _clear_preflight_gate(session_state) -> None:
    for key in (
        "phase_b_preflight_snapshots",
        "phase_b_preflight_identity",
        _PREFLIGHT_FAILURE_IDENTITY_KEY,
        _PREFLIGHT_FAILURE_COPY_KEY,
    ):
        session_state.pop(key, None)


def _current_preflight_gate(session_state, batch: IncomingBatch, config: AppConfig | None = None) -> tuple[bool, str | None]:
    """Return the current batch gate and discard any stale session-only result."""

    expected_identity = _preflight_gate_identity(batch, config)
    if session_state.get("phase_b_preflight_identity") != expected_identity:
        session_state.pop("phase_b_preflight_snapshots", None)
        session_state.pop("phase_b_preflight_identity", None)
    if session_state.get(_PREFLIGHT_FAILURE_IDENTITY_KEY) != expected_identity:
        session_state.pop(_PREFLIGHT_FAILURE_IDENTITY_KEY, None)
        session_state.pop(_PREFLIGHT_FAILURE_COPY_KEY, None)

    snapshots = session_state.get("phase_b_preflight_snapshots")
    passed = (
        session_state.get("phase_b_preflight_identity") == expected_identity
        and isinstance(snapshots, tuple)
        and len(snapshots) == len(batch.files)
    )
    failure_copy = session_state.get(_PREFLIGHT_FAILURE_COPY_KEY)
    if type(failure_copy) is not str or not failure_copy:
        failure_copy = None
    return passed, failure_copy


def _run_request_is_eligible(view, batch: IncomingBatch, services, authorization, *,
                             content_preflight_passed: bool = False, regenerate: bool = False) -> bool:
    """A click authorizes preflight+run, not a second manual preflight button."""
    allowed_batch = batch.state in {"pending", "retryable"}
    if regenerate:
        allowed_batch = (batch.state == "processed" and view.active_manifest is not None
                         and view.active_manifest.lifecycle_mode in {"generate_once", "cumulative_update"})
    return (str(view.run_state).upper() == "IDLE" and view.workspace_stable_idle
            and batch.ready and allowed_batch and view.actions["run"].enabled
            and view.service_readiness.ready and services is not None and authorization is not None)


def _ordinary_error_copy(error: Exception, *, context: str) -> str:
    """Translate an internal exception into ordinary-user impact and action."""

    from local_doc_output_app.config import AppConfigError
    from local_doc_output_app.lifecycle import ApplicationLifecycleBusy
    if isinstance(error, (dependencies.DependencyError, AppConfigError, ApplicationLifecycleBusy)):
        return str(error)
    if context == "package":
        code = str(getattr(error, "code", ""))
        if code == "INCOMING_LIFECYCLE_BLOCKED":
            return str(getattr(error, "detail", "旧输入目录仍有文件，请先移出该批文件再更新。"))
        messages = {
            "PACKAGE_RUNTIME_BUSY": "另一项处理仍在进行，请等待完成后再试。",
            "PACKAGE_UPDATE_BLOCKED": "该功能仍有未完成的处理，请启用该功能，完成或放弃本次结果后再更新。",
            "PACKAGE_UNINSTALL_BLOCKED": "该功能或移除后启用的功能仍有未完成的处理，请完成或放弃本次结果后再移除。",
            "RESIDUAL_CANDIDATE_CLEANUP_BLOCKED": "请关闭占用文件的 Excel，然后重试。",
            "PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE": "新版无法沿用当前工作区，更新未完成。请到技术维护下载本次更新的处理记录，交给维护人员。",
            "PACKAGE_UPDATE_FRESH_CONFIRMATION_STALE": "安装确认已失效，请重新选择要更新的功能。",
            "PACKAGE_INSTALL_RETAINED_WORKSPACE_MISSING": "先前选择的工作区已变化，请重新开始安装。",
            "PACKAGE_INSTALL_RETAINED_WORKSPACE_BUSY": "有旧工作区仍有未完成的处理，请先处理后再安装。",
            "PACKAGE_UPDATE_VERSION_NOT_NEWER": "所选安装文件的版本没有高于当前已安装的版本，请选择更新的功能安装文件。",
            "PACKAGE_LIFECYCLE_RECOVERY_REQUIRED": "上次功能安装或更新还有未完成的清理，请到技术维护页的“异常恢复（供维护人员使用）”点击“继续未完成的功能安装或更新”，完成后重试。",
        }
        if code in messages:
            return messages[code]
        if isinstance(error, OSError):
            return "无法读取或写入安装文件，请关闭占用文件的程序，并检查安装包是否完整、文件夹是否可写后重试。"
        if code.startswith(("INVALID_", "PACKAGE_")):
            return "功能安装文件未通过核对，请重新获取完整且兼容的功能安装文件（.ldospkg）后重试。"
        return "功能安装未完成。请确认选择的是完整的功能安装文件（.ldospkg），并且版本与当前应用兼容。"
    if getattr(error, "code", None) == "RESIDUAL_CANDIDATE_CLEANUP_BLOCKED":
        return "请关闭占用文件的 Excel，然后重试。"
    from local_doc_output.ai_structuring import safe_failure_diagnostic
    from local_doc_output.phase_b.errors import operational_diagnostic, user_failure_message
    diagnostic = safe_failure_diagnostic(error)
    operation = operational_diagnostic(error)
    if (operation.get("component") in {"provider", "conversion", "material_io", "transaction"}
            or diagnostic.code != "STRUCTURE_INVALID" or diagnostic.field != "$"):
        return user_failure_message({**diagnostic.as_dict(), **operation})
    if getattr(error, "code", None) == "PACKAGE_RUNTIME_BUSY":
        return "另一项操作仍在进行，请等待完成后再试。"
    if getattr(error, "code", None) == "INCOMING_LIFECYCLE_BLOCKED":
        return "输入文件夹中仍有待处理文件。请先完成处理，或移走暂不处理的文件。"
    if str(getattr(error, "code", "")).startswith("INCOMING_"):
        return "输入文件已变化，请回到工作页重新开始。"
    if context == "work" and str(getattr(error, "code", "")).startswith("MATERIAL_"):
        return "无法读取输入文件。请检查文件是否损坏、格式是否符合要求，改好后重新开始。"
    if context == "work":
        return "操作未完成。请到技术维护页下载本次处理记录，交给维护人员排查。"
    return "应用暂时无法显示当前状态。请稍后重试；如仍失败，请前往技术维护。"


def _queue_work_error(st, error: Exception, *, view=None, operation="work_action") -> None:
    from local_doc_output.ai_structuring import safe_failure_diagnostic
    from local_doc_output.phase_b.errors import operational_diagnostic
    run_id = None if view is None else view.run_id
    if view is not None and view.workspace_path is not None:
        active = _workspace_json(view, view.workspace_path / ".ldos" / "active_run.json")
        if active is not None and _valid_report_run_id(active.get("run_id")):
            run_id = active["run_id"]
    diagnostic = {**safe_failure_diagnostic(error).as_dict(), **operational_diagnostic(error)}
    if operation in {"confirm", "discard", "resume"}:
        diagnostic.update(component="transaction", stage="SETTLING")
    st.session_state[_WORK_ERROR_KEY] = {
        "run_id": run_id if _valid_report_run_id(run_id) else None,
        "diagnostic": diagnostic,
    }
    changed = getattr(error, "changed_formal_paths", ())
    if getattr(error, "code", None) == "FORMAL_IDENTITY_CHANGED" and changed:
        st.session_state[_WORK_ERROR_KEY]["changed_formal_paths"] = list(changed)
        if operation == "confirm" and view is not None and _valid_report_run_id(view.run_id):
            st.session_state[_SAVE_REFUSED_KEY] = {"run_id": view.run_id, "paths": [str(path) for path in changed]}
    _persist_action_failure(view, diagnostic, operation)


def _save_refused_paths(st, view) -> tuple[str, ...]:
    """Files changed after generation that made "确认并保存" refuse this result."""
    value = st.session_state.get(_SAVE_REFUSED_KEY)
    if (type(value) is not dict or str(view.run_state).upper() != "AWAITING_COMMIT"
            or not _valid_report_run_id(view.run_id) or value.get("run_id") != view.run_id):
        return ()
    paths = value.get("paths")
    return tuple(path for path in paths if type(path) is str and path) if type(paths) is list else ()


def _render_save_refused(st, view) -> None:
    paths = _save_refused_paths(st, view)
    if paths:
        st.warning("以下文件在生成后被修改过，本次结果没有保存。")
        _render_plain_report(st, "\n".join(paths))


def _bind_current_run_performance(config: AppConfig, view) -> None:
    bind_view_run_performance(config, view)


def _render_work_actions(
    st,
    config: AppConfig,
    manager,
    view,
    batch: IncomingBatch,
    services,
    authorization,
) -> bool:
    from local_doc_output.phase_b.runtime import PhaseBKernel

    state = str(view.run_state).upper()
    if getattr(view, "settlement_disposition", None) or getattr(view, "settlement_error", None):
        return False  # The page-level settlement notice owns the only retry action.

    from local_doc_output_app.row_selection import render_row_selection
    selected_rows = render_row_selection(st, view)
    service_ready = view.service_readiness.ready and services is not None and authorization is not None
    with st.container(key="ldos_status_actions", horizontal=True):
        if _formal_identity_unknown(view) and state != "FAILED":
            if st.button("前往技术维护", type="primary", key="go-maintenance"):
                _go_to_page(st, "maintenance")
                st.rerun()
        elif state == "AWAITING_COMMIT":
            purpose_selection_empty = (view.active_manifest.lifecycle_mode == "generate_once" and selected_rows == ())
            if st.button("确认并保存", type="primary", key="confirm-result", disabled=purpose_selection_empty):
                st.session_state.pop(_SAVE_REFUSED_KEY, None)  # A refusal is re-recorded only if this try is refused too.
                try:
                    kernel = PhaseBKernel(manager)
                    _bind_current_run_performance(config, view)
                    if _handoff_declared(view) and selected_rows is not None:
                        from local_doc_output_app.packing_handoff import confirm
                        saved = confirm(config, manager, view.workspace_path, view.run_id, selected_rows)
                    else:
                        saved = kernel.commit_candidate(**({} if selected_rows is None else {"included_row_ids": selected_rows}))
                    state = getattr(saved, "state", None)
                    if getattr(state, "value", state) != "AWAITING_COMMIT":
                        _run_archive_output_copy(st, config, view)
                        _go_to_page(st, "results")
                except Exception as exc:
                    if getattr(exc, "code", None) == "RUN_SETTLEMENT_PENDING":
                        try:
                            PhaseBKernel(manager).resume_pending_settlement()
                            _run_archive_output_copy(st, config, view)
                            _go_to_page(st, "results")
                        except Exception as resume_exc:
                            _queue_work_error(st, resume_exc, view=view, operation="resume")
                    else:
                        _queue_work_error(st, exc, view=view, operation="confirm")
                finally:
                    st.rerun()
            # Only a cumulative package has user-edited current files to carry into a new run; a
            # generate-once user discards and runs again. The button itself is the confirmation.
            if (view.active_manifest.lifecycle_mode == "cumulative_update" and _save_refused_paths(st, view)
                    and st.button("按修改后的文件重新处理", key="reprocess-changed", disabled=not service_ready)):
                st.session_state.pop(_SAVE_REFUSED_KEY, None)
                try:
                    if _handoff_declared(view):
                        from local_doc_output_app.packing_handoff import cancel_target
                        cancel_target(manager, view.workspace_path, view.run_id)
                    result = PhaseBKernel(manager).discard_candidate(expected_run_id=view.run_id)
                    if getattr(result.state, "value", result.state) == "IDLE":
                        st.session_state["regenerate-after-discard:" + str(view.workspace_path)] = view.active_package_id
                except Exception as exc:
                    _queue_work_error(st, exc, view=view, operation="discard")
                finally:
                    st.rerun()
            from local_doc_output.phase_b.purpose_outputs import KEEP_UNSAVED_CAPABILITY
            keeps_unsaved = (KEEP_UNSAVED_CAPABILITY in view.active_manifest.required_kernel_capabilities
                             and bool(_saved_purpose_names(view)))
            if st.button("结束本批，其余不保存" if keeps_unsaved else "放弃本次结果", key="discard-result"):
                try:
                    _bind_current_run_performance(config, view)
                    if _handoff_declared(view):
                        from local_doc_output_app.packing_handoff import cancel_target
                        cancel_target(manager, view.workspace_path, view.run_id)
                    PhaseBKernel(manager).discard_candidate()
                except Exception as exc:
                    _queue_work_error(st, exc, view=view, operation="discard")
                finally:
                    st.rerun()
        elif state == "SUCCEEDED":
            if st.button("查看结果", type="primary", key="view-results"):
                _go_to_page(st, "results")
                st.rerun()
        elif state == "FAILED":
            enabled = view.actions["close_failed_run"].enabled
            if not enabled and st.button("前往技术维护", key="failed-go-maintenance"):
                _go_to_page(st, "maintenance")
                st.rerun()
            if st.button("返回检查文件", type="primary", key="close-failed", disabled=not enabled):
                try:
                    PhaseBKernel(manager).close_failed_run()
                except Exception as exc:
                    _queue_work_error(st, exc, view=view)
                finally:
                    st.rerun()
        elif state in {"RECOVERY_REQUIRED", "IDENTITY_UNCONFIRMED"}:
            if st.button("前往技术维护", type="primary", key="go-maintenance"):
                _go_to_page(st, "maintenance")
                st.rerun()
        elif state == "PREPARING":
            st.button("正在检查…", type="primary", key="checking", disabled=True)
        elif state in {"EXECUTING", "VALIDATING", "COMMITTING", "RECOVERING"}:
            st.button("正在处理…", type="primary", key="running", disabled=True)
        elif not service_ready:
            if st.button("去完成准备", type="primary", key="go-settings"):
                _go_to_page(st, "settings")
                st.rerun()
        else:
            regenerate = (batch.state == "processed" and view.active_manifest is not None
                          and view.active_manifest.lifecycle_mode in {"generate_once", "cumulative_update"})
            can_run = _run_request_is_eligible(view, batch, services, authorization, regenerate=regenerate)
            label = "重新生成" if regenerate else "点我干活"
            if st.button(label, type="primary", key="run-now", disabled=not can_run) and can_run:
                return True
            if st.button("刷新文件列表", key="preflight"):
                _clear_preflight_gate(st.session_state)
                st.rerun()

    return False




def _execute_requested_run(st, config: AppConfig, manager, view, batch: IncomingBatch,
                           services, authorization, heading_slot=None, status_slot=None, stage_slot=None,
                           run_options=None) -> None:
    from local_doc_output_app.execution import request_execution
    regenerate = batch.state == "processed" and view.active_manifest.lifecycle_mode in {"generate_once", "cumulative_update"}
    if not _run_request_is_eligible(view, batch, services, authorization, regenerate=regenerate):
        return
    installed = next((item for item in manager.list_installed() if item.package_id == view.active_package_id), None)
    if installed is None:
        st.info("当前功能发生变化，请重新查看工作页。")
        return
    from local_doc_output_app.reference_inputs import enabled as reference_inputs_enabled, batch_is_reference
    trial = reference_inputs_enabled(view.active_manifest)
    reference = batch_is_reference(batch)
    if (
        getattr(view.active_manifest, "input_selection", None) is None
        and run_options is None
        and (trial or "invoice-pl.output-options.v1" in getattr(view.active_manifest, "provided_business_capabilities", ()))
    ):
        @st.dialog("本次输出", width="small")
        def choose_output():
            prefix = ("reference-output" if reference else "reference-actual-output") if trial else "invoice-output"
            mode = st.radio("发票与装箱单的文件方式", ("一个文件，两个工作表", "两个独立文件"), key=prefix + "-mode")
            selected_options = {"workbook_mode": "combined" if mode == "一个文件，两个工作表" else "separate"}
            # Legacy optional export: offered only when the installed package still declares it (InvoicePL 0.6.3 does not).
            details_declared = any(getattr(item, "deliverable_id", None) == "customer_packaging_details"
                                   for item in getattr(view.active_manifest, "deliverables", ()))
            if reference:
                st.caption("本次生成草拟 Invoice 和参考 PL，待工厂确认。E901 仍为同一工作表；估算不导出为实际包装明细，也不更新客户基础表。")
            else:
                st.caption("E901 按客户要求将发票与箱单合在同一工作表。")
                if details_declared:
                    selected_options["include_customer_packaging_details"] = st.checkbox(
                        "同时输出本次客户产品包装明细", value=False, key=prefix + "-details")
                    st.caption("包装明细保留纸箱与单品托，可追加到客户基础表；本次不把基础表作为箱单输入。")
            selected_batch = _render_text_run_options(st, view, batch, "output")
            if st.button("开始生成", type="primary", key=prefix + "-start"):
                _execute_requested_run(st, config, manager, view, selected_batch, services, authorization,
                    run_options=selected_options)
            if st.button("取消", key=prefix + "-cancel"):
                st.rerun()
        choose_output()
        return
    _clear_preflight_gate(st.session_state)
    options = {"run_options": run_options} if run_options is not None else {}
    if getattr(view.active_manifest, "run_options", ()):
        options["declared_options"] = (
            dict(batch.declared_options)
            if batch.input_policy == "inputs.declared-selection.v1" or _text_run_options(view.active_manifest)
            else st.session_state.get("package_declared_options:" + str(view.workspace_path), {})
        )
    request_execution(config, batch, package_identity=installed.package_identity,
                      manifest_identity=installed.manifest_identity, workspace_id=installed.workspace_id,
                      regenerate=regenerate, **options)
    st.rerun()


def _render_reference_selection(st, manager, view) -> tuple[Path, ...]:
    from local_doc_output_app.reference_inputs import enabled, customer_master_choices
    if not enabled(view.active_manifest):
        return ()
    key = f"reference-input:{view.active_package_id}:{view.workspace_path}"
    locked = str(view.run_state).upper() != "IDLE" or not view.workspace_stable_idle
    with st.container(border=True):
        st.markdown("**本次包装来源**")
        st.caption("出货 PI 必填。历史 PL 和客户产品包装基础表二选一。")
        use_master = st.checkbox("本次引用客户产品包装基础表", value=False, key=key + ":enabled", disabled=locked)
        if not use_master:
            return ()
        try:
            choices = tuple(str(path) for path in customer_master_choices(manager))
        except Exception:
            choices = ()
            st.warning("无法列出已安装基础表功能的当前文件；可在下方填写已有客户表的完整路径。")
        remembered = getattr(st, "session_state", {}).get(key + ":selected", ())
        # A missing/changed source must remain selected until the user changes
        # the choice, so a refresh cannot silently change the input combination.
        choices = tuple(dict.fromkeys((*choices, *(value for value in remembered if isinstance(value, str)))))
        selected = st.multiselect("选择当前客户基础表", choices, format_func=lambda value: Path(value).name,
                                  key=key + ":selected", disabled=locked)
        paths_text = st.text_area("其他位置的客户基础表完整路径（每行一个，可留空）", key=key + ":paths",
                                 disabled=locked, help="直接引用现有文件，无需移动或上传。处理时会先复制一份只读副本来读取，不会修改你的原表。")
        paths = list(selected)
        paths.extend(line.strip().strip('"') for line in paths_text.splitlines() if line.strip())
        if not paths:
            st.info("尚未选定基础表，本次暂不计入基础表输入。")
        else:
            st.caption("已选文件会计入本次输入；若历史 PL 文件夹仍有文件，开始前会提示组合冲突。")
        return tuple(Path(value) for value in paths)


def _render_declared_run_options(st, view, state):
    declarations = getattr(view.active_manifest, "run_options", ())
    if not declarations or state != "IDLE" or not view.workspace_stable_idle:
        return
    selected = {}
    for option in declarations:
        if option.get("control") == "text":
            selected[option["option_id"]] = st.session_state.get(
                "package_declared_options:" + str(view.workspace_path), {}).get(option["option_id"], "")
            continue  # Render only after identifying this input batch.
        values = [choice["value"] for choice in option["choices"]]
        labels = {choice["value"]: choice["label"] for choice in option["choices"]}
        if option.get("control") == "checkbox":
            checked = st.checkbox(
                option["label"],
                value=option["default"] == values[1],
                help=option["help"],
                key=f"package_option:{view.workspace_path}:{option['option_id']}",
            )
            selected[option["option_id"]] = values[1] if checked else values[0]
        else:
            selected[option["option_id"]] = st.selectbox(
                option["label"], values, index=values.index(option["default"]),
                format_func=lambda value, names=labels: names[value], help=option["help"],
                key=f"package_option:{view.workspace_path}:{option['option_id']}",
            )
    st.session_state["package_declared_options:" + str(view.workspace_path)] = selected



def _text_run_options(manifest):
    return tuple(option for option in getattr(manifest, "run_options", ()) if option.get("control") == "text")


def _render_text_run_options(st, view, batch, placement):
    declarations = _text_run_options(view.active_manifest)
    if not declarations or str(view.run_state).upper() != "IDLE" or not view.workspace_stable_idle:
        return batch
    from local_doc_output.phase_b.manifest import resolve_run_options
    from local_doc_output_app.reference_inputs import enabled
    prefix = str(view.workspace_path)
    value_key = "package_declared_options:" + prefix
    identity_key = "package_text_input_identity:" + prefix
    selected = dict(batch.declared_options)
    if st.session_state.get(identity_key) != batch.identity:
        for option in declarations:
            selected[option["option_id"]] = ""
            st.session_state.pop(f"package_option:{prefix}:{option['option_id']}", None)
        st.session_state[identity_key] = batch.identity
    has_dialog = (getattr(view.active_manifest, "input_selection", None) is None and
                  (enabled(view.active_manifest) or "invoice-pl.output-options.v1" in
                   getattr(view.active_manifest, "provided_business_capabilities", ())))
    for option in declarations:
        location = option.get("placement", "output") if has_dialog else "work"
        if location == placement:
            key = f"package_option:{prefix}:{option['option_id']}"
            if key not in st.session_state:
                st.session_state[key] = selected.get(option["option_id"], "")
            selected[option["option_id"]] = st.text_input(
                option["label"], help=option["help"], max_chars=option["max_length"], key=key)
    try:
        selected = resolve_run_options(view.active_manifest, selected)
    except PhaseBError as error:
        message = "请检查本次填写项：只能填写单行文字，不能换行或超过字数限制。"
        st.error(message)
        return replace(batch, issues=(*batch.issues, message))
    st.session_state[value_key] = selected
    return replace(batch, declared_options=tuple(selected.items()))


def _render_work(st, config: AppConfig, manager, view, services, authorization) -> None:
    _context(st, view)
    if view.active_manifest is None:
        _render_first_use(st, config, view)
        return
    state = str(view.run_state).upper()
    identity_unknown = _formal_identity_unknown(view)
    cumulative_review = (not identity_unknown and state == "AWAITING_COMMIT"
                         and view.active_manifest.lifecycle_mode == "cumulative_update")
    if cumulative_review:
        _render_cumulative_review_layout(st)
    assert view.workspace_path is not None
    _render_declared_run_options(st, view, state)
    declared_options = st.session_state.get("package_declared_options:" + str(view.workspace_path), {})
    from local_doc_output_app.packing_handoff import enabled as handoff_enabled
    if state == "IDLE" and handoff_enabled(
        view.active_manifest,
        declared_options,
        manager=manager,
        workspace=view.workspace_path,
    ):
        from local_doc_output_app.packing_handoff import render_binding
        render_binding(st, manager, view.workspace_path)
    input_selection = getattr(view.active_manifest, "input_selection", None)
    if input_selection is not None:
        reference_paths = ()
        scan_options = {
            "declared_options": declared_options,
            "reference_directories": config.reference_directories,
        }
    else:
        reference_paths = _render_reference_selection(st, manager, view)
        scan_options = {"declared_options": declared_options if view.active_manifest.run_options else None}
    batch = scan_incoming(
        view.workspace_path,
        view.active_manifest,
        workspace_stable_idle=view.workspace_stable_idle,
        reference_paths=reference_paths,
        archive_root=config.archive_root,
        **scan_options,
    )
    batch = _render_text_run_options(st, view, batch, "work")
    if input_selection is not None and state == "IDLE" and view.workspace_stable_idle:
        option = next(item for item in view.active_manifest.run_options if item["option_id"] == input_selection["option_id"])
        choice = dict(batch.declared_options)[option["option_id"]]
        label = next(item["label"] for item in option["choices"] if item["value"] == choice)
        st.caption("本次包装依据：" + label + "。未选来源本次不参与。")
    _clear_preflight_gate(st.session_state)
    _render_workspace_card(st, view, batch)
    from local_doc_output_app.source_import_view import render_work_section
    render_work_section(st, view, config)
    if getattr(view, "settlement_disposition", None) or getattr(view, "settlement_error", None):
        return  # The persisted decision has replaced the candidate review step.
    with st.container(border=True, key="ldos_execution_card"):
        if cumulative_review:
            title = "确认更新"
        else:
            title = "确认结果" if state == "AWAITING_COMMIT" else "执行"
        heading_slot = st.empty()
        with heading_slot.container():
            _section_heading(st, "2", title, _friendly_run_state(state))
        status_slot = st.empty()
        if state not in {"AWAITING_COMMIT", "SUCCEEDED"}:
            st.markdown('<div class="ldos-files-heading">本次文件</div>', unsafe_allow_html=True)
            _render_incoming_files(st, batch)
        service_ready = view.service_readiness.ready and services is not None and authorization is not None
        with status_slot.container():
            if identity_unknown:
                _render_status_copy(
                    st,
                    title="已保存结果需要恢复确认",
                    description=_failure_impact(view, view.run_id),
                    tone="ldos-status-error",
                )
            elif state == "AWAITING_COMMIT":
                _render_status_copy(
                    st,
                    title="结果已生成，请确认",
                    description="打开文件核对后，确认并保存。",
                    flag="待确认",
                )
                _render_candidate_elapsed(st, config, view)
                if _handoff_declared(view):
                    from local_doc_output_app.packing_handoff import render_status
                    render_status(st, config, manager, view.workspace_path, view.run_id)
                from local_doc_output_app.notice_view import has_plain_report
                if ("outputs.row-selection.v1" in view.active_manifest.provided_business_capabilities
                        and not has_plain_report(view.workspace_path / "runs" / str(view.run_id) / "reports", view.workspace_path)):
                    with st.expander("查看识别与查重说明",expanded=False):
                        _render_selected_run_report(st, view, (), current_only=True)
                else:
                    _render_selected_run_report(st, view, (), current_only=True)
            elif state == "SUCCEEDED":
                _render_status_copy(st, title="已完成", description="文件已保存，可前往结果页打开。")
            elif state in {"FAILED", "RECOVERY_REQUIRED", "IDENTITY_UNCONFIRMED"}:
                _render_status_copy(
                    st,
                    title="这次没有完成",
                    description=_failure_impact(view, view.run_id),
                    tone="ldos-status-error",
                )
            elif state == "PREPARING":
                _render_status_copy(
                    st,
                    title="正在检查本次任务文件…",
                    tone="ldos-status-busy",
                )
            elif state in {"EXECUTING", "VALIDATING", "COMMITTING", "RECOVERING"}:
                _render_status_copy(
                    st,
                    title="正在处理…",
                    description="处理期间请勿退出应用。",
                    tone="ldos-status-busy",
                )
            elif batch.state == "invalid":
                from local_doc_output_app.archive_io import ARCHIVE_ROOT_CAPABILITY
                invalid_title = (
                    "请先设置或检查归档根目录"
                    if batch.input_policy == ARCHIVE_ROOT_CAPABILITY
                    else ("请调整本次输入" if batch.input_policy else "当前无法识别输入文件")
                )
                _render_status_copy(
                    st,
                    title=invalid_title,
                    description=display_service_text(batch.issues[0]),
                    tone="ldos-status-warning",
                )
            elif batch.state == "missing":
                title, description = _material_failure_copy(batch)
                _render_status_copy(
                    st,
                    title=title,
                    description=description,
                    tone="ldos-status-warning",
                )
            elif not service_ready:
                _render_status_copy(st, title="还差一步，就能开始工作", description="请先到设置中完成智能服务配置。")
            else:
                _render_ready_batch_status(st, batch, view.active_manifest)
                if state == "IDLE" and batch.files and batch.state != "processed":
                    from local_doc_output_app.notice_view import render_missing_effects
                    from local_doc_output_app.services import missing_input_effects
                    effects = missing_input_effects(batch, view.active_manifest)
                    if effects:
                        render_missing_effects(st, effects)
            run_requested = _render_work_actions(
                st,
                config,
                manager,
                view,
                batch,
                services,
                authorization,
            )
            if state != "AWAITING_COMMIT":
                _render_eta(st, config, view)
            _render_work_failure(st, view)
            _render_latest_operation_failure(st, config, view)
        if state == "AWAITING_COMMIT" and not identity_unknown:
            if view.active_manifest.lifecycle_mode == "cumulative_update":
                _render_cumulative_comparison(st, view)
            _render_candidate_names(st, view)
        if state == "AWAITING_COMMIT" and not identity_unknown:
            note = "点“确认并保存”会先核对当前文件；点“放弃本次结果”不会改动已保存的正式文件和输入材料。"
            if _saved_purpose_names(view):
                note = "结束本批只会放弃还没保存的剩余结果；本次已经保存好的文件继续有效。"
            st.markdown(f'<div class="ldos-work-note">ⓘ {html.escape(note)}</div>', unsafe_allow_html=True)
        stage_slot = st.empty()
        with stage_slot.container():
            _render_stage_rail(st, state)
    if state == "IDLE":
        pending_regeneration = st.session_state.pop("regenerate-after-discard:" + str(view.workspace_path), None)
        run_requested = run_requested or pending_regeneration == view.active_package_id
    if run_requested:
        _execute_requested_run(
            st,
            config,
            manager,
            view,
            batch,
            services,
            authorization,
            heading_slot,
            status_slot,
            stage_slot,
        )


def _has_committed_history(paths: tuple[Path, ...]) -> bool:
    for path in paths:
        try:
            value = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, UnicodeError, json.JSONDecodeError):
            continue
        if type(value) is dict and value.get("disposition") == "COMMITTED":
            return True
    return False


def _ordinary_report_text(value: str | None) -> str | None:
    if not value:
        return None
    # User reports are explicitly authored by the package. Business filenames
    # and LLM explanations may contain words formerly mistaken for metadata.
    return value.strip() or None


def _history_activity(config: AppConfig, view) -> Mapping[str, Any]:
    values: dict[str, Any] = {}
    for event in collect_activity(config.control_path, config.data_path / "workspaces"):
        if event.category != "run" or event.status not in {"COMMITTED", "FAILED", "FAILED_CLOSED", "RECOVERED", "DISCARDED", "RECOVERY_FAILED", "RECOVERING"}:
            continue
        if view.active_package_id and event.package_id != view.active_package_id:
            continue
        if event.source_path:
            values[str(Path(event.source_path)).casefold()] = event
    return values


def _current_state_row_count(view) -> int | None:
    root = view.workspace_path
    if root is None:
        return None
    state = _workspace_json(view, root / "state" / "current" / "current_state.json")
    rows = None if state is None else state.get("rows")
    return len(rows) if type(rows) is dict else None


def _beijing_time_text(value: object) -> str:
    try:
        moment = datetime.fromisoformat(str(value).replace("Z", "+00:00"))
        if moment.tzinfo is None:
            moment = moment.replace(tzinfo=timezone.utc)
        return moment.astimezone(timezone(timedelta(hours=8))).strftime("%Y-%m-%d %H:%M:%S")
    except (TypeError, ValueError):
        return "时间未知"


def _history_time_text(path: Path, event: Any | None) -> str:
    if event is not None:
        try:
            value = datetime.fromisoformat(event.occurred_at)
        except (TypeError, ValueError):
            value = None
        if value is not None:
            return _beijing_time_text(value.isoformat())
    return _beijing_time_text(datetime.fromtimestamp(path.stat().st_mtime, timezone.utc).isoformat())


def _render_results(st, config: AppConfig, manager, view, services, authorization) -> None:
    from local_doc_output_app.app import _open_local_path, _show_error, _user_report_entries
    from local_doc_output.phase_b.runtime import PhaseBKernel

    _page_heading(st, "结果", "正式结果、最近完成与历史版本。")
    if view.active_manifest is None:
        st.info("还没有启用功能。完成设置后，正式结果会显示在这里。")
        if st.button("去完成准备", type="primary", key="results-first-use"):
            _go_to_page(st, "settings")
            st.rerun()
        return
    state = str(view.run_state).upper()
    formal_paths = visible_formal_output_paths(view.formal_output_paths)
    histories = _run_histories(view)
    committed_histories = tuple(item for item in histories if item[1]["disposition"] == "COMMITTED")
    has_committed_history = bool(committed_histories)
    activities = _history_activity(config, view)
    latest_history_path = committed_histories[0][0] if committed_histories else None
    latest_history = committed_histories[0][1] if committed_histories else None
    latest_activity = (
        None
        if latest_history_path is None
        else activities.get(str(latest_history_path.resolve()).casefold())
    )
    latest_run_id = None if latest_history is None else latest_history.get("run_id")
    latest_report_signals = _package_report_signals(
        _report_paths_for_run(view, latest_run_id if type(latest_run_id) is str else None)
    )

    if _handoff_declared(view):
        from local_doc_output_app.packing_handoff import render_status
        if state == "AWAITING_COMMIT" and view.run_id:
            render_status(st, config, manager, view.workspace_path, view.run_id)
        elif latest_run_id:
            render_status(st, config, manager, view.workspace_path, latest_run_id, settled=True)
    identity_unknown = _formal_identity_unknown(view)
    if identity_unknown:
        st.error(_failure_impact(view, view.run_id))
        if st.button("前往技术维护", type="primary", key="results-identity-maintenance"):
            _go_to_page(st, "maintenance")
            st.rerun()
    elif getattr(view, "settlement_disposition", None) or getattr(view, "settlement_error", None):
        pass  # The page-level notice describes the already-recorded action.
    elif state == "AWAITING_COMMIT":
        saved_purposes = _saved_purpose_names(view)
        if saved_purposes:
            st.info("本次已保存 " + "、".join(saved_purposes) + "。还没保存的其余项目可以回工作页继续核对或重试。")
        else:
            st.warning("本次文件正在工作页等待确认，尚未成为正式结果。以下内容仍是之前保存的正式版本。")
        _render_candidate_elapsed(st, config, view)
        if st.button("回到工作页确认", type="primary", key="results-review-candidate"):
            _go_to_page(st, "work")
            st.rerun()
    elif state in {"FAILED", "RECOVERY_REQUIRED", "IDENTITY_UNCONFIRMED"}:
        st.error("这次没有完成。" + _failure_impact(view, view.run_id))
    elif state == "IDLE" and histories and histories[0][1]["disposition"] in {"FAILED", "FAILED_CLOSED", "RECOVERY_FAILED"}:
        st.warning("最近一次处理未完成，原因可在下方查看。" + _failure_impact(view, histories[0][1]["run_id"]))
    elif state in {"SUCCEEDED", "IDLE"} and formal_paths and (state == "SUCCEEDED" or has_committed_history):
        if view.active_manifest.lifecycle_mode == "cumulative_update":
            rows = _current_state_row_count(view)
            row_copy = "" if rows is None else f"，共 {rows} 条记录"
            elapsed = None if latest_activity is None else latest_activity.elapsed_seconds
            elapsed_copy = "实际用时暂未记录" if elapsed is None else f"实际用时 {_clock_text(elapsed)}"
            title = '已完成：文件已保存' if getattr(view.active_manifest, 'output_distribution', None) else '已完成：管理表已更新'
            st.markdown(
                f'<div class="ldos-result-banner"><h2>{title}</h2>'
                f'<p>新版本已保存为正式结果{row_copy}；{elapsed_copy}。</p></div>',
                unsafe_allow_html=True,
            )
        else:
            st.markdown(
                f'<div class="ldos-result-banner"><h2>已完成：{len(formal_paths)} 个文件已保存</h2>'
                '<p>以下文件是当前有效的正式结果。</p></div>',
                unsafe_allow_html=True,
            )
    elif not formal_paths:
        st.markdown(
            '<div class="ldos-result-banner"><h2>还没有正式结果</h2>'
            '<p>完成第一次处理并确认后，正式结果会显示在这里。</p></div>',
            unsafe_allow_html=True,
        )
        if st.button("去工作页开始第一次处理", type="primary", key="results-start-first"):
            _go_to_page(st, "work")
            st.rerun()

    _render_archive_copy_notice(st, view)
    if getattr(view.active_manifest, 'output_distribution', None) and latest_history and not identity_unknown:
        from local_doc_output_app.output_distribution import status
        count, pending = status(view.workspace_path, view.active_manifest)
        st.success(f'已放入 {count} 份。')
        for message in pending:
            st.warning(message)
        if pending and st.button('重新放入', disabled=not view.workspace_stable_idle):
            status(view.workspace_path, view.active_manifest, place=True)
            st.rerun()

    from local_doc_output_app.archive_view import (
        render_active_run_archive_entry,
        render_archive_panel,
        render_history_run_archive_cell,
    )
    from local_doc_output_app.archiving import should_show_archive

    archive_visible = should_show_archive(view.active_manifest)
    if archive_visible:
        render_active_run_archive_entry(st, config, view)
        render_archive_panel(st, config, view, open_path=_open_local_path)

    formal_title = "已保存文件（需要恢复确认）" if identity_unknown else "已保存结果"
    st.markdown(
        f'<div class="section-title">{formal_title}'
        f'<small>{html.escape(view.active_manifest.display_name)}</small></div>',
        unsafe_allow_html=True,
    )
    with st.container(border=True):
        if not formal_paths:
            st.caption("暂无正式结果。")
        for index, path in enumerate(formal_paths):
            copy, action = st.columns((8, 1))
            copy.markdown(f"**{html.escape(path.name)}**")
            copy.caption("需要恢复确认，请暂勿使用" if identity_unknown else "已保存为正式结果")
            if action.button("打开", key=f"open-formal:{index}", use_container_width=True):
                try:
                    _open_local_path(path)
                except Exception as exc:
                    _show_error(exc)
        output_path = None if view.workspace_path is None else view.workspace_path / "outputs" / "current"
        st.html(
            f'<div class="ldos-context-meta">保存位置：{html.escape(str(output_path) if output_path is not None else "尚未生成")}</div>'
        )
        if st.button(
            "打开输出文件夹",
            key="open-formal-directory",
            disabled=output_path is None or not output_path.exists() or output_path.is_symlink(),
        ):
            try:
                assert output_path is not None
                _open_local_path(output_path)
            except Exception as exc:
                _show_error(exc)

    from local_doc_output_app.backup_reports import render_backups
    render_backups(st, config, view, open_copy=_open_local_path, show_error=_show_error, manager=manager)
    _render_selected_run_report(st, view, histories)

    if view.active_manifest.lifecycle_mode == "cumulative_update":
        with st.container(border=True):
            st.markdown("#### 需要留意")
            if identity_unknown:
                st.warning("已保存文件需要恢复确认，请暂勿使用。请按页面提示恢复，或联系维护人员。")
                if latest_report_signals.attention:
                    st.caption("以下是上次保存时的提醒：")
                    for item in latest_report_signals.attention:
                        st.markdown(f"- {item}")
            elif latest_report_signals.attention:
                for item in latest_report_signals.attention:
                    st.markdown(f"- {item}")
            elif latest_report_signals.present:
                unrecognized = latest_report_signals.metrics.get("未识别文件", 0)
                unresolved = latest_report_signals.metrics.get("未解决项", 0)
                if unrecognized or unresolved:
                    st.write(f"本次有 {unrecognized} 份文件未识别、{unresolved} 项未解决，相关内容未纳入正式结果。")
                else:
                    st.write("本次没有需要另外处理的事项。")
            else:
                st.write("没有额外提醒。")

    history_title = "处理历史"
    st.markdown(f'<div class="section-title">{history_title}</div>', unsafe_allow_html=True)
    with st.container(border=True):
        if not histories:
            st.caption("暂无历史记录。")
        for index, (path, _record) in enumerate(histories):
            event = activities.get(str(path.resolve()).casefold())
            if archive_visible:
                copy, action, archive_col = st.columns((6, 2, 2))
            else:
                copy, action = st.columns((8, 2))
                archive_col = None
            disposition = _record["disposition"]
            status_copy = {"COMMITTED": "已完成", "FAILED": "未完成", "FAILED_CLOSED": "未完成",
                           "DISCARDED": "已放弃", "RECOVERED": "已恢复", "RECOVERING": "等待恢复", "RECOVERY_FAILED": "恢复未完成"}[disposition]
            copy.markdown(f"**{_history_time_text(path, event)} · {status_copy}**")
            is_latest_committed = disposition == "COMMITTED" and path == latest_history_path
            recovery_ready = bool(
                is_latest_committed
                and view.active_manifest.supports_user_recovery
                and view.actions["recover"].enabled
            )
            if disposition != "COMMITTED":
                if identity_unknown and disposition in {"FAILED", "FAILED_CLOSED"}:
                    action.caption("保存结果需要恢复确认")
                else:
                    action.caption("未保存为正式结果" if disposition in {"FAILED", "FAILED_CLOSED", "DISCARDED"} else "恢复记录")
            elif is_latest_committed and not recovery_ready:
                action.caption("需要恢复确认" if identity_unknown else "最近保存")
            elif action.button(
                "继续完成中断恢复",
                key=f"restore-history:{path.name}",
                disabled=not recovery_ready,
                help="处理意外中断且可以恢复时使用。",
                use_container_width=True,
            ):
                try:
                    PhaseBKernel(manager).recover()
                    st.rerun()
                except Exception as exc:
                    _show_error(exc)
            if archive_col is not None:
                render_history_run_archive_cell(st, archive_col, config, view, _record["run_id"])
        if view.active_manifest.lifecycle_mode == "cumulative_update":
            if identity_unknown:
                st.info("请先恢复已保存结果；无法恢复时，前往技术维护。")
            else:
                st.info("更新前会保留旧版本，供处理意外中断时恢复。")

    if formal_paths:
        label = "去工作页查看状态" if identity_unknown or getattr(view, "settlement_disposition", None) else "去工作页开始下一次"
        if st.button(label, key="results-next-run"):
            _go_to_page(st, "work")
            st.rerun()


_PACKAGE_UPLOAD_TARGET_KEY = "ldos_package_upload_target"


_PACKAGE_CONFIRMATION_KEY = "ldos_package_installation_confirmation"
_KEEP_ORIGINAL = "保留不动，新版用新工作区"
_CLEAR_ORIGINAL = "全部清空，不再保留"


def _apply_settings_package(st, config, manager, source, verified, *, installed_item=None,
                            fresh_start_for=None, clear_original=False, retained_workspace_id=None) -> None:
    from datetime import datetime, timezone
    from uuid import uuid4
    from local_doc_output.phase_b.errors import operational_diagnostic
    from local_doc_output.phase_b.packages import RetainedWorkspaceChoice, STRUCTURAL_UPDATE_REASONS
    from local_doc_output_app.feedback import write_observation
    from local_doc_output_app.source_import_view import remember_installed

    package_id = verified.manifest.package_id
    confirmation = st.session_state.pop(_PACKAGE_CONFIRMATION_KEY, None)
    try:
        if installed_item is None:
            guard_package_install(manager, source)
            if retained_workspace_id is None:
                manager.install(source)
            else:
                manager.install(source, retained_workspace_id=retained_workspace_id)
            remember_installed(st, package_id)
        else:
            if fresh_start_for is None:
                guard_package_update(manager, source)
                manager.update(source, preserve_app_intake=True)
            else:
                manager.update(source, preserve_app_intake=True, fresh_start_for=fresh_start_for,
                               clear_original=clear_original)
    except Exception as exc:
        if getattr(exc, "code", None) == "WORKSPACE_FILE_IN_USE":
            st.session_state[_PACKAGE_CONFIRMATION_KEY] = confirmation
            st.error(f"原工作区里的“{exc.detail}”正被其他程序打开。还没有更新，也没有删除任何内容；请关闭它后再点一次。")
            return
        now = datetime.now(timezone.utc).isoformat()
        if installed_item is not None:
            diagnostic = operational_diagnostic(exc, component="package", stage="PACKAGE_UPDATE")
            if isinstance(exc, PhaseBError) and exc.code == "PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE":
                diagnostic["substep"] = exc.detail
            try:
                write_observation(config.control_path, {
                    "operation_id": uuid4().hex, "started_at": now, "completed_at": now,
                    "stage": "PACKAGE_UPDATE", "failure_stage": "PACKAGE_UPDATE",
                    "package_id": package_id, "workspace_id": installed_item.workspace_id,
                    "diagnostic": diagnostic,
                })
            except (OSError, ValueError):
                st.warning("本次更新的处理记录无法保存。")
        structural = (installed_item is not None and fresh_start_for is None
                      and getattr(exc, "code", None) == "PACKAGE_UPDATE_WORKSPACE_INCOMPATIBLE"
                      and getattr(exc, "detail", None) in STRUCTURAL_UPDATE_REASONS)
        if structural or isinstance(exc, RetainedWorkspaceChoice):
            st.session_state[_PACKAGE_CONFIRMATION_KEY] = {
                "source": str(source), "package_id": package_id, "artifact": verified.package_identity,
                "old": installed_item.package_identity if structural else None,
                "workspace_ids": () if structural else exc.workspace_ids,
            }
            st.rerun()
        else:
            st.error(_ordinary_error_copy(exc, context="package"))
    else:
        st.session_state.pop(_PACKAGE_UPLOAD_TARGET_KEY, None)
        left = [path for path in _workspace_folders(config, installed_item) if path.exists()] if clear_original else []
        if left:
            st.warning("新版已经可以使用，但原工作区有文件正被打开，没有清空。关闭后可以自己删除：\n\n"
                       + "\n\n".join(f"`{path}`" for path in left))
            return
        st.success("功能安装文件核对通过，操作已完成。")
        st.rerun()


def _workspace_folders(config, installed) -> tuple[Path, Path]:
    return installed.workspace_path, config.data_path / "user-workspaces" / installed.workspace_id


def _render_package_confirmation(st, config, manager, view, installed) -> bool:
    from local_doc_output.phase_b.packages import verify_ldospkg

    pending = st.session_state.get(_PACKAGE_CONFIRMATION_KEY)
    if pending is None:
        return False
    old = pending["old"]
    current = next((item for item in installed if item.package_id == pending["package_id"]), None)
    if (None if current is None else current.package_identity) != old:
        st.session_state.pop(_PACKAGE_CONFIRMATION_KEY, None)
        return False
    retained, clear, agreed = None, False, True
    with st.container(border=True):
        if old is not None:
            st.warning(f"“{current.display_name}”新版的处理方式或输入文件夹已经改变，旧数据不能直接沿用。新版从空白开始，输入文件要重新放入。请选择原工作区怎么处理。")
            workspace, intake = _workspace_folders(config, current)
            for folder in (workspace, intake):
                if folder.is_dir():
                    st.code(str(folder), language=None)
            clear = st.radio("原工作区", (_KEEP_ORIGINAL, _CLEAR_ORIGINAL), key="package-confirm-original") == _CLEAR_ORIGINAL
            if clear:
                counts = [sum(path.is_file() for path in folder.rglob("*")) if folder.is_dir() else 0
                          for folder in (intake / "inputs", workspace / "outputs" / "current")]
                st.error(f"会删除“{current.display_name}”上面两个文件夹里的全部内容：输入文件 {counts[0]} 份、已保存的结果 {counts[1]} 份（包括你自己改过的），"
                         "以及累计数据、历史和备份。删除后不能恢复，需要留的请先复制出来。")
                agreed = st.checkbox("我确认这些内容都不要了", key="package-confirm-clear")
            label = "清空并更新" if clear else "更新"
        else:
            st.warning("找到多份内容不同的旧工作区。请选择要沿用的一份。")
            retained = st.selectbox("沿用的旧工作区", pending["workspace_ids"], index=None,
                                    format_func=lambda value: str(manager.workspaces_root / value))
            label = "使用所选工作区安装"
        if st.button(label, key="package-confirm-continue",
                     disabled=not view.workspace_stable_idle or not agreed or (old is None and retained is None)):
            try:
                source = Path(pending["source"])
                verified = verify_ldospkg(source)
                if verified.package_identity != pending["artifact"]:
                    raise ValueError("功能安装文件已变化，请重新选择。")
            except (PhaseBError, ValueError, OSError):
                st.session_state.pop(_PACKAGE_CONFIRMATION_KEY, None)
                st.error("功能安装文件已变化或无法读取，请重新选择。")
            else:
                _apply_settings_package(st, config, manager, source, verified, installed_item=current,
                                        fresh_start_for=old, clear_original=clear, retained_workspace_id=retained)
        if st.button("取消", key="package-confirm-cancel"):
            st.session_state.pop(_PACKAGE_CONFIRMATION_KEY, None)
            st.rerun()
    return True


def _render_package_settings(st, config: AppConfig, manager, view) -> None:
    from local_doc_output.phase_b.packages import verify_ldospkg
    from local_doc_output_app.app import _stage_package

    from local_doc_output_app.config import local_package_artifacts
    bundled, package_problems = (), ()
    try:
        bundled, package_problems = local_package_artifacts(config.bundle_path)
    except (PhaseBError, ValueError, OSError):
        package_problems = ("无法读取随应用自带的功能目录，请检查应用安装目录是否完整。",)
    for problem in package_problems:
        st.warning(problem)
    from local_doc_output.phase_b.packages import _semver_compare
    installed = manager.list_installed()
    active_id = view.active_package_id
    if _render_package_confirmation(st, config, manager, view, installed):
        return
    updates = {item.package_id: row for item in installed for row in bundled
               if row["package_id"] == item.package_id
               and _semver_compare(row["package_version"], item.package_version) > 0}
    for index, item in enumerate(installed):
        enabled = item.package_id == active_id
        update_label = (f" · 可更新至 {html.escape(updates[item.package_id]['package_version'])}"
                        if item.package_id in updates else "")
        with st.container(border=True, key=f"ldos_feature_{'enabled' if enabled else 'idle'}_{index}"):
            copy, actions = st.columns((7, 3))
            with copy:
                st.markdown(
                    f'<div class="ldos-feature-name">{html.escape(item.display_name)}'
                    f'<span class="ldos-pill {"on" if enabled else ""}">{"启用中" if enabled else "未启用"}</span></div>'
                    f'<div class="ldos-feature-desc">版本 {html.escape(item.package_version)}{update_label} · 文件与历史记录保留在本机</div>',
                    unsafe_allow_html=True,
                )
            with actions:
                with st.container(
                    horizontal=True,
                    horizontal_alignment="right",
                    vertical_alignment="center",
                    key=f"ldos_package_actions_{index}",
                ):
                    if not enabled and st.button(
                        "启用",
                        key=f"activate:{item.package_id}",
                        disabled=not view.workspace_stable_idle,
                        type="tertiary",
                    ):
                        try:
                            manager.activate(item.package_id)
                            st.rerun()
                        except Exception as exc:
                            st.error(_ordinary_error_copy(exc, context="package"))
                    if st.button(
                        "检查更新",
                        key=f"update:{item.package_id}",
                        disabled=not view.workspace_stable_idle,
                        type="tertiary",
                    ):
                        st.session_state[_PACKAGE_UPLOAD_TARGET_KEY] = item.package_id
                        st.rerun()
                    with st.popover(
                        "移除",
                        key=f"remove:{item.package_id}",
                        disabled=not view.workspace_stable_idle,
                        type="tertiary",
                    ):
                        st.write(f"移除“{item.display_name}”后，已保存的文件和历史记录仍会保留。")
                        replacements = [value for value in installed if value.package_id != item.package_id]
                        replacement = None
                        if enabled and replacements:
                            replacement_ids = [value.package_id for value in replacements]
                            replacement = st.selectbox(
                                "移除后启用",
                                replacement_ids,
                                key=f"replacement:{item.package_id}",
                                format_func=lambda value: next(
                                    entry.display_name for entry in replacements if entry.package_id == value
                                ),
                            )
                        confirmation = st.checkbox(
                            "确认移除并保留数据",
                            key=f"confirm:{item.package_id}",
                        )
                        if st.button(
                            "确认移除",
                            key=f"uninstall:{item.package_id}",
                            disabled=not confirmation,
                            type="primary",
                        ):
                            try:
                                guard_package_uninstall(manager, item.package_id)
                                manager.uninstall(
                                    item.package_id,
                                    confirm_preserve_data=True,
                                    replacement_package_id=replacement,
                                )
                                st.session_state.pop(_PACKAGE_UPLOAD_TARGET_KEY, None)
                                st.rerun()
                            except Exception as exc:
                                st.error(_ordinary_error_copy(exc, context="package"))

    if bundled:
        with st.expander("从随应用提供的功能中安装或更新", expanded=not installed or bool(updates)):
            selected_index = st.selectbox("自带功能", range(len(bundled)),
                format_func=lambda index: f"{bundled[index]['display_name']} · {bundled[index]['package_version']}",
                key="bundled-package")
            row = bundled[selected_index]
            if st.button("安装或更新所选功能", key="install-bundled", disabled=not view.workspace_stable_idle):
                try:
                    source = config.bundle_path / row["path"]
                    from local_doc_output.phase_b.workspaces import ensure_regular_file
                    ensure_regular_file(config.bundle_path, source)
                    verified = verify_ldospkg(source)
                    if (verified.manifest.package_id != row["package_id"]
                            or verified.manifest.package_version != row["package_version"]
                            or ("package_identity" in row and verified.package_identity != row["package_identity"])
                            or ("manifest_identity" in row and verified.manifest_identity != row["manifest_identity"])):
                        raise ValueError("bundled package identity differs")
                    current = next((item for item in installed if item.package_id == row["package_id"]), None)
                    _apply_settings_package(st, config, manager, source, verified, installed_item=current)
                except Exception as exc:
                    st.error(_ordinary_error_copy(exc, context="package"))

    if not installed:
        st.info("尚未安装功能。")
    with st.container(horizontal=True, key="ldos_package_install_toggle"):
        if st.button("＋ 安装新功能", key="install-new-package"):
            st.session_state[_PACKAGE_UPLOAD_TARGET_KEY] = "new"
            st.rerun()

    target = st.session_state.get(_PACKAGE_UPLOAD_TARGET_KEY)
    if type(target) is not str or not target:
        return
    target_item = next((item for item in installed if item.package_id == target), None)
    panel_title = "安装新功能" if target == "new" else f"更新 {target_item.display_name if target_item else '功能'}"
    with st.container(border=True, key="ldos_package_upload_panel"):
        st.markdown(f"#### {html.escape(panel_title)}")
        artifact = st.file_uploader(
            "选择功能安装文件（.ldospkg）",
            type=("ldospkg",),
            key=f"package-upload:{target}",
            help="请选择功能安装文件（.ldospkg）。",
        )
        if artifact is not None:
            try:
                staged = _stage_package(config.data_path, artifact)
                verified = verify_ldospkg(staged)
            except Exception as exc:
                st.error(_ordinary_error_copy(exc, context="package"))
            else:
                installed_ids = {item.package_id for item in installed}
                selected_id = verified.manifest.package_id
                target_matches = target == "new" or selected_id == target
                if not target_matches:
                    st.warning("所选文件不是这个功能的更新安装文件，请重新选择。")
                else:
                    label = "更新功能" if selected_id in installed_ids else "安装新功能"
                    if st.button(label, type="primary", key=f"apply-package:{target}"):
                        current = next((item for item in installed if item.package_id == selected_id), None)
                        _apply_settings_package(st, config, manager, staged, verified, installed_item=current)
        if st.button("取消", key=f"cancel-package:{target}", type="tertiary"):
            st.session_state.pop(_PACKAGE_UPLOAD_TARGET_KEY, None)
            st.rerun()


def _dependency_status_text(config: AppConfig, tool: str) -> str:
    from local_doc_output_app.required_tools import ready_status
    return ready_status(config, tool)


def _dependency_idle(config: AppConfig, view) -> None:
    from local_doc_output_app.maintenance import transaction_path, handoff_path
    if (str(view.run_state).upper() != "IDLE"
            or (view.active_manifest is not None and not view.workspace_stable_idle)):
        raise dependencies.DependencyError("请先完成当前处理，再设置文件转换工具。")
    if any(path.exists() or path.is_symlink() for path in (transaction_path(config), handoff_path(config))):
        raise dependencies.DependencyError("应用维护还没结束，请先完成上次恢复，再设置文件转换工具。")


def _complete_dependency_operation(st, config: AppConfig, view, operation) -> None:
    if (operation is None or not operation.done.is_set() or not operation.bind_requested
            or operation.save_attempted or operation.error or operation.result is None):
        return
    try:
        _dependency_idle(config, view)
    except dependencies.DependencyError:
        return  # Recheck at the next normal idle cycle, never persist from the worker.
    operation.save_attempted = True
    try:
        dependencies.commit_operation(config, operation)
        operation.saved = True
        _clear_preflight_gate(st.session_state)
        st.success("工具已配置。" + ("请退出并重新启动应用，使新路径生效。" if operation.tool in dependencies.pending_tools(config) else "现在可以返回工作页面处理文件。"))
    except dependencies.DependencyError as exc:
        operation.save_error = str(exc)


def _render_dependency_progress(st, operation) -> None:
    """This fragment only reads progress/sets a cancellation Event, never writes files."""
    @st.fragment(run_every=1.0)
    def progress():
        st.subheader("正在配置文件转换工具")
        st.info(operation.message)
        if operation.target:
            st.code(operation.target, language="text")
        if st.button("取消本次配置", key="native-cancel"):
            operation.cancel.set()
        if operation.cancel.is_set():
            st.warning("正在取消，请等待当前步骤结束。原有设置不受影响。")
        if operation.done.is_set():
            st.rerun()  # Full application rerun: saving must reacquire the normal lock.
    progress()


def _render_dependency_settings(st, config: AppConfig, view) -> None:
    from local_doc_output_app.required_tools import LABELS
    st.markdown('<div class="ldos-settings-group"><h2>必需文件转换工具</h2>'
                '<p>安装程序会自动准备并核对以下文件转换工具。</p></div>', unsafe_allow_html=True)
    for name in dependencies.TOOLS:
        st.write(f"{LABELS[name]}：{_dependency_status_text(config, name)}")
    st.caption("如显示缺失或异常，请退出应用，重新运行安装包中的“安装与修复文档本地输出.cmd”。")


def _render_dependency_maintenance(st, config: AppConfig) -> None:
    with st.expander("文件转换工具信息", expanded=False):
        saved = dependencies.read_bindings(config)
        for name, record in saved.records.items():
            st.text(f"{name}: {record['executable']}")
        if saved.error:
            st.error(saved.error)


def _render_reference_directory_settings(st, config: AppConfig, view) -> None:
    from local_doc_output_app.reference_inputs import reference_directory_declarations
    from local_doc_output_app.app import _show_error

    declarations = reference_directory_declarations(view.active_manifest)
    if not declarations:
        return
    st.markdown('<div class="ldos-settings-group"><h2>固定参考文件夹</h2></div>', unsafe_allow_html=True)
    with st.container(border=True):
        values = dict(config.reference_directories)
        for declaration in declarations:
            key = declaration["key"]
            values[key] = st.text_input(
                declaration["label"],
                value=values.get(key, ""),
                key="reference-directory:" + key,
                help="填写电脑上文件夹的完整路径。只有在本次勾选引用时才会读取里面的文件，修改后下次处理生效，不会改动原文件。",
            )
        if st.button("保存参考文件夹", key="save-reference-directories"):
            try:
                save_config(replace(config, reference_directories=values))
                _clear_preflight_gate(st.session_state)
                st.success("参考文件夹已保存，下次处理生效。")
            except Exception as exc:
                _show_error(exc)


def _render_settings(st, config: AppConfig, manager, view) -> None:
    from local_doc_output_app.app import _open_local_path, _show_error

    _page_heading(st, "设置", "功能、智能服务和保存位置。")
    with st.container(border=True):
        st.markdown('<div class="ldos-panel-title">状态信息</div>', unsafe_allow_html=True)
        _render_settings_status(st, config, view)

    st.markdown(
        '<div class="ldos-settings-group"><h2>功能</h2>'
        '<p>切换或移除功能会保留已保存文件和历史。</p></div>',
        unsafe_allow_html=True,
    )
    _render_package_settings(st, config, manager, view)
    _render_reference_directory_settings(st, config, view)
    from local_doc_output_app.source_import_view import render_settings_section
    render_settings_section(st, manager, view)

    st.markdown(
        '<div class="ldos-settings-group"><h2>智能服务</h2>'
        '<p>处理文件时使用的智能服务。密钥只保存在这台电脑的系统凭据管理器里，应用不保存、不显示密钥。</p></div>',
        unsafe_allow_html=True,
    )
    with st.container(border=True):
        # A development fixture is not a choice for end users. Preserve it in
        # an explicitly configured test session until that session changes it.
        provider = config.provider
        st.write("服务类型：" + ("本机固定响应（测试）" if provider == "fixed-response" else "在线智能服务"))
        if provider != "fixed-response":
            provider = "openai-compatible"
        model = st.text_input("首选模型", value=config.model,
                              help="填写服务商提供的模型名称，保存后下次处理生效。")
        fallback_model = st.text_input("备用模型", value=config.fallback_model,
            help="首选模型暂时不可用时自动尝试一次；留空则不使用备用模型。更换服务时请填写该服务支持的名称。")
        endpoint = config.provider_endpoint
        reference = config.credential_reference
        # Keep valid existing endpoint-specific parameters, but no user-facing
        # tuning is needed. A zero legacy budget is enabled by this explicit save.
        config = validate_config(asdict(config))
        budget = config.provider_call_budget
        with st.expander("高级请求设置", expanded=False):
            automatic_concurrency = st.checkbox("使用功能推荐值", value=config.model_concurrency is None, key="model-concurrency-auto")
            recommended = recommended_model_concurrency(
                replace(config, provider=provider, model=model), view.active_manifest)
            concurrency = st.number_input("同时处理数量", min_value=1, max_value=MAX_MODEL_CONCURRENCY,
                                          value=recommended if automatic_concurrency else (config.model_concurrency or recommended),
                                          step=1, disabled=automatic_concurrency,
                                          key=(f"model-concurrency-recommended-{recommended}" if automatic_concurrency
                                               else "model-concurrency-manual"),
                                          help="同时发出的智能服务请求数，通常保持推荐值即可；调大不一定更快。")
            preference = getattr(view.active_manifest, "execution_preferences", None)
            if (automatic_concurrency and preference and endpoint == preference["endpoint"]
                    and model != preference["model"]):
                st.caption(f"沿用本功能建议的同时处理上限（{recommended} 个）；当前模型尚未经过多路测试，可取消推荐值后自行调整。")
            limit_wait = st.checkbox("限制单次等待时间", value=config.provider_timeout_seconds is not None, key="model-limit-wait",
                                     help="不勾选时，每次最多等 15 分钟；有的功能自己定了更合适的时间，按功能的来。")
            timeout = None
            if limit_wait:
                timeout = st.number_input("单次请求最长等待（秒）", min_value=1.0, max_value=900.0,
                                          value=float(config.provider_timeout_seconds or 600.0), step=30.0)
            automatic_budget = st.checkbox("自动设置调用上限", value=budget is None)
            if automatic_budget:
                budget = None
            else:
                budget = int(st.number_input("本次处理最多允许的实际请求数", min_value=0,
                                            value=0 if budget is None else budget, step=1,
                                            help="首选与备用请求分别计数；0 表示不允许调用。"))
        endpoint = st.text_input("服务接口地址", value=endpoint,
            help="已预填火山引擎地址。使用其他服务或专用地址时，可直接修改。")
        reference = st.text_input(
            "密钥在系统中的名称（不是密钥）",
            value=reference,
            help="例如 windows-credential:local-doc-output-app/ai。不要填写密钥本身。",
        )
        candidate = replace(
            config,
            provider=provider,
            provider_endpoint=endpoint,
            model=model,
            fallback_model=fallback_model,
            credential_reference=reference,
            provider_call_budget=budget,
            provider_timeout_seconds=None if timeout is None else float(timeout),
            model_concurrency=None if automatic_concurrency else int(concurrency),
            workbook_visuals=True,
        )
        if st.button("保存设置"):
            try:
                save_config(candidate)
                _clear_preflight_gate(st.session_state)
                st.success("设置已保存，下次处理生效。")
            except Exception as exc:
                _show_error(exc)

    st.markdown(
        '<div class="ldos-settings-group"><h2>保存位置</h2>'
        '<p>项目文档、输入、正式结果和历史数据都保存在这台电脑的以下位置。</p></div>',
        unsafe_allow_html=True,
    )
    with st.container(border=True):
        st.text_input("应用数据文件夹", value=str(config.data_path), disabled=True)

    from local_doc_output_app.archive_io import ARCHIVE_ROOT_CAPABILITY
    manifest = view.active_manifest
    if config.archive_root or (manifest is not None and ARCHIVE_ROOT_CAPABILITY in manifest.required_kernel_capabilities):
        st.markdown(
            '<div class="ldos-settings-group"><h2>归档根目录</h2>'
            '<p>物流费用汇总从这个文件夹读取各物流功能归档的结果。各功能结果页的“归档”按钮会把正式结果按月份放到这里。可以是与财务共享的同步文件夹。只用单个功能、不做物流费用汇总的，可以不设置。</p></div>',
            unsafe_allow_html=True,
        )
        with st.container(border=True):
            archive_root_value = st.text_input(
                "归档根目录",
                value=config.archive_root,
                key="settings-archive-root",
                help="填写归档结果存放的位置，物流费用汇总会从这里读取明细。",
            )
            if st.button("保存归档根目录", key="save-archive-root"):
                try:
                    save_config(replace(config, archive_root=archive_root_value))
                    _clear_preflight_gate(st.session_state)
                    st.success("归档根目录已保存，下次处理和归档生效。")
                except Exception as exc:
                    _show_error(exc)

    st.markdown('<div class="ldos-settings-group"><h2>应用</h2></div>', unsafe_allow_html=True)
    with st.container(border=True):
        st.markdown(
            '<div class="ldos-kv-list">'
            f'<div class="ldos-kv-row"><span class="ldos-kv-key">当前版本</span><span class="ldos-kv-val">{APP_VERSION}</span></div>'
            f'<div class="ldos-kv-row"><span class="ldos-kv-key">安装路径</span><span class="ldos-kv-val"><span class="ldos-path">{html.escape(str(config.bundle_path))}</span></span></div>'
            '</div>',
            unsafe_allow_html=True,
        )
        app_actions = st.columns((1, 1, 3))
        if app_actions[0].button("打开安装文件夹", use_container_width=True):
            try:
                _open_local_path(config.bundle_path)
            except Exception as exc:
                _show_error(exc)
        if app_actions[1].button("应用维护", use_container_width=True):
            _go_to_page(st, "maintenance")
            st.rerun()
        st.caption("卸载应用会保留文件和历史。")

    _render_dependency_settings(st, config, view)


def _support_payload(config: AppConfig, snapshot: MaintenanceSnapshot, launcher) -> bytes:
    """Serialize only the immutable maintenance snapshot; never re-query Phase B."""

    payload = {
        "schema_version": "ldos-technical-support-summary:v1",
        "app_id": "local-doc-output-app",
        "app_version": APP_VERSION,
        "runtime_version": RUNTIME_VERSION,
        "launcher": asdict(launcher),
        "package": None if snapshot.package is None else {
            "package_id": snapshot.package.package_id,
            "package_version": snapshot.package.package_version,
            "package_identity": snapshot.package.package_identity,
            "manifest_identity": snapshot.package.manifest_identity,
            "workspace_id": snapshot.package.workspace_id,
        },
        "run_state": snapshot.run_state,
        "control_home": str(config.control_path),
        "data_home": str(config.data_path),
        "export_home": str(config.export_path),
        "contains_business_content": False,
        "contains_credentials": False,
    }
    return (json.dumps(payload, ensure_ascii=False, sort_keys=True, indent=2) + "\n").encode("utf-8")


_ACTIVITY_TITLE_DISPLAY = {
    "运行已提交": "处理已保存",
    "运行已处置": "处理已结束",
    "结算记录": "保存与收尾记录",
}
_ACTIVITY_STATUS_DISPLAY = {
    "COMMITTED": "已保存",
    "DISCARDED": "已放弃",
    "FAILED": "未完成",
    "FAILED_CLOSED": "已关闭失败记录",
    "RECOVERED": "已恢复",
    "RECOVERING": "正在恢复",
    "RECOVERY_FAILED": "恢复未完成",
    "SETTLED": "已完成收尾",
    "SUCCEEDED": "已完成",
    "INSTALLED": "已安装",
    "UPDATED": "已更新",
    "UNINSTALLED": "已移除",
}


_ACTIVITY_WORKSPACE_DETAIL_RE = re.compile(r"工作项目 (.+) · ([A-Z_]+)")
_ACTIVITY_RUN_DETAIL_RE = re.compile(r"运行 ([^\s·]+) · ([A-Z_]+)")


def _display_activity_event(event) -> tuple[str, str, str]:
    """Map persisted legacy activity labels for display without altering stored records."""
    title = _ACTIVITY_TITLE_DISPLAY.get(event.title, event.title)
    status_key = str(event.status).upper()
    status = _ACTIVITY_STATUS_DISPLAY.get(status_key, str(event.status))
    detail = str(event.detail)
    workspace_match = _ACTIVITY_WORKSPACE_DETAIL_RE.fullmatch(detail)
    if workspace_match is not None:
        workspace_name, raw_code = workspace_match.groups()
        detail = f"工作区 {workspace_name} · {_ACTIVITY_STATUS_DISPLAY.get(raw_code, raw_code)}"
    else:
        run_match = _ACTIVITY_RUN_DETAIL_RE.fullmatch(detail)
        if run_match is not None:
            _run_id, raw_code = run_match.groups()
            detail = f"处理记录 · {_ACTIVITY_STATUS_DISPLAY.get(raw_code, raw_code)}"
    return title, status, detail


def _render_maintenance(st, config: AppConfig, manager, snapshot: MaintenanceSnapshot) -> None:
    from local_doc_output.phase_b.runtime import PhaseBKernel

    # The runtime claim used to build ``snapshot`` has already been explicitly
    # released.  Launcher reads, JSON serialization, rendering and every
    # recovery action therefore execute with no display claim held.
    current = launcher_status(config)
    support_data = _support_payload(config, snapshot, current)
    _render_settlement_diagnostics(st, manager)
    _render_operation_diagnostics(st, config)
    _render_dependency_maintenance(st, config)
    _page_heading(st, "技术维护", "查看应用运行状态、下载处理记录（供维护人员排查），或处理异常中断恢复。", technical=True)
    package = snapshot.package
    app_status = "运行正常" if current.running and current.healthy else "需要检查"
    package_label = "尚未启用" if package is None else f"{package.package_id}@{package.package_version}"
    health = check_health(config)
    healthy_items = sum(1 for item in health.items if item.ready)
    credential = next((item for item in health.items if item.item_id == "credential_reference"), None)
    events = collect_activity(config.control_path, config.data_path / "workspaces")
    cards = (
        ("应用健康", app_status, f"{healthy_items}/{len(health.items)} 项本机检查就绪"),
        (
            "智能服务",
            _service_name(config.provider),
            f"模型 {config.model or '未设置'} · 密钥名称{'已填写' if credential and credential.ready else '未填写'}",
        ),
        ("当前功能", package_label, f"当前状态：{_friendly_run_state(snapshot.run_state)}（{snapshot.run_state}）"),
        (
            "保存位置",
            "应用数据 · 工作区 · 正式输出",
            "程序设置、业务数据和导出副本分开存放，互不影响" if health.ready else "请展开下方核对各文件夹状态",
        ),
        ("处理记录（供维护人员排查）", f"最近记录 {len(events)} 条", "失败原因与操作记录只保留在本机，方便维护人员排查"),
        ("应用维护", f"当前版本 {APP_VERSION}", "卸载应用；换版使用完整安装包"),
    )
    st.markdown(
        '<div class="ldos-tech-grid">'
        + "".join(
            f'<div class="ldos-tech-card"><strong>{html.escape(title)}</strong>'
            f'<p>{html.escape(primary)}</p><p>{html.escape(secondary)}</p></div>'
            for title, primary, secondary in cards
        )
        + '</div>',
        unsafe_allow_html=True,
    )

    with st.expander("应用健康与保存位置", expanded=False):
        st.caption("列出程序、设置、数据和导出文件夹是否正常；仅用于排查问题，不会改动你的文件。")
        for item in health.items:
            st.markdown(f"**{'✓' if item.ready else '!' } {item.item_id}**")
            st.caption(item.detail)
        st.code(
            f"control_home={config.control_path}\n"
            f"data_home={config.data_path}\n"
            f"export_home={config.export_path}\n"
            f"app_bundle_root={config.bundle_path}",
            language="text",
        )

    with st.expander("运行状态与处理记录（供维护人员排查）", expanded=bool(package and snapshot.run_state != "IDLE")):
        st.caption("以下为当前应用的运行状态、功能版本标识和近期处理记录（供维护人员核对版本与排查故障），不会影响你的业务文件。")
        st.json(asdict(current))
        if package is None:
            st.caption("尚未启用任何功能，因此当前没有对应的功能记录、报告或历史位置。")
        else:
            st.code(
                f"package={package.package_id}@{package.package_version}\n"
                f"package_identity={package.package_identity}\n"
                f"manifest_identity={package.manifest_identity}\n"
                f"workspace_id={package.workspace_id}\n"
                f"run_state={snapshot.run_state}\n"
                f"reports={package.reports_path}\n"
                f"history={package.history_path}\n"
                f"manager_reports={snapshot.manager_reports_path}",
                language="text",
            )
        if not events:
            st.caption("暂无近期记录。")
        for event in events[:20]:
            display_title, display_status, display_detail = _display_activity_event(event)
            st.markdown(f"**{display_title}** · `{display_status}`")
            st.caption(f"{_beijing_time_text(event.occurred_at)} · {display_detail}")

    with st.expander("异常恢复（供维护人员使用）", expanded=snapshot.run_state in {"RECOVERY_REQUIRED", "IDENTITY_UNCONFIRMED", "RECOVERING"}):
        st.caption("只有在安装或更新功能、保存或放弃结果时意外中断，才需要点击下方按钮继续收尾；不会覆盖你已确认的正式文件。")
        c1, c2 = st.columns(2)
        if c1.button("继续未完成的功能安装或更新", use_container_width=True):
            manager.resume_pending_lifecycle()
            st.success("功能安装与更新中断检查已完成。")
            st.rerun()
        if c2.button("继续未完成的保存或放弃收尾", disabled=package is None, use_container_width=True):
            try:
                result = PhaseBKernel(manager).resume_pending_settlement()
                if result is None:
                    st.info("当前没有未完成的保存或放弃收尾；这不代表其他异常已经解决。")
                else:
                    st.info("已检查收尾进度，请点击下方按钮刷新查看是否还有待处理步骤。")
            except Exception as exc:
                from local_doc_output.phase_b.errors import operational_diagnostic, user_failure_message
                diagnostic = operational_diagnostic(exc, component="transaction", stage="SETTLING")
                st.error(user_failure_message(diagnostic))
                st.code(json.dumps(diagnostic, ensure_ascii=False, indent=2), language="json")
            if st.button("刷新恢复状态", key="refresh-settlement-maintenance"):
                st.rerun()

    with st.expander("维护信息摘要与应用卸载", expanded=False):
        st.caption("这份文件只包含应用版本、路径和状态信息，不含业务文件内容和密钥，可放心发给维护人员排查问题。")
        st.download_button(
            "下载维护信息摘要",
            data=support_data,
            file_name="LDOS_SUPPORT_SUMMARY.json",
            mime="application/json",
            use_container_width=True,
        )
        st.caption("更换应用版本：退出并卸载旧应用，再解压完整安装包。设置和文件保留。")
        st.code(
            "停止文档本地输出.cmd\n"
            "卸载文档本地输出.cmd",
            language="text",
        )


def _footer(st, config: AppConfig, *, active_manifest: Any = None) -> None:
    user_guide = _footer_user_guide(config, active_manifest=active_manifest)
    with st.container(key="ldos_footer"):
        with st.expander("帮助与使用说明", expanded=False):
            if user_guide is not None:
                guide_tab, intro, configuration, steps, questions = st.tabs(
                    ("本功能使用指南", "应用说明", "配置方法", "操作说明", "常见问题")
                )
                with guide_tab:
                    _render_plain_report(st, user_guide)
            else:
                intro, configuration, steps, questions = st.tabs(
                    ("应用说明", "配置方法", "操作说明", "常见问题")
                )
            with intro:
                st.markdown(
                    "本应用在这台电脑上整理输入材料、生成待确认结果，并在你确认后保存正式文件和历史记录。如当前功能需要智能服务，处理所需内容会按你在“设置”中填写的服务发送。\n"
                    "\n"
                    "安装文件夹中的说明分为两类：整个应用的安装、设置、通用操作与排障请看“应用指南”；各功能的详细说明在安装文件夹“功能指南包”（可先看“00_功能一览.pdf”找到对应文件夹）。"
                )
            with configuration:
                st.markdown(
                    "在“设置”页完成一次性准备：安装并启用功能、设置智能服务、查看保存位置，以及按需设置归档根目录。\n"
                    "\n"
                    "首次安装已预填火山引擎的服务接口地址、首选模型和备用模型。已有设置会保留，接口地址和模型均可修改，备用模型留空即可停用。\n"
                    "\n"
                    "**设置智能服务密钥（只做一次）**\n"
                    "\n"
                    "1. 按键盘 Windows 键，输入“凭据”，打开“管理 Windows 凭据”。\n"
                    "2. 点“Windows 凭据”，再点“添加普通凭据”（不是“添加 Windows 凭据”）。\n"
                    "3. “Internet 地址或网络地址”填 local-doc-output-app/ai。“用户名”随便填，例如 ai。“密码”粘贴服务商给你的密钥，点“确定”。\n"
                    "4. 回到本应用“设置”页，“密钥在系统中的名称（不是密钥）”保持 windows-credential:local-doc-output-app/ai，点“保存设置”。\n"
                    "\n"
                    "详细图文见安装文件夹“应用指南”里的《智能服务配置图文指南》。\n"
                    "\n"
                    "在“设置”未显示归档根目录时，也可在结果页点击“归档”，按提示就地设置。\n"
                    "\n"
                    "需要使用结果页的“归档”按钮或汇总归档明细的功能时，请在“设置 → 归档根目录”填写并保存归档文件夹路径。LibreOffice 和 PDF 图片转换工具由安装文件夹里的“安装与修复文档本地输出.cmd”自动准备并核对。"
                )
            with steps:
                st.markdown(
                    "**放入材料** 工作页展开“导入材料”，核对来源文件夹和起始日期，再点“导入”取得新增或改过的文件。也可以展开“手动添加文件（拖入或选择）”，在“添加到”选好类别后添加。没有导入卡片的功能，在“检查工作区”点“打开”进入输入文件夹放入材料。\n"
                    "\n"
                    "**开始处理与核对**：按页面提示填选本功能选项后点击“点我干活”（同一批再次运行时为“重新生成”）。生成后先看重要提醒，再看一般提示，逐个点“打开检查”对照原件核对。\n"
                    "\n"
                    "**确认保存或重做**：核对无误后关闭已打开的正式结果文件，按需勾选要保存的条目或目的，点击“确认并保存”。未确认的文件还不是正式结果；需要改材料时，点“放弃本次结果”不会改动之前保存的正式文件，改好后再重新处理。\n"
                    "\n"
                    "**查看结果与归档**：在“结果”页点击“打开”或“打开输出文件夹”使用正式文件；需要按月归档整理时点击“归档”并确认；在“历史版本与恢复”可只读查看、复制副本或按提示恢复历史备份。\n"
                    "\n"
                    "**切换功能**：先保存或放弃本次未确认结果，再到“设置 → 功能”点击另一功能的“启用”；之前保存的文件和历史记录都会保留。"
                )
            with questions:
                st.markdown(
                    "**“点我干活”按钮不能点？** 查看按钮上方的提示，补齐缺少的材料、必填选项、归档根目录或智能服务设置，点“刷新文件列表”后再开始。\n"
                    "\n"
                    f"**手动添加时文件旁出现红色错误图标？** 请查看上传框上方写明的可传格式（且单个文件不超过 {MAX_MATERIAL_BYTES // (1024 * 1024)} MB），核对格式后重新添加。\n"
                    "\n"
                    "**一直在处理是不是卡住了？** 大份文件或扫描图片识别需要更长时间，页面会一直显示当前阶段和已用时。不想等了，点“停止本次处理”，再重新处理即可；不要直接关机或结束程序。如果处理到一半应用被关掉，重新打开后页面会提示上次没有完成，点“返回检查文件”就能重新处理，输入文件都还在。\n"
                    "\n"
                    "**提示缺少转换工具？** 先点击页面底部“退出应用”，再运行安装文件夹里的“安装与修复文档本地输出.cmd”；程序会复用电脑上已可用的工具，只补齐缺失项。\n"
                    "\n"
                    "**找不到刚才生成的文件？** 先到“工作”页确认是否已点击“确认并保存”；保存成功后到“结果”页核对当前启用的功能与处理时间。\n"
                    "\n"
                    "**更新功能时提示“旧数据不能直接沿用”？** 新版从空白开始，输入文件要重新放入；原工作区可以选择保留不动，或全部清空。清空会删除其中的输入文件、已保存的结果、累计数据和历史，不能恢复。其他更新失败可把维护信息摘要和处理记录交给开发人员。\n"
                    "\n"
                    "**卸载或更新应用时提示要先恢复上一次维护？** 按提示双击给出的完整路径中的“恢复维护.cmd”，完成后再试。若提示安装文件夹正被其他程序使用，请关闭打开该文件夹或其文件的程序后，按提示继续。\n"
                    "\n"
                    "**保存时提示关闭占用文件的 Excel？** 关掉刚才用“打开检查”打开的结果文件（包括 WPS），再点重试。\n"
                    "\n"
                    "**设置页的“导入来源文件夹”是做什么的？** 为需要导入的材料指定一个或多个文件夹。原单和更新资料须填起始日期，参考资料可不填，不填就不限日期。填了日期只导入从当天起修改过的文件。\n"
                    "\n"
                    "**遇到报错自己解决不了怎么办？** 点击顶部“技术维护”页，展开“处理记录（供维护人员排查，含检查阶段失败记录）”（保存或放弃出错时同时展开“保存、放弃与恢复的处理记录”），勾选出问题那几次点“下载选中的记录”，再展开“维护信息摘要与应用卸载”点“下载维护信息摘要”，连同发生时间、所用功能和报错截图交给开发人员。\n"
                    "\n"
                    "**想查某个具体功能怎么用？** 各功能的详细说明在安装文件夹“功能指南包”中，每套都包含图文指南、详细使用说明、规则与字段参考和虚构练习样例。\n"
                    "\n"
                    "**如何启动和完全退出？** 启动请双击安装文件夹中的“启动文档本地输出.cmd”。关闭浏览器标签页不会停止应用；完全退出请点击页面底部“退出应用”，或运行“停止文档本地输出.cmd”。"
                )
        st.markdown(
            f'<div class="ldos-footer-line"><span>工作文件、正式结果与历史记录保存在本机。</span>'
            f'<span>应用版本 {APP_VERSION} · 保存位置：{html.escape(str(config.data_path))}</span></div>'
            '<span class="ldos-signature">by Aper</span>',
            unsafe_allow_html=True,
        )


def _footer_user_guide(config: AppConfig, *, active_manifest: Any = None) -> str | None:
    if active_manifest is not None:
        guide = getattr(active_manifest, "user_guide", None)
        return guide if type(guide) is str and guide.strip() else None
    data_path = getattr(config, "data_path", None)
    if not isinstance(data_path, Path):
        return None
    try:
        if not data_path.is_dir():
            return None
        lifecycle_path = data_path / "package_lifecycle_transaction.json"
        if lifecycle_path.exists() or lifecycle_path.is_symlink():
            return None
        active_path = data_path / "active_package.json"
        if not active_path.exists() and not active_path.is_symlink():
            return None
        from local_doc_output.phase_b.manifest import read_phase_b_manifest
        from local_doc_output.phase_b.workspaces import ensure_regular_file, read_stable_json

        active = read_stable_json(active_path, root=data_path)
        if active.get("schema_version") != "phase-b-active-package:v1":
            return None
        package_id = active.get("package_id")
        package_version = active.get("package_version")
        if any(
            type(part) is not str or not part or part in {".", ".."} or "/" in part or "\\" in part
            for part in (package_id, package_version)
        ):
            return None
        packages_root = data_path / "packages"
        spec_path = packages_root / package_id / package_version / "content" / "spec_package.json"
        resolved_spec = ensure_regular_file(packages_root, spec_path, must_exist=True)
        manifest = read_phase_b_manifest(resolved_spec)
        if manifest.package_id != package_id or manifest.package_version != package_version:
            return None
        return manifest.user_guide
    except (OSError, ValueError, TypeError, PhaseBError):
        return None


def _render_workspace_management(st, config: AppConfig, *, original_config=None, startup_error=None):
    from local_doc_output_app.workspace_management import switch_workspace, migrate_workspace
    from local_doc_output_app.config import config_path
    from local_doc_output_app.app import _open_local_path
    st.subheader("工作区管理")
    st.caption("当前保存位置")
    st.code(str(config.data_path), language=None)
    st.caption("这里保存已安装的功能、输入材料、正式结果和历史记录。选择已有位置不会移动文件；全新开始会保留原位置的文件，但不会自动带入之前的累计历史。")
    if startup_error:
        st.warning("原设置无法读取，当前只显示临时设置。选择成功后才保存新设置，并保留原配置副本。")
    if st.button("打开显示位置" if startup_error else "打开原位置", key="workspace-open-original"):
        try:
            _open_local_path(config.data_path)
        except (OSError, ValueError) as error:
            st.error("原位置无法打开，请核对路径和磁盘连接。")
    st.download_button("下载工作区处理记录", data=json.dumps({
        "data_home": str(config.data_path), "control_home": str(config.control_path),
        "startup_error": startup_error, "application_version": APP_VERSION,
    }, ensure_ascii=False, indent=2), file_name="工作区处理记录.json", mime="application/json")
    operation = st.radio("操作", ("选择已有工作区", "在新位置全新开始", "复制并迁移工作区"), key="workspace-operation")
    location = st.text_input("保存位置文件夹完整路径", key="workspace-location")
    from local_doc_output_app.execution import current_execution
    operations = (current_execution(config), dependencies.current_operation(config))
    busy = any(op is not None and not op.done.is_set() for op in operations)
    if busy:
        st.info("正在处理或安装，当前可查看工作区，完成后再切换。")
    if operation == "复制并迁移工作区":
        st.info("会把原位置的文件完整复制到新位置后再切换，原位置的文件会保留。迁移前请先保存并关闭正在打开的文件；未保存的旧结果和失败记录会先自动结束，未完成的操作不会带入新位置。")
    acknowledged = st.checkbox("已核对目标位置；原工作区保留，全新开始不自动带入累计历史。", key="workspace-confirm")
    if st.button("核对并切换", key="workspace-switch", disabled=not acknowledged or busy):
        try:
            # Capture the rendered version, not a newly loaded config after clicking.
            if operation == "复制并迁移工作区":
                selected = migrate_workspace(config, location, expected_config_bytes=original_config)
            else:
                selected = switch_workspace(config, location, create=operation == "在新位置全新开始",
                                            expected_config_bytes=original_config)
            os.environ[DATA_HOME_ENV] = str(selected.data_path)
        except Exception as error:
            st.error(_ordinary_error_copy(error, context="application"))
        else:
            st.success("已切换，原工作区与设置副本已保留。可在设置中安装或选择功能。")
            _go_to_page(st, "settings")
            st.rerun()


def _render_desktop_cycle(st, config: AppConfig, page: str) -> None:
    """Short page operations; an active worker is observed without taking its lock."""
    from local_doc_output_app.execution import current_execution
    from local_doc_output_app.lifecycle import ApplicationLifecycleBusy
    if page not in {item[0] for item in PAGE_DEFINITIONS}:
        raise ValueError("page is invalid")
    missing_retained_root = config.data_location_confirmed and not config.data_path.is_dir()
    if page == "workspace" or missing_retained_root:
        if missing_retained_root:
            st.warning("原工作区位置不可用，未创建替代目录。请检查磁盘连接，或选择已有工作区／在新位置开始。")
        from local_doc_output_app.config import config_path
        path = config_path(config.control_path)
        _render_workspace_management(st, config, original_config=path.read_bytes() if path.exists() else None)
        return
    from local_doc_output_app.manual_report_backups import monitor_home
    backup_warning = monitor_home(config.data_path)
    if backup_warning:
        st.warning(backup_warning)
    operation = current_execution(config)
    if operation is not None and not operation.done.is_set():
        _render_execution_progress(st, config, operation)
        if page == "maintenance":
            _render_operation_diagnostics(st, config)
        return
    try:
        with application_lifecycle_lock(config.control_path, timeout_seconds=0.0):
            from local_doc_output_app.instance import exit_pending
            if exit_pending():
                st.info("退出请求已提交，请稍候。")
                return
            dependency_operation = dependencies.current_operation(config)
            if dependency_operation is not None and not dependency_operation.done.is_set():
                _render_dependency_progress(st, dependency_operation)
                return
            if page == "maintenance":
                manager, snapshot = _maintenance_context_locked(config)
                _render_maintenance(st, config, manager, snapshot)
                return
            manager, view, services, authorization = _runtime_context_locked(config)
            from local_doc_output_app.manual_report_backups import monitor_view
            backup_warning = monitor_view(view)
            if backup_warning:
                st.warning(backup_warning)
            _complete_dependency_operation(st, config, view, dependency_operation)
            if page in {"work", "results"}:
                _render_settlement_notice(st, manager, view, config=config)
            if page == "work":
                _render_work(st, config, manager, view, services, authorization)
            elif page == "results":
                _render_results(st, config, manager, view, services, authorization)
            else:
                _render_settings(st, config, manager, view)
    except ApplicationLifecycleBusy:
        st.info("正在执行另一项操作，请稍候。")
        if st.button("刷新状态", key="refresh-busy"):
            st.rerun()



def _render_execution_progress(st, config: AppConfig, operation) -> None:
    from local_doc_output_app.feedback import stage_copy
    @st.fragment(run_every=1.0)
    def progress():
        value = operation.snapshot()
        stopping = operation.stop_requested.is_set()
        st.info("正在停止本次处理，请稍候" if stopping else stage_copy(value.get("stage")))
        st.caption(f"已用时 {_clock_text(value['elapsed_ms'] / 1000)}")
        # Kept above the changing lines below, so a refresh does not close the open panel.
        if not stopping and value.get("stage") != "AWAITING_INPUT":
            with st.popover("停止本次处理"):
                st.write("停止后这次不会生成结果；输入文件和之前保存的文件都不会改动，之后可以重新处理。")
                st.button("确认停止", key="confirm-stop", type="primary", on_click=operation.stop_requested.set)
        st.caption(f"本次共 {value.get('material_count', 0)} 份文件。")
        attempts = value.get("attempts", [])
        completed = {row.get("group_id") or row.get("request_identity") for row in attempts
                     if row.get("outcome") == "succeeded"}
        active = {row.get("group_id") or row.get("request_identity") for row in attempts
                  if row.get("outcome") == "in_flight"}
        if attempts:
            st.caption(f"已完成 {len(completed)} 项处理，正在处理 {len(active)} 项。")
        upper = value.get("estimate_upper_ms")
        if upper is not None and value["elapsed_ms"] <= upper:
            st.caption(f"预计总用时 {_clock_text(value['estimate_lower_ms'] / 1000)}–{_clock_text(upper / 1000)}。")
        elif upper is not None:
            st.caption("本次用时已超过近期参考范围，仍在处理，请留意当前阶段。")
        if operation.support_write_failed:
            st.warning("本次处理记录未能完整保存。如果后续处理失败，请联系维护人员。")
        if operation.done.is_set():
            st.rerun()
    progress()


def _render_latest_operation_failure(st, config: AppConfig, view) -> None:
    from local_doc_output_app.feedback import read_observations, failure_copy
    from local_doc_output_app.execution import current_execution
    operation = current_execution(config)
    try:
        values = read_observations(config.control_path)
    except (OSError, ValueError):
        values = ()
    latest = next((item for item in values if item.get("package_id") == view.active_package_id), None)
    if latest is not None and latest.get("stage") == "STOPPED" and str(view.run_state).upper() == "IDLE":
        st.info("上次处理已停止，没有生成结果；输入文件和之前保存的文件都没有改动，可以重新处理。")
    if latest is not None and latest.get("diagnostic") and (
            latest.get("run_id") is None or latest.get("run_id") == view.run_id):
        if latest.get("run_id") is None or _run_safe_failure(view, view.run_id) is None:
            previous = str(view.run_state).upper() == "IDLE"
            prefix = "上次处理未完成：" if previous else ""
            st.warning(prefix + failure_copy(latest["diagnostic"]))
            if previous:
                st.caption("可以重新处理；上次的处理记录已保留在技术维护页。")
        if str(view.run_state).upper() != "IDLE":
            st.caption("如果仍无法解决，请到技术维护页下载本次处理记录并交给维护人员排查。")
    if operation is not None and operation.done.is_set() and operation.support_write_failed:
        st.warning("上次的处理记录未能完整保存，请结合当前结果查看；这不代表你放入的材料有问题。")


def _package_display_name_map(config: AppConfig) -> dict[str, str]:
    """Dynamically map package_id to display_name from installed and bundled packages."""
    names: dict[str, str] = {}
    try:
        from local_doc_output_app.config import local_package_artifacts

        bundled, _ = local_package_artifacts(config.bundle_path)
        for row in bundled:
            package_id = row.get("package_id")
            display_name = row.get("display_name")
            if isinstance(package_id, str) and package_id and isinstance(display_name, str) and display_name:
                names[package_id] = display_name
    except (PhaseBError, ValueError, OSError, TypeError, AttributeError):
        pass
    try:
        from local_doc_output.phase_b.packages import PhaseBPackageManager

        for item in PhaseBPackageManager(config.data_path).list_installed():
            if item.package_id and item.display_name:
                names[item.package_id] = item.display_name
    except (PhaseBError, ValueError, OSError, TypeError, AttributeError):
        pass
    return names


def _operation_package_label(record: Mapping[str, object], package_names: Mapping[str, str]) -> str:
    package_id = record.get("package_id")
    if isinstance(package_id, str) and package_id:
        return package_names.get(package_id, package_id)
    return "未启用功能"


def _render_operation_diagnostics(st, config: AppConfig) -> None:
    from local_doc_output_app.backup_reports import _unique_labels
    from local_doc_output_app.feedback import read_observations, observation_bytes, stage_copy
    with st.expander("处理记录（供维护人员排查，含检查阶段失败记录）", expanded=False):
        try:
            records = read_observations(config.control_path)
        except (OSError, ValueError):
            st.warning("处理记录暂时无法读取。")
            return
        if not records:
            st.caption("暂无处理记录。")
            return
        package_names = _package_display_name_map(config)
        option_labels = _unique_labels(
            range(len(records)),
            lambda index: (
                f"{_beijing_time_text(records[index].get('started_at'))} · "
                f"{_operation_package_label(records[index], package_names)} · "
                f"{stage_copy(records[index].get('stage'))} · "
                f"{str(records[index].get('operation_id', ''))[:8]}"
            ),
        )
        items = [
            {
                "key": records[index]["operation_id"],
                "label": option_labels[index],
                "file_name": f"LDOS_OPERATION_{records[index]['operation_id']}.json",
                "data": (lambda rec=records[index]: observation_bytes(rec)),
            }
            for index in range(len(records))
        ]
        _render_diagnostic_batch_selector(
            st,
            prefix="operation-diagnostic",
            items=items,
            caption="勾选要导出的记录即可一次打包下载，供维护人员排查故障。只包含处理阶段、所用工具与模型、文件夹位置、状态、耗时和脱敏后的错误原因，不含你的文件内容和智能服务回答。",
            download_key="download-operation-diagnostic",
        )


def _render_data_location_choice(st, config: AppConfig) -> bool:
    if not needs_data_location_choice(config):
        return False
    st.subheader("选择保存位置")
    st.caption("输入、结果和历史记录将保存在这里。")
    location = st.text_input("工作数据文件夹", value=str(config.data_path))
    submit = st.button("确认保存位置", type="primary")
    if submit:
        try:
            with application_lifecycle_lock(config.control_path):
                selected = choose_data_location(config, location)
            # The launcher pins the initial location in its child environment.
            # Refresh it now so the next Streamlit rerun uses the user's choice.
            os.environ[DATA_HOME_ENV] = str(selected.data_path)
        except (OSError, ValueError) as exc:
            st.error("该位置无法使用，请选择其他文件夹。" if isinstance(exc, OSError) else str(exc))
        else:
            st.rerun()
    return True


def main() -> None:
    import streamlit as st

    ensure_instance_server_from_environment()
    st.set_page_config(page_title="AI 数据工具箱", page_icon="📄", layout="wide", initial_sidebar_state="collapsed")
    _css(st)
    from local_doc_output_app.workspace_management import load_startup_config
    config, original_config, startup_error = load_startup_config()
    current = "workspace" if startup_error else route_from_query(st.query_params)
    page = _navigation(st, current)
    try:
        if startup_error or page == "workspace":
            _render_workspace_management(st, config, original_config=original_config, startup_error=startup_error)
        elif not _render_data_location_choice(st, config):
            _render_desktop_cycle(st, config, page)
    except Exception as exc:
        st.error(_ordinary_error_copy(exc, context="application"))
        _render_workspace_management(st, config, original_config=original_config)
    _footer(st, config)
    @st.fragment(run_every=30)
    def exit_control():
        from local_doc_output_app.execution import current_execution
        from local_doc_output_app.instance import exit_page_url, exit_pending
        operation = current_execution(config)
        dependency_operation = dependencies.current_operation(config)
        busy = any(op is not None and not op.done.is_set() for op in (operation, dependency_operation))
        if busy or exit_pending():
            st.button("退出应用", key="exit-application", disabled=True,
                      help="正在处理或安装。请等它完成，或先停止本次处理，再退出。")
        elif (exit_url := exit_page_url(config)) is not None:
            st.markdown(f'<a href="{exit_url}" target="_self" '
                        'style="display:inline-block;padding:7px 13px;border:1px solid #d9ddd1;'
                        'border-radius:7px;color:#18342a;background:white;text-decoration:none">'
                        '退出应用</a>', unsafe_allow_html=True)
        else:
            st.caption("完全退出请使用安装目录中的“停止文档本地输出”。")
    exit_control()


if __name__ == "__main__":
    main()
