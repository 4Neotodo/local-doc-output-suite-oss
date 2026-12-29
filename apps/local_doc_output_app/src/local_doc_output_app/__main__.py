"""Desktop command surface plus the preserved Phase B Streamlit entry."""

from __future__ import annotations

import argparse
import json
import os
import sys
from dataclasses import asdict, replace
from pathlib import Path
from typing import Sequence

from .config import AppConfigError, environment_overrides, load_config, executing_suite_root, validate_retained_roots
from .launcher import LOOPBACK_HOST, LauncherError, launch, status, stop
from .lifecycle import application_lifecycle_lock
from .maintenance import (MaintenanceError, MaintenanceRenameBlocked, resume_pending_maintenance, uninstall_application,
                          prepare_external_maintenance, run_external_maintenance)


def streamlit_argv(extra_arguments: tuple[str, ...] = ()) -> list[str]:
    """Preserve the existing Phase B console contract for adjacent regression tests."""
    if type(extra_arguments) is not tuple or any(type(item) is not str for item in extra_arguments):
        raise TypeError("extra_arguments must be a tuple of strings")
    app_path = Path(__file__).with_name("app.py").resolve()
    return ["streamlit", "run", str(app_path), *extra_arguments]


def desktop_argv(*, port: int, extra_arguments: tuple[str, ...] = ()) -> list[str]:
    if type(port) is not int or not 1024 <= port <= 65535:
        raise ValueError("port is invalid")
    if type(extra_arguments) is not tuple or any(type(item) is not str for item in extra_arguments):
        raise TypeError("extra_arguments must be a tuple of strings")
    desktop = Path(__file__).with_name("desktop.py").resolve()
    return [
        "streamlit", "run", str(desktop),
        "--server.address", LOOPBACK_HOST,
        "--server.port", str(port),
        "--server.headless", "true",
        "--browser.gatherUsageStats", "false",
        "--server.fileWatcherType", "none",
        *extra_arguments,
    ]


def phase_b_main() -> None:
    """Run the preserved Phase B UI under the same outer application lock."""

    from streamlit.web import cli as streamlit_cli

    config = environment_overrides(load_config())
    with application_lifecycle_lock(config.control_path):
        sys.argv = streamlit_argv(tuple(sys.argv[1:]))
        streamlit_cli.main()


def _parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="ldos-app", description="文档本地输出桌面入口")
    commands = parser.add_subparsers(dest="command")
    install = commands.add_parser("install", help="安装或修复必需转换工具，转换检查通过后完成安装")
    install.add_argument("--tools-dir", action="append", type=Path, default=[],
                         help="补充现有工具目录，可重复指定；不修改设置页")
    commands.add_parser("start", help="启动或连接本地应用")
    commands.add_parser("resume", help="连接并继续上次工作")
    commands.add_parser("config", help="打开配置与技术维护页")
    commands.add_parser("status", help="显示本地应用状态")
    commands.add_parser("stop", help="安全停止已记录的本地应用")
    update = commands.add_parser("update", help="已停用；换版请使用完整安装包")
    update.add_argument("--bundle", type=Path)
    uninstall = commands.add_parser("uninstall", help="卸载应用文件并保留用户数据")
    uninstall.add_argument("--confirm", default="")
    prepare = commands.add_parser("prepare-maintenance", help="内部：核对并复制外置维护环境，不替换应用")
    prepare.add_argument("--operation", choices=("update", "uninstall"), required=True)
    prepare.add_argument("--bundle", type=Path)
    prepare.add_argument("--confirm", default="")
    prepare.add_argument("--target", type=Path)
    worker = commands.add_parser("maintenance-worker", help="内部：从固定外置维护副本执行或恢复")
    worker.add_argument("--root", type=Path, required=True)
    worker.add_argument("--bootstrap-sha256", required=True)
    worker.add_argument("--cancel", action="store_true")
    return parser


def _config():
    config = environment_overrides(load_config())
    validate_retained_roots(config)
    if executing_suite_root() is None:
        resume_pending_maintenance(config)
    return config


def main(argv: Sequence[str] | None = None) -> int:
    parser = _parser()
    arguments = parser.parse_args(argv)
    command = arguments.command or "start"
    if command == "update" or (command == "prepare-maintenance" and arguments.operation == "update"):
        print("应用换版请先退出并卸载旧应用，再使用新版完整安装包。原有设置和业务文件会保留；各项功能仍在设置页单独更新。",
              file=sys.stderr, flush=True)
        return 2
    if command in {"start", "resume", "config"}:
        print("正在准备应用……", file=sys.stderr, flush=True)
    if command in {"prepare-maintenance", "maintenance-worker"}:
        reconfigure = getattr(sys.stderr, "reconfigure", None)
        if reconfigure is not None:
            reconfigure(encoding="utf-8")
    try:
        if command == "maintenance-worker":
            os.chdir(arguments.root)
            if hasattr(sys.stdout, "reconfigure"):
                sys.stdout.reconfigure(encoding="utf-8")
            receipt = run_external_maintenance(arguments.root, arguments.bootstrap_sha256, cancel=arguments.cancel)
            print(json.dumps(asdict(receipt), ensure_ascii=False, sort_keys=True, indent=2))
            return 3 if receipt.result.endswith("CLEANUP_PENDING") else (2 if receipt.result == "ROLLED_BACK" else 0)
        startup_error = None
        if command in {"start", "resume", "config"}:
            from .workspace_management import load_startup_config
            config, _, startup_error = load_startup_config()
            if startup_error is None:
                config = _config()
            else:
                validate_retained_roots(config)
        else:
            config = _config()
        if command == "prepare-maintenance":
            maintenance_source = None
            if arguments.target is not None:
                maintenance_source = executing_suite_root()
                if maintenance_source is None:
                    raise MaintenanceError("请从完整新版安装包运行旧版卸载入口。")
                config = replace(config, app_bundle_root=str(arguments.target.absolute()))
            pointer = prepare_external_maintenance(config, operation=arguments.operation,
                                                   bundle_path=arguments.bundle, confirmation=arguments.confirm,
                                                   maintenance_source=maintenance_source)
            try:
                print(json.dumps(pointer, ensure_ascii=True, sort_keys=True), flush=True)
            except (OSError, UnicodeError):
                recovery = json.dumps(str(config.control_path / "maintenance" / "恢复维护.cmd"), ensure_ascii=True)
                print("ERROR: MAINTENANCE_POINTER_OUTPUT_FAILED; handoff may already be reserved. "
                      "Run the existing recovery entry " + recovery + "; do not delete pending/handoff.", file=sys.stderr)
                return 2
            return 0
        if command == "install":
            from .required_tools import ensure_required_tools
            if status(config).running:
                raise LauncherError("请先退出应用，再运行安装与修复。")
            with application_lifecycle_lock(config.control_path):
                ensure_required_tools(config, progress=lambda message: print(message, flush=True),
                                      search_roots=tuple(arguments.tools_dir))
            print("安装成功：两项必需工具均已通过实际转换检查。", flush=True)
            return 0
        if command in {"start", "resume", "config"}:
            if startup_error is None and executing_suite_root() is not None and not status(config).running:
                from .required_tools import ensure_required_tools
                with application_lifecycle_lock(config.control_path):
                    ensure_required_tools(config, progress=lambda message: print(message, file=sys.stderr, flush=True))
            record = launch(config, resume=command == "resume", entry="workspace" if startup_error else ("settings" if command == "config" else None))
            print(record.url)
            return 0
        if command == "status":
            current = status(config)
            print(json.dumps(asdict(current), ensure_ascii=False, sort_keys=True, indent=2))
            return 0 if current.running and current.healthy else 1
        if command == "stop":
            print(stop(config).detail)
            return 0
        if command == "uninstall":
            receipt = uninstall_application(config, confirmation=arguments.confirm)
            print(json.dumps(asdict(receipt), ensure_ascii=False, sort_keys=True, indent=2))
            return 3 if receipt.result.endswith("CLEANUP_PENDING") else 0
        parser.error(f"unknown command: {command}")
    except MaintenanceRenameBlocked as exc:
        # PowerShell 5.1 将重定向的标准错误包装为 ErrorRecord；弹窗只读工作进程的标准输出。
        print(str(exc), file=sys.stdout if command == "maintenance-worker" else sys.stderr, flush=True)
        return exc.exit_code
    except (AppConfigError, LauncherError, MaintenanceError, OSError, ValueError) as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2


def start_main() -> None:
    raise SystemExit(main(["start"]))


def resume_main() -> None:
    raise SystemExit(main(["resume"]))


def config_main() -> None:
    raise SystemExit(main(["config"]))


def update_main() -> None:
    raise SystemExit(main(["update", *sys.argv[1:]]))


def uninstall_main() -> None:
    raise SystemExit(main(["uninstall", *sys.argv[1:]]))


if __name__ == "__main__":
    raise SystemExit(main())
