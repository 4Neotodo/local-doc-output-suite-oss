"""Authenticated loopback singleton launcher, reconnect, status, and safe stop."""

from __future__ import annotations

import hashlib
import json
import os
import secrets
import signal
import socket
import subprocess
import sys
import time
import urllib.error
import urllib.request
import webbrowser
from dataclasses import asdict, dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Callable, Sequence

from .config import (APP_ID, AppConfig, validate_application_bundle_root, validate_retained_roots,
                     bundle_identity, SUITE_IDENTITY_SCHEMA, executing_suite_root)
from .instance import (
    INSTANCE_APP_ID_ENV,
    INSTANCE_COMMAND_SHA_ENV,
    INSTANCE_PATH,
    INSTANCE_PORT_ENV,
    INSTANCE_UI_PORT_ENV,
    INSTANCE_SCHEMA,
    INSTANCE_TOKEN_ENV,
    InstanceIdentity,
    canonical_loopback_origin,
    process_creation_identity,
    verify_instance_identity,
)
from .lifecycle import ApplicationLifecycleBusy, application_lifecycle_lock

LOOPBACK_HOST = "127.0.0.1"
LAUNCH_RECORD_SCHEMA = "ldos-desktop-launch-record:v3"
PORT_PROBE_COUNT = 40
STREAMLIT_HEALTH_PATH = "/_stcore/health"
MAX_HANDSHAKE_BYTES = 16 * 1024
STOP_FINAL_RECONCILIATION_SECONDS = 2.0


class LauncherError(RuntimeError):
    """The local application process cannot be started or controlled safely."""


@dataclass(frozen=True, slots=True)
class LaunchRecord:
    schema_version: str
    app_id: str
    pid: int
    process_creation_identity: str
    port: int
    health_port: int
    url: str
    started_at: str
    command_sha256: str
    instance_token: str


@dataclass(frozen=True, slots=True)
class LauncherStatus:
    running: bool
    healthy: bool
    pid: int | None
    port: int | None
    url: str | None
    detail: str


@dataclass(frozen=True, slots=True)
class StopResult:
    stopped: bool
    detail: str


def _utc_now() -> str:
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat()


def _desktop_script() -> Path:
    return Path(__file__).with_name("desktop.py").resolve()


def record_path(config: AppConfig) -> Path:
    return config.control_path / "launcher.json"


def _stable_bytes(value: object) -> bytes:
    return (json.dumps(value, ensure_ascii=False, sort_keys=True, indent=2) + "\n").encode("utf-8")


def _command(config: AppConfig, port: int) -> tuple[str, ...]:
    return (
        sys.executable,
        *(("-I", "-B") if executing_suite_root() is not None else ("-B",)),
        "-m",
        "local_doc_output_app.streamlit_host",
        "--server.address",
        LOOPBACK_HOST,
        "--server.port",
        str(port),
        "--server.headless",
        "true",
        "--browser.gatherUsageStats",
        "false",
        "--server.fileWatcherType",
        "none",
    )


def _command_identity(command: Sequence[str]) -> str:
    return hashlib.sha256("\0".join(command).encode("utf-8")).hexdigest()


def _write_record(config: AppConfig, record: LaunchRecord) -> None:
    path = record_path(config)
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.parent.is_symlink() or path.is_symlink():
        raise LauncherError("launcher record path is indirect")
    temporary = path.with_name(f".{path.name}.{os.getpid()}.tmp")
    if temporary.exists() or temporary.is_symlink():
        raise LauncherError("launcher temporary record already exists")
    try:
        with temporary.open("xb") as stream:
            stream.write(_stable_bytes(asdict(record)))
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temporary, path)
        try:
            os.chmod(path, 0o600)
        except OSError:
            pass
    finally:
        temporary.unlink(missing_ok=True)


def _read_record(config: AppConfig) -> LaunchRecord | None:
    path = record_path(config)
    if not path.exists():
        return None
    if path.is_symlink() or not path.is_file():
        raise LauncherError("launcher record is indirect")
    try:
        value = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, UnicodeError, json.JSONDecodeError) as exc:
        raise LauncherError("launcher record is unreadable") from exc
    if type(value) is not dict or set(value) != set(LaunchRecord.__dataclass_fields__):
        raise LauncherError("launcher record fields are invalid")
    if value["schema_version"] != LAUNCH_RECORD_SCHEMA or value["app_id"] != APP_ID:
        raise LauncherError("launcher record identity is invalid")
    if type(value["pid"]) is not int or value["pid"] <= 0:
        raise LauncherError("launcher pid is invalid")
    for key in ("port", "health_port"):
        if type(value[key]) is not int or not 1024 <= value[key] <= 65535:
            raise LauncherError(f"launcher {key} is invalid")
    for key in ("process_creation_identity", "url", "started_at", "command_sha256", "instance_token"):
        if type(value[key]) is not str or not value[key]:
            raise LauncherError(f"launcher {key} is invalid")
    if len(value["command_sha256"]) != 64 or len(value["instance_token"]) < 32:
        raise LauncherError("launcher cryptographic identity is invalid")
    if value["health_port"] == value["port"]:
        raise LauncherError("launcher ports must be distinct")
    try:
        expected_url = canonical_loopback_origin(value["port"])
    except ValueError as exc:
        raise LauncherError("launcher UI origin is invalid") from exc
    if value["url"] != expected_url:
        raise LauncherError("launcher URL is not the canonical signed loopback origin")
    return LaunchRecord(**value)


def _pid_exists(pid: int) -> bool:
    if os.name == "nt":
        try:
            process_creation_identity(pid)
        except OSError:
            return False
        return True
    try:
        os.kill(pid, 0)
    except ProcessLookupError:
        return False
    except PermissionError:
        return True
    except OSError:
        return False
    return True




def _owned_process_alive(record: LaunchRecord) -> bool:
    if os.name == "nt":
        import ctypes

        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        SYNCHRONIZE = 0x00100000
        PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
        WAIT_OBJECT_0 = 0x00000000
        WAIT_TIMEOUT = 0x00000102
        handle = kernel32.OpenProcess(
            SYNCHRONIZE | PROCESS_QUERY_LIMITED_INFORMATION,
            False,
            record.pid,
        )
        if not handle:
            return False
        try:
            creation = ctypes.c_uint64()
            exit_time = ctypes.c_uint64()
            kernel = ctypes.c_uint64()
            user = ctypes.c_uint64()
            if not kernel32.GetProcessTimes(
                handle,
                ctypes.byref(creation),
                ctypes.byref(exit_time),
                ctypes.byref(kernel),
                ctypes.byref(user),
            ):
                return False
            if record.process_creation_identity != f"windows-filetime:{creation.value}":
                return False
            wait_result = kernel32.WaitForSingleObject(handle, 0)
            if wait_result == WAIT_OBJECT_0:
                return False
            if wait_result == WAIT_TIMEOUT:
                return True
            return True
        finally:
            kernel32.CloseHandle(handle)

    if not _pid_exists(record.pid):
        return False
    try:
        return process_creation_identity(record.pid) == record.process_creation_identity
    except OSError:
        return False


def _wait_for_owned_process_exit(record: LaunchRecord, *, timeout_seconds: float) -> bool:
    deadline = time.monotonic() + max(0.0, timeout_seconds)
    while _owned_process_alive(record):
        remaining = deadline - time.monotonic()
        if remaining <= 0:
            return False
        time.sleep(min(0.1, remaining))
    return True


def _terminate_owned_process(record: LaunchRecord) -> None:
    """Signal exactly the authenticated process object, never a reused PID."""

    if os.name == "nt":
        import ctypes

        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        PROCESS_TERMINATE = 0x0001
        PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
        handle = kernel32.OpenProcess(
            PROCESS_TERMINATE | PROCESS_QUERY_LIMITED_INFORMATION,
            False,
            record.pid,
        )
        if not handle:
            raise LauncherError("authenticated application process handle is unavailable")
        try:
            creation = ctypes.c_uint64()
            exit_time = ctypes.c_uint64()
            kernel = ctypes.c_uint64()
            user = ctypes.c_uint64()
            if not kernel32.GetProcessTimes(
                handle,
                ctypes.byref(creation),
                ctypes.byref(exit_time),
                ctypes.byref(kernel),
                ctypes.byref(user),
            ) or record.process_creation_identity != f"windows-filetime:{creation.value}":
                raise LauncherError("process identity changed before termination")
            if not kernel32.TerminateProcess(handle, 0):
                raise LauncherError("could not terminate the authenticated application process")
        finally:
            kernel32.CloseHandle(handle)
        return

    pidfd_open = getattr(os, "pidfd_open", None)
    pidfd_send_signal = getattr(signal, "pidfd_send_signal", None)
    if pidfd_open is None or pidfd_send_signal is None:
        raise LauncherError("safe process-object signalling is unavailable on this platform")
    try:
        descriptor = pidfd_open(record.pid, 0)
    except OSError as exc:
        raise LauncherError("authenticated application process handle is unavailable") from exc
    try:
        if process_creation_identity(record.pid) != record.process_creation_identity:
            raise LauncherError("process identity changed before termination")
        pidfd_send_signal(descriptor, signal.SIGTERM, None, 0)
    except OSError as exc:
        raise LauncherError("could not signal the authenticated application process") from exc
    finally:
        os.close(descriptor)


def _streamlit_healthy(port: int, *, timeout: float = 0.4) -> bool:
    try:
        with urllib.request.urlopen(f"http://{LOOPBACK_HOST}:{port}{STREAMLIT_HEALTH_PATH}", timeout=timeout) as response:
            return response.status == 200
    except (OSError, urllib.error.URLError):
        return False


def _instance_identity(record: LaunchRecord, *, timeout: float = 0.4) -> InstanceIdentity | None:
    try:
        with urllib.request.urlopen(f"http://{LOOPBACK_HOST}:{record.health_port}{INSTANCE_PATH}", timeout=timeout) as response:
            data = response.read(MAX_HANDSHAKE_BYTES + 1)
        if len(data) > MAX_HANDSHAKE_BYTES:
            return None
        value = json.loads(data.decode("ascii", errors="strict"))
        if type(value) is not dict or set(value) != set(InstanceIdentity.__dataclass_fields__):
            return None
        return InstanceIdentity(**value)
    except (OSError, UnicodeError, urllib.error.URLError, json.JSONDecodeError, TypeError):
        return None


def _authenticated(record: LaunchRecord) -> bool:
    if not _pid_exists(record.pid):
        return False
    try:
        creation = process_creation_identity(record.pid)
    except OSError:
        return False
    if creation != record.process_creation_identity:
        return False
    identity = _instance_identity(record)
    return identity is not None and verify_instance_identity(
        identity,
        token=record.instance_token,
        app_id=record.app_id,
        pid=record.pid,
        creation=record.process_creation_identity,
        command_sha256=record.command_sha256,
        ui_port=record.port,
        health_port=record.health_port,
    ) and _streamlit_healthy(record.port)


def _available_ports(preferred: int) -> tuple[int, int]:
    available: list[int] = []
    for port in range(preferred, min(65535, preferred + PORT_PROBE_COUNT) + 1):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as probe:
            probe.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            try:
                probe.bind((LOOPBACK_HOST, port))
            except OSError:
                continue
            available.append(port)
            if len(available) == 2:
                return available[0], available[1]
    raise LauncherError("two free loopback ports are unavailable in the controlled range")


def _startup_identity(record: LaunchRecord, *, require_ui: bool = True) -> InstanceIdentity | None:
    """Authenticate the real interpreter behind a Windows venv redirector."""

    if not _owned_process_alive(record):
        return None
    identity = _instance_identity(record)
    if identity is None:
        return None
    try:
        actual_creation = process_creation_identity(identity.pid)
    except OSError:
        return None
    if actual_creation != identity.process_creation_identity:
        return None
    if not verify_instance_identity(
        identity,
        token=record.instance_token,
        app_id=record.app_id,
        pid=identity.pid,
        creation=identity.process_creation_identity,
        command_sha256=record.command_sha256,
        ui_port=record.port,
        health_port=record.health_port,
    ):
        return None
    if require_ui and not _streamlit_healthy(record.port):
        return None
    return identity


def _wait_startup_identity(record: LaunchRecord, *, deadline_seconds: float = 20.0) -> InstanceIdentity | None:
    deadline = time.monotonic() + deadline_seconds
    while time.monotonic() < deadline:
        identity = _startup_identity(record)
        if identity is not None:
            return identity
        time.sleep(0.1)
    return None


def _entry_url(base: str, *, resume: bool, entry: str | None) -> str:
    query = []
    if resume:
        query.append("resume=1")
    if entry:
        query.append(f"page={entry}")
    return base if not query else base + "?" + "&".join(query)


def status(config: AppConfig | None = None) -> LauncherStatus:
    if config is None:
        from .config import environment_overrides, load_config

        config = environment_overrides(load_config())
    record = _read_record(config)
    if record is None:
        return LauncherStatus(False, False, None, None, None, "应用未启动")
    pid_alive = _pid_exists(record.pid)
    owned = pid_alive and _authenticated(record)
    if owned:
        return LauncherStatus(True, True, record.pid, record.port, canonical_loopback_origin(record.port), "已验证的应用实例正在本机回环地址运行")
    if pid_alive:
        return LauncherStatus(False, False, record.pid, record.port, None, "启动记录与当前进程/端口实例不匹配；不会聚焦或终止该进程")
    return LauncherStatus(False, False, record.pid, record.port, None, "记录中的进程已结束")


def launch(
    config: AppConfig,
    *,
    resume: bool = False,
    entry: str | None = None,
    browser_open: Callable[[str], object] = webbrowser.open,
) -> LaunchRecord:
    validate_retained_roots(config)
    try:
        with application_lifecycle_lock(config.control_path):
            validate_application_bundle_root(
                config.bundle_path,
                retained_roots=(config.control_path, config.data_path, config.export_path),
            )
            from .maintenance import transaction_path, handoff_path, read_installed_suite_inventory, _hide_legacy_start_aliases, retire_missing_installation_maintenance
            if retire_missing_installation_maintenance(config):
                print("旧安装已不存在，维护记录已保留。正在继续启动……", file=sys.stderr, flush=True)
            if any(path.exists() or path.is_symlink() for path in (transaction_path(config), handoff_path(config))):
                raise LauncherError(f"maintenance is pending; use {config.control_path / 'maintenance' / '恢复维护.cmd'}")
            if bundle_identity(config.bundle_path).get("schema_version") == SUITE_IDENTITY_SCHEMA:
                identity, inventory = read_installed_suite_inventory(config.bundle_path)
                if _hide_legacy_start_aliases(config.bundle_path, identity, inventory):
                    print("兼容启动入口暂时无法隐藏；应用仍可正常使用。", file=sys.stderr)
            current = _read_record(config)
            if current is not None and _authenticated(current):
                browser_open(_entry_url(canonical_loopback_origin(current.port), resume=resume, entry=entry))
                return current
            if current is not None:
                # A stale/tampered/reused PID record owns only this control file.
                # It never authorizes signalling an unknown process.
                record_path(config).unlink(missing_ok=True)
            print("正在启动应用，请稍候……", file=sys.stderr, flush=True)
            port, health_port = _available_ports(config.preferred_port)
            command = _command(config, port)
            command_sha = _command_identity(command)
            token = secrets.token_hex(32)
            environment = os.environ.copy()
            environment.update(
                {
                    "LDOS_APP_CONTROL_HOME": str(config.control_path),
                    "LDOS_PHASE_B_HOME": str(config.data_path),
                    "LDOS_APP_EXPORT_HOME": str(config.export_path),
                    "LDOS_APP_BUNDLE_ROOT": str(config.bundle_path),
                    INSTANCE_TOKEN_ENV: token,
                    INSTANCE_PORT_ENV: str(health_port),
                    INSTANCE_UI_PORT_ENV: str(port),
                    INSTANCE_COMMAND_SHA_ENV: command_sha,
                    INSTANCE_APP_ID_ENV: APP_ID,
                }
            )
            cache = config.control_path / "runtime-cache"
            from .config import _has_indirect_component
            if _has_indirect_component(cache):
                raise LauncherError("runtime cache path is indirect")
            cache.mkdir(parents=True, exist_ok=True)
            environment.update({"TEMP": str(cache), "TMP": str(cache), "PYTHONDONTWRITEBYTECODE": "1",
                                "XDG_CACHE_HOME": str(cache), "NUMBA_CACHE_DIR": str(cache / "numba"),
                                "GIT_PYTHON_REFRESH": "quiet"})
            # The external maintenance copy imports launcher but never this new-launch branch.
            from .dependencies import child_environment
            environment = child_environment(config, environment)
            creationflags = getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0) if os.name == "nt" else 0
            process = subprocess.Popen(
                command,
                cwd=str(config.control_path),
                env=environment,
                stdin=subprocess.DEVNULL,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                close_fds=True,
                creationflags=creationflags,
            )
            try:
                creation = process_creation_identity(process.pid)
            except OSError as exc:
                process.terminate()
                raise LauncherError("process creation identity could not be established") from exc
            base_url = canonical_loopback_origin(port)
            bootstrap_record = LaunchRecord(
                LAUNCH_RECORD_SCHEMA,
                APP_ID,
                process.pid,
                creation,
                port,
                health_port,
                base_url,
                _utc_now(),
                command_sha,
                token,
            )
            identity = _wait_startup_identity(bootstrap_record)
            if identity is None:
                authenticated_sidecar = _startup_identity(bootstrap_record, require_ui=False)
                try:
                    if authenticated_sidecar is None:
                        process.terminate()
                    else:
                        _terminate_owned_process(
                            LaunchRecord(
                                LAUNCH_RECORD_SCHEMA,
                                APP_ID,
                                authenticated_sidecar.pid,
                                authenticated_sidecar.process_creation_identity,
                                port,
                                health_port,
                                base_url,
                                bootstrap_record.started_at,
                                command_sha,
                                token,
                            )
                        )
                except OSError:
                    pass
                raise LauncherError("application did not complete the authenticated startup handshake")
            record = LaunchRecord(
                LAUNCH_RECORD_SCHEMA,
                APP_ID,
                identity.pid,
                identity.process_creation_identity,
                port,
                health_port,
                base_url,
                bootstrap_record.started_at,
                command_sha,
                token,
            )
            _write_record(config, record)
            print("应用已就绪，正在打开页面……", file=sys.stderr, flush=True)
            browser_open(_entry_url(base_url, resume=resume, entry=entry))
            return record
    except ApplicationLifecycleBusy as exc:
        raise LauncherError(str(exc)) from exc


def _spawn_stop_helper():
    """One hidden helper, blocked on stdin until the browser leaves Streamlit."""
    return subprocess.Popen(
        [sys.executable, "-c", "from local_doc_output_app.launcher import _stop_helper_main; _stop_helper_main()"],
        stdin=subprocess.PIPE, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0) if os.name == "nt" else 0,
        close_fds=True,
    )


def _stop_helper_main() -> None:
    from .config import validate_config
    payload = json.loads(sys.stdin.buffer.read(65536))
    stop(validate_config(payload["config"]), expected_instance=tuple(payload["expected_instance"]))


def stop(config: AppConfig | None = None, *, timeout_seconds: float = 8.0,
         expected_instance: tuple[int, str, str] | None = None) -> StopResult:
    if config is None:
        from .config import environment_overrides, load_config

        config = environment_overrides(load_config())
    try:
        with application_lifecycle_lock(config.control_path):
            record = _read_record(config)
            if record is None:
                return StopResult(False, "应用当前未启动，没有需要停止的记录")
            if expected_instance is not None and expected_instance != (
                    record.pid, record.process_creation_identity, record.command_sha256):
                return StopResult(False, "正在运行的应用已发生变化，为避免误关其他程序，未执行停止操作")
            if not _pid_exists(record.pid):
                record_path(config).unlink(missing_ok=True)
                return StopResult(False, "应用已关闭，旧的启动记录已自动清理")
            if not _authenticated(record):
                record_path(config).unlink(missing_ok=True)
                return StopResult(False, "启动记录与当前运行程序不匹配；仅清理了旧启动记录，未关闭其他未知程序")
            _terminate_owned_process(record)
            exited = _wait_for_owned_process_exit(record, timeout_seconds=timeout_seconds)
            if not exited:
                exited = _wait_for_owned_process_exit(
                    record,
                    timeout_seconds=STOP_FINAL_RECONCILIATION_SECONDS,
                )
            if not exited:
                raise LauncherError("authenticated application process did not stop")
            record_path(config).unlink(missing_ok=True)
            return StopResult(True, "应用已安全停止；您的设置和业务数据均已保留")
    except ApplicationLifecycleBusy as exc:
        raise LauncherError(str(exc)) from exc
