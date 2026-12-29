"""Authenticated loopback instance handshake for launcher ownership checks."""

from __future__ import annotations

import ctypes
import hashlib
import hmac
import json
import os
import secrets
import threading
import time
from urllib.parse import parse_qs, urlsplit
from dataclasses import asdict, dataclass
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

INSTANCE_SCHEMA = "ldos-application-instance:v2"
INSTANCE_PATH = "/__ldos_instance__"
INSTANCE_TOKEN_ENV = "LDOS_APP_INSTANCE_TOKEN"
INSTANCE_PORT_ENV = "LDOS_APP_INSTANCE_PORT"
INSTANCE_UI_PORT_ENV = "LDOS_APP_UI_PORT"
INSTANCE_COMMAND_SHA_ENV = "LDOS_APP_COMMAND_SHA256"
INSTANCE_APP_ID_ENV = "LDOS_APP_ID"
MAX_HANDSHAKE_BYTES = 16 * 1024
_SERVERS: dict[int, ThreadingHTTPServer] = {}
_SERVER_LOCK = threading.Lock()
EXIT_PATH = "/__ldos_exit__"
_EXIT_PENDING = False


def exit_pending() -> bool:
    return _EXIT_PENDING


def exit_page_url(config) -> str | None:
    """Register the page's config; only a user navigation can mint a stop ticket."""
    port = int(os.environ.get(INSTANCE_PORT_ENV, "0"))
    server = _SERVERS.get(port)
    if server is None:
        return None
    server.exit_config = config
    with server.exit_link_lock:
        now = time.monotonic()
        server.exit_links = {key: expiry for key, expiry in server.exit_links.items() if expiry > now}
        if len(server.exit_links) >= 64:
            server.exit_links.pop(next(iter(server.exit_links)))
        capability = secrets.token_urlsafe(32)
        server.exit_links[capability] = now + 120
    return f"http://127.0.0.1:{port}{EXIT_PATH}?request={capability}"


def _exit_busy(config) -> bool:
    from .execution import current_execution
    from .dependencies import current_operation
    return any(op is not None and not op.done.is_set()
               for op in (current_execution(config), current_operation(config)))


def _exit_html(ticket: str) -> bytes:
    # No Streamlit websocket/client remains after top-level navigation.
    # This is a short-lived single-use ticket, never the launcher's master token.
    return ("<!doctype html><html lang='zh-CN'><meta charset='utf-8'>"
            "<meta name='referrer' content='no-referrer'><title>退出应用</title>"
            "<style>body{font:18px Microsoft YaHei,sans-serif;background:#f8f7f2;"
            "color:#18342a;max-width:640px;margin:15vh auto;padding:24px}</style>"
            "<h1>正在退出应用</h1><p id='status'>正在提交退出请求，请稍候。</p>"
            "<script>fetch(location.pathname,{method:'POST',headers:{'Content-Type':'application/json'},"
            "body:JSON.stringify({ticket:" + json.dumps(ticket) + "})})"
            ".then(r=>{if(!r.ok)throw new Error();document.querySelector('h1').textContent='退出请求已提交';"
            "document.getElementById('status').textContent='可以关闭本页。下次双击“启动文档本地输出”继续工作。';})"
            ".catch(()=>{document.querySelector('h1').textContent='暂时无法确认退出';"
            "document.getElementById('status').textContent='应用可能正在处理。请返回应用查看，或使用“停止文档本地输出”。';});"
            "</script></html>").encode('utf-8')



@dataclass(frozen=True, slots=True)
class InstanceIdentity:
    schema_version: str
    app_id: str
    pid: int
    process_creation_identity: str
    command_sha256: str
    ui_port: int
    health_port: int
    canonical_origin: str
    proof_sha256: str


def canonical_loopback_origin(ui_port: int) -> str:
    if type(ui_port) is not int or not 1024 <= ui_port <= 65535:
        raise ValueError("ui_port is invalid")
    return f"http://127.0.0.1:{ui_port}"


def process_creation_identity(pid: int) -> str:
    """Return a stable creation identity, not merely a reusable PID."""

    if type(pid) is not int or pid <= 0:
        raise ValueError("pid is invalid")
    if os.name == "nt":
        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
        handle = kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
        if not handle:
            raise OSError("cannot open process for creation identity")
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
                raise OSError("cannot read process creation identity")
            return f"windows-filetime:{creation.value}"
        finally:
            kernel32.CloseHandle(handle)
    stat_path = Path(f"/proc/{pid}/stat")
    boot_path = Path("/proc/sys/kernel/random/boot_id")
    if stat_path.is_file() and boot_path.is_file():
        stat = stat_path.read_text(encoding="ascii")
        right = stat.rfind(")")
        fields = stat[right + 2 :].split()
        if len(fields) < 20:
            raise OSError("process stat is incomplete")
        start_ticks = fields[19]
        boot_id = boot_path.read_text(encoding="ascii").strip()
        return f"linux-proc:{boot_id}:{start_ticks}"
    raise OSError("process creation identity is unavailable")


def _proof_payload(
    app_id: str,
    pid: int,
    creation: str,
    command_sha256: str,
    ui_port: int,
    health_port: int,
    canonical_origin: str,
) -> bytes:
    if canonical_origin != canonical_loopback_origin(ui_port):
        raise ValueError("canonical_origin does not match ui_port")
    if type(health_port) is not int or not 1024 <= health_port <= 65535 or health_port == ui_port:
        raise ValueError("health_port is invalid")
    return json.dumps(
        {
            "app_id": app_id,
            "canonical_origin": canonical_origin,
            "command_sha256": command_sha256,
            "health_port": health_port,
            "pid": pid,
            "process_creation_identity": creation,
            "schema_version": INSTANCE_SCHEMA,
            "ui_port": ui_port,
        },
        ensure_ascii=True,
        sort_keys=True,
        separators=(",", ":"),
    ).encode("ascii")


def build_instance_identity(
    *,
    token: str,
    app_id: str,
    pid: int,
    command_sha256: str,
    ui_port: int,
    health_port: int,
) -> InstanceIdentity:
    creation = process_creation_identity(pid)
    origin = canonical_loopback_origin(ui_port)
    proof = hmac.new(
        token.encode("ascii"),
        _proof_payload(app_id, pid, creation, command_sha256, ui_port, health_port, origin),
        hashlib.sha256,
    ).hexdigest()
    return InstanceIdentity(
        INSTANCE_SCHEMA,
        app_id,
        pid,
        creation,
        command_sha256,
        ui_port,
        health_port,
        origin,
        proof,
    )


def verify_instance_identity(
    identity: InstanceIdentity,
    *,
    token: str,
    app_id: str,
    pid: int,
    creation: str,
    command_sha256: str,
    ui_port: int,
    health_port: int,
) -> bool:
    if identity.schema_version != INSTANCE_SCHEMA:
        return False
    try:
        origin = canonical_loopback_origin(ui_port)
        payload = _proof_payload(app_id, pid, creation, command_sha256, ui_port, health_port, origin)
    except ValueError:
        return False
    if (
        identity.app_id,
        identity.pid,
        identity.process_creation_identity,
        identity.command_sha256,
        identity.ui_port,
        identity.health_port,
        identity.canonical_origin,
    ) != (
        app_id,
        pid,
        creation,
        command_sha256,
        ui_port,
        health_port,
        origin,
    ):
        return False
    expected = hmac.new(token.encode("ascii"), payload, hashlib.sha256).hexdigest()
    return hmac.compare_digest(identity.proof_sha256, expected)


def ensure_instance_server_from_environment() -> None:
    """Start one authenticated sidecar endpoint inside the Streamlit process."""

    token = os.environ.get(INSTANCE_TOKEN_ENV, "")
    health_port_text = os.environ.get(INSTANCE_PORT_ENV, "")
    ui_port_text = os.environ.get(INSTANCE_UI_PORT_ENV, "")
    command_sha256 = os.environ.get(INSTANCE_COMMAND_SHA_ENV, "")
    app_id = os.environ.get(INSTANCE_APP_ID_ENV, "")
    if not token or len(token) < 32 or not command_sha256 or len(command_sha256) != 64 or not app_id:
        return
    try:
        health_port = int(health_port_text)
        ui_port = int(ui_port_text)
        canonical_loopback_origin(ui_port)
    except ValueError:
        return
    if health_port == ui_port or not 1024 <= health_port <= 65535:
        return
    with _SERVER_LOCK:
        if health_port in _SERVERS:
            return
        identity = build_instance_identity(
            token=token,
            app_id=app_id,
            pid=os.getpid(),
            command_sha256=command_sha256,
            ui_port=ui_port,
            health_port=health_port,
        )
        data = (json.dumps(asdict(identity), ensure_ascii=True, sort_keys=True, separators=(",", ":")) + "\n").encode("ascii")

        exit_tickets: dict[str, float] = {}
        ticket_lock = threading.Lock()
        health_origin = f"http://127.0.0.1:{health_port}"

        class Handler(BaseHTTPRequestHandler):
            def _host_valid(self):
                return self.headers.get("Host") == f"127.0.0.1:{health_port}"

            def do_GET(self):  # noqa: N802
                if urlsplit(self.path).path == EXIT_PATH:
                    # Streamlit applies rel=noreferrer to external links. Use a
                    # separately minted, short-lived capability, not Referer or
                    # the launcher's master token, to authorize this handoff.
                    values = parse_qs(urlsplit(self.path).query).get("request", [])
                    capability = values[0] if len(values) == 1 else ""
                    with server.exit_link_lock:
                        valid = server.exit_links.pop(capability, 0) > time.monotonic()
                    if (not self._host_valid() or not valid
                            or self.headers.get("Sec-Fetch-User") != "?1"
                            or self.headers.get("Sec-Fetch-Mode") != "navigate"
                            or getattr(server, "exit_config", None) is None):
                        body = "<!doctype html><meta charset='utf-8'><title>退出应用</title><p>退出入口已失效，请返回应用后重新点击“退出应用”。</p>".encode('utf-8')
                        self.send_response(403)
                        self.send_header("Content-Type", "text/html; charset=utf-8")
                        self.send_header("Content-Length", str(len(body)))
                        self.end_headers(); self.wfile.write(body)
                        return
                    with ticket_lock:
                        exit_tickets.clear()
                        ticket = secrets.token_urlsafe(32)
                        exit_tickets[ticket] = time.monotonic() + 60
                    body = _exit_html(ticket)
                    self.send_response(200)
                    self.send_header("Content-Type", "text/html; charset=utf-8")
                    self.send_header("Cache-Control", "no-store")
                    self.send_header("Content-Security-Policy", "default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline'; connect-src 'self'; frame-ancestors 'none'; base-uri 'none'")
                    self.send_header("Content-Length", str(len(body)))
                    self.end_headers()
                    self.wfile.write(body)
                    return
                if self.path != INSTANCE_PATH:
                    self.send_error(404)
                    return
                self.send_response(200)
                self.send_header("Content-Type", "application/json")
                self.send_header("Content-Length", str(len(data)))
                self.end_headers()
                self.wfile.write(data)

            def do_POST(self):  # noqa: N802
                global _EXIT_PENDING
                if (self.path != EXIT_PATH or not self._host_valid()
                        or self.headers.get("Origin") != health_origin
                        or self.headers.get("Content-Type") != "application/json"):
                    self.send_error(403)
                    return
                try:
                    length = int(self.headers.get("Content-Length", "0"))
                    if not 0 < length <= 256:
                        raise ValueError()
                    ticket = json.loads(self.rfile.read(length)).get("ticket")
                    with ticket_lock:
                        if not isinstance(ticket, str) or exit_tickets.pop(ticket, 0) <= time.monotonic():
                            raise ValueError()
                except (ValueError, TypeError, AttributeError):
                    self.send_error(403)
                    return
                config = server.exit_config
                helper = None
                response_sent = False
                from .lifecycle import application_lifecycle_lock, ApplicationLifecycleBusy
                from .launcher import _spawn_stop_helper
                try:
                    with application_lifecycle_lock(config.control_path):
                        if _EXIT_PENDING or _exit_busy(config):
                            self.send_error(409)
                            return
                        # The helper cannot act until the response is flushed and
                        # its stdin receives the exact expected process identity.
                        helper = _spawn_stop_helper()
                        _EXIT_PENDING = True
                        self.send_response(202)
                        self.send_header("Content-Length", "0")
                        self.end_headers()
                        self.wfile.flush()
                        response_sent = True
                    payload = {"config": asdict(config), "expected_instance": [identity.pid,
                               identity.process_creation_identity, identity.command_sha256]}
                    helper.stdin.write(json.dumps(payload).encode('utf-8'))
                    helper.stdin.close()
                except (ApplicationLifecycleBusy, OSError):
                    _EXIT_PENDING = False
                    if not response_sent:
                        self.send_error(409)
                finally:
                    if helper is not None and not helper.stdin.closed:
                        helper.stdin.close()

            def log_message(self, *_args) -> None:
                return

        server = ThreadingHTTPServer(("127.0.0.1", health_port), Handler)
        server.daemon_threads = True
        server.exit_links = {}
        server.exit_link_lock = threading.Lock()
        thread = threading.Thread(target=server.serve_forever, name="ldos-instance-handshake", daemon=True)
        thread.start()
        _SERVERS[health_port] = server
