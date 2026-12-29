"""An ephemeral loopback form for one in-progress run, not a business runner."""
from decimal import Decimal, InvalidOperation
from http.server import BaseHTTPRequestHandler, HTTPServer
import secrets
import time
from urllib.parse import parse_qs
import webbrowser

from local_doc_output.phase_b.errors import RunInputCancelled
from .web import completion_page, options_client_script, options_page


class OptionValidationError(ValueError):
    """表单校验失败，携带逐项字段错误供页面就近提示。"""

    def __init__(self, message: str, *, field_errors: dict[str, str] | None = None) -> None:
        super().__init__(message)
        self.field_errors: dict[str, str] = dict(field_errors or {})


def validate_options(request, values):
    result: dict[str, str] = {}
    field_errors: dict[str, str] = {}
    for option in request['options']:
        option_id = option['option_id']
        raw = values.get(option_id, '')
        if not isinstance(raw, str):
            field_errors[option_id] = '请输入数字'
            continue
        stripped = raw.strip()
        if bool(option.get('allow_blank', False)) and stripped == '':
            result[option_id] = ''
            continue
        if stripped == '':
            field_errors[option_id] = '请输入有效的数字'
            continue
        try:
            number = Decimal(stripped)
        except InvalidOperation:
            field_errors[option_id] = '请输入有效的数字'
            continue
        if not number.is_finite():
            field_errors[option_id] = '请输入有效的数字'
            continue
        if 'minimum_exclusive' in option and number <= Decimal(str(option['minimum_exclusive'])):
            field_errors[option_id] = '填写值必须大于 ' + str(option['minimum_exclusive'])
            continue
        result[option_id] = str(number)

    extra_fields = set(values) - {o['option_id'] for o in request['options']}
    if field_errors or extra_fields:
        if extra_fields and not field_errors:
            raise OptionValidationError('包含本次不需要的填写项')
        if extra_fields:
            summary = '请核对下方标红的填写项，并移除本次不需要的字段。'
        elif len(field_errors) == 1:
            summary = '请修正下方标红项后再提交。'
        else:
            summary = f'有 {len(field_errors)} 项填写未通过校验，请核对下方标红项。'
        raise OptionValidationError(summary, field_errors=field_errors)
    return result


_HTML_CSP = (
    "default-src 'none'; style-src 'unsafe-inline'; script-src 'self'; "
    "connect-src 'self'; form-action 'self'; frame-ancestors 'none'"
)


def request_run_options(
    request,
    *,
    open_browser=None,
    timeout_seconds=900,
    heartbeat_timeout_seconds=4.0,
    closing_grace_seconds=1.5,
):
    """No saved/default values; close, timeout, or cancellation never reuse a rate."""
    if not isinstance(request, dict) or not request.get('options'):
        return {}
    allow_skip = bool(request.get('allow_skip', True))
    token = secrets.token_urlsafe(32)
    base_path = '/' + token
    script_path = base_path + '/client.js'
    heartbeat_path = base_path + '/heartbeat'
    hidden_path = base_path + '/hidden'
    closing_path = base_path + '/closing'
    script_bytes = options_client_script().encode('utf-8')
    outcome = []
    page_opened = False
    page_hidden = False
    last_activity = 0.0
    closing_deadline: float | None = None
    cancelled_by_close = False

    def mark_active() -> None:
        nonlocal page_opened, page_hidden, last_activity, closing_deadline
        page_opened = True
        page_hidden = False
        last_activity = time.monotonic()
        closing_deadline = None

    def touch_activity() -> None:
        nonlocal page_opened, last_activity
        page_opened = True
        last_activity = time.monotonic()

    def mark_hidden() -> None:
        nonlocal page_opened, page_hidden, last_activity
        # 页面切到后台或被遮挡：暂停可见期 4 秒失联检测，但绝不清除已设置的 closing_deadline，
        # 避免关页瞬间 visibilitychange(hidden) 与 pagehide(closing) 乱序到达导致吞掉关页信号。
        page_opened = True
        page_hidden = True
        last_activity = time.monotonic()

    def mark_closing() -> None:
        nonlocal page_opened, closing_deadline
        page_opened = True
        candidate = time.monotonic() + max(0.0, float(closing_grace_seconds))
        if closing_deadline is None or candidate < closing_deadline:
            closing_deadline = candidate

    class Handler(BaseHTTPRequestHandler):
        def setup(self):
            super().setup()
            try:
                self.connection.settimeout(2.0)
            except OSError:
                pass

        def log_message(self, *args):
            pass

        def reply(self, body, status=200):
            data = body.encode('utf-8')
            self.send_response(status)
            self.send_header('Content-Type', 'text/html; charset=utf-8')
            self.send_header('Cache-Control', 'no-store')
            self.send_header('Content-Security-Policy', _HTML_CSP)
            self.send_header('Content-Length', str(len(data)))
            self.end_headers()
            self.wfile.write(data)

        def reply_script(self):
            self.send_response(200)
            self.send_header('Content-Type', 'application/javascript; charset=utf-8')
            self.send_header('Cache-Control', 'no-store')
            self.send_header('X-Content-Type-Options', 'nosniff')
            self.send_header('Content-Length', str(len(script_bytes)))
            self.end_headers()
            self.wfile.write(script_bytes)

        def reply_no_content(self):
            self.send_response(204)
            self.send_header('Cache-Control', 'no-store')
            self.send_header('Content-Length', '0')
            self.end_headers()

        def host_permitted(self):
            return self.headers.get('Host') == f'127.0.0.1:{self.server.server_port}'

        def origin_permitted(self):
            expected = f'http://127.0.0.1:{self.server.server_port}'
            return self.headers.get('Origin', expected) == expected

        def drain_small_body(self) -> bool:
            try:
                length = int(self.headers.get('Content-Length', '0') or '0')
            except ValueError:
                return False
            if not 0 <= length <= 1024:
                return False
            if length > 0:
                self.rfile.read(length)
            return True

        def do_GET(self):
            if not self.host_permitted():
                self.reply('页面不存在', 404)
                return
            if self.path == base_path:
                mark_active()
                self.reply(options_page(request, token), 200)
                return
            if self.path == script_path:
                touch_activity()
                self.reply_script()
                return
            self.reply('页面不存在', 404)

        def do_POST(self):
            if not self.host_permitted() or not self.origin_permitted():
                self.reply('此提交不属于本次处理，请从应用重新打开', 403)
                return
            if self.path == heartbeat_path:
                if not self.drain_small_body():
                    self.reply('提交内容无效', 400)
                    return
                mark_active()
                self.reply_no_content()
                return
            if self.path == hidden_path:
                if not self.drain_small_body():
                    self.reply('提交内容无效', 400)
                    return
                mark_hidden()
                self.reply_no_content()
                return
            if self.path == closing_path:
                if not self.drain_small_body():
                    self.reply('提交内容无效', 400)
                    return
                mark_closing()
                self.reply_no_content()
                return
            if self.path != base_path:
                self.reply('此提交不属于本次处理，请从应用重新打开', 403)
                return
            mark_active()
            submitted_values: dict[str, str] = {}
            try:
                length = int(self.headers.get('Content-Length', '0'))
                if not 0 < length <= 16384:
                    raise ValueError('提交内容无效')
                data = parse_qs(self.rfile.read(length).decode('utf-8'), keep_blank_values=True, strict_parsing=True)
                if any(len(v) != 1 for v in data.values()):
                    raise ValueError('存在重复的填写项')
                values = {k: v[0] for k, v in data.items()}
                action = values.pop('action', None)
                submitted_values = values
                if action == 'cancel':
                    answer = None
                    done_title = '已取消本次执行'
                    done_message = '本次处理已取消，请返回应用。此窗口可以关闭。'
                elif action == 'skip':
                    if not allow_skip:
                        raise ValueError('本次填写不允许跳过，请完成填写或取消本次执行。')
                    answer = {}
                    done_title = '已确认暂不填写'
                    done_message = '已选择暂不填写并继续生成文件，请返回应用。此窗口可以关闭。'
                elif action == 'submit':
                    answer = validate_options(request, values)
                    done_title = '本次填写已提交'
                    done_message = '本次填写已提交，请返回应用。此窗口可以关闭。'
                else:
                    raise ValueError('未知操作')
            except OptionValidationError as exc:
                self.reply(
                    options_page(
                        request,
                        token,
                        str(exc),
                        values=submitted_values,
                        field_errors=exc.field_errors,
                    ),
                    400,
                )
                return
            except (ValueError, UnicodeError) as exc:
                self.reply(
                    options_page(
                        request,
                        token,
                        str(exc),
                        values=submitted_values or None,
                    ),
                    400,
                )
                return
            outcome.append(answer)
            self.reply(completion_page(done_title, done_message))

    with HTTPServer(('127.0.0.1', 0), Handler) as server:
        server.timeout = .2
        url = f'http://127.0.0.1:{server.server_port}{base_path}'
        if not (open_browser or webbrowser.open)(url):
            raise RunInputCancelled('无法打开本次填写窗口，请检查默认浏览器后重新执行')
        deadline = time.monotonic() + timeout_seconds
        while not outcome:
            now = time.monotonic()
            if now >= deadline:
                break
            if closing_deadline is not None and now >= closing_deadline:
                cancelled_by_close = True
                break
            if (
                page_opened
                and not page_hidden
                and heartbeat_timeout_seconds is not None
                and (now - last_activity) >= heartbeat_timeout_seconds
            ):
                cancelled_by_close = True
                break
            remaining = deadline - now
            if closing_deadline is not None:
                remaining = min(remaining, max(0.0, closing_deadline - now))
            if page_opened and not page_hidden and heartbeat_timeout_seconds is not None:
                remaining = min(remaining, max(0.0, heartbeat_timeout_seconds - (now - last_activity)))
            server.timeout = min(0.2, max(0.05, remaining))
            server.handle_request()
    if not outcome or outcome[0] is None:
        if cancelled_by_close:
            raise RunInputCancelled('填写页面已关闭，本次处理已取消；未沿用之前的填写内容')
        raise RunInputCancelled('本次处理已取消，或等待填写超时；未沿用之前的填写内容')
    return outcome[0]
