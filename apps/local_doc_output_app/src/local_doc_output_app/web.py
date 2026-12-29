"""运行中临时填写页面；具体业务字段、说明与校验约束均由规格包声明提供。"""
from collections.abc import Mapping
from html import escape


_PAGE_STYLE = """
:root{color-scheme:light}
*{box-sizing:border-box}
body{margin:0;min-height:100vh;padding:36px 20px;background:#f3f6fa;color:#182b3f;font-family:"Microsoft YaHei UI","PingFang SC","Noto Sans SC",system-ui,-apple-system,sans-serif;font-size:15px;line-height:1.6}
.card{max-width:680px;margin:0 auto;background:#fff;border:1px solid #d9e2ec;border-radius:14px;box-shadow:0 8px 28px rgba(15,35,60,.06);overflow:hidden}
.card-header{padding:26px 32px 20px;border-bottom:1px solid #e6edf5;background:#fafcff}
.card-title{margin:0;font-size:22px;font-weight:700;color:#102a43;letter-spacing:.2px}
.card-help{margin:10px 0 0;font-size:14px;color:#486581;line-height:1.65}
.card-body{padding:24px 32px 28px}
.alert-error{margin:0 0 20px;padding:12px 16px;border-radius:8px;border:1px solid #f5c2c7;background:#fff5f5;color:#a61b1b;font-size:14px;line-height:1.55}
.fields{display:flex;flex-direction:column;gap:18px}
.field-item{padding:16px 18px;border:1px solid #e2e8f0;border-radius:10px;background:#fcfdff;transition:border-color .15s ease,box-shadow .15s ease}
.field-item.has-error{border-color:#e05252;background:#fff9f9}
.field-head{display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap;margin-bottom:8px}
.field-label-wrap{display:flex;align-items:center;gap:8px;flex-wrap:wrap}
.field-label{font-size:15px;font-weight:600;color:#102a43;cursor:pointer}
.field-badges{display:flex;align-items:center;gap:6px;flex-wrap:wrap}
.badge{display:inline-block;padding:2px 8px;border-radius:999px;font-size:12px;font-weight:600;line-height:1.5;background:#e8f1fb;color:#1d4e89;border:1px solid #cde0f7}
.badge-optional{background:#eef2f6;color:#486581;border:1px solid #d9e2ec;font-weight:500}
.field-input{display:block;width:100%;height:44px;padding:10px 14px;font:inherit;font-size:16px;font-variant-numeric:tabular-nums;color:#102a43;background:#fff;border:1px solid #bcccdc;border-radius:8px;outline:none;transition:border-color .15s ease,box-shadow .15s ease}
.field-input::placeholder{color:#9fb3c8;font-size:14px}
.field-input:focus{border-color:#1e5aa8;box-shadow:0 0 0 3px rgba(30,90,168,.15)}
.field-item.has-error .field-input{border-color:#d64545;background:#fff}
.field-item.has-error .field-input:focus{box-shadow:0 0 0 3px rgba(214,69,69,.16)}
.field-hint{margin:8px 0 0;padding:7px 10px;border-radius:6px;background:#f0f5fb;color:#334e68;font-size:13px;line-height:1.5}
.field-error{margin:8px 0 0;color:#b81d1d;font-size:13px;font-weight:600;line-height:1.5}
.actions{display:flex;align-items:center;gap:12px;flex-wrap:wrap;margin-top:26px;padding-top:20px;border-top:1px solid #e6edf5}
.btn{appearance:none;display:inline-flex;align-items:center;justify-content:center;min-height:42px;padding:10px 20px;border-radius:8px;font:inherit;font-size:14px;font-weight:600;cursor:pointer;border:1px solid transparent;transition:background-color .15s ease,border-color .15s ease,color .15s ease}
.btn-primary{background:#1e5aa8;color:#fff;border-color:#1e5aa8}
.btn-primary:hover{background:#174787;border-color:#174787}
.btn-secondary{background:#fff;color:#243b53;border-color:#bcccdc}
.btn-secondary:hover{background:#f0f4f8;border-color:#9fb3c8}
.btn-ghost{background:#f8fafc;color:#486581;border-color:#d9e2ec;margin-left:auto}
.btn-ghost:hover{background:#eef2f6;color:#243b53}
.status-box{padding:32px;text-align:center}
.status-title{margin:0 0 10px;font-size:20px;font-weight:700;color:#102a43}
.status-text{margin:0;font-size:14px;color:#486581}
@media (max-width:560px){body{padding:16px 12px}.card-header,.card-body{padding:20px 18px}.btn{width:100%}.btn-ghost{margin-left:0}}
""".strip()


def _currency_badge(item: Mapping[str, object]) -> str:
    direction = str(item.get("direction") or "").strip()
    if direction:
        return direction
    source = str(item.get("source_currency") or "").strip()
    target = str(item.get("target_currency") or "").strip()
    if source and target:
        return f"{source} → {target}"
    return ""


def _placeholder_text(item: Mapping[str, object], *, allow_blank: bool) -> str:
    minimum = item.get("minimum_exclusive")
    if allow_blank:
        if minimum is not None and str(minimum).strip():
            return f"留空表示不改；填写时须大于 {minimum}"
        return "留空表示不改，或输入新数值"
    if minimum is not None and str(minimum).strip():
        return f"请输入大于 {minimum} 的数值"
    return "请输入数值"


def options_page(
    request,
    token,
    error: str = "",
    *,
    values: Mapping[str, str] | None = None,
    field_errors: Mapping[str, str] | None = None,
) -> str:
    allow_skip = bool(request.get("allow_skip", True))
    error_map = field_errors if isinstance(field_errors, Mapping) else {}
    value_map = values if isinstance(values, Mapping) else None

    rows: list[str] = []
    for index, item in enumerate(request["options"]):
        raw_id = str(item["option_id"])
        identifier = escape(raw_id, quote=True)
        dom_id = f"opt-{index}-{identifier}"
        allow_blank = bool(item.get("allow_blank", False))
        current_raw = value_map.get(raw_id, "") if value_map is not None else ""
        current_value = escape(current_raw if isinstance(current_raw, str) else "", quote=True)
        item_error = str(error_map.get(raw_id) or "").strip()
        hint_text = str(item.get("hint") or "").strip()
        badge_text = _currency_badge(item)
        placeholder = escape(_placeholder_text(item, allow_blank=allow_blank), quote=True)

        badges: list[str] = []
        if badge_text:
            badges.append(f'<span class="badge">{escape(badge_text)}</span>')
        if allow_blank:
            badges.append('<span class="badge badge-optional">留空不改</span>')
        badges_html = f'<div class="field-badges">{"".join(badges)}</div>' if badges else ""

        required_attr = "" if allow_blank else " required"
        invalid_attr = ' aria-invalid="true"' if item_error else ""
        item_class = "field-item has-error" if item_error else "field-item"
        hint_html = f'<p class="field-hint">{escape(hint_text)}</p>' if hint_text else ""
        error_html = f'<p class="field-error" role="alert">{escape(item_error)}</p>' if item_error else ""

        rows.append(
            f'<div class="{item_class}" data-option-id="{identifier}">'
            f'<div class="field-head">'
            f'<div class="field-label-wrap"><label class="field-label" for="{dom_id}">{escape(str(item["label"]))}</label></div>'
            f"{badges_html}"
            f"</div>"
            f'<input id="{dom_id}" class="field-input" name="{identifier}" type="text" inputmode="decimal" autocomplete="off" value="{current_value}" placeholder="{placeholder}"{required_attr}{invalid_attr}>'
            f"{hint_html}"
            f"{error_html}"
            f"</div>"
        )

    title_text = escape(str(request.get("title", "本次执行补充信息")))
    help_raw = str(request.get("help", "") or "").strip()
    help_html = f'<p class="card-help">{escape(help_raw)}</p>' if help_raw else ""
    alert_raw = str(error or "").strip()
    alert_html = f'<div class="alert-error" role="alert">{escape(alert_raw)}</div>' if alert_raw else ""
    skip_html = (
        '<button type="submit" class="btn btn-secondary" name="action" value="skip" formnovalidate>暂不填写，继续生成文件</button>'
        if allow_skip
        else ""
    )

    safe_token = escape(str(token), quote=True)
    return (
        f'<!doctype html><html lang="zh-CN"><head><meta charset="utf-8">'
        f'<meta name="viewport" content="width=device-width,initial-scale=1">'
        f"<title>{title_text}</title><style>{_PAGE_STYLE}</style></head><body>"
        f'<main class="card">'
        f'<header class="card-header"><h1 class="card-title">{title_text}</h1>{help_html}</header>'
        f'<div class="card-body">{alert_html}'
        f'<form method="post" action="/{safe_token}" data-options-form="1">'
        f'<div class="fields">{"".join(rows)}</div>'
        f'<div class="actions">'
        f'<button type="submit" class="btn btn-primary" name="action" value="submit">确认本次填写并继续</button>'
        f"{skip_html}"
        f'<button type="submit" class="btn btn-ghost" name="action" value="cancel" formnovalidate>取消本次执行</button>'
        f"</div></form></div></main>"
        f'<script src="/{safe_token}/client.js" defer></script>'
        f"</body></html>"
    )


_OPTIONS_CLIENT_SCRIPT = """
(function () {
  var form = document.querySelector('form[data-options-form="1"]');
  if (!form) {
    return;
  }
  var base = form.getAttribute('action') || '';
  if (!base) {
    return;
  }
  var heartbeatUrl = base + '/heartbeat';
  var hiddenUrl = base + '/hidden';
  var closingUrl = base + '/closing';
  var submitting = false;
  var closed = false;

  function isHidden() {
    return document.visibilityState === 'hidden';
  }

  function postSignal(url, preferBeacon) {
    if (preferBeacon) {
      try {
        if (navigator.sendBeacon && navigator.sendBeacon(url)) {
          return;
        }
      } catch (_err) {}
    }
    try {
      fetch(url, {
        method: 'POST',
        credentials: 'same-origin',
        cache: 'no-store',
        keepalive: true
      }).catch(function () {});
    } catch (_err) {}
  }

  function ping() {
    if (submitting || closed || isHidden()) {
      return;
    }
    postSignal(heartbeatUrl, false);
  }

  function notifyHidden() {
    if (submitting || closed) {
      return;
    }
    postSignal(hiddenUrl, true);
  }

  form.addEventListener('submit', function () {
    submitting = true;
  });

  function notifyClosing() {
    if (submitting || closed) {
      return;
    }
    closed = true;
    postSignal(closingUrl, true);
  }

  window.addEventListener('pagehide', notifyClosing);
  document.addEventListener('visibilitychange', function () {
    if (submitting || closed) {
      return;
    }
    if (isHidden()) {
      notifyHidden();
    } else {
      ping();
    }
  });
  window.addEventListener('pageshow', function (event) {
    if (event && event.persisted) {
      closed = false;
      submitting = false;
      if (isHidden()) {
        notifyHidden();
      } else {
        ping();
      }
    }
  });

  if (isHidden()) {
    notifyHidden();
  } else {
    ping();
  }
  window.setInterval(ping, 1000);
})();
""".strip()


def options_client_script() -> str:
    """同源本地保活与关页通知脚本，不含外部资源与用户输入插值。"""
    return _OPTIONS_CLIENT_SCRIPT


def completion_page(title: str, message: str) -> str:
    """提交、跳过或取消后的简洁结果页（纯本地内联样式，无外部资源）。"""
    safe_title = escape(title)
    safe_message = escape(message)
    return (
        f'<!doctype html><html lang="zh-CN"><head><meta charset="utf-8">'
        f'<meta name="viewport" content="width=device-width,initial-scale=1">'
        f"<title>{safe_title}</title><style>{_PAGE_STYLE}</style></head><body>"
        f'<main class="card"><div class="status-box">'
        f'<h1 class="status-title">{safe_title}</h1>'
        f'<p class="status-text">{safe_message}</p>'
        f"</div></main></body></html>"
    )
