"""Lazy public holiday search; reuse Agent Plan credentials without sending materials."""
from __future__ import annotations

import json
import time
import urllib.error
import urllib.request
from threading import Lock
from urllib.parse import urlsplit

from .provider import OSCredentialResolver, ProviderInvocationError, _open_without_redirects

CAPABILITY = "public.holidays.search"
ENDPOINT = "https://open.feedcoopapi.com/search_api/web_search"
AGENT_PLAN_ENDPOINT = "https://ark.cn-beijing.volces.com/api/plan/v3/chat/completions"
MAX_BYTES = 4 * 1024 * 1024


def official_url(value):
    try:
        parsed = urlsplit(value)
        return (parsed.scheme in {"https", "http"} and not parsed.username and not parsed.password
                and (parsed.hostname == "gov.cn" or (parsed.hostname or "").endswith(".gov.cn")))
    except (ValueError, TypeError):
        return False


class PublicHolidaySearch:
    """Only a numeric year is accepted; queries cannot contain employee data."""
    provider_call_cost = 1

    def __init__(self, plan, *, resolver=None, opener=_open_without_redirects):
        self._plan = plan
        self._resolver = resolver if resolver is not None else OSCredentialResolver()
        self._opener = opener
        self._lock = Lock()
        self._attempts = []

    def operational_snapshot(self):
        with self._lock:
            return {"component": "public_holiday_search", "endpoint": ENDPOINT,
                    "physical_requests": len(self._attempts),
                    "attempts": [dict(row) for row in self._attempts]}

    def search_year_with_call_accounting(self, year, reserve_call):
        if type(year) is not int or not 1900 <= year <= 9998:
            raise ValueError("invalid calendar year")
        if self._plan.provider != "openai-compatible" or self._plan.endpoint != AGENT_PLAN_ENDPOINT:
            raise ProviderInvocationError("当前智能服务未提供国家节假日搜索")
        # Resolve only during a requested run, never in settings/preflight.
        key = self._resolver.resolve(self._plan.credential_reference)
        results = {}
        for kind, query in (
            ("annual", f"{year}年 国务院办公厅 部分节假日安排 通知"),
            ("amendments", f"{year}年 国务院办公厅 节假日 放假 调整 延长 通知"),
        ):
            request = urllib.request.Request(ENDPOINT, method="POST", data=json.dumps({
                "Query": query, "SearchType": "web", "Count": 8,
                "NeedContent": True, "NeedUrl": True, "Sites": "gov.cn",
            }, ensure_ascii=False).encode("utf-8"), headers={
                "Content-Type": "application/json", "Authorization": "Bearer " + key})
            reserve_call()
            started = time.monotonic()
            row = {"year": year, "kind": kind, "status": "started"}
            with self._lock:
                self._attempts.append(row)
            try:
                with self._opener(request, timeout=45) as response:
                    raw = response.read(MAX_BYTES + 1)
                if len(raw) > MAX_BYTES:
                    raise ValueError("search response too large")
                body = json.loads(raw)
                if body.get("ResponseMetadata", {}).get("Error"):
                    raise ValueError("search service error")
                items = body.get("Result", {}).get("WebResults")
                if not isinstance(items, list):
                    raise ValueError("search response unavailable")
                for item in items:
                    if not isinstance(item, dict):
                        continue
                    url, title, content = item.get("Url"), item.get("Title"), item.get("Content")
                    if not official_url(url):
                        continue
                    if (not isinstance(title, str) or not title.strip()
                            or not isinstance(content, str) or not content.strip() or len(content) > 50000):
                        raise ValueError("official notice text incomplete or too large")
                    value = {"url": url, "title": title, "content": content}
                    # Keep every distinct body, even for the same URL. Length
                    # cannot establish which notice is current or correct.
                    results[(url, title, content)] = value
                row["status"] = "ok"
            except urllib.error.HTTPError as error:
                row.update(status="http_error", http_status=error.code)
                raise ProviderInvocationError(f"国家节假日查询失败（服务器返回错误 {error.code}），请稍后重试") from None
            except Exception:
                row["status"] = "unavailable"
                raise ProviderInvocationError("国家节假日查询暂不可用，请稍后重试") from None
            finally:
                row["elapsed_ms"] = round((time.monotonic() - started) * 1000)
        # A size limit must never silently discard a later adjustment notice.
        # Exact content duplicates are equivalent public notices, regardless of URL.
        selected, seen = [], set()
        for item in results.values():
            identity = (item["title"], item["content"])
            if identity not in seen:
                selected.append(item)
                seen.add(identity)
        if sum(len(item["content"]) for item in selected) > 120000:
            raise ProviderInvocationError("查到的国家节假日通知内容超出核对范围，本次日历待核")
        return selected
