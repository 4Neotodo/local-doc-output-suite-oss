"""Explicit single-request Chat Completions transport and shared wire contract."""

from __future__ import annotations

from local_doc_output.ai_structuring import request_timeout

import base64
import json
import math
import os
import socket
from http.client import IncompleteRead
from dataclasses import dataclass
from numbers import Real
from types import MappingProxyType
from typing import Callable, Mapping
from urllib import error, parse, request

from .ai_structuring import (
    AI_TEXT_GENERATION_CAPABILITY,
    AITextRequest,
    AITextResponse,
    AITextUsage,
    SafeFailureDiagnostic,
)

MAX_CHAT_RESPONSE_BYTES = 4 * 1024 * 1024


class ChatCompletionsProviderError(Exception):
    """Base error for the minimal Chat Completions transport."""


class ChatCompletionsProviderConfigurationError(ChatCompletionsProviderError, ValueError):
    """The explicit transport configuration or credential is invalid."""

    safe_diagnostic = SafeFailureDiagnostic("PROVIDER_CONFIG_INVALID", "$.provider")


class ChatCompletionsProviderInvocationError(ChatCompletionsProviderError):
    safe_diagnostic = SafeFailureDiagnostic("PROVIDER_TRANSPORT_FAILED", "$.provider")

    def __init__(self, message: str, *, host: str, http_status: int | None, failure_kind: str) -> None:
        super().__init__(message)
        self._host, self._http_status, self._failure_kind = host, http_status, failure_kind

    @property
    def host(self) -> str:
        return self._host

    @property
    def http_status(self) -> int | None:
        return self._http_status

    @property
    def failure_kind(self) -> str:
        return self._failure_kind


class ChatCompletionsProviderResponseError(ChatCompletionsProviderError):
    """Only fixed catalog diagnostics, never server-controlled keys or text."""

    def __init__(
        self, message: str, *, diagnostics: Mapping[str, object] | None = None,
        diagnostic_code: str = "PROVIDER_RESPONSE_INVALID", field: str = "$.provider",
    ) -> None:
        super().__init__(message)
        self.safe_diagnostic = SafeFailureDiagnostic(diagnostic_code, field)
        # Do not persist arbitrary diagnostics supplied by a response or caller.
        self._diagnostics = self.safe_diagnostic.as_dict()

    @property
    def diagnostics(self) -> Mapping[str, object]:
        return MappingProxyType(self._diagnostics)


def _validate_endpoint_url(value: object) -> str:
    message = "endpoint_url must be a non-empty HTTP or HTTPS URL without userinfo or fragment"
    if type(value) is not str or not value or value != value.strip() or "\\" in value or any(ch.isspace() or ord(ch) < 32 for ch in value):
        raise ChatCompletionsProviderConfigurationError(message)
    try:
        parsed = parse.urlsplit(value)
        port = parsed.port
    except ValueError as exc:
        raise ChatCompletionsProviderConfigurationError(message) from exc
    if (parsed.scheme not in {"http", "https"} or not parsed.hostname or parsed.username is not None
            or parsed.password is not None or parsed.fragment or port is not None and not 1 <= port <= 65535):
        raise ChatCompletionsProviderConfigurationError(message)
    return value


def _validate_non_empty_string(value: object, *, field_name: str) -> str:
    if (type(value) is not str or not value.strip() or value != value.strip()
            or any(ord(ch) < 32 or ord(ch) == 127 for ch in value)):
        raise ChatCompletionsProviderConfigurationError(f"{field_name} must be a non-empty string")
    return value


@dataclass(frozen=True, slots=True)
class ChatCompletionsProviderConfig:
    endpoint_url: str
    model: str
    api_key_env: str
    max_tokens: int
    timeout_seconds: float | None = 180.0
    thinking_policy: str = "disabled"
    reasoning_effort: str | None = None
    temperature: float = 0

    def __post_init__(self) -> None:
        _validate_endpoint_url(self.endpoint_url)
        _validate_non_empty_string(self.model, field_name="model")
        _validate_non_empty_string(self.api_key_env, field_name="api_key_env")
        if type(self.thinking_policy) is not str or self.thinking_policy not in {"disabled", "omit"}:
            raise ChatCompletionsProviderConfigurationError("thinking_policy must be 'disabled' or 'omit'")
        if self.reasoning_effort is not None:
            if type(self.reasoning_effort) is not str or self.reasoning_effort not in {"low", "high", "max"}:
                raise ChatCompletionsProviderConfigurationError("reasoning_effort must be low, high, max or None")
            if self.thinking_policy == "disabled":
                raise ChatCompletionsProviderConfigurationError("reasoning_effort conflicts with disabled thinking")
        if type(self.temperature) not in {int, float} or not 0 <= self.temperature <= 2:
            raise ChatCompletionsProviderConfigurationError("temperature must be a number in 0..2")
        if type(self.max_tokens) is not int or self.max_tokens <= 0:
            raise ChatCompletionsProviderConfigurationError("max_tokens must be a positive integer")
        if self.timeout_seconds is not None and (isinstance(self.timeout_seconds, bool) or not isinstance(self.timeout_seconds, Real)
                or not math.isfinite(float(self.timeout_seconds)) or self.timeout_seconds <= 0):
            raise ChatCompletionsProviderConfigurationError("timeout_seconds must be None or a finite positive number")


def build_chat_completions_request_body(config: ChatCompletionsProviderConfig, request_value: AITextRequest,
                                        *, stream: bool = False) -> bytes:
    """Text-only stays a string; optional real images share the very same request."""
    if not isinstance(config, ChatCompletionsProviderConfig):
        raise ChatCompletionsProviderConfigurationError("config must be a ChatCompletionsProviderConfig")
    if not isinstance(request_value, AITextRequest):
        raise ChatCompletionsProviderConfigurationError("request_value must be an AITextRequest")
    try:
        config.__post_init__()
        request_value.__post_init__()
    except (TypeError, ValueError) as exc:
        raise ChatCompletionsProviderConfigurationError("request/config validation failed") from exc
    content: str | list[dict[str, object]] = request_value.prompt
    if request_value.images:
        content = [{"type": "text", "text": request_value.prompt}]
        for image in request_value.images:
            label = json.dumps({
                "source_name": image.source_name, "source_sha256": image.source_sha256,
                "worksheet_name": image.worksheet_name, "page_number": image.page_number,
                "image_sha256": image.sha256,
            }, ensure_ascii=False, separators=(",", ":"))
            content.append({"type": "text", "text": "VISUAL_EVIDENCE " + label})
            content.append({"type": "image_url", "image_url": {
                "url": f"data:{image.media_type};base64,{base64.b64encode(image.data).decode('ascii')}"
            }})
    payload: dict[str, object] = {
        "model": config.model, "messages": [{"role": "user", "content": content}],
        "stream": stream, "temperature": config.temperature, "max_tokens": config.max_tokens,
        "response_format": {"type": "json_object"},
    }
    if stream:
        payload["stream_options"] = {"include_usage": True}
    if config.thinking_policy == "disabled":
        payload["thinking"] = {"type": "disabled"}
    if config.reasoning_effort is not None:
        payload["reasoning_effort"] = config.reasoning_effort
    return json.dumps(payload, ensure_ascii=False, allow_nan=False, separators=(",", ":")).encode("utf-8")


def _response_framing(response) -> dict[str, object]:
    """Describe the raw body framing without copying arbitrary header content."""
    headers = getattr(response, "headers", None)
    def values(name):
        if headers is None:
            return []
        getter = getattr(headers, "get_all", None)
        rows = getter(name, []) if callable(getter) else [headers.get(name, "")]
        return rows if type(rows) in (list, tuple) and all(type(x) is str for x in rows) else []
    enc = ",".join(values("Content-Encoding")).strip().lower()
    meta = {"max_response_bytes": MAX_CHAT_RESPONSE_BYTES, "body_bytes": 0,
            "content_encoding": enc if enc in {"gzip", "deflate", "br"} else ("identity" if not enc or enc == "identity" else "other"),
            "length_check": "unverified"}
    transfer = ",".join(values("Transfer-Encoding")).strip().lower()
    if transfer:
        meta.update(framing="chunked" if transfer == "chunked" else "other_transfer_encoding",
                    length_check="not_applicable")
        return meta
    lengths = [part.strip() for row in values("Content-Length") for part in row.split(",") if row]
    if not lengths:
        meta["framing"] = "close_delimited"
    elif (len(lengths) <= 32 and all(0 < len(x) <= 19 and x.isascii() and x.isdecimal() for x in lengths)
          and len({int(x) for x in lengths}) == 1 and int(lengths[0]) <= 2**63 - 1):
        meta.update(framing="content_length", declared_bytes=int(lengths[0]))
    else:
        meta["framing"] = "invalid_length"
    return meta


def _reject_response_with_metadata(message: str, metadata: dict[str, object]) -> None:
    from .phase_b.errors import safe_response_metadata
    failure = ChatCompletionsProviderResponseError(message)
    failure.response_diagnostic = safe_response_metadata(metadata)
    raise failure from None


class _DuplicateResponseKey(ValueError):
    pass


class _NonfiniteResponseValue(ValueError):
    pass


def _strict_object(pairs: list[tuple[str, object]]) -> dict[str, object]:
    result: dict[str, object] = {}
    for key, value in pairs:
        if key in result:
            raise _DuplicateResponseKey("duplicate JSON key")
        result[key] = value
    return result


def _reject_constant(value: str) -> None:
    raise _NonfiniteResponseValue("non-finite JSON value")


def _response_failure(code: str, field: str) -> None:
    diagnostic = SafeFailureDiagnostic(code, field)
    raise ChatCompletionsProviderResponseError(
        diagnostic.as_dict()["reason"], diagnostic_code=code, field=field,
    )


def _usage_metric(usage: dict[str, object], primary: str, alias: str | None = None) -> int:
    names = (primary,) if alias is None else (primary, alias)
    present = [name for name in names if name in usage]
    if not present or any(type(usage[name]) is not int or not 0 <= usage[name] <= 2**63 - 1 for name in present):
        _response_failure("PROVIDER_USAGE_INVALID", "$.provider.usage")
    if len(present) == 2 and usage[present[0]] != usage[present[1]]:
        _response_failure("PROVIDER_USAGE_INVALID", "$.provider.usage")
    return usage[present[0]]  # type: ignore[return-value]


def parse_chat_completions_response(raw: bytes, *, expected_model: str, max_tokens: int,
                                    diagnostics: dict[str, object] | None = None) -> AITextResponse:
    """Shared by the normal desktop adapter and the kernel transport."""
    meta = diagnostics if diagnostics is not None else {}
    meta["max_response_bytes"] = MAX_CHAT_RESPONSE_BYTES
    if type(raw) is not bytes or not 0 < len(raw) <= MAX_CHAT_RESPONSE_BYTES:
        meta["parse_status"] = "invalid_size"
        _reject_response_with_metadata("Provider response size is invalid", meta)
    meta["body_bytes"] = len(raw)
    try:
        decoded = raw.decode("utf-8", errors="strict")
    except UnicodeError:
        meta["parse_status"] = "invalid_utf8"
        _reject_response_with_metadata("Provider response is not strict UTF-8 JSON", meta)
    meta["body_characters"] = len(decoded)
    try:
        payload = json.loads(decoded, object_pairs_hook=_strict_object, parse_constant=_reject_constant)
    except json.JSONDecodeError as exc:
        meta.update(parse_status="json_syntax", json_error_character=exc.pos,
                    json_error_line=exc.lineno, json_error_column=exc.colno)
        _reject_response_with_metadata("Provider response is not strict UTF-8 JSON", meta)
    except _DuplicateResponseKey:
        meta["parse_status"] = "duplicate_key"
        _reject_response_with_metadata("Provider response is not strict UTF-8 JSON", meta)
    except _NonfiniteResponseValue:
        meta["parse_status"] = "nonfinite_number"
        _reject_response_with_metadata("Provider response is not strict UTF-8 JSON", meta)
    except RecursionError:
        meta["parse_status"] = "too_deep"
        _reject_response_with_metadata("Provider response is not strict UTF-8 JSON", meta)
    except ValueError:
        meta["parse_status"] = "other_json_error"
        _reject_response_with_metadata("Provider response is not strict UTF-8 JSON", meta)
    meta["parse_status"] = "valid_json"
    if type(payload) is not dict or payload.get("error") is not None:
        _response_failure("PROVIDER_RESPONSE_INVALID", "$.provider")
    returned_model = payload.get("model")
    if type(returned_model) is not str or not returned_model.strip():
        _response_failure("PROVIDER_RESPONSE_INVALID", "$.provider.model")
    # The server may resolve a requested alias to an internal version. Its
    # metadata is evidence, not an application-owned model allowlist.
    meta.update(requested_model=expected_model, returned_model=returned_model,
                model_name_matches=returned_model == expected_model)
    choices = payload.get("choices")
    if type(choices) is not list or len(choices) != 1 or type(choices[0]) is not dict:
        _response_failure("PROVIDER_RESPONSE_INVALID", "$.provider")
    choice = choices[0]
    if "index" in choice and (type(choice["index"]) is not int or choice["index"] != 0):
        _response_failure("PROVIDER_RESPONSE_INVALID", "$.provider")
    finish_reason = choice.get("finish_reason")
    if type(finish_reason) is str and finish_reason in {"stop", "length", "content_filter", "tool_calls", "function_call"}:
        meta["finish_reason"] = finish_reason
    message = choice.get("message")
    if (type(message) is not dict or message.get("role") != "assistant"
            or message.get("tool_calls") not in (None, []) or message.get("function_call") is not None
            or message.get("refusal") not in (None, "")):
        _response_failure("PROVIDER_RESPONSE_INVALID", "$.provider")
    content = message.get("content")
    if type(content) is not str or (not content.strip() and finish_reason != "length"):
        _response_failure("PROVIDER_RESPONSE_INVALID", "$.provider")
    usage = payload.get("usage")
    if type(usage) is not dict:
        _response_failure("PROVIDER_USAGE_INVALID", "$.provider.usage")
    input_tokens = _usage_metric(usage, "prompt_tokens", "input_tokens")
    output_tokens = _usage_metric(usage, "completion_tokens", "output_tokens")
    total_tokens = _usage_metric(usage, "total_tokens")
    if total_tokens != input_tokens + output_tokens or output_tokens > max_tokens:
        _response_failure("PROVIDER_USAGE_INVALID", "$.provider.usage")
    meta.update(input_tokens=input_tokens, output_tokens=output_tokens, total_tokens=total_tokens)
    details = usage.get("completion_tokens_details")
    reasoning = details.get("reasoning_tokens") if type(details) is dict else None
    if type(reasoning) is int and 0 <= reasoning <= output_tokens:
        meta["reasoning_tokens"] = reasoning
    # A length-limited response is never business data. A caller may use its
    # configured fallback only after the envelope, message and usage checks.
    if finish_reason != "stop":
        _response_failure("PROVIDER_INCOMPLETE", "$.provider.finish_reason")
    return AITextResponse(content, AITextUsage(input_tokens, output_tokens, total_tokens))


def read_chat_response(response, *, diagnostics: dict[str, object] | None = None) -> bytes:
    meta = diagnostics if diagnostics is not None else {}
    meta.update(_response_framing(response))
    chunks: list[bytes] = []
    total = 0
    while True:
        try:
            chunk = response.read(min(64 * 1024, MAX_CHAT_RESPONSE_BYTES + 1 - total))
        except (OSError, EOFError, IncompleteRead) as exc:
            # Windows SSL can surface a disconnected read as FileNotFoundError.
            # Normalize only socket response reads, never credential/file I/O.
            meta["length_check"] = "interrupted"
            failure = ConnectionError("Provider response read was interrupted")
            from .phase_b.errors import safe_response_metadata
            failure.response_diagnostic = safe_response_metadata(meta)
            raise failure from exc
        if not chunk:
            if meta["framing"] == "content_length":
                declared = meta["declared_bytes"]
                meta["length_check"] = "matched" if total == declared else ("short_read" if total < declared else "overread")
                if total < declared:
                    from .phase_b.errors import safe_response_metadata
                    failure = ConnectionError("Provider connection ended before the response was complete")
                    failure.response_diagnostic = safe_response_metadata(meta)
                    raise failure
                if total > declared:
                    _reject_response_with_metadata("Provider response length does not match the declared length", meta)
            return b"".join(chunks)
        if type(chunk) is not bytes:
            _response_failure("PROVIDER_RESPONSE_INVALID", "$.provider")
        total += len(chunk)
        meta["body_bytes"] = total
        if total > MAX_CHAT_RESPONSE_BYTES:
            _response_failure("PROVIDER_RESPONSE_INVALID", "$.provider")
        chunks.append(chunk)


def _interrupted_stream(meta: dict[str, object], check: str, message: str, cause: BaseException | None = None):
    from .phase_b.errors import safe_response_metadata
    meta["length_check"] = check
    failure = ConnectionError(message)
    failure.response_diagnostic = safe_response_metadata(meta)
    if cause is None:
        raise failure
    raise failure from cause


def read_chat_stream(response, *, deadline: float | None,
                     diagnostics: dict[str, object] | None = None) -> bytes:
    """Read an SSE (`stream: true`) answer into the non-streaming body shape.

    The server cuts a non-streaming request after about 600 seconds of model
    thinking; streaming keeps the connection busy. `deadline` (monotonic) still
    bounds the whole request. Reasoning text is never kept; content, model,
    finish_reason and usage are rebuilt so `parse_chat_completions_response`
    applies the very same checks as for a non-streaming body.
    """
    import time
    meta = diagnostics if diagnostics is not None else {}
    meta.update(_response_framing(response))
    sock = getattr(getattr(getattr(response, "fp", None), "raw", None), "_sock", None)
    model = role = finish_reason = refusal = None
    usage: object = None
    tool_calls: list[object] = []
    content: list[str] = []
    content_bytes = 0
    streamed = 0
    while True:
        if deadline is not None:
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                raise TimeoutError("Provider request exceeded its wait")
            if sock is not None:
                sock.settimeout(remaining)
        try:
            line = response.readline(MAX_CHAT_RESPONSE_BYTES + 1)
        except TimeoutError:
            raise
        except (OSError, EOFError, IncompleteRead) as exc:
            _interrupted_stream(meta, "interrupted", "Provider response read was interrupted", exc)
        if type(line) is not bytes or len(line) > MAX_CHAT_RESPONSE_BYTES:
            _response_failure("PROVIDER_RESPONSE_INVALID", "$.provider")
        if not line:
            _interrupted_stream(meta, "short_read", "Provider stream ended before it was complete")
        streamed += len(line)
        meta["body_bytes"] = streamed
        if not line.startswith(b"data:"):
            continue  # blank separators, comments, event/id/retry fields
        data = line[5:].strip()
        if data == b"[DONE]":
            break
        try:
            chunk = json.loads(data.decode("utf-8", errors="strict"),
                               object_pairs_hook=_strict_object, parse_constant=_reject_constant)
        except (UnicodeError, ValueError, RecursionError):
            meta["parse_status"] = "json_syntax"
            _reject_response_with_metadata("Provider stream event is not strict UTF-8 JSON", meta)
        if type(chunk) is not dict or chunk.get("error") is not None:
            _response_failure("PROVIDER_RESPONSE_INVALID", "$.provider")
        if type(chunk.get("model")) is str and chunk["model"].strip():
            model = chunk["model"]
        if type(chunk.get("usage")) is dict:
            usage = chunk["usage"]
        choices = chunk.get("choices") or []
        if type(choices) is not list:
            _response_failure("PROVIDER_RESPONSE_INVALID", "$.provider")
        for choice in choices:
            if type(choice) is not dict or choice.get("index", 0) != 0:
                _response_failure("PROVIDER_RESPONSE_INVALID", "$.provider")
            if choice.get("finish_reason") is not None:
                finish_reason = choice["finish_reason"]
            delta = choice.get("delta") or {}
            if type(delta) is not dict:
                _response_failure("PROVIDER_RESPONSE_INVALID", "$.provider")
            role = delta.get("role") or role
            refusal = delta.get("refusal") or refusal
            tool_calls.extend(delta.get("tool_calls") or ())
            text = delta.get("content")
            if text is not None:
                if type(text) is not str:
                    _response_failure("PROVIDER_RESPONSE_INVALID", "$.provider")
                content_bytes += len(text.encode("utf-8"))
                if content_bytes > MAX_CHAT_RESPONSE_BYTES:
                    _response_failure("PROVIDER_RESPONSE_INVALID", "$.provider")
                content.append(text)
    message: dict[str, object] = {"role": role or "assistant", "content": "".join(content)}
    if refusal is not None:
        message["refusal"] = refusal
    if tool_calls:
        message["tool_calls"] = tool_calls
    body: dict[str, object] = {"model": model,
                               "choices": [{"index": 0, "finish_reason": finish_reason, "message": message}]}
    if usage is not None:
        body["usage"] = usage
    return json.dumps(body, ensure_ascii=False, separators=(",", ":")).encode("utf-8")


class _RejectRedirectHandler(request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        raise ChatCompletionsProviderInvocationError(
            "Provider redirect is forbidden", host="", http_status=code, failure_kind="redirect",
        )


def _open_without_redirects(http_request, *, timeout: float):
    return request.build_opener(_RejectRedirectHandler()).open(http_request, timeout=timeout)


class ChatCompletionsAITextService:
    """One synchronous call: validate first, resolve credentials last, never retry."""

    capabilities = frozenset({AI_TEXT_GENERATION_CAPABILITY})
    provider_call_cost = 1

    def __init__(self, config: ChatCompletionsProviderConfig, *, environment: Mapping[str, str] | None = None,
                 opener: Callable[..., object] | None = None) -> None:
        if not isinstance(config, ChatCompletionsProviderConfig):
            raise ChatCompletionsProviderConfigurationError("config must be a ChatCompletionsProviderConfig")
        self._config = config
        self._environment = os.environ if environment is None else environment
        self._opener = opener

    def _api_key(self) -> str:
        try:
            value = self._environment.get(self._config.api_key_env)
        except Exception:
            raise ChatCompletionsProviderConfigurationError("configured credential reference is unavailable") from None
        if type(value) is not str or not value.strip() or any(ord(ch) < 32 or ord(ch) == 127 for ch in value):
            raise ChatCompletionsProviderConfigurationError("configured API key environment variable is missing or empty")
        return value

    def generate_text(self, request_value: AITextRequest) -> AITextResponse:
        body = build_chat_completions_request_body(self._config, request_value)
        api_key = self._api_key()
        http_request = request.Request(self._config.endpoint_url, data=body,
            headers={"Authorization": f"Bearer {api_key}", "Content-Type": "application/json"}, method="POST")
        host = parse.urlsplit(self._config.endpoint_url).hostname or ""
        try:
            with (self._opener or _open_without_redirects)(http_request, timeout=request_timeout(request_value, self._config.timeout_seconds)) as response:
                if type(response.status) is not int or not 200 <= response.status < 300:
                    raise ChatCompletionsProviderInvocationError("Provider HTTP status is not successful", host=host,
                        http_status=response.status if type(response.status) is int else None, failure_kind="http_error")
                raw = read_chat_response(response)
        except ChatCompletionsProviderError:
            raise
        except error.HTTPError as exc:
            raise ChatCompletionsProviderInvocationError("Provider HTTP request failed", host=host, http_status=exc.code, failure_kind="http_error") from None
        except (TimeoutError, socket.timeout):
            raise ChatCompletionsProviderInvocationError("Provider request timed out", host=host, http_status=None, failure_kind="timeout") from None
        except (error.URLError, OSError):
            raise ChatCompletionsProviderInvocationError("Provider connection failed", host=host, http_status=None, failure_kind="connection") from None
        except Exception:
            raise ChatCompletionsProviderInvocationError("Provider transport failed", host=host, http_status=None, failure_kind="transport") from None
        finally:
            api_key = ""
            http_request.remove_header("Authorization")
        return parse_chat_completions_response(raw, expected_model=self._config.model, max_tokens=self._config.max_tokens)
