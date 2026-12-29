"""Minimal explicit Responses-compatible AI text transport."""

from __future__ import annotations

from local_doc_output.ai_structuring import request_timeout

import json
import math
import os
import socket
from dataclasses import dataclass
from numbers import Real
from types import MappingProxyType
from typing import Any, Mapping
from urllib import error, parse, request

from .ai_structuring import (
    AI_TEXT_GENERATION_CAPABILITY,
    AITextRequest,
    AITextResponse,
    SafeFailureDiagnostic,
)


class ResponsesProviderError(Exception):
    """Base error for the minimal Responses transport."""


class ResponsesProviderConfigurationError(ResponsesProviderError, ValueError):
    """The explicit transport configuration or credential is invalid."""


class ResponsesProviderInvocationError(ResponsesProviderError):
    """The configured endpoint could not complete a request."""

    def __init__(
        self,
        message: str,
        *,
        host: str,
        http_status: int | None,
        failure_kind: str,
    ) -> None:
        super().__init__(message)
        self._host = host
        self._http_status = http_status
        self._failure_kind = failure_kind

    @property
    def host(self) -> str:
        return self._host

    @property
    def http_status(self) -> int | None:
        return self._http_status

    @property
    def failure_kind(self) -> str:
        return self._failure_kind


class ResponsesProviderResponseError(ResponsesProviderError):
    """A successful HTTP response did not satisfy the text contract.

    ``diagnostics`` carries a redacted structural view of the offending
    response (key names, item types, status markers, numeric usage, and
    optional text-field presence/length metadata). It retains selected
    structural markers such as status, reason, and error code, but never
    any prompt, credential, or free-form response message/content text.
    """

    def __init__(
        self,
        message: str,
        *,
        diagnostics: Mapping[str, object] | None = None,
    ) -> None:
        super().__init__(message)
        self._diagnostics: dict[str, object] = (
            dict(diagnostics) if diagnostics else {}
        )

    @property
    def diagnostics(self) -> Mapping[str, object]:
        return MappingProxyType(self._diagnostics)


def _validate_endpoint_url(value: object) -> str:
    if not isinstance(value, str) or not value.strip() or value != value.strip():
        raise ResponsesProviderConfigurationError(
            "endpoint_url must be a non-empty HTTP or HTTPS URL"
        )
    parsed = parse.urlsplit(value)
    if parsed.scheme not in {"http", "https"} or not parsed.netloc:
        raise ResponsesProviderConfigurationError(
            "endpoint_url must be a non-empty HTTP or HTTPS URL"
        )
    return value


def _validate_non_empty_string(value: object, *, field_name: str) -> str:
    if not isinstance(value, str) or not value.strip():
        raise ResponsesProviderConfigurationError(
            f"{field_name} must be a non-empty string"
        )
    return value


@dataclass(frozen=True, slots=True)
class ResponsesProviderConfig:
    """All configuration required for one Responses HTTP endpoint."""

    endpoint_url: str
    model: str
    api_key_env: str
    timeout_seconds: float = 180.0
    max_output_tokens: int = 8192

    def __post_init__(self) -> None:
        _validate_endpoint_url(self.endpoint_url)
        _validate_non_empty_string(self.model, field_name="model")
        _validate_non_empty_string(self.api_key_env, field_name="api_key_env")
        if (
            isinstance(self.timeout_seconds, bool)
            or not isinstance(self.timeout_seconds, Real)
            or not math.isfinite(float(self.timeout_seconds))
            or self.timeout_seconds <= 0
        ):
            raise ResponsesProviderConfigurationError(
                "timeout_seconds must be a finite positive number"
            )
        if (
            isinstance(self.max_output_tokens, bool)
            or not isinstance(self.max_output_tokens, int)
            or self.max_output_tokens <= 0
        ):
            raise ResponsesProviderConfigurationError(
                "max_output_tokens must be a positive integer"
            )


def _endpoint_host(endpoint_url: str) -> str:
    return parse.urlsplit(endpoint_url).netloc


def _non_empty_text(value: object) -> str | None:
    if isinstance(value, str) and value.strip():
        return value
    return None


def _content_item_text(item: object) -> str | None:
    if not isinstance(item, dict):
        return None
    if item.get("type") not in {"output_text", "text"}:
        return None
    text = _non_empty_text(item.get("text"))
    if text is not None:
        return text
    return _non_empty_text(item.get("value"))


def _extract_final_text(payload: dict[str, Any]) -> str | None:
    output_text = _non_empty_text(payload.get("output_text"))
    if output_text is not None:
        return output_text

    output = payload.get("output")
    parts: list[str] = []
    if isinstance(output, list):
        for output_item in output:
            if not isinstance(output_item, dict):
                continue
            content = output_item.get("content")
            if not isinstance(content, list):
                continue
            for content_item in content:
                text = _content_item_text(content_item)
                if text is not None:
                    parts.append(text)
    if parts:
        return "\n".join(parts)
    return None


_DIAGNOSTIC_TEXT_LIMIT = 200
_DIAGNOSTIC_LIST_LIMIT = 20


def _diagnostic_text(value: object) -> str | None:
    """Normalize one short server-controlled marker for safe reporting."""
    if isinstance(value, bool) or not isinstance(value, (str, int)):
        return None
    text = str(value).strip()
    if not text:
        return None
    if len(text) > _DIAGNOSTIC_TEXT_LIMIT:
        return text[:_DIAGNOSTIC_TEXT_LIMIT] + "...[truncated]"
    return text


def _payload_diagnostics(payload: dict[str, Any]) -> dict[str, object]:
    """Structural view without free-form response message/content text."""
    diagnostics: dict[str, object] = {
        "top_level_keys": sorted(str(key) for key in payload),
    }
    status = _diagnostic_text(payload.get("status"))
    if status is not None:
        diagnostics["status"] = status
    incomplete_details = payload.get("incomplete_details")
    if isinstance(incomplete_details, dict):
        reason = _diagnostic_text(incomplete_details.get("reason"))
        if reason is not None:
            diagnostics["incomplete_reason"] = reason
    error_value = payload.get("error")
    if isinstance(error_value, dict):
        error_code = _diagnostic_text(error_value.get("code"))
        if error_code is not None:
            diagnostics["error_code"] = error_code
        error_message = error_value.get("message")
        diagnostics["error_message_present"] = (
            isinstance(error_message, str) and bool(error_message)
        )
        if isinstance(error_message, str):
            diagnostics["error_message_chars"] = len(error_message)
    output = payload.get("output")
    if isinstance(output, list):
        diagnostics["output_item_types"] = [
            str(item.get("type")) if isinstance(item, dict) else type(item).__name__
            for item in output[:_DIAGNOSTIC_LIST_LIMIT]
        ]
    usage = payload.get("usage")
    if isinstance(usage, dict):
        diagnostics["usage"] = {
            str(key): value
            for key, value in usage.items()
            if isinstance(value, (int, float)) and not isinstance(value, bool)
        }
    choices = payload.get("choices")
    if isinstance(choices, list):
        diagnostics["has_choices"] = True
        if choices and isinstance(choices[0], dict):
            diagnostics["first_choice_keys"] = sorted(
                str(key) for key in choices[0]
            )
    return diagnostics


def build_responses_request_body(
    config: ResponsesProviderConfig,
    request_value: AITextRequest,
) -> bytes:
    """Build the exact UTF-8 JSON body used by the Responses transport."""
    if not isinstance(config, ResponsesProviderConfig):
        raise ResponsesProviderConfigurationError(
            "config must be a ResponsesProviderConfig"
        )
    if not isinstance(request_value, AITextRequest):
        raise ResponsesProviderConfigurationError(
            "request_value must be an AITextRequest"
        )
    try:
        config.__post_init__()
        request_value.__post_init__()
    except (TypeError, ValueError) as exc:
        raise ResponsesProviderConfigurationError("request/config validation failed") from exc
    if request_value.images:
        failure = ResponsesProviderConfigurationError("this Responses adapter does not support visual evidence; no request was sent")
        failure.safe_diagnostic = SafeFailureDiagnostic("VISUAL_SOURCE_INVALID", "$.images")
        raise failure
    payload = {
        "model": config.model,
        "input": request_value.prompt,
        "stream": False,
        "store": False,
        "max_output_tokens": config.max_output_tokens,
    }
    return json.dumps(payload, ensure_ascii=False).encode("utf-8")


class ResponsesAITextService:
    """One synchronous, no-retry AITextService over the Responses transport."""

    capabilities = frozenset({AI_TEXT_GENERATION_CAPABILITY})

    def __init__(
        self,
        config: ResponsesProviderConfig,
        *,
        environment: Mapping[str, str] | None = None,
    ) -> None:
        if not isinstance(config, ResponsesProviderConfig):
            raise ResponsesProviderConfigurationError(
                "config must be a ResponsesProviderConfig"
            )
        self._config = config
        self._environment = os.environ if environment is None else environment

    def _api_key(self) -> str:
        api_key = self._environment.get(self._config.api_key_env)
        if not isinstance(api_key, str) or not api_key.strip():
            raise ResponsesProviderConfigurationError(
                "configured API key environment variable is missing or empty: "
                f"{self._config.api_key_env}"
            )
        return api_key

    def generate_text(self, request_value: AITextRequest) -> AITextResponse:
        if not isinstance(request_value, AITextRequest):
            raise ResponsesProviderConfigurationError(
                "generate_text requires an AITextRequest"
            )
        body = build_responses_request_body(self._config, request_value)
        api_key = self._api_key()
        http_request = request.Request(
            self._config.endpoint_url,
            data=body,
            headers={
                "Authorization": f"Bearer {api_key}",
                "Content-Type": "application/json",
            },
            method="POST",
        )
        host = _endpoint_host(self._config.endpoint_url)
        try:
            with request.urlopen(
                http_request,
                timeout=request_timeout(request_value, float(self._config.timeout_seconds)),
            ) as http_response:
                raw_body = http_response.read()
                success_status = http_response.status
                content_type = http_response.headers.get("Content-Type")
        except error.HTTPError as exc:
            raise ResponsesProviderInvocationError(
                f"Responses provider request to {host} failed with HTTP {exc.code}",
                host=host,
                http_status=exc.code,
                failure_kind="http_error",
            ) from exc
        except (TimeoutError, socket.timeout) as exc:
            raise ResponsesProviderInvocationError(
                f"Responses provider request to {host} timed out",
                host=host,
                http_status=None,
                failure_kind="timeout",
            ) from exc
        except (error.URLError, OSError) as exc:
            raise ResponsesProviderInvocationError(
                f"Responses provider request to {host} failed during connection "
                f"({type(exc).__name__})",
                host=host,
                http_status=None,
                failure_kind="connection",
            ) from exc

        base_diagnostics: dict[str, object] = {
            "http_status": success_status,
            "body_bytes": len(raw_body),
        }
        content_type_text = _diagnostic_text(content_type)
        if content_type_text is not None:
            base_diagnostics["content_type"] = content_type_text

        try:
            decoded = raw_body.decode("utf-8")
        except UnicodeDecodeError as exc:
            raise ResponsesProviderResponseError(
                f"Responses provider response from {host} could not be decoded "
                "as UTF-8",
                diagnostics={**base_diagnostics, "body_kind": "not_utf8"},
            ) from exc
        try:
            response_payload = json.loads(decoded)
        except json.JSONDecodeError as exc:
            raise ResponsesProviderResponseError(
                f"Responses provider response from {host} was not valid JSON",
                diagnostics={**base_diagnostics, "body_kind": "not_json"},
            ) from exc
        if type(response_payload) is not dict:
            raise ResponsesProviderResponseError(
                f"Responses provider response from {host} must be a JSON object",
                diagnostics={
                    **base_diagnostics,
                    "body_kind": "not_object",
                    "payload_type": type(response_payload).__name__,
                },
            )
        final_text = _extract_final_text(response_payload)
        if final_text is None:
            raise ResponsesProviderResponseError(
                "Responses provider response did not contain non-empty final "
                "text",
                diagnostics={
                    **base_diagnostics,
                    "body_kind": "json_object",
                    **_payload_diagnostics(response_payload),
                },
            )
        return AITextResponse(content=final_text)
