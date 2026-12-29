"""Approved lazy Provider adapters; configuration and preflight perform zero calls."""

from __future__ import annotations

import ctypes
import hashlib
import json
import os
import time
from threading import BoundedSemaphore, Lock
import urllib.error
import urllib.request
from dataclasses import dataclass, replace
from datetime import date
from pathlib import Path
from typing import Callable, Mapping

from .config import AppConfig, validate_config, DEFAULT_MODEL_CONCURRENCY, MAX_MODEL_CONCURRENCY
from dataclasses import asdict

MAX_PROVIDER_RESPONSE_BYTES = 4 * 1024 * 1024
# Share of a package's per-attempt wait given to the fallback after the primary timed out.
FALLBACK_TIMEOUT_SHARE = 0.5
# Whole-request wait when neither the user nor the package sets one; the longest
# answer ever received took under eight minutes.
UNSET_WAIT_SECONDS = 900.0
_USE_APPLICATION_EFFORT_POLICY = object()
_AGENT_PLAN_ENDPOINT = "https://ark.cn-beijing.volces.com/api/plan/v3/chat/completions"
_AGENT_PLAN_K3_EFFORT_POLICY = "agent-plan-kimi-k3-low:v1"


class ProviderConfigurationError(RuntimeError):
    """Provider configuration or an OS credential reference is unusable."""


class ProviderInvocationError(RuntimeError):
    """The explicitly authorized invocation failed without persisting raw data."""


class OSCredentialResolver:
    """Resolve an opaque reference only when an invocation actually starts."""

    def __init__(self, environ: Mapping[str, str] | None = None) -> None:
        self._environ = os.environ if environ is None else environ

    def resolve(self, reference: str) -> str:
        if reference.startswith("env:"):
            name = reference[4:]
            if not name or name not in self._environ or not self._environ[name]:
                raise ProviderConfigurationError("credential reference is unavailable")
            return self._environ[name]
        if reference.startswith("windows-credential:"):
            if os.name != "nt":
                raise ProviderConfigurationError("Windows Credential Manager is unavailable")
            return self._windows_credential(reference.split(":", 1)[1])
        if reference.startswith(("keyring:", "os-credential:")):
            target = reference.split(":", 1)[1]
            try:
                import keyring  # type: ignore
            except ImportError as exc:
                raise ProviderConfigurationError("OS keyring support is unavailable") from exc
            value = keyring.get_password("local-doc-output-app", target)
            if not value:
                raise ProviderConfigurationError("credential reference is unavailable")
            return value
        raise ProviderConfigurationError("credential reference prefix is unsupported")

    @staticmethod
    def _windows_credential(target: str) -> str:
        class CREDENTIALW(ctypes.Structure):
            _fields_ = [
                ("Flags", ctypes.c_uint32),
                ("Type", ctypes.c_uint32),
                ("TargetName", ctypes.c_wchar_p),
                ("Comment", ctypes.c_wchar_p),
                ("LastWrittenLow", ctypes.c_uint32),
                ("LastWrittenHigh", ctypes.c_uint32),
                ("CredentialBlobSize", ctypes.c_uint32),
                ("CredentialBlob", ctypes.POINTER(ctypes.c_ubyte)),
                ("Persist", ctypes.c_uint32),
                ("AttributeCount", ctypes.c_uint32),
                ("Attributes", ctypes.c_void_p),
                ("TargetAlias", ctypes.c_wchar_p),
                ("UserName", ctypes.c_wchar_p),
            ]

        pointer = ctypes.POINTER(CREDENTIALW)()
        advapi = ctypes.WinDLL("Advapi32.dll")
        advapi.CredReadW.argtypes = [ctypes.c_wchar_p, ctypes.c_uint32, ctypes.c_uint32, ctypes.POINTER(ctypes.POINTER(CREDENTIALW))]
        advapi.CredReadW.restype = ctypes.c_int
        advapi.CredFree.argtypes = [ctypes.c_void_p]
        if not target or not advapi.CredReadW(target, 1, 0, ctypes.byref(pointer)):
            raise ProviderConfigurationError("credential reference is unavailable")
        try:
            credential = pointer.contents
            raw = ctypes.string_at(credential.CredentialBlob, credential.CredentialBlobSize)
            for encoding in ("utf-16-le", "utf-8"):
                try:
                    value = raw.decode(encoding).rstrip("\x00")
                    if value:
                        return value
                except UnicodeDecodeError:
                    continue
            raise ProviderConfigurationError("credential value encoding is unsupported")
        finally:
            advapi.CredFree(pointer)


@dataclass(frozen=True, slots=True)
class ProviderPlan:
    provider: str
    endpoint: str
    model: str
    credential_reference: str
    call_budget: int
    config_identity: str
    ready: bool
    detail: str
    max_tokens: int | None = None
    thinking_policy: str | None = None
    timeout_seconds: float | None = None
    fallback_model: str = ""
    model_concurrency: int = 1
    budget_requires_planning: bool = False
    reasoning_effort: str | None = None
    fallback_reasoning_effort: str | None = None
    reasoning_effort_source: str = "omitted"
    fallback_reasoning_effort_source: str = "omitted"
    reasoning_effort_policy: str | None = None
    fallback_reasoning_effort_policy: str | None = None
    # Package-declared per-model temperature; any other model keeps the deterministic 0.
    model_temperatures: tuple[tuple[str, float], ...] = ()


def _effective_reasoning_effort(config, model, override):
    if override is not _USE_APPLICATION_EFFORT_POLICY:
        return override, "explicit_omit" if override is None else "explicit", None
    if (config.provider == "openai-compatible" and config.provider_endpoint == _AGENT_PLAN_ENDPOINT
            and model == "kimi-k3" and config.provider_thinking_policy == "omit"):
        return "low", "application_policy", _AGENT_PLAN_K3_EFFORT_POLICY
    return None, "omitted", None


def _request_thinking_policy(plan, model, request):
    """Honor optional extraction hints only on verified adapters, after user overrides."""
    source = plan.reasoning_effort_source if model == plan.model else plan.fallback_reasoning_effort_source
    if (getattr(request, "thinking_policy", None) == "disabled"
            and source not in {"explicit", "explicit_omit"}
            and plan.thinking_policy == "omit" and plan.endpoint == _AGENT_PLAN_ENDPOINT
            and model == "deepseek-v4.1-flash"):
        return "disabled"
    return plan.thinking_policy


def _request_effort(plan, model, request):
    """Optional package policy; explicit user plans and unsupported models keep their settings."""
    primary = model == plan.model
    effort = plan.reasoning_effort if primary else plan.fallback_reasoning_effort
    source = plan.reasoning_effort_source if primary else plan.fallback_reasoning_effort_source
    policy = plan.reasoning_effort_policy if primary else plan.fallback_reasoning_effort_policy
    desired = getattr(request, "reasoning_effort", None)
    if _request_thinking_policy(plan, model, request) == "disabled" and plan.thinking_policy != "disabled":
        return None, "package_request", "supported-request-thinking:v1"
    if (desired is not None and source not in {"explicit", "explicit_omit"}
            and plan.thinking_policy == "omit" and plan.endpoint == _AGENT_PLAN_ENDPOINT
            and model in {"kimi-k2.8-preview", "kimi-k3", "deepseek-v4.1-flash"}):
        return desired, "package_request", "supported-request-effort:v1"
    return effort, source, policy


def _validate_reasoning_efforts(provider: str, thinking_policy: str | None, model: str,
                                fallback_model: str, primary: str | None, fallback: str | None) -> None:
    for effort in (primary, fallback):
        if effort is not None and (type(effort) is not str or effort not in {"low", "high", "max"}):
            raise ProviderConfigurationError("reasoning effort must be low, high, max or None")
    if primary is None and fallback is None:
        return
    if provider != "openai-compatible" or thinking_policy != "omit":
        raise ProviderConfigurationError("reasoning effort requires an explicit compatible thinking plan")
    if fallback is not None and (not fallback_model or fallback_model == model):
        raise ProviderConfigurationError("fallback reasoning effort requires a distinct fallback model")


def provider_plan(config: AppConfig, *, requires_ai: bool, planned_call_budget: int | None = None,
                  reasoning_effort: str | None | object = _USE_APPLICATION_EFFORT_POLICY,
                  fallback_reasoning_effort: str | None | object = _USE_APPLICATION_EFFORT_POLICY,
                  model_temperatures: dict[str, float] | None = None) -> ProviderPlan:
    config = validate_config(asdict(config))
    from .config import MODEL_REQUIRED_TEMPERATURES
    # A model whose service accepts only one temperature always gets it, for the models
    # this plan actually uses; package-declared temperatures apply to the others.
    required = {name: value for name, value in MODEL_REQUIRED_TEMPERATURES.items()
                if name in {config.model, config.fallback_model}}
    temperatures = tuple(sorted({**(model_temperatures or {}), **required}.items()))
    if any(type(model) is not str or not model or type(value) not in {int, float} or not 0 <= value <= 2
           for model, value in temperatures):
        raise ProviderConfigurationError("model temperatures must map model names to numbers in 0..2")
    reasoning_effort, effort_source, effort_policy = _effective_reasoning_effort(
        config, config.model if requires_ai else "", reasoning_effort)
    fallback_reasoning_effort, fallback_effort_source, fallback_effort_policy = _effective_reasoning_effort(
        config, config.fallback_model if requires_ai and config.fallback_model != config.model else "",
        fallback_reasoning_effort)
    _validate_reasoning_efforts(config.provider if requires_ai else "not-applicable",
        config.provider_thinking_policy, config.model, config.fallback_model,
        reasoning_effort, fallback_reasoning_effort)
    if not requires_ai:
        return ProviderPlan("not-applicable", "", "", "", 0, "local-no-provider", True, "当前功能不需要智能服务")
    provider = config.provider
    if provider == "fixed-response":
        complete = bool(config.credential_reference and os.environ.get("LDOS_PHASE_B_DOCUMENT_DATE"))
        detail = "本机固定响应（测试模式，不调用智能服务）已配置" if complete else "需配置固定响应文件引用与文档日期"
        identity = hashlib.sha256(
            f"fixed-response\0{config.credential_reference}\0{os.environ.get('LDOS_PHASE_B_DOCUMENT_DATE','')}".encode("utf-8")
        ).hexdigest()
        return ProviderPlan(provider, "", "fixed-response", config.credential_reference, 0, f"fixed-response:{identity}", complete, detail)
    if planned_call_budget is not None and (type(planned_call_budget) is not int or planned_call_budget < 0):
        raise ProviderConfigurationError("planned call budget must be a non-negative integer")
    budget_requires_planning = config.provider_call_budget is None and planned_call_budget is None
    call_budget = (planned_call_budget if config.provider_call_budget is None else config.provider_call_budget)
    credential_reference_is_os_managed = bool(config.credential_reference) and not config.credential_reference.startswith("env:")
    complete = (
        provider == "openai-compatible"
        and bool(config.provider_endpoint)
        and bool(config.model)
        and credential_reference_is_os_managed
        and (call_budget is None or call_budget > 0)
        and config.provider_max_tokens is not None
        and config.provider_thinking_policy is not None
    )
    material = "\0".join(
        (provider, config.provider_endpoint, config.model, config.credential_reference, str(call_budget),
         str(config.provider_max_tokens), str(config.provider_thinking_policy), str(config.provider_timeout_seconds),
         "stream=true;include_usage=true;temperature=0;response_format=json_object", str(config.workbook_visuals), config.fallback_model, str(config.model_concurrency))
    ).encode("utf-8")
    if reasoning_effort is not None or fallback_reasoning_effort is not None:
        material += b"\0reasoning-effort-v1\0" + json.dumps(
            {"primary": [config.model, reasoning_effort],
             "fallback": [config.fallback_model, fallback_reasoning_effort]},
            ensure_ascii=False, sort_keys=True, separators=(",", ":")).encode("utf-8")
    policies = {role: policy for role, policy in
                (("primary", effort_policy), ("fallback", fallback_effort_policy)) if policy is not None}
    if policies:
        material += b"\0application-effort-policy\0" + json.dumps(
            policies, sort_keys=True, separators=(",", ":")).encode("utf-8")
    if temperatures:
        material += b"\0model-temperature-v1\0" + json.dumps(temperatures, separators=(",", ":")).encode("utf-8")
    detail = "智能服务配置已填好；实际连接将在处理文件时检查" if complete else "请在设置中填写服务接口地址、模型及密钥在系统中的名称"
    return ProviderPlan(
        provider,
        config.provider_endpoint,
        config.model,
        config.credential_reference,
        0 if call_budget is None else call_budget,
        f"provider-config:{hashlib.sha256(material).hexdigest()}",
        complete,
        detail,
        config.provider_max_tokens,
        config.provider_thinking_policy,
        config.provider_timeout_seconds,
        config.fallback_model,
        config.model_concurrency or DEFAULT_MODEL_CONCURRENCY,
        budget_requires_planning,
        reasoning_effort,
        fallback_reasoning_effort,
        effort_source,
        fallback_effort_source,
        effort_policy,
        fallback_effort_policy,
        temperatures,
    )


class FixedResponseAITextService:
    capabilities = frozenset({"ai.text.generate"})
    provider_call_cost = 0

    def __init__(self, reference: str, resolver: OSCredentialResolver) -> None:
        self._reference = reference
        self._resolver = resolver

    def generate_text(self, request):
        from local_doc_output.ai_structuring import AITextResponse

        path = Path(self._resolver.resolve(self._reference)).expanduser()
        if path.is_symlink() or not path.is_file():
            raise ProviderConfigurationError("fixed response reference is not a regular file")
        try:
            content = path.read_text(encoding="utf-8")
        except (OSError, UnicodeError) as exc:
            raise ProviderConfigurationError("fixed response is unreadable") from exc
        if not content.strip():
            raise ProviderConfigurationError("fixed response is empty")
        return AITextResponse(content)


def _provider_error(error: urllib.error.HTTPError) -> dict[str, str]:
    """The service's own error code/type/message for a rejected request; never request or business content."""
    try:
        value = json.loads((error.read(8192) or b"").decode("utf-8", "replace"))
    except Exception:
        return {}
    detail = value.get("error") if isinstance(value, dict) else None
    if not isinstance(detail, dict):
        return {}
    return {f"provider_error_{key}": str(detail[key]) for key in ("code", "type", "param", "message")
            if isinstance(detail.get(key), (str, int)) and str(detail[key])}


class _RejectRedirectHandler(urllib.request.HTTPRedirectHandler):
    """Never replay an authenticated request to a redirect target."""

    def redirect_request(self, req, fp, code, msg, headers, newurl):  # noqa: ANN001
        raise ProviderInvocationError("provider redirect is forbidden")


def _open_without_redirects(request: urllib.request.Request, *, timeout: float | None):
    opener = urllib.request.build_opener(_RejectRedirectHandler())
    return opener.open(request, timeout=timeout)


def _is_hollow(content: str) -> bool:
    """An answer that lists records but fills in none of them; an empty list is a real answer."""
    try:
        value = json.loads(content.strip().removeprefix("```json").removesuffix("```"))
    except ValueError:
        return False
    listed = False
    pending = [value]
    while pending:
        item = pending.pop()
        if isinstance(item, dict):
            pending.extend(item.values())
        elif isinstance(item, list):
            listed = listed or any(isinstance(entry, dict) for entry in item)
            pending.extend(item)
        elif item is not None and item != "":
            return False
    return listed


class OpenAICompatibleAITextService:
    """One frozen run adapter, sharing primary/fallback concurrency and accounting."""

    capabilities = frozenset({"ai.text.generate", "ai.text.model-role"})
    provider_call_cost = 1

    def __init__(self, plan: ProviderPlan, resolver: OSCredentialResolver, *,
                 opener: Callable[..., object] = _open_without_redirects,
                 timeout_seconds: float | None = None) -> None:
        if (not plan.ready or plan.provider != "openai-compatible" or plan.max_tokens is None
                or plan.thinking_policy is None):
            raise ProviderConfigurationError("provider plan is incomplete")
        if timeout_seconds is not None and timeout_seconds != plan.timeout_seconds:
            raise ProviderConfigurationError("timeout must match the frozen provider plan")
        if type(plan.model_concurrency) is not int or not 1 <= plan.model_concurrency <= MAX_MODEL_CONCURRENCY:
            raise ProviderConfigurationError(f"model concurrency must be in 1..{MAX_MODEL_CONCURRENCY}")
        _validate_reasoning_efforts(plan.provider, plan.thinking_policy, plan.model,
            plan.fallback_model, plan.reasoning_effort, plan.fallback_reasoning_effort)
        self._plan, self._resolver, self._opener = plan, resolver, opener
        self._counter_lock = Lock()
        self._reservation_lock = Lock()
        self._request_slots = BoundedSemaphore(plan.model_concurrency)
        self._direct_calls_used = 0
        self._physical_requests = 0
        self._attempts: list[dict[str, object]] = []

    def operational_snapshot(self) -> dict[str, object]:
        """Copy only safe measured metadata, including all currently in-flight calls."""
        from local_doc_output.phase_b.errors import safe_endpoint, safe_attempt
        with self._counter_lock:
            attempts = [safe_attempt(row) for row in self._attempts]
            used = self._physical_requests
        return {
            "component": "provider", "endpoint": safe_endpoint(self._plan.endpoint),
            "model": self._plan.model, "provider_calls_used": used,
            "provider_call_budget": self._plan.call_budget,
            "model_concurrency": self._plan.model_concurrency,
            "timeout_ms": None if self._plan.timeout_seconds is None else round(self._plan.timeout_seconds * 1000),
            "attempts": [row for row in attempts if row is not None],
        }

    def generate_text(self, request):
        def reserve():
            from local_doc_output.phase_b.errors import RunContractError
            with self._counter_lock:
                if self._direct_calls_used >= self._plan.call_budget:
                    raise RunContractError("PROVIDER_CALL_BUDGET_EXHAUSTED", "the authorized Provider call budget is exhausted")
                self._direct_calls_used += 1
        return self.generate_text_with_call_accounting(request, reserve)

    def _reserve_attempt(self, reserve_call, row: dict[str, object]) -> None:
        from local_doc_output.phase_b.errors import RunContractError
        # The reservation lock protects both the callback and the adapter count.
        # Neither this lock nor the counter lock is held over credential or I/O.
        with self._reservation_lock:
            with self._counter_lock:
                exhausted = self._physical_requests >= self._plan.call_budget
            if exhausted:
                raise RunContractError("PROVIDER_CALL_BUDGET_EXHAUSTED", "the authorized Provider call budget is exhausted")
            reserve_call()
            with self._counter_lock:
                self._physical_requests += 1
                row["sequence"] = self._physical_requests
                self._attempts.append(row)

    @staticmethod
    def _transport_category(error: BaseException) -> str:
        from local_doc_output.phase_b.errors import exception_chain
        if any(row["exception_type"] in {"TimeoutError", "TimeoutExpired"} for row in exception_chain(error)):
            return "timeout"
        code = getattr(error, "code", None)
        if code in {401, 403}:
            return "authentication_or_permission"
        if code == 429:
            return "rate_limit"
        return "transport"

    def generate_text_with_call_accounting(self, request, reserve_call):
        from local_doc_output.ai_structuring import SafeFailureDiagnostic, request_timeout
        from local_doc_output.phase_b.errors import (
            current_request_context, elapsed_milliseconds, exception_chain,
        )
        from local_doc_output.chat_completions_provider import (
            ChatCompletionsProviderConfig, ChatCompletionsProviderError,
            build_chat_completions_request_body, parse_chat_completions_response, read_chat_stream,
        )
        if self._plan.budget_requires_planning:
            raise ProviderConfigurationError("the material-group call plan must be frozen before invocation")
        role = getattr(request, "model_role", None)
        fallback_model = self._plan.fallback_model if self._plan.fallback_model != self._plan.model else ""
        if role == "primary":
            models = (self._plan.model,)
        elif role == "fallback":
            # No distinct fallback configured: the primary answers and the
            # response reports role "primary", leaving the notice to the package.
            models = (fallback_model or self._plan.model,)
        else:
            models = tuple(dict.fromkeys(model for model in (self._plan.model, self._plan.fallback_model) if model))
        efforts = {model: _request_effort(self._plan, model, request) for model in models}
        thinking = {model: _request_thinking_policy(self._plan, model, request) for model in models}
        try:
            bodies = [build_chat_completions_request_body(ChatCompletionsProviderConfig(
                endpoint_url=self._plan.endpoint, model=model, api_key_env="UNUSED_OS_REFERENCE",
                max_tokens=self._plan.max_tokens, thinking_policy=thinking[model],
                timeout_seconds=self._plan.timeout_seconds,
                reasoning_effort=efforts[model][0],
                temperature=dict(self._plan.model_temperatures).get(model, 0),
            ), request, stream=True) for model in models]
        except ChatCompletionsProviderError as exc:
            failure = ProviderInvocationError("provider request configuration is invalid")
            failure.safe_diagnostic = exc.safe_diagnostic
            failure.operation_diagnostic = {**self.operational_snapshot(), "category": "configuration"}
            raise failure from exc
        request_identity = hashlib.sha256(bodies[0]).hexdigest()
        context = current_request_context()
        previous_failure: BaseException | None = None
        # One slot follows the logical request through its configured fallback.
        # Primary and fallback cannot independently exceed the same run limit.
        with self._request_slots:
            credential = ""
            try:
                try:
                    credential = self._resolver.resolve(self._plan.credential_reference)
                    if type(credential) is not str or not credential.strip() or any(ord(ch) < 32 or ord(ch) == 127 for ch in credential):
                        raise ProviderConfigurationError("credential reference is unavailable")
                except Exception as exc:
                    failure = ProviderConfigurationError("credential reference is unavailable")
                    failure.safe_diagnostic = SafeFailureDiagnostic("PROVIDER_CONFIG_INVALID", "$.provider")
                    failure.operation_diagnostic = {**self.operational_snapshot(), "category": "configuration"}
                    raise failure from exc
                attempts = list(zip(models, bodies))
                read_retry_used = False
                for index, (model, body) in enumerate(attempts):
                    effective_timeout = request_timeout(request, self._plan.timeout_seconds)
                    # Route v1.1 §6.9: after the primary used up a package's per-attempt
                    # wait, the fallback gets half of it, not a second full wait.
                    attempt_cap = getattr(request, "attempt_timeout_seconds", None)
                    if (index > 0 and attempt_cap is not None and previous_failure is not None
                            and self._transport_category(previous_failure) == "timeout"):
                        share = float(attempt_cap) * FALLBACK_TIMEOUT_SHARE
                        effective_timeout = share if effective_timeout is None else min(effective_timeout, share)
                    row = {
                        "request_identity": request_identity,
                        "request_body_sha256": hashlib.sha256(body).hexdigest(),
                        "requested_reasoning_effort": efforts[model][0],
                        "requested_thinking_policy": thinking[model],
                        "reasoning_effort_source": efforts[model][1],
                        "reasoning_effort_policy": efforts[model][2],
                        "requested_max_tokens": self._plan.max_tokens,
                        "group_id": context.get("group_id") or request_identity,
                        **({"run_group": context["run_group"]} if context.get("run_group") else {}),
                        "source_names": context.get("source_names", ()),
                        "stage": context.get("stage") or "MODEL_REQUEST",
                        "attempt": index + 1, "model": model,
                        "timeout_ms": None if effective_timeout is None else round(effective_timeout * 1000),
                        "outcome": "in_flight",
                    }
                    if effective_timeout is None:
                        effective_timeout = UNSET_WAIT_SECONDS
                        row["timeout_ms"] = round(effective_timeout * 1000)
                    # No physical call is reserved just for reading credentials.
                    # Reservation errors are not retried as transport errors.
                    try:
                        self._reserve_attempt(reserve_call, row)
                    except Exception as exc:
                        exc.operation_diagnostic = {**self.operational_snapshot(), "category": "budget"}
                        if previous_failure is not None:
                            raise exc from previous_failure
                        raise
                    started = time.monotonic()
                    http_request = None
                    response_value = None
                    response_metadata = {}
                    caught: BaseException | None = None
                    category = "response"
                    try:
                        http_request = urllib.request.Request(self._plan.endpoint, data=body,
                            headers={"Authorization": f"Bearer {credential}", "Content-Type": "application/json"}, method="POST")
                        with self._opener(http_request, timeout=effective_timeout) as response:
                            with self._counter_lock:
                                if type(response.status) is int:
                                    row["status_code"] = response.status
                            if type(response.status) is not int or not 200 <= response.status < 300:
                                if type(response.status) is int:
                                    raise urllib.error.HTTPError(self._plan.endpoint, response.status, "request failed", {}, None)
                                raise ProviderInvocationError("provider HTTP status is invalid")
                            # Whole-request wait, not an idle gap between streamed chunks.
                            raw = read_chat_stream(response, diagnostics=response_metadata,
                                deadline=None if effective_timeout is None else started + effective_timeout)
                        response_value = parse_chat_completions_response(raw, expected_model=model, max_tokens=self._plan.max_tokens, diagnostics=response_metadata)
                    except ChatCompletionsProviderError as exc:
                        caught = exc
                    except Exception as exc:
                        caught = exc
                        category = self._transport_category(exc)
                    except BaseException as exc:
                        caught = exc
                        category = "interrupted"
                        raise
                    finally:
                        if http_request is not None:
                            http_request.remove_header("Authorization")
                        with self._counter_lock:
                            from local_doc_output.phase_b.errors import safe_response_metadata
                            response_detail = safe_response_metadata(response_metadata)
                            if response_detail is not None:
                                row["response"] = response_detail
                            row["elapsed_ms"] = elapsed_milliseconds(time.monotonic() - started)
                            row["outcome"] = "succeeded" if response_value is not None else category
                            if caught is not None:
                                row["exception_type"] = type(caught).__name__
                                row["exception_chain"] = exception_chain(caught)
                                code = getattr(caught, "code", None)
                                if type(code) is int and 100 <= code <= 599:
                                    row["status_code"] = code
                                if isinstance(caught, urllib.error.HTTPError):
                                    row.update(_provider_error(caught))
                            usage = getattr(response_value, "usage", None)
                            for key in ("input_tokens", "output_tokens", "total_tokens"):
                                value = getattr(usage, key, response_metadata.get(key))
                                if type(value) is int and value >= 0:
                                    row[key] = value
                    if response_value is not None:
                        with self._counter_lock:
                            spare_calls = self._plan.call_budget - self._physical_requests
                        if index == 0 and spare_calls and _is_hollow(response_value.content):
                            # The service sometimes reasons normally and then writes a shell
                            # such as {"documents":[{}]}. The same request normally succeeds.
                            with self._counter_lock:
                                row["outcome"] = "empty_answer"
                            attempts.insert(1, (model, body))
                            continue
                        if role is not None:
                            return replace(response_value, model=model,
                                           model_role="primary" if model == self._plan.model else "fallback")
                        return response_value
                    assert caught is not None
                    retryable = not isinstance(caught, ChatCompletionsProviderError) and (
                        caught.code in {404, 408, 429, 500, 502, 503, 504}
                        if isinstance(caught, urllib.error.HTTPError)
                        else isinstance(caught, (urllib.error.URLError, TimeoutError, ConnectionError))
                    )
                    # Use the existing distinct backup once for a confirmed
                    # output-limit failure; never retry business or refusal errors.
                    length_failure = (
                        isinstance(caught, ChatCompletionsProviderError)
                        and caught.safe_diagnostic.code == "PROVIDER_INCOMPLETE"
                        and response_metadata.get("finish_reason") == "length"
                    )
                    retryable = retryable or length_failure
                    # The primary occasionally never stops writing; the same request
                    # normally finishes on a second try, while the backup often takes
                    # minutes. Repeat once first, keeping one call for the backup.
                    with self._counter_lock:
                        spare_calls = self._plan.call_budget - self._physical_requests
                    if length_failure and index == 0 and len(attempts) > 1 and spare_calls >= 2:
                        attempts.insert(1, (model, body))
                    if retryable and index + 1 < len(attempts):
                        previous_failure = caught
                        continue
                    # One fresh connection for a proven incomplete/interrupted
                    # response read, after any configured fallback. Reuse the
                    # same body and slot; reserve and report this physical call.
                    with self._counter_lock:
                        remaining_budget = self._physical_requests < self._plan.call_budget
                    if (remaining_budget and not read_retry_used and isinstance(caught, ConnectionError)
                            and response_metadata.get("length_check") in {"short_read", "interrupted"}):
                        read_retry_used = True
                        attempts.append((model, body))
                        previous_failure = caught
                        continue
                    failure = ProviderInvocationError("provider response rejected" if isinstance(caught, ChatCompletionsProviderError)
                                                      else "provider invocation failed")
                    failure.safe_diagnostic = (caught.safe_diagnostic if isinstance(caught, ChatCompletionsProviderError)
                                               else SafeFailureDiagnostic("PROVIDER_TRANSPORT_FAILED", "$.provider"))
                    failure.operation_diagnostic = {**self.operational_snapshot(), "category": category,
                                                    "request_identity": request_identity}
                    raise failure from caught
            finally:
                credential = ""

def build_provider_service(
    plan: ProviderPlan,
    *,
    resolver: OSCredentialResolver | None = None,
    opener: Callable[..., object] = _open_without_redirects,
):
    """Build an injected service without resolving credentials or making calls."""

    if not plan.ready:
        raise ProviderConfigurationError(plan.detail)
    resolver = resolver or OSCredentialResolver()
    if plan.provider == "fixed-response":
        return FixedResponseAITextService(plan.credential_reference, resolver)
    if plan.provider == "openai-compatible":
        return OpenAICompatibleAITextService(plan, resolver, opener=opener)
    raise ProviderConfigurationError("provider mapping is unsupported")


def document_date_from_environment() -> date:
    value = os.environ.get("LDOS_PHASE_B_DOCUMENT_DATE")
    if not value:
        raise ProviderConfigurationError("document date is missing")
    try:
        return date.fromisoformat(value)
    except ValueError as exc:
        raise ProviderConfigurationError("document date is invalid") from exc
