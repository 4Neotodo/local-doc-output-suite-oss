"""Minimal AI text-to-structured-business-result execution contract."""

from __future__ import annotations

import math
import re
from collections.abc import Mapping
from dataclasses import dataclass
from typing import Protocol, runtime_checkable

from .spec_packages import (
    SpecificationPackage,
    SpecificationPackageDescriptor,
)
from .source_materials import AIImageMaterial, AITextMaterial, validate_ai_images, validate_ai_text_materials
from .phase_b.errors import request_diagnostic_context


AI_TEXT_GENERATION_CAPABILITY = "ai.text.generate"
# A request may name the configured model role it must use (no failover); the
# response then reports the model and role that actually answered.
AI_TEXT_MODEL_ROLE_CAPABILITY = "ai.text.model-role"
AI_TEXT_MODEL_ROLES = ("primary", "fallback")


# Only catalog text and schema field names may cross the persistent failure boundary.
_SAFE_FAILURE_CATALOG = {
    "INPUT_ROLE_INVALID": ("输入材料角色不完整或有冲突。", "请选择一份出货 PI 和至少一份工厂箱单，并核对文件角色。"),
    "MATERIAL_CONTENT_UNREADABLE": ("本次未能读取必要材料。", "查看读取或转换阶段的诊断，核对文件是否可打开；不能据此判断业务字段错误。"),
    "NO_USABLE_RESULT": ("本次尚未取得可用于输出的明细。", "查看识别及服务阶段诊断；地址、PO 或发票号缺失本身不阻断输出。"),
    "COMMIT_STAGING_FAILED": ("本次结果无法完整准备或备份，因此未提交。", "检查候选文件是否完整、文件是否被占用，以及输出位置的可用空间和写入权限；问题解除后返回检查文件，重新生成结果。"),
    "COMMIT_FAILED_ROLLED_BACK": ("保存过程中断，应用已完成该次提交的自动回滚。", "检查文件占用、写入权限和可用空间；问题解除后返回检查文件，重新处理。"),
    "STRUCTURE_INVALID": ("结构化结果不符合业务合同。", "核对材料及结构化字段后，以新 run 重试；不要自动扩大预算。"),
    "SINGLE_LINE_REQUIRED": ("该分组或单行字段含换行。", "保留源 description 的多行原文，仅将 description_group 按单行合同重新结构化。"),
    "NUMERIC_BINDING_REQUIRED": ("数值缺少明确的源单元格定位。", "补齐同一源文件、工作表和单元格定位；不得猜数或使用显示值。"),
    "NUMERIC_SOURCE_UNAVAILABLE": ("源单元格不是可用数值，或公式没有原始缓存。", "核对原始单元格及其缓存；必要时由用户提供已确认的新输入，不得自行计算缓存。"),
    "NUMERIC_SOURCE_CONFLICT": ("结构化数值与所定位原始单元格真值冲突。", "复核源定位和存储精度；不得按显示位数截断、舍入或静默替换。"),
    "VISUAL_SOURCE_INVALID": ("视觉材料的来源、工作表、图像或受控渲染器不可用。", "检查受控视觉适配器及源定位；该视觉场景保持拒绝，不静默丢图。"),
    "PROVIDER_CONFIG_INVALID": ("显式 Provider 配置或凭据引用不可用。", "检查接口、模型、生成参数和系统凭据引用；配置检查不发送请求。"),
    "PROVIDER_TRANSPORT_FAILED": ("本次 Provider 请求未正常完成。", "查看本次连接、模型等待时限及已用次数；已配置的备用尝试也记录在同次诊断中。超时不等于额度耗尽或输入错误。处理后再明确重新开始。"),
    "PROVIDER_MODEL_MISMATCH": ("响应模型身份与已配置模型不一致。", "核对端点和预期模型；不得接受其他模型或自动 fallback。"),
    "PROVIDER_INCOMPLETE": ("响应未以正常 stop 完整结束。", "检查输出上限及该次请求记录；本次结果不可提交，重试须新 run 和明确额度。"),
    "PROVIDER_USAGE_INVALID": ("响应 token usage 缺失、不完整或不一致。", "核对服务的 usage 合同和显式输出上限；不得将该响应标为成功。"),
    "PROVIDER_RESPONSE_INVALID": ("响应不符合严格单一文本结果合同。", "核对 Provider 返回结构；不要在报告中复制原始响应或异常原文。"),
}
# Plain-language display catalog (UI/display layer only; never persisted to disk).
_SAFE_FAILURE_DISPLAY_CATALOG = {
    "INPUT_ROLE_INVALID": ("输入材料不完整或文件分类有冲突。", "请选择一份出货 PI 和至少一份工厂箱单，并核对每份文件的分类。"),
    "MATERIAL_CONTENT_UNREADABLE": ("本次未能读取必要材料。", "请到技术维护查看读取或转换阶段的处理记录，并确认文件能正常打开；这不代表文件内容有误。"),
    "NO_USABLE_RESULT": ("本次尚未取得可用于输出的明细。", "请到技术维护查看智能服务的处理记录；地址、采购单号（PO）或发票号缺失本身不会阻止生成结果。"),
    "COMMIT_STAGING_FAILED": ("本次结果无法完整准备或备份，尚未保存。", "请检查本次结果文件是否完整、目标文件是否被占用，以及保存位置的可用空间和写入权限；问题解除后返回检查文件，重新生成结果。"),
    "COMMIT_FAILED_ROLLED_BACK": ("保存过程中断，应用已自动恢复为保存前的原有文件。", "请检查文件占用、写入权限和可用空间；问题解除后返回检查文件，重新处理。"),
    "STRUCTURE_INVALID": ("智能服务返回的内容不完整或格式不对。", "请核对输入材料后重新开始处理，不要自动增加调用额度。"),
    "SINGLE_LINE_REQUIRED": ("该分组或单行栏位包含换行。", "请保留原描述的多行内容，仅将分组名称按单行重新整理后再试。"),
    "NUMERIC_BINDING_REQUIRED": ("识别出的数值缺少对应的原件位置。", "请核对同一原文件、工作表和对应单元格的原值，不要估算或直接按显示值填写。"),
    "NUMERIC_SOURCE_UNAVAILABLE": ("原表对应单元格不是可用数字，或公式尚未保存计算结果。", "请用表格软件打开原文件确认该格数值并重新保存后再试，不要自行估算。"),
    "NUMERIC_SOURCE_CONFLICT": ("识别出的数值与原表对应单元格里的实际数值不一致。", "请对照原表对应单元格核对实际数值和小数位数，不要按四舍五入后的显示值替代。"),
    "VISUAL_SOURCE_INVALID": ("图片或表格画面无法读取，或文件转换工具不可用。", "请到设置中检查转换工具状态并确认原文件可正常打开；应用不会跳过图片继续生成，请处理后重试。"),
    "PROVIDER_CONFIG_INVALID": ("智能服务配置或密钥不可用。", "请到设置中检查服务地址、模型名称、参数和密钥；检查配置不会发送网络请求。"),
    "PROVIDER_TRANSPORT_FAILED": ("本次智能服务请求未正常完成。", "请查看网络连接、等待时间设置及已用次数；已配置的备用模型尝试也记在同次处理记录中。超时不代表额度用完或输入文件有误，处理后再重新开始。"),
    "PROVIDER_MODEL_MISMATCH": ("智能服务实际返回的模型与设置中配置的模型不一致。", "请到设置中核对服务地址和模型名称；应用不会自动改用其他模型，请修正后重试。"),
    "PROVIDER_INCOMPLETE": ("智能服务返回的内容在结束前被截断，未完整输出。", "请检查输出上限设置和本次处理记录；本次结果不能保存，处理后再重新开始。"),
    "PROVIDER_USAGE_INVALID": ("智能服务返回的用量统计缺失或不完整，无法确认本次结果有效。", "请核对智能服务配置和输出上限设置，不要将此次结果作为成功结果使用。"),
    "PROVIDER_RESPONSE_INVALID": ("智能服务返回的格式不对，无法提取结果。", "请到设置中核对智能服务配置或更换可用模型；向维护人员反馈时请导出处理记录，不要复制原始返回内容。"),
}
_SAFE_FIELD_NAMES = frozenset("invoice packing_list lines additional_charges invoice_no invoice_no_candidates pi_no pi_numbers customer_contract_no seller_name seller_address customer_name customer_address shipped_from shipped_to delivery_term currency main_mark side_mark line_id item_no description_group description quantity unit_price amount po_no factory_code source_ref matched_invoice_line_id pallet_group_id is_pallet_group_anchor pallet_no pcs_per_carton cartons crate_pallets net_weight gross_weight carton_size_cm pallet_size_cm length width height row_po_no header_po_no source_pi_ref source_pl_ref numeric_sources source_cell shipped_from_country shipped_to_country provider model finish_reason usage max_tokens thinking_policy timeout_seconds source_materials images worksheet_name page_number".split())


def _safe_field(value: object) -> str:
    if type(value) is not str or len(value) > 180 or not re.fullmatch(r"\$(?:\.[a-z_]+|\[[0-9]{1,6}\])*", value):
        return "$"
    return value if all(name in _SAFE_FIELD_NAMES for name in re.findall(r"\.([a-z_]+)", value)) else "$"


@dataclass(frozen=True, slots=True)
class SafeFailureDiagnostic:
    code: str = "STRUCTURE_INVALID"
    field: str = "$"

    def __post_init__(self) -> None:
        if type(self.code) is not str or self.code not in _SAFE_FAILURE_CATALOG:
            raise ValueError("unknown safe diagnostic code")
        if _safe_field(self.field) != self.field:
            raise ValueError("diagnostic field must be a bounded schema path")

    def as_dict(self) -> dict[str, str]:
        reason, action = _SAFE_FAILURE_CATALOG[self.code]
        return {"code": self.code, "field": self.field, "reason": reason, "next_action": action}

    def describe(self) -> str:
        value = self.as_dict()
        return f"字段：{value['field']}。原因：{value['reason']} 下一行动：{value['next_action']}"


_SAFE_FAILURE_EXACT_TEXT_MAP: dict[str, str] = {}
_SAFE_FAILURE_DESCRIBE_PAIRS: dict[tuple[str, str], tuple[str, str]] = {}
for _safe_code, (_base_reason, _base_action) in _SAFE_FAILURE_CATALOG.items():
    _disp_reason, _disp_action = _SAFE_FAILURE_DISPLAY_CATALOG[_safe_code]
    _SAFE_FAILURE_DESCRIBE_PAIRS[(_base_reason, _base_action)] = (_disp_reason, _disp_action)
    if _base_reason != _disp_reason:
        _SAFE_FAILURE_EXACT_TEXT_MAP[_base_reason] = _disp_reason
    if _base_action != _disp_action:
        _SAFE_FAILURE_EXACT_TEXT_MAP[_base_action] = _disp_action

_SAFE_FAILURE_DESCRIBE_RE = re.compile(
    r"\A字段：(\$(?:\.[a-z_]+|\[[0-9]{1,6}\])*)。原因：(.+?) 下一行动：(.+)\Z"
)


def display_safe_failure_diagnostic(
    diagnostic: SafeFailureDiagnostic | Mapping[str, object],
) -> dict[str, str]:
    """Map persisted SafeFailureDiagnostic fields to plain display text without mutating storage."""
    if isinstance(diagnostic, SafeFailureDiagnostic):
        value = diagnostic.as_dict()
    else:
        value = {key: str(val) for key, val in diagnostic.items() if isinstance(val, str)}
    code = value.get("code", "")
    if code in _SAFE_FAILURE_DISPLAY_CATALOG:
        base_reason, base_action = _SAFE_FAILURE_CATALOG[code]
        disp_reason, disp_action = _SAFE_FAILURE_DISPLAY_CATALOG[code]
        if value.get("reason") == base_reason:
            value["reason"] = disp_reason
        if value.get("next_action") == base_action:
            value["next_action"] = disp_action
    return value


def display_safe_failure_text(text: str | None) -> str:
    """Map exact SafeFailureDiagnostic catalog values or exact describe() output to plain text."""
    if not text:
        return ""
    exact = _SAFE_FAILURE_EXACT_TEXT_MAP.get(text)
    if exact is not None:
        return exact
    match = _SAFE_FAILURE_DESCRIBE_RE.fullmatch(text)
    if match is not None:
        field, reason, action = match.groups()
        if _safe_field(field) == field:
            mapped_pair = _SAFE_FAILURE_DESCRIBE_PAIRS.get((reason, action))
            if mapped_pair is not None:
                disp_reason, disp_action = mapped_pair
                return f"字段：{field}。原因：{disp_reason} 建议操作：{disp_action}"
    return text


def diagnostic_from_value(value: object) -> SafeFailureDiagnostic | None:
    """Reconstitute catalog text; never trust persisted free-form reason/action."""
    if type(value) is not dict or set(value) != {"code", "field", "reason", "next_action"}:
        return None
    code = value.get("code")
    if type(code) is not str or code not in _SAFE_FAILURE_CATALOG:
        return None
    field = _safe_field(value.get("field"))
    if field != value.get("field"):
        return None
    return SafeFailureDiagnostic(code, field)


def safe_failure_diagnostic(error: BaseException) -> SafeFailureDiagnostic:
    """Inspect a bounded cause chain without serializing str(error) or payloads."""
    current: BaseException | None = error
    seen: set[int] = set()
    while current is not None and len(seen) < 8 and id(current) not in seen:
        seen.add(id(current))
        try:
            candidate = getattr(current, "safe_diagnostic", None)
        except Exception:
            candidate = None
        if type(candidate) is SafeFailureDiagnostic:
            try:
                candidate.__post_init__()
            except (TypeError, ValueError):
                pass
            else:
                return candidate
        try:
            operation_code = getattr(current, "code", None)
        except Exception:
            operation_code = None
        if type(operation_code) is str and operation_code in {"COMMIT_STAGING_FAILED", "COMMIT_FAILED_ROLLED_BACK"}:
            return SafeFailureDiagnostic(operation_code)
        current = current.__cause__ or current.__context__
    return SafeFailureDiagnostic()


class AIStructuringError(Exception):
    """Base error for the A3 AI structuring execution path."""


class AIStructuringContractError(AIStructuringError):
    """The package, service, capability, or request violates the contract."""


class AIInvocationError(AIStructuringError):
    """The AI text service failed or returned an invalid response."""

    diagnostic_component = "provider"


class StructuredResultError(AIStructuringError):
    """Package parsing failed or produced a non-JSON-compatible object."""

    diagnostic_component = "package"


@dataclass(frozen=True, slots=True)
class AITextRequest:
    """A package-authored text-generation request."""

    prompt: str
    images: tuple[AIImageMaterial, ...] = ()
    deadline_monotonic: float | None = None
    # Optional package intent. Adapters apply it only for supported model plans.
    reasoning_effort: str | None = None
    # Optional fast-extraction preference; the adapter must check model support.
    thinking_policy: str | None = None
    # Optional per-physical-request wait cap (seconds). Unlike deadline_monotonic it
    # applies afresh to each physical attempt, so a configured fallback model still
    # gets its own full wait (route v1.1 §6.9 wait caps per call class).
    attempt_timeout_seconds: float | None = None
    # Optional configured model role. None keeps primary-then-fallback failover;
    # a role calls only that model. Without a distinct fallback, "fallback" runs
    # on the primary model and the response's model_role says so.
    model_role: str | None = None

    def __post_init__(self) -> None:
        if not isinstance(self.prompt, str):
            raise TypeError("prompt must be a string")
        if not self.prompt.strip():
            raise ValueError("prompt must not be empty or whitespace")
        validate_ai_images(self.images)
        if self.thinking_policy not in (None, "disabled"):
            raise ValueError("request thinking_policy must be disabled or None")
        if self.reasoning_effort is not None and self.reasoning_effort not in ("low", "high", "max"):
            raise ValueError("request reasoning_effort must be low, high, max or None")
        if self.model_role is not None and self.model_role not in AI_TEXT_MODEL_ROLES:
            raise ValueError("request model_role must be primary, fallback or None")
        if self.attempt_timeout_seconds is not None and (
                isinstance(self.attempt_timeout_seconds, bool) or not isinstance(self.attempt_timeout_seconds, (int, float))
                or not math.isfinite(self.attempt_timeout_seconds) or self.attempt_timeout_seconds <= 0):
            raise ValueError("request attempt_timeout_seconds must be a finite positive number")
        if self.deadline_monotonic is not None:
            if isinstance(self.deadline_monotonic, bool) or not isinstance(self.deadline_monotonic, (int, float)) or not math.isfinite(self.deadline_monotonic):
                raise ValueError("request deadline must be finite monotonic time")


@dataclass(frozen=True, slots=True)
class AITextUsage:
    """Provider-neutral token usage for invocation evidence."""

    input_tokens: int | None = None
    output_tokens: int | None = None
    total_tokens: int | None = None

    def __post_init__(self) -> None:
        for field_name in ("input_tokens", "output_tokens", "total_tokens"):
            value = getattr(self, field_name)
            if value is not None and (type(value) is not int or value < 0):
                raise TypeError(
                    f"{field_name} must be None or a non-negative integer"
                )
        if (
            self.input_tokens is None
            and self.output_tokens is None
            and self.total_tokens is None
        ):
            raise ValueError("usage must contain at least one token value")


@dataclass(frozen=True, slots=True)
class AITextResponse:
    """Text returned by the kernel-provided AI service for package parsing."""

    content: str
    usage: AITextUsage | None = None
    # Set when the request named a model_role: the model and role that answered.
    model: str | None = None
    model_role: str | None = None

    def __post_init__(self) -> None:
        if not isinstance(self.content, str):
            raise TypeError("content must be a string")
        if self.usage is not None and not isinstance(self.usage, AITextUsage):
            raise TypeError("usage must be an AITextUsage or None")
        if self.model is not None and not isinstance(self.model, str):
            raise TypeError("model must be a string or None")
        if self.model_role is not None and self.model_role not in AI_TEXT_MODEL_ROLES:
            raise ValueError("response model_role must be primary, fallback or None")


@runtime_checkable
class AITextService(Protocol):
    """Kernel-side AI text capability used by the A3 execution step."""

    capabilities: frozenset[str]

    def generate_text(self, request: AITextRequest) -> AITextResponse:
        """Generate one text response for a package-authored request."""


@runtime_checkable
class AIStructuringSpecificationPackage(Protocol):
    """A3 add-on protocol for packages that perform AI structuring."""

    descriptor: SpecificationPackageDescriptor

    def build_ai_request(
        self,
        source_materials: tuple[AITextMaterial, ...],
    ) -> AITextRequest:
        """Build the project-specific prompt for controlled text materials."""

    def parse_ai_response(
        self,
        response: AITextResponse,
    ) -> dict[str, object]:
        """Parse AI text into the package's structured business result."""


def _identity_from_descriptor(descriptor: object) -> str:
    if isinstance(descriptor, SpecificationPackageDescriptor):
        return f"{descriptor.package_id}@{descriptor.package_version}"
    return "<unknown>@<unknown>"


def _error_message(identity: str, stage: str, reason: str) -> str:
    return (
        f"AI structuring failed for specification package '{identity}' "
        f"during {stage}: {reason}"
    )


def _validate_descriptor(
    descriptor: object,
    *,
    identity: str,
) -> SpecificationPackageDescriptor:
    stage = "package descriptor validation"
    if not isinstance(descriptor, SpecificationPackageDescriptor):
        raise AIStructuringContractError(
            _error_message(
                identity,
                stage,
                "descriptor is not a SpecificationPackageDescriptor",
            )
        )

    if (
        type(descriptor.contract_version) is not int
        or descriptor.contract_version != 1
        or not isinstance(descriptor.package_id, str)
        or not descriptor.package_id.strip()
        or not isinstance(descriptor.package_version, str)
        or not descriptor.package_version.strip()
        or not isinstance(descriptor.display_name, str)
        or not descriptor.display_name.strip()
        or not isinstance(descriptor.required_kernel_capabilities, tuple)
        or not all(
            isinstance(capability, str) and bool(capability.strip())
            for capability in descriptor.required_kernel_capabilities
        )
        or not isinstance(descriptor.provided_business_capabilities, tuple)
        or not all(
            isinstance(capability, str) and bool(capability.strip())
            for capability in descriptor.provided_business_capabilities
        )
    ):
        raise AIStructuringContractError(
            _error_message(
                identity,
                stage,
                "descriptor fields do not satisfy the validated A2 contract",
            )
        )
    return descriptor


def _validate_json_value(
    value: object,
    *,
    path: str,
    active_containers: set[int],
) -> None:
    if value is None or type(value) in (bool, int, str):
        return
    if type(value) is float:
        if not math.isfinite(value):
            raise ValueError(f"{path} contains a non-finite float")
        return

    if type(value) is list:
        container_id = id(value)
        if container_id in active_containers:
            raise ValueError(f"{path} contains a cyclic list")
        active_containers.add(container_id)
        try:
            for index, item in enumerate(value):
                _validate_json_value(
                    item,
                    path=f"{path}[{index}]",
                    active_containers=active_containers,
                )
        finally:
            active_containers.remove(container_id)
        return

    if type(value) is dict:
        container_id = id(value)
        if container_id in active_containers:
            raise ValueError(f"{path} contains a cyclic object")
        active_containers.add(container_id)
        try:
            for key, item in value.items():
                if type(key) is not str:
                    raise ValueError(
                        f"{path} contains a non-string object key of type "
                        f"{type(key).__name__}"
                    )
                _validate_json_value(
                    item,
                    path=f"{path}[{key!r}]",
                    active_containers=active_containers,
                )
        finally:
            active_containers.remove(container_id)
        return

    raise ValueError(
        f"{path} contains unsupported value type {type(value).__name__}"
    )


def structure_business_input(
    package: SpecificationPackage,
    ai_service: AITextService,
    source_materials: tuple[AITextMaterial, ...],
) -> dict[str, object]:
    """Execute one package-authored AI structuring step through the kernel service."""

    try:
        descriptor = getattr(package, "descriptor", None)
    except Exception as exc:
        raise AIStructuringContractError(
            _error_message(
                "<unknown>@<unknown>",
                "package descriptor access",
                f"could not read descriptor ({type(exc).__name__})",
            )
        ) from exc
    identity = _identity_from_descriptor(descriptor)

    try:
        supports_ai_structuring = isinstance(
            package,
            AIStructuringSpecificationPackage,
        )
    except Exception as exc:
        raise AIStructuringContractError(
            _error_message(
                identity,
                "package protocol validation",
                f"could not inspect the A3 add-on protocol ({type(exc).__name__})",
            )
        ) from exc
    if not supports_ai_structuring:
        raise AIStructuringContractError(
            _error_message(
                identity,
                "package protocol validation",
                "package does not satisfy AIStructuringSpecificationPackage",
            )
        )

    descriptor = _validate_descriptor(descriptor, identity=identity)
    identity = _identity_from_descriptor(descriptor)

    try:
        validated_materials = validate_ai_text_materials(source_materials)
    except (TypeError, ValueError) as exc:
        raise AIStructuringContractError(
            _error_message(
                identity,
                "source material validation",
                str(exc),
            )
        ) from exc

    if (
        AI_TEXT_GENERATION_CAPABILITY
        not in descriptor.required_kernel_capabilities
    ):
        raise AIStructuringContractError(
            _error_message(
                identity,
                "package capability validation",
                "package does not declare required capability "
                f"'{AI_TEXT_GENERATION_CAPABILITY}'",
            )
        )

    try:
        supports_ai_text = isinstance(ai_service, AITextService)
    except Exception as exc:
        raise AIStructuringContractError(
            _error_message(
                identity,
                "AI service protocol validation",
                f"could not inspect AITextService ({type(exc).__name__})",
            )
        ) from exc
    if not supports_ai_text:
        raise AIStructuringContractError(
            _error_message(
                identity,
                "AI service protocol validation",
                "service does not satisfy AITextService",
            )
        )

    try:
        service_capabilities = ai_service.capabilities
    except Exception as exc:
        raise AIStructuringContractError(
            _error_message(
                identity,
                "AI service capability validation",
                f"could not read capabilities ({type(exc).__name__})",
            )
        ) from exc
    if type(service_capabilities) is not frozenset or not all(
        type(capability) is str for capability in service_capabilities
    ):
        raise AIStructuringContractError(
            _error_message(
                identity,
                "AI service capability validation",
                "capabilities must be a frozenset of strings",
            )
        )
    if AI_TEXT_GENERATION_CAPABILITY not in service_capabilities:
        raise AIStructuringContractError(
            _error_message(
                identity,
                "AI service capability validation",
                "service does not provide capability "
                f"'{AI_TEXT_GENERATION_CAPABILITY}'",
            )
        )

    try:
        request = package.build_ai_request(validated_materials)
    except Exception as exc:
        raise AIStructuringContractError(
            _error_message(
                identity,
                "AI request construction",
                f"package request builder failed ({type(exc).__name__})",
            )
        ) from exc
    if not isinstance(request, AITextRequest):
        raise AIStructuringContractError(
            _error_message(
                identity,
                "AI request validation",
                "package request builder did not return AITextRequest",
            )
        )
    if not isinstance(request.prompt, str) or not request.prompt.strip():
        raise AIStructuringContractError(
            _error_message(
                identity,
                "AI request validation",
                "AITextRequest prompt must be a non-empty string",
            )
        )

    try:
        request.__post_init__()
        expected_images = tuple(image for material in validated_materials for image in material.images)
        if request.images != expected_images:
            raise ValueError("package request must preserve all bound visual evidence in order")
    except (TypeError, ValueError) as exc:
        failure = AIStructuringContractError(_error_message(identity, "AI request validation", "visual evidence identity is invalid"))
        failure.safe_diagnostic = SafeFailureDiagnostic("VISUAL_SOURCE_INVALID", "$.source_materials.images")
        raise failure from exc

    try:
        with request_diagnostic_context(
            source_names=tuple(material.source_name for material in validated_materials),
            stage="STRUCTURING",
        ):
            response = ai_service.generate_text(request)
    except Exception as exc:
        raise AIInvocationError(
            _error_message(
                identity,
                "AI text invocation",
                f"service call failed ({type(exc).__name__})",
            )
        ) from exc
    if not isinstance(response, AITextResponse):
        raise AIInvocationError(
            _error_message(
                identity,
                "AI response validation",
                "service did not return AITextResponse",
            )
        )
    if not isinstance(response.content, str):
        raise AIInvocationError(
            _error_message(
                identity,
                "AI response validation",
                "AITextResponse content must be a string",
            )
        )
    if response.usage is not None and not isinstance(response.usage, AITextUsage):
        raise AIInvocationError(
            _error_message(
                identity,
                "AI response validation",
                "AITextResponse usage must be an AITextUsage or None",
            )
        )

    try:
        result = package.parse_ai_response(response)
    except Exception as exc:
        raise StructuredResultError(
            _error_message(
                identity,
                "AI response parsing",
                f"package response parser failed ({type(exc).__name__})",
            )
        ) from exc

    if type(result) is not dict:
        raise StructuredResultError(
            _error_message(
                identity,
                "structured result validation",
                "top-level result must be a plain JSON object",
            )
        )
    try:
        _validate_json_value(result, path="$", active_containers=set())
    except ValueError as exc:
        raise StructuredResultError(
            _error_message(
                identity,
                "structured result validation",
                str(exc),
            )
        ) from exc

    return result


def request_timeout(request_value: AITextRequest, configured: float | None) -> float | None:
    """A package deadline or per-attempt cap narrows, never extends, the user's socket timeout."""
    import time
    attempt = getattr(request_value, "attempt_timeout_seconds", None)
    if attempt is not None:
        configured = float(attempt) if configured is None else min(configured, float(attempt))
    if request_value.deadline_monotonic is None:
        return configured
    remaining = request_value.deadline_monotonic - time.monotonic()
    if remaining <= 0:
        raise TimeoutError("request deadline exhausted")
    return min(configured, remaining) if configured is not None else remaining
