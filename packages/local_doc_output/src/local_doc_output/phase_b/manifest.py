"""Strict Phase B v2 manifest structure and semantic validation."""

from __future__ import annotations

import copy
import json
import re
import unicodedata
from dataclasses import dataclass, replace
from pathlib import Path, PureWindowsPath

from .canonical_json import parse_strict_json
from .errors import ManifestContractError, StableJsonError


CONTRACT_VERSION = 2
KERNEL_CONTRACT = "phase-b-kernel:v1"
# v2 packages use the shared structured user-notice API introduced in core 0.5.0.
# Keep v1 readable; older cores reject v2 here before importing package code.
SUPPORTED_PACKAGE_PROTOCOLS = frozenset({"phase-b-spec-package:v1", "phase-b-spec-package:v2", "phase-b-spec-package:v3"})
MATERIAL_INGRESS_POLICY = "phase-b-material-ingress:v1"
MAX_MATERIAL_BYTES = 67_108_864
ALLOWED_MEDIA_TYPES = frozenset(
    {
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "application/vnd.ms-excel",
        "image/png",
        "image/jpeg",
        "application/pdf",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        "application/msword",
        "message/rfc822",
    }
)
MATERIAL_ROLES = frozenset(
    {"primary_input", "update_input", "reference", "current_state_import"}
)
DELIVERABLE_KINDS = frozenset(
    {"excel_workbook", "source_document", "json_report", "text_report"}
)
WORKSPACE_SLOTS = frozenset(
    {
        "input_snapshot",
        "reference_snapshot",
        "current_state",
        "backup",
        "candidate",
        "formal_output",
        "report",
        "diagnostic",
        "history",
    }
)
BASE_WORKSPACE_SLOTS = frozenset(
    {
        "input_snapshot",
        "candidate",
        "formal_output",
        "report",
        "diagnostic",
        "history",
    }
)
SECTION_KINDS = frozenset(
    {
        "materials",
        "run_controls",
        "candidate_deliverables",
        "formal_deliverables",
        "user_report",
        "machine_diagnostics",
        "state_history",
        "backup_restore",
        "guide",
    }
)
ACTIONS = frozenset(
    {
        "preflight",
        "run",
        "commit_candidate",
        "discard_candidate",
        "retry",
        "close_failed_run",
        "recover",
        "open_input_directory",
        "open_output_directory",
        "open_report",
        "open_diagnostics",
    }
)
_ID_PATTERN = re.compile(r"[a-z0-9][a-z0-9._-]*\Z")
_WINDOWS_INVALID_DIRECTORY_CHARACTERS = frozenset('<>:"/\\|?*')
_WINDOWS_RESERVED_DIRECTORY_NAMES = frozenset(
    {"con", "prn", "aux", "nul"}
    | {f"com{index}" for index in range(1, 10)}
    | {f"lpt{index}" for index in range(1, 10)}
    | {f"com{index}" for index in ("¹", "²", "³")}
    | {f"lpt{index}" for index in ("¹", "²", "³")}
)
_SEMVER_PATTERN = re.compile(
    r"(0|[1-9][0-9]*)\.(0|[1-9][0-9]*)\."
    r"(0|[1-9][0-9]*)(?:-[0-9A-Za-z-]+(?:\.[0-9A-Za-z-]+)*)?\Z"
)


@dataclass(frozen=True, slots=True)
class MaterialDeclaration:
    material_id: str
    display_name: str
    role: str
    required: bool
    min_count: int
    max_count: int | None
    media_types: tuple[str, ...]


@dataclass(frozen=True, slots=True)
class DeliverableDeclaration:
    deliverable_id: str
    display_name: str
    kind: str
    required: bool
    formal: bool
    atomic_group: str
    workspace_slot: str
    producer: str


@dataclass(frozen=True, slots=True)
class StateArtifactDeclaration:
    artifact_id: str
    atomic_group: str


@dataclass(frozen=True, slots=True)
class UISectionDeclaration:
    section_id: str
    kind: str
    binding_ids: tuple[str, ...]
    actions: tuple[str, ...]


@dataclass(frozen=True, slots=True)
class UITabDeclaration:
    tab_id: str
    title: str
    sections: tuple[UISectionDeclaration, ...]


@dataclass(frozen=True, slots=True)
class PhaseBManifest:
    """Validated immutable projection of one strict v2 manifest."""

    package_id: str
    package_version: str
    display_name: str
    required_kernel_capabilities: tuple[str, ...]
    provided_business_capabilities: tuple[str, ...]
    lifecycle_mode: str
    commit_policy: str
    supports_user_recovery: bool
    materials: tuple[MaterialDeclaration, ...]
    workspace_slots: tuple[str, ...]
    state_artifact: StateArtifactDeclaration | None
    deliverables: tuple[DeliverableDeclaration, ...]
    ui_tabs: tuple[UITabDeclaration, ...]
    canonical_projection: str
    execution_preferences_projection: str | None = None

    @property
    def contract_version(self) -> int:
        return CONTRACT_VERSION

    def as_dict(self) -> dict[str, object]:
        value = json.loads(self.canonical_projection)
        assert isinstance(value, dict)
        return value

    @property
    def model_defaults(self) -> dict[str, object]:
        """Optional package-level model parameters; absent keys keep the application settings."""
        return dict(self.as_dict().get("model_defaults", {}))

    @property
    def handoffs(self) -> tuple[dict[str, object], ...]:
        """Optional declared handoffs of one purpose to another installed package."""
        return tuple(self.as_dict().get("handoffs", ()))

    @property
    def run_options(self) -> tuple[dict[str, object], ...]:
        """Optional package-declared choices; no package-specific mappings."""
        return tuple(self.as_dict().get("run_options", ()))

    @property
    def input_selection(self) -> dict[str, object] | None:
        """Optional source routing, resolved before touching input directories."""
        return self.as_dict().get("input_selection")

    @property
    def output_distribution(self) -> dict[str, str] | None:
        return self.as_dict().get("output_distribution")

    @property
    def archive_output_copy(self) -> dict[str, object] | None:
        """可选的保存后另存副本目录声明，仅含单层目标文件夹名。"""
        value = self.as_dict().get("archive_output_copy")
        return None if value is None else dict(value)

    @property
    def user_guide(self) -> str | None:
        """可选的功能使用指南文字，未声明时为 None。"""
        value = self.as_dict().get("user_guide")
        return None if value is None else str(value)

    @property
    def execution_preferences(self) -> dict[str, object] | None:
        """Optional measured recommendation; older package identities stay unchanged."""
        if self.execution_preferences_projection is not None:
            return json.loads(self.execution_preferences_projection)
        return self.as_dict().get("execution_preferences")

    def material(self, material_id: str) -> MaterialDeclaration:
        for declaration in self.materials:
            if declaration.material_id == material_id:
                return declaration
        raise KeyError(material_id)

    def deliverable(self, deliverable_id: str) -> DeliverableDeclaration:
        for declaration in self.deliverables:
            if declaration.deliverable_id == deliverable_id:
                return declaration
        raise KeyError(deliverable_id)


def _fail(path: str, reason: str) -> None:
    raise ManifestContractError("INVALID_SPEC_PACKAGE_MANIFEST", f"{path}: {reason}")


def _object(value: object, fields: frozenset[str], path: str) -> dict[str, object]:
    if type(value) is not dict:
        _fail(path, "must be an object")
    result = value
    actual = set(result)
    missing = sorted(fields - actual)
    unknown = sorted(actual - fields)
    if missing:
        _fail(path, f"missing fields: {', '.join(missing)}")
    if unknown:
        _fail(path, f"unknown fields: {', '.join(unknown)}")
    return result


def _array(
    value: object,
    path: str,
    *,
    minimum: int = 0,
    maximum: int,
) -> list[object]:
    if type(value) is not list:
        _fail(path, "must be an array")
    result = value
    if not minimum <= len(result) <= maximum:
        _fail(path, f"must contain between {minimum} and {maximum} items")
    return result


def _string(value: object, path: str, *, maximum: int) -> str:
    if type(value) is not str:
        _fail(path, "must be a string")
    result = value
    if not result or len(result) > maximum or result != result.strip():
        _fail(path, f"must be 1..{maximum} characters without edge whitespace")
    return result


def _identifier(value: object, path: str, *, maximum: int = 80) -> str:
    result = _string(value, path, maximum=maximum)
    if _ID_PATTERN.fullmatch(result) is None:
        _fail(path, "must be a lowercase ASCII identifier")
    return result


def _constant(value: object, expected: object, path: str) -> None:
    if value != expected or type(value) is not type(expected):
        _fail(path, f"must equal {expected!r}")


def _boolean(value: object, path: str) -> bool:
    if type(value) is not bool:
        _fail(path, "must be a boolean")
    return value


def _integer(value: object, path: str, minimum: int, maximum: int) -> int:
    if type(value) is not int or not minimum <= value <= maximum:
        _fail(path, f"must be an integer from {minimum} through {maximum}")
    return value


def _unique_strings(
    value: object,
    path: str,
    *,
    maximum_items: int,
    allowed: frozenset[str] | None = None,
    identifiers: bool = False,
) -> tuple[str, ...]:
    items = _array(value, path, maximum=maximum_items)
    result: list[str] = []
    for index, item in enumerate(items):
        item_path = f"{path}[{index}]"
        text = (
            _identifier(item, item_path, maximum=120)
            if identifiers
            else _string(item, item_path, maximum=200)
        )
        if allowed is not None and text not in allowed:
            _fail(item_path, f"unsupported value {text!r}")
        if text in result:
            _fail(path, f"contains duplicate value {text!r}")
        result.append(text)
    return tuple(result)


def _materials(value: object) -> tuple[MaterialDeclaration, ...]:
    items = _array(value, "$.materials", minimum=1, maximum=32)
    result: list[MaterialDeclaration] = []
    ids: set[str] = set()
    fields = frozenset(
        {
            "material_id",
            "display_name",
            "role",
            "required",
            "min_count",
            "max_count",
            "media_types",
            "source_policy",
        }
    )
    for index, item in enumerate(items):
        path = f"$.materials[{index}]"
        data = _object(item, fields, path)
        material_id = _identifier(data["material_id"], f"{path}.material_id")
        if material_id in ids:
            _fail("$.materials", f"duplicate material_id {material_id!r}")
        ids.add(material_id)
        role = _string(data["role"], f"{path}.role", maximum=40)
        if role not in MATERIAL_ROLES:
            _fail(f"{path}.role", f"unsupported role {role!r}")
        required = _boolean(data["required"], f"{path}.required")
        minimum = _integer(data["min_count"], f"{path}.min_count", 0, 1000)
        maximum_value = data["max_count"]
        maximum = (
            None
            if maximum_value is None
            else _integer(maximum_value, f"{path}.max_count", 1, 1000)
        )
        if required and minimum == 0:
            _fail(path, "required=true requires min_count greater than zero")
        if maximum is not None and maximum < minimum:
            _fail(path, "max_count must be null or at least min_count")
        media_types = _unique_strings(
            data["media_types"],
            f"{path}.media_types",
            maximum_items=len(ALLOWED_MEDIA_TYPES),
            allowed=ALLOWED_MEDIA_TYPES,
        )
        if not media_types:
            _fail(f"{path}.media_types", "must contain at least one item")
        _constant(data["source_policy"], "snapshot_read_only", f"{path}.source_policy")
        result.append(
            MaterialDeclaration(
                material_id=material_id,
                display_name=_string(
                    data["display_name"],
                    f"{path}.display_name",
                    maximum=120,
                ),
                role=role,
                required=required,
                min_count=minimum,
                max_count=maximum,
                media_types=media_types,
            )
        )
    return tuple(result)


def _deliverables(value: object) -> tuple[DeliverableDeclaration, ...]:
    items = _array(value, "$.deliverables", minimum=1, maximum=24)
    result: list[DeliverableDeclaration] = []
    ids: set[str] = set()
    fields = frozenset(
        {
            "deliverable_id",
            "display_name",
            "kind",
            "required",
            "formal",
            "atomic_group",
            "workspace_slot",
            "producer",
        }
    )
    for index, item in enumerate(items):
        path = f"$.deliverables[{index}]"
        data = _object(item, fields, path)
        deliverable_id = _identifier(
            data["deliverable_id"],
            f"{path}.deliverable_id",
        )
        if deliverable_id in ids:
            _fail("$.deliverables", f"duplicate deliverable_id {deliverable_id!r}")
        ids.add(deliverable_id)
        kind = _string(data["kind"], f"{path}.kind", maximum=40)
        if kind not in DELIVERABLE_KINDS:
            _fail(f"{path}.kind", f"unsupported kind {kind!r}")
        formal = _boolean(data["formal"], f"{path}.formal")
        slot = _string(data["workspace_slot"], f"{path}.workspace_slot", maximum=40)
        if slot not in {"formal_output", "report"}:
            _fail(f"{path}.workspace_slot", f"unsupported slot {slot!r}")
        if formal and (kind not in {"excel_workbook", "source_document"} or slot != "formal_output"):
            _fail(path, "formal=true requires excel_workbook or source_document in formal_output")
        if kind == "source_document" and (not formal or slot != "formal_output"):
            _fail(path, "source_document requires formal=true in formal_output")
        if kind in {"json_report", "text_report"} and (
            formal or slot != "report"
        ):
            _fail(path, "report deliverables must be non-formal in report")
        producer = _string(data["producer"], f"{path}.producer", maximum=20)
        if producer not in {"package", "kernel"}:
            _fail(f"{path}.producer", f"unsupported producer {producer!r}")
        result.append(
            DeliverableDeclaration(
                deliverable_id=deliverable_id,
                display_name=_string(
                    data["display_name"],
                    f"{path}.display_name",
                    maximum=120,
                ),
                kind=kind,
                required=_boolean(data["required"], f"{path}.required"),
                formal=formal,
                atomic_group=_identifier(
                    data["atomic_group"],
                    f"{path}.atomic_group",
                ),
                workspace_slot=slot,
                producer=producer,
            )
        )
    return tuple(result)


def _state_artifact(value: object) -> StateArtifactDeclaration | None:
    if value is None:
        return None
    fields = frozenset(
        {
            "artifact_id",
            "format",
            "serialization",
            "producer",
            "workspace_slot",
            "backup_slot",
            "history_slot",
            "identity_algorithm",
            "atomic_group",
        }
    )
    data = _object(value, fields, "$.state_artifact")
    constants = {
        "artifact_id": "current_state",
        "format": "application/json",
        "serialization": "utf8-json-stable-v1",
        "producer": "kernel",
        "workspace_slot": "current_state",
        "backup_slot": "backup",
        "history_slot": "history",
        "identity_algorithm": "sha256",
    }
    for key, expected in constants.items():
        _constant(data[key], expected, f"$.state_artifact.{key}")
    return StateArtifactDeclaration(
        artifact_id="current_state",
        atomic_group=_identifier(
            data["atomic_group"],
            "$.state_artifact.atomic_group",
        ),
    )


def _ui(
    value: object,
    *,
    material_ids: set[str],
    deliverables: tuple[DeliverableDeclaration, ...],
    state_artifact: StateArtifactDeclaration | None,
) -> tuple[UITabDeclaration, ...]:
    data = _object(value, frozenset({"shell", "tabs"}), "$.ui")
    _constant(data["shell"], "streamlit-stable-shell:v1", "$.ui.shell")
    tabs = _array(data["tabs"], "$.ui.tabs", minimum=1, maximum=8)
    tab_ids: set[str] = set()
    section_ids: set[str] = set()
    result: list[UITabDeclaration] = []
    deliverable_map = {item.deliverable_id: item for item in deliverables}
    state_id = None if state_artifact is None else state_artifact.artifact_id
    for tab_index, tab_value in enumerate(tabs):
        tab_path = f"$.ui.tabs[{tab_index}]"
        tab = _object(
            tab_value,
            frozenset({"tab_id", "title", "sections"}),
            tab_path,
        )
        tab_id = _identifier(tab["tab_id"], f"{tab_path}.tab_id")
        if tab_id in tab_ids:
            _fail("$.ui.tabs", f"duplicate tab_id {tab_id!r}")
        tab_ids.add(tab_id)
        sections_value = _array(
            tab["sections"],
            f"{tab_path}.sections",
            minimum=1,
            maximum=12,
        )
        sections: list[UISectionDeclaration] = []
        for section_index, section_value in enumerate(sections_value):
            path = f"{tab_path}.sections[{section_index}]"
            section = _object(
                section_value,
                frozenset({"section_id", "kind", "binding_ids", "actions"}),
                path,
            )
            section_id = _identifier(section["section_id"], f"{path}.section_id")
            if section_id in section_ids:
                _fail("$.ui", f"duplicate section_id {section_id!r}")
            section_ids.add(section_id)
            kind = _string(section["kind"], f"{path}.kind", maximum=40)
            if kind not in SECTION_KINDS:
                _fail(f"{path}.kind", f"unsupported kind {kind!r}")
            bindings = _unique_strings(
                section["binding_ids"],
                f"{path}.binding_ids",
                maximum_items=32,
                identifiers=True,
            )
            actions = _unique_strings(
                section["actions"],
                f"{path}.actions",
                maximum_items=16,
                allowed=ACTIONS,
            )
            if kind == "materials":
                if not bindings or any(item not in material_ids for item in bindings):
                    _fail(path, "materials must bind one or more material IDs")
            elif kind == "candidate_deliverables":
                if not bindings or any(item not in deliverable_map for item in bindings):
                    _fail(path, "candidate_deliverables must bind deliverable IDs")
            elif kind == "formal_deliverables":
                if not bindings or any(
                    item not in deliverable_map or not deliverable_map[item].formal
                    for item in bindings
                ):
                    _fail(path, "formal_deliverables must bind formal deliverable IDs")
            elif kind == "user_report":
                if any(
                    item not in deliverable_map
                    or deliverable_map[item].kind != "text_report"
                    for item in bindings
                ):
                    _fail(path, "user_report may bind only text_report deliverables")
            elif kind in {"state_history", "backup_restore"}:
                if bindings != ((state_id,) if state_id is not None else ()):
                    _fail(path, f"{kind} must bind exactly the state artifact")
            elif bindings:
                _fail(path, f"{kind} must have empty binding_ids")
            sections.append(
                UISectionDeclaration(section_id, kind, bindings, actions)
            )
        result.append(
            UITabDeclaration(
                tab_id,
                _string(tab["title"], f"{tab_path}.title", maximum=120),
                tuple(sections),
            )
        )
    return tuple(result)


def _run_options(value: object, material_ids: frozenset[str]) -> None:
    ids: set[str] = set()
    for index, option in enumerate(_array(value, "$.run_options", minimum=1, maximum=8)):
        path = f"$.run_options[{index}]"
        text_control = isinstance(option, dict) and option.get("control") == "text"
        fields = frozenset({"option_id", "label", "help", "max_length"} if text_control
                           else {"option_id", "label", "help", "default", "choices"})
        if text_control:
            fields |= {key for key in ("default", "placement") if key in option}
        if type(option) is dict and "control" in option:
            fields = fields | {"control"}
        data = _object(option, fields, path)
        control = data.get("control", "select")
        if type(control) is not str or control not in {"select", "checkbox", "text"}:
            _fail(path + ".control", "unsupported option control")
        identifier = _identifier(data["option_id"], path + ".option_id")
        if identifier in ids:
            _fail(path, "duplicate option_id")
        ids.add(identifier)
        _string(data["label"], path + ".label", maximum=120)
        _string(data["help"], path + ".help", maximum=1000)
        if control == "text":
            if type(data["max_length"]) is not int or not 1 <= data["max_length"] <= 120:
                _fail(path + ".max_length", "must be an integer from 1 to 120")
            if data.get("default", "") != "":
                _fail(path + ".default", "text default must be empty")
            if data.get("placement", "output") not in ("work", "output"):
                _fail(path + ".placement", "must be work or output")
            continue
        choices: set[str] = set()
        for number, choice in enumerate(_array(data["choices"], path + ".choices", minimum=2, maximum=16)):
            fields = {"value", "label"}
            if isinstance(choice, dict) and "material_ids" in choice:
                fields.add("material_ids")
                _unique_strings(choice["material_ids"], f"{path}.choices[{number}].material_ids",
                                maximum_items=len(material_ids), allowed=material_ids)
            if isinstance(choice, dict) and "on_demand_material_ids" in choice:
                fields.add("on_demand_material_ids")
                _unique_strings(choice["on_demand_material_ids"], f"{path}.choices[{number}].on_demand_material_ids",
                                maximum_items=len(material_ids), allowed=frozenset(choice.get("material_ids", ())))
            if isinstance(choice, dict) and "missing_effects" in choice:
                # 选了这项输出、却没有放这几样资料中的任何一样时，处理前告诉使用者会少什么。
                fields.add("missing_effects")
                for order, effect in enumerate(_array(choice["missing_effects"], f"{path}.choices[{number}].missing_effects",
                                                      minimum=1, maximum=16)):
                    effect_path = f"{path}.choices[{number}].missing_effects[{order}]"
                    effect = _object(effect, frozenset({"material_ids", "text"}), effect_path)
                    if not effect["material_ids"]:
                        _fail(effect_path + ".material_ids", "must name at least one material")
                    _unique_strings(effect["material_ids"], effect_path + ".material_ids",
                                    maximum_items=len(material_ids), allowed=material_ids)
                    _string(effect["text"], effect_path + ".text", maximum=200)
            entry = _object(choice, frozenset(fields), f"{path}.choices[{number}]")
            selected = _identifier(entry["value"], path + ".value")
            if selected in choices:
                _fail(path, "duplicate choice value")
            choices.add(selected)
            _string(entry["label"], path + ".label", maximum=120)
        if control == "checkbox" and len(choices) != 2:
            _fail(path, "checkbox requires two choices, unchecked then checked")
        if type(data["default"]) is not str or data["default"] not in choices:
            _fail(path, "default must be one declared choice")

def _handoffs(value: object, package_id: str, deliverable_ids: frozenset[str], run_options: object) -> None:
    """A handoff names its own deliverable, the run option choice enabling it and the target package."""
    choices = {(option["option_id"], choice["value"]) for option in run_options for choice in option.get("choices", ())}
    seen: set[str] = set()
    for index, item in enumerate(_array(value, "$.handoffs", minimum=1, maximum=4)):
        path = f"$.handoffs[{index}]"
        data = _object(item, frozenset({"deliverable_id", "enabled_by", "target_package_id"}), path)
        deliverable = _identifier(data["deliverable_id"], path + ".deliverable_id")
        if deliverable not in deliverable_ids:
            _fail(path + ".deliverable_id", "must be a declared deliverable")
        if deliverable in seen:
            _fail(path + ".deliverable_id", "duplicate handoff deliverable")
        seen.add(deliverable)
        enabled = _object(data["enabled_by"], frozenset({"option_id", "value"}), path + ".enabled_by")
        if (enabled["option_id"], enabled["value"]) not in choices:
            _fail(path + ".enabled_by", "must name one declared run option choice")
        if _identifier(data["target_package_id"], path + ".target_package_id") == package_id:
            _fail(path + ".target_package_id", "must name another package")


def on_demand_material_ids(manifest: PhaseBManifest, options: dict[str, str]) -> frozenset[str]:
    selected = [choice for opt in manifest.run_options for choice in opt.get("choices", ())
                if options[opt["option_id"]] == choice["value"]]
    deferred = {role for choice in selected for role in choice.get("on_demand_material_ids", ())}
    eager = {role for choice in selected for role in choice.get("material_ids", ())
             if role not in choice.get("on_demand_material_ids", ())}
    return frozenset(deferred - eager)


def enabled_material_ids(manifest: PhaseBManifest, options: dict[str, str]) -> frozenset[str]:
    """Unscoped roles remain available; scoped roles require one selected choice."""
    choices = [(option["option_id"], choice) for option in manifest.run_options for choice in option.get("choices", ())]
    scoped = {role for _, choice in choices for role in choice.get("material_ids", ())}
    enabled = {role for key, choice in choices if choice["value"] == options[key]
               for role in choice.get("material_ids", ())}
    return frozenset(item.material_id for item in manifest.materials if item.material_id not in scoped or item.material_id in enabled)


def resolve_run_options(manifest: PhaseBManifest, values: object = None) -> dict[str, str]:
    """Freeze defaults and reject undeclared values before any external call."""
    supplied = {} if values is None else values
    if type(supplied) is not dict:
        _fail("$.run_options", "selected values must be an object")
    declarations = {item["option_id"]: item for item in manifest.run_options}
    if set(supplied) - set(declarations):
        _fail("$.run_options", "undeclared option")
    result: dict[str, str] = {}
    for identifier, declaration in declarations.items():
        value = supplied.get(identifier, declaration.get("default", ""))
        if declaration.get("control") == "text":
            if type(value) is not str or any(unicodedata.category(char).startswith("C") or char in "\u2028\u2029" for char in value):
                _fail("$.run_options", "text must be a single line without control characters")
            value = value.strip()
            if len(value) > declaration["max_length"]:
                _fail("$.run_options", "text exceeds max_length")
        elif type(value) is not str or value not in {item["value"] for item in declaration["choices"]}:
            _fail("$.run_options", "invalid selected choice")
        result[identifier] = value
    return result


def _input_selection(value: object, data: dict[str, object]) -> None:
    """Validate routing against declarations; no business interpretation here."""
    path = "$.input_selection"
    routing = _object(value, frozenset({"option_id", "always_materials", "choices", "retained_materials"}), path)
    option_id = _identifier(routing["option_id"], path + ".option_id")
    options = {entry["option_id"]: entry for entry in data.get("run_options", ())}
    if option_id not in options:
        _fail(path, "selection option is not declared")
    if options[option_id].get("control") == "text":
        _fail(path, "input selection requires a choice option")
    materials = {entry["material_id"]: entry for entry in data["materials"]}
    always = set(_unique_strings(routing["always_materials"], path + ".always_materials", maximum_items=32, identifiers=True))
    retained = set(_unique_strings(routing["retained_materials"], path + ".retained_materials", maximum_items=32, identifiers=True))
    if not always or not always <= materials.keys() or not retained <= materials.keys() or always & retained:
        _fail(path, "invalid always or retained material IDs")
    observed_choices: set[str] = set()
    routed: set[str] = set()
    external_keys: dict[str, tuple[str, str]] = {}
    for index, raw_choice in enumerate(_array(routing["choices"], path + ".choices", minimum=2, maximum=16)):
        choice_path = f"{path}.choices[{index}]"
        choice = _object(raw_choice, frozenset({"value", "material_ids", "external_directory"}), choice_path)
        choice_value = _identifier(choice["value"], choice_path + ".value")
        if choice_value in observed_choices:
            _fail(choice_path, "duplicate routing choice")
        observed_choices.add(choice_value)
        ids = set(_unique_strings(choice["material_ids"], choice_path + ".material_ids", maximum_items=32, identifiers=True))
        if not ids or not ids <= materials.keys() or ids & (always | retained):
            _fail(choice_path, "invalid selected material IDs")
        routed.update(ids)
        external = choice["external_directory"]
        if external is not None:
            external_path = choice_path + ".external_directory"
            external = _object(external, frozenset({"key", "label", "material_id"}), external_path)
            key = _identifier(external["key"], external_path + ".key")
            label = _string(external["label"], external_path + ".label", maximum=120)
            material_id = _identifier(external["material_id"], external_path + ".material_id")
            if material_id not in ids or materials[material_id]["role"] != "reference":
                _fail(external_path, "external directory must bind a selected reference material")
            binding = (label, material_id)
            if key in external_keys and external_keys[key] != binding:
                _fail(external_path, "directory key has conflicting declarations")
            external_keys[key] = binding
    expected_choices = {entry["value"] for entry in options[option_id]["choices"]}
    if observed_choices != expected_choices:
        _fail(path, "routing choices must match the controlling option")
    if always | retained | routed != set(materials):
        _fail(path, "every material must be always selected, routed, or retained")
    if any(materials[key]["min_count"] != 0 for key in routed | retained):
        _fail(path, "conditional and retained materials must have static min_count zero")
    if "inputs.declared-selection.v1" not in data["provided_business_capabilities"]:
        _fail(path, "input_selection requires inputs.declared-selection.v1")


def resolve_input_selection(manifest: PhaseBManifest, values: object = None) -> dict[str, object] | None:
    """Return one selected route using validated immutable manifest data."""
    routing = manifest.input_selection
    if routing is None:
        return None
    options = resolve_run_options(manifest, values)
    chosen = next(entry for entry in routing["choices"] if entry["value"] == options[routing["option_id"]])
    return {"options": options,
            "material_ids": tuple((*routing["always_materials"], *chosen["material_ids"])),
            "external_directory": chosen["external_directory"],
            "retained_materials": tuple(routing["retained_materials"])}


def _archive_output_copy(value: object) -> dict[str, str]:
    """校验可选顶层键 archive_output_copy，不写死任何包专属目录名。"""
    path = "$.archive_output_copy"
    data = _object(value, frozenset({"folder_name"}), path)
    folder_path = f"{path}.folder_name"
    folder_name = _string(data["folder_name"], folder_path, maximum=120)
    windows_path = PureWindowsPath(folder_name)
    reserved_stem = folder_name.split(".", 1)[0].rstrip(" .").casefold()
    if (
        folder_name in {".", ".."}
        or folder_name.endswith(".")
        or any(ch in _WINDOWS_INVALID_DIRECTORY_CHARACTERS for ch in folder_name)
        or any(ord(ch) < 0x20 or ord(ch) == 0x7F for ch in folder_name)
        or bool(windows_path.drive)
        or bool(windows_path.root)
        or reserved_stem in _WINDOWS_RESERVED_DIRECTORY_NAMES
    ):
        _fail(folder_path, "must be a safe single directory name")
    return {"folder_name": folder_name}


def _user_guide(value: object) -> str:
    """校验可选顶层键 user_guide，不写死任何包专属内容。"""
    path = "$.user_guide"
    text = _string(value, path, maximum=4000)
    if any(
        (ord(ch) < 0x20 and ch != "\n")
        or ord(ch) == 0x7F
        or ch in "\u2028\u2029"
        for ch in text
    ):
        _fail(path, "must not contain control characters other than newline")
    return text


def validate_phase_b_manifest(value: object) -> PhaseBManifest:
    """Validate strict JSON-Schema structure plus the normative semantic rules."""

    fields = frozenset(
        {
            "contract_version",
            "package_id",
            "package_version",
            "display_name",
            "required_kernel_contract",
            "required_kernel_capabilities",
            "provided_business_capabilities",
            "trust_model",
            "lifecycle",
            "entrypoint",
            "materials",
            "material_ingress_policy",
            "workspace",
            "state_artifact",
            "deliverables",
            "ui",
            "reports",
            "package_format",
        }
    )
    if type(value) is dict and "execution_preferences" in value:
        fields = fields | {"execution_preferences"}
    if type(value) is dict and "run_options" in value:
        fields = fields | {"run_options"}
    if type(value) is dict and "input_selection" in value:
        fields = fields | {"input_selection"}
    if type(value) is dict and "model_defaults" in value:
        fields = fields | {"model_defaults"}
    if type(value) is dict and "handoffs" in value:
        fields = fields | {"handoffs"}
    if type(value) is dict and "output_distribution" in value:
        fields = fields | {"output_distribution"}
    if type(value) is dict and "archive_output_copy" in value:
        fields = fields | {"archive_output_copy"}
    if type(value) is dict and "user_guide" in value:
        fields = fields | {"user_guide"}
    data = _object(value, fields, "$")
    if "model_defaults" in data:
        validate_model_defaults(data["model_defaults"])
    if "execution_preferences" in data:
        validate_execution_preferences(data["execution_preferences"])
    if "archive_output_copy" in data:
        _archive_output_copy(data["archive_output_copy"])
    if "user_guide" in data:
        _user_guide(data["user_guide"])
    _constant(data["contract_version"], CONTRACT_VERSION, "$.contract_version")
    package_id = _identifier(data["package_id"], "$.package_id")
    package_version = _string(data["package_version"], "$.package_version", maximum=80)
    if len(package_version) < 5 or _SEMVER_PATTERN.fullmatch(package_version) is None:
        _fail("$.package_version", "must be a supported SemVer string")
    display_name = _string(data["display_name"], "$.display_name", maximum=120)
    _constant(data["required_kernel_contract"], KERNEL_CONTRACT, "$.required_kernel_contract")
    required_capabilities = _unique_strings(
        data["required_kernel_capabilities"],
        "$.required_kernel_capabilities",
        maximum_items=64,
        identifiers=True,
    )
    provided_capabilities = _unique_strings(
        data["provided_business_capabilities"],
        "$.provided_business_capabilities",
        maximum_items=64,
        identifiers=True,
    )

    trust = _object(
        data["trust_model"],
        frozenset({"model", "filesystem", "network", "subprocess"}),
        "$.trust_model",
    )
    for key, expected in {
        "model": "trusted_local_package",
        "filesystem": "assigned_workspace_only",
        "network": "kernel_services_only",
        "subprocess": "kernel_brokered_only",
    }.items():
        _constant(trust[key], expected, f"$.trust_model.{key}")

    lifecycle = _object(
        data["lifecycle"],
        frozenset({"mode", "commit_policy", "supports_user_recovery"}),
        "$.lifecycle",
    )
    lifecycle_mode = _string(lifecycle["mode"], "$.lifecycle.mode", maximum=40)
    if lifecycle_mode not in {"generate_once", "cumulative_update"}:
        _fail("$.lifecycle.mode", f"unsupported mode {lifecycle_mode!r}")
    commit_policy = _string(
        lifecycle["commit_policy"],
        "$.lifecycle.commit_policy",
        maximum=40,
    )
    supports_recovery = _boolean(
        lifecycle["supports_user_recovery"],
        "$.lifecycle.supports_user_recovery",
    )

    entrypoint = _object(
        data["entrypoint"],
        frozenset({"factory", "protocol"}),
        "$.entrypoint",
    )
    _constant(entrypoint["factory"], "__init__.py:create_spec_package", "$.entrypoint.factory")
    protocol = _string(entrypoint["protocol"], "$.entrypoint.protocol", maximum=80)
    if protocol not in SUPPORTED_PACKAGE_PROTOCOLS:
        _fail("$.entrypoint.protocol", f"unsupported package protocol {protocol!r}")

    materials = _materials(data["materials"])
    if "run_options" in data:
        _run_options(data["run_options"], frozenset(item.material_id for item in materials))
    if "input_selection" in data:
        _input_selection(data["input_selection"], data)
    ingress = _object(
        data["material_ingress_policy"],
        frozenset(
            {
                "policy_id",
                "max_bytes_per_material",
                "identity_algorithm",
                "mime_detection",
                "snapshot_completion",
            }
        ),
        "$.material_ingress_policy",
    )
    for key, expected in {
        "policy_id": MATERIAL_INGRESS_POLICY,
        "max_bytes_per_material": MAX_MATERIAL_BYTES,
        "identity_algorithm": "sha256",
        "mime_detection": "content_signature_only",
        "snapshot_completion": "atomic_rename_after_source_snapshot_size_mime_sha256_match",
    }.items():
        _constant(ingress[key], expected, f"$.material_ingress_policy.{key}")

    workspace = _object(
        data["workspace"],
        frozenset({"required_slots", "external_input_policy", "formal_output_policy"}),
        "$.workspace",
    )
    workspace_slots = _unique_strings(
        workspace["required_slots"],
        "$.workspace.required_slots",
        maximum_items=len(WORKSPACE_SLOTS),
        allowed=WORKSPACE_SLOTS,
    )
    if not BASE_WORKSPACE_SLOTS.issubset(workspace_slots):
        _fail("$.workspace.required_slots", "missing a required base workspace slot")
    _constant(workspace["external_input_policy"], "snapshot_read_only", "$.workspace.external_input_policy")
    _constant(workspace["formal_output_policy"], "kernel_atomic_publish_only", "$.workspace.formal_output_policy")

    state_artifact = _state_artifact(data["state_artifact"])
    deliverables = _deliverables(data["deliverables"])
    if "output_distribution" in data:
        path = "$.output_distribution"
        target = _object(data["output_distribution"], frozenset({"deliverable_id", "label"}), path)
        _string(target["label"], path + ".label", maximum=128)
        if target["deliverable_id"] not in tuple(item.deliverable_id for item in deliverables if item.formal):
            _fail(path + ".deliverable_id", "must be a formal deliverable")
        if "outputs.distribution-folder.v1" not in required_capabilities:
            _fail(path, "requires outputs.distribution-folder.v1")
    if any(item.kind == "source_document" for item in deliverables) and "outputs.source-documents" not in required_capabilities:
        _fail("$.required_kernel_capabilities", "source_document requires outputs.source-documents")
    required_formal = tuple(
        item for item in deliverables if item.required and item.formal
    )
    selects_outputs = lifecycle_mode == "generate_once" and "outputs.row-selection.v1" in provided_capabilities
    if not required_formal and not (selects_outputs and any(item.formal for item in deliverables)):
        _fail("$.deliverables", "must contain at least one required formal Excel workbook")
    if "handoffs" in data:
        _handoffs(data["handoffs"], package_id, frozenset(item.deliverable_id for item in deliverables),
                  data.get("run_options", ()))

    if lifecycle_mode == "generate_once":
        if commit_policy != "atomic_output_set" or supports_recovery:
            _fail("$.lifecycle", "generate_once requires atomic_output_set and recovery=false")
        if state_artifact is not None:
            _fail("$.state_artifact", "generate_once requires null")
        if {"current_state", "backup"}.intersection(workspace_slots):
            _fail("$.workspace.required_slots", "generate_once must not declare state slots")
    else:
        if commit_policy != "backup_replace_verify" or not supports_recovery:
            _fail("$.lifecycle", "cumulative_update requires backup_replace_verify and recovery=true")
        if state_artifact is None:
            _fail("$.state_artifact", "cumulative_update requires the state artifact")
        if not {"current_state", "backup"}.issubset(workspace_slots):
            _fail("$.workspace.required_slots", "cumulative_update requires current_state and backup")
        if any(
            item.atomic_group != state_artifact.atomic_group
            for item in required_formal
        ):
            _fail("$.deliverables", "required formal deliverables must share the state atomic_group")

    ui_tabs = _ui(
        data["ui"],
        material_ids={item.material_id for item in materials},
        deliverables=deliverables,
        state_artifact=state_artifact,
    )
    section_kinds = {
        section.kind for tab in ui_tabs for section in tab.sections
    }
    action_values = {
        action for tab in ui_tabs for section in tab.sections for action in section.actions
    }
    if lifecycle_mode == "generate_once" and (
        {"state_history", "backup_restore"}.intersection(section_kinds)
        or "recover" in action_values
    ):
        _fail("$.ui", "generate_once must not expose state or recover controls")
    if lifecycle_mode == "cumulative_update" and not {
        "state_history",
        "backup_restore",
    }.issubset(section_kinds):
        _fail("$.ui", "cumulative_update requires state_history and backup_restore")

    reports = _object(
        data["reports"],
        frozenset({"user_summary", "user_detail", "machine_diagnostics", "run_history"}),
        "$.reports",
    )
    for key in reports:
        _constant(reports[key], True, f"$.reports.{key}")

    package_format = _object(
        data["package_format"],
        frozenset(
            {
                "format",
                "extension",
                "file_manifest",
                "file_manifest_contract",
                "manifest_serialization",
                "manifest_scope",
                "manifest_identity",
                "package_identity",
                "rebuild_policy",
                "install_policy",
                "dependency_policy",
            }
        ),
        "$.package_format",
    )
    for key, expected in {
        "format": "ldos-spec-package-zip:v1",
        "extension": ".ldospkg",
        "file_manifest": "package_files.sha256.json",
        "file_manifest_contract": "ldos-package-files:v1",
        "manifest_serialization": "utf8-json-stable-v1",
        "manifest_scope": "all_regular_archive_files_except_manifest",
        "manifest_identity": "sha256_exact_manifest_bytes",
        "package_identity": "sha256_exact_ldospkg_bytes",
        "rebuild_policy": "fixed_artifact_sha_plus_rebuildable_content_manifest",
        "install_policy": "fixed_ldospkg_only_one_version_per_package_id",
        "dependency_policy": "application_supplied_only",
    }.items():
        _constant(package_format[key], expected, f"$.package_format.{key}")

    if "run_options" in data and "run.declared-options" not in required_capabilities:
        _fail("$.required_kernel_capabilities", "run_options requires run.declared-options")
    if any(option.get("control") == "text" for option in data.get("run_options", ())):
        if "run-options.text.v1" not in required_capabilities:
            _fail("$.required_kernel_capabilities", "text options require run-options.text.v1")
    return PhaseBManifest(
        package_id=package_id,
        package_version=package_version,
        display_name=display_name,
        required_kernel_capabilities=required_capabilities,
        provided_business_capabilities=provided_capabilities,
        lifecycle_mode=lifecycle_mode,
        commit_policy=commit_policy,
        supports_user_recovery=supports_recovery,
        materials=materials,
        workspace_slots=workspace_slots,
        state_artifact=state_artifact,
        deliverables=deliverables,
        ui_tabs=ui_tabs,
        canonical_projection=json.dumps(
            copy.deepcopy(data),
            ensure_ascii=False,
            sort_keys=True,
            separators=(",", ":"),
        ),
    )


def validate_execution_preferences(value: object) -> dict[str, object]:
    """Validate the optional package recommendation, without business inference."""
    preference = _object(value, frozenset({
        "model_concurrency", "model", "endpoint", "tested_at", "material_count", "evidence"
    }), "$.execution_preferences")
    count = preference["model_concurrency"]
    if type(count) is not int or not 1 <= count <= 32:
        _fail("$.execution_preferences.model_concurrency", "must be an integer in 1..32")
    if type(preference["material_count"]) is not int or preference["material_count"] < 1:
        _fail("$.execution_preferences.material_count", "must be a positive integer")
    for field in ("model", "endpoint", "tested_at", "evidence"):
        _string(preference[field], f"$.execution_preferences.{field}", maximum=2048)
    return copy.deepcopy(preference)


def validate_model_defaults(value: object) -> dict[str, object]:
    """Package-declared model parameters. Each key is optional; none of them is a business rule."""
    if type(value) is not dict or not value:
        _fail("$.model_defaults", "must be a non-empty object")
    unknown = sorted(set(value) - {"model", "fallback_model", "max_tokens", "model_concurrency", "model_temperatures"})
    if unknown:
        _fail("$.model_defaults", f"unknown fields: {', '.join(unknown)}")
    defaults = value
    for field in ("model", "fallback_model"):
        if field in defaults:
            _string(defaults[field], f"$.model_defaults.{field}", maximum=200)
    for field, high in (("max_tokens", 1_000_000), ("model_concurrency", 500)):
        if field in defaults and (type(defaults[field]) is not int or not 1 <= defaults[field] <= high):
            _fail(f"$.model_defaults.{field}", f"must be an integer in 1..{high}")
    temperatures = defaults.get("model_temperatures", {})
    if type(temperatures) is not dict or any(type(k) is not str or not k or type(v) not in {int, float} or not 0 <= v <= 2
                                             for k, v in temperatures.items()):
        _fail("$.model_defaults.model_temperatures", "must map model names to numbers in 0..2")
    return copy.deepcopy(defaults)


def attach_execution_preferences(manifest: PhaseBManifest, value: object) -> PhaseBManifest:
    """Attach verified sidecar metadata; preserve the exact manifest projection."""
    preference = validate_execution_preferences(value)
    previous = manifest.execution_preferences
    if previous is not None and previous != preference:
        _fail("$.execution_preferences", "manifest and sidecar declarations differ")
    return replace(manifest, execution_preferences_projection=json.dumps(
        preference, ensure_ascii=False, sort_keys=True, separators=(",", ":")))


def read_phase_b_manifest(path: Path) -> PhaseBManifest:
    """Read UTF-8 JSON with duplicate-key rejection and validate v2."""

    if not isinstance(path, Path):
        raise TypeError("path must be a pathlib.Path")
    try:
        data = path.read_bytes()
    except OSError as exc:
        raise ManifestContractError(
            "INVALID_SPEC_PACKAGE_MANIFEST",
            f"{path}: cannot read manifest",
        ) from exc
    try:
        value = parse_strict_json(data)
    except StableJsonError as exc:
        raise ManifestContractError(
            "INVALID_SPEC_PACKAGE_MANIFEST",
            f"{path}: {exc.code}",
        ) from exc
    manifest = validate_phase_b_manifest(value)
    sidecar = path.with_name("execution_preferences.json")
    try:
        preference_bytes = sidecar.read_bytes()
    except FileNotFoundError:
        return manifest
    except OSError as exc:
        raise ManifestContractError("INVALID_SPEC_PACKAGE_MANIFEST", "cannot read execution_preferences.json") from exc
    try:
        return attach_execution_preferences(manifest, parse_strict_json(preference_bytes))
    except StableJsonError as exc:
        raise ManifestContractError("INVALID_SPEC_PACKAGE_MANIFEST", "invalid execution_preferences.json") from exc
