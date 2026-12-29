"""Non-secret configuration, dedicated bundle identity, and local health checks."""

from __future__ import annotations

import json
import math
import os
import re
import tempfile
import unicodedata
from dataclasses import asdict, dataclass, field, replace
from pathlib import Path
from typing import Mapping
from urllib.parse import urlsplit

# Application-owned defaults, based on the accepted first-product request path.
DEFAULT_PROVIDER = "openai-compatible"
DEFAULT_PROVIDER_ENDPOINT = "https://ark.cn-beijing.volces.com/api/plan/v3/chat/completions"
DEFAULT_MODEL = "deepseek-v4.1-flash"
DEFAULT_FALLBACK_MODEL = "kimi-k3.1-pro"
# The service rejects any other temperature for these models (user 2026-11-08).
MODEL_REQUIRED_TEMPERATURES: dict[str, float] = {"kimi-k3.1-pro": 1}
# None selects a finite per-run material/stage plan; explicit integer caps remain exact.
DEFAULT_PROVIDER_CALL_BUDGET: int | None = None
DEFAULT_PROVIDER_MAX_TOKENS = 32768
DEFAULT_PROVIDER_THINKING_POLICY = "omit"
DEFAULT_PROVIDER_TIMEOUT_SECONDS: float | None = None
DEFAULT_MODEL_CONCURRENCY = 1  # Compatibility value when no matching package measurement exists.
DEFAULT_ENDPOINT_MODEL_CONCURRENCY = 20  # Measured on DEFAULT_PROVIDER_ENDPOINT without rate limiting; a package may declare its own.
DEFAULT_NEW_INSTALL_MODEL_CONCURRENCY: int | None = None  # Follow the active package.
MAX_MODEL_CONCURRENCY = 500  # Application scheduling range, not a service quota claim.
CONFIG_SCHEMA = "ldos-desktop-config:v2"
LEGACY_CONFIG_SCHEMA = "ldos-desktop-config:v1"
CONTROL_HOME_ENV = "LDOS_APP_CONTROL_HOME"
DATA_HOME_ENV = "LDOS_PHASE_B_HOME"
EXPORT_HOME_ENV = "LDOS_APP_EXPORT_HOME"
APP_BUNDLE_ROOT_ENV = "LDOS_APP_BUNDLE_ROOT"
PREFERRED_PORT_ENV = "LDOS_APP_PORT"
CREDENTIAL_REFERENCE_ENV = "LDOS_CREDENTIAL_REFERENCE"
PROVIDER_ENV = "LDOS_PROVIDER"
PROVIDER_ENDPOINT_ENV = "LDOS_PROVIDER_ENDPOINT"
PROVIDER_CALL_BUDGET_ENV = "LDOS_PROVIDER_CALL_BUDGET"
MODEL_ENV = "LDOS_MODEL"
APP_IDENTITY_FILENAME = "APP_BUNDLE_IDENTITY.json"
APP_IDENTITY_SCHEMA = "ldos-application-bundle-identity:v1"
APP_ID = "local-doc-output-app"
LEGACY_APP_IDENTITY = {
    "schema_version": APP_IDENTITY_SCHEMA,
    "app_id": APP_ID,
    "bundle_format": "python-package-directory:v1",
    "destructive_ownership": "exact-sentinel-root-only",
}
# Leaf identity remains readable for source-development regressions. It does not
# claim to be an end-user release. The builder emits a separate whole-suite root.
APP_IDENTITY = {**LEGACY_APP_IDENTITY, "app_version": "0.4.1", "kernel_version": "0.1.1"}
SUITE_IDENTITY_SCHEMA = "ldos-application-suite-identity:v1"
SUITE_MANIFEST_FILENAME = "APP_SUITE_MANIFEST.json"
SUITE_MANIFEST_SCHEMA = "ldos-installed-suite-manifest:v1"
SUITE_SITE = "runtime/Lib/site-packages"
SUITE_COMPATIBILITY = {
    "platform": "win_amd64", "python_abi": "cp313",
    "kernel_contract": "phase-b-kernel:v1", "config_schema": CONFIG_SCHEMA,
}
SUITE_ENTRYPOINTS = (
    "启动文档本地输出.cmd", "停止文档本地输出.cmd", "继续上次工作.cmd",
    "配置文档本地输出.cmd", "更新文档本地输出.cmd", "卸载文档本地输出.cmd",
)
SUITE_LEGACY_START_ALIASES = ("继续上次工作.cmd", "配置文档本地输出.cmd")
_SUITE_VERSION = re.compile(r"(?:0|[1-9][0-9]*)\.(?:0|[1-9][0-9]*)\.(?:0|[1-9][0-9]*)\Z")


def validate_suite_identity(value: object) -> dict:
    fields = {"schema_version", "app_id", "bundle_format", "destructive_ownership", "versions", "compatibility"}
    if type(value) is not dict or set(value) != fields:
        raise AppConfigError("suite identity fields are invalid")
    if (value["schema_version"] != SUITE_IDENTITY_SCHEMA or value["app_id"] != APP_ID
            or value["bundle_format"] != "portable-python-suite:v1"
            or value["destructive_ownership"] != "exact-sentinel-root-only"
            or value["compatibility"] != SUITE_COMPATIBILITY):
        raise AppConfigError("suite identity is incomplete or incompatible")
    versions = value["versions"]
    if type(versions) is not dict or set(versions) != {"app", "kernel", "invoice-pl", "python"}:
        raise AppConfigError("suite versions are invalid")
    if any(type(v) is not str or _SUITE_VERSION.fullmatch(v) is None for v in versions.values()):
        raise AppConfigError("suite versions must be explicit stable engineering versions")
    if versions["python"].split(".")[:2] != ["3", "13"]:
        raise AppConfigError("suite runtime ABI/version mismatch")
    return value


def suite_package_artifacts(identity: dict, source: dict) -> tuple[dict, ...]:
    """Read the additive package registry without changing old suite versions."""
    validate_suite_identity(identity)
    invoice_version = identity["versions"]["invoice-pl"]
    if "spec_packages" not in source:
        if any(row["path"].startswith("packages/local_doc_output/spec_packages/shipped_purchase_order_management/")
               for row in source.get("files", [])):
            raise AppConfigError("suite specification registry is missing for ShippedPO source")
        return ({"package_id": "invoice-pl", "package_version": invoice_version,
                 "path": f"spec_packages/invoice-pl-{invoice_version}.ldospkg"},)
    rows = source["spec_packages"]
    fields = {"package_id", "package_version", "path", "package_identity", "manifest_identity", "source_prefix"}
    if type(rows) is not list or not rows:
        raise AppConfigError("suite specification registry must contain packages")
    seen = set()
    for row in rows:
        if type(row) is not dict or set(row) != fields or any(type(v) is not str for v in row.values()):
            raise AppConfigError("suite specification registry fields are invalid")
        package_id, version = row["package_id"], row["package_version"]
        if (re.fullmatch(r"[a-z0-9][a-z0-9_-]*", package_id) is None or package_id in seen
                or _SUITE_VERSION.fullmatch(version) is None
                or re.fullmatch(r"packages/local_doc_output/spec_packages/[a-z0-9_-]+/", row["source_prefix"]) is None
                or row["path"] != f"spec_packages/{package_id}-{version}.ldospkg"
                or any(re.fullmatch(r"[0-9a-f]{64}", row[key]) is None for key in ("package_identity", "manifest_identity"))
                or (package_id == "invoice-pl" and version != invoice_version)):
            raise AppConfigError("suite specification registry identity differs")
        seen.add(package_id)
    return tuple(rows)


def local_package_artifacts(bundle_root: Path) -> tuple[tuple[dict, ...], tuple[str, ...]]:
    """Discover verified local packages; build provenance remains immutable."""
    from local_doc_output.phase_b.packages import verify_ldospkg, _semver_compare
    from local_doc_output.phase_b.errors import PhaseBError
    from local_doc_output.phase_b.workspaces import ensure_regular_file, ensure_contained

    directory = bundle_root / "spec_packages"
    if not directory.exists():
        return (), ()
    ensure_contained(bundle_root, directory, must_exist=True)
    selected: dict[str, dict] = {}
    conflicts: set[str] = set()
    problems: list[str] = []
    for path in sorted(directory.iterdir(), key=lambda item: item.name.casefold()):
        if path.suffix.casefold() != ".ldospkg":
            continue
        try:
            ensure_regular_file(bundle_root, path)
            verified = verify_ldospkg(path)
        except (PhaseBError, ValueError, OSError):
            problems.append(f"功能安装文件“{path.name}”未通过完整性检查，无法安装；请重新获取完整安装包。")
            continue
        manifest = verified.manifest
        row = {"package_id": manifest.package_id, "package_version": manifest.package_version,
               "display_name": manifest.display_name, "path": path.relative_to(bundle_root).as_posix(),
               "package_identity": verified.package_identity, "manifest_identity": verified.manifest_identity}
        previous = selected.get(manifest.package_id)
        comparison = 1 if previous is None else _semver_compare(manifest.package_version, previous["package_version"])
        if comparison > 0:
            selected[manifest.package_id] = row
            conflicts.discard(manifest.package_id)
        elif comparison == 0 and previous["package_identity"] != row["package_identity"]:
            conflicts.add(manifest.package_id)
    for package_id in sorted(conflicts):
        row = selected.pop(package_id)
        problems.append(f"“{row['display_name']}”的 {row['package_version']} 版本存在两份内容不同的功能安装文件，请在该目录下只保留要使用的那一份。")
    return tuple(selected[key] for key in sorted(selected)), tuple(problems)


def suite_entrypoints(identity: dict) -> tuple[str, ...]:
    validate_suite_identity(identity)
    version = tuple(int(part) for part in identity["versions"]["app"].split("."))
    if version >= (0, 5, 1):
        entries = tuple(name for name in SUITE_ENTRYPOINTS
                        if name not in (*SUITE_LEGACY_START_ALIASES, "更新文档本地输出.cmd"))
        return entries + (("安装与修复文档本地输出.cmd", "卸载旧版应用（保留数据）.cmd") if version >= (0, 10, 0) else ())
    return (tuple(name for name in SUITE_ENTRYPOINTS if name not in SUITE_LEGACY_START_ALIASES)
            if version >= (0, 5, 0) else SUITE_ENTRYPOINTS)


def suite_required_paths(identity: dict) -> tuple[str, ...]:
    validate_suite_identity(identity)
    return (
        "runtime/python.exe", "runtime/pythonw.exe", "runtime/python313.dll",
        "runtime/python313.zip", "runtime/python313._pth", "runtime/LICENSE.txt",
        f"{SUITE_SITE}/local_doc_output_app/__init__.py",
        f"{SUITE_SITE}/local_doc_output_app/__main__.py",
        f"{SUITE_SITE}/local_doc_output_app/maintenance.py",
        *(f"{SUITE_SITE}/local_doc_output_app/{name}.py" for name in
          ("config", "launcher", "lifecycle", "instance", "desktop", "streamlit_host", "app",
           "services", "activity", "provider", "viewer")),
        *(f"{SUITE_SITE}/local_doc_output_app/{name}.py" for name in
          (("execution", "feedback") if tuple(int(part) for part in identity["versions"]["app"].split(".")) >= (0, 5, 0) else ())),
        f"{SUITE_SITE}/local_doc_output/__init__.py",
        *(f"{SUITE_SITE}/local_doc_output/phase_b/{name}.py" for name in
          ("__init__", "canonical_json", "errors", "manifest", "packages", "workspaces", "runtime")),
        "runtime/Lib/design/phase_c/claude_r2_handoff/prototype/assets/ai_data_toolbox_logo.svg",
        f"spec_packages/invoice-pl-{identity['versions']['invoice-pl']}.ldospkg",
        "维护引导.ps1", "使用说明.md", "SOURCE.json", "LICENSES.json", "DEPENDENCY_CLOSURE.json",
        "release-runtime-lock.json", *suite_entrypoints(identity),
    )


def executing_suite_root() -> Path | None:
    """Detect the fixed portable layout, even when its sentinel is damaged.

    Detection never silently falls back to a leaf when a shipped suite is moved.
    The external maintenance copy uses this same layout but passes a pinned
    target configuration directly, without environment overrides.
    """
    module = Path(os.path.abspath(__file__))
    if (len(module.parents) >= 5 and module.parents[1].name == "site-packages"
            and module.parents[2].name == "Lib" and module.parents[3].name == "runtime"):
        return module.parents[4]
    return None


def bundle_identity(root: Path) -> dict:
    sentinel = root / APP_IDENTITY_FILENAME
    if _has_indirect_component(sentinel) or not sentinel.is_file() or sentinel.stat().st_size > 65536:
        raise AppConfigError("application bundle identity sentinel is missing or indirect")
    value = _strict_json(sentinel)
    if value in (APP_IDENTITY, LEGACY_APP_IDENTITY):
        return value
    return validate_suite_identity(value)


def validate_retained_roots(config: AppConfig) -> None:
    roots = (config.control_path, config.data_path, config.export_path)
    for path in (config.bundle_path, *roots):
        if _has_indirect_component(path) or path == Path(path.anchor):
            raise AppConfigError("application path is broad or indirect")
    if any(_paths_overlap(config.bundle_path, path) for path in roots):
        raise AppConfigError("application bundle root overlaps retained application data")
    if any(_paths_overlap(a, b) for i, a in enumerate(roots) for b in roots[i + 1:]):
        raise AppConfigError("retained application data roots overlap each other")


_SECRET_KEY_PATTERN = re.compile(r"(?:secret|token|password|api[_-]?key|credential_value)", re.I)
_REFERENCE_PATTERN = re.compile(r"[A-Za-z0-9][A-Za-z0-9._:/\-]{0,255}\Z")
_REFERENCE_PREFIXES = ("env:", "windows-credential:", "keyring:", "os-credential:")
_PROVIDER_PATTERN = re.compile(r"[a-z0-9][a-z0-9._-]{0,79}\Z")
_MODEL_PATTERN = re.compile(r"[^\x00-\x1f\x7f]{1,200}\Z")
_DANGEROUS_ROOT_NAMES = frozenset(
    {"apps", "packages", "src", "site-packages", ".venv", "venv", "env", "scripts"}
)


class AppConfigError(ValueError):
    """A non-secret application configuration or bundle identity is invalid."""


@dataclass(frozen=True, slots=True)
class AppConfig:
    schema_version: str
    control_home: str
    data_home: str
    export_home: str
    app_bundle_root: str
    provider: str
    provider_endpoint: str
    model: str
    credential_reference: str
    provider_call_budget: int | None
    preferred_port: int
    update_bundle_path: str | None
    provider_max_tokens: int | None = None
    provider_thinking_policy: str | None = None
    provider_timeout_seconds: float | None = None
    workbook_visuals: bool = False
    fallback_model: str = ""
    model_concurrency: int | None = DEFAULT_NEW_INSTALL_MODEL_CONCURRENCY
    data_location_confirmed: bool = False
    reference_directories: dict[str, str] = field(default_factory=dict)
    archive_root: str = ""

    @property
    def control_path(self) -> Path:
        return Path(os.path.abspath(Path(self.control_home).expanduser()))

    @property
    def data_path(self) -> Path:
        return Path(os.path.abspath(Path(self.data_home).expanduser()))

    @property
    def export_path(self) -> Path:
        return Path(os.path.abspath(Path(self.export_home).expanduser()))

    @property
    def bundle_path(self) -> Path:
        return Path(os.path.abspath(Path(self.app_bundle_root).expanduser()))


@dataclass(frozen=True, slots=True)
class HealthItem:
    item_id: str
    ready: bool
    detail: str
    next_action: str | None


@dataclass(frozen=True, slots=True)
class AppHealth:
    ready: bool
    items: tuple[HealthItem, ...]


def default_control_home() -> Path:
    configured = os.environ.get(CONTROL_HOME_ENV)
    return Path(configured).expanduser() if configured else Path.home() / ".local_doc_output_suite" / "app-control"


def config_path(control_home: Path | None = None) -> Path:
    return (control_home or default_control_home()) / "config.json"


def default_application_bundle_root() -> Path:
    """Return the exact app-owned package directory in source and wheel layouts."""

    configured = os.environ.get(APP_BUNDLE_ROOT_ENV)
    if configured:
        return Path(configured).expanduser()
    return executing_suite_root() or Path(__file__).resolve().parent


def _default_config() -> AppConfig:
    control = default_control_home()
    data = Path(os.environ.get(DATA_HOME_ENV, str(Path.home() / ".local_doc_output_suite" / "phase_b")))
    export = Path(os.environ.get(EXPORT_HOME_ENV, str(Path.home() / ".local_doc_output_suite" / "APP-EXPORT")))
    return AppConfig(
        CONFIG_SCHEMA,
        str(control),
        str(data),
        str(export),
        str(default_application_bundle_root()),
        DEFAULT_PROVIDER,
        DEFAULT_PROVIDER_ENDPOINT,
        DEFAULT_MODEL,
        "",
        DEFAULT_PROVIDER_CALL_BUDGET,
        8765,
        None,
        provider_max_tokens=DEFAULT_PROVIDER_MAX_TOKENS,
        provider_thinking_policy=DEFAULT_PROVIDER_THINKING_POLICY,
        provider_timeout_seconds=DEFAULT_PROVIDER_TIMEOUT_SECONDS,
        workbook_visuals=True,
        fallback_model=DEFAULT_FALLBACK_MODEL,
        model_concurrency=DEFAULT_NEW_INSTALL_MODEL_CONCURRENCY,
    )


def _validate_path_text(value: object, field: str) -> str:
    if type(value) is not str or not value.strip() or "\x00" in value:
        raise AppConfigError(f"{field} must be a non-empty path string")
    return str(Path(value).expanduser())


def _strict_json(path: Path) -> object:
    try:
        data = path.read_bytes()
        if data.startswith(b"\xef\xbb\xbf"):
            raise AppConfigError("JSON must not contain a UTF-8 BOM")
        def unique(pairs):
            result = {}
            for key, item in pairs:
                if key in result:
                    raise AppConfigError("JSON contains duplicate keys")
                result[key] = item
            return result
        def invalid_constant(_value):
            raise AppConfigError("JSON contains a non-finite number")
        return json.loads(data.decode("utf-8", errors="strict"), object_pairs_hook=unique,
                          parse_constant=invalid_constant)
    except AppConfigError:
        raise
    except (OSError, UnicodeError, json.JSONDecodeError) as exc:
        raise AppConfigError("JSON is unreadable") from exc


def _is_link_or_junction(path: Path) -> bool:
    if path.is_symlink():
        return True
    isjunction = getattr(os.path, "isjunction", None)
    if isjunction is not None and isjunction(path):
        return True
    try:
        return bool(getattr(path.lstat(), "st_file_attributes", 0) & 0x400)
    except FileNotFoundError:
        return False


def _has_indirect_component(path: Path) -> bool:
    absolute = Path(os.path.abspath(path))
    cursor = Path(absolute.anchor)
    for part in absolute.parts[1:]:
        cursor = cursor / part
        if (cursor.exists() or cursor.is_symlink()) and _is_link_or_junction(cursor):
            return True
    return False


def _paths_overlap(left: Path, right: Path) -> bool:
    left = Path(os.path.abspath(left))
    right = Path(os.path.abspath(right))
    try:
        left.relative_to(right)
        return True
    except ValueError:
        pass
    try:
        right.relative_to(left)
        return True
    except ValueError:
        return False


def validate_application_bundle_root(
    root: Path,
    *,
    retained_roots: tuple[Path, ...] = (),
    require_complete: bool = True,
) -> Path:
    """Validate a source leaf or a portable whole-suite root, never an ancestor."""

    if not isinstance(root, Path):
        raise TypeError("root must be a pathlib.Path")
    lexical = Path(os.path.abspath(root.expanduser()))
    if lexical == Path(lexical.anchor) or lexical.name.casefold() in _DANGEROUS_ROOT_NAMES:
        raise AppConfigError("application bundle root is a prohibited broad root")
    if _has_indirect_component(lexical) or not lexical.is_dir():
        raise AppConfigError("application bundle root is missing or indirect")
    if (lexical / ".git").exists() or (lexical / "pyvenv.cfg").exists() or (
        (lexical / "apps").is_dir() and (lexical / "packages").is_dir()
    ):
        raise AppConfigError("application bundle root is a repository or virtual-environment root")
    for retained in retained_roots:
        if _paths_overlap(lexical, retained):
            raise AppConfigError("application bundle root overlaps retained application data")
    value = bundle_identity(lexical)
    if value.get("schema_version") == SUITE_IDENTITY_SCHEMA:
        required = (*suite_required_paths(value), SUITE_MANIFEST_FILENAME)
    else:
        required = ("__init__.py",)
    for relative in (required if require_complete or value.get("schema_version") != SUITE_IDENTITY_SCHEMA else (APP_IDENTITY_FILENAME, SUITE_MANIFEST_FILENAME)):
        entry = lexical.joinpath(*relative.split("/"))
        if _has_indirect_component(entry) or not entry.is_file():
            raise AppConfigError("application bundle does not contain the owned package entry or suite layout")
    return lexical.resolve()



def _validate_provider_endpoint(value: object) -> str:
    if type(value) is not str or len(value) > 500 or any(ord(ch) < 0x20 for ch in value):
        raise AppConfigError("provider_endpoint is invalid")
    endpoint = value.strip()
    if not endpoint:
        return ""
    if "\\" in endpoint or any(ch.isspace() for ch in endpoint):
        raise AppConfigError("provider_endpoint is invalid")
    try:
        parsed = urlsplit(endpoint)
        port = parsed.port
    except ValueError as exc:
        raise AppConfigError("provider_endpoint is invalid") from exc
    if (
        not endpoint.startswith("https://")
        or parsed.scheme.casefold() != "https"
        or not parsed.netloc
        or not parsed.hostname
        or parsed.username is not None
        or parsed.password is not None
        or parsed.fragment
        or parsed.scheme != "https"
        or (parsed.path and not parsed.path.startswith("/"))
        or port is not None and not 1 <= port <= 65535
    ):
        raise AppConfigError("provider_endpoint must be an absolute https URL without userinfo or fragment")
    return endpoint

def _migrate_config(value: object) -> object:
    if type(value) is not dict or value.get("schema_version") not in {CONFIG_SCHEMA, LEGACY_CONFIG_SCHEMA}:
        return value
    migrated = dict(value)
    if migrated["schema_version"] == LEGACY_CONFIG_SCHEMA:
        migrated["schema_version"] = CONFIG_SCHEMA
        migrated.setdefault("provider_endpoint", "")
        migrated.setdefault("provider_call_budget", DEFAULT_PROVIDER_CALL_BUDGET)
    # Fill previously unconfigured parameters without replacing explicit saved
    # limits/endpoint contracts. Loading and saving never invokes a provider.
    for field, default in (
        ("provider_max_tokens", DEFAULT_PROVIDER_MAX_TOKENS),
        ("provider_thinking_policy", DEFAULT_PROVIDER_THINKING_POLICY),
        ("provider_timeout_seconds", DEFAULT_PROVIDER_TIMEOUT_SECONDS),
    ):
        if migrated.get(field) is None:
            migrated[field] = default
    migrated.setdefault("workbook_visuals", True)
    migrated.setdefault("fallback_model", "")
    migrated.setdefault("model_concurrency", None)
    migrated.setdefault("reference_directories", {})
    migrated.setdefault("archive_root", "")
    # A legacy custom location was already a deliberate configuration. A default
    # directory created by older versions does not become a claimed user choice.
    default_data = Path.home() / ".local_doc_output_suite" / "phase_b"
    migrated.setdefault("data_location_confirmed",
                        Path(str(migrated.get("data_home", default_data))).expanduser() != default_data)
    return migrated


def validate_config(value: object) -> AppConfig:
    value = _migrate_config(value)
    fields = set(AppConfig.__dataclass_fields__)
    if type(value) is not dict or set(value) != fields:
        raise AppConfigError("configuration fields are invalid")
    if value["schema_version"] != CONFIG_SCHEMA:
        raise AppConfigError("configuration schema is invalid")
    provider = value["provider"]
    if type(provider) is not str or (provider and _PROVIDER_PATTERN.fullmatch(provider) is None):
        raise AppConfigError("provider is invalid")
    model = value["model"]
    if type(model) is not str or (model and _MODEL_PATTERN.fullmatch(model) is None):
        raise AppConfigError("model is invalid")
    fallback_model = value["fallback_model"]
    if type(fallback_model) is not str or (fallback_model and _MODEL_PATTERN.fullmatch(fallback_model) is None):
        raise AppConfigError("fallback_model is invalid")
    endpoint = _validate_provider_endpoint(value["provider_endpoint"])
    reference = value["credential_reference"]
    if type(reference) is not str or (reference and _REFERENCE_PATTERN.fullmatch(reference) is None):
        raise AppConfigError("credential_reference must be an opaque reference, not a secret")
    if reference and not reference.casefold().startswith(_REFERENCE_PREFIXES):
        raise AppConfigError("credential_reference must use an approved operating-system reference prefix")
    if _SECRET_KEY_PATTERN.search(reference) and "=" in reference:
        raise AppConfigError("credential_reference appears to contain a secret value")
    budget = value["provider_call_budget"]
    if budget is not None and (type(budget) is not int or budget < 0):
        raise AppConfigError("provider_call_budget must be None (planned) or a non-negative integer")
    concurrency = value["model_concurrency"]
    if concurrency is not None and (type(concurrency) is not int or not 1 <= concurrency <= MAX_MODEL_CONCURRENCY):
        raise AppConfigError(f"model_concurrency must be None or an integer in 1..{MAX_MODEL_CONCURRENCY}")
    max_tokens = value["provider_max_tokens"]
    if max_tokens is not None and (type(max_tokens) is not int or not 1 <= max_tokens <= 1_000_000):
        raise AppConfigError("provider_max_tokens must be None or an integer in 1..1000000")
    thinking = value["provider_thinking_policy"]
    if thinking is not None and (type(thinking) is not str or thinking not in {"disabled", "omit"}):
        raise AppConfigError("provider_thinking_policy must be None, disabled, or omit")
    timeout = value["provider_timeout_seconds"]
    if timeout is not None and (type(timeout) not in (int, float) or not math.isfinite(timeout) or not 0 < timeout <= 900):
        raise AppConfigError("provider_timeout_seconds must be None or a finite number in (0,900]")
    if type(value["workbook_visuals"]) is not bool:
        raise AppConfigError("workbook_visuals must be a boolean")
    if type(value["data_location_confirmed"]) is not bool:
        raise AppConfigError("data_location_confirmed must be a boolean")
    directories = value["reference_directories"]
    if type(directories) is not dict or any(
        type(key) is not str or not key or re.fullmatch(r"[a-z0-9][a-z0-9._-]*", key) is None
        or type(path) is not str or "\x00" in path for key, path in directories.items()
    ):
        raise AppConfigError("reference_directories must map declared keys to path strings")
    # Existence is checked only when selected for a run. A stale unselected
    # reference binding must not prevent using another input route.
    directories = {key: str(Path(path.strip()).expanduser()) if path.strip() else ""
                   for key, path in directories.items()}
    raw_archive_root = value["archive_root"]
    if type(raw_archive_root) is not str or "\x00" in raw_archive_root:
        raise AppConfigError("archive_root must be a path string")
    # 启动和保存设置时不要求归档根目录必须已存在（同步盘可能暂时离线，运行或归档时再校验）。
    archive_root = str(Path(raw_archive_root.strip()).expanduser()) if raw_archive_root.strip() else ""
    port = value["preferred_port"]
    if type(port) is not int or not 1024 <= port <= 65535:
        raise AppConfigError("preferred_port is outside 1024..65535")
    update = value["update_bundle_path"]
    if update is not None and (type(update) is not str or not update.strip()):
        raise AppConfigError("update_bundle_path is invalid")
    return AppConfig(
        schema_version=CONFIG_SCHEMA,
        control_home=_validate_path_text(value["control_home"], "control_home"),
        data_home=_validate_path_text(value["data_home"], "data_home"),
        export_home=_validate_path_text(value["export_home"], "export_home"),
        app_bundle_root=_validate_path_text(value["app_bundle_root"], "app_bundle_root"),
        provider=provider.strip().casefold(),
        provider_endpoint=endpoint,
        model=model.strip(),
        credential_reference=reference.strip(),
        provider_call_budget=budget,
        preferred_port=port,
        update_bundle_path=None if update is None else str(Path(update).expanduser()),
        provider_max_tokens=max_tokens,
        provider_thinking_policy=thinking,
        provider_timeout_seconds=None if timeout is None else float(timeout),
        workbook_visuals=value["workbook_visuals"],
        fallback_model=fallback_model.strip(),
        model_concurrency=concurrency,
        data_location_confirmed=value["data_location_confirmed"],
        reference_directories=directories,
        archive_root=archive_root,
    )


def load_config(path: Path | None = None) -> AppConfig:
    target = path or config_path()
    if not target.exists():
        return _default_config()
    if _is_link_or_junction(target) or not target.is_file():
        raise AppConfigError("configuration path is indirect or not a regular file")
    return validate_config(_strict_json(target))


def needs_data_location_choice(config: AppConfig) -> bool:
    """Ask before first initialization; an existing data tree stays in place."""
    if config.data_location_confirmed:
        return False
    path = config.data_path
    return not path.exists() or (path.is_dir() and next(path.iterdir(), None) is None)


def choose_data_location(config: AppConfig, location: str) -> AppConfig:
    """Save one initial location; never migrate or clear an existing workspace."""
    if not needs_data_location_choice(config):
        raise AppConfigError("已有工作数据，请沿用当前保存位置。")
    path = Path(location.strip()).expanduser()
    if not location.strip() or not path.is_absolute():
        raise AppConfigError("请填写完整文件夹路径，例如 D:\\文档工作区。")
    selected = replace(config, data_home=str(path), data_location_confirmed=True)
    validate_retained_roots(selected)
    path.mkdir(parents=True, exist_ok=True)
    # Verify the selected directory is writable without creating application data.
    with tempfile.TemporaryFile(dir=path) as probe:
        probe.write(b"location check")
    save_config(selected)
    return selected


def _stable_bytes(value: object) -> bytes:
    return (json.dumps(value, ensure_ascii=False, sort_keys=True, indent=2) + "\n").encode("utf-8")


def save_config(config: AppConfig, path: Path | None = None) -> Path:
    if not isinstance(config, AppConfig):
        raise TypeError("config must be an AppConfig")
    validated = validate_config(asdict(config))
    target = path or config_path(validated.control_path)
    target.parent.mkdir(parents=True, exist_ok=True)
    if _has_indirect_component(target.parent) or target.is_symlink():
        raise AppConfigError("configuration path is indirect")
    descriptor, temporary_name = tempfile.mkstemp(prefix=f".{target.name}.", suffix=".tmp", dir=target.parent)
    temporary = Path(temporary_name)
    data = _stable_bytes(asdict(validated))
    try:
        with os.fdopen(descriptor, "wb") as stream:
            stream.write(data)
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temporary, target)
        if target.read_bytes() != data:
            raise AppConfigError("configuration verification failed")
    finally:
        temporary.unlink(missing_ok=True)
    return target


def environment_overrides(config: AppConfig, environ: Mapping[str, str] | None = None) -> AppConfig:
    values = os.environ if environ is None else environ
    updates: dict[str, object] = {}
    mappings = {
        CONTROL_HOME_ENV: "control_home",
        DATA_HOME_ENV: "data_home",
        EXPORT_HOME_ENV: "export_home",
        APP_BUNDLE_ROOT_ENV: "app_bundle_root",
        PROVIDER_ENV: "provider",
        PROVIDER_ENDPOINT_ENV: "provider_endpoint",
        MODEL_ENV: "model",
        CREDENTIAL_REFERENCE_ENV: "credential_reference",
        "LDOS_PROVIDER_THINKING_POLICY": "provider_thinking_policy",
    }
    portable = executing_suite_root()
    if portable is not None and APP_BUNDLE_ROOT_ENV not in values:
        updates["app_bundle_root"] = str(portable)
    for env_name, field in mappings.items():
        if env_name in values:
            updates[field] = values[env_name]
    for env_name, field in (
        (PREFERRED_PORT_ENV, "preferred_port"),
        (PROVIDER_CALL_BUDGET_ENV, "provider_call_budget"),
        ("LDOS_PROVIDER_MAX_TOKENS", "provider_max_tokens"),
        ("LDOS_MODEL_CONCURRENCY", "model_concurrency"),
    ):
        if env_name in values:
            try:
                updates[field] = int(values[env_name])
            except ValueError as exc:
                raise AppConfigError(f"{env_name} must be an integer") from exc
    if "LDOS_PROVIDER_TIMEOUT_SECONDS" in values:
        try:
            timeout = values["LDOS_PROVIDER_TIMEOUT_SECONDS"].strip()
            updates["provider_timeout_seconds"] = None if timeout.casefold() in {"none", "unlimited"} else float(timeout)
        except ValueError as exc:
            raise AppConfigError("LDOS_PROVIDER_TIMEOUT_SECONDS must be a number") from exc
    return validate_config(asdict(replace(config, **updates)))


def check_health(config: AppConfig) -> AppHealth:
    config = validate_config(asdict(config))
    items: list[HealthItem] = []
    try:
        validate_retained_roots(config)
    except AppConfigError as exc:
        # Do not create a directory inside a payload that failed its boundary.
        return AppHealth(False, (HealthItem("path_boundaries", False, str(exc), "请为应用目录、应用设置、工作数据和导出文件选择互不包含的文件夹"),))
    for item_id, path in (
        ("control_home", config.control_path),
        ("data_home", config.data_path),
        ("export_home", config.export_path),
    ):
        try:
            path.mkdir(parents=True, exist_ok=True)
            ready = path.is_dir() and not _is_link_or_junction(path)
            detail = str(path) if ready else "文件夹不存在，或是快捷方式/链接路径，无法使用"
        except OSError:
            ready = False
            detail = "文件夹无法访问，请检查路径是否存在或是否有读写权限"
        items.append(HealthItem(item_id, ready, detail, None if ready else "检查路径和权限"))
    try:
        bundle = validate_application_bundle_root(
            config.bundle_path,
            retained_roots=(config.control_path, config.data_path, config.export_path),
        )
        items.append(HealthItem("app_bundle_root", True, str(bundle), None))
    except AppConfigError as exc:
        items.append(HealthItem("app_bundle_root", False, str(exc), "恢复完整应用目录或使用完整安装包重新安装"))
    retained = (config.control_path, config.data_path, config.export_path)
    overlap = any(
        _paths_overlap(left, right)
        for index, left in enumerate(retained)
        for right in retained[index + 1 :]
    )
    items.append(
        HealthItem(
            "path_boundaries",
            not overlap,
            "应用设置、工作数据和导出文件目录已互相分开" if not overlap else "应用设置、工作数据和导出文件目录互相重叠",
            None if not overlap else "请为应用设置、工作数据和导出文件选择互不包含的文件夹",
        )
    )
    reference_ready = bool(config.credential_reference)
    items.append(
        HealthItem(
            "credential_reference",
            reference_ready,
            "已登记智能服务密钥在系统中的名称" if reference_ready else "尚未登记智能服务密钥名称；不需要智能服务的功能仍可正常使用",
            None if reference_ready else "请在设置中填写密钥在系统凭据管理器中的名称，不要直接填写密钥本身",
        )
    )
    hard_items = tuple(item for item in items if item.item_id != "credential_reference")
    return AppHealth(all(item.ready for item in hard_items), tuple(items))
