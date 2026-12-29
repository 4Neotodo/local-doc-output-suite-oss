"""Application-only input routing and manifest-declared reference resolution."""
from __future__ import annotations

from pathlib import Path
from zipfile import BadZipFile, ZipFile
from xml.etree import ElementTree

INPUT_CAPABILITY = "reference-pallet-pl.inputs.v1"
MASTER_CAPABILITY = "customer-packing.cumulative.update"
HANDOFF_DELIVERABLE_ID = "packing_handoff"
MASTER_MATERIAL_ID = "customer_packing_master"
PACKING_MATERIALS = {
    "factory_packing_lists": "工厂箱单",
    "historical_packing_lists": "历史 PL（参考）",
    MASTER_MATERIAL_ID: "客户产品包装基础表",
}
ALLOWED_COMBINATIONS = "出货 PI＋历史 PL、出货 PI＋客户产品包装基础表（二选一）"


def _discovered_capability_package_ids(
    capability: str = MASTER_CAPABILITY,
    *,
    handoff_deliverable_id: str | None = HANDOFF_DELIVERABLE_ID,
) -> frozenset[str]:
    """Discover package IDs providing ``capability`` from verified manifests on disk."""
    from local_doc_output.phase_b.errors import PhaseBError
    from local_doc_output.phase_b.manifest import read_phase_b_manifest
    from local_doc_output.phase_b.packages import verify_ldospkg
    from local_doc_output_app.config import executing_suite_root

    found: set[str] = set()

    def _collect(manifest) -> None:
        if capability in getattr(manifest, "provided_business_capabilities", ()):
            found.add(manifest.package_id)
        if handoff_deliverable_id is not None:
            for item in getattr(manifest, "handoffs", ()):
                if isinstance(item, dict) and item.get("deliverable_id") == handoff_deliverable_id:
                    target_id = item.get("target_package_id")
                    if isinstance(target_id, str) and target_id:
                        found.add(target_id)

    suite_root = executing_suite_root()
    if suite_root is not None:
        archive_dir = suite_root / "spec_packages"
        if archive_dir.is_dir():
            for archive in sorted(archive_dir.glob("*.ldospkg"), key=lambda item: item.name.casefold()):
                try:
                    _collect(verify_ldospkg(archive).manifest)
                except (PhaseBError, ValueError, OSError):
                    continue

    repo_spec_dir = Path(__file__).resolve().parents[4] / "packages" / "local_doc_output" / "spec_packages"
    if repo_spec_dir.is_dir():
        for descriptor in sorted(repo_spec_dir.glob("*/spec_package.json"), key=lambda item: str(item).casefold()):
            try:
                _collect(read_phase_b_manifest(descriptor))
            except (PhaseBError, ValueError, OSError):
                continue

    return frozenset(found)


def __getattr__(name: str):
    if name == "MASTER_PACKAGE_ID":
        discovered = sorted(_discovered_capability_package_ids())
        if len(discovered) == 1:
            return discovered[0]
        raise AttributeError(name)
    raise AttributeError(name)


def reference_directory_declarations(manifest) -> tuple[dict[str, str], ...]:
    """Settings fields come from the package; the app never infers customers."""
    selection = getattr(manifest, "input_selection", None)
    if not isinstance(selection, dict):
        return ()
    found: dict[str, dict[str, str]] = {}
    for choice in selection.get("choices", ()):
        declaration = choice.get("external_directory")
        if declaration is not None:
            found[declaration["key"]] = declaration
    return tuple(found.values())


def enabled(manifest) -> bool:
    return INPUT_CAPABILITY in getattr(manifest, "provided_business_capabilities", ())


def input_issues(manifest, counts: dict[str, int]) -> tuple[str, ...]:
    if not enabled(manifest):
        return ()
    declarations = {item.material_id: item for item in manifest.materials}
    if (set(declarations) != {"shipping_pi", *PACKING_MATERIALS}
            or declarations[MASTER_MATERIAL_ID].role != "reference"):
        return ("参考组托功能的输入配置不完整，请更新这个功能安装文件（.ldospkg）。",)
    present = [label for key, label in PACKING_MATERIALS.items() if counts.get(key, 0)]
    if counts.get("shipping_pi", 0) > 0 and len(present) == 1:
        return ()
    found = (["出货 PI"] if counts.get("shipping_pi", 0) else []) + present
    return (f"本次材料组合不符合要求：当前有{'、'.join(found) or '无材料'}。仅支持{ALLOWED_COMBINATIONS}。"
            "请调整材料或基础表勾选，应用不会自动忽略多余材料或改换处理方式。",)


def batch_is_reference(batch) -> bool:
    return (getattr(batch, "input_policy", None) == INPUT_CAPABILITY
            and any(item.material_id in {"historical_packing_lists", MASTER_MATERIAL_ID}
                    for item in batch.files))


def _record_provides_master_capability(manager, installed) -> bool:
    from local_doc_output.phase_b.errors import PhaseBError
    from local_doc_output.phase_b.manifest import read_phase_b_manifest

    content_path = getattr(installed, "content_path", None)
    if isinstance(content_path, Path):
        descriptor = content_path / "spec_package.json"
        if not descriptor.is_file():
            return False
        try:
            candidate = read_phase_b_manifest(descriptor)
        except (PhaseBError, ValueError, OSError):
            return False
        if MASTER_CAPABILITY not in candidate.provided_business_capabilities:
            return False
        verified = manager.verify_installed(installed)
        return verified is None or MASTER_CAPABILITY in verified.provided_business_capabilities

    attached = getattr(installed, "manifest", None)
    if attached is not None:
        if MASTER_CAPABILITY not in getattr(attached, "provided_business_capabilities", ()):
            return False
        manager.verify_installed(installed)
        return True

    if getattr(installed, "package_id", None) not in _discovered_capability_package_ids():
        return False
    verified = manager.verify_installed(installed)
    return verified is None or MASTER_CAPABILITY in getattr(verified, "provided_business_capabilities", ())


def customer_master_choices(manager) -> tuple[Path, ...]:
    """List current customer books only; never inspect backups or change activation."""
    from local_doc_output.phase_b.workspaces import ensure_regular_file
    choices = []
    for installed in manager.list_installed():
        if not _record_provides_master_capability(manager, installed):
            continue
        root = installed.workspace_path / "outputs" / "current"
        if not root.exists():
            continue
        for path in sorted(root.rglob("*.xlsx"), key=lambda item: str(item).casefold()):
            if path.name.startswith("~$"):
                continue
            safe = ensure_regular_file(installed.workspace_path, path, must_exist=True)
            try:
                with ZipFile(safe) as archive:
                    workbook = ElementTree.fromstring(archive.read("xl/workbook.xml"))
                names = {item.attrib.get("name") for item in workbook.iter()
                         if item.tag.rsplit("}", 1)[-1] == "sheet"}
            except (OSError, BadZipFile, KeyError, ElementTree.ParseError):
                continue
            if {"估算参考明细", "产品包装明细"} <= names:
                choices.append(safe)
    return tuple(choices)
