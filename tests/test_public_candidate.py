import ast
import json
from pathlib import Path
import openpyxl

ROOT = Path(__file__).resolve().parents[1]
PKG = ROOT / "packages" / "local_doc_output" / "spec_packages"

def test_all_runtime_modules_parse():
    for path in ROOT.rglob("*.py"):
        ast.parse(path.read_text(encoding="utf-8"), filename=str(path))

def test_catalog_contains_19_features():
    declarations = [json.loads(p.read_text(encoding="utf-8")) for p in PKG.glob("*/spec_package.json")]
    assert len(declarations) == 19
    assert len({p["package_id"] for p in declarations}) == 19
    for p in declarations:
        assert p["entrypoint"]["factory"]
        assert p["required_kernel_contract"] == "phase-b-kernel:v1"

def test_templates_open_and_have_no_external_links():
    for path in PKG.rglob("*.xlsx"):
        workbook = openpyxl.load_workbook(path, keep_links=True)
        assert workbook.sheetnames
        assert not workbook._external_links
        for sheet in workbook:
            assert sheet.sheet_state == "visible"
            assert not sheet._images
            assert not sheet._charts

def test_generic_workbook_example(tmp_path):
    from openpyxl import Workbook, load_workbook
    p = tmp_path / "synthetic.xlsx"
    w = Workbook()
    w.active.append(["item", "quantity", "price", "amount"])
    w.active.append(["DEMO-01", 3, 12, "=B2*C2"])
    w.save(p)
    assert load_workbook(p).active["D2"].value == "=B2*C2"

def test_build_install_and_load_all_declared_features(tmp_path):
    from local_doc_output.phase_b.packages import build_ldospkg, PhaseBPackageManager
    from local_doc_output.phase_b.runtime import PhaseBKernel
    manager = PhaseBPackageManager(tmp_path / "registry")
    kernel = PhaseBKernel(manager)
    for directory in sorted(p.parent for p in PKG.glob("*/spec_package.json")):
        declaration = json.loads((directory / "spec_package.json").read_text(encoding="utf-8"))
        package_id = declaration["package_id"]
        installed_artifact = tmp_path / (package_id + ".ldospkg")
        build_ldospkg(directory, installed_artifact)
        manager.install(installed_artifact)
        active = manager.activate(package_id)
        try:
            binding = kernel._load_active_runner_binding(active)
            assert binding is not None
        finally:
            active.release_runtime_claim()

def test_existing_signature():
    source = (ROOT / "apps/local_doc_output_app/src/local_doc_output_app/desktop.py").read_text(encoding="utf-8")
    assert '<span class="ldos-signature">by Aper</span>' in source
    assert '.ldos-signature { position: fixed; right: 22px; bottom: 8px;' in source
