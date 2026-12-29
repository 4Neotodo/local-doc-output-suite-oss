"""Prepare the two required converters before a portable installation succeeds."""
from __future__ import annotations

import json
import os
import shutil
import subprocess
import threading
import uuid
from pathlib import Path
from typing import Callable, Mapping

from . import dependencies as dep, native_discovery
from .config import AppConfig

LABELS = {"libreoffice": "LibreOffice（Excel 转换）", "pdftoppm": "PDF 图片转换工具"}


def _registry_candidates(tool: str) -> tuple[Path, ...]:
    return native_discovery.registry_candidates(tool, os.environ)


def tool_home(config: AppConfig) -> Path:
    return config.bundle_path.parent / "文档转换工具"


def candidates(config: AppConfig, tool: str, environment: Mapping[str, str],
               search_roots: tuple[Path, ...] = ()) -> tuple[Path, ...]:
    saved = dep.read_bindings(config)
    result = [Path(saved.records[tool]["executable"])] if tool in saved.records else []
    try:
        result.extend(dep._probe_candidates(tool, None, environment))
    except dep.DependencyError:
        pass
    ordinary = {key: value for key, value in environment.items()
                if key not in {"SOFFICE_PATH", "LIBREOFFICE_PATH", "PDFTOPPM_PATH"}}
    result.extend(dep._probe_candidates(tool, None, ordinary))
    result.extend(_registry_candidates(tool))
    row = dep.load_inputs()[tool]
    parent = tool_home(config)
    if parent.is_dir() and not dep._has_indirect_component(parent):
        result.extend(path / row["executable_relative_path"] for path in sorted(parent.glob(f"ldos-{tool}-*"))[:1000])
    result.extend(native_discovery.portable_candidates(config.bundle_path, tool, environment, search_roots))
    return tuple(dict.fromkeys(path for path in result if dep._regular(path)))


def verify_conversion(tool: str, executable: Path, work: Path, cancel: threading.Event) -> str:
    """Keep Office profiles short even when the application control path is deep."""
    from local_doc_output.workbook_materialization import (
        NonCriticalTemporaryDirectory, office_temporary_environment,
    )
    work.mkdir(parents=True, exist_ok=True)
    root, _ = office_temporary_environment()
    with NonCriticalTemporaryDirectory(prefix="ldos-conv-", dir=dep._path(root)) as temporary:
        scratch = Path(temporary)
        try:
            return _verify_conversion_at(tool, executable, scratch, cancel)
        except dep.DependencyError as exc:
            raise dep.DependencyError(f"{exc} 处理记录位置：{work}") from exc
        finally:
            for log in scratch.glob("*.log"):
                shutil.copyfile(log, work / log.name)


def _verify_conversion_at(tool: str, executable: Path, work: Path, cancel: threading.Event) -> str:
    """Real bounded local conversion, with an isolated Office profile; no Provider."""
    version = dep.probe_program(tool, executable, work, cancel)
    if tool == "libreoffice":
        from openpyxl import Workbook
        workbook = Workbook()
        workbook.active["A1"] = "Conversion check"
        source = work / "conversion.xlsx"
        workbook.save(source)
        output = work / "output"; output.mkdir()
        args = [str(executable), "-env:UserInstallation=" + (work / "conversion-profile").as_uri(),
                "--headless", "--convert-to", "pdf", "--outdir", str(output), str(source)]
        expected = output / "conversion.pdf"
    else:
        from pypdf import PdfWriter
        writer = PdfWriter(); writer.add_blank_page(width=72, height=72)
        source = work / "conversion.pdf"
        with source.open("wb") as stream:
            writer.write(stream)
        args = [str(executable), "-f", "1", "-singlefile", "-r", "72", "-png", str(source), str(work / "page")]
        expected = work / "page.png"
    code, _ = dep._run_native(executable, subprocess.list2cmdline(args), work=work, cancel=cancel,
                              timeout=90, output_name=f"{tool}-conversion.log")
    if code != 0 or not dep._regular(expected) or expected.stat().st_size == 0:
        reason = f"程序未正常退出，返回码 {code}" if code else "程序已退出，但未生成有效输出文件"
        raise dep.DependencyError(f"{LABELS[tool]} 实际转换失败（{reason}）；请重新运行安装与修复。")
    if tool == "libreoffice":
        from pypdf import PdfReader
        if not PdfReader(expected).pages:
            raise dep.DependencyError("Excel 转换未产生有效页面。")
    else:
        from PIL import Image
        with Image.open(expected) as rendered:
            rendered.verify()
    return version


def bundled_input(config: AppConfig, row: dict) -> Path | None:
    for parent in (config.bundle_path / "工具安装包", config.bundle_path,
                   config.bundle_path.parent / "工具安装包", config.bundle_path.parent):
        path = parent / row["filename"]
        if path.exists() or path.is_symlink():
            dep.verify_input(path, row)  # Corrupted bundled input is an actionable error, never executed.
            return path
    return None


def ensure_required_tools(config: AppConfig, *, progress: Callable[[str], None] = print,
                          environment: Mapping[str, str] | None = None,
                          search_roots: tuple[Path, ...] = ()) -> dict:
    """Caller holds the application lifecycle lock. Save each working tool for retries."""
    environment = os.environ if environment is None else environment
    search_roots = tuple(dep._path(path) for path in search_roots)
    if any(not path.is_dir() for path in search_roots):
        raise dep.DependencyError("指定的现有工具目录不存在或不可访问；请检查 --tools-dir 路径。")
    saved = dep.read_bindings(config)
    if saved.error:
        path = dep.bindings_path(config)
        if not dep._regular(path) or dep._has_indirect_component(path):
            raise dep.DependencyError("工具路径记录不是普通文件；请检查路径，原文件未改动。")
        backup = path.with_name(path.name + ".damaged-" + uuid.uuid4().hex + ".bak")
        raw = path.read_bytes()
        with backup.open("xb") as stream:
            stream.write(raw)
        if backup.read_bytes() != raw or dep.read_bindings(config).identity != saved.identity:
            raise dep.DependencyError("工具路径记录备份未确认或文件已变化；原记录未改动。")
        dep.save_bindings(config, {}, expected_identity=saved.identity)
        progress(f"已保留损坏的工具路径记录：{backup}；正在重新检测。")
    checks = {}
    for tool in dep.TOOLS:
        progress(f"正在检查 {LABELS[tool]}……")
        work = dep._new_work(config.control_path / "runtime-cache" / "required-tools")
        record = None
        failures = []
        found = candidates(config, tool, environment, search_roots) if search_roots else candidates(config, tool, environment)
        for index, candidate in enumerate(found):
            try:
                version = verify_conversion(tool, candidate, work / str(index), threading.Event())
                previous = dep.read_bindings(config).records.get(tool)
                record = dict(previous) if previous and previous["executable"] == str(candidate) else {
                    "executable": str(candidate), "source": "existing", "install_root": None, "input_sha256": None}
                record["version"] = version
                break
            except (dep.DependencyError, OSError, ValueError) as exc:
                failures.append(str(exc))
        if record is None:
            row = dep.load_inputs()[tool]
            offline = bundled_input(config, row)
            target, cache = dep.propose_install_locations(config, tool, tool_home(config))
            progress(f"正在准备 {LABELS[tool]}：" + ("使用随包安装文件" if offline else "自动下载"))
            saved = dep.read_bindings(config)
            op = dep.start_operation(config, tool=tool, kind="install", expected_identity=saved.identity,
                                     target=str(target), download_home=str(cache), offline=str(offline) if offline else None)
            last_message = None
            while not op.done.wait(0.2):
                dep._refresh_msi_stop(op)
                if op.message != last_message:
                    progress(op.message); last_message = op.message
            if op.error or op.result is None:
                raise dep.DependencyError(f"{LABELS[tool]} 未安装完成：{op.error or op.message}。重新运行“安装与修复”可重试，已可用的工具会复用。")
            record = dict(op.result)
            record["version"] = verify_conversion(tool, Path(record["executable"]), work / "installed", threading.Event())
        saved = dep.read_bindings(config)
        dep.save_bindings(config, {**saved.records, tool: record}, expected_identity=saved.identity)
        checks[tool] = record
        progress(f"{LABELS[tool]}：实际转换检查通过。")
    receipt = {"schema_version": "ldos-required-tools-ready:v1", "tools": checks}
    path = config.control_path / "required-tools-ready.json"
    temporary = path.with_suffix(".tmp")
    temporary.write_bytes(dep._json_bytes(receipt))
    os.replace(temporary, path)
    return receipt


def ready_status(config: AppConfig, tool: str) -> str:
    saved = dep.read_bindings(config)
    if saved.error:
        return "异常：工具设置无法读取，请运行安装与修复"
    record = saved.records.get(tool)
    if record is None or not dep._regular(Path(record["executable"])):
        return "缺失或不可用，请运行安装与修复"
    try:
        receipt = json.loads((config.control_path / "required-tools-ready.json").read_text(encoding="ascii"))
        if receipt.get("schema_version") != "ldos-required-tools-ready:v1" or receipt["tools"].get(tool) != record:
            return "尚未检查，请运行安装与修复"
    except (OSError, ValueError, KeyError, TypeError):
        return "尚未检查，请运行安装与修复"
    return f"已通过转换检查 · {record['version']}"
