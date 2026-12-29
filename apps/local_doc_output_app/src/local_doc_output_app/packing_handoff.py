"""Coordinate a confirmed BL packaging handoff using the two existing package workspaces."""

from hashlib import sha256
from pathlib import Path
from tempfile import NamedTemporaryFile

from dataclasses import replace
import os
from local_doc_output.phase_b.errors import PhaseBError, display_persisted_text
from local_doc_output.phase_b.manifest import read_phase_b_manifest
from local_doc_output.phase_b.materials import (
    ingest_material,
    build_content_view,
    CONTENT_POLICY_CAPABILITIES,
)
from local_doc_output.phase_b.packages import validate_package_relative_path
from local_doc_output.phase_b.runtime import PhaseBKernel, KernelServiceBundle, RunAuthorization
from local_doc_output.phase_b.workspaces import (
    WorkspaceLayout,
    atomic_write_json,
    ensure_regular_file,
    read_stable_json,
    workspace_mutation_lock,
)
from local_doc_output_app.config import DATA_HOME_ENV
from local_doc_output_app.reference_inputs import _discovered_capability_package_ids

# Exchange protocol this coordinator implements for cumulative packing consumers.
# Source and target packages opt in through their manifest declarations.
TARGET_CAPABILITY = "customer-packing.cumulative.update"
PURPOSE = "packing_handoff"
EXCHANGE_FILE = "产品包装明细_交接.xlsx"
INPUT_ROLE = "historical_packing_lists"


def __getattr__(name: str):
    if name == "TARGET":
        discovered = sorted(
            _discovered_capability_package_ids(
                TARGET_CAPABILITY,
                handoff_deliverable_id=PURPOSE,
            )
        )
        if len(discovered) == 1:
            return discovered[0]
        raise AttributeError(name)
    raise AttributeError(name)


def _manifests_under_packages_root(packages_root: Path):
    if not packages_root.is_dir():
        return
    for descriptor in sorted(packages_root.glob("*/*/content/spec_package.json"), key=lambda item: str(item).casefold()):
        try:
            yield read_phase_b_manifest(descriptor)
        except (PhaseBError, ValueError, OSError):
            continue


def _record_manifest(manager, record):
    content_path = getattr(record, "content_path", None)
    if isinstance(content_path, Path):
        descriptor = content_path / "spec_package.json"
        if not descriptor.is_file():
            return None
        try:
            candidate = read_phase_b_manifest(descriptor)
        except (PhaseBError, ValueError, OSError):
            return None
        if manager is not None:
            verified = manager.verify_installed(record)
            return candidate if verified is None else verified
        return candidate
    if manager is not None:
        return manager.verify_installed(record)
    return getattr(record, "manifest", None)


def _supported_target_ids(*, manager=None, workspace: Path | None = None) -> frozenset[str]:
    found = set(
        _discovered_capability_package_ids(
            TARGET_CAPABILITY,
            handoff_deliverable_id=PURPOSE,
        )
    )
    if manager is not None:
        for record in manager.list_installed():
            try:
                manifest = _record_manifest(manager, record)
            except (PhaseBError, ValueError, OSError):
                continue
            if manifest is not None and TARGET_CAPABILITY in getattr(manifest, "provided_business_capabilities", ()):
                found.add(record.package_id)
    roots: list[Path] = []
    if workspace is not None and workspace.parent.name == "workspaces":
        roots.append(workspace.parent.parent / "packages")
    env_home = os.environ.get(DATA_HOME_ENV, "").strip()
    if env_home:
        roots.append(Path(env_home) / "packages")
    for packages_root in roots:
        for manifest in _manifests_under_packages_root(packages_root):
            if TARGET_CAPABILITY in manifest.provided_business_capabilities:
                found.add(manifest.package_id)
    return frozenset(found)


def _source_manifest_for_workspace(workspace: Path, *, manager=None):
    source_id = _workspace_package_id(WorkspaceLayout.at(workspace))
    if not isinstance(source_id, str) or not source_id:
        return None
    if manager is not None:
        for record in manager.list_installed():
            if record.package_id == source_id:
                try:
                    return _record_manifest(manager, record)
                except (PhaseBError, ValueError, OSError):
                    return None
    if workspace.parent.name == "workspaces":
        for manifest in _manifests_under_packages_root(workspace.parent.parent / "packages"):
            if manifest.package_id == source_id:
                return manifest
    return None


def _expected_target_ids_for_workspace(workspace: Path | None, *, manager=None) -> frozenset[str]:
    supported = _supported_target_ids(manager=manager, workspace=workspace)
    if workspace is None:
        return supported
    source_manifest = _source_manifest_for_workspace(workspace, manager=manager)
    if source_manifest is None:
        return supported
    item = declared(source_manifest, manager=manager, workspace=workspace)
    if item is None:
        return frozenset()
    return frozenset({item["target_package_id"]}) & supported


def declared(manifest, *, manager=None, workspace: Path | None = None):
    """The package's declared handoff of PURPOSE to a supported consumer, or None."""
    handoffs = getattr(manifest, "handoffs", ())
    if not isinstance(handoffs, (tuple, list)):
        return None
    supported = _supported_target_ids(manager=manager, workspace=workspace)
    for item in handoffs:
        if item.get("deliverable_id") == PURPOSE and item.get("target_package_id") in supported:
            return item
    return None


def enabled(manifest, options, *, manager=None, workspace: Path | None = None):
    """Whether the frozen run options select the declared handoff."""
    item = declared(manifest, manager=manager, workspace=workspace)
    return item is not None and dict(options or ()).get(item["enabled_by"]["option_id"]) == item["enabled_by"]["value"]


def _workspace_package_id(layout):
    identity = _read(layout.workspace_record, layout.root) or {}
    return identity.get("package_id")


def _read(path, root):
    if not path.exists():
        return None
    ensure_regular_file(root, path, must_exist=True)
    return read_stable_json(path, root=root)


def _run_record(layout, run_id):
    active = _read(layout.active_run_record, layout.root)
    if active and active.get("run_id") == run_id:
        return active
    return _read(layout.run_root(run_id) / "run.json", layout.root)


def _link_path(workspace, run_id):
    return WorkspaceLayout.at(workspace).run_root(run_id) / "reports" / "packing_handoff.json"


def handoff_status(workspace, run_id):
    return _read(_link_path(workspace, run_id), workspace)


def _store(workspace, run_id, link, status, message):
    link.update(status=status, message=message)
    atomic_write_json(_link_path(workspace, run_id), link, root=workspace)
    return link


def _binding_path(workspace):
    return WorkspaceLayout.at(workspace).metadata_directory / "packing_target.json"


def _valid_target_for_workspace(workspace: Path, installed, *, manager=None) -> bool:
    expected = _expected_target_ids_for_workspace(workspace, manager=manager)
    if getattr(installed, "package_id", None) not in expected:
        return False
    manifest = _record_manifest(manager, installed)
    if manifest is not None and TARGET_CAPABILITY not in getattr(manifest, "provided_business_capabilities", ()):
        return False
    return True


def set_target(workspace, installed, *, manager=None):
    binding = (
        {}
        if installed is None
        else {
            "package_id": installed.package_id,
            "workspace_id": installed.workspace_id,
            "package_identity": installed.package_identity,
        }
    )
    if binding and not _valid_target_for_workspace(workspace, installed, manager=manager):
        raise ValueError("请选择正确的客户基础表工作区。")
    atomic_write_json(_binding_path(workspace), binding, root=workspace)


def selected_target(workspace):
    return _read(_binding_path(workspace), workspace) or {}


def _target_tuple(binding, *, manager=None, workspace: Path | None = None):
    expected = _expected_target_ids_for_workspace(workspace, manager=manager)
    package_id = binding.get("package_id")
    if not isinstance(package_id, str) or package_id not in expected:
        raise ValueError("请先选择已安装的客户基础表工作区，再继续更新。")
    return package_id, binding["workspace_id"], binding["package_identity"]


class _DirectExchangeOnly:
    capabilities = frozenset({"ai.text.generate"})

    def generate_text(self, request):
        raise RuntimeError("标准交接文件应由客户基础表直接读取。")


def _committed(layout, origin_run):
    state = _read(layout.state_current / "current_state.json", layout.root) or {}
    run_id = state.get("handoff_batches", {}).get(origin_run)
    if run_id is None:
        return None
    receipt = _read(layout.run_root(run_id) / "settlement.json", layout.root)
    if receipt is None:
        active = _read(layout.active_run_record, layout.root) or {}
        if (active.get("run_id") == run_id and active.get("package_id") == _workspace_package_id(layout) and
                (active.get("state") == "COMMITTING" or active.get("settlement_disposition") == "COMMITTED")):
            return None  # The normal target kernel must finish its durable settlement before reporting success.
    if not receipt or receipt.get("run_id") != run_id or receipt.get("disposition") != "COMMITTED":
        raise ValueError("客户基础表已记录过本批次，但原保存记录不一致，未重复写入；请到客户基础表的历史记录中核对。")
    return run_id


def _frozen_exchange(workspace, run_id):
    layout = WorkspaceLayout.at(workspace)
    run = layout.run_root(run_id)
    record = _run_record(layout, run_id)
    if (not record or record.get("run_id") != run_id
            or record.get("package_id") != _workspace_package_id(layout)):
        raise ValueError("找不到本次待确认的包装交接结果，请返回工作页重新核对。")
    receipt = _read(run / "settlement.json", workspace)
    if receipt:
        if receipt.get("disposition") != "COMMITTED" or receipt.get("run_id") != run_id:
            raise ValueError("本次结果已被放弃，无法再更新客户基础表。")
    else:
        active = _read(layout.active_run_record, workspace) or {}
        if (
            active.get("run_id") != run_id
            or active.get("state") != "AWAITING_COMMIT"
            or active.get("actionable_candidate") is not True
            or active.get("settlement_disposition")
        ):
            raise ValueError("当前待确认的本次结果状态已变化，请返回工作页重新打开。")
    artifacts = [item for item in record.get("candidate_artifacts", ()) if item["deliverable_id"] == PURPOSE]
    prior = handoff_status(workspace, run_id) or {}
    if not artifacts and not prior.get("source_sha256"):
        return None
    if len(artifacts) > 1:
        raise ValueError("本次生成了多份包装交接文件，无法确认使用哪一份，请重新生成。")
    frozen = run / "reports" / EXCHANGE_FILE
    digest = artifacts[0]["sha256"] if artifacts else prior["source_sha256"]
    if not frozen.exists():
        if not artifacts:
            raise ValueError("找不到本次已锁定的包装交接文件，请返回工作页重新生成。")
        filename = validate_package_relative_path(artifacts[0]["filename"])
        directory = run / "candidate"
        original = ensure_regular_file(directory, directory / filename, must_exist=True)
        data = original.read_bytes()
        if sha256(data).hexdigest() != digest:
            raise ValueError("包装交接文件在核对后被修改过，未继续更新；请重新生成后再保存。")
        with NamedTemporaryFile(dir=run / "reports", prefix=".packing-", delete=False) as stream:
            temporary = Path(stream.name)
            try:
                stream.write(data)
            except BaseException:
                stream.close()
                temporary.unlink(missing_ok=True)
                raise
        try:
            temporary.replace(frozen)
        finally:
            temporary.unlink(missing_ok=True)
    ensure_regular_file(run, frozen, must_exist=True)
    if sha256(frozen.read_bytes()).hexdigest() != digest:
        raise ValueError("待交接的包装文件与本次核对的结果不一致，未继续更新；请重新生成。")
    return frozen, digest


def prepare(config, manager, workspace, run_id, *, retry=False):
    """Freeze the source, then create or recover one normal cumulative candidate."""
    with workspace_mutation_lock(WorkspaceLayout.at(workspace)):
        return _prepare_locked(config, manager, workspace, run_id, retry)


def _prepare_locked(config, manager, workspace, run_id, retry):
    existing = handoff_status(workspace, run_id) or {}
    if existing.get("status") == "未保存":
        return existing
    link = dict(existing)
    try:
        frozen = _frozen_exchange(workspace, run_id)
        if frozen is None:
            return None
        path, digest = frozen
        link["source_sha256"] = digest
        binding = link.get("target") or selected_target(workspace)
        if retry and binding:
            new_binding = selected_target(workspace)
            if (
                new_binding
                and new_binding != binding
                and new_binding.get("workspace_id") == binding.get("workspace_id")
            ):
                binding = new_binding
        target = _target_tuple(binding, manager=manager, workspace=workspace)
        link["target"] = binding
        active = manager.bound_workspace(*target)
        try:
            layout, manifest = active.workspace, active.manifest
            committed = _committed(layout, run_id)
            if committed:
                link["target_run_id"] = committed
                return _store(workspace, run_id, link, "已保存", "客户基础表此前已保存过本次更新，已关联原保存记录。")
            current = _read(layout.active_run_record, layout.root)
            if current:
                owns = current.get("run_id") == link.get("target_run_id") or (
                    link.get("status") == "准备中"
                    and current.get("config_identity") == "bl-handoff-" + run_id
                    and [
                        x.get("sha256")
                        for x in current.get("material_snapshots", ())
                        if x.get("material_id") == INPUT_ROLE
                    ]
                    == [digest]
                )
                if not owns:
                    raise ValueError("客户基础表还有另一笔未保存的结果，请先到客户基础表保存或放弃后，再重试本次包装更新。")
                link["target_run_id"] = current["run_id"]
        finally:
            active.release_runtime_claim()
        kernel = PhaseBKernel(manager, target=target)
        if current and current.get("state") == "AWAITING_COMMIT":
            if retry and existing.get("status") == "失败":
                kernel.discard_candidate(expected_run_id=current["run_id"])
            else:
                return _store(workspace, run_id, link, "候选", "客户基础表的本次更新结果已生成，请在本页核对。")
        elif current:
            if current.get("settlement_disposition") or current.get("state") == "COMMITTING":
                kernel.resume_pending_settlement()
                committed = _committed(layout, run_id)
                if committed:
                    link["target_run_id"] = committed
                    return _store(workspace, run_id, link, "已保存", "已恢复客户基础表的保存记录。")
            raise ValueError("客户基础表有一项尚未结束的处理，请先到客户基础表处理完成后再重试。")
        _store(workspace, run_id, link, "准备中", "正在生成客户基础表的本次更新结果。")
        snap = ingest_material(path, manifest.material(INPUT_ROLE), layout, materialize_content=False)
        if snap.sha256 != digest:
            raise ValueError("客户基础表读到的包装交接文件与原文件不一致，未继续更新；请重试。")
        from .services import scan_incoming, runtime_configuration

        references = scan_incoming(layout.root, manifest, workspace_stable_idle=False, references_only=True)
        if not references.ready:
            raise ValueError("；".join(references.issues) or "客户基础表的参考资料待补。")
        refs = tuple(
            ingest_material(
                item.path,
                manifest.material(item.material_id),
                layout,
                source_name=item.source_name,
                materialize_content=False,
            )
            for item in references.files
        )
        if any(item.sha256 != ref.sha256 for item, ref in zip(references.files, refs)):
            raise ValueError("客户基础表的参考资料在读取期间被改动过，请确保文件稳定后重试。")
        required = kernel.required_material_content((snap, *refs))
        if (INPUT_ROLE, snap.source_name) in required:
            raise ValueError("当前安装的客户基础表版本无法直接读取新版包装交接文件，请先在设置中更新该功能后再重试。")
        # The standard exchange uses only the target's normal direct reader.
        services = KernelServiceBundle(
            frozenset(manifest.required_kernel_capabilities), {"ai.text.generate": _DirectExchangeOnly()}
        )
        authorization = RunAuthorization(0, "bl-handoff-" + run_id)
        if required:
            from . import dependencies

            options = dependencies.renderer_options(config, references)
            options.update(
                {
                    key: True
                    for capability, key in CONTENT_POLICY_CAPABILITIES.items()
                    if capability in manifest.required_kernel_capabilities
                }
            )
            refs = tuple(
                replace(
                    item,
                    content_view=build_content_view(
                        item.snapshot_path, item.media_type, source_name=item.source_name, **options
                    ),
                )
                if (item.material_id, item.source_name) in required
                else item
                for item in refs
            )
            active = manager.bound_workspace(*target)
            try:
                services, authorization, readiness = runtime_configuration(
                    config, active, material_count=len(required)
                )
                if not readiness.ready or services is None:
                    raise ValueError(readiness.detail)
                authorization = replace(authorization, config_identity="bl-handoff-" + run_id)
            finally:
                active.release_runtime_claim()
        result = kernel.start_run((snap, *refs), services, authorization)
        link["target_run_id"] = result.run_id
        current = _run_record(layout, result.run_id)
        if current.get("state") != "AWAITING_COMMIT":
            raise ValueError("客户基础表没有生成可确认的本次结果，请先检查客户基础表的提示说明。")
        return _store(workspace, run_id, link, "候选", "请在本页核对客户基础表的本次更新结果。")
    except Exception as error:
        return _store(workspace, run_id, link, "失败", str(error))


def target_files(manager, link):
    active = manager.bound_workspace(*_target_tuple(link["target"], manager=manager))
    try:
        run = active.workspace.run_root(link["target_run_id"])
        record = _run_record(active.workspace, link["target_run_id"])
        if not record:
            return []
        directory = (
            active.workspace.formal_output_current if link["status"] == "已保存" else run / "candidate"
        )
        paths = []
        for item in record.get("candidate_artifacts", ()):
            if item["formal"]:
                path = ensure_regular_file(
                    directory, directory / validate_package_relative_path(item["filename"]), must_exist=True
                )
                if sha256(path.read_bytes()).hexdigest() == item["sha256"]:
                    paths.append(path)
        return paths
    finally:
        active.release_runtime_claim()


def _candidate_summary(manager, link):
    active = manager.bound_workspace(*_target_tuple(link["target"], manager=manager))
    try:
        path = active.workspace.run_root(link["target_run_id"]) / "reports" / "package_candidate_summary.txt"
        if path.exists():
            ensure_regular_file(active.workspace.root, path, must_exist=True)
            return path.read_text(encoding="utf-8").strip()
    finally:
        active.release_runtime_claim()


def _save_target(config, manager, workspace, run_id):
    link = handoff_status(workspace, run_id)
    if not link or link["status"] not in {"候选", "已保存"}:
        return link
    try:
        receipt = _read(WorkspaceLayout.at(workspace).run_root(run_id) / "settlement.json", workspace)
        source_record = _run_record(WorkspaceLayout.at(workspace), run_id) or {}
        saved = source_record.get("purpose_saves", {}).get(PURPOSE, {}).get("state") == "saved"
        if not saved and (not receipt or receipt.get("disposition") != "COMMITTED"
                          or receipt.get("run_id") != run_id):
            raise ValueError("请先确认保存本次客户产品包装基础表更新，再同步到客户基础表。")
        target = _target_tuple(link["target"], manager=manager, workspace=workspace)
        active = manager.bound_workspace(*target)
        try:
            committed = _committed(active.workspace, run_id)
        finally:
            active.release_runtime_claim()
        if committed:
            link["target_run_id"] = committed
            return _store(workspace, run_id, link, "已保存", "客户基础表此前已保存过本次更新，已关联原保存记录。")
        if link["status"] != "候选":
            raise ValueError("本次客户基础表的保存记录尚未确认，请先核对客户基础表。")
        expected = link["target_run_id"]
        result = PhaseBKernel(manager, target=target).commit_candidate(expected_run_id=expected)
        active = manager.bound_workspace(*target)
        try:
            committed = _committed(active.workspace, run_id)
        finally:
            active.release_runtime_claim()
        if result.run_id != expected or not committed:
            raise ValueError("未查到本批次对应的正式保存记录，请打开客户基础表核对。")
        link["target_run_id"] = committed
        if committed != result.run_id:
            return _store(workspace, run_id, link, "已保存", "客户基础表此前已保存过本次更新，已关联原保存记录。")
        return _store(workspace, run_id, link, "已保存", "客户基础表已保存，本次更新已记录。")
    except Exception as error:
        return _store(workspace, run_id, link, "失败", str(error))


def cancel_target(manager, workspace, run_id):
    link = handoff_status(workspace, run_id)
    if not link or link.get("status") not in ("候选", "失败") or not link.get("target_run_id"):
        return
    try:
        kernel = PhaseBKernel(manager, target=_target_tuple(link["target"], manager=manager, workspace=workspace))
        kernel.discard_candidate(expected_run_id=link["target_run_id"])
        _store(workspace, run_id, link, "未保存", "已放弃本次客户产品包装基础表更新。")
    except Exception as error:
        _store(workspace, run_id, link, "失败", str(error))


def confirm(config, manager, workspace, run_id, included):
    if included is None:
        raise ValueError("请选择已就绪的输出目的。")
    if PURPOSE in included:
        link = handoff_status(workspace, run_id)
        if not link or link["status"] not in {"候选", "已保存"}:
            raise ValueError("请先核对客户基础表待确认的本次结果。")
    result = PhaseBKernel(manager).commit_candidate(included_row_ids=included, expected_run_id=run_id)
    source = _run_record(WorkspaceLayout.at(workspace), run_id) or {}
    if (source.get("purpose_saves", {}).get(PURPOSE, {}).get("state") == "saved"
            or (PURPOSE in included and PURPOSE in (source.get("included_row_ids") or ()))):
        _save_target(config, manager, workspace, run_id)
    elif PURPOSE not in included and PURPOSE not in source.get("purpose_saves", {}):
        link = handoff_status(workspace, run_id)
        if link and link["status"] == "候选":
            cancel_target(manager, workspace, run_id)
    return result


def render_binding(st, manager, workspace):
    expected = _expected_target_ids_for_workspace(workspace, manager=manager)
    installed = next(
        (
            item
            for item in manager.list_installed()
            if item.package_id in expected and _valid_target_for_workspace(workspace, item, manager=manager)
        ),
        None,
    )
    if installed is None:
        st.info("未安装客户产品包装基础表，其他目的可继续生成。")
        return
    old = selected_target(workspace)
    options = [None, installed.workspace_id]
    current = old.get("workspace_id") if old.get("package_identity") == installed.package_identity else None
    chosen = st.selectbox(
        "客户产品包装基础表保存位置",
        options,
        index=options.index(current) if current in options else 0,
        format_func=lambda val: str(installed.workspace_path) if val else "请选择已有工作区",
        key=f"packing-target-{workspace}-{installed.package_identity}",
    )
    if chosen != current:
        set_target(workspace, installed if chosen else None, manager=manager)


# Persisted status/message display mapping: never change persisted values on disk;
# map both legacy and current records to plain user wording at display time.
_HANDOFF_STATUS_DISPLAY = {
    "候选": "待确认",
    "准备中": "准备中",
    "已保存": "已保存",
    "未保存": "未保存",
    "失败": "未完成",
}
_LEGACY_MESSAGE_DISPLAY = {
    "请绑定已安装的客户基础表工作区。": "请先选择已安装的客户基础表工作区，再继续更新。",
    "客户基础表已登记本批次，但原提交回执不一致，请核对提交历史。": "客户基础表已记录过本批次，但原保存记录不一致，未重复写入；请到客户基础表的历史记录中核对。",
    "找不到本次场景四候选。": "找不到本次待确认的包装交接结果，请返回工作页重新核对。",
    "本次场景四候选已放弃。": "本次结果已被放弃，无法再更新客户基础表。",
    "请重新打开当前待确认的场景四候选。": "当前待确认的本次结果状态已变化，请返回工作页重新打开。",
    "本次交接文件不唯一。": "本次生成了多份包装交接文件，无法确认使用哪一份，请重新生成。",
    "缺少本次已冻结的交接文件。": "找不到本次已锁定的包装交接文件，请返回工作页重新生成。",
    "交接文件在核对后发生变化。": "包装交接文件在核对后被修改过，未继续更新；请重新生成后再保存。",
    "冻结的交接文件与候选不一致。": "待交接的包装文件与本次核对的结果不一致，未继续更新；请重新生成。",
    "客户基础表有其他活动候选，本次包装尚未累计。": "客户基础表还有另一笔未保存的结果，请先到客户基础表保存或放弃后，再重试本次包装更新。",
    "客户基础表候选已生成。": "客户基础表的本次更新结果已生成，请在本页核对。",
    "请先在客户基础表处理尚未结束的运行。": "客户基础表有一项尚未结束的处理，请先到客户基础表处理完成后再重试。",
    "正在准备客户基础表候选。": "正在生成客户基础表的本次更新结果。",
    "客户基础表接收的冻结文件与来源不一致。": "客户基础表读到的包装交接文件与原文件不一致，未继续更新；请重试。",
    "客户基础表参考资料在冻结时发生变化。": "客户基础表的参考资料在读取期间被改动过，请确保文件稳定后重试。",
    "已安装的客户基础表未能直接读取 v2 交接格式，请更新后重试。": "当前安装的客户基础表版本无法直接读取新版包装交接文件，请先在设置中更新该功能后再重试。",
    "客户基础表没有产生可确认的候选。": "客户基础表没有生成可确认的本次结果，请先检查客户基础表的提示说明。",
    "请在同页核对客户基础表候选。": "请在本页核对客户基础表的本次更新结果。",
    "场景四的包装目的尚未确认保存。": "请先确认保存本次客户产品包装基础表更新，再同步到客户基础表。",
    "本次客户基础表提交回执待核对。": "本次客户基础表的保存记录尚未确认，请先核对客户基础表。",
    "未查到本批次对应的正式登记和回执，请核对客户基础表。": "未查到本批次对应的正式保存记录，请打开客户基础表核对。",
    "已放弃本次包装更新候选。": "已放弃本次客户产品包装基础表更新。",
    "请先核对客户基础表待确认的候选。": "请先核对客户基础表待确认的本次结果。",
    "已查回客户基础表原提交回执。": "客户基础表此前已保存过本次更新，已关联原保存记录。",
    "已恢复客户基础表提交回执。": "已恢复客户基础表的保存记录。",
    "客户基础表已提交，本次批次已登记。": "客户基础表已保存，本次更新已记录。",
    "需配置固定响应文件引用与文档日期": "请先配置本机固定响应文件位置和文档日期",
    "请在设置中填写服务接口地址、模型及密钥在系统中的名称": "请在“设置 → 智能服务”中填写服务接口地址、模型及密钥在系统中的名称",
    "绑定的累计工作区或安装版本已变化，请重新绑定。": "关联的数据工作区或已安装功能版本已发生变化，请重新绑定。",
    "绑定的累计工作区身份不符。": "关联的数据工作区与原记录不一致，请重新确认。",
}


def _display_handoff_status(status: str) -> str:
    return _HANDOFF_STATUS_DISPLAY.get(status, status)


def _display_handoff_message(message: str) -> str:
    if not message:
        return ""
    if message in _LEGACY_MESSAGE_DISPLAY:
        return _LEGACY_MESSAGE_DISPLAY[message]
    from .services import display_service_text
    mapped = display_service_text(message)
    if mapped != message:
        return mapped
    return display_persisted_text(message)


def render_status(st, config, manager, workspace, run_id, *, settled=False):
    link = handoff_status(workspace, run_id)
    if not link:
        return
    st.markdown("#### 客户产品包装基础表更新")
    st.write(f"{_display_handoff_status(link['status'])} · {link['message']}")
    if link.get("target_run_id") and link["status"] in {"候选", "已保存"}:
        st.caption(
            "以下为客户基础表本次已保存的更新结果文件："
            if link["status"] == "已保存"
            else "以下为客户基础表本次待确认的更新结果文件，可先打开核对："
        )
        try:
            summary = _candidate_summary(manager, link)
            if summary:
                st.text(summary)
            for path in target_files(manager, link):
                st.download_button(
                    "打开核对 · " + path.name,
                    data=path.read_bytes(),
                    file_name=path.name,
                    key=f"packing-file-{run_id}-{path.name}",
                    on_click="ignore",
                )
        except (OSError, ValueError, RuntimeError) as error:
            st.warning(_display_handoff_message(str(error)))
    if settled:
        receipt = _read(WorkspaceLayout.at(workspace).run_root(run_id) / "settlement.json", workspace) or {}
        if receipt.get("disposition") != "COMMITTED":
            return
    if link["status"] == "失败":
        render_binding(st, manager, workspace)
        if st.button("仅重试客户产品包装基础表更新", key="retry-packing-" + run_id):
            prepare(config, manager, workspace, run_id, retry=True)
            st.rerun()
    if settled and link["status"] == "候选" and st.button("确认保存包装更新", key="settle-packing-" + run_id):
        _save_target(config, manager, workspace, run_id)
        st.rerun()
