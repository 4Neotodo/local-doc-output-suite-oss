"""Protected complete workbooks and previous versions, independent of the editor."""
from __future__ import annotations
import hashlib,io,json,os,uuid,stat
from datetime import datetime,timezone
from pathlib import Path
from zipfile import ZipFile
from openpyxl import load_workbook
from .workspaces import atomic_write_json,ensure_contained,ensure_regular_file,read_stable_json,replace_file


def workbook_identity(data):
    with ZipFile(io.BytesIO(data)) as archive:
        if archive.testzip() is not None:raise ValueError("工作簿尚未完整保存")
    book=load_workbook(io.BytesIO(data),data_only=False)
    try:
        content=[]
        for sheet in book.worksheets:
            cells=[]
            for row in sheet:
                for cell in row:
                    if cell.value is None and not cell.has_style and cell.comment is None:continue
                    cells.append([cell.coordinate,cell.value,cell.data_type,cell.number_format,
                        str(cell.font),str(cell.fill),str(cell.border),str(cell.alignment),str(cell.protection),
                        None if cell.comment is None else [cell.comment.text,cell.comment.author],
                        None if cell.hyperlink is None else cell.hyperlink.target])
            content.append([sheet.title,sheet.sheet_state,cells,sorted(str(x) for x in sheet.merged_cells.ranges),
                str(sheet.freeze_panes),[(k,v.height,v.hidden) for k,v in sheet.row_dimensions.items()],
                [(k,v.width,v.hidden,v.min,v.max) for k,v in sheet.column_dimensions.items()]])
        return hashlib.sha256(json.dumps(content,ensure_ascii=False,sort_keys=True,default=str,separators=(",",":")).encode()).hexdigest()
    finally:book.close()


def read_complete(path):
    before=path.stat();data=path.read_bytes();after=path.stat()
    if (before.st_size,before.st_mtime_ns)!=(after.st_size,after.st_mtime_ns) or len(data)!=after.st_size:
        raise ValueError("报表仍在保存")
    return data,workbook_identity(data)


def protect_backup_outputs(workspace, backup=None):
    """Freeze historical output files; caller holds the workspace mutation lock."""
    root = Path(workspace)
    roots = (Path(backup) / "outputs",) if backup is not None else tuple(
        outputs for parent in (root / "state" / "backups", root / "state" / "manual_backups")
        if parent.exists() for outputs in parent.glob("*/outputs"))
    active_path = root / ".ldos" / "active_run.json"
    active = read_stable_json(active_path, root=root).get("run_id") if backup is None and active_path.exists() else None
    for outputs in roots:
        # Incomplete commit backups may still be owned recovery/cleanup paths.
        # The explicit COMMITTED settlement call is allowed to freeze this run.
        if active is not None and outputs.parent == root / "state" / "backups" / active:
            continue
        if not outputs.exists():
            continue
        ensure_contained(root, outputs, must_exist=True)
        for path in outputs.rglob("*"):
            ensure_contained(root, path, must_exist=True)
            if path.is_file():
                ensure_regular_file(root, path, must_exist=True).chmod(stat.S_IREAD)


def writable_copy_tree(root):
    """Only used on an owned restore staging tree, never the historical source."""
    for path in Path(root).rglob("*"):
        ensure_contained(root, path, must_exist=True)
        if path.is_file():
            ensure_regular_file(root, path, must_exist=True).chmod(stat.S_IREAD | stat.S_IWRITE)


def declared_report_paths(manifest, artifacts):
    """C1a 备份接入：既有能力声明 + 已验证交付物绑定的正式相对路径。

    artifacts 使用运行记录的 deliverable_id/filename；不按包 ID 或文件名猜范围。
    C1b 使用同一接口组装运行开始的完整检查点。
    """
    if "outputs.manual-save-backup.v1" not in manifest.provided_business_capabilities:
        return ()
    from .packages import validate_package_relative_path
    selected = {item.deliverable_id for item in manifest.deliverables
                if item.formal and item.kind == "excel_workbook"}
    return tuple(sorted({validate_package_relative_path(item["filename"])
                         for item in artifacts if item["deliverable_id"] in selected}))


def protect_current(workspace,*,archive_previous=False,relative_paths=None):
    """Caller owns workspace mutation lock. Viewing/same-content saves are no-ops."""
    root=Path(workspace);formal=root/"outputs"/"current"
    if not formal.exists():return 0
    ensure_contained(root,formal,must_exist=True)
    protection=root/".ldos"/"report_protection"
    protection.mkdir(exist_ok=True)
    ensure_contained(root,protection,must_exist=True)
    count=0
    if relative_paths is None:
        paths = sorted(formal.glob("*.xlsx"))
    else:
        from .packages import validate_package_relative_path
        paths = sorted({formal / validate_package_relative_path(name) for name in relative_paths})
    for path in paths:
        if path.name.startswith("~$"):continue
        relative = path.relative_to(formal).as_posix()
        ensure_regular_file(root,path,must_exist=True)
        data,semantic=read_complete(path);digest=hashlib.sha256(data).hexdigest()
        key=hashlib.sha256(relative.encode()).hexdigest()
        manifest=protection/(key+".json")
        prior=read_stable_json(manifest,root=root) if manifest.exists() else None
        if prior and prior["semantic_sha256"]==semantic:
            old=ensure_regular_file(root,protection/prior["snapshot"],must_exist=True)
            if hashlib.sha256(old.read_bytes()).hexdigest()!=prior["sha256"]:
                raise ValueError("受保护版本校验失败")
            old.chmod(stat.S_IREAD)
            continue
        if prior:
            old=ensure_regular_file(root,protection/prior["snapshot"],must_exist=True)
            old_data=old.read_bytes()
            if hashlib.sha256(old_data).hexdigest()!=prior["sha256"]:raise ValueError("受保护版本校验失败，保留当前报表并停止轮换")
            if archive_previous:
                stamp=datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%S")+"-"+uuid.uuid4().hex
                version=root/"state"/"manual_backups"/stamp
                ensure_contained(root,version)
                (version/"outputs").mkdir(parents=True)
                archived = version/"outputs"/relative
                archived.parent.mkdir(parents=True, exist_ok=True)
                archived.write_bytes(old_data)
                atomic_write_json(version/"version.json",{"reason":"manual_save","filename":relative,
                    "previous_sha256":prior["sha256"],"next_sha256":digest,"captured_at":datetime.now(timezone.utc).isoformat()},root=root)
                protect_backup_outputs(root, version)
                count+=1
        snapshot=key+"-"+digest+".xlsx"
        destination=protection/snapshot
        ensure_regular_file(root,destination,must_exist=False)
        if not destination.exists():
            temporary=protection/(".next-"+uuid.uuid4().hex)
            with temporary.open("xb") as stream:stream.write(data);stream.flush();os.fsync(stream.fileno())
            replace_file(temporary,destination)
        destination.chmod(stat.S_IREAD)
        atomic_write_json(manifest,{"filename":relative,"snapshot":snapshot,"sha256":digest,"semantic_sha256":semantic},root=root)
        # Only the current protected snapshot remains here; archived versions are separate.
        if prior and prior["snapshot"]!=snapshot:
            old=ensure_regular_file(root,protection/prior["snapshot"],must_exist=True)
            old.chmod(stat.S_IREAD | stat.S_IWRITE);old.unlink()
    return count
