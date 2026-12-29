"""Process-local polling works with Excel/WPS in-place and rename-based saves."""
from __future__ import annotations
from pathlib import Path
from threading import RLock,Thread,Event
import atexit
from local_doc_output.phase_b.workspaces import workspace_mutation_lock,WorkspaceLayout,ensure_contained
from local_doc_output.phase_b.report_versions import protect_current, protect_backup_outputs

class ReportBackupMonitor:
    def __init__(self,interval=2.0):
        self.interval=interval;self.lock=RLock();self.workspaces={};self.observed={};self.processed={};self.errors={};self.stopped=Event();self.thread=None;self.history_protected=set()
    def register(self,workspace):
        path=Path(workspace).resolve()
        with self.lock:self.workspaces[str(path)]=path
    def register_home(self,data_home):
        # Protected workbooks remain monitored when a different package is active.
        base=Path(data_home)/"workspaces"
        if not base.is_dir():return
        for pattern in ("*/.ldos/report_protection", "*/state/backups", "*/state/manual_backups"):
            for protection in base.glob(pattern):
                ensure_contained(base,protection,must_exist=True)
                self.register(protection.parent.parent)
    def poll(self):
        with self.lock:workspaces=list(self.workspaces.values())
        for root in workspaces:
            try:
                if str(root) not in self.history_protected:
                    with workspace_mutation_lock(WorkspaceLayout.at(root)):
                        protect_backup_outputs(root)
                    self.history_protected.add(str(root))
                    with self.lock:self.errors.pop(str(root),None)
                files=sorted((root/"outputs"/"current").glob("*.xlsx"))
                signature=tuple((p.name,p.stat().st_size,p.stat().st_mtime_ns) for p in files if not p.name.startswith("~$"))
                previous=self.observed.get(str(root));self.observed[str(root)]=signature
                if not (root/".ldos"/"report_protection").exists():continue
                if previous!=signature or (self.processed.get(str(root))==signature and str(root) not in self.errors):continue
                with workspace_mutation_lock(WorkspaceLayout.at(root)):
                    protect_current(root,archive_previous=True)
                self.processed[str(root)]=signature
                with self.lock:self.errors.pop(str(root),None)
            except Exception as error:
                # Retry complete saves; never rotate a corrupt or half-written snapshot.
                if getattr(error,"code","") in {"WORKSPACE_MUTATION_BUSY","WORKSPACE_BUSY"}:continue
                with self.lock:self.errors[str(root)]="报表自动备份尚未完成，请保持应用运行并确认文件已保存完成。"
    def start(self):
        with self.lock:
            if self.thread is not None:return
            def loop():
                while not self.stopped.wait(self.interval):self.poll()
            self.thread=Thread(target=loop,name="ldos-report-backups",daemon=True);self.thread.start()
            atexit.register(self.stopped.set)
    def status(self,workspace):
        with self.lock:return self.errors.get(str(Path(workspace).resolve()))

_MONITOR=ReportBackupMonitor()
def monitor_view(view):
    capabilities=getattr(view.active_manifest,"provided_business_capabilities",())
    if "outputs.manual-save-backup.v1" not in capabilities or view.workspace_path is None:return None
    _MONITOR.register(view.workspace_path);_MONITOR.start()
    return _MONITOR.status(view.workspace_path)


def monitor_home(data_home):
    _MONITOR.register_home(data_home)
    _MONITOR.start()
    with _MONITOR.lock:
        return next(iter(_MONITOR.errors.values()),None)
