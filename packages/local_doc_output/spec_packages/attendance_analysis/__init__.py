"""考勤分析独立规格包；通过既有 Phase B 应用安装和执行。"""
import hashlib
from time import monotonic
from local_doc_output.phase_b.runtime import CandidateArtifact, PackageExecutionResult
from local_doc_output.phase_b.user_notices import report
from .sources import material, SourceError
from .recognition import recognize
from .business import analyze
from .calendar_search import resolve_calendar
from .workbooks import write_outputs
from .notices import build


class AttendancePackage:
    def __init__(self,descriptor):
        self.descriptor=descriptor

    def required_material_content(self,*,material_snapshots,state_bytes,workspace):
        seen=set();selected=[]
        for s in material_snapshots:
            # Role is part of the identity; a file assigned to both roles is not
            # silently reclassified because it appeared first.
            identity=(s.material_id,s.sha256)
            if identity not in seen and s.content_view.error_code is None:
                selected.append((s.material_id,s.source_name));seen.add(identity)
        return frozenset(selected)

    def describe_failure(self,error):
        current=error
        for _ in range(8):
            if isinstance(current,SourceError):
                return '考勤来源核对未完成：'+str(current)+'。未生成可保存结果，旧输出和原件未改动。请核对所列来源位置和材料完整性。'
            current=getattr(current,'__cause__',None)
            if current is None:break
        return '本次生成未完成。请到技术维护页下载处理记录，交给维护人员排查。已保存的文件和原件均保留。'

    def execute(self,context):
        started=monotonic();selected=[];seen=set();isolated=[]
        for snapshot in context.material_snapshots:
            identity=(snapshot.material_id,snapshot.sha256)
            if identity in seen:continue
            seen.add(identity)
            if snapshot.content_view.error_code:
                if snapshot.material_id=='attendance':
                    raise SourceError('核心考勤整体不可读')
                isolated.append(snapshot.source_name)
            else:selected.append(snapshot)
        materials={};core_ids=set()
        for index,snapshot in enumerate(selected,1):
            sid=f's{index}';materials[sid]=material(snapshot)
            if snapshot.material_id=='attendance':core_ids.add(sid)
        if not core_ids:raise SourceError('缺少核心考勤输入')
        service=context.services.services.get('ai.text.generate')
        if service is None:raise SourceError('应用未提供智能服务')
        data,workflow=recognize(self.descriptor,service,materials,core_ids,
            context.services.services.get('run.model_concurrency',1),
            context.services.services.get('workbook.visuals.on-demand'))
        calendar_data,calendar_info=resolve_calendar(data['month'],context.workspace,context.services.services)
        if calendar_info.get('message'):
            data['issues'].append(dict(message=calendar_info['message'],calendar=True,ref={}))
        workflow['calendar']=calendar_info
        stage=monotonic();rows,issues=analyze(data,calendar_data);business_ms=round((monotonic()-stage)*1000)
        stage=monotonic();detail,analysis=write_outputs(data,rows,context.candidate_directory);output_ms=round((monotonic()-stage)*1000)
        for s in selected:
            if hashlib.sha256(s.snapshot_path.read_bytes()).hexdigest()!=s.sha256:raise SourceError('本次使用的考勤材料在读取后发生了变动')
        notices=build(data,rows,issues,has_reasons=any(s.material_id=='reasons' for s in context.material_snapshots),unreadable=isolated)
        summary=f"{data['month']}：{len(data['employees'])}名员工、{len(rows)}条每日考勤记录，已生成两份可编辑的文件。"
        workflow.update(business_ms=business_ms,output_ms=output_ms,total_ms=round((monotonic()-started)*1000))
        return PackageExecutionResult((CandidateArtifact('punch_detail',detail),CandidateArtifact('attendance_analysis',analysis)),None,summary,
            '请核对待复核事项和两份工作簿。确认保存时，会先备份已有文件（含人工修改），再一起保存两份新文件。放弃本次结果则原文件不变。如果生成后又修改过已保存的文件，请重新生成。',
            dict(month=data['month'],employees=len(data['employees']),person_days=len(rows),
                 source_mapping=data,workflow=workflow,user_notices=report(notices,overview=summary)))


def create_spec_package(descriptor):
    return AttendancePackage(descriptor)
