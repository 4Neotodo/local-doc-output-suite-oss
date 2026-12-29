"""共享AI合同：小批联合、大批完整文件分组、按需视觉及一次位置纠正。"""
import json
from dataclasses import replace
from pathlib import Path
from time import monotonic
from concurrent.futures import ThreadPoolExecutor
from contextvars import copy_context
from local_doc_output.ai_structuring import AITextRequest, structure_business_input
from .sources import bind, SourceError


class Step:
    def __init__(self, descriptor, ids, core_ids, feedback='', context=''):
        self.descriptor=descriptor
        self.ids=ids
        self.core_ids=core_ids
        self.feedback=feedback
        self.context=context

    def build_ai_request(self, source_materials):
        parts=[Path(__file__).with_name('prompt.txt').read_text(encoding='utf-8'),self.context]
        images=[]
        for sid,material in zip(self.ids,source_materials):
            parts.append(f'\nSOURCE_ID {sid} ROLE {"attendance" if sid in self.core_ids else "auxiliary"}\n来源 {material.source_name}\n{material.content}')
            images.extend(material.images)
        if self.feedback:
            parts.append('来源核对未通过，请修正后返回本批完整对象：'+self.feedback)
        return AITextRequest('\n'.join(parts),tuple(images),reasoning_effort='high' if self.feedback else 'low')

    def parse_ai_response(self,response):
        content=response.content.strip()
        fence=chr(96)*3
        if content.startswith(fence):
            content=content.split('\n',1)[1].rsplit(fence,1)[0].strip()
        value=json.loads(content)
        if not isinstance(value,dict) or not isinstance(value.get('sources'),list):
            raise SourceError('缺少sources数组')
        for key in ('aliases','reasons','calendar','issues','visual_requests'):
            if not isinstance(value.get(key,[]),list): raise SourceError('来源集合结构无效')
            value.setdefault(key,[])
        return value


def recognize(descriptor, service, materials, core_ids, concurrency=1, visual_service=None):
    started=monotonic()
    materials=dict(materials)
    size=sum(len(m.content) for m in materials.values())
    groups=[]
    if size<=50000:
        groups=[list(materials)]
    else:
        groups=[[sid for sid in materials if sid in core_ids]]
        group=[];chars=0
        for sid,mat in materials.items():
            if sid in core_ids: continue
            if group and chars+len(mat.content)>18000:
                groups.append(group);group=[];chars=0
            group.append(sid);chars+=len(mat.content)
        if group: groups.append(group)
    events=[]
    def run(ids,context=''):
        begin=monotonic()
        result=structure_business_input(Step(descriptor,ids,core_ids,context=context),service,tuple(materials[s] for s in ids))
        return result,dict(stage='recognize',sources=ids,elapsed_ms=round((monotonic()-begin)*1000))
    first,event=run(groups[0]);payloads=[first];events.append(event)
    context='核心考勤统计月：'+','.join(s.get('month','') for s in first['sources'] if s.get('kind')=='attendance')
    if len(groups)>1:
        with ThreadPoolExecutor(max_workers=min(max(1,int(concurrency)),len(groups)-1)) as executor:
            futures=[executor.submit(copy_context().run,run,ids,context) for ids in groups[1:]]
            for future in futures:
                result,event=future.result();payloads.append(result);events.append(event)
    keys=('sources','aliases','reasons','calendar','issues','visual_requests')
    combined={key:sum((p.get(key,[]) for p in payloads),[]) for key in keys}
    requests=combined['visual_requests']
    image_review_ids=[]
    if requests:
        begin=monotonic();selected=[]
        for request in requests:
            sid=request['source_id']
            if sid not in materials: raise SourceError('视觉请求越出输入')
            mat=materials[sid]
            if not mat.content.startswith('WORKBOOK_SOURCE_BEGIN'):
                if not mat.images: raise SourceError('原材料没有可供复核的图像')
                # Images/PDF pages are already in the request. The workbook
                # renderer cannot materialize a pure image's empty text view.
                if sid not in image_review_ids: image_review_ids.append(sid)
                continue
            if visual_service is None: raise SourceError('关键工作簿视觉内容需要按需视觉服务')
            images=visual_service(mat.source_name,request['worksheet_names'])
            materials[sid]=replace(mat,images=mat.images+tuple(images))
            if sid not in selected: selected.append(sid)
        if selected:
            reviewed,event=run(selected,context)
            replacement={s['source_id'] for s in reviewed['sources']}
            combined['sources']=[s for s in combined['sources'] if s['source_id'] not in replacement]+reviewed['sources']
            for key in ('aliases','reasons','calendar','issues'):
                combined[key]=[x for x in combined[key] if x.get('ref',{}).get('source_id') not in replacement]+reviewed[key]
            if reviewed['visual_requests']: raise SourceError('一次视觉补读后关键资料仍不完整')
            events.append(dict(stage='scoped_visual_review',sources=selected,elapsed_ms=round((monotonic()-begin)*1000)))
    # Ambiguous source images get one scoped second look. The full original
    # image is supplied again; no transcription or guessed corrected date is
    # fed back as truth. Genuine ambiguity remains pending.
    pending_ids=list(dict.fromkeys(image_review_ids+[r.get('ref',{}).get('source_id') for r in combined['reasons']
        if r.get('uncertain') and materials.get(r.get('ref',{}).get('source_id')) is not None
        and materials[r['ref']['source_id']].images]))
    if pending_ids:
        begin=monotonic()
        feedback='本批原图已经随请求完整提供，无需再次申请工作簿视觉。请复核原表格列界、人员、原始打卡位置或实际事由时段。若为申请表，填单/提请日期与实际时段列是不同语义；实际时段只写一个日期时，不能将前一列填单日期拼成多日区间。看清勾选归属，类型跨行确实不清继续uncertain，不强制猜测。返回本批完整对象。'
        reviewed=structure_business_input(Step(descriptor,pending_ids,core_ids,feedback=feedback,context=context),
            service,tuple(materials[s] for s in pending_ids))
        replacement={s['source_id'] for s in reviewed['sources']}
        if replacement!=set(pending_ids): raise SourceError('局部图片复核来源覆盖不完整')
        combined['sources']=[s for s in combined['sources'] if s['source_id'] not in replacement]+reviewed['sources']
        for key in ('aliases','reasons','calendar','issues'):
            combined[key]=[x for x in combined[key] if x.get('ref',{}).get('source_id') not in replacement]+reviewed[key]
        events.append(dict(stage='uncertain_image_review',sources=pending_ids,elapsed_ms=round((monotonic()-begin)*1000)))
    try:
        data=bind(combined,materials,core_ids)
    except SourceError as error:
        begin=monotonic()
        combined=structure_business_input(Step(descriptor,list(materials),core_ids,feedback=str(error)),service,tuple(materials.values()))
        data=bind(combined,materials,core_ids)
        events.append(dict(stage='source_binding_review',elapsed_ms=round((monotonic()-begin)*1000)))
    return data,dict(mode='joint' if len(groups)==1 else 'whole_file_groups',input_chars=size,
                     groups=len(groups),stages=events,elapsed_ms=round((monotonic()-started)*1000))
