"""将 AI 选择的来源位置绑定到不可变原始值；不按样例坐标解析业务。"""
from datetime import date, datetime, time
from decimal import Decimal
import calendar
import hashlib
import json
import re
from openpyxl.utils.cell import column_index_from_string, get_column_letter, range_boundaries
from local_doc_output.source_materials import AITextMaterial, AIImageMaterial, workbook_cell_facts, workbook_worksheet_names


class SourceError(ValueError):
    pass


def material(snapshot):
    sections, images = [], []
    for part in snapshot.content_view.parts:
        if part.text is not None:
            sections.append(part.text)
        if part.binary is not None:
            if hashlib.sha256(part.binary).hexdigest() != part.binary_sha256:
                raise SourceError('供识别的图片内容与本次选用的图片不一致')
            images.append(AIImageMaterial(snapshot.source_name, snapshot.sha256, part.media_type,
                                          part.binary, part.worksheet_name, part.page_number or part.index + 1))
    if not sections and not images:
        raise SourceError('材料内容不可读')
    return AITextMaterial(snapshot.source_name, '\n\n'.join(sections) or '以下附件为原始图像，请直接理解图像。', tuple(images))


def value(facts, sheet, coordinate):
    cell = facts.get((sheet, coordinate))
    if cell is None or cell.value_text is None:
        return ''
    text=cell.value_text.strip()
    if text.startswith(chr(34)):
        parsed=json.loads(text)
        return str(parsed).strip()
    return text


def clock_values(text, value_type='STRING'):
    """Only formats, never headers or source coordinates, are recognized here."""
    if not text:
        return []
    if value_type in {'INTEGER', 'NUMBER', 'DECIMAL', 'NUMERIC', 'FORMULA_NUMERIC', 'FORMULA_NUMBER'}:
        number = Decimal(text)
        if 0 <= number < 1:
            total = int((number * 86400).quantize(Decimal('1')))
            if total < 86400:
                return [time(total // 3600, total % 3600 // 60, total % 60).isoformat()]
    found = re.findall(r'(?<!\d)([01]?\d|2[0-3])[:：]([0-5]\d)(?:[:：]([0-5]\d))?(?!\d)', text)
    return [f'{int(h):02d}:{m}:{s or "00"}' for h, m, s in found]


def ref_for(source, sheet='', cell='', region=''):
    return {k:v for k,v in dict(file=source, sheet=sheet, cell_range=cell, region=region).items() if v}


def person_key(employee_id, mat, ref):
    if employee_id:
        return 'id:' + str(employee_id)
    # Without an ID, equal names do not prove that distinct source blocks are
    # one person. Exact repeated source blocks still share a stable identity.
    origin = [mat.content, [i.source_sha256 for i in mat.images], ref]
    return 'block:' + hashlib.sha256(json.dumps(origin, sort_keys=True).encode()).hexdigest()


def validate_ref(ref, materials):
    if not isinstance(ref, dict) or ref.get('source_id') not in materials:
        raise SourceError('识别结果缺少有效来源')
    mat = materials[ref['source_id']]
    if mat.content.startswith('WORKBOOK_SOURCE_BEGIN'):
        facts = workbook_cell_facts(mat, allow_empty=True)
        sheet = ref.get('sheet')
        cell_range = ref.get('cell_range') or ref.get('cell')
        if sheet not in workbook_worksheet_names(mat) or not cell_range:
            raise SourceError('工作簿事实缺少真实工作表/位置')
        try:
            lo, row1, hi, row2 = range_boundaries(cell_range)
        except (TypeError, ValueError) as error:
            raise SourceError('来源区域无效') from error
        if not all((lo, row1, hi, row2)) or not any(sh == sheet and lo <= column_index_from_string(re.sub(r'\d', '', c)) <= hi and row1 <= int(re.sub(r'\D', '', c)) <= row2 for sh,c in facts):
            raise SourceError('来源区域没有原始事实')
    elif not (ref.get('region') or ref.get('page')):
        raise SourceError('图片/PDF事实缺少页或区域')
    return {k:v for k,v in ref.items() if k != 'source_id'} | {'file': mat.source_name}


def bind(payload, materials, core_ids):
    result = dict(month=None, employees=[], aliases=[], reasons=[], calendar=[], issues=[])
    sources = payload.get('sources')
    if not isinstance(sources, list) or {s.get('source_id') for s in sources} != set(materials) or len(sources) != len(materials):
        raise SourceError('材料覆盖不完整或重复')
    seen = {}
    for source in sorted(sources,key=lambda item:list(materials).index(item['source_id'])):
        sid = source['source_id']; mat = materials[sid]
        if sid not in core_ids:
            continue
        if source.get('kind') != 'attendance':
            raise SourceError('核心考勤未被完整识别')
        month = source.get('month', '')
        if not re.fullmatch(r'\d{4}-(0[1-9]|1[0-2])', month):
            raise SourceError('统计月份无法确定')
        if result['month'] not in (None, month):
            raise SourceError('不同月份考勤不能合并')
        result['month'] = month
        year, mon = map(int, month.split('-')); last = calendar.monthrange(year, mon)[1]
        snapshot = source.get('snapshot')
        if snapshot: datetime.fromisoformat(snapshot)
        if mat.content.startswith('WORKBOOK_SOURCE_BEGIN'):
            facts = workbook_cell_facts(mat, allow_empty=True)
            names = workbook_worksheet_names(mat)
            sheets = source.get('sheets', [])
            if len(sheets) != len(names) or {s.get('sheet') for s in sheets} != set(names):
                raise SourceError('工作表覆盖不完整')
            period_ref=dict(source.get('period_ref') or {}, source_id=sid)
            validate_ref(period_ref, materials)
            lo,a,hi,b=range_boundaries(period_ref.get('cell_range') or period_ref.get('cell'))
            period_text=' '.join(value(facts,period_ref['sheet'],c) for sh,c in facts if sh==period_ref['sheet'] and _inside(column_index_from_string(re.sub(r'\d','',c)),int(re.sub(r'\D','',c)),period_ref.get('cell_range') or period_ref.get('cell')))
            source_months={f'{int(y):04d}-{int(m):02d}' for y,m in re.findall(r'(\d{4})[-/年.](\d{1,2})(?:[-/月.]|$)',period_text)}
            if source_months!={month}: raise SourceError('统计月份与原区间不一致或跨月')
            verified_metadata_cells=set()
            if snapshot:
                snapshot_refs=source.get('snapshot_refs',[])
                if not isinstance(snapshot_refs,list): raise SourceError('制表时间来源必须为单元格列表')
                snapshot_refs=list(snapshot_refs)
                if source.get('snapshot_ref'): snapshot_refs.append(source['snapshot_ref'])
                if not snapshot_refs: raise SourceError('制表时间缺少原始位置')
                expected=[int(x) for x in re.findall(r'\d+',snapshot)[:6]]
                for ref in snapshot_refs:
                    if not isinstance(ref,dict): raise SourceError('制表时间来源无效')
                    snapshot_ref=dict(ref,source_id=sid)
                    validate_ref(snapshot_ref,materials)
                    lo,r1,hi,r2=range_boundaries(snapshot_ref.get('cell') or snapshot_ref.get('cell_range'))
                    if lo!=hi or r1!=r2: raise SourceError('制表时间必须定位到单个原始单元格')
                    coordinate=f'{get_column_letter(lo)}{r1}'
                    raw=value(facts,snapshot_ref['sheet'],coordinate)
                    actual=[int(x) for x in re.findall(r'\d+',raw)]
                    if not any(actual[i:i+6]==expected for i in range(max(0,len(actual)-5))):
                        raise SourceError(f'制表时间与原始快照位置不一致：{mat.source_name} / {snapshot_ref["sheet"]}!{coordinate}')
                    # Only explicitly identified and verified cells are metadata.
                    # Equal values elsewhere, with any label or timezone, do not
                    # authorize omitting a source fact from the punch mapping.
                    verified_metadata_cells.add((snapshot_ref['sheet'],coordinate))
            for sheet in sorted(sheets,key=lambda item:names.index(item['sheet'])):
                sh = sheet['sheet']
                if sheet.get('kind') != 'attendance':
                    if not sheet.get('reason'): raise SourceError('排除工作表需要依据')
                    continue
                blocks = sheet.get('blocks', [])
                if not blocks: raise SourceError('人员页未包含人员区块')
                mapped_cells = set()
                for block in sorted(blocks,key=lambda item:(int(re.sub(r'\D','',item['name_cell'])),column_index_from_string(re.sub(r'\d','',item['name_cell'])))):
                    name_cell = block.get('name_cell');rawname = value(facts, sh, name_cell)
                    name = str(block.get('name') or '').strip()
                    if not rawname:
                        if name: raise SourceError('空白人员块不得生成姓名')
                        continue
                    if not name or name not in rawname: raise SourceError('人员姓名与来源不一致')
                    empid = value(facts, sh, block.get('id_cell'))
                    idfact=facts.get((sh,block.get('id_cell')))
                    if idfact and idfact.value_type in {'INTEGER','NUMBER','DECIMAL'} and Decimal(empid)==Decimal(empid).to_integral_value():
                        empid=str(int(Decimal(empid)))
                    dept = str(block.get('department') or '').strip()
                    if dept and dept not in value(facts, sh, block.get('department_cell')):
                        raise SourceError('部门与来源不一致')
                    key = person_key(empid, mat, ref_for(mat.source_name,sh,name_cell))
                    emp = dict(key=key,name=name,department=dept,employee_id=empid,snapshot=snapshot,
                               ref=ref_for(mat.source_name,sh,name_cell),days={},uncertainty={})
                    columns = block.get('punch_columns', [])
                    if not columns: raise SourceError('人员区块没有打卡位置映射')
                    date_col = block['date_column'];days_seen = set()
                    for begin, end in block['row_ranges']:
                        if not (type(begin) is int and type(end) is int and 0 < begin <= end <= 1048576):
                            raise SourceError('日期行范围无效')
                        for row in range(begin, end + 1):
                            rawday = value(facts, sh, f'{date_col}{row}')
                            if not rawday: continue
                            matches = re.match(r'^\s*(\d{1,2})(?:\D|$)', rawday)
                            if re.match(r'^\d{4}[-/]', rawday):
                                parsed=date.fromisoformat(rawday[:10].replace('/', '-'))
                                if parsed.strftime('%Y-%m')!=month: raise SourceError('日期行不属于统计月')
                                daynum=parsed.day
                            elif matches: daynum = int(matches[1])
                            else: raise SourceError('日期原值不可解释')
                            if not 1 <= daynum <= last or daynum in days_seen: raise SourceError('日期行重复或超出统计月')
                            days_seen.add(daynum);day = date(year, mon, daynum).isoformat();punches = []
                            for col in columns:
                                coordinate = f"{col['column']}{row}";raw = value(facts, sh, coordinate)
                                mapped_cells.add(coordinate)
                                if not raw: continue
                                fact = facts[(sh, coordinate)];clocks = clock_values(raw, fact.value_type)
                                role = block.get('cell_roles', {}).get(coordinate, col['role'])
                                if role not in {'am_in','am_out','pm_in','pm_out','overtime_in','overtime_out','unknown'}:
                                    raise SourceError('打卡角色无效')
                                if role != col['role']:
                                    # A model's per-cell reinterpretation is not
                                    # independent evidence of arrival/departure.
                                    role = 'unknown'
                                    emp['uncertainty'].setdefault(day,[]).append('打卡时间像是填错了列，已按原位置保留，待核对打卡表')
                                if not clocks:
                                    punches.append(dict(time=None,raw=raw,role=role,original_role=col['role'],uncertain=True,ref=ref_for(mat.source_name,sh,coordinate)))
                                    emp['uncertainty'].setdefault(day,[]).append('打卡内容看不清，已照原样保留，待核')
                                for clock in clocks:
                                    punches.append(dict(time=clock,raw=raw,role=role,original_role=col['role'],
                                                        uncertain=role == 'unknown',ref=ref_for(mat.source_name,sh,coordinate)))
                            emp['days'][day] = punches
                    if days_seen != set(range(1, last + 1)):
                        raise SourceError('人员日期范围不完整，不能把缺页当作无卡')
                    _merge_employee(result,seen,emp)
                exemptions = sheet.get('excluded_ranges', [])
                for (s,c),fact in facts.items():
                    if s != sh or c in mapped_cells or not clock_values(fact.value_text or '',fact.value_type): continue
                    if (s,c) in verified_metadata_cells: continue
                    row = int(re.sub(r'\D','',c)); col = column_index_from_string(re.sub(r'\d','',c))
                    if not any(_inside(col,row,x['range']) and x.get('reason') for x in exemptions):
                        raise SourceError(f'人员页存在未覆盖的时间事实：{mat.source_name} / {sh}!{c}')
        else:
            if not source.get('coverage_complete'): raise SourceError('图片/PDF人员页覆盖未确认')
            for item in source.get('employees', []):
                name = item.get('name')
                if not name: raise SourceError('图片人员身份缺失')
                emp = dict(key=person_key(item.get('employee_id'),mat,item['ref']),
                           name=name,employee_id=item.get('employee_id',''),department=item.get('department',''),
                           snapshot=snapshot,ref=validate_ref(dict(item['ref'],source_id=sid),materials),days={},uncertainty={})
                for record in item['days']:
                    day=date.fromisoformat(record['date'])
                    if day.strftime('%Y-%m') != month or day.isoformat() in emp['days']: raise SourceError('图片日期不一致或重复')
                    punches=[]
                    for original in record['punches']:
                        p=dict(original);clocks=clock_values(p['raw'])
                        if len(clocks)!=1: p.update(time=None,uncertain=True)
                        else: p['time']=clocks[0]
                        p['ref']=validate_ref(dict(p['ref'],source_id=sid),materials)
                        p.setdefault('original_role',p['role']);punches.append(p)
                    emp['days'][day.isoformat()]=punches
                if len(emp['days'])!=last: raise SourceError('图片人员日期覆盖不完整')
                _merge_employee(result,seen,emp)
    if not result['employees']: raise SourceError('未取得完整人员范围')
    for category in ('aliases','reasons','calendar','issues'):
        for item in payload.get(category, []):
            item = dict(item,ref=validate_ref(item.get('ref'),materials))
            if category == 'aliases' and not all(isinstance(item.get(k),str) and item[k].strip() for k in ('name','alias')):
                raise SourceError('别名字段不完整')
            if category == 'reasons':
                if not isinstance(item.get('name'),str) or not item['name'].strip(): raise SourceError('事由缺少人员')
                if item.get('kind') not in {'出差','请假','事假','病假','调休','待核'}:
                    item['kind']='待核';item['uncertain']=True
                if not item.get('start') or not item.get('end'): item['uncertain']=True
                else:
                    try:
                        a,b=datetime.fromisoformat(item['start']),datetime.fromisoformat(item['end'])
                        if a>b: raise ValueError()
                    except ValueError:
                        item['start']=item['end']=None;item['uncertain']=True
                item.setdefault('uncertain',False)
            result[category].append(item)
    return result


def _inside(col,row,cell_range):
    lo,a,hi,b=range_boundaries(cell_range)
    return lo <= col <= hi and a <= row <= b


def _merge_employee(result,seen,emp):
    key=emp['key']
    if key not in seen:
        for current in result['employees']:
            if ((current['name'],current['department']) == (emp['name'],emp['department'])
                    and not (current.get('employee_id') and emp.get('employee_id'))):
                for person in (current,emp):
                    person['identity_uncertain']=True
                    for day in person['days']:
                        notes=person['uncertainty'].setdefault(day,[])
                        message='同名人员缺少可用于区分的信息，已分别保留原始考勤记录，请核对各自对应的员工'
                        if message not in notes: notes.append(message)
        seen[key]=emp;result['employees'].append(emp);return
    current=seen[key]
    if (current['name'],current['department']) != (emp['name'],emp['department']):
        raise SourceError('相同员工号的人员身份冲突')
    if current.get('snapshot') and emp.get('snapshot'): current['snapshot']=min(current['snapshot'],emp['snapshot'])
    for day, punches in emp['days'].items():
        existing=current['days'].setdefault(day,[])
        before={(p['time'],p['role'],p['original_role'],p['raw']) for p in existing}
        incoming={(p['time'],p['role'],p['original_role'],p['raw']) for p in punches}
        if before != incoming:
            current['uncertainty'].setdefault(day,[]).append('重复来源打卡冲突，两份都保留，待核')
            for p in existing: p['uncertain']=True
            for p in punches: p['uncertain']=True
        for p in punches:
            signature=(p['time'],p['role'],p['original_role'],p['raw'])
            if signature not in before:
                existing.append(p);before.add(signature)
