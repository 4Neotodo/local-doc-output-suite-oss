"""工作页提示：同一原因合成一条，写明是谁、哪天、哪份材料和怎么办；逐日明细只在《考勤分析》里。"""
import re
from datetime import date, datetime
from openpyxl.utils import range_boundaries
from local_doc_output.phase_b.user_notices import notice, source_location

ROLE_NAMES={'am_in':'上午上班','am_out':'上午下班','pm_in':'下午上班','pm_out':'下午下班','overtime_in':'加班签到','overtime_out':'加班签退'}


def _day(value):
    value=date.fromisoformat(value) if isinstance(value,str) else value
    return f'{value.month} 月 {value.day} 日'


def _source(ref):
    return source_location(file=ref.get('file',''),sheet=ref.get('sheet'),cell_range=ref.get('cell_range'),
                           page=ref.get('page'),region=ref.get('region'))


def _place(ref):
    text=f"《{ref.get('file','')}》"
    try:
        _,top,_,bottom=range_boundaries(ref['cell_range'])
        rows=str(top) if top==bottom else f'{top}–{bottom}'
        return text+f"“{ref['sheet']}”表第 {rows} 行"
    except (KeyError,TypeError,ValueError):
        return text


def _people(rows):
    """张三 3 天（9 月 1 日、2 日、5 日）；同一个人连着列。"""
    days={}
    for row in rows:days.setdefault((row['employee']['key'],row['employee']['name']),[]).append(row['date'])
    return '；'.join(f"{name} {len(found)} 天（{found[0].month} 月 "+'、'.join(f'{d.day} 日' for d in found)+'）'
                    for (_,name),found in days.items())


def _days(rows):
    found={}
    for row in rows:found.setdefault(row['employee']['key'],[row['employee']['name'],0])[1]+=1
    return list(found.values())


def _count(rows):
    return f"{len({r['employee']['key'] for r in rows})} 人共 {len(rows)} 天"


# 识别约定里的字段名，出现在说明文字里时换成通俗说法
WORDS=(('cell_roles=unknown','待核'),('uncertain=true','待核'),('start/end=null','起止时间留空'),('start/end','起止时间'),
       ('request_date','申请日期'),('uncertain','待核'),('unknown','待核'),('null','空'))


def _cell_positions(text):
    """只展开全角括号中的位置列表、表名后的地址和同句续列的位置。"""
    cell = r'([A-Z]{1,3})([1-9][0-9]{0,6})'
    address = rf'{cell}(?::{cell})?(?![A-Za-z0-9_:-]|\.[A-Za-z0-9]|\s*纸)'
    positions = rf'（\s*{address}(?:\s*[、，,；;]\s*{address})*\s*）'
    seen = False

    def label(match):
        col, row, end_col, end_row = match.groups()
        rows = f'{row}–{end_row}' if end_row and row != end_row else row
        cols = f'{col}–{end_col}' if end_col and col != end_col else col
        return f'第 {rows} 行 {cols} 列'

    def replace(match):
        nonlocal seen
        if match['stop']:
            seen = False
        elif not match['more'] or seen:
            seen = True
            return re.sub(address, label, match[0])
        return match[0]

    # A1“1。说明”、A2“2。说明”：格子原文中的句号不结束外层列举。
    pattern = rf'{positions}|(?:表|单元格|(?P<more>[、，,；;]))[ \t]*{address}|(?P<stop>[。！？!?](?![^“”\n]*”)|\n)'
    return re.sub(pattern, replace, text)


def _plain(text):
    for word,plain in WORDS:text=text.replace(word,plain)
    return _cell_positions(text.rstrip('。；'))


def _about_other_batch(issue,attendance_files):
    """辅助材料与打卡表分批识别，那一批看不到打卡表；它说“没有打卡表”之类的话不成立，不给用户看。"""
    return (issue.get('ref',{}).get('file') not in attendance_files
            and re.search('考勤(打卡|工作簿|报表|表)|打卡(表|位置)|核心考勤',issue['message']) is not None)


def _overlap(ref,others):
    """只按重叠的格子去重；图片同一页可能同时有时段和类型两种疑点。"""
    try:box=range_boundaries(ref['cell_range'])
    except (KeyError,TypeError,ValueError):return False
    for other in others:
        if (ref.get('file'),ref.get('sheet'))!=(other.get('file'),other.get('sheet')):continue
        try:a=range_boundaries(other['cell_range'])
        except (KeyError,TypeError,ValueError):continue
        if box[0]<=a[2] and a[0]<=box[2] and box[1]<=a[3] and a[1]<=box[3]:return True
    return False


def build(data,rows,issues,*,has_reasons,unreadable=()):
    output=f"考勤分析{data['month']}.xlsx"
    table=source_location(file=output,sheet='考勤分析')
    items=[]
    def add(key,title,message,effect,action,sources=(),category='supplement'):
        unique=[]
        for item in sources:
            if item not in unique:unique.append(item)
        items.append(notice(level='general',category=category,kind='attendance_'+key,field='attendance',title=title,
                            message=message,effect=effect,action=action,sources=unique or [table],group_key='attendance_'+key))

    clash=[r for r in rows if r.get('leave_conflict')]
    unexplained=[r for r in rows if r['decision']=='不可解释' and not r.get('leave_conflict')]
    if unexplained:
        add('unexplained','打卡异常没有找到原因',
            f"有 {_count(unexplained)}打卡异常{'，放进来的材料里没有请假或出差能解释' if has_reasons else ''}。"
            +'、'.join(f'{name} {count} 天' for name,count in _days(unexplained))+'。',
            '这些天的‘考勤判定’写的是“不可解释”，只表示材料不够，不代表旷工。',
            f"请在《{output}》里筛选‘考勤判定’为“不可解释”的行逐一确认，直接在‘考勤判定’‘补充’两列填写；如果漏放了请假或出差单，放进来重新生成。")
    if clash:
        add('leave_clash','请假或调休时段里有打卡',
            f"有 {_count(clash)}在请假或调休时段里仍有打卡。{_people(clash)}。",
            '这些天的‘考勤判定’写的是“不可解释”。',
            f"请核实是否改了请假或调休，再在《{output}》的‘考勤判定’‘补充’两列填写。",
            [_source(p['ref']) for r in clash for p in r['punches']])

    moved=[];unclear=[];duplicate=[];partial=[]
    for row in rows:
        who=f"{row['employee']['name']} {_day(row['date'])}"
        if '重复来源打卡冲突，两份都保留，待核' in row['notes'].split('；'):
            duplicate.append((row,who));continue
        for p in row['punches']:
            column=ROLE_NAMES.get(p.get('original_role'),'打卡')
            if not p.get('time'):unclear.append((p,f"{who}{column}一栏写的是“{p['raw']}”"))
            elif p['role']!=p.get('original_role',p['role']):moved.append((p,f"{who}{column}一栏写的是 {p['time'][:5]}"))
            elif p.get('uncertain'):unclear.append((p,f"{who}{column}一栏的 {p['raw']}"))
    if moved:
        add('moved','打卡时间像是填错了列',f'有 {len(moved)} 处打卡时间像是填错了列。'+'；'.join(text for _,text in moved)+'。',
            '《打卡明细》按原来的位置保留，这几天的工时和判定留空。',
            f"请核对打卡表。确实填错的，改好打卡表重新生成，或直接在《{output}》里填。",[_source(p['ref']) for p,_ in moved],'recognition')
    if unclear:
        add('unclear','打卡内容看不清',f'有 {len(unclear)} 处打卡认不准是几点。'+'；'.join(text for _,text in unclear)+'。',
            '《打卡明细》照原样保留，这几天的工时和判定留空。',f"请核对打卡表，再在《{output}》里填写。",
            [_source(p['ref']) for p,_ in unclear],'recognition')
    if duplicate:
        add('duplicate','两份打卡表的内容不一样',
            f"有 {_count([r for r,_ in duplicate])}在不同的打卡表里记录不一样。{_people([r for r,_ in duplicate])}。",
            '两边的打卡都保留在《打卡明细》里，这几天的工时和判定留空。','请确认以哪份打卡表为准，只放那一份重新生成。',
            [_source(p['ref']) for r,_ in duplicate for p in r['punches']],'recognition')

    partial=[r for r in rows if r.get('incomplete')]
    if partial:
        snaps=sorted({datetime.fromisoformat(r['employee']['snapshot']) for r in partial})
        when='、'.join(f'{_day(s.date())} {s:%H:%M}' for s in snaps)
        days=sorted({r['date'] for r in partial})
        span=_day(days[0])+(f'至 {_day(days[-1])}' if len(days)>1 else '')
        add('incomplete','有几天的打卡还没导出完整',
            f"打卡表是 {when} 导出的，{span}的打卡还不完整，涉及 {len({r['employee']['key'] for r in partial})} 人。",
            '这几天的工时和判定留空。','请等当天下班后重新导出打卡表，再生成一次。')

    pending=[r for r in data.get('reasons',[]) if r.get('uncertain')]
    if pending:
        lines=[]
        for r in pending:
            missing=[label for key,label in (('start','开始时间'),('end','结束时间')) if not r.get(key)]
            if r.get('kind')=='待核':missing.append('类型')
            why='没有写清'+'、'.join(missing) if missing else '有内容看不清'
            raw=f"（写的是“{r['raw_interval']}”）" if r.get('raw_interval') else ''
            lines.append(f"{_place(r.get('ref',{}))}里“{r['name']}”的{'' if r.get('kind')=='待核' else r.get('kind','')}记录{why}{raw}")
        waiting=[r for r in rows if r.get('reason_pending') and r['decision'] is None and r['anomalies']]
        add('reason_pending','请假或出差材料不完整','；'.join(lines)+'。',
            '这几条没有用来解释打卡异常'+(f'，相关的 {len(waiting)} 天判定留空。' if waiting else '。'),
            '请补一份写明姓名、类型、开始和结束时间的请假或出差单，再重新生成。',
            [_source(r.get('ref',{})) for r in pending],'recognition')
    unmatched=[i for i in issues if i.get('person')]
    if unmatched:
        add('person','材料里的人对不上打卡表',
            '、'.join(dict.fromkeys(f"“{i['person']}”（{_place(i['ref'])}）" for i in unmatched))+'在打卡表里找不到，或对应不止一个人。',
            '这些人的请假、出差没有用来解释打卡异常。','请把这些名字和打卡表里的姓名写进英文名对照，再重新生成。',
            [_source(i['ref']) for i in unmatched],'identity')
    same=[e for e in data['employees'] if e.get('identity_uncertain')]
    if same:
        add('same_name','有同名的人分不清',
            f"打卡表里{'、'.join(dict.fromkeys('“'+e['name']+'”' for e in same))}有同名的记录，没有工号可以区分。",
            '记录已分开保留，工时和判定留空。','请在打卡表里补上工号，再重新生成。',[_source(e['ref']) for e in same],'identity')
    for file in unreadable:
        add('unreadable:'+file,'有材料打不开',f'《{file}》读不出内容，没有采用。','里面的请假、出差没有用来解释打卡异常。',
            '请先重新生成一次；还是读不出的，确认文件能正常打开，或换成清楚的图片、PDF 再放进来。',[source_location(file=file)],'recognition')
    calendar=[i for i in issues if i.get('calendar')]
    unknown=[r for r in rows if r['working'] is None]
    if calendar or unknown:
        text=calendar[0]['message'] if calendar else '；'.join(dict.fromkeys(r['holiday'] for r in unknown))
        add('calendar','放假和补班安排没有核实',f"{text}。涉及 {_count(unknown)}。" if unknown else text+'。',
            '涉及的日子判定留空。','请联网后重新生成，或在“公司特殊安排”里放一份写明上班和休息日期的说明。',category='recognition')
    if not has_reasons and any(r['anomalies'] for r in rows):
        add('no_reasons','没有放请假、出差材料','没有放请假、出差材料，没法判断异常打卡是不是因为请假或出差。',
            '有异常的日子都按没有依据处理。',f"有请假、调休或出差的，把单子放进来重新生成；没有的，请在《{output}》里逐行确认。",category='identity')
    covered=[p['ref'] for p,_ in moved+unclear]+[r.get('ref',{}) for r in pending]
    attendance_files={e['ref'].get('file') for e in data['employees'] if e.get('ref')}
    others=[i for i in issues if not i.get('person') and not i.get('calendar') and not _overlap(i.get('ref',{}),covered)
            and not _about_other_batch(i,attendance_files)]
    if others:
        add('other','材料里还有要核对的地方','；'.join(dict.fromkeys(_plain(i['message']) for i in others))+'。',
            '能确认的内容已照常处理。','请对照来源核对；需要改的，改好材料重新生成。',[_source(i.get('ref',{})) for i in others],'recognition')
    return items
