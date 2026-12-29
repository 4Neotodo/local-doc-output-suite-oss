"""两份可编辑工作簿：原打卡位置与人员日分析，均不保护单元格。"""
from collections import defaultdict
from datetime import time
from math import ceil
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break

NAVY='23465B'; PALE='EAF1F5'; RED='B3261E'; LINE='B9C8D0'
THIN=Side(style='thin',color=LINE)
HEADERS=['序号','人员','日期','工作时长','打卡异常','规则判定','上午上班','下午下班','请假/出差/调休','时间段','考勤判定','补充']
ROLE_NAMES={'am_in':'上午上班','am_out':'上午下班','pm_in':'下午上班','pm_out':'下午下班','overtime_in':'原加班签到','overtime_out':'原加班签退','unknown':'原不明位置'}


def safe_text(value):
    # Imported strings must remain literal, including leading formula markers.
    return value if not isinstance(value,str) or not value.startswith(('=','+','-','@')) else "'"+value


def provenance(ref):
    return ' '.join(str(ref.get(k,'')) for k in ('file','sheet','cell_range','page','region') if ref.get(k))


def cell(ws,row,col,value=None,header=False):
    c=ws.cell(row,col,safe_text(value))
    c.font=Font(name='微软雅黑',size=10,color='FFFFFF' if header else '253744',bold=header)
    c.alignment=Alignment(vertical='center',horizontal='center' if header else 'left',wrap_text=True)
    c.border=Border(left=THIN,right=THIN,top=THIN,bottom=THIN)
    if header:c.fill=PatternFill('solid',fgColor=NAVY)
    return c


def page(ws,area,size='A4',landscape=False):
    ws.print_area=area
    ws.page_setup.paperSize=ws.PAPERSIZE_A3 if size=='A3' else ws.PAPERSIZE_A4
    ws.page_setup.orientation='landscape' if landscape else 'portrait'
    ws.page_setup.fitToWidth=1;ws.page_setup.fitToHeight=0
    ws.page_setup.cellComments='none'
    ws.sheet_properties.pageSetUpPr.fitToPage=True
    ws.page_margins.left=ws.page_margins.right=.25
    ws.page_margins.top=ws.page_margins.bottom=.35
    ws.oddFooter.center.text='第 &P / &N 页'
    ws.sheet_view.showGridLines=False
    ws.protection.sheet=False


def write_outputs(data,rows,directory):
    directory=Path(directory)
    detail=directory/f"打卡明细{data['month']}.xlsx"
    analysis=directory/f"考勤分析{data['month']}.xlsx"
    wb=Workbook();wb.remove(wb.active)
    by_employee=defaultdict(list)
    for row in rows:by_employee[row['employee']['key']].append(row)
    employees=data['employees']
    for index in range(0,len(employees),3):
        group=employees[index:index+3]
        ws=wb.create_sheet(f'明细{index//3+1}')
        endcol=6*len(group)
        ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=endcol)
        cell(ws,1,1,f"员工打卡明细  ·  {data['month']}",True);ws.row_dimensions[1].height=30
        for block,emp in enumerate(group):
            offset=block*6
            ws.merge_cells(start_row=2,start_column=offset+1,end_row=2,end_column=offset+6)
            c=cell(ws,2,offset+1,f"{emp['name']}  |  {emp['department']}")
            ws.merge_cells(start_row=3,start_column=offset+1,end_row=3,end_column=offset+6)
            cell(ws,3,offset+1,'原制表时间：'+(emp.get('snapshot') or '未提供'))
            for pos,label in enumerate(['日期/星期','上午上班','上午下班','下午上班','下午下班','备注'],1):
                cell(ws,4,offset+pos,label,True)
                ws.column_dimensions[get_column_letter(offset+pos)].width=[11,10,10,10,10,24][pos-1]
            for rno,item in enumerate(by_employee[emp['key']],5):
                ws.row_dimensions[rno].height=max(ws.row_dimensions[rno].height or 25,25)
                d=item['date'];c=cell(ws,rno,offset+1,f'{d.day:02d}  {"一二三四五六日"[d.weekday()]}')
                if item['working'] is False:c.font=Font(name='微软雅黑',size=10,color=RED)
                notes=[item['holiday']] if item['holiday'] else []
                by_role=defaultdict(list)
                for punch in item['punches']:by_role[punch['original_role']].append(punch)
                for pos,role in enumerate(('am_in','am_out','pm_in','pm_out'),2):
                    punches=by_role.get(role,[])
                    values=list(dict.fromkeys(p['raw'] for p in punches))
                    c=cell(ws,rno,offset+pos,'\n'.join(values) if values else None)
                    if values:ws.row_dimensions[rno].height=max(ws.row_dimensions[rno].height,13*sum(max(1,len(v.splitlines())) for v in values)+10)
                for role,punches in by_role.items():
                    if role not in ('am_in','am_out','pm_in','pm_out'):
                        notes.extend(ROLE_NAMES.get(role,role)+'：'+p['raw'] for p in punches)
                if any(p.get('uncertain') for p in item['punches']):notes.append('打卡待核，按原位置保留')
                note='；'.join(dict.fromkeys(notes))
                cell(ws,rno,offset+6,note or None)
                ws.row_dimensions[rno].height=max(ws.row_dimensions[rno].height,ceil(len(note)*2/24)*12+8)
                if item['working'] is False and not item['punches']:
                    ws.merge_cells(start_row=rno,start_column=offset+2,end_row=rno,end_column=offset+5)
            ws.row_dimensions[2].height=25;ws.row_dimensions[3].height=22
        lastrow=len(by_employee[group[0]['key']])+4
        ws.freeze_panes='B5';ws.print_title_rows='1:4'
        page(ws,f'A1:{get_column_letter(endcol)}{lastrow}','A3' if len(group)>1 else 'A4',len(group)>1)
        ws.page_setup.fitToHeight=1
    wb.save(detail);wb.close()

    wb=Workbook();ws=wb.active;ws.title='考勤分析'
    ws.merge_cells('A1:L1');cell(ws,1,1,f"考勤分析  ·  {data['month']}",True);ws.row_dimensions[1].height=32
    ws.merge_cells('A2:L2')
    cell(ws,2,1,'不可解释＝当前材料不足以解释异常，交人事复核；不代表旷工、扣款或处罚。工时无法可靠确定时留空。')
    ws.row_dimensions[2].height=26
    ws.merge_cells('A3:L3')
    cell(ws,3,1,'‘考勤判定’可以改成复核后的结论，‘补充’可以写说明。重新生成会得到新的本次结果；确认保存时先备份已有文件，放弃本次结果则原文件不变。')
    ws.row_dimensions[3].height=26
    ws.merge_cells('A4:L4')
    cell(ws,4,1,'判定规则：09:00 上班、18:00 下班；12:00 前算上午，12:00 及以后算下午；工时只计 09:00—12:00 和 14:00—18:00。')
    ws.row_dimensions[4].height=26
    widths=[7,13,14,11,23,42,12,12,28,31,15,53]
    for col,(header,width) in enumerate(zip(HEADERS,widths),1):
        cell(ws,5,col,header,True);ws.column_dimensions[get_column_letter(col)].width=width
    for serial,item in enumerate(rows,1):
        rno=serial+5
        values=[serial,item['employee']['name'],item['date'],item['hours'],item['anomalies'] or None,
                item['rule'] or None,time.fromisoformat(item['start']) if item['start'] else None,
                time.fromisoformat(item['end']) if item['end'] else None,item['reasons'] or None,
                item['intervals'] or None,item['decision'],item['notes'] or None]
        for col,val in enumerate(values,1):
            c=cell(ws,rno,col,val)
            if col==3:c.number_format='yyyy-mm-dd'
            if col==4:c.number_format='0.00'
            if col in (7,8):c.number_format='hh:mm:ss'
            if serial%2==0:c.fill=PatternFill('solid',fgColor='F3F7FA')
            if col==11 and val=='不可解释':c.font=Font(name='微软雅黑',size=10,color=RED)
        needed=max(ceil(len(str(v or ''))*1.8/width) for v,width in zip(values,widths))
        ws.row_dimensions[rno].height=max(28,min(400,needed*13+10))
    ws.freeze_panes='D6';ws.auto_filter.ref=f'A5:L{len(rows)+5}';ws.print_title_rows='5:5'
    page(ws,f'A1:L{len(rows)+5}','A3',True)
    wb.save(analysis);wb.close()
    # Verify the written cells, including genuine blanks and editable K/L.
    read=load_workbook(analysis)
    sh=read.active
    if sh.max_row!=len(rows)+5 or [sh.cell(5,c).value for c in range(1,13)]!=HEADERS or sh.protection.sheet:
        raise ValueError('分析输出回读不一致')
    for i,row in enumerate(rows,6):
        if row['hours'] is None and sh.cell(i,4).value is not None:raise ValueError('无法确定工时必须真正留空')
    read.close()
    return detail,analysis
