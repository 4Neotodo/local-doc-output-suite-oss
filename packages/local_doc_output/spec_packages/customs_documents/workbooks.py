"""按来源样例的双语表单方向生成干净四单，不复制旧值、外链或签章。"""
from __future__ import annotations
import io
import json
import math
import re
import unicodedata
from decimal import Decimal
from pathlib import Path,PurePosixPath
from xml.sax.saxutils import escape
from zipfile import ZIP_DEFLATED,ZipFile
from openpyxl import Workbook,load_workbook
from openpyxl.styles import Font,Alignment,Border,Side,PatternFill
from openpyxl.worksheet.pagebreak import Break
from openpyxl.utils import get_column_letter
from .business import SHEETS,HEADERS,value,ordered,contract_loading_port,standard_preferential_status
from .notice_adapter import locations
from .notice_text import render_issues

# 装箱单明细行有逐行数的整票项：键 -> 列号
LINE_MEASURES={'net_weight':7,'gross_weight':8,'volume':9}
BLUE='254C70'; GRAY='F0F3F6'; EDGE=Side(style='thin',color='A8B4BE')


def invoice_to(f):
    """Invoice To is the SO discharge port written as "PORT, COUNTRY" in English."""
    port,country=value(f,'discharge_port'),value(f,'destination_country')
    if not port: return None
    port=str(port).strip()
    # The To line is English; a bilingual SO port keeps only its English name.
    english=' '.join(re.sub(r'[　-〿㐀-鿿＀-￯]+',' ',port).split()).strip(' ,')
    if english and re.search(r'[A-Za-z]',english) and english!=port: port=english
    if not country or str(country).strip().casefold() in port.casefold(): return port
    return f'{port}, {str(country).strip().upper()}'

def put(ws,row,col,val,*,bold=False,fill=None,fmt=None):
    c=ws.cell(row,col)
    if val is None: c.value=None
    elif isinstance(val,(Decimal,int,float)) and not isinstance(val,bool): c.value=val
    else:
        c.value=str(val)
        c.data_type='s'  # 来源文字绝不执行为公式。
    c.font=Font(name='宋体',size=10,bold=bold,color=BLUE if bold else '111111')
    c.alignment=Alignment(vertical='top',wrap_text=True)
    if fill: c.fill=PatternFill('solid',fgColor=fill)
    if fmt: c.number_format=fmt
    return c

def merged(ws,row,start,end,text,**kwargs):
    ws.merge_cells(start_row=row,start_column=start,end_row=row,end_column=end)
    return put(ws,row,start,text,**kwargs)

def setup(ws,widths):
    ws.sheet_view.showGridLines=False
    for i,width in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=width
    ws.sheet_properties.pageSetUpPr.fitToPage=True
    ws.page_setup.orientation='landscape'
    ws.page_setup.paperSize=ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0
    ws.page_margins.left=.28; ws.page_margins.right=.28
    ws.page_margins.top=.4; ws.page_margins.bottom=.4
    ws.oddFooter.center.text='待人工复核    第 &P / &N 页'
    ws.freeze_panes='A14'

def display_units(text):
    return sum(2 if unicodedata.east_asian_width(c) in {'W','F'} else 1 for c in str(text or ''))

def text_height(text,width):
    # 字体渲染需要余量；中文按双宽计算，保留显式换行。
    lines=sum(max(1,math.ceil(display_units(line)/max(1,(width-2)/1.2))) for line in str(text or '').split('\n'))
    return 6+14*lines

BREAKS=set(' \n；;，,、/')

def word_chunks(value,first,rest):
    """Split long text for continuation rows at a separator, never inside a word."""
    parts=[];limit=first
    while len(value)>limit:
        cut=max((i+1 for i in range(limit) if value[i] in BREAKS),default=limit)
        parts.append(value[:cut]);value=value[cut:];limit=rest
    return parts+[value]

def cell_chunks(value,width):
    if not isinstance(value,str): return [value]
    limit=max(20,int((width-2)*6));parts=[];current='';units=0
    for char in value:
        size=display_units(char) if char!='\n' else int(width)
        if current and units+size>limit:
            cut=max((i+1 for i,c in enumerate(current) if c in BREAKS),default=0)
            if cut:parts.append(current[:cut]);current=current[cut:];units=display_units(current)
            else:parts.append(current);current='';units=0
        current+=char;units+=size
    return parts+[current] if current or not parts else parts

def summary_row(ws,row,label,text_value):
    merged(ws,row,1,2,label,bold=True)
    merged(ws,row,3,10,text_value)
    width=sum(ws.column_dimensions[get_column_letter(c)].width for c in range(3,11))
    ws.row_dimensions[row].height=max(24,text_height(text_value,width),text_height(label,ws.column_dimensions['A'].width+ws.column_dimensions['B'].width))

def packaging_text(p):
    def fmt(v):
        if v is None: return ''
        d=Decimal(str(v))
        return format(d.to_integral_value() if d==d.to_integral_value() else d.normalize(),'f')
    parts=[]
    keys=(('pallets','托'),('loose_cartons','散箱'),('pallet_cartons','托内箱'),('cartons','总箱数'))
    if not p.get('pallets') and not p.get('pallet_cartons'):
        # No pallet in the source: the shipment is not palletised, so only the
        # total is stated instead of asserting a loose/pallet split.
        keys=(('cartons','总箱数'),)
    for key,label in keys:
        if p.get(key) is not None: parts.append(f'{label} {fmt(p[key])}')
    return '；'.join(parts)

def container_seal(containers,seal):
    """Containers as written; the seal is added only when the container text lacks it."""
    shown='；'.join(str(c) for c in containers if c)
    seal=str(seal or '').strip()
    tokens={t.casefold() for t in re.split(r'[\s/／;；,，]+',shown) if t}
    if seal and seal.casefold() not in tokens: return f'{shown} / {seal}' if shown else seal
    return shown

def internal(cell,sheet,coordinate):
    ref="'"+sheet.replace("'","''")+"'!"+coordinate
    cell.value=f'=IF({ref}="","",{ref})'

def column_sum(ws,row,col,first,expected,results,*,at=None,places=None):
    """该列逐行相加等于应得合计时写求和公式，否则保持已写的数值。"""
    letter=get_column_letter(col)
    values=[results.get((ws.title,f'{letter}{r}'),ws.cell(r,col).value) for r in range(first,row)]
    if expected is None or not values: return
    # 行上缺值时逐行相加不是整票总量。
    numbers=[Decimal(str(v)) for v in values if isinstance(v,(int,float,Decimal)) and not isinstance(v,bool)]
    if not numbers or sum(numbers,Decimal(0))!=Decimal(str(expected)): return
    expected=Decimal(str(expected));exponent=max(0,-expected.as_tuple().exponent) if places is None else places
    if places is None and exponent: exponent=max(6,exponent)  # 只为去浮点尾数，用户改数后不多舍
    formula=f'SUM({letter}{first}:{letter}{row-1})'
    target=at or ws.cell(row,col)
    # 小数相加会带浮点尾数，外加舍入；金额按币种位数。
    target.value=f'=ROUND({formula},{exponent})' if exponent else f'={formula}'
    results[(ws.title,target.coordinate)]=expected

FORMULA_CELL=re.compile(r'<c r="([A-Z]+[0-9]+)"([^>]*)>(<f>[^<]*</f>)(?:<v></v>|<v\s*/>)</c>')

def save_with_results(book,path,results):
    """公式连同计算结果一起保存：预览程序和其他功能不重算也能读到数。"""
    pattern=re.compile(r"=IF\('(.+)'!([A-Z]+[0-9]+)=")
    def resolved(title,coordinate):
        cell=book[title][coordinate]
        if (title,coordinate) in results: return results[(title,coordinate)]
        match=pattern.match(cell.value) if cell.data_type=='f' else None
        return resolved(*match.groups()) if match else cell.value
    book.save(path)
    completed=io.BytesIO()
    with ZipFile(path) as source,ZipFile(completed,'w',ZIP_DEFLATED) as target:
        parts={f'xl/worksheets/sheet{n}.xml':ws.title for n,ws in enumerate(book.worksheets,1)}
        for info in source.infolist():
            data=source.read(info.filename)
            if info.filename in parts:
                title=parts[info.filename]
                def stored(match):
                    value=resolved(title,match[1])
                    if isinstance(value,(int,float,Decimal)): return f'<c r="{match[1]}"{match[2]}>{match[3]}<v>{value:.16g}</v></c>'
                    return f'<c r="{match[1]}"{match[2]} t="str">{match[3]}<v>{escape(str(value or ""))}</v></c>'
                text,count=FORMULA_CELL.subn(stored,data.decode('utf-8'))
                if count!=text.count('<f>'): raise ValueError('公式单元格未能全部写入计算结果')
                data=text.encode('utf-8')
            target.writestr(info,data)
    path.write_bytes(completed.getvalue())


def write_ticket(ticket,path):
    book=Workbook(); book.remove(book.active)
    f=ticket['fields']; co=ticket['company']; physical=ticket['packaging']
    places=ticket.get('currency_decimals',2)
    money_format='0'+('.'+'0'*places if places else '')
    conflicts=set(ticket.get('conflicted_fields',[]))
    seller='' if 'seller' in conflicts else value(f,'seller') or value(co,'company_name') or ''
    exporter='' if 'exporter' in conflicts else value(f,'exporter') or value(co,'company_name') or ''
    buyer=value(f,'buyer') or ''
    common=[('合同号 / Contract',value(f,'contract_number')),('报关发票号 / Invoice',value(f,'customs_invoice_number')),
        ('卖方 / Seller',seller),('买方 / Buyer',buyer),('卖方地址 / Seller address',value(co,'address')),
        ('境外收货人 / Consignee',value(f,'consignee')),('成交条款 / Trade term',value(f,'trade_term')),
        ('装货港 / 卸货港',' / '.join(x for x in [value(f,'loading_port'),value(f,'discharge_port')] if x))]
    line_cells={};results={};measure_cells={}
    for title in SHEETS:
        ws=book.create_sheet(title)
        setup(ws,[7,16,30,37,12,11,17,17,17,20])
        merged(ws,1,1,10,seller or '报关文件',bold=True)
        ws.cell(1,1).font=Font(name='宋体',size=17,bold=True,color=BLUE)
        ws.row_dimensions[1].height=28
        merged(ws,2,1,10,title+' / '+{'报关合同':'SALES CONFIRMATION','报关装箱单':'PACKING LIST','报关发票':'COMMERCIAL INVOICE','报关单':'CUSTOMS DECLARATION'}[title],bold=True)
        ws.row_dimensions[2].height=24
        merged(ws,3,1,10,f'待人工复核 · {ticket["status"]}',bold=True,fill='FFF2CC')
        for row,(label,val) in enumerate(common,4):
            summary_row(ws,row,label,None if row==4 else val)
            if title!='报关合同' and row in {4,5,6,7,8,9,10}:
                internal(ws.cell(row,3),'报关合同',f'C{row}')
        put(ws,1,12,ticket['id']);ws.column_dimensions['L'].hidden=True
        if title=='报关合同':
            for r,v in enumerate((value(f,'origin_port'),value(f,'destination_country'),invoice_to(f),value(f,'transport_mode'),
                                  value(f,'loading_port'),value(f,'packaging'),value(f,'pl_date'),value(f,'shipping_mark')),2): put(ws,r,12,v)
            loading=contract_loading_port(f)
            summary_row(ws,11,'装运口岸及目的地',' 至 '.join(str(x) for x in (loading,value(f,'destination_country')) if x))
        elif title=='报关发票':
            summary_row(ws,11,'From',None);internal(ws.cell(11,3),'报关合同','L2')
        elif title=='报关单':
            summary_row(ws,11,'离境口岸',None);internal(ws.cell(11,3),'报关发票','C11')
        else: internal(ws.cell(11,3),'报关合同','C11')
        date_key='actual_declaration_date' if title=='报关单' else 'document_date'
        date_value=value(f,date_key)
        if f.get(date_key,{}).get('provenance')=='demo_default': date_value=f'{date_value}（建议/模拟日期）'
        if title=='报关单':
            summary_row(ws,6,'境内发货人',exporter)
            summary_row(ws,10,'成交方式',value(f,'trade_term_code'))
        summary_row(ws,12,'日期 / Date',date_value)
        headings=(['行号','柜号','品名 / 工厂',physical.get('count_column','件数（箱）'),'数量','单位','净重 kg','毛重 kg','体积 m³','包装'] if title=='报关装箱单'
            else ['行号','柜号','商品编码 / 品名','型号 / 规格 / 品牌','成交数量','单位','单价','金额','币种','货源地'] if title=='报关单'
            else ['行号','柜号','品名 / 工厂','型号 / 规格 / 品牌','数量','单位','单价','金额','币种','备注'])
        for col,label in enumerate(headings,1): put(ws,13,col,label,bold=True,fill=GRAY)
        ws.row_dimensions[13].height=31
        # 续页只重复明细列头，避免整页抬头和地址挤占长型号及附加资料。
        ws.print_title_rows='13:13'
        ws.oddFooter.left.text=title
        row=14
        for line in ticket['lines']:
            fields=line['fields']
            if title=='报关单':
                brand_val=str(line['brand'] or '待补充')
                sub_logo=line.get('sub_logo')
                if sub_logo is None:
                    brand_text=f'{brand_val}；子logo：待补充'
                elif sub_logo!='无子logo' and str(sub_logo)!=brand_val:
                    brand_text=f'{brand_val}；子logo：{sub_logo}'
                else:
                    brand_text=brand_val
                preferential=standard_preferential_status(fields.get('preferential_status'))
                descriptions='\n'.join([
                    f"材质：{fields.get('material') or '待补充'}",
                    f"用途：{fields.get('use') or '待补充'}",
                    f"品牌：{brand_text}",
                    preferential,
                    f"型号：{'；'.join(line['models']) or '待补充'}",
                ])
                chunks=word_chunks(descriptions,220,360)
            else:
                descriptions='；'.join(line['models'])+'\n品牌：'+str(line['brand'] or '待补充')+'；子logo：'+str(line['sub_logo'] or '待补充')
                chunks=[''] if title=='报关装箱单' else word_chunks(descriptions,85,360)
            name=(str(fields.get('hs_code') or '')+'\n'+str(line['name'] or '')) if title=='报关单' else str(line['name'] or '')+'\n'+str(line['factory'] or '')
            for n,chunk in enumerate(chunks):
                values=[line['line'] if n==0 else '续',line['container'] if n==0 else '',name if n==0 else '',chunk,
                    line['quantity'] if n==0 else None,line['unit'] if n==0 else '']
                if title=='报关装箱单':
                    physical_line=line.get('packaging',{})
                    values[3]=physical_line.get('package_count')
                    values += [physical_line.get('net_weight'),physical_line.get('gross_weight'),physical_line.get('volume'),value(f,'packaging') or '见整票包装汇总']
                else: values += [line['unit_price'] if n==0 else None,line['amount'] if n==0 else None,value(f,'currency') if n==0 else '',fields.get('supply_place') if title=='报关单' and n==0 else '']
                for col,val in enumerate(values,1):
                    cell=put(ws,row,col,val,fmt='0.000000' if col==7 and title!='报关装箱单' else money_format if col==8 and title!='报关装箱单' else '0.00' if col in (7,8) else '0.000' if title=='报关装箱单' and col==9 else None)
                    cell.border=Border(left=EDGE,right=EDGE,top=EDGE,bottom=EDGE)
                if n==0:
                    if title=='报关合同': line_cells[line['line']]=row
                    else:
                        source_row=line_cells[line['line']]
                        for col in (5,6) if title=='报关装箱单' else (5,6,7,8,9):
                            internal(ws.cell(row,col),'报关合同',f'{get_column_letter(col)}{source_row}')
                            results[(title,ws.cell(row,col).coordinate)]=values[col-1]
                if n:
                    merged(ws,row,4,10,chunk)
                    width=sum(ws.column_dimensions[get_column_letter(c)].width for c in range(4,11))
                    height=text_height(chunk,width)
                else:
                    height=max(text_height(val,ws.column_dimensions[get_column_letter(col)].width) for col,val in enumerate(values,1))
                ws.row_dimensions[row].height=max(43,height)
                row+=1
            if title=='报关单':
                elements='；'.join(f'{label}：{fields.get(key) or "待补充"}' for key,label in [('origin','原产国'),('brand_type','品牌类型')])
                elements+=f'；法定数量/单位：{line["legal_quantity"] if line["legal_quantity"] is not None else ""} {fields.get("legal_unit") or ""}；第二数量/单位：{line["second_quantity"] if line["second_quantity"] is not None else ""} {fields.get("second_unit") or ""}'
                merged(ws,row,1,10,elements)
                ws.row_dimensions[row].height=max(27,text_height(elements,sum(ws.column_dimensions[get_column_letter(c)].width for c in range(1,11)))); row+=1
        merged(ws,row,1,4,'合计（缺失字段留空，已知金额另示小计）',bold=True,fill=GRAY)
        put(ws,row,5,ticket['total_quantity'],bold=True)
        put(ws,row,6,ticket['quantity_unit'],bold=True)
        if title!='报关装箱单': put(ws,row,8,ticket['total_amount'],bold=True,fmt=money_format)
        total_row=row
        column_sum(ws,row,5,14,ticket['total_quantity'],results)
        if title!='报关装箱单': column_sum(ws,row,8,14,ticket['total_amount'],results,places=places)
        row+=1
        if ticket.get('rounding_difference') and title!='报关装箱单':
            summary_row(ws,row,'金额舍入说明',f"整票按源精度汇总后舍入；逐行显示合计 {ticket['displayed_line_amount_sum']}，显示尾差 {ticket['rounding_difference']}。未跨商品调整，需复核。");row+=1
        if ticket['total_amount'] is None and title!='报关装箱单': summary_row(ws,row,'已知金额小计',f'{ticket["known_amount_subtotal"]} {value(f,"currency") or ""}（非整票总额）'); row+=1
        # 整票已确认总值必须为真实数值格；不任意摊至商品行。
        for measures in [
            [('整票净重 kg','net_weight','0.00'),('整票毛重 kg','gross_weight','0.00'),('整票体积 m³','volume','0.000')],
            [('托数','pallets','0.########'),('总箱数','cartons','0.########'),('托内箱','pallet_cartons','0.########')],
            [('散箱','loose_cartons','0.########'),('件数','package_count','0.########')]]:
            for start,(label,key,fmt) in zip((1,4,7),measures):
                merged(ws,row,start,start+1,label,bold=True)
                put(ws,row,start+2,physical.get(key),fmt=fmt)
                measure_cells[(title,key)]=ws.cell(row,start+2)
                if title=='报关装箱单' and key in LINE_MEASURES:
                    column_sum(ws,total_row,LINE_MEASURES[key],14,physical.get(key),results,at=ws.cell(row,start+2))
            if len(measures)==2: merged(ws,row,7,10,'件数计算方式：'+physical['count_basis'])
            ws.row_dimensions[row].height=34;row+=1
        footers=[('唛头 / Marks','唛头' if title in {'报关合同','报关装箱单'} else value(f,'shipping_mark')),('柜号 / 封号',container_seal(ticket.get('containers',[]),value(f,'seal_number'))),
            ('包装及件数',packaging_text(physical)+f'；件数 {physical.get("package_count") if physical.get("package_count") is not None else ""}（{physical["count_basis"]}）'),
            ('重量与体积范围','上方数值为整票总量；商品行未得到明确分配依据时留空。'),
            ('原始发票关联','；'.join(ticket['source_invoices']))]
        # 已有明确来源字段进入可编辑交付物；未知不填零、不按港口猜国家。
        for key,label in [('buyer_address','买方地址'),('consignee_address','收货人地址'),('final_destination','最终交付地'),('transit_country','中转国 / 地区'),('transport_mode','运输方式'),('packaging','包装说明'),('simulated','模拟资料说明')]:
            if value(f,key) is not None: footers.append((label,value(f,key)))
        if title in {'报关合同','报关发票','报关单'}:
            for key,label in [('freight','运费'),('premium','保费'),('other_fee','杂费')]:
                if value(f,key) is not None:
                    from .recognition import number
                    source_value=value(f,key)
                    # 费用只转换明确十进制或合法三位千分组，歧义文字保持原样。
                    if re.fullmatch(r'[+-]?(?:[0-9]+(?:\.[0-9]+)?|\.[0-9]+|[0-9]{1,3}(?:,[0-9]{3})+(?:\.[0-9]+)?)',str(source_value).strip()):
                        try: source_value=number(source_value)
                        except ValueError: pass
                    footers.append((label,source_value))
        if title=='报关合同': footers += [('装运期',value(f,'delivery_date')),('付款 / 保险',' / '.join(x for x in [value(f,'payment'),value(f,'insurance')] if x)),('数量及总值条款','允许增减10%（模板条款，不作为计算容差）')]
        if title=='报关单': footers += [('境内发货人',exporter),('生产销售单位',value(f,'production_company')),('贸易国 / 运抵国 / 最终目的国',' / '.join(str(value(f,k) or '') for k in ('trade_country','destination_country','final_country'))),('运输方式 / 离境口岸',' / '.join(str(value(f,k) or '') for k in ('transport_mode','exit_port'))),('企业税号 / 海关备案代码',' / '.join(str(value(co,k) or '') for k in ('tax_id','company_customs_code')) if any(value(co,k) for k in ('tax_id','company_customs_code')) else None),('业务备案 / 手册号',value(f,'business_filing_number')),('预录入号 / 海关编号 / 申报签章','')]
        if title=='报关单': footers += [('备注','；'.join(x for x in ('请办退税',value(f,'shipping_mark'),'柜号：'+' / '.join(ticket.get('containers',[])),packaging_text(physical)) if x)),('征免','照章征税')]
        footers += [('说明','供业务人员复核制单。合同号请在合同页填写一次，同套自动引用；缺什么、哪里要核对见《制作检查报告》。')]
        for label,val in footers: summary_row(ws,row,label,val); row+=1
        if title=='报关发票':
            summary_row(ws,row,'To',None);internal(ws.cell(row,3),'报关合同','L4');row+=1
            summary_row(ws,row,'Means of Transport',None);internal(ws.cell(row,3),'报关合同','L5');row+=1
        if title=='报关单':
            for label,ref in (('运抵国','L3'),('指运港','L3'),('出货日期（PL Date）','L8')):
                summary_row(ws,row,label,None);internal(ws.cell(row,3),'报关合同',ref);row+=1
            for key,label,default in (('regulatory_mode','监管方式','一般贸易'),('levy_nature','征免性质','一般征税'),('vessel_voyage','运输工具及航次',''),('bill_number','提运单号',''),('license_number','许可证号',''),('customs_office','出境关别',''),('attached_documents','随附单证','')):
                summary_row(ws,row,label,value(f,key) or default);row+=1
        if len(ticket.get('quantities_by_unit',{}))>1:
            summary_row(ws,row,'分单位数量','；'.join(f'{q if q is not None else "待补充"} {u}' for u,q in ticket['quantities_by_unit'].items()));row+=1
        ws.print_area=f'A1:J{row-1}'
    if ticket.get('fx_records'):
        records=[]
        for r in ticket['fx_records']:
            records.append([r['execution_time'],ticket['id'],exporter,r['source_currency'],r['target_currency'],r['direction'],r['rate'],r['divisor'],r['coefficient'],r['purchase_amount'],r['source'],r['formula']])
        table(book.create_sheet('报关汇率记录'),['执行时间','报关组ID','适用抬头','原币','目标币','方向','用户R','实际除数R－0.05','固定系数','本次含税金额','金额来源','采用公式'],records)
    from openpyxl.workbook.properties import CalcProperties
    book.calculation=CalcProperties(calcId=191029,fullCalcOnLoad=True,forceFullCalc=True)
    # 重量和体积以装箱单为准，其余三张引用装箱单的整票数。
    for key in LINE_MEASURES:
        packing_cell=measure_cells[('报关装箱单',key)]
        if packing_cell.value is None: continue
        for title in SHEETS:
            if title!='报关装箱单': internal(measure_cells[(title,key)],'报关装箱单',packing_cell.coordinate)
    path.parent.mkdir(parents=True,exist_ok=True)
    save_with_results(book,path,results); book.close()
    validate_ticket(path)

def validate_ticket(path):
    book=load_workbook(path,read_only=True,data_only=False)
    try:
        if book.sheetnames==['1039专用PL'] or all(ws.title.startswith('1039专用PL') for ws in book): return
        if book.sheetnames not in (SHEETS,SHEETS+['报关汇率记录']): raise ValueError('四单工作表集合不完整')
        if any(book[title].max_row<14 for title in SHEETS): raise ValueError('四单无可用内容')
    finally: book.close()

def table(ws,headings,rows,*,continuations=False,widths=None):
    widths=widths or [max(12,min(40,len(h)*2+4)) for h in headings]
    setup(ws,widths)
    ws.freeze_panes='A2'; ws.print_title_rows='1:1'
    for col,h in enumerate(headings,1): put(ws,1,col,h,bold=True,fill=GRAY)
    ws.row_dimensions[1].height=max(25,max(text_height(h,w) for h,w in zip(headings,widths)))
    n=2
    for row in rows:
        parts=[cell_chunks(v,w) if continuations else [v] for v,w in zip(row,widths)]
        for index in range(max((len(v) for v in parts),default=1)):
            displayed=[v[index] if index<len(v) else None for v in parts]
            for col,val in enumerate(displayed,1): put(ws,n,col,val)
            ws.row_dimensions[n].height=min(409,max(23,max((text_height(v,w) for v,w in zip(displayed,widths)),default=23)))
            n+=1
    ws.auto_filter.ref=ws.dimensions
    ws.print_area=ws.dimensions

def report_table(ws,headings,rows,widths):
    table(ws,headings,rows,continuations=True,widths=widths)

def write_mapping(model,path):
    book=Workbook();ws=book.active;ws.title='出口公司对应表'
    rows=[[i,r.get('shipping_date'),r.get('invoice'),r.get('po'),r.get('factory'),r.get('exporter'),r.get('company_type'),r['ticket'],r.get('invoice_line'),r.get('po_line'),r.get('line')] for i,r in enumerate(model['mapping'],1)]
    table(ws,HEADERS,rows)
    path.parent.mkdir(parents=True,exist_ok=True);book.save(path);book.close()


def write_report(model,path,failures,*,documents=None,tag_files=None,relations=None):
    """两张表：每套单据一行的结果，和要处理的问题；程序记录只进处理记录。"""
    items=[p for p in render_issues(model,failures,documents=documents,tag_files=tag_files,relations=relations)
           if p['level']!='explanation' and p['action']!='无需处理']
    made=[t for t in model['tickets'] if t.get('output_file')]
    def touches(ticket,p):
        if p['tickets']:return ticket['id'] in p['tickets']
        own={place for line in ticket['lines'] for place in line['sources']}
        rows={(loc['file'],loc.get('sheet'),loc.get('row')) for place in own for loc in locations(place)}
        files={place.split(' / ')[0] for place in own}
        return any((loc['file'],loc.get('sheet'),loc.get('row')) in rows or not loc.get('row') and loc['file'] in files for loc in p['sources'])
    # 分不清属于哪一套的问题，每套都算上，免得漏看。
    counts={t['id']:sum(touches(t,p) or not any(touches(other,p) for other in made) for p in items) for t in made}
    book=Workbook();ws=book.active;ws.title='结果'
    rows=[[PurePosixPath(t['output_file']).name,value(t['fields'],'exporter') or ('1039' if t.get('kind')=='1039' else ''),
           '、'.join(map(str,t.get('source_invoices',[]))),'、'.join(map(str,t.get('containers',[]))),
           value(t['fields'],'currency'),t['total_amount'],f'{counts[t["id"]]} 项' if counts[t['id']] else '没有'] for t in made]
    pending=[t for t in model['tickets'] if not t.get('output_file')]
    for t in pending:
        rows.append(['没有生成','抬头没有确定' if t.get('unassigned') else '', '、'.join(map(str,t.get('source_invoices',[]))),'、'.join(map(str,t.get('containers',[]))),
                     value(t['fields'],'currency'),t['total_amount'],'见“要处理的问题”'])
    report_table(ws,['文件名','报关抬头','发票号','柜号','币种','金额','要处理的问题'],rows,(46,30,24,18,8,14,16))
    ws.insert_rows(1);put(ws,1,1,result_line(model,items),bold=True)
    ws.freeze_panes='A3';ws.print_title_rows='1:2';ws.auto_filter.ref=f'A2:G{ws.max_row}';ws.print_area=f'A1:G{ws.max_row}'
    ws.merge_cells('A1:G1')
    heights=[ws.row_dimensions[n].height for n in range(1,ws.max_row)]
    for n,height in enumerate([30,*heights],1):ws.row_dimensions[n].height=height
    ws=book.create_sheet('要处理的问题')
    order={'important':'重要','general':'一般'}
    body=[[order[p['level']],p['title'],p['message'],p['action']] for p in items] or [['没有要处理的问题','','','']]
    report_table(ws,['级别','问题','在哪、现在怎样','怎么办'],body,(8,30,78,48))
    path.parent.mkdir(parents=True,exist_ok=True); book.save(path); book.close()


def result_line(model,items):
    made=[t for t in model['tickets'] if t.get('output_file')]
    sheets=sum(t.get('kind')!='1039' for t in made);special=len(made)-sheets
    parts=[f'已生成 {sheets} 套报关单' if sheets else '',f'{special} 份 1039 专用PL' if special else '']
    text='、'.join(p for p in parts if p)
    if not sheets:text='已生成 '+text
    missing=len(model['tickets'])-len(made)
    if missing:text+=f'；{missing} 组货物没有生成'
    important=sum(p['level']=='important' for p in items);general=sum(p['level']=='general' for p in items)
    found='、'.join(p for p in (f'{important} 个重要问题' if important else '',f'{general} 个一般问题' if general else '') if p)
    return text+(f'；有 {found}' if found else '；没有要处理的问题')+'。'


def output_filename(ticket):
    def safe(value):
        cleaned=re.sub(r'[<>:"/\\|?*\x00-\x1f]','-',str(value)).strip(' .')
        return cleaned
    if ticket.get('kind')=='1039':
        fields=['报关单证','+'.join(ticket['source_invoices']),'1039','+'.join(ticket.get('containers',[]))]
    else:
        heading=value(ticket['company'],'company_short') or value(ticket['fields'],'exporter') or '待分配'
        fields=[heading,'+'.join(ticket.get('source_pis',[])),'+'.join(ticket['source_invoices']),'+'.join(ticket.get('containers',[]))]
    return '_'.join(safe(v) for v in fields if v)+'.xlsx'


def write_1039(ticket,path):
    """New workbook containing only selected complete PL goods rows; no source metadata."""
    from .business import stable
    from .exchange import ROW_FIELDS,AMOUNT_FIELDS,GROUP_METRICS
    book=Workbook();book.remove(book.active)
    source_groups={}
    for row in ticket['source_goods']:
        original=(row.get('packing_rows') or [row])[0]
        key=(original['source'],original['anchor'].get('sheet','PL'))
        source_groups.setdefault(key,[]).append((row,original))
    for n,(source,members) in enumerate(source_groups.items(),1):
        ws=book.create_sheet('1039专用PL'+(str(n) if n>1 else ''))
        columns=ordered(c['column'] for _,r in members for c in r.get('source_cells',[]))
        columns.sort()
        headings={c['column']:c.get('header','') for _,r in members for c in r.get('source_cells',[])}
        # 交换字段仍是权威扩展；原列完整不代表可省去交换层独有字段。
        allowed={'invoice_number','invoice_line','po_number','po_line','pi_number','factory','product_name','model','customs_model','specification','description','quantity','unit','unit_price','amount','currency','customs_amount','customs_currency','amount_basis','customs_amount_confirmed','hs_code','material','use','supply_place','origin','brand','brand_status','sub_logo','packaging','package_id','cartons','pallets','pallet_cartons','loose_cartons','net_weight','gross_weight','volume','container','pl_date'}
        allowed.update(ROW_FIELDS.values());allowed.update(GROUP_METRICS.values())
        allowed.update(k for pair in AMOUNT_FIELDS.values() for k in pair)
        allowed.update({'purchase_tax_included','purchase_amount_scope','legal_unit','legal_quantity','second_unit','second_quantity','conversion_factor'})
        semantic=ordered(k for r,original in members for k in r['fields'] if k in allowed and (not original.get('source_cells_complete') or original.get('source_cells_extensions')))
        extra=[('源字段：'+k,k) for k in semantic]
        header=[headings[c] or f'原第{c}列' for c in columns]+[name for name,_ in extra]
        values=[]
        for row,original in members:
            cells={c['column']:c for c in original.get('source_cells',[])}
            data=[]
            for col in columns:
                item=cells.get(col,{})
                v=item.get('value')
                if v is not None and item.get('numeric'):
                    try:v=Decimal(v)
                    except Exception:v=None
                data.append(v)
            data += [value(row['fields'],key) for _,key in extra]
            values.append(data)
        table(ws,header,values,continuations=False)
        # 宽 PL 按原列顺序横向续页，不把全部列强缩进一张 A4。
        ws.sheet_properties.pageSetUpPr.fitToPage=False
        ws.page_setup.fitToWidth=0;ws.page_setup.fitToHeight=0;ws.page_setup.scale=90
        ws.page_setup.pageOrder='overThenDown'
        ws.column_dimensions['A'].width=max(22,ws.column_dimensions['A'].width)
        ws.column_dimensions['B'].width=max(28,ws.column_dimensions['B'].width)
        width=0
        for col in range(1,max(2,len(header))+1):
            column_width=ws.column_dimensions[get_column_letter(col)].width
            if width and width+column_width>145:
                ws.col_breaks.append(Break(id=col-1));width=0
            width+=column_width
        for output_row,(_,original) in enumerate(members,2):
            for item in original.get('source_cells',[]):
                if item['column'] in columns and item.get('numeric'):
                    ws.cell(output_row,columns.index(item['column'])+1).number_format=item.get('number_format','General')
        row_no=ws.max_row+2
        for label,v in [('客户公司',value(ticket['fields'],'buyer')),('唛头',value(ticket['fields'],'shipping_mark')),('柜号',' / '.join(ticket.get('containers',[]))),('状态',ticket['status'])]:
            put(ws,row_no,1,label,bold=True);put(ws,row_no,2,v)
            ws.row_dimensions[row_no].height=max(23,text_height(label,ws.column_dimensions['A'].width),text_height(v,ws.column_dimensions['B'].width));row_no+=1
        subtotal=ticket.get('source_subtotals',{}).get(stable(list(source)),{})
        physical=subtotal.get('packaging',ticket['packaging'] if len(source_groups)==1 else {})
        for key,label in [('cartons','总箱数'),('pallets','托数'),('pallet_cartons','托内箱'),('loose_cartons','散箱'),('net_weight','净重kg'),('gross_weight','毛重kg'),('volume','体积m³')]:
            put(ws,row_no,1,'本页范围'+label,bold=True);put(ws,row_no,2,physical.get(key));row_no+=1
        for unit,qty in subtotal.get('quantities_by_unit',ticket.get('quantities_by_unit',{}) if len(source_groups)==1 else {}).items():
            put(ws,row_no,1,'总数量 '+unit,bold=True);put(ws,row_no,2,qty);row_no+=1
        ws.print_area=f'A1:{get_column_letter(max(2,len(header)))}{row_no-1}'
        put(ws,1,len(header)+2,ticket['id']);ws.column_dimensions[get_column_letter(len(header)+2)].hidden=True
    path.parent.mkdir(parents=True,exist_ok=True);book.save(path);book.close()
    validate_ticket(path)
