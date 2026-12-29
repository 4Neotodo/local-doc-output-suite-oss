"""Source-owned PI recognition, numeric sequence order and commercial assembly."""
from copy import copy, deepcopy
from collections import defaultdict
from pathlib import Path
from decimal import Decimal
import json
import re
import time

from .baseline import local_review, components
from .baseline.semantic_data import HEADERS, identity, normalize_references, prepare, number, total, decimal_text
from .baseline.implementation import bind_product_images, InvoicePLValidationError
from .facts import Evidence, cell_text
from local_doc_output.phase_b.errors import request_diagnostic_context

PI_GUIDANCE = '''
本次是场景一的预出货PI识别，只读取调用方绑定的当前PI原件；返回invoice及packing_list:{lines:[]}，沿用以上准确计价、费用、组件和来源合同。
本步骤不生成Invoice、不发明商业发票号、不将PI号变成invoice_no。保留源PI的完整公共头尾及唛头，明细按原件顺序逐行返回，不按型号/英文描述重新排序，不合并重复商品。
追加顶层 pi_sort:{value:数值序号字符串或null,refs:[{source:本文件精确名,sheet:原工作表名,cell:PI号所在单元格}],quote:该单元格原文,reason:PI号序号的语义解释}。
序号须根据本PI正文业务号语义识别，不能用文件名/日期/上传顺序。无法比较则value=null，不能为了得到数字随意裁剪。
逐条invoice.lines只从本行适用的 Ref. No. 列（忽略大小写、空格、点号，含打印区外）取固定编号。source_pi_line_no照抄该格原值（正整数、完整PI号/编号或换行分隔的多个来源），同时给ref_header_cell为同列的表头单元格地址（列字母和行号，不带表名），source_ref指该商品明细原行。没有该列或没有编号则两字段省略。不得用Rec、旧表头的PI号/行位置、客户货号、Excel行号或采购单号/箱单行号代替。带PI号以格内为准，裸数字只用明确覆盖本行的PI号（表头、分组或行备注），保留追加单等后缀。重号原样保留，不重编。客户PO与工厂采购PO分开，不从旧票补号。
只看本次出货总数量格。明确为0（含显示横杠的数值0、公式缓存0）是本票不出，照原顺序保留该行、引用、单价和备注，quantity填0并给quantity_cell为本行数量格地址（列字母和行号，不带表名）。不展开组件、不计袋费和标签费、不要求包装、工厂或采购单号。空格、纯文字横杠、无缓存公式仍为未知，不能按金额或箱数为0推断清零。
逐行pi_no完整保留本PI业务归属；表头pi_no只有一个且确实适用于全表时可如实填到每行。每行原价、费用、币种、数量单位、套件计价均归本PI。币种或单位未注明则null。数量单位须结合数量表头、明细和明确装量表达识别；如本商品明确写每箱若干件或套，该装量可证明对应产品数量的单位，不因Quantity表头未重复单位而丢失。仅有裸数量且无适用单位依据时仍为null，不从别份PI补单位。
只在有具体原件疑点时给review_requests；现有视觉复核可用于当前PI对应工作表，不借历史包装改商业事实。
'''


def recognised_sequence(value, source_name, cells):
    sort = value.get('pi_sort')
    if not isinstance(sort, dict):
        return None
    amount = number(sort.get('value'))
    if amount is None:
        return None
    refs, quote = sort.get('refs'), sort.get('quote')
    if not isinstance(refs,list) or not refs or not isinstance(quote,str) or not quote.strip():
        return None
    evidence = Evidence(cells, ())
    try:
        if any(r.get('source') != source_name for r in refs):
            return None
        evidence.refs(refs, packing=False)
        if not any(quote in str(cell_text(evidence.cell(r,packing=False))) for r in refs):
            return None
    except (ValueError,KeyError,TypeError):
        return None
    # Deliberately no PI-number parsing. The semantic response supplies the number.
    return amount


def ordered_sources(values, cells):
    keys = {name: recognised_sequence(value,name,cells) for name,value in values}
    original = {name:i for i,(name,_) in enumerate(values)}
    ordered = sorted(values, key=lambda item: (keys[item[0]] is None,
                     keys[item[0]] if keys[item[0]] is not None else Decimal(0), original[item[0]]))
    notices = []
    unknown = [name for name,_ in ordered if keys[name] is None]
    if unknown:
        notices.append({'type':'pi_sequence_unknown','reason':'部分PI序号未能确认，已知序号升序，未知部分按冻结输入次序置后；本次排列：' + ' → '.join(name for name,_ in ordered), 'sources':unknown})
    return ordered, notices, keys


def _pi_literal_in_source(value, source_name, cells, refs=None):
    if not isinstance(value,str) or not value.strip():
        return False
    evidence=Evidence(cells,())
    try:
        if refs is None:
            facts=cells[source_name].values()
        else:
            if any(ref.get('source')!=source_name for ref in refs):
                return False
            evidence.refs(refs,packing=False)
            facts=[evidence.cell(ref,packing=False) for ref in refs]
        return any(fact.value_text is not None and value.strip() in str(cell_text(fact)) for fact in facts)
    except (ValueError,KeyError,TypeError):
        return False


def _check_zero(line, cells):
    """§4.5 只接受模型指明的本行数量原格，不能拿零金额或缺值排除一项货。"""
    if number(line.get('quantity')) != 0:
        return
    ref = identity(line.get('source_ref'))
    addr = line.get('quantity_cell')
    if ref and isinstance(addr, str) and re.fullmatch(r'[A-Z]+' + str(ref.physical_row), addr):
        fact = cells.get((ref.worksheet_name, addr))
        if fact and fact.value_text is not None and number(cell_text(fact)) == 0:
            line.update(quantity=0, source_components=[], pricing_group_id=None,
                        bag_fee_applicable=False, label_fee_applicable=False)
            return
    line['quantity'] = None


def _reference_cells(lines, cells):
    """§4.4 先核对模型指明的表头；漏报表头的行只用同一工作表唯一确认的列。"""
    columns = defaultdict(set)
    rows = []
    for line in lines:
        ref = identity(line.get('source_ref'))
        header = line.get('ref_header_cell')
        match = re.fullmatch(r'([A-Z]+)[1-9][0-9]*', header) if isinstance(header, str) else None
        column = None
        if ref and match:
            title = cells.get((ref.worksheet_name, header))
            if title and title.value_text is not None and re.sub(r'[.\s]', '', str(cell_text(title))).casefold() == 'refno':
                column = match[1]
                columns[ref.worksheet_name].add(column)
        rows.append((line, ref, column))
    for line, ref, column in rows:
        if ref and not line.get('ref_header_cell') and len(columns[ref.worksheet_name]) == 1:
            column, = columns[ref.worksheet_name]
        yield line, cells.get((ref.worksheet_name, column + str(ref.physical_row))) if column else None


def _line_references(line, cell):
    if not cell or cell.value_text is None:
        return []
    literal = str(cell_text(cell)).strip()
    refs = []
    for part in literal.splitlines():
        pi, slash, serial = part.strip().rpartition('/')
        pi = pi.strip() if slash else line.get('pi_no')
        if not pi:
            continue
        serial = serial.strip()
        if serial.endswith('（编号重复）'):
            refs.append((pi, None))
        elif re.fullmatch(r'[0-9]+', serial) and number(serial, integer=True):
            refs.append((pi, int(serial)))
    return refs


def _bind_references(values, cells):
    # 按原始商业行查重，分装组件和拆托后只复制结果。
    owners = defaultdict(dict)
    for name, value in values:
        for line, cell in _reference_cells(value['invoice']['lines'], cells[name]):
            refs = _line_references(line, cell)
            line['source_pi_line_no'] = None
            line.pop('_pi_refs', None)
            line.pop('_duplicate_refs', None)
            if not refs:
                continue
            if len(refs) == 1:
                line['pi_no'], line['source_pi_line_no'] = refs[0]
            else:
                line['_pi_refs'] = refs
            for pi, serial in refs:
                if serial:
                    owners[pi, serial][line['source_ref']] = line
    conflicts = []
    for (pi, serial), rows in owners.items():
        if len(rows) < 2:
            continue
        locations = []
        for token, line in rows.items():
            line.setdefault('_duplicate_refs', []).append((pi, serial))
            ref = identity(token)
            locations.append(f'《{ref.source_name}》{ref.worksheet_name} 第 {ref.physical_row} 行')
        conflicts.append(f'{pi}/{serial}：' + '、'.join(locations))
    if conflicts:
        return [{'type':'duplicate_pi_ref', 'reason':'；'.join(conflicts) + '。已标明编号重复，不按这个编号对应。'}]
    return []


def extract(package, service, pi_materials, *, visual_service=None, deadline=None):
    deadline = deadline or time.monotonic()+600
    prompt = Path(__file__).with_name('baseline').joinpath('pi_prompt.txt').read_text(encoding='utf-8') + PI_GUIDANCE
    values, packaging_values, events, reviews, warnings = [], {}, [], [], []
    for material in pi_materials:
        name = material.source_name
        value, _ = local_review.generate(service, prompt, (material,), deadline,
            stage='invoice-pi', evidence=events, effort='low', repair_effort='low')
        value.setdefault('packing_list', {'lines':[]})
        scoped = copy(package)
        scoped._shipping_source_name, scoped._shipping_source_names = name, (name,)
        for row in value.get('invoice',{}).get('lines',[]) + value.get('invoice',{}).get('additional_charges',[]):
            if isinstance(row,dict):
                row['_source_name'] = name
        value = normalize_references(scoped,value)
        for line in value['invoice']['lines']:
            _check_zero(line, package._source_cells[name])
        # The Invoice adapter otherwise retries every unexplained blank header,
        # including a commercial invoice number. In scenario one these optional
        # blanks remain unknown; only concrete source/arithmetic/component doubts
        # require review. This is an applicability notice, not invented evidence.
        notices = value.setdefault('notices', [])
        optional_paths = ['/invoice/'+key for key in HEADERS if not value['invoice'].get(key)]
        optional_paths += [f'/invoice/lines/{i}/po_no' for i,row in enumerate(value['invoice']['lines']) if not row.get('po_no')]
        for path in optional_paths:
            if not any(path in item.get('paths', []) and item.get('reason') for item in notices if isinstance(item,dict)):
                notices.append({'source_name':name, 'paths':[path], 'status':'uncertain',
                    'reason':'本次文种为预出货PI，不消费或补造商业发票号。' if path=='/invoice/invoice_no'
                             else '本源PI识别未确定此可空字段，本次保持空白，不从其他PI补填。'})
        sort_before_review = deepcopy(value.get('pi_sort'))
        # The existing review operates only on this PI and uses its own pricing,
        # component, source-recovery and on-demand visual contract.
        value, evidence = local_review.review(scoped,service,value,(material,),name,deadline,
                                              visual_service=visual_service,reasoning_effort='low')
        reviews.extend(evidence)
        if 'pi_sort' not in value and sort_before_review is not None:
            value['pi_sort'] = sort_before_review
        sort = value.get('pi_sort')
        if isinstance(sort,dict) and sort.get('value') is not None and recognised_sequence(value,name,package._source_cells) is None:
            # A malformed claimed sort key gets one metadata-only source review.
            # Commercial rows and pricing are never replaced by this response.
            sort_prompt = ('PI_SORT_REVIEW：仅核对本份原件PI的排序元数据，返回JSON对象{pi_sort:{value:纯数字序号字符串或null,refs:[{source:精确文件名,sheet:原表名,cell:PI号原单元格}],quote:该格原文,reason:序号语义}}。'
                           'value不能填完整PI号，不按文件名、日期或固定前缀截取；确实无法比较则null。不返回或改动商品、价格、数量。'
                           '\n上次排序元数据：'+json.dumps(sort,ensure_ascii=False))
            response = service.generate_text(local_review.request(sort_prompt,(material,),deadline,'low'))
            try:
                checked = local_review.decode(response)
                if recognised_sequence(checked,name,package._source_cells) is not None:
                    value['pi_sort'] = checked['pi_sort']
            except (ValueError,TypeError):
                pass  # Existing unknown-order notice preserves the source scope.
            events.append({'stage':'preship-pi-sort-review','source':name,
                           'accepted':recognised_sequence(value,name,package._source_cells) is not None})
        original_pi_no=value['invoice'].get('pi_no')
        proposed=[original_pi_no]+[line.get('pi_no') for line in value['invoice']['lines']]
        if any(item is not None and not _pi_literal_in_source(item,name,package._source_cells) for item in proposed):
            identity_prompt=('PI_IDENTITY_REVIEW：仅核对当前PI正文实际写出的完整业务编号，返回JSON对象{pi_no:原完整字符串或null,refs:[{source:精确文件名,sheet:原表名,cell:编号原格}]}。'
                '文件名仅是材料索引，不能把文件名的修订字样补进业务号，也不能裁掉正文实际印出的后缀。正文未给出则null。不返回或改动商品、数量、价格、费用。')
            corrected=None
            with request_diagnostic_context(group_id='preship-pi-identity-review',source_names=(name,)):
                response=service.generate_text(local_review.request(identity_prompt,(material,),deadline,'low'))
            try:
                checked=local_review.decode(response)
                if isinstance(checked.get('refs'),list) and checked['refs'] and _pi_literal_in_source(checked.get('pi_no'),name,package._source_cells,checked['refs']):
                    corrected=checked['pi_no'].strip()
            except (ValueError,TypeError):
                pass
            value['invoice']['pi_no']=corrected
            numbers=value['invoice'].get('pi_numbers') or []
            value['invoice']['pi_numbers']=[corrected if item==original_pi_no else item for item in numbers if item!=original_pi_no or corrected is not None]
            for line in value['invoice']['lines']+value['invoice'].get('additional_charges',[]):
                if line.get('pi_no') is None or not _pi_literal_in_source(line.get('pi_no'),name,package._source_cells):
                    line['pi_no']=corrected
            events.append({'stage':'preship-pi-identity-review','source':name,'accepted':corrected is not None})
            if corrected is None:
                warnings.append({'type':'pi_identity_unverified','reason':'本源PI业务编号未能从正文核验，相关编号留空，不采用文件名补造。','sources':[name]})
        if not value.get('invoice',{}).get('lines'):
            raise InvoicePLValidationError('one selected PI has no usable detail',code='NO_USABLE_RESULT')
        for line in value['invoice']['lines']:
            _check_zero(line, package._source_cells[name])
        value['_preship_review_warnings'] = list(getattr(scoped,'_review_warnings',[]))
        values.append((name, value))
    ordered, notices, sequences = ordered_sources(values,package._source_cells)
    warnings.extend(_bind_references(ordered, package._source_cells))
    for name, value in ordered:
        expanded, source_warnings = components.expand(value, value['_preship_review_warnings'])
        expanded['_preship_review_warnings'] = source_warnings
        packaging_values[name] = expanded
    data, raw, commercial_notices = assemble(package,ordered)
    if any(value.get('_expanded_component_count') for value in packaging_values.values()):
        _, raw, _ = assemble(package,[(name,packaging_values[name]) for name,_ in ordered])
    warnings.extend(notices + commercial_notices)
    images = bind_product_images({'invoice':data},getattr(package,'_source_workbooks',{}))
    return {'invoice':data,'raw_invoice':raw,'images':images,'warnings':warnings,
            'source_order':[name for name,_ in ordered],
            'sequences':sequences,'events':events,'reviews':reviews}


def assemble(package, ordered):
    """Prepare each source before joining, so its pricing layout owns its rows."""
    from datetime import date
    prepared, raw_values, warnings = [], [], []
    for source_index,(name,value) in enumerate(ordered):
        current = deepcopy(value)
        raw_invoice = current['invoice']
        for index,line in enumerate(raw_invoice.get('lines',[])):
            line['_source_name'] = name
            line['_customer_code'] = raw_invoice.get('customer_code')
            line['line_id'] = f'pi-{source_index+1}-line-{index+1}'
            if line.get('pricing_group_id'):
                line['pricing_group_id'] = name + ':' + str(line['pricing_group_id'])
        for charge in raw_invoice.get('additional_charges',[]):
            charge['_source_name'] = name
        current['packing_list'] = {'lines':[]}
        scoped = copy(package)
        scoped._shipping_source_name, scoped._shipping_source_names = name,(name,)
        scoped._review_warnings = list(current.get('_preship_review_warnings',[]))
        # 只隔离清零行对旧计价器分组的影响，输出仍保留原格的单位、币种和费率。
        zero_rows = {i for i, row in enumerate(raw_invoice['lines']) if number(row.get('quantity')) == 0}
        if zero_rows:
            current = deepcopy(current)
            for i in zero_rows:
                current['invoice']['lines'][i].update(quantity_unit=None, currency=None)
        result = prepare(scoped,current,getattr(package,'_document_date',date.today()))['invoice']
        for mark in ('main_mark','side_mark'):
            # Preserve the source block's line breaks; the Invoice adapter's
            # single-line mark presentation is not the PI's content contract.
            result[mark] = raw_invoice[mark].strip() if isinstance(raw_invoice.get(mark),str) and raw_invoice[mark].strip() else None
        for i, (line, original) in enumerate(zip(result['lines'],raw_invoice['lines'])):
            if i in zero_rows:
                line.update(amount='0.00', quantity_unit=original.get('quantity_unit'),
                            currency=original.get('currency') or raw_invoice.get('currency'))
            for key in ('source_pi_line_no', '_pi_refs', '_duplicate_refs', 'factory_short_name'):
                line[key] = original.get(key)
            line['_customer_code'] = raw_invoice.get('customer_code')
            line['bag_fee_applicable'] = original.get('bag_fee_applicable')
            line['label_fee_applicable'] = original.get('label_fee_applicable')
        for charge,original in zip(result['additional_charges'],raw_invoice.get('additional_charges',[])):
            charge['pi_no'] = original.get('pi_no') or raw_invoice.get('pi_no')
        for warning in getattr(scoped,'_run_warnings',[]):
            path = warning.get('path') or ''
            if path.startswith('/packing_list') or path == '/invoice/invoice_no':
                continue
            field = re.fullmatch(r'/invoice/lines/(\d+)/(po_no|factory_code|source_components)', path)
            if field and int(field[1]) in zero_rows:
                continue
            warnings.append(warning)
        prepared.append((name,result))
        raw_values.append((name,raw_invoice))
    first_name, first = prepared[0]
    invoice = deepcopy(first)
    raw = deepcopy(raw_values[0][1])
    invoice['lines'],invoice['additional_charges'] = [],[]
    raw['lines'] = []
    common = ('seller_name','seller_address','customer_name','customer_address','customer_contract_no',
              'delivery_term','main_mark','side_mark','shipped_from','shipped_to','shipped_per','container_no','footer_text','invoice_date')
    differences = []
    for (name,current),(_,source) in zip(prepared,raw_values):
        invoice['lines'].extend(deepcopy(current['lines']))
        invoice['additional_charges'].extend(deepcopy(current['additional_charges']))
        for line in source['lines']:
            if number(line.get('quantity')) == 0:
                continue  # 包装请求、匹配、规划只接收本票有货或数量待核的行。
            record = deepcopy(line)
            # Source-local currency/unit fallback was already resolved before the
            # join; no later source may borrow the first PI's commercial facts.
            result = next(r for r in current['lines'] if r['line_id']==line['line_id'])
            record['currency'] = result.get('currency')
            raw['lines'].append(record)
        if name != first_name:
            changed = [key for key in common if current.get(key) != first.get(key)]
            if changed:
                differences.append({'source':name,'fields':changed,
                                    'selected':{k:first.get(k) for k in changed},
                                    'other':{k:current.get(k) for k in changed}})
    invoice['header_source'] = first_name
    invoice['source_order'] = [name for name,_ in prepared]
    invoice['header_differences'] = differences
    if differences:
        labels = dict(seller_name='卖方名称', seller_address='卖方地址', customer_name='客户名称',
                      customer_address='客户地址', customer_contract_no='客户合同号', delivery_term='交货条款',
                      main_mark='主唛头', side_mark='侧唛头', shipped_from='起运地', shipped_to='目的地',
                      shipped_per='运输方式', container_no='柜号', footer_text='表尾', invoice_date='单据日期')
        fields = list(dict.fromkeys(key for item in differences for key in item['fields']))
        changed_labels = '、'.join(labels[key] for key in fields)
        warnings.append({'reason':f'本批PI的{changed_labels}存在差异；公共信息整体采用排序后首份 {first_name}，其空白保持空白。',
                         'header_source':first_name,'differences':differences})
    units, currencies = defaultdict(list),defaultdict(list)
    for line in invoice['lines']:
        if line['quantity'] == 0:
            continue
        units[line.get('quantity_unit')].append(number(line.get('quantity')))
        currencies[line.get('currency')].append(number(line.get('amount')))
    merchandise = {key:total(values) if key else None for key,values in currencies.items()}
    for charge in invoice['additional_charges']:
        currencies[charge.get('currency')].append(number(charge.get('amount'),signed=True))
    invoice['quantity_totals'] = [{'unit':key,'quantity':total(values) if key else None} for key,values in units.items()]
    invoice['currency_totals'] = [{'currency':key,'merchandise':merchandise.get(key,Decimal(0)),
                                  'amount':total(values) if key else None} for key,values in currencies.items()]
    invoice['total_quantity'] = total(next(iter(units.values()))) if len(units)==1 and None not in units else None
    invoice['mixed_currencies'] = len(currencies)>1 or None in currencies
    if len(currencies)==1 and None not in currencies:
        key = next(iter(currencies))
        invoice['merchandise_total'] = decimal_text(merchandise.get(key,Decimal(0)),2)
        invoice['grand_total'] = decimal_text(total(currencies[key]),2)
    else:
        invoice['merchandise_total'] = invoice['grand_total'] = None
    if len(units)>1 or None in units:
        warnings.append({'type':'mixed_or_unknown_units','unknown_unit':None in units,
                         'reason':'数量按来源单位分别汇总；未注明单位单列说明，不与其他单位相加。'})
    if invoice['mixed_currencies']:
        warnings.append({'type':'mixed_or_unknown_currencies','unknown_currency':None in currencies,
                         'reason':'金额按来源币种分别汇总，不换汇；币种未知的明细保留，受影响完整总金额留空。'})
    return invoice, raw, warnings
