"""把核对结果和报关、包装资料的缺项写成工作页提示：哪里有问题、怎么办，别的不写（规格 15.6）。"""
from __future__ import annotations

from collections import OrderedDict
import re

from local_doc_output.phase_b.user_notices import notice
from .business import DISPLAY_LABELS, FIELD_LABELS

FINAL, CUSTOMS, PACKING, REPORT = '最终Invoice和PL（客户）', '最终Invoice和PL（报关）', '客户产品包装基础表更新', 'BL审核报告'

_INTERNAL_LABELS = {
    **DISPLAY_LABELS,
    **FIELD_LABELS,
    'product_master': '报关品名信息表',
    'packaging_master': '打托类型对应表',
    'factory_master': '工厂开票信息表',
    'supplement_scope': '本次补充信息',
    'document_links': '单据对应关系',
    'customs_workbooks': CUSTOMS,
    'final_workbooks': FINAL,
    'review_report': REPORT,
    'packing_handoff': PACKING,
}


def sanitize_user_text(raw) -> str:
    text = str(raw or '').strip()
    if not text:
        return ''
    text = text.replace('字段文字不在所指原单元格中', '这一项没能从原件核实，已留空')
    text = text.replace('P0 · ', '').replace('P0·', '')
    text = re.sub(r'\bP0\b', '', text)
    text = text.replace('single_set', '按唯一一套 Invoice/PL 与 BL 对应')
    text = text.replace('场景四', 'BL审核及最终单据')
    text = text.replace('选择器', '范围声明')
    text = text.replace('待补与冲突', '未完整填报说明')
    text = text.replace('待补', '尚未补齐')
    text = text.replace('失败', '未生成')
    text = text.replace('候选', '待确认结果')
    text = re.sub(r'\bC1\b', '报关明细', text)
    # 替换原样 JSON/字典碎片（如 {'difference': ...} 或 {"sheet":...}）
    text = re.sub(r"\{[^{}]{0,300}\}", '原表位置请见来源', text)
    for eng, chn in sorted(_INTERNAL_LABELS.items(), key=lambda kv: len(kv[0]), reverse=True):
        if eng and any('a' <= c.lower() <= 'z' for c in eng):
            text = re.sub(rf'\b{re.escape(eng)}\b', chn, text)
    text = re.sub(r'\b[a-z]+(?:_[a-z0-9]+)+\b', '相关字段', text)
    text = re.sub(r'[ \t]{2,}', ' ', text).strip()
    return text


def format_row_numbers(row_numbers) -> str:
    nums = sorted({int(n) for n in row_numbers if isinstance(n, int) and n > 0})
    if not nums:
        return ''
    ranges = []
    start = end = nums[0]
    for n in nums[1:]:
        if n == end + 1:
            end = n
        else:
            ranges.append(f'{start}' if start == end else f'{start}–{end}')
            start = end = n
    ranges.append(f'{start}' if start == end else f'{start}–{end}')
    joined = '、'.join(ranges)
    return f'第 {joined} 行' if len(nums) == 1 else f'第 {joined} 行（共 {len(nums)} 行）'


def user_notice(title, lines, *, tag='', level='general', category='identity', group_key=None):
    """工作页的一条提示。lines 是已经写好的几行话；没有内容的行不显示。"""
    item = notice(level=level, category=category, kind='info', title=title,
                  message='\n'.join(line for line in lines if line), group_key=group_key)
    return {**item, 'tag': tag} if tag else item


_CATEGORY = {'毛重': 'weight_volume', '体积': 'weight_volume', '数量': 'quantity', 'file': 'recognition'}
_SERIOUS = {'relation', 'file', '数量', '毛重', 'cargo', 'container_seal'}


def review_notices(result):
    """审核结果里要使用者看的两类：有问题的、没能核对的。说法与审核报告相同。"""
    items = []
    for row in result['problems']:
        items.append(user_notice(row['item'].replace('\n', '，'), [
            row['left'].replace('\n', ' '), *row['right'].split('\n'),
            '在哪里：' + row['where'].replace('\n', '；') if row['where'] else '', '怎么办：' + row['action']],
            tag='问题', level='important', category=_CATEGORY.get(row['key'], 'identity')))
    for row in result['todo']:
        items.append(user_notice(row['item'].replace('\n', '，'), [
            '提单写的：' + row['left'].replace('\n', ' ') if row['left'] else '', *row['why'].split('\n'), '怎么办：' + row['action']],
            tag='没能核对', level='important' if row['key'] in _SERIOUS else 'general',
            category=_CATEGORY.get(row['key'], 'identity')))
    return items


def change_notice(result):
    """没有选审核报告时，在工作页说明按提单改了什么。"""
    if not result['changes']:
        return []
    return [user_notice('按提单改了表头', [
        f"{row['where']}：{row['old']} → {row['new']}" + (f"。{row['note']}" if row['note'] else '') for row in result['changes']],
        tag='说明')]


# 报关明细“待补与冲突”里记的是程序用语；这里换成使用者看得懂的原因，写不出对使用者有用的话就留空。
_PRICE_BASIS = '这次没有看出该用销售价还是采购价'
_UNREAD_PRICE = {'销售': '发票上这行货的金额或币种没有读出来',
                 '采购含税原币': '采购订单上这行货的金额或币种没有读出来',
                 '已确认目标币': '报关金额或币种没有读出来'}
_RETRY_C1 = '请重新处理一次；还是没有的，保存后在《报关明细交换》里直接补。'
_SHARED_PRICE = '几行货合在一起计价，币种或该用哪种价没有定下来'
_REASONS = tuple((re.compile(pattern), plain) for pattern, plain in (
    (r'采购订单 (.+?) 在本次所用的采购订单文件夹里有多个内容不同的版本（(.+?)）', r'采购订单 \1 有几份内容不同的文件（\2），一份都没有用，请把有效的那份放进“采购订单（手动）”'),
    (r'指向多张采购订单（(.+?)）', r'对应到不止一张采购订单（\1），没有采用'),
    (r'本行指向的采购订单 (.+?) 在本次所用', r'采购订单 \1 不在文件夹里'),
    (r'本行所写的采购 PO 号在本次所用', '采购单号没有找到对应的采购订单文件'),
    (r'选单未完成', '采购订单没有查完'),
    (r'未能确定本行对应哪一张', '看不出对应哪张采购订单'),
    (r'对应到多份采购单|没有唯一的采购PO', '能对上的采购订单不止一张，没有采用'),
    (r'与已关联采购资料不一致', '箱单写的采购单号和采购订单上的不一样'),
    (r'与已关联工厂资料不一致', '箱单写的工厂和资料里的不一样'),
    (r'工厂记录冲突|工厂.*多个不同的来源值', '几份资料写的工厂不一样'),
    (r'(?:采购PO号|po_number)\s*有多个不同的来源值', '几份资料写的采购单号不一样'),
    (r'缺少唯一PI|缺少工厂简称|采购PO待补|采购PO尚未补齐', '箱单没有写采购单号，也查不到'),
    (r'工厂简称待补|工厂简称尚未补齐', '箱单和采购订单都没有写工厂'),
    (r'引用未绑定|来源尚未确认|未采用$|覆盖本行的合并格', '箱单上的采购单号或工厂没有读准'),
    (r'引用与型号矛盾|二者矛盾', '箱单写的 PI 号和型号，在 Invoice 上不是同一行'),
    (r'按型号兜底对应采购单', '箱单没有写采购单号，是按型号找的采购订单'),
    (r'关系识别未关联该行', '箱单写的 PI 行号在 Invoice 上有，这次没有对上'),
    (r'按型号兜底', '箱单没有写能对上的 PI 行号，是按型号找的 Invoice 行'),
    (r'产品单位“?([^”与（]*)”?(?:（未取得）)?与报关单位“?([^”是不]+)”?(?:不是|是否)', r'\1|\2'),
    (r'不是纯数字|not an original number', '原件那一格不是纯数字，可能带了单位或币种'),
    (r'多个来源不一致|来源值不一致|依据不一致|原件数值冲突|口径不一致', '几处写的不一样，没有采用'),
    (r'主档原记录待复核', '报关品名信息表里有几条相近的，不确定是哪一条'),
    (r'币种或金额口径未统一', _SHARED_PRICE),
    (r'归属或数量未闭合|出货数量不同', '计价的数量和这次出货的数量对不上'),
    (r'缺少可核的单价', '没有找到可用的单价'),
    (r'没有金额事实', '找到的那一行没有写金额'),
    (r'采购对应未决', '还没有确定是哪张采购订单，采购价没有采用'),
    (r'已确认的目标金额', '没有找到已经确认的报关金额'),
    (r'金额依据或币种未确定', _PRICE_BASIS),
    (r'共享计价范围|金额覆盖关系', '看不出金额对应哪几行货'),
    (r'跨展示区块', ''),
))
_VAGUE = ('未取得', '未提供此数值')  # 只说没有取到，没有别的可告诉使用者的。
_PALLET_FIELDS = {'包装组托数': '托数', '包装组净重kg': '净重', '包装组毛重kg': '毛重', '包装组材积m3': '材积'}
_PALLET = {'包装组', '包装组口径', *_PALLET_FIELDS}
_LINKS = {'采购引用', '行对应'}
_SAME_ORDER = re.compile(r'^订单交期管理表里没有 .+，按同一张订单 .+ 处理$')
_PRODUCT = {'报关品名', '报关单位', '报关数量', '海关编码', '材质', '用途', '货源地'}
# 规格 15.3 定为“重要”的栏目；一条提示里有其中一栏就是重要，只有别的栏目时是一般。
_IMPORTANT = _PRODUCT | {'工厂代码', '工厂简称', '产品数量', '产品单位', '箱数', '报关金额', '币种', '金额口径', '金额作用范围', '品牌状态'}
_NO_FILE = ('不在文件夹里', '没有找到对应的采购订单文件')


def _reason(raw):
    for pattern, plain in _REASONS:
        found = pattern.search(raw)
        if found:
            plain = found.expand(plain)
            if '|' in plain:
                product, customs = plain.split('|')
                return (f'箱单的单位是 {product}，报关单位是 {customs}，不能直接换算' if product and product != '未取得'
                        else f'箱单没有写数量单位，不能换算成 {customs}')
            return plain
    return '' if any(mark in raw for mark in _VAGUE) else sanitize_user_text(raw).rstrip('。')


def _spots(name, found):
    """{(表, 行): …} 归并成“第 8–12 行：…”。"""
    grouped = OrderedDict()
    for (sheet, number), words in found.items():
        grouped.setdefault((sheet, tuple(words)), []).append(number)
    several = len({sheet for sheet, _ in grouped}) > 1
    return [(f'“{sheet}”表' if several else '') + (format_row_numbers(numbers) or '有几行') + (f'：{"；".join(words)}' if any(words) else '')
            for (sheet, words), numbers in grouped.items()]


def _card(title, name, lines, fix, *, level='general', category='supplement', tag='报关资料', limit=8):
    more = [f'……另有 {len(lines) - limit} 处，见《报关明细交换》的“待补与冲突”列。'] if len(lines) > limit else []
    return user_notice(title, [f'箱单《{name}》', *lines[:limit], *more, '怎么办：' + fix], tag=tag, level=level, category=category)


def unread_columns_notice(source_name, gaps):
    """箱单里有内容、这次却没有读出来的列。"""
    by_sheet = OrderedDict()
    for gap in gaps:
        by_sheet.setdefault(gap.sheet, []).append(gap.column)
    return _card('箱单有几列这次没有读出来', source_name, [f'“{sheet}”表 {"、".join(columns)} 列' for sheet, columns in by_sheet.items()],
                 '请重新处理一次；还是没有的，保存后在《报关明细交换》里直接补。和报关没有关系的列不用管。')


def c1_pending_notices(source_name, rows, *, materials=None, unpriced=None, unread=False, usable_purchases=()):
    """报关明细还缺什么，一类一条。materials 是本次有文件的资料；为 None 时不判断是不是没放。

    unread：箱单有几列这次没有读出来，缺的数可能就在里面，不能说成箱单没有写。"""
    blank, check, link, amount, split, pallet, brand, unmatched, batches = (OrderedDict() for _ in range(9))
    absent, serious = OrderedDict(), set()
    ref_problems, supplements = {}, {}
    numbered = False
    retry_amount = False
    pallet_reason = '这次没有读出来' if unread else '箱单没有写，或看不出哪几行拼成一托'
    no_price = None if unpriced is None else {(r.get('PL工作表'), r.get('PL行号')) for r in unpriced}
    gone = lambda *ids: materials is not None and not set(ids) & set(materials)
    for row in rows:
        if row.get('产品数量') == 0:
            continue
        at = (row.get('PL工作表') or '', row.get('PL行号'))
        if row.get('_fixed_ref') or row.get('_ref_supplement') or row.get('_ref_problem'):
            numbered = True
        if reason := row.get('_ref_problem'):
            ref_problems[at] = (reason,)
        elif name := row.get('_ref_supplement'):
            supplements[at] = (f'来源编号补自《{name}》',)
        notes = OrderedDict()
        for part in str(row.get('待补与冲突') or '').split('；'):
            field, _, raw = part.partition(':')
            if raw.strip():
                notes.setdefault(field.strip(), []).append(raw.strip())
        empty, product = [], []
        unnamed = '报关品名' in notes and row.get('报关品名') in (None, '') and not any(map(_reason, notes['报关品名']))
        for field, raws in notes.items():
            filled = row.get(field) not in (None, '')
            reasons = dict.fromkeys(filter(None, map(_reason, raws)))
            if field == '报关金额' and _PRICE_BASIS in reasons:
                reasons.pop(_SHARED_PRICE, None)
                if row.get('金额口径') and not row.get('金额作用范围'):
                    reasons.pop(_PRICE_BASIS)
            why = '；'.join(reasons)
            if field == '来源引用' and at in ref_problems:
                continue
            if field in _PALLET:
                if at not in pallet:
                    pallet[at] = [label for key, label in _PALLET_FIELDS.items() if row.get(key) in (None, '')]
            elif field in {'品牌状态', '品牌名称'}:
                brand[at] = ('有品牌标志，名称没有认清' if row.get('品牌状态') == '行有logo' else '看不出有没有品牌',)
                serious.update({'brand'} if field in _IMPORTANT else ())
            elif field in _LINKS:
                if at in ref_problems:
                    continue
                batches.setdefault(at, []).extend(raw for raw in raws if _SAME_ORDER.match(raw))
                raws = [raw for raw in raws if not _SAME_ORDER.match(raw)]
                if field == '采购引用' and at in usable_purchases:
                    # 描述位置未采用不影响已确认的采购对应，仍保留在原行的“待补与冲突”。
                    raws = [raw for raw in raws if not (raw.startswith('描述组块：') and raw.endswith('未采用'))]
                if not raws or field == '采购引用' and gone('purchase_orders', 'purchase_orders_manual'):
                    continue
                # 一行可能记了好几条，只说最能指明怎么改的那条。
                rank = [n for raw in raws for n, (pattern, _) in enumerate(_REASONS) if pattern.search(raw)]
                best = next((raw for raw in raws if rank and _REASONS[min(rank)][0].search(raw)), raws[0])
                link.setdefault(at, []).append(_reason(best) or '没有对上')
            elif field == '报关金额':
                if filled and any('跨展示区块' in raw for raw in raws):
                    split[at] = ('',)
                if not filled and (no_price is None or at in no_price):
                    if _PRICE_BASIS in reasons and row.get('金额作用范围') and row.get('金额口径') in _UNREAD_PRICE:
                        why = why.replace(_PRICE_BASIS, _UNREAD_PRICE[row['金额口径']])
                        retry_amount = True
                    amount[at] = (why or '没有找到金额',)
            elif field == '报关型号' and filled:
                if gone('purchase_orders', 'purchase_orders_manual'):
                    absent.setdefault('采购订单', ([], []))[0].append(at)
                else:
                    check.setdefault(at, []).append('报关型号用的是箱单上的客户型号，没有和采购订单核对过')
            elif filled:
                serious.update({'check'} if field in _IMPORTANT else ())
                check.setdefault(at, []).append(f'{field}{"：" + why if why else ""}')
            elif field in _PRODUCT and not why and gone('customs_master'):
                product.append(field)
            elif field in _PRODUCT and not why and unnamed and materials is not None:
                unmatched.setdefault(at, []).append(field)
            elif field in {'工厂简称', '工厂代码'} and gone('factory_master'):
                absent.setdefault('工厂开票信息表', ([], []))[0].append(at)
            elif field == '包装方式' and gone('packing_terms'):
                absent.setdefault('打托类型对应表', ([], []))[0].append(at)
            else:
                serious.update({'blank'} if field in _IMPORTANT else ())
                if why:
                    blank.setdefault(at, []).append(f'{field}（{why}）')
                else:
                    empty.append(field)
        if product:
            places, fields = absent.setdefault('报关品名信息表', ([], []))
            places.append(at)
            fields.extend(field for field in product if field not in fields)
        if empty:
            blank.setdefault(at, []).insert(0, '、'.join(empty))
    fill = '保存后在《报关明细交换》里直接补，或补齐资料后重新处理。'
    items = []
    if ref_problems:
        items.append(_card('请核对来源编号和供货明细', source_name, _spots(source_name, ref_problems),
                           '请对照发票、箱单和采购订单，核对这些行的货品和本次供货数量。', level='important'))
    if supplements:
        items.append(_card('已补入来源编号', source_name, _spots(source_name, supplements),
                           '请按所列文件核对这些行的来源。'))
    if amount:
        items.append(_card(f'{len(amount)} 行没有报关金额，合计不完整', source_name, _spots(source_name, amount), _RETRY_C1 if retry_amount else fill,
                           level='important', category='amount'))
    effects = {'工厂开票信息表': '工厂简称没有填', '打托类型对应表': '包装方式没有填',
               '采购订单': '报关型号先用了箱单上的客户型号，没有核对；按采购价报关的也没有金额'}
    for name in ('报关品名信息表', '工厂开票信息表', '打托类型对应表', '采购订单'):
        if name not in absent:
            continue
        places, fields = absent[name]
        said = effects.get(name) or '、'.join(fields) + '没有填'
        items.append(_card(f'没有放{name}', source_name, _spots(source_name, {at: (said,) for at in places}),
                           f'放入{name}后重新处理，或保存后在《报关明细交换》里直接补。', tag='缺资料',
                           level='general' if name == '打托类型对应表' else 'important'))
    if unmatched:
        items.append(_card('有几行货在报关品名信息表里没有对上', source_name,
                           [line + '没有填' for line in _spots(source_name, {at: ('、'.join(fields),) for at, fields in unmatched.items()})],
                           '请在报关品名信息表里补上这种货（工厂和品名要写全），再重新处理；或保存后在《报关明细交换》里直接补。', level='important'))
    if blank:
        items.append(_card('有几栏没有填', source_name, _spots(source_name, blank), fill, level='important' if 'blank' in serious else 'general'))
    if split:
        items.append(_card('几行货合在一起计价，没有拆开', source_name, _spots(source_name, split),
                           '不同的货，请在《报关明细交换》里写明每种多少钱；其实是同一种货的不用拆。', level='important', category='amount'))
    if link:
        # 手动文件夹有文件时不看自动导入的文件夹；不说明的话，使用者会以为那边的采购订单也找过了（规格 17.5）。
        only_manual = 'purchase_orders_manual' in (materials or ()) and any(mark in word for words in link.values() for word in words for mark in _NO_FILE)
        items.append(_card('有几行没有对上采购订单或 Invoice', source_name,
                           _spots(source_name, {at: tuple(dict.fromkeys(words)) for at, words in link.items()}),
                           ('请核对这些行的来源 PI、供货工厂和对应单据。' if numbered else
                            '请核对这几行；箱单没有写采购单号的，补上后重新处理会更准。') + (
                               '这次只看了“采购订单（手动）”，没有看“采购订单”文件夹；文件在那边的，请把它也放进“采购订单（手动）”，或清空手动文件夹，再重新处理。'
                               if only_manual else '')))
    if any(batches.values()):
        items.append(_card('有几行按同一张订单找到了采购单号', source_name, _spots(source_name, {at: said for at, said in batches.items() if said}),
                           '不是同一张订单的，请核对交期表和本次采购订单，再重新处理。' if numbered else
                           '不是同一张订单的，请在箱单上写明采购单号，再重新处理。'))
    if check:
        items.append(_card('有几处请核对', source_name, _spots(source_name, check), '不对的在《报关明细交换》里直接改。',
                           level='important' if 'check' in serious else 'general'))
    if pallet:
        missing = {label for labels in pallet.values() for label in labels}
        title = '、'.join(label for label in _PALLET_FIELDS.values() if not missing or label in missing)
        details = {at: (f'{"、".join(labels)}（{pallet_reason}）' if labels else pallet_reason,)
                   for at, labels in pallet.items()}
        items.append(_card(title + '没有填全', source_name, _spots(source_name, details),
                           _RETRY_C1 if unread else fill, level='important', category='weight_volume'))
    if brand:
        items.append(_card('品牌没有填', source_name, _spots(source_name, brand), fill,
                           level='important' if 'brand' in serious else 'general'))
    return items


def packing_notice(messages):
    """包装资料里没有写全的，合成一条。"""
    grouped, whole = OrderedDict(), []
    for message in messages:
        found = re.fullmatch(r'(.+?) / (.+)!(\d+)：(.*)', message, re.S)
        if not found:
            whole.append(message.rstrip('。') + '。')
            continue
        name, sheet, number, said = found.groups()
        if '重复' in said:
            continue
        lacking = re.match(r'(?:同一托内的货物信息不一致，)?(?:该整托的)?(.+?) ?待补', said)
        plain = ('几个型号拼在一托，没有写进去' if '混托' in said else
                 f'{lacking[1].replace("单箱的", "").replace("单型号整托的", "").replace("来源单据号", "Invoice 号")}没有填' if lacking else
                 'Invoice 号没有填' if '单号不唯一' in said else '没有读到能用的包装数据')
        grouped.setdefault((name, sheet, '整托的' if lacking and '整托' in lacking[1] else '', plain), []).append(int(number))
    # 同样几行缺的几栏并成一句；只有一份箱单时文件名只写一次。
    merged = OrderedDict()
    for (name, sheet, kind, plain), numbers in grouped.items():
        lack = plain.endswith('没有填')
        merged.setdefault((name, sheet, tuple(numbers), lack, kind), []).append(plain.removesuffix('没有填') if lack else plain)
    # 已经逐栏写明缺什么的行，不再另写一句“没有读到能用的包装数据”。
    told = {(name, sheet, number) for name, sheet, numbers, lack, _ in merged if lack for number in numbers}
    for key in [key for key, words in merged.items() if words == ['没有读到能用的包装数据']
                and all((key[0], key[1], number) in told for number in key[2])]:
        del merged[key]
    names = {name for name, *_ in merged} | {line.split('：', 1)[0] for line in whole if '：' in line}
    single = len(names) == 1
    lines = [(line.split('：', 1)[1] if single and '：' in line else line).split('，已留空。')[0].rstrip('。') + '。' for line in whole] + [
        ('' if single else f'《{name}》') + f'“{sheet}”表{format_row_numbers(numbers)}：{kind}{"、".join(words)}{"没有填" if lack else ""}。'
        for (name, sheet, numbers, lack, kind), words in merged.items()]
    if not lines:
        return []
    if single:
        lines.insert(0, f'箱单《{next(iter(names))}》')
    more = [f'……另有 {len(lines) - 10} 处。'] if len(lines) > 10 else []
    fixes = []
    if whole:
        fixes.append('客户代码、名称：存入客户产品包装基础表后，在“待确认与导入记录”的“身份确认”表里补填。')
    if merged:
        fixes.append('包装数据：请重新处理一次；箱单没有写的，在箱单上补好再处理。')
    return [user_notice('包装资料有几处没有写全', [*lines[:10], *more, '怎么办：' + '\n'.join(fixes)],
                        tag='包装资料', category='weight_volume')]


def prioritize_notices(value):
    value['items'].sort(key=lambda item: {'important': 0, 'general': 1}.get(item.get('level'), 2))
