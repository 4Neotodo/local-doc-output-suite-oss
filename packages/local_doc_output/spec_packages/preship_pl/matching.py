"""逐行判定：先用PI限定销售订单，再核对已有PO或由工厂线索唯一确定PO。不使用任何猜测规则。"""
from __future__ import annotations

import re
from collections import defaultdict

from .common import comparable

# 用户可见的原因说明。level: important 必须关注；general 普通缺项；explanation 仅说明。
REASONS = {
    'PI_MISSING': ('important', '本行缺少PI号', '补充本行所属PI号后重新执行；本次未对应采购订单'),
    'PI_AMBIGUOUS': ('important', '本行出现多个不同PI号，无法确定归属', '确认本行所属PI号后重新执行；本次不拆行或任选其一'),
    'PI_NOT_IN_TABLE': ('important', '订单交期管理表中找不到该PI号对应的销售订单', '核对PI号或补充交期管理表后重新执行'),
    'SPLIT_SHIPMENT': ('general', '分批出货的单号，已按同一张订单查订单交期管理表', '不是同一张订单时，请改正PL的PI号后重新执行'),
    'SAME_ORDER_BY_PO': ('important', '箱单与订单交期管理表写的PI号不同，已按采购PO认作同一张单', '请确认两个PI号是同一张单；是则无需处理，不是请改正PL上的采购PO后重新执行'),
    'NO_CLUE': ('general', '本行没有采购PO、工厂简称或工厂代码，无法匹配', '在PL上补写采购PO或工厂简称后重新执行；只凭PI号不会自动填'),
    'PO_MULTI_IN_ROW': ('important', '本行出现多个不同采购PO，无法确定对应关系', '确认本行只对应哪个采购PO；本次保留原内容，不自动拆行或分摊'),
    'PO_NOT_FOUND': ('important', '本行采购PO在该PI范围内的交期管理表中找不到', '请核对采购PO或交期管理表。本次保留原采购PO和备注'),
    'PO_FACTORY_CONFLICT': ('important', '本行已有的工厂信息与交期管理表该采购PO的供应商不一致', '核对工厂简称或采购PO；本次保留原PO与备注，不覆盖'),
    'TABLE_CONFLICT': ('important', '交期管理表中同一PI＋采购PO的供应商记录相互矛盾', '修正交期管理表后重新执行；本次不采用该组记录'),
    'FACTORY_NAME_MISSING': ('general', '采购PO已确定，但交期管理表中该订单的供应商名称为空', '补充交期管理表的供应商名称；本次保留可靠的采购PO，工厂简称留空'),
    'FACTORY_CELL_CONFLICT': ('important', '工厂简称列已有内容与交期管理表该采购PO的供应商不一致', '核对后修正；本次保留原简称，不覆盖'),
    'CODE_NO_BASIS': ('general', '本行只有工厂代码，材料中没有明确的代码与简称对应关系', '补充代码对应说明或直接填写工厂简称；本次不据代码形状猜测'),
    'CODE_CONFLICT': ('important', '工厂代码在材料中对应到不同的工厂简称', '统一代码对应关系后重新执行；本次不挑选其一'),
    'FACTORY_CLUE_CONFLICT': ('important', '本行的工厂简称与工厂代码（或多项工厂线索）指向不同工厂', '核对本行工厂信息；本次不挑选其一，不填采购PO'),
    'NO_MATCH': ('important', '在该PI范围内没有与本行工厂线索对应的采购订单', '核对工厂简称或交期管理表；本次不填采购PO'),
    'MULTI_CANDIDATE': ('important', '在该PI范围内，同一工厂对应多个不同采购PO', '请人工确认本行对应的采购PO；本次不按日期、数量或顺序选择，也不自动拆行'),
    'WRITE_BLOCKED': ('important', '目标单元格不能安全写入（合并、公式、链接、富文本或已被占用）', '处理目标单元格后重新执行；本次保留原内容'),
    'COLUMN_BLOCKED': ('important', '无法在PL右侧确定可写入的采购PO／工厂简称列', '检查PL右侧是否被其他内容占用；本次保留原内容'),
}


class DeliveryIndex:
    """销售订单号＋采购订单号为业务行身份；重复展示的相同事实归一，矛盾事实保留为冲突。"""

    def __init__(self, records):
        self.records = list(records)
        self.by_sales = defaultdict(lambda: defaultdict(list))
        self.display_sales = {}
        for record in self.records:
            self.by_sales[comparable(record.sales)][comparable(record.po)].append(record)
            self.display_sales.setdefault(comparable(record.sales), record.sales)
        self.code_names = defaultdict(dict)
        for record in self.records:
            if record.code and record.supplier:
                self.code_names[comparable(record.code)].setdefault(comparable(record.supplier), record.supplier)

    def scope(self, pi):
        return self.by_sales.get(comparable(pi))

    def split_shipment(self, pi):
        """规格 4.1：PI末尾一到两位数字是分批序号；完整号查不到时，返回去掉序号后查得到的订单号，否则 None。"""
        base = re.fullmatch(r'(.+)-[1-9]\d?', comparable(pi))
        return base.group(1) if base and base.group(1) in self.by_sales else None

    def scope_by_po(self, po):
        """同一张单可能有两个本方号：采购PO在表中只属于一个销售订单时返回该订单范围，否则 None。"""
        owners = [sales for sales, orders in self.by_sales.items() if comparable(po) in orders]
        return owners[0] if len(owners) == 1 else None

    @staticmethod
    def identity(group):
        """Return (po_display, supplier_names {comparable: display}, records, supplier_empty)."""
        names = {}
        for record in group:
            if record.supplier.strip():
                names.setdefault(comparable(record.supplier), record.supplier.strip())
        return group[0].po, names, group, not names


def _distinct(refs):
    seen = {}
    for ref in refs:
        seen.setdefault(comparable(ref.value), ref)
    return list(seen.values())


def _issue(code, **extra):
    level, reason, action = REASONS[code]
    return {'code': code, 'level': level, 'reason': reason, 'action': action, **extra}


def _evidence(group):
    return [{'file': r.file, 'sheet': r.sheet, 'row': r.row, 'sales': r.sales, 'po': r.po, 'supplier': r.supplier}
            for r in group]


def decide_row(row, index, mappings, *, factory_cell_text='', has_ref_cell=True):
    """Return the row decision. 'po_final'/'factory_final' are only set when fully justified."""
    decision = {'row': row.row, 'pi': '', 'pi_refs': [r.cell for r in row.pi],
                'po_existing': [r.value for r in _distinct(row.po)], 'po_final': None, 'po_action': 'none',
                'factory_existing': [], 'factory_final': None, 'factory_action': 'none',
                'issues': [], 'evidence': [], 'code_basis': []}

    pis = _distinct(row.pi)
    if not pis:
        decision['issues'].append(_issue('PI_MISSING'))
        return decision
    if len(pis) > 1:
        decision['issues'].append(_issue('PI_AMBIGUOUS', candidates=[p.value for p in pis]))
        return decision
    pi = pis[0].value
    decision['pi'] = pi
    scope = index.scope(pi)
    if scope is None and (base := index.split_shipment(pi)) is not None:
        scope = index.by_sales[base]
        decision['issues'].append(_issue('SPLIT_SHIPMENT', pi=pi,
                                         reason_detail=f'PL写的是 {pi}，交期管理表写的是 {index.display_sales[base]}'))
    if scope is None:
        # 规格 4.1：PL写明了采购PO、表中没有这个PI时，按采购PO认作同一张单（一张单两个号），并请用户确认。
        pos = _distinct(row.po)
        same = index.scope_by_po(pos[0].value) if len(pos) == 1 else None
        if same is None:
            decision['issues'].append(_issue('PI_NOT_IN_TABLE', pi=pi))
            return decision
        scope = index.by_sales[same]
        decision['issues'].append(_issue('SAME_ORDER_BY_PO', pi=pi, po=pos[0].value,
                                         reason_detail=f'交期管理表中该采购PO的销售订单号是 {index.display_sales[same]}'))

    names = _distinct(row.factory_names)
    codes = _distinct(row.factory_codes)
    cell_text = factory_cell_text.strip()
    clue_names = {comparable(n.value): n.value for n in names}
    if cell_text:
        clue_names.setdefault(comparable(cell_text), cell_text)
    decision['factory_existing'] = list(clue_names.values())

    pos = _distinct(row.po)
    if len(pos) > 1:
        decision['issues'].append(_issue('PO_MULTI_IN_ROW', candidates=[p.value for p in pos]))
        return decision

    # ---- 4.2 已有采购PO：保留，仅取工厂简称 -------------------------------------------------------
    if pos:
        po = pos[0].value
        group = scope.get(comparable(po))
        if not group:
            decision['issues'].append(_issue('PO_NOT_FOUND', pi=pi, po=po))
            return decision
        display_po, supplier_names, records, empty = DeliveryIndex.identity(group)
        decision['evidence'] = _evidence(records)
        if len(supplier_names) > 1:
            decision['issues'].append(_issue('TABLE_CONFLICT', pi=pi, po=po, candidates=list(supplier_names.values())))
            return decision
        decision['po_action'] = 'keep'
        decision['po_final'] = po
        if empty:
            decision['issues'].append(_issue('FACTORY_NAME_MISSING', pi=pi, po=po))
            return decision
        table_key, table_name = next(iter(supplier_names.items()))
        mapped = _mapped_names(codes, index, mappings)
        others = {k: v for k, v in clue_names.items() if k != table_key}
        for code_key, found in mapped['names'].items():
            others.update({k: v for k, v in found.items() if k != table_key})
        if others:
            decision['issues'].append(_issue('PO_FACTORY_CONFLICT', pi=pi, po=po, table=table_name,
                                             candidates=list(others.values())))
            return decision
        decision['code_basis'] = mapped['basis']
        _settle_factory(decision, table_name, cell_text, pi, po)
        return decision

    # ---- 4.3 缺采购PO：用工厂线索在同一PI范围唯一对应 ---------------------------------------------
    mapped = _mapped_names(codes, index, mappings)
    if mapped['conflict']:
        decision['issues'].append(_issue('CODE_CONFLICT', candidates=mapped['conflict']))
        return decision
    for found in mapped['names'].values():
        clue_names.update(found)
    decision['code_basis'] = mapped['basis']
    if not clue_names:
        decision['issues'].append(_issue('CODE_NO_BASIS' if codes else 'NO_CLUE',
                                         codes=[c.value for c in codes]))
        return decision
    if len(clue_names) > 1:
        decision['issues'].append(_issue('FACTORY_CLUE_CONFLICT', candidates=list(clue_names.values())))
        return decision
    key, name = next(iter(clue_names.items()))
    matches, conflicted = [], []
    for po_key, group in scope.items():
        display_po, supplier_names, records, empty = DeliveryIndex.identity(group)
        if key in supplier_names:
            (conflicted if len(supplier_names) > 1 else matches).append((display_po, records))
    if conflicted:
        decision['issues'].append(_issue('TABLE_CONFLICT', pi=pi, candidates=[po for po, _ in conflicted]))
        return decision
    if not matches:
        decision['issues'].append(_issue('NO_MATCH', pi=pi, factory=name))
        return decision
    if len(matches) > 1:
        candidates = [{'po': po, 'rows': _evidence(records)} for po, records in matches]
        decision['issues'].append(_issue('MULTI_CANDIDATE', pi=pi, factory=name, candidates=candidates))
        decision['evidence'] = [e for po, records in matches for e in _evidence(records)]
        return decision
    po, records = matches[0]
    decision['po_action'], decision['po_final'] = 'fill', po
    decision['evidence'] = _evidence(records)
    _settle_factory(decision, records[0].supplier.strip(), cell_text, pi, po)
    return decision


def _mapped_names(codes, index, mappings):
    """Resolve factory codes only through explicit correspondence found in the supplied materials."""
    explicit = defaultdict(dict)
    for item in mappings:
        explicit[comparable(item['code'])].setdefault(comparable(item['name']), item['name'])
    names, conflict, basis, unmapped = {}, [], [], []
    for code in codes:
        key = comparable(code.value)
        known = {**index.code_names.get(key, {}), **explicit.get(key, {})}
        if not known:
            unmapped.append(code.value)
            continue
        if len(known) > 1:
            conflict.extend(known.values())
            continue
        names[key] = dict(known)
        basis.append({'code': code.value, 'name': next(iter(known.values()))})
    return {'names': names, 'conflict': conflict, 'basis': basis, 'unmapped': unmapped}


def _settle_factory(decision, table_name, cell_text, pi, po):
    if cell_text:
        if comparable(cell_text) == comparable(table_name):
            decision['factory_action'], decision['factory_final'] = 'keep', cell_text
        else:
            decision['factory_final'] = None
            decision['issues'].append(_issue('FACTORY_CELL_CONFLICT', pi=pi, po=po, table=table_name,
                                             candidates=[cell_text]))
    else:
        decision['factory_action'], decision['factory_final'] = 'fill', table_name
