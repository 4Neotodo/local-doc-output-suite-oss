"""Normal installed-package entry for R1 review + original-workbook completion."""
from __future__ import annotations

import hashlib
import re
from collections import defaultdict
from pathlib import Path
from time import monotonic

from local_doc_output.ai_structuring import safe_failure_diagnostic
from local_doc_output.phase_b.user_notices import plain_report, render_text
from local_doc_output.phase_b.runtime import (
    CandidateArtifact, PackageExecutionResult, MULTI_FILE_DELIVERABLES_CAPABILITY,
)
from local_doc_output.phase_b.materials import CONTENT_POLICY_CAPABILITIES
from .business import review_documents, relation_feedback, row_relation_feedback
from .procurement import needs_delivery, resolve_procurement, _can_lookup, _facts
from .po_selection import AUTO_SLOT, MANUAL_ONLY_NOTE, MANUAL_SLOT, PO_SLOTS, Candidate, select_purchase_orders, reference_groups
from .packing_handoff import write_handoff
from .exchange_data import customs_rows, DETAIL_SHEET, HEADER_SHEET
from .exchange_sources import bound_rows, header_values
from .exchange_workbook import visible_plan, write_exchange
from .guards import c1_field_states, unclaimed_invoice_amounts, unpriced_rows
from .findings import build_findings, merge_unread
from .notice_adapter import (
    CUSTOMS, FINAL, PACKING, REPORT, c1_pending_notices, change_notice, format_row_numbers, packing_notice,
    prioritize_notices, review_notices, unread_columns_notice, user_notice,
)
from .evidence import Source, text
from .recognition import (
    KNOWN_ROLES, NOTICE_QUANTITY_BASIS_FIELDS, initial_material, recognition_policy, relate_documents,
    resolve_template_plans, unread_measures, _review_material,
)
from .routing import recognize_sources
from .workbooks import complete_workbook, write_report


SPEC_VERSION = 'v1.1'
PURPOSES = {
    'review_report': REPORT, 'final_workbooks': FINAL, 'customs_workbooks': CUSTOMS, 'packing_handoff': PACKING,
}
REPORT_NAME = 'BL审核报告.xlsx'
PACKING_NAME = '客户产品包装基础表更新.xlsx'
OPEN_AGAIN = '请确认文件能正常打开，再重新处理。'
GOODS_UNREAD = ('这次没有读出货物行。', '请重新处理一次；还是没有的，请打开箱单看有没有货物明细。')
DRAFTS_UNREAD = ('Invoice 或箱单没有读成。', '先按上面的办法把文件读成，再重新处理。')
EDIT = '保存后在《报关明细交换》里'


def unique_snapshots(snapshots):
    seen = {}
    selected, aliases = [], []
    for snapshot in snapshots:
        if snapshot.sha256 in seen:
            aliases.append((snapshot, seen[snapshot.sha256]))
        else:
            seen[snapshot.sha256] = snapshot
            selected.append(snapshot)
    return selected, aliases


def relation_templates(documents, sources, purposes):
    """Original template context is needed only for a possible BL header update."""
    if not (set(purposes) & {'final_workbooks', 'customs_workbooks'} and
            any(doc.get('role') == 'bl' for doc in documents)):
        return ()
    selected = {doc['source_id'] for doc in documents if doc.get('role') in {'invoice', 'pl'}}
    return tuple(initial_material(sources[ident]) for ident in sorted(selected))


def relation_visuals(requests, documents, sources, visual_service):
    by_id = {doc['id']: doc for doc in documents}
    selected, issues, materials = defaultdict(list), [], []
    for request in requests:
        doc = by_id.get(request.get('document_id'))
        if doc is None or doc.get('role') not in {'invoice', 'pl'}:
            issues.append('模板视觉请求未定位到本批原Invoice/PL；相应落点仍待确认。')
            continue
        selected[doc['source_id']].append(request)
    for ident, queries in selected.items():
        source = sources[ident]
        try:
            material = _review_material(source, queries, visual_service)
            source.c1_reviewed_images.update((img.worksheet_name, img.page_number) for img in material.images
                                             if img.source_sha256 == source.snapshot.sha256)
            materials.append(material)
        except (ValueError, KeyError, TypeError, RuntimeError, OSError) as error:
            issues.append(source.name + ' 模板原图未取得（' + type(error).__name__ + '），相应落点仍待确认。')
    return tuple(materials), issues


def _customs_quantity_basis_notices(source, documents, sources, logical):
    """检查出货通知申报件数单位与报关明细的报关单位/数量口径是否一致（C5）。"""
    if not logical:
        return []
    declared_items = []
    for doc in documents:
        if doc.get('role') != 'shipping_notice':
            continue
        fields = doc.get('fields') or {}
        src = sources.get(doc['source_id'])
        if src is None:
            continue
        for key in NOTICE_QUANTITY_BASIS_FIELDS:
            item = fields.get(key)
            if not item:
                continue
            try:
                val, loc = src.field_value(item, sheet=doc.get('sheet'), label='报关件数口径')
            except (ValueError, KeyError, TypeError):
                continue
            if val:
                declared_items.append((doc, val, loc))
    if not declared_items:
        return []
    c_units = sorted({str(r.get('报关单位') or '').strip() for r in logical if r.get('报关单位')})
    if not c_units:
        return []
    for _, declared, _ in declared_items:
        norm = declared.casefold()
        unit_matches = any(u.casefold() in norm for u in c_units)
        mentions_pkg = any(k in norm for k in ('箱', '托', '纸箱', '托盘', 'carton', 'pallet', 'pkg'))
        if unit_matches or not mentions_pkg:
            continue
        has_qty_diff = any(r.get('报关数量') != r.get('箱数') for r in logical if r.get('报关数量') is not None)
        if not has_qty_diff and all(u in {'箱', '托', '件'} for u in c_units):
            continue
        used = '、'.join(c_units)
        return [user_notice('报关数量的单位和出货通知不一样', [
            f'出货通知写的是“{declared}”，箱单《{source.name}》这次按“{used}”填。',
            f'怎么办：按{used}报关就不用改；要按箱或托报关，请{EDIT}改“报关单位”和“报关数量”。'],
            tag='报关资料', level='important', category='quantity')]
    return []


def _unclaimed_amount_notice(count, places):
    return user_notice(f'Invoice 有 {count} 行金额没有算进报关金额', [
        *(f'《{name}》“{sheet}”表{format_row_numbers(numbers)}' for (name, sheet), numbers in places.items()),
        '这次没有和箱单上的货对上，报关金额合计会少这些。',
        f'怎么办：请核对箱单有没有漏货；没有漏的，请重新处理一次，或{EDIT}补金额。'],
        tag='报关资料', level='important', category='amount')


def _purchase_price_notices(source, logical):
    """按采购含税价报关的货，这里只填原币，由报关文件功能换汇。"""
    rows = [r for r in logical if r.get('金额口径') == '采购含税原币' and r.get('报关金额') not in (None, '')]
    if not rows or any(r.get('_price_conflict') for r in logical):
        return []  # 跨行错价已提示核对，不能再将其余行的小计说成“不用改”的总额。
    totals = {}
    for row in rows:
        currency = str(row.get('币种') or 'RMB').strip()
        totals[currency] = totals.get(currency, 0) + row['报关金额']
    factories = '、'.join(sorted({str(r.get('工厂简称') or '').strip() for r in rows if r.get('工厂简称')}))
    where = format_row_numbers([r.get('PL行号') for r in rows])
    return [user_notice('有货按采购价报关，金额还没有换成外币', [
        f'箱单《{source.name}》{where}{f"（{factories}）" if factories else ""}：合计 {"、".join(f"{k} {v}" for k, v in totals.items())}。',
        '怎么办：不用改，用“报关文件输出”功能时会自动换汇。'], tag='报关资料', category='amount')]


# 资料放在别的文件夹里、但已经读出来的，不能再说没有放。
MASTER_FOLDERS = {'product_master': 'customs_master', 'factory_master': 'factory_master',
                  'packaging_master': 'packing_terms', 'purchase_order': 'purchase_orders'}
MAIN_FOLDERS = {'invoice': ('Invoice', 'drafts_and_bl'), 'pl': ('箱单', 'drafts_and_bl'), 'bl': ('提单', 'draft_bl')}


def _misplaced_notice(name, roles, outcome, folders):
    roles = [role for role in MAIN_FOLDERS if role in roles]
    kinds = '和'.join(MAIN_FOLDERS[role][0] for role in roles).replace('Invoice和', ' Invoice 和')
    gap = ' ' if kinds == 'Invoice' else ''
    kinds = gap + kinds
    right = '、'.join(dict.fromkeys(f'“{folders[MAIN_FOLDERS[role][1]]}”' for role in roles))
    here = f'它是{kinds}，却放在“{folders["customer_and_scope"]}”里。'
    if outcome == 'used':
        level, title = 'general', f'《{name}》放错了文件夹'
        lines = [here + f'这次已按{kinds}{gap}处理。', f'怎么办：下次请放进{right}；不是这一批的请移走，再重新处理。']
    elif outcome == 'unread':
        level, title = 'important', f'《{name}》放错了文件夹，没有用上'
        lines = [here + f'按{kinds}{gap}重新读了一次，没有读成。', f'怎么办：请移到{right}后重新处理。']
    else:
        level, title = 'important', f'《{name}》这次没有用'
        lines = [here + f'{right}里已经有同类单据，这份没有用。', f'怎么办：也属于这一批的，请移到{right}后重新处理；不是就不用管。']
    return user_notice(title, lines, tag='放错位置', level=level)


def _unidentified(documents, sources, unread, not_read):
    """放在单据文件夹里、也读了，却没认出是哪种单据的文件哪里都用不上，不能当成“没有放”。"""
    kinds, known = {}, {item['name'] for item in unread}
    for doc in documents:
        kinds.setdefault(doc['source_id'], set()).add(doc['role'])
    for source in sources.values():
        folder = source.snapshot.material_id
        what = {'draft_bl': '提单', 'drafts_and_bl': 'Invoice、箱单还是提单'}.get(folder)
        if what and source.name not in known and not kinds.get(source.source_id, set()) & (KNOWN_ROLES - {'other'}):
            not_read(source.name, folder, f'没有认出是不是{what}。' if folder == 'draft_bl' else f'没有认出是{what}。',
                     '是这一批的，请重新处理一次；不是，请移走。')


def _unread_measures(review):
    """提单或箱单的毛重、体积没有读到时，使用者必须知道这一项没有核对，或者对照的不是箱单。"""
    notices = []
    if not any(d.get('role') == 'bl' for d in review.documents.values()):
        return notices
    for source in review.sources.values():
        documents = [d for d in review.documents.values() if d.get('source_id') == source.source_id]
        for role, name, other in (('bl', '提单', '箱单'), ('pl', '箱单', '提单')):
            missing = unread_measures(documents, role)
            if not missing:
                continue
            if role == 'bl' and missing == ['体积']:
                # 提单可以不写体积，只在工作页提醒，不计入报告的未核对项。
                notices.append(user_notice('提单的体积没有核对', [f'没有从提单《{source.name}》读到体积。',
                    '怎么办：提单写了体积的，请自己和箱单对一下；没有写的不用管。'],
                    tag='没能核对', category='weight_volume'))
                review.note('审核范围', source.name, '体积', '没有从这份提单读到体积，体积没有核对')
                continue
            names = '、'.join(missing)
            instead = '，这次是拿 Invoice 或出货通知上的数和提单比的' if role == 'pl' else ''
            review.todos.append(dict(item=f'{name}的{names}', left='', key='毛重', missing='',
                why=f'没有从{name}《{source.name}》读到{names}{instead}。',
                action=f'请打开{name}看一下：写了{names}的，自己和{other}对一下，或重新处理一次；没有写的不用管。'))
            review.note('审核范围', source.name, names, f'没有从这份{name}读到{names}{instead}')
    return notices


def _review_record(review):
    """逐项核对的完整过程，只进处理记录。"""
    plain = lambda row: {key: str(value) for key, value in row.items() if not key.startswith('_') and value not in (None, '')}
    return dict(details=[plain(row) for row in review.details], updates=[plain(row) for row in review.updates],
                recognition_notes=list(review.recognition_notes), ungrouped=list(review.ungrouped))


class BLFinalDocsPackage:
    def __init__(self, descriptor):
        self.descriptor = descriptor

    def required_material_content(self, *, material_snapshots, state_bytes, workspace):
        # No cross-run ledger: a changed BL/shipping notice must be reviewed on
        # the next explicit run. Same-byte duplicates are removed before views.
        selected, _ = unique_snapshots(material_snapshots)
        return frozenset((s.material_id, s.source_name) for s in selected if s.content_view.error_code is None)

    def describe_failure(self, error):
        return getattr(error, 'package_user_message', '本次处理未完成。请查看本次报告，或到技术维护页下载处理记录。')

    def execute(self, context):
        started = monotonic()
        options = context.services.services.get('run.declared-options', {'review_report': 'yes', 'final_workbooks': 'yes'})
        purposes = {key for key in PURPOSES if options.get(key) == 'yes'}
        if not purposes:
            raise ValueError('请至少选择一个输出目的。')
        selected, aliases = unique_snapshots(context.material_snapshots)
        sources, documents, failures, input_rows, recognition_notes = {}, [], [], [], []
        outputs, artifacts = [], []
        issues_by_purpose = defaultdict(list)  # 完整经过，只进处理记录
        c1_diagnostics, unread, extra_notices = [], [], []
        skipped = {}  # (文件, 原因, 办法) → 没有出这份文件的输出
        def skip(key, name, why, fix):
            skipped.setdefault((name, why, fix), []).append(key)
            issues_by_purpose[key].append(f'{name}：{why}' if name else why)
        def drafts_unread():
            return any(item['folder'] == 'drafts_and_bl' for item in unread)
        def goods_unread():
            lists = [doc for doc in documents if doc.get('role') == 'pl']
            return bool(lists) and not any(doc.get('customs_rows') for doc in lists)
        def not_read(name, folder, why='打不开，或里面没有能读的内容。', action=OPEN_AGAIN):
            unread.append(dict(name=name, why=why, action=action, folder=folder))
        states = {key: '已选择待生成' if key in purposes else '未选择' for key in PURPOSES}
        service = context.services.services.get('ai.text.generate')
        for duplicate, original in aliases:
            input_rows.append(('跳过同字节重复', duplicate.source_name, original.source_name, duplicate.sha256,
                               '预检排除：不转换、不进入模型、不重复计量'))
        deferred_delivery = [snap for snap in selected if snap.material_id == 'delivery_table']
        def load_sources(snapshots):
            loaded = []
            for snapshot in snapshots:
                index = len(sources) + 1
                code = snapshot.content_view.error_code
                if code or not snapshot.content_view.parts:
                    failures.append((snapshot.source_name, f'材料内容视图不可用（{code or "未取得内容"}），该文件隔离，其余继续'))
                    not_read(snapshot.source_name, snapshot.material_id)
                    input_rows.append(('未读取', snapshot.source_name, snapshot.sha256, '', code or '缺少内容视图'))
                    continue
                try:
                    source = Source.from_snapshot(f's{index}', snapshot)
                    sources[source.source_id] = source
                    loaded.append(source)
                    input_rows.append(('输入原件', source.name, snapshot.sha256, snapshot.media_type, '原件只读，识别和补写前对照使用同一来源'))
                except Exception as error:
                    failures.append((snapshot.source_name, f'无法形成原始可核对材料（{type(error).__name__}），未重建模板或数值'))
                    not_read(snapshot.source_name, snapshot.material_id)
                    input_rows.append(('未读取', snapshot.source_name, snapshot.sha256, '', '来源或可编辑转换副本不可用'))
            return loaded

        def extract(loaded, *, selected_purchases=False, misplaced=False):
            results, metrics = recognize_sources(self.descriptor, service, loaded,
                max_concurrency=context.services.services.get('run.model_concurrency', 1),
                visual_service=context.services.services.get('workbook.visuals.on-demand'),
                purposes=purposes, **({'selected_purchases': True} if selected_purchases else {}),
                **({'misplaced': True} if misplaced else {}))
            for source, result, error in results:
                if error:
                    failures.append((source.name, error))
                    if error.startswith('识别服务'):
                        not_read(source.name, source.snapshot.material_id, '没有读成：识别服务这次没有交回可用的内容，不是文件的问题。', '请重新处理一次。')
                    else:
                        not_read(source.name, source.snapshot.material_id, '没有读成。',
                                 '请确认文件能正常打开，再重新处理；还是读不成，请导出处理记录发给维护人员。')
                    continue
                found, issues = result
                if misplaced:
                    documents[:] = [doc for doc in documents if doc['source_id'] != source.source_id]
                documents.extend(found)
                recognition_notes.extend((source.name, issue) for issue in issues)
            return metrics

        try:
            # A5：手动目录或小池(<=3份)采购订单直接并入首批并发识别；自动目录>3份保持§17先选后读。
            initial = [snap for snap in selected if snap.material_id not in ('delivery_table', *PO_SLOTS)]
            selection_notes, po_notes = {}, []
            manual, pool, candidates, fast_po_mode = [], [], [], False
            if purposes & {'customs_workbooks', 'packing_handoff'}:
                manual = [snap for snap in selected if snap.material_id == MANUAL_SLOT]
                pool = list(manual) or [snap for snap in selected if snap.material_id == AUTO_SLOT]
                if manual:
                    po_notes.append(MANUAL_ONLY_NOTE)
                    for snap in selected:
                        if snap.material_id == AUTO_SLOT:
                            input_rows.append(('未使用', snap.source_name, snap.sha256, snap.media_type,
                                               '手动采购订单文件夹有文件，本次不读自动导入文件夹'))
                elif not pool:
                    try:
                        # 自动导入文件夹声明为按需材料时，只有手动文件夹为空才冻结。
                        load_orders = context.services.services.get('run.freeze-reference')
                        if callable(load_orders):
                            known = {snap.sha256 for snap in selected}
                            for snap in load_orders(AUTO_SLOT) or ():
                                if snap.sha256 in known:
                                    input_rows.append(('跳过同字节重复', snap.source_name, '', snap.sha256,
                                                       '预检排除：不转换、不进入模型、不重复计量'))
                                else:
                                    known.add(snap.sha256)
                                    pool.append(snap)
                                    selected.append(snap)
                    except (OSError, ValueError, RuntimeError) as error:
                        failures.append(('采购订单', f'本次采购订单未能取得（{type(error).__name__}），依赖采购订单的字段缺少对应来源。'))
                        not_read('采购订单文件夹', AUTO_SLOT, '没有读成。', '请重新处理一次。')
                for snap in pool:
                    code = snap.content_view.error_code
                    if code or not snap.content_view.parts:
                        failures.append((snap.source_name, f'材料内容视图不可用（{code or "未取得内容"}），该文件隔离，其余继续'))
                        not_read(snap.source_name, snap.material_id)
                        input_rows.append(('未读取', snap.source_name, snap.sha256, '', code or '缺少内容视图'))
                    else:
                        candidates.append(Candidate.from_snapshot(snap))
                if manual or 0 < len(pool) <= 3:
                    fast_po_mode = True
                    existing_initial = {id(s) for s in initial}
                    for cand in candidates:
                        if id(cand.snapshot) not in existing_initial:
                            initial.append(cand.snapshot)
            recognition = extract(load_sources(initial))
            # 放在出货通知文件夹里的单据按通知读，不会取 Invoice／PL／BL 需要的内容。本批自己的文件夹里没有
            # 这种单据时，说明是放错了文件夹：按它本来的种类重读一次，照常输出并告诉使用者。
            in_place = {doc['role'] for doc in documents
                        if sources[doc['source_id']].snapshot.material_id in {'drafts_and_bl', 'draft_bl'}}
            misplaced = {}
            for doc in documents:
                if doc['role'] in MAIN_FOLDERS and sources[doc['source_id']].snapshot.material_id == 'customer_and_scope':
                    misplaced.setdefault(doc['source_id'], set()).add(doc['role'])
            # 同一份文件里的出货通知部分不受影响。
            documents[:] = [doc for doc in documents if doc['source_id'] not in misplaced or doc['role'] not in MAIN_FOLDERS]
            reread = [source_id for source_id, roles in misplaced.items() if roles - in_place]
            if reread:
                recognition['misplaced'] = extract([sources[source_id] for source_id in reread], misplaced=True)
            read = {doc['source_id'] for doc in documents if doc['role'] in MAIN_FOLDERS}
            folders = {item.material_id: item.display_name for item in context.manifest.materials}
            for source_id, roles in misplaced.items():
                extra_notices.append(_misplaced_notice(sources[source_id].name, roles, 'unused' if source_id not in reread
                                                       else 'used' if source_id in read else 'unread', folders))
            _unidentified(documents, sources, unread, not_read)
            incomplete, first_pick = set(), None
            procurement_needed = purposes & {'customs_workbooks', 'packing_handoff'}
            groups = reference_groups(documents, sources) if procurement_needed and candidates else []
            concurrency = context.services.services.get('run.model_concurrency', 1)
            if any(group['shown'].get('fixed') for group in groups):
                # §17.1：缺单号且有固定编号才提前核对采购明细。旧单据仍只选一次。
                first_pick = select_purchase_orders(self.descriptor, service, documents, sources,
                    candidates, policy=recognition_policy(), max_concurrency=concurrency, groups=groups)
                if not fast_po_mode and first_pick.selected:
                    recognition['purchase_orders'] = extract(load_sources([c.snapshot for c in first_pick.selected]),
                                                             selected_purchases=True)
                chosen = {id(c.snapshot) for c in first_pick.selected}
                # §17.1：空行锚点或把裸编号当 PI 的明细不能证明另一张采购单是唯一来源。
                loaded, unread_items = set(), set()
                for order in _facts(documents, sources, {'purchase_order'}):
                    file_id = id(sources[order.source].snapshot)
                    if order.refs.unscoped or not (order.model or order.refs.fixed or order.facts['po_number']):
                        unread_items.add(file_id)
                    loaded.add(file_id)
                loaded -= unread_items
                incomplete.update(first_pick.incomplete)
                incomplete.update(rid for rid, files in first_pick.by_row.items()
                                  if files - loaded or len(pool) != len(candidates))
                # 小池虽并行读过，未选的版本不能参与唯一性核对。补查后再决定最终保留范围。
                order_view = [doc for doc in documents if doc['role'] != 'purchase_order'
                              or id(sources[doc['source_id']].snapshot) in chosen]
            else:
                order_view = documents
            if procurement_needed and needs_delivery(order_view, sources, incomplete=incomplete):
                try:
                    load_delivery = context.services.services.get('run.freeze-reference')
                    if not deferred_delivery and callable(load_delivery):
                        deferred_delivery = load_delivery('delivery_table') or ()
                    if deferred_delivery:
                        recognition['delivery'] = extract(load_sources(deferred_delivery))
                except (OSError, ValueError, RuntimeError) as error:
                    failures.append(('交期表', f'本次交期资料未能取得（{type(error).__name__}），未决采购号保留。'))
                    not_read('订单交期管理表', 'delivery_table', '没有读成。', '请重新处理一次。')
            if purposes & {'customs_workbooks', 'packing_handoff'}:
                if candidates:
                    picked = first_pick or select_purchase_orders(self.descriptor, service, documents, sources,
                        candidates, policy=recognition_policy(), max_concurrency=concurrency, groups=groups)
                    if first_pick and recognition.get('delivery'):
                        # 仅补选交期表确实补出单号的行，不重读已经选过的采购文件。
                        delivery = [doc for doc in documents if doc['role'] == 'delivery_table']
                        resolved = resolve_procurement(order_view + delivery, sources, {}, incomplete=incomplete)
                        follow = []
                        for group in groups:
                            row = group['rows'][0]
                            found = resolved.get(row.id, {})
                            if (_can_lookup(row) and found.get('po_number') and not found.get('verified_order_row')):
                                shown = {**group['shown'], 'po': found['po_number']}
                                shown.pop('fixed', None)
                                follow.append({**group, 'shown': shown, 'has_po': True})
                        if follow:
                            more = select_purchase_orders(self.descriptor, service, documents, sources, candidates,
                                policy=recognition_policy(), max_concurrency=concurrency, groups=follow)
                            recognition['po_selection_after_delivery'] = more.stats
                            new = [c for c in more.selected if id(c.snapshot) not in chosen]
                            if new and not fast_po_mode:
                                recognition['orders_after_delivery'] = extract(load_sources([c.snapshot for c in new]),
                                                                              selected_purchases=True)
                            picked.selected.extend(new)
                            for group in follow:
                                for row in group['rows']:
                                    picked.row_notes[row.id] = more.row_notes.get(row.id, [])
                            picked.notes = [m for m in picked.notes + more.notes if 'PO 号无法匹配 PL' not in m]
                    raw_picked_notes = list(picked.notes)
                    if fast_po_mode:
                        raw_picked_notes = [
                            m.replace('PO 号无法匹配 PL，未读取：', '未匹配到本批装箱单，未参与对应：')
                            for m in raw_picked_notes
                        ]
                    selection_notes, po_notes = picked.row_notes, po_notes + raw_picked_notes
                    recognition['po_selection'] = picked.stats
                    chosen = {id(item.snapshot) for item in picked.selected}
                    if fast_po_mode:
                        rejected_source_ids = {
                            src.source_id for src in sources.values()
                            if src.snapshot.material_id in PO_SLOTS and id(src.snapshot) not in chosen
                        }
                        if rejected_source_ids:
                            documents[:] = [d for d in documents if d.get('source_id') not in rejected_source_ids]
                    else:
                        for item in candidates:
                            if id(item.snapshot) not in chosen:
                                input_rows.append(('未读取', item.name, item.snapshot.sha256, '', '选单未选为本批采购订单，不转入识别'))
                        if picked.selected and not first_pick:
                            recognition['purchase_orders'] = extract(load_sources([item.snapshot for item in picked.selected]),
                                                                      selected_purchases=True)
                for key in purposes & {'customs_workbooks', 'packing_handoff'}:
                    issues_by_purpose[key].extend(po_notes)
                if po_notes:
                    recognition['po_notes'] = list(po_notes)
                notes = ' '.join(po_notes)
                if '选单未完成' in notes:
                    extra_notices.append(user_notice('采购订单没有查完', [
                        '有的货没有对上采购订单，报关型号、采购价可能空着。', '怎么办：请重新处理一次。'],
                        tag='报关资料', level='important'))
                elif '没有从 PL 行识别出采购 PO 号' in notes and not drafts_unread() and not goods_unread():
                    extra_notices.append(user_notice('采购订单没有用上', [
                        '箱单没有写采购单号，也没有 PI 号和工厂可以查。',
                        '怎么办：请核对本次来源 PI 和供货工厂，再重新处理。'], tag='报关资料', level='important'))
                elif manual and '无法匹配 PL' in notes:
                    names = notes.split('未读取：', 1)[1]
                    extra_notices.append(user_notice('有采购订单没有用上', [
                        f'{names}：这批箱单没有写到它的采购单号。', '怎么办：不是这一批的不用管；是这一批的，请核对箱单写的采购单号。'],
                        tag='报关资料'))
            relations, relation_failed = {'groups': [], 'issues': []}, False
            if documents and service is not None:
                try:
                    def assess_relations(result):
                        planned, errors = resolve_template_plans(documents, sources, result, purposes=purposes)
                        return errors + relation_feedback(planned, sources, result, include_rows=False)
                    template_materials = relation_templates(documents, sources, purposes)
                    visual_service = context.services.services.get('workbook.visuals.on-demand')
                    relations = relate_documents(self.descriptor, service, documents,
                        relation_feedback=assess_relations,
                        independent_row_feedback=lambda result: row_relation_feedback(documents, sources, result),
                        template_materials=template_materials,
                        visual_review=lambda requests: relation_visuals(requests, documents, sources, visual_service),
                        sources=sources, purposes=purposes)
                    documents, template_errors = resolve_template_plans(documents, sources, relations, purposes=purposes)
                    recognition_notes.extend(('模板计划', text(item.get('document_id')) + '：' + item['problem'])
                                             for item in template_errors)
                except Exception as error:
                    failures.append(('跨来源对应', f'对应关系识别未完成（{safe_failure_diagnostic(error).code}）；继续可读原值的输入口径汇总，不据此凑配或补写'))
                    relation_failed = True
            recognition['relations'] = relations.get('_recognition', {})
            if 'customs_workbooks' in purposes:
                # P1 conservation guard: still unclaimed after the one relation review.
                for item in unclaimed_invoice_amounts(documents, relations, sources=sources):
                    owners = {row.get('id'): doc for doc in documents for row in doc.get('customs_rows') or () if isinstance(row, dict)}
                    places = {}
                    for row in item['customs_link']['amount_rows']:
                        ref, doc = row.get('ref') or {}, owners.get(row['row']) or {}
                        number = re.search(r'\d+', str(ref.get('cell') or ''))
                        places.setdefault((doc.get('source_name') or 'Invoice', ref.get('sheet') or doc.get('sheet') or ''), []).append(
                            int(number[0]) if number else 0)
                    count = len(item['customs_link']['amount_rows'])
                    extra_notices.append(_unclaimed_amount_notice(count, places))
                    issues_by_purpose['customs_workbooks'].append(f'{count} 个 Invoice 计价行的金额未被本批任何 PL 行引用')
            procurement = (resolve_procurement(documents, sources, relations, selection_notes=selection_notes, incomplete=incomplete)
                           if purposes & {'customs_workbooks', 'packing_handoff'} else {})
            review = review_documents(documents, sources, relations, procurement=procurement,
                                      audit='review_report' in purposes,
                                      headers=bool(purposes & {'final_workbooks', 'customs_workbooks'}),
                                      customs='customs_workbooks' in purposes, existing_purchase_only=True)
            for name, issue in failures:
                review.issue(issue, source=name)
            for name, issue in recognition_notes:
                review.note('材料识别', name, '识别补充', issue)
            templates = {doc['source_id'] for doc in documents if doc.get('role') in {'invoice', 'pl'}}
            for key in ('final_workbooks', 'customs_workbooks'):
                if key not in purposes:
                    continue
                customs_payloads = {}
                if key == 'customs_workbooks':
                    pl_sources = {doc['source_id'] for doc in documents if doc.get('role') == 'pl'}
                    for source_id in sorted(pl_sources):
                        source = sources[source_id]
                        if source.workbook is None:
                            skip(key, source.name, '不是 Excel 文件，不能在原表上改。', '需要这一份的，请放入 Excel 版后重新处理。')
                            continue
                        try:
                            raw = bound_rows(source, documents, sources, relations, purchases=procurement)
                            logical, blocks = customs_rows(raw, source.workbook.sheetnames)
                        except Exception as error:  # 只停这一份，同批其他输出照常
                            review.issue(f'{source.name} 的报关货物行无法读取：{error}。', source=source.name)
                            skip(key, source.name, '货物行没有读成。', '请重新处理一次；还不行，请把处理记录发给维护人员。')
                        else:
                            if logical:
                                customs_payloads[source_id] = (logical, blocks)
                                continue
                            skip(key, source.name, *GOODS_UNREAD)
                    if not customs_payloads:
                        states[key] = '未生成'
                        if not pl_sources:
                            skip(key, '', *(DRAFTS_UNREAD if drafts_unread() else
                                            ('没有读到箱单。', f'请把箱单放入“{folders["drafts_and_bl"]}”后重新处理。')))
                        continue
                target = context.candidate_directory / PURPOSES[key]
                try:
                    target.mkdir()
                except OSError as error:
                    states[key] = '未生成'
                    issues_by_purpose[key].append(type(error).__name__)
                    skip(key, '', '电脑上的结果文件夹写不进去。', '请检查磁盘空间，再重新处理。')
                    continue
                used_names = set()
                for source_id in sorted(templates):
                    if key == 'customs_workbooks' and source_id in pl_sources and source_id not in customs_payloads:
                        continue
                    source = sources[source_id]
                    if source.workbook is None:
                        skip(key, source.name, '不是 Excel 文件，不能在原表上改。', '需要这一份的，请放入 Excel 版后重新处理。')
                        continue
                    originals = [row for row in review.updates if row['source_id'] == source_id
                                 and (key == 'customs_workbooks' or not row.get('_patch', {}).get('customs_only'))]
                    rows = [row.copy() for row in originals]
                    stem = Path(source.name).stem
                    filename = f'{stem}.xlsx'
                    serial = 1
                    while filename.casefold() in used_names:
                        serial += 1
                        filename = f'{stem}_{serial}.xlsx'
                    used_names.add(filename.casefold())
                    destination = target / filename
                    try:
                        if key == 'final_workbooks' and {DETAIL_SHEET, HEADER_SHEET}.intersection(source.workbook.sheetnames):
                            skip(key, source.name, '里面有报关明细交换页，不能发给客户。', '请换成不带这些页的原表，再重新处理。')
                            continue
                        evidence = complete_workbook(source, rows, destination)
                        if source_id in customs_payloads:
                            logical, blocks = customs_payloads[source_id]
                            try:
                                if logical:
                                    from .exchange_sources import coverage_notes
                                    differing = coverage_notes(source, documents, sources, review.groups, logical)
                                    if differing:
                                        extra_notices.append(user_notice('货物行加起来和合计不一样', [
                                            *differing, f'怎么办：请核对箱单有没有漏行，或合计写错；需要时{EDIT}补。'],
                                            tag='报关资料', level='important', category='quantity'))
                                    try:
                                        _, decoration = visible_plan(source, documents, logical, blocks)
                                    except ValueError as error:
                                        decoration = {}
                                        issues_by_purpose[key].append(f'{source.name} 原表右侧报关扩展列未形成：{error}')
                                        extra_notices.append(user_notice('箱单右边没有加上报关信息', [
                                            f'《{source.name}》的表头或打印范围认不准，没有在原表右边加报关信息；《报关明细交换》里是全的。',
                                            '怎么办：直接用《报关明细交换》，或自己在原表右边补。'], tag='报关资料', level='important'))
                                    headers = header_values(source, documents, sources, rows, dict(relations, groups=review.groups))
                                    evidence.update(write_exchange(destination, logical, headers, decoration, write_visible=True))
                                    gaps = getattr(source, 'coverage_gaps', ())
                                    open_rows = {n for gap in gaps for n in gap.rows}
                                    if gaps:
                                        extra_notices.append(unread_columns_notice(source.name, gaps))
                                    book = c1_field_states(logical, open_rows=open_rows, source_name=source.name)
                                    c1_diagnostics.append(dict(
                                        source=source.name,
                                        rows=[{k: (None if v is None else str(v)) for k, v in item.items() if not k.startswith('_')}
                                              for item in logical],
                                        header={entry[0]: (None if entry[1] is None else str(entry[1]))
                                                for entry in headers if isinstance(entry, (list, tuple)) and entry},
                                        field_states=dict(summary=book.summary(),
                                            open=[s.to_dict() for s in book.states if s.status.value != 'passed'][:400])))
                                    placed = {snap.material_id for snap in selected} | {
                                        MASTER_FOLDERS[doc['role']] for doc in documents if doc.get('role') in MASTER_FOLDERS}
                                    usable = {(p['sheet'], p['row']) for doc in documents if doc['source_id'] == source_id
                                              for row in doc.get('customs_rows', ())
                                              if (p := procurement.get(row['id'])) and p['usable']}
                                    extra_notices.extend(c1_pending_notices(source.name, logical, materials=placed,
                                                                            usable_purchases=usable,
                                                                            unpriced=unpriced_rows(logical), unread=bool(gaps)))
                                    shipped = [r for r in logical if r.get('产品数量') != 0]
                                    extra_notices.extend(_customs_quantity_basis_notices(source, documents, sources, shipped))
                                    extra_notices.extend(_purchase_price_notices(source, shipped))
                            except ValueError as error:
                                # write_exchange installs only verified bytes; retain the preceding
                                # independently verified copy only if it still has that exact identity.
                                if hashlib.sha256(destination.read_bytes()).hexdigest() != evidence['sha256']:
                                    raise
                                destination.unlink(missing_ok=True)
                                review.issue(f'{source.name} 本次报关交换与蓝色扩展未形成：{error}。已保留原件。', source=source.name)
                                skip(key, source.name, '报关明细没有写成。', '请重新处理一次；还不行，请把处理记录发给维护人员。')
                                continue
                    except Exception as error:  # 只停这一份，同批其他输出照常
                        destination.unlink(missing_ok=True)
                        issues_by_purpose[key].append(f'{source.name} 未生成：{error}')
                        skip(key, source.name, '程序没能可靠地写回原表，原件没有改动。', '请重新处理一次；还不行，请把处理记录发给维护人员。')
                        continue
                    outputs.append(evidence)
                    artifacts.append(CandidateArtifact(key, destination))
                    if key == 'final_workbooks' or 'final_workbooks' not in purposes:
                        for original, updated in zip(originals, rows):
                            original.update(status=updated['status'], reason=updated['reason'])
                if templates and not any(item.deliverable_id == key for item in artifacts):
                    states[key] = '未生成'
                if not templates:
                    skip(key, '', *(DRAFTS_UNREAD if drafts_unread() else
                                    ('没有读到 Invoice 或箱单。', f'请放入“{folders["drafts_and_bl"]}”后重新处理。')))
            for snapshot in selected:
                if hashlib.sha256(snapshot.snapshot_path.read_bytes()).hexdigest() != snapshot.sha256:
                    raise ValueError('本次使用的材料在处理期间发生了变动，未生成可保存的结果。请重新处理')
            if 'review_report' in purposes:
                extra_notices.extend(_unread_measures(review))
            main_folders = {'drafts_and_bl', 'draft_bl', 'customer_and_scope'}
            if relation_failed and not review.groups:
                review.todos.append(dict(item='单据对应', left='', why='识别服务这次没有交回单据之间的对应关系。', missing='',
                                         action='请重新处理一次。', key='relation'))
            result = build_findings(review, unread=[item for item in unread if item['folder'] in main_folders],
                                    notice_folder=folders['customer_and_scope'])
            if 'review_report' not in purposes:
                result = dict(result, problems=[], todo=[item for item in result['todo'] if item['key'] in {'relation', 'file'}])
            else:
                target = context.candidate_directory / PURPOSES['review_report']
                report_path = target / REPORT_NAME
                try:
                    target.mkdir()
                    write_report(result, report_path)
                    artifacts.append(CandidateArtifact('review_report', report_path))
                except Exception as error:  # 只停这一份，同批其他输出照常
                    states['review_report'] = '未生成'
                    issues_by_purpose['review_report'].append(f'审核报告写入异常（{type(error).__name__}）。')
                    skip('review_report', '', '审核报告没有写成。', '请重新处理一次；审核结果见下面。')
            if 'packing_handoff' in purposes:
                target = context.candidate_directory / PURPOSES['packing_handoff']
                path = target / PACKING_NAME
                try:
                    target.mkdir()
                    count, messages = write_handoff(path, documents=documents, sources=sources, purchases=procurement,
                                                    run_id=context.run_id, relations=relations)
                    issues_by_purpose['packing_handoff'].extend(messages)
                    if count:
                        artifacts.append(CandidateArtifact('packing_handoff', path))
                        extra_notices.extend(packing_notice(messages))
                    else:
                        listed = {doc['source_name'] for doc in documents if doc.get('role') == 'pl'}
                        blank = goods_unread() and not drafts_unread()
                        skip('packing_handoff', listed.pop() if blank and len(listed) == 1 else '', *(DRAFTS_UNREAD if drafts_unread() else GOODS_UNREAD if blank else
                             ('这次没有从箱单读到单箱或整托的装量、尺寸、重量。', '箱单写了这些数的，请重新处理一次；没有写的，就没有可以更新的内容。')))
                except Exception as error:  # 只停这一份，同批其他输出照常
                    path.unlink(missing_ok=True)
                    states['packing_handoff'] = '未生成'
                    issues_by_purpose['packing_handoff'].append(f'包装交接未生成：{error}')
                    skip('packing_handoff', '', '包装资料没有写成。', '请重新处理一次；还不行，请把处理记录发给维护人员。')
            ready = {item.deliverable_id for item in artifacts}
            for key in ready:
                states[key] = '已生成待确认保存'
            for key in purposes:
                if key not in ready and states[key] != '未生成':
                    states[key] = '未生成'
            choices = [{'id': key, 'description': title,
                        'source_name': '、'.join(item.path.name for item in artifacts if item.deliverable_id == key)}
                       for key, title in PURPOSES.items() if key in ready]
            items = review_notices(result)
            if 'review_report' not in ready:
                items += change_notice(result)
            items += extra_notices
            for name, why, action in merge_unread(item for item in unread if item['folder'] not in main_folders):
                items.append(user_notice(f'{name}没有用上', [why, '怎么办：' + action], tag='没有读成', level='important'))
            if relation_failed and review.groups and purposes & {'customs_workbooks', 'packing_handoff'}:
                items.append(user_notice('货物行没有对应完', [
                    '识别服务这次没有交回箱单和 Invoice、采购订单之间的对应，报关金额、型号可能空着。', '怎么办：请重新处理一次。'],
                    tag='报关资料', level='important'))
            for (name, why, fix), keys in skipped.items():
                titles = '、'.join(PURPOSES[key] for key in PURPOSES if key in keys)
                items.append(user_notice(f'《{name}》没有出{titles}' if name else f'没有生成{titles}', [why, '怎么办：' + fix],
                                         tag='没有生成', level='important'))
            lines = [result['line']] if 'review_report' in purposes else []
            made = [f"{PURPOSES[key]}{f'（{count} 份）' if count > 1 else ''}" for key in PURPOSES
                    if (count := sum(item.deliverable_id == key for item in artifacts))]
            if made:
                lines.append('已生成：' + '、'.join(made) + '。')
            lost = [PURPOSES[key] for key in PURPOSES if key in purposes and key not in ready]
            if lost:
                lines.append('没有生成：' + '、'.join(lost) + '，原因见下面。')
            if ready & {'final_workbooks', 'customs_workbooks'} and not review.groups:
                lines.append(('没有提单' if not any(doc.get('role') == 'bl' for doc in documents) else '提单没有对上 Invoice 和箱单')
                             + '，最终单据的表头没有按提单改。')
            urgent = sum(item['level'] == 'important' for item in items)
            if 'review_report' in purposes:
                headline = result['headline']
                tone = {'ok': 'ok', 'partial': 'partial'}.get(result['level'], 'problem')
                others = urgent - sum(item['level'] == 'important' for item in review_notices(result))
                if others:
                    lines.append(f'另外有 {others} 处要处理，见下面。')
                    tone = 'partial' if tone == 'ok' else tone
            else:
                headline = f'已生成，有 {urgent} 处要处理' if urgent else '已生成'
                tone = 'partial' if urgent else 'ok'
            notices = plain_report(items, headline=headline, tone=tone, overview='\n'.join(lines))
            prioritize_notices(notices)
            summary = headline
            detail = render_text(notices)
            if not ready:
                error = ValueError('本次没有可保存的输出。')
                error.package_user_message = '本次没有可保存的输出。\n' + detail[:1900]
                raise error
            diagnostics = dict(spec_version=SPEC_VERSION, recognized_documents=len(documents),
                package_elapsed_ms_before_confirmation=round((monotonic() - started) * 1000),
                recognition=recognition,
                explicit_groups=len(review.groups), duplicate_materials=len(aliases),
                generation=dict(final_workbooks=outputs, report=REPORT_NAME if 'review_report' in ready else None),
                purpose_status=states, row_selection=choices, procurement=procurement, c1=c1_diagnostics,
                audit=dict(status_counts={status: sum(r['status'] == status for r in review.details)
                                          for status in ['一致', '差异', '提示', '无法核对', '不适用', '未纳入审核']},
                           release_authorized=False),
                review_record=dict(_review_record(review), files=[list(map(str, row)) for row in input_rows],
                    issues={key: values for key, values in issues_by_purpose.items() if values},
                    failures=[list(map(str, row)) for row in failures]),
                source_preservation='original snapshots unchanged; unedited OOXML members exact',
                required_runtime_features=[MULTI_FILE_DELIVERABLES_CAPABILITY, *CONTENT_POLICY_CAPABILITIES])
            diagnostics['user_notices'] = notices
            return PackageExecutionResult(tuple(artifacts), None, summary, detail, diagnostics)
        finally:
            for source in sources.values():
                source.close()
