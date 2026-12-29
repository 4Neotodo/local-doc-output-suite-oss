"""本批采购订单选单（human_spec §17）：程序只摘录文件名和表头区原文，模型判断本批需要哪些文件。

程序不按字面比对 PO 号。选单结果只决定读哪些文件；行与采购单行的对应仍由关系识别完成。
"""
from __future__ import annotations

import json
import re
import unicodedata
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
from contextvars import copy_context
from dataclasses import dataclass, field
from pathlib import Path
from time import monotonic

from local_doc_output.ai_structuring import (
    AITextRequest, AIStructuringError, safe_failure_diagnostic, structure_business_input,
)
from local_doc_output.source_materials import AITextMaterial
from .evidence import json_text
from .procurement import _facts, identity
from .recognition import ANSWER_WAIT_SECONDS

AUTO_SLOT, MANUAL_SLOT = 'purchase_orders', 'purchase_orders_manual'
PO_SLOTS = (AUTO_SLOT, MANUAL_SLOT)
MANUAL_NAME = '采购订单（手动）'
REFERENCE_CELL = re.compile(r'[^/]+/\d{1,4}')
HEADER_ROWS, HEADER_SHEETS, CELL_CHARACTERS = 12, 3, 200
SEGMENT_FILES, SEGMENT_CHARACTERS = 60, 60000
MANUAL_ONLY_NOTE = '本次只用了手动采购订单文件夹，自动导入的采购订单文件夹未使用。'


@dataclass
class Candidate:
    """候选采购订单：只带文件名和已有的文本视图，不打开工作簿。"""
    snapshot: object
    content: str

    @property
    def name(self):
        return self.snapshot.source_name

    @classmethod
    def from_snapshot(cls, snapshot):
        return cls(snapshot, '\n\n'.join(part.text for part in snapshot.content_view.parts if part.text is not None))


def header_excerpt(source):
    """各工作表靠前的若干原行；按固定行数截取，不判断哪一行是表头。"""
    lines, sheets, rows, inside = [], 0, 0, False
    for line in source.content.splitlines():
        if line.startswith('WORKSHEET_NAME '):
            sheets += 1
            rows = 0
            if sheets > HEADER_SHEETS:
                break
            lines.append(line)
        elif line == 'SOURCE_ROW_BEGIN':
            rows += 1
            inside = rows <= HEADER_ROWS
        elif line == 'SOURCE_ROW_END':
            inside = False
        elif inside and not line.startswith('SOURCE_ROW_TOKEN '):
            lines.append(line[:CELL_CHARACTERS])
    if not lines:      # 非工作簿材料：取开头一段原文
        return source.content[:HEADER_ROWS * CELL_CHARACTERS]
    return '\n'.join(lines)


def _place(row):
    return f'{row.sheet} 第 {row.row} 行'


def _reference_cells(source, sheet, number):
    """本行“编号/行号”写法的引用格原文（§16.1）。只摘录，不判断哪个是 PI、哪个是 PO。"""
    workbook = getattr(source, 'workbook', None)
    if workbook is None or sheet not in workbook.sheetnames or not 1 <= number <= workbook[sheet].max_row:
        return []
    found = []
    for line in workbook[sheet].iter_rows(min_row=number, max_row=number):
        for cell in line:
            if isinstance(cell.value, str) and REFERENCE_CELL.fullmatch(
                    ''.join(unicodedata.normalize('NFKC', cell.value).split())):
                found.append(cell.value.strip())
    return found


def reference_groups(documents, sources):
    """PL 行上写明的采购对应信息，相同内容合并；什么线索都没有的行不进选单（留给按型号兜底）。"""
    groups = {}
    for row in _facts(documents, sources, {'pl'}):
        if row.quantity == 0:
            continue
        values = {key: sorted({value for value, _ in row.facts[key]})
                  for key in ('pi_number', 'po_number', 'source_reference', 'factory', 'factory_code')}
        if row.seek_by_ref:
            values['fixed'] = sorted(row.refs.fixed)
        elif not values['po_number'] and not values['pi_number']:
            # 识别没有交出本行的 PI／PO 时，把本行引用格原文摘录给选单模型，由它判断指向哪张采购订单。
            cells = _reference_cells(sources[row.source], row.sheet, row.row)
            if not cells:
                continue
            values['source_reference'] = sorted(set(values['source_reference']) | set(cells))
        elif not values['po_number'] and not (values['factory'] or values['factory_code']):
            continue
        key = json.dumps([row.source, values], ensure_ascii=False, sort_keys=True)
        groups.setdefault(key, dict(values=values, rows=[]))['rows'].append(row)
    result = []
    for index, item in enumerate(groups.values(), 1):
        names = dict(pi_number='pi', po_number='po', source_reference='reference', factory='factory',
                     factory_code='factory_code', fixed='fixed')
        shown = {names[key]: (found[0] if len(found) == 1 else found)
                 for key, found in item['values'].items() if found}
        result.append(dict(ref=f'r{index}', shown=shown, rows=item['rows'],
                           has_po=bool(item['values']['po_number'])))
    return result


def delivery_records(documents, sources, groups):
    records, seen = [], set()
    for row in _facts(documents, sources, {'delivery_table'}):
        shown = {name: sorted({value for value, _ in row.facts[key]})
                 for key, name in (('pi_number', 'pi'), ('po_number', 'po'), ('factory', 'factory'),
                                   ('factory_code', 'factory_code')) if row.facts[key]}
        shown = {key: (found[0] if len(found) == 1 else found) for key, found in shown.items()}
        mark = json.dumps(shown, ensure_ascii=False, sort_keys=True)
        if shown.get('po') and mark not in seen:
            seen.add(mark)
            records.append(shown)
    # 不按 PI 字面预筛：哪条记录属于本批由模型判断（§17.2）。
    return records


class SelectionStep:
    """一次选单请求；沿用共用结构化调用，失败由调用方处理。"""

    def __init__(self, descriptor, policy):
        self.descriptor = descriptor
        self.effort = policy.get('po_selection_effort', 'low')
        self.request_stats = []

    def build_ai_request(self, source_materials):
        prompt = Path(__file__).with_name('prompt_po_selection.txt').read_text(encoding='utf-8')
        parts = [prompt, '\n本次阶段：SELECT_PO。只返回此阶段JSON。']
        parts.extend(material.content for material in source_materials)
        prompt = '\n'.join(parts)
        self.request_stats.append(dict(phase='SELECT_PO', reasoning_effort=self.effort,
                                       package_prompt_characters=len(prompt)))
        return AITextRequest(prompt, (), reasoning_effort=self.effort, thinking_policy=None,
                             attempt_timeout_seconds=ANSWER_WAIT_SECONDS)

    def parse_ai_response(self, response):
        if self.request_stats:
            self.request_stats[-1]['response_characters'] = len(response.content)
            if response.usage is not None:
                self.request_stats[-1].update({key: getattr(response.usage, key)
                                               for key in ('input_tokens', 'output_tokens', 'total_tokens')})
        start = response.content.find('{')
        if start < 0:
            raise ValueError('缺少顶层JSON对象')
        value, _ = json.JSONDecoder().raw_decode(response.content[start:])
        if not isinstance(value, dict):
            raise ValueError('顶层必须为JSON对象')
        for key in ('orders', 'unmatched'):
            if value.get(key) is None:
                value[key] = []
            if not isinstance(value[key], list):
                raise ValueError(f'$.{key}必须为数组')
        return value

    def run(self, service, material):
        started = monotonic()
        try:
            return structure_business_input(self, service, (material,))
        finally:
            if self.request_stats:
                self.request_stats[-1]['elapsed_ms'] = round((monotonic() - started) * 1000)


@dataclass
class Selection:
    selected: list = field(default_factory=list)          # 需要逐份识别的候选
    row_notes: dict = field(default_factory=lambda: defaultdict(list))   # PL 行 id → 提示
    notes: list = field(default_factory=list)              # 整单提示
    stats: dict = field(default_factory=dict)
    incomplete: set = field(default_factory=set)
    by_row: dict = field(default_factory=dict)


def _segments(entries):
    segment, size = [], 0
    for entry in entries:
        length = len(entry['header']) + len(entry['name'])
        if segment and (len(segment) >= SEGMENT_FILES or size + length > SEGMENT_CHARACTERS):
            yield segment
            segment, size = [], 0
        segment.append(entry)
        size += length
    if segment:
        yield segment


def _strings(value):
    return [item for item in value if isinstance(item, str)] if isinstance(value, list) else []


def select_purchase_orders(descriptor, service, documents, sources, candidates, *, policy, max_concurrency=1, groups=None):
    """candidates：本次所用文件夹里的候选（Candidate）。返回 Selection，不抛出模型错误。"""
    started = monotonic()
    result = Selection()
    candidates = list(candidates)
    names = [source.name for source in candidates]
    stats = result.stats
    stats.update(candidates=len(candidates), selected=0, calls=0, segments=0, elapsed_ms=0,
                 excerpt_characters=0, requests=[])
    if not candidates:
        return result

    def unread(files, reason='PO 号无法匹配 PL'):
        if files:
            result.notes.append(f'以下文件的 {reason}，未读取：' + '、'.join(files))

    if groups is None:
        groups = reference_groups(documents, sources)
    stats['reference_groups'] = len(groups)
    if not groups:
        rows = list(_facts(documents, sources, {'pl'}))
        if rows and all(row.quantity == 0 for row in rows):
            return result
        result.notes.append('本次没有从 PL 行识别出采购 PO 号，也没有“PI号＋工厂”线索，以下采购订单文件未读取：'
                            + '、'.join(names) + '；请核对 PL 右侧的 PO 号列。')
        return result
    entries = [dict(file=f'c{index}', name=source.name, header=header_excerpt(source))
               for index, source in enumerate(candidates, 1)]
    by_file = {entry['file']: source for entry, source in zip(entries, candidates)}
    stats['excerpt_characters'] = sum(len(entry['header']) for entry in entries)
    shared = dict(pl_references=[dict(ref=group['ref'], **group['shown']) for group in groups],
                  delivery_table=delivery_records(documents, sources, groups))
    segments = list(_segments(entries))
    stats['segments'] = len(segments)
    steps = [SelectionStep(descriptor, policy) for _ in segments]

    def work(step, segment):
        material = AITextMaterial('po-selection.json', json_text(dict(shared, candidates=segment)))
        try:
            return step.run(service, material), None
        except AIStructuringError as error:
            return None, safe_failure_diagnostic(error).code
        except Exception as error:      # 选单失败不影响其余目的
            return None, type(error).__name__

    if service is None:
        outcomes = [(None, '应用未提供模型服务')] * len(segments)
    elif len(segments) == 1:
        outcomes = [work(steps[0], segments[0])]
    else:
        with ThreadPoolExecutor(max_workers=min(len(segments), max(1, int(max_concurrency))),
                                thread_name_prefix='bl-po-select') as pool:
            outcomes = [future.result() for future in
                        [pool.submit(copy_context().run, work, step, segment)
                         for step, segment in zip(steps, segments)]]
    stats['requests'] = [item for step in steps for item in step.request_stats]
    stats['calls'] = len(stats['requests'])
    failed = sorted({code for _, code in outcomes if code})
    known = {group['ref']: group for group in groups}
    found, unmatched = defaultdict(lambda: defaultdict(lambda: dict(po='', files=set()))), {}
    possible, excluded = defaultdict(set), defaultdict(set)
    for payload, _ in outcomes:
        if payload is None:
            continue
        for check in payload.get('pi_scope') or ():
            if isinstance(check, dict) and isinstance(check.get('ref'), str):
                possible[check['ref']].update(_strings(check.get('possible')))
                excluded[check['ref']].update(_strings(check.get('other_pi')))
        for order in payload['orders']:
            if not isinstance(order, dict):
                continue
            number = str(order.get('po') or '').strip()
            for ref in _strings(order.get('refs')):
                if ref in known:
                    slot = found[ref][identity(number)]
                    slot['po'] = slot['po'] or number
                    slot['files'].update(name for name in _strings(order.get('files')) if name in by_file)
        for item in payload['unmatched']:
            if isinstance(item, dict):
                for ref in _strings(item.get('refs')):
                    if ref in known:
                        unmatched.setdefault(ref, str(item.get('reason') or '').strip())

    chosen, blocked = {}, set()
    for group in groups:
        orders = [slot for slot in found.get(group['ref'], {}).values()]
        located = [slot for slot in orders if slot['files']]

        def note(message):
            for row in group['rows']:
                result.row_notes[row.id].append(message)
        if group['shown'].get('fixed'):
            # 此处只选文件；多个不同采购单同属一个 PI，需读全明细后才能判断是否唯一。
            ref = group['ref']
            files = possible[ref].intersection(by_file)
            for slot in located:
                files.update(slot['files'])
                if len(slot['files']) > 1:
                    blocked.update(slot['files'])
                    listed = '、'.join(by_file[name].name for name in sorted(slot['files']))
                    note(f'采购订单 {slot["po"]} 有多个内容不同的版本（{listed}），请核对有效版本')
            for name in files:
                chosen.setdefault(name, []).append(ref)
            for row in group['rows']:
                result.by_row[row.id] = {id(by_file[name].snapshot) for name in files}
                if failed or len(orders) != len(located) or by_file.keys() - files - excluded[ref]:
                    result.incomplete.add(row.id)
            continue
        if failed and not located:
            note(f'采购订单选单未完成（{"、".join(failed)}），本行对应的采购订单本次未读取')
            continue
        if len(orders) > 1:
            numbers = '、'.join(slot['po'] or '未写明编号' for slot in orders)
            note(f'本行的采购对应信息指向多张采购订单（{numbers}），未采用其中任何一张，请核对本行的 PO 号')
            continue
        if located:
            order = located[0]
            files = sorted(order['files'], key=lambda name: int(name[1:]))
            if len(files) > 1:
                blocked.update(files)
                listed = '、'.join(by_file[name].name for name in files)
                note(f'采购订单 {order["po"] or "（未写明编号）"} 在本次所用的采购订单文件夹里有多个内容不同的版本'
                     f'（{listed}），本次没有读取其中任何一份；请把有效的那一版放进“{MANUAL_NAME}”文件夹后重新运行')
            else:
                chosen.setdefault(files[0], []).append(group['ref'])
            continue
        if orders:
            note(f'本行指向的采购订单 {orders[0]["po"] or "（未写明编号）"} 在本次所用的采购订单文件夹里没有找到对应文件')
        elif group['ref'] in unmatched:
            note('未能确定本行对应哪一张采购订单' + ('：' + unmatched[group['ref']] if unmatched[group['ref']] else ''))
        else:
            note('未能确定本行对应哪一张采购订单' if not group['has_po']
                 else '本行所写的采购 PO 号在本次所用的采购订单文件夹里没有找到对应文件')
    picked = [name for name in chosen if name not in blocked]
    result.selected = [by_file[name] for name in sorted(picked, key=lambda name: int(name[1:]))]
    blocked_ids = {id(by_file[name].snapshot) for name in blocked}
    result.incomplete.update(rid for rid, files in result.by_row.items() if files & blocked_ids)
    stats['selected'] = len(result.selected)
    stats['multi_version_files'] = len(blocked)
    stats['failed_segments'] = sum(1 for _, code in outcomes if code)
    if failed:
        result.notes.append(f'采购订单选单未完成（{"、".join(failed)}），未能确定的采购订单本次没有读取。')
    kept = set(picked) | blocked
    rest = [entry['name'] for entry in entries if entry['file'] not in kept]
    if failed:
        if rest:
            result.notes.append('因选单未完成，以下采购订单文件本次未读取：' + '、'.join(rest))
    else:
        unread(rest)
    stats['elapsed_ms'] = round((monotonic() - started) * 1000)
    return result
