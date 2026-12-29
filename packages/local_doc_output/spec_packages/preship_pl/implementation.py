"""出货前PL：在用户已确认的PL上逐行补采购PO（右侧第一列）和工厂简称（右侧第二列）。

本包不重算或调整任何包装、数量和排序；只读输入快照，只向授权单元格补写，其余原样保留。
"""
from __future__ import annotations

import hashlib
import json
import math
import unicodedata
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
from contextvars import copy_context
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import column_index_from_string

import io

from local_doc_output.ai_structuring import safe_failure_diagnostic
from local_doc_output.phase_b.runtime import CandidateArtifact, PackageExecutionResult
from local_doc_output.source_materials import AITextMaterial
from .common import OpenedWorkbook, comparable, open_snapshot, text
from .matching import DeliveryIndex, decide_row, _issue
from .notice_adapter import _candidate_text, build_notices
from .recognition import (DeliveryStep, PLRow, PLStep, delivery_records, deterministic_layouts)
from .writer import CellWrite, patch_workbook

SPEC_VERSION = 'v1.2'
REF_HEADER, FACTORY_HEADER = '采购PO及来源', '工厂简称'


def unique(snapshots):
    seen, kept, aliases = {}, [], []
    for snapshot in snapshots:
        key = (snapshot.material_id, snapshot.sha256)
        if key in seen:
            aliases.append((snapshot, seen[key]))
        else:
            seen[key] = snapshot
            kept.append(snapshot)
    return kept, aliases


def column_hidden(ws, number):
    for dimension in ws.column_dimensions.values():
        low = dimension.min or column_index_from_string(dimension.index)
        high = dimension.max or low
        if low <= number <= high and dimension.hidden:
            return True
    return False


def column_width(ws, number):
    for dimension in ws.column_dimensions.values():
        low = dimension.min or column_index_from_string(dimension.index)
        high = dimension.max or low
        if low <= number <= high and dimension.width:
            return dimension.width
    return ws.sheet_format.defaultColWidth or 8.43


def wrapped_height(ws, coordinate, text):
    """Row height a wrapped text needs at the unchanged column width (same estimate as the template packages)."""
    cell = ws[coordinate]
    size = float(cell.font.sz or 11)
    capacity = max(1.0, (column_width(ws, cell.column) - 1.5) * 11.0 / max(8.0, size))
    units = lambda line: sum(2 if unicodedata.east_asian_width(c) in {'W', 'F'} else 1 for c in line)
    lines = sum(max(1, math.ceil(units(line) / capacity)) for line in text.split('\n'))
    return lines * size * 1.35 + 3


def write_obstacle(ws, coordinate):
    """Reason a cell may not receive text, or None. Only empty or plain-text cells are writable."""
    cell = ws[coordinate]
    if isinstance(cell, MergedCell):
        return '目标是合并区域的非左上格'
    if cell.hyperlink:
        return '目标含超链接'
    if cell.value is not None and cell.data_type != 's':
        return '要补写的单元格已有公式、数字、日期或错误值'
    if column_hidden(ws, cell.column):
        return '目标列已隐藏'
    return None


def plan_columns(book: OpenedWorkbook, plan):
    """Reuse existing right-side columns; otherwise append adjacent ones after the used table."""
    ws = book.formulas[plan.sheet]
    rows = list(plan.product_rows) + ([plan.header_row] if plan.header_row else [])

    def occupied(number):
        letter = get_column_letter(number)
        return any(book.display(plan.sheet, f'{letter}{r}').strip() for r in rows)

    used = max([c.column for r in rows for c in ws[r] if not isinstance(c, MergedCell) and book.display(plan.sheet, c.coordinate).strip()] or [1])
    first, second = plan.ref_col, plan.factory_col
    created_first = created_second = False
    notes = []
    if first is None and second is not None:
        number = column_index_from_string(second) - 1
        if number >= 1 and not occupied(number):
            first, created_first = get_column_letter(number), True
        else:
            notes.append('工厂简称列左侧没有可用的采购PO列')
    elif first is None:
        first, created_first = get_column_letter(used + 1), True
    if second is None and first is not None:
        number = column_index_from_string(first) + 1
        if occupied(number):
            notes.append('采购PO列右侧相邻列已有其他内容，不能新增工厂简称列')
        else:
            second, created_second = get_column_letter(number), True
    return first, second, created_first, created_second, notes


def build_sheet(book: OpenedWorkbook, plan, index, mappings):
    ws = book.formulas[plan.sheet]
    first, second, created_first, created_second, notes = plan_columns(book, plan)
    writes, decisions = [], []
    for row in plan.product_rows:
        parsed = plan.rows.get(row) or PLRow(row)
        if parsed.zero_quantity:
            continue
        ref_text = book.display(plan.sheet, f'{first}{row}') if first and not created_first else ''
        factory_text = book.display(plan.sheet, f'{second}{row}') if second and not created_second else ''
        decision = decide_row(parsed, index, mappings, factory_cell_text=factory_text)
        decision['unmapped_codes'] = []
        decision['ref_cell'] = f'{first}{row}' if first else None
        decision['factory_cell'] = f'{second}{row}' if second else None

        if decision['po_action'] == 'fill':
            blocked = None if first else '未能确定采购PO写入列'
            blocked = blocked or write_obstacle(ws, f'{first}{row}')
            if blocked:
                decision['po_action'], decision['po_final'] = 'none', None
                decision['issues'].append(_issue('WRITE_BLOCKED', reason_detail=blocked))
            else:
                po = decision['po_final']
                decision['historical_factory'] = any(
                    '取自历史包装' in book.display(plan.sheet, ref.cell)
                    for ref in (*parsed.factory_names, *parsed.factory_codes))
                new = po if not ref_text.strip() else f'{po}；{ref_text}'
                writes.append(CellWrite(plan.sheet, f'{first}{row}', new,
                                        style_from=(get_column_letter(column_index_from_string(first) - 1) + str(row)
                                                    if column_index_from_string(first) > 1 else None)))
        if decision['factory_action'] == 'fill':
            blocked = None if second else '工厂简称写入列被其他内容占用'
            blocked = blocked or write_obstacle(ws, f'{second}{row}')
            if blocked:
                decision['factory_action'], decision['factory_final'] = 'none', None
                decision['issues'].append(_issue('WRITE_BLOCKED', reason_detail=blocked))
            else:
                writes.append(CellWrite(plan.sheet, f'{second}{row}', decision['factory_final'],
                                        style_from=f'{first}{row}' if first else None))
        decisions.append(decision)

    # A longer text must never be cut off by its neighbour: wrap automatically at the unchanged column width.
    by_cell = {w.coordinate: w for w in writes}
    for decision in decisions:
        if not any(w.coordinate in (decision['ref_cell'], decision['factory_cell']) for w in writes):
            continue
        for coordinate in (decision['ref_cell'], decision['factory_cell']):
            if not coordinate or isinstance(ws[coordinate], MergedCell):
                continue
            planned = by_cell.get(coordinate)
            shown = planned.text if planned else book.display(plan.sheet, coordinate)
            if not shown.strip():
                continue
            stored = ws.row_dimensions[decision['row']].height
            needed = wrapped_height(ws, coordinate, shown)
            height = needed if stored is not None and needed > stored else None
            if planned:
                planned.wrap, planned.row_height = True, height
            else:
                new = CellWrite(plan.sheet, coordinate, None, wrap=True, row_height=height)
                writes.append(new)
                by_cell[coordinate] = new

    # Headers are written only into empty header cells of columns this run had to create.
    header_writes = []
    if plan.header_row:
        for letter, created, label in ((first, created_first, REF_HEADER), (second, created_second, FACTORY_HEADER)):
            if letter and created and any(w.coordinate.startswith(letter) and w.coordinate[len(letter):].isdigit() for w in writes):
                coordinate = f'{letter}{plan.header_row}'
                if not book.display(plan.sheet, coordinate).strip() and write_obstacle(ws, coordinate) is None:
                    prev = get_column_letter(column_index_from_string(letter) - 1) + str(plan.header_row) \
                        if column_index_from_string(letter) > 1 else None
                    header_writes.append(CellWrite(plan.sheet, coordinate, label, style_from=prev))
    widths = {}  # 列宽保持不变，较长文本靠自动换行完整显示
    return {'sheet': plan.sheet, 'columns': (first, second), 'created': (created_first, created_second),
            'rows': decisions, 'product_count': len(plan.product_rows), 'writes': writes + header_writes, 'widths': widths, 'notes': notes,
            'issues': plan.issues, 'header_row': plan.header_row}


def same_content(original: bytes, produced: bytes, written):
    """Independent readback: every cell outside the authorized writes keeps value, formula and merge."""
    a = load_workbook(io.BytesIO(original), data_only=False, keep_links=True)
    b = load_workbook(io.BytesIO(produced), data_only=False, keep_links=True)
    try:
        if a.sheetnames != b.sheetnames:
            raise ValueError('工作表名称或顺序改变')
        for name in a.sheetnames:
            x, y = a[name], b[name]
            if sorted(map(str, x.merged_cells.ranges)) != sorted(map(str, y.merged_cells.ranges)):
                raise ValueError(f'「{name}」合并区域改变')
            if x.print_area != y.print_area:
                raise ValueError(f'「{name}」打印区域改变')
            for row in range(1, max(x.max_row, y.max_row) + 1):
                for col in range(1, max(x.max_column, y.max_column) + 1):
                    coordinate = f'{get_column_letter(col)}{row}'
                    if (name, coordinate) in written:
                        continue
                    if x[coordinate].value != y[coordinate].value:
                        raise ValueError(f'「{name}」{coordinate}值改变')
            for key in written:
                if key[0] == name and y[key[1]].value != written[key]:
                    raise ValueError(f'「{name}」{key[1]}未按授权内容写入')
    finally:
        a.close()
        b.close()


class PreshipPLPackage:
    def __init__(self, descriptor):
        self.descriptor = descriptor

    def required_material_content(self, *, material_snapshots, state_bytes, workspace):
        kept, _ = unique(material_snapshots)
        return frozenset((s.material_id, s.source_name) for s in kept if s.content_view.error_code is None)

    def describe_failure(self, error):
        return '本次未能生成出货前 PL。原件和已保存的文件仍保留。请查看报告，或到技术维护页下载处理记录核对具体文件和原因。'

    # ------------------------------------------------------------------ execute ---------------------------------
    def execute(self, context):
        service = context.services.services.get('ai.text.generate')
        kept, aliases = unique(context.material_snapshots)
        failures, opened = [], []
        diagnostics = {'spec_version': SPEC_VERSION, 'duplicate_materials': len(aliases), 'model_calls': 0,
                       'delivery': [], 'files': []}
        try:
            records = self._delivery(kept, service, failures, diagnostics, opened)
            if not records:
                raise ValueError('没有可读取的订单交期管理表记录，无补齐依据；未生成出货前PL。' + '；'.join(failures))
            index = DeliveryIndex(records)
            pl_snapshots = [s for s in kept if s.material_id == 'confirmed_pl']
            if not pl_snapshots:
                raise ValueError('没有已确认的预估PL。')
            plans = self._recognize(pl_snapshots, service, failures, diagnostics, opened, context)
            mappings = [dict(m, source=f'{book.name} / {p.sheet} / {m["cell"]}')
                        for snapshot, book, parsed in plans for p in parsed['sheets'] for m in p.code_mappings]
            artifacts, files, used_names = [], [], set()
            for snapshot, book, parsed in plans:
                sheets = [build_sheet(book, plan, index, mappings) for plan in parsed['sheets']]
                if not sheets:
                    failures.append(f'「{snapshot.source_name}」未识别到PL主业务表，未生成该文件')
                    continue
                stem = Path(snapshot.source_name).stem
                name, serial = f'{stem}_出货前PL.xlsx', 1
                while name.casefold() in used_names:
                    serial += 1
                    name = f'{stem}__{serial}_出货前PL.xlsx'
                used_names.add(name.casefold())
                target = context.candidate_directory / name
                try:
                    self._produce(book, sheets, target)
                except (ValueError, KeyError, OSError) as error:
                    target.unlink(missing_ok=True)
                    failures.append(f'「{snapshot.source_name}」无法完成补写并核对文件（{error}），本次未输出该文件')
                    continue
                artifacts.append(CandidateArtifact('preship_workbooks', target))
                files.append({'name': snapshot.source_name, 'output': name, 'sheets': sheets})
            if not artifacts:
                raise ValueError('没有任何PL形成可交付输出。' + '；'.join(failures))
            for snapshot in context.material_snapshots:
                if hashlib.sha256(Path(snapshot.snapshot_path).read_bytes()).hexdigest() != snapshot.sha256:
                    raise ValueError('本次使用的材料在处理期间发生了变动，未生成可保存的文件。请重新处理')
            return self._result(files, artifacts, failures, diagnostics)
        finally:
            for book in opened:
                book.close()

    # ---------------------------------------------------------------- delivery table ----------------------------
    def _delivery(self, kept, service, failures, diagnostics, opened):
        records, seen = [], set()
        for snapshot in (s for s in kept if s.material_id == 'delivery_table'):
            if snapshot.content_view.error_code is not None:
                failures.append(f'交期管理表「{snapshot.source_name}」内容不可读（{snapshot.content_view.error_code}）')
                continue
            try:
                book = open_snapshot(snapshot)
                opened.append(book)
                layouts, how = deterministic_layouts(book), 'header_contract'
                if not layouts:
                    if service is None:
                        raise ValueError('交期管理表的表头与本功能要求不一致，应用也未提供智能服务来识别。请核对表头或检查智能服务设置')
                    step = DeliveryStep(self.descriptor, book)
                    layouts = step.run(service)['layouts']
                    diagnostics['model_calls'] += step.call_count
                    how = 'model_columns'
                found = delivery_records(book, layouts)
                for record in found:
                    key = (record.file, record.sheet, record.row)
                    if key not in seen:
                        seen.add(key)
                        records.append(record)
                diagnostics['delivery'].append({'file': book.name, 'sha256': book.sha256, 'mode': how,
                                                'layouts': layouts, 'records': len(found)})
            except Exception as error:
                if 'cancel' in (type(error).__name__ + str(error)).lower():
                    raise
                failures.append(f'交期管理表「{snapshot.source_name}」无法读取（{safe_failure_diagnostic(error).code}）')
        return records

    # ---------------------------------------------------------------- PL recognition ---------------------------
    def _recognize(self, pl_snapshots, service, failures, diagnostics, opened, context):
        def work(snapshot):
            if snapshot.content_view.error_code is not None:
                return snapshot, None, None, f'内容不可读（{snapshot.content_view.error_code}）'
            try:
                book = open_snapshot(snapshot)
            except Exception as error:
                return snapshot, None, None, f'无法打开（{safe_failure_diagnostic(error).code}）'
            if service is None:
                return snapshot, book, None, '应用未提供智能服务'
            try:
                step = PLStep(self.descriptor, book)
                parsed = step.run(service)
                return snapshot, book, (parsed, step.call_count, step.repaired), None
            except Exception as error:
                if 'cancel' in (type(error).__name__ + str(error)).lower():
                    raise
                return snapshot, book, None, f'识别未完成（{safe_failure_diagnostic(error).code}）；不采用部分响应'
        concurrency = min(int(context.services.services.get('run.model_concurrency', 1)),
                          len(pl_snapshots)) or 1
        if concurrency > 1:
            with ThreadPoolExecutor(max_workers=concurrency, thread_name_prefix='preship-pl') as pool:
                results = [f.result() for f in [pool.submit(copy_context().run, work, s) for s in pl_snapshots]]
        else:
            results = [work(s) for s in pl_snapshots]
        plans = []
        for snapshot, book, outcome, error in results:
            if book is not None:
                opened.append(book)
            if error:
                failures.append(f'PL「{snapshot.source_name}」{error}')
                continue
            parsed, calls, repaired = outcome
            diagnostics['model_calls'] += calls
            diagnostics['files'].append({'file': snapshot.source_name, 'sha256': snapshot.sha256,
                                         'model_calls': calls, 'evidence_repair': repaired})
            plans.append((snapshot, book, parsed))
        return plans

    # ---------------------------------------------------------------- write & verify ---------------------------
    def _produce(self, book, sheets, target):
        writes = [w for s in sheets for w in s['writes']]
        widths = {s['sheet']: s['widths'] for s in sheets if s['widths']}
        produced, outcome = patch_workbook(book.data, writes, widths)
        for sheet in sheets:
            for decision in sheet['rows']:
                for key, role in (('ref_cell', 'po'), ('factory_cell', 'factory')):
                    coordinate = decision[key]
                    error = outcome.get((sheet['sheet'], coordinate)) if coordinate else None
                    if error and decision[role + '_action'] == 'fill':
                        decision[role + '_action'] = 'none'
                        decision[role + '_final'] = None
                        decision['issues'].append(_issue('WRITE_BLOCKED', reason_detail=error))
        # A failed individual cell was not patched; rebuild once so readback expects exactly the applied set.
        applied = [w for w in writes if outcome[(w.sheet, w.coordinate)] is None]
        if len(applied) != len(writes):
            produced, _ = patch_workbook(book.data, applied, widths)
        same_content(book.data, produced, {(w.sheet, w.coordinate): w.text for w in applied if w.text is not None})
        target.write_bytes(produced)

    # ---------------------------------------------------------------- report -----------------------------------
    def _result(self, files, artifacts, failures, diagnostics):
        total = filled_po = filled_name = open_rows = 0
        for file in files:
            for sheet in file['sheets']:
                total += sheet['product_count']
                for d in sheet['rows']:
                    filled_po += d['po_action'] == 'fill'
                    filled_name += d['factory_action'] == 'fill'
                    open_rows += bool(d['issues'])
        if filled_po == 0 and filled_name == 0:
            summary = f'本次未补齐任何采购PO或工厂简称：共{total}行货物明细，{open_rows}行有未解决提示；输出文件内容与确认PL一致。'
        else:
            summary = (f'已补入采购PO {filled_po}行、工厂简称 {filled_name}行；共{total}行货物明细，'
                       f'{open_rows}行仍有提示（已保留原内容）。')
        if failures:
            summary += f' 另有{len(failures)}项文件级问题未能处理。'
        lines = [summary, '本次只补写右侧采购PO及来源引用列、工厂简称列；产品、数量、包装、排序与其余原内容保持不变。']
        for file in files:
            for sheet in file['sheets']:
                for note in sheet['notes']:
                    lines.append(f'「{file["name"]}」·「{sheet["sheet"]}」{note}')
                for d in sheet['rows']:
                    for issue in d['issues']:
                        ids = '，'.join(x for x in (f'PI {d["pi"]}' if d.get('pi') else '',
                                                     f'PO {"、".join(d["po_existing"])}' if d.get('po_existing') else '') if x)
                        lines.append(f'「{file["name"]}」·「{sheet["sheet"]}」第{d["row"]}行' + (f'（{ids}）' if ids else '') +
                                     f'：{issue["reason"]}{_candidate_text(issue)}；{issue["action"]}')
        lines.extend(failures)
        notices = build_notices(
            [{'name': f['name'], 'sheets': [{'sheet': s['sheet'], 'columns': s['columns'], 'rows': s['rows'], 'product_count': s['product_count']}
                                            for s in f['sheets']]} for f in files], summary)
        for text_line in failures:
            notices['items'].append({'level': 'important', 'category': 'recognition', 'kind': 'uncertain', 'field': '文件处理',
                                     'title': '文件级处理问题', 'message': text_line, 'effect': '', 'action': '处理后重新执行',
                                     'sources': [], 'group_key': 'file:' + text_line})
        diagnostics['rows'] = [dict(d, file=f['name'], sheet=s['sheet']) for f in files for s in f['sheets'] for d in s['rows']]
        diagnostics['failures'] = failures
        diagnostics['user_notices'] = notices
        diagnostics = json.loads(json.dumps(diagnostics, ensure_ascii=False, default=str))
        return PackageExecutionResult(tuple(artifacts), None, summary, '\n'.join(lines), diagnostics)
