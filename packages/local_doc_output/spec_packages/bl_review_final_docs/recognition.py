"""Bounded model steps on the shared AI contract; no provider, OCR or routing here."""
from __future__ import annotations

import json
import re
from concurrent.futures import ThreadPoolExecutor
from contextlib import nullcontext
from contextvars import copy_context
from collections import Counter, defaultdict
from copy import deepcopy
from pathlib import Path
from subprocess import SubprocessError
from time import monotonic
from local_doc_output.ai_structuring import AITextRequest, AIStructuringError, StructuredResultError, structure_business_input, safe_failure_diagnostic
from local_doc_output.source_materials import AITextMaterial
from .answer_shape import tidy
from .evidence import MissingFormulaCache, comparable, display_page_region, json_text, text, protected_region
from .guards import COVERAGE_CODE, coverage_feedback, coverage_notices, pl_coverage_gaps, with_merged_view


def recognition_policy():
    return json.loads(Path(__file__).with_name('recognition_policy.json').read_text(encoding='utf-8'))


def _length_failure(error):
    """Read the adapter's existing safe metadata for this request only."""
    seen = set()
    while error is not None and id(error) not in seen:
        seen.add(id(error))
        diagnostic = getattr(error, 'operation_diagnostic', None)
        if isinstance(diagnostic, dict) and diagnostic.get('request_identity'):
            attempts = [item for item in diagnostic.get('attempts', [])
                        if isinstance(item, dict) and item.get('request_identity') == diagnostic['request_identity']]
            if attempts:
                return (attempts[-1].get('response') or {}).get('finish_reason') == 'length'
        error = error.__cause__ or error.__context__
    return False


def compact_material(material, *, workbook=False, images=None):
    content = material.content
    if workbook:
        # Only the application's redundant framing is removed. Source cells,
        # worksheet/merge boundaries, formula caches and BIFF identity survive.
        content = '\n'.join(line for line in content.splitlines()
                            if line not in {'SOURCE_ROW_BEGIN', 'SOURCE_ROW_END'}
                            and not line.startswith('SOURCE_ROW_TOKEN '))
    return AITextMaterial(material.source_name, content,
                          material.images if images is None else tuple(images))


_STYLE_KEYS = ('font', 'alignment', 'borders')
_STYLE_LEGEND = (
    '样式几何采用索引表。每个 style_groups 的样式编号对应 '
    '[字体索引,对齐索引,边框索引,格地址或横向范围列表]。前三项分别在同名属性数组按零起点索引查原属性；'
    '格地址、范围、工作表、空白样式连续区、原行高和列宽的含义不变。'
)


def _style_geometry_json(layout):
    original = json_text(layout)
    attributes = {key: [] for key in _STYLE_KEYS}
    lookup = {key: {} for key in _STYLE_KEYS}
    sheets = []
    for sheet in layout:
        groups = {}
        for style_id, facts in sheet['style_groups'].items():
            entry = []
            for key in _STYLE_KEYS:
                value = json_text(facts[key])
                if value not in lookup[key]:
                    lookup[key][value] = len(attributes[key])
                    attributes[key].append(facts[key])
                entry.append(lookup[key][value])
            groups[style_id] = [*entry, facts['cells']]
        sheets.append({**sheet, 'style_groups': groups})
    packed = _STYLE_LEGEND + json_text({'属性': attributes, '工作表': sheets})
    if len(packed) < len(original) and len(packed.encode('utf-8')) < len(original.encode('utf-8')):
        return packed
    return original


def _template_material(source, images):
    material = compact_material(source.material, workbook=source.workbook is not None, images=images)
    if source.workbook is not None:
        blanks = [dict(sheet=ws.title, cell=ws.cell(region.min_row, region.min_col).coordinate,
                       merged_range=str(region)) for ws in source.workbook
                  for region in ws.merged_cells.ranges
                  if ws.cell(region.min_row, region.min_col).value in (None, '')]
        # Empty styled cells can be real address/party slots without merges.
        # Preserve this geometry inside the existing content footprint; no
        # business role or writable coordinate is inferred by the executor.
        from openpyxl.cell.cell import MergedCell
        from openpyxl.utils.cell import get_column_letter
        layout = []
        for ws in source.workbook:
            populated = [c for row in ws for c in row if c.value not in (None, '')]
            if not populated:
                continue
            bottom, right = max(c.row for c in populated), max(c.column for c in populated)
            runs = []
            for row in ws.iter_rows(max_row=bottom, max_col=right):
                start = previous = None
                for cell in row:
                    usable = not isinstance(cell, MergedCell) and cell.value in (None, '') and cell.has_style
                    if usable:
                        if start is None: start = cell
                        previous = cell
                    elif start is not None:
                        runs.append(start.coordinate if start == previous else start.coordinate + ':' + previous.coordinate)
                        start = previous = None
                if start is not None:
                    runs.append(start.coordinate if start == previous else start.coordinate + ':' + previous.coordinate)
            styles = {}
            for row in ws.iter_rows(max_row=bottom, max_col=right):
                start = previous = None
                def record_style(first, last):
                    if first is None:
                        return
                    key = str(first.style_id)
                    if key not in styles:
                        styles[key] = dict(font=dict(name=first.font.name, size=first.font.sz,
                            bold=first.font.b, italic=first.font.i),
                            alignment=dict(horizontal=first.alignment.horizontal,
                                vertical=first.alignment.vertical, wrap=first.alignment.wrap_text,
                                indent=first.alignment.indent),
                            borders={side: getattr(first.border, side).style
                                     if getattr(first.border, side) else None
                                     for side in ('left', 'right', 'top', 'bottom')}, cells=[])
                    styles[key]['cells'].append(first.coordinate if first == last
                        else first.coordinate + ':' + last.coordinate)
                for cell in row:
                    if isinstance(cell, MergedCell):
                        record_style(start, previous); start = previous = None
                    elif start is None:
                        start = previous = cell
                    elif cell.style_id == start.style_id:
                        previous = cell
                    else:
                        record_style(start, previous); start = previous = cell
                record_style(start, previous)
            layout.append(dict(sheet=ws.title, content_bounds='A1:'+get_column_letter(right)+str(bottom),
                styled_blank_ranges=runs, style_groups=styles,
                column_widths={key: value.width for key, value in ws.column_dimensions.items()
                               if value.min is None or value.min <= right},
                row_heights={str(key): value.height for key, value in ws.row_dimensions.items()
                             if key <= bottom and value.height is not None}))
        if layout:
            material = AITextMaterial(material.source_name,
                material.content + '\n原内容区域内样式几何（含未合并空行；同字体/对齐/边框的延续及原列宽可用于判别栏位，仅证据，不赋予业务含义）：' + _style_geometry_json(layout), material.images)
        if blanks:
            material = AITextMaterial(material.source_name,
                material.content + '\n原表已有的空白合并栏位锚点（不是新增字段；是否可补写由你按上下文判断）：' + json_text(blanks), material.images)
    return material


def initial_material(source):
    if source.workbook is not None:
        selected = ()
    else:
        # Text presence does not make a PDF page visually redundant: stamps,
        # selection marks and column boundaries may exist only in the page image.
        # Send already-rendered images in the same request, without an extra call.
        selected = tuple(source.material.images)
    material = _template_material(source, selected)
    available = [dict(sheet=i.worksheet_name, page=i.page_number) for i in source.material.images]
    if available:
        material = AITextMaterial(material.source_name,
            material.content + '\n可按需查看的本来源原图位置：' + json_text(available), material.images)
    return material


# 单次等待上限：留存记录里首选模型正常最长 175 秒、备用模型最长 452 秒。
ANSWER_WAIT_SECONDS = 600
_CONTENT_ROLES = frozenset({'', 'invoice', 'pl', 'bl', 'purchase_order'})
KNOWN_ROLES = frozenset({'invoice', 'pl', 'bl', 'shipping_notice', 'grouping', 'other', 'purchase_order', 'product_master',
                    'packaging_master', 'factory_master', 'delivery_table', 'customer_table'})
_ROLE_WORDS = {'commercialinvoice': 'invoice', '发票': 'invoice', 'packinglist': 'pl', '箱单': 'pl', '装箱单': 'pl',
               'billoflading': 'bl', 'hbl': 'bl', 'mbl': 'bl', '提单': 'bl', '出货通知': 'shipping_notice', '出货通知单': 'shipping_notice'}


def _is_blank_document(doc):
    """只写了单据种类、没有引用任何原件位置的一份，等于没有读；提单只写了单号的也一样。"""
    if not isinstance(doc, dict):
        return True
    role = text(doc.get('role')).lower()
    if role not in _CONTENT_ROLES:
        return False
    pending = [doc]
    while pending:
        item = pending.pop()
        if isinstance(item, list):
            pending.extend(item)
        elif isinstance(item, dict):
            for key, value in item.items():
                if key == 'identity_ref' and role == 'bl':
                    continue
                if (str(key).endswith('ref') or key == 'anchor') and isinstance(value, dict) and any(value.values()):
                    return False
                if key in ('pl_layout', 'master_layout') and isinstance(value, dict) and value.get('columns'):
                    return False
                pending.append(value)
    return True


class RecognitionStep:
    def __init__(self, descriptor, phase, policy=None, *, purposes=(), request_gate=None, extract_purpose=None,
                 reference_context=False):
        self.descriptor = descriptor
        self.phase = phase
        self.purposes = purposes
        self.request_gate = request_gate
        self.extract_purpose = extract_purpose
        self.reference_context = reference_context
        self.last_response = ''
        self.correction = ''
        self.row_review_prompt = ''
        self.policy = policy or recognition_policy()
        self.initial_effort = self.policy['initial_effort']
        if phase == 'EXTRACT':
            self.initial_effort = self.policy.get('extract_initial_effort', self.initial_effort)
        elif phase == 'RELATE':
            self.initial_effort = self.policy.get('relate_initial_effort', self.initial_effort)
        self.effort = self.initial_effort
        self.review_used = False
        self.retried = False  # 回答残缺重问过一次；与核对内容的那一次复核分开计
        self.call_count = 0
        self.response_keys = set()
        self.request_stats = []
        self.recovery = None
        self.needs_relations = False
        self.needs_header_checks = False
        self.needs_links = False  # 箱单有货物行，应当交回逐行对应
        self.folder = None  # 这份文件放在哪个输入文件夹

    def _task_prompt(self):
        prompt = Path(__file__).with_name('prompt.txt').read_text(encoding='utf-8')
        if '\n## EXTRACT\n' in prompt and '\n## RELATE\n' in prompt:
            common, phases = prompt.split('\n## EXTRACT\n', 1)
            extract, relate = phases.split('\n## RELATE\n', 1)
            prompt = common + '\n' + (extract if self.phase == 'EXTRACT' else relate)
        if self.purposes and set(self.purposes) & {'customs_workbooks', 'packing_handoff'}:
            scoped = Path(__file__).with_name('prompt_procurement.txt').read_text(encoding='utf-8')
            common, phases = scoped.split('\n## EXTRACT\n', 1)
            extract, relate = phases.split('\n## RELATE\n', 1)
            phase_prompt = extract if self.phase == 'EXTRACT' else relate
            if set(self.purposes) <= {'customs_workbooks', 'packing_handoff'}:
                prompt = common + '\n' + phase_prompt
            else:
                prompt += '\n' + phase_prompt
        if self.phase == 'EXTRACT' and 'packing_handoff' in self.purposes:
            prompt += '\n' + Path(__file__).with_name('prompt_packing.txt').read_text(encoding='utf-8')
        if 'customs_workbooks' in self.purposes:
            scoped = Path(__file__).with_name('prompt_customs.txt').read_text(encoding='utf-8')
            common, phases = scoped.split('\n## EXTRACT\n', 1)
            extract, relate = phases.split('\n## RELATE\n', 1)
            prompt += '\n' + common + '\n' + (extract if self.phase == 'EXTRACT' else relate)
        if self.reference_context:
            prompt = Path(__file__).with_name('prompt_notice.txt').read_text(encoding='utf-8')
        if self.purposes:
            labels = {'review_report': 'BL审核', 'final_workbooks': '最终Invoice和PL（客户）',
                      'customs_workbooks': '最终Invoice和PL（报关）与C1', 'packing_handoff': '客户产品包装基础表交接'}
            chosen = [key + '（' + label + '）' for key, label in labels.items() if key in self.purposes]
            priority = '用户本次选择：' + '、'.join(chosen) + '。先完成这些目的需要的原件事实与关系。'
            if (not self.reference_context and self.phase == 'EXTRACT'
                    and set(self.purposes) & {'customs_workbooks', 'packing_handoff'}):
                priority += ('本阶段先完整定位原件实际货物行及对应字段，保留零数量货行。'
                    '结合货物、装箱数量和包装明细判断本单据承担的Invoice与PL角色，同页可兼具两个角色。'
                    '角色由实际业务内容决定，标题、文件名或某个固定表头不能代替整体判断。'
                    '采购引用和物理包装标识分别依据原栏含义绑定，原PI/PO空白保持空白。'
                    '已确认PL角色时，以pl_layout的实际rows和columns或逐行customs_rows声明全部货物行，'
                    '金额、客户代码或BL缺项各自保留未知，已有行与原值继续输出。')
            elif self.phase == 'RELATE' and set(self.purposes) & {'customs_workbooks', 'packing_handoff'}:
                priority += '本阶段使用已识别原行建立本次需要的明确对应和作用范围，事实不足处保留未知。'
            if 'final_workbooks' in self.purposes and not self.reference_context:
                if self.phase == 'EXTRACT':
                    priority += ('同时识别客户原表的既有补写位置，用targets声明；'
                        '空业务值不妨碍定位已有栏位，原值另在fields保留。')
                else:
                    priority += ('本次还须完成客户原表局部补写：结合已附原表与本批关联材料，'
                        '用template_plans确认各Invoice/PL的已有补写位置；'
                        '首轮targets为空只是待判断，不能当作原表不存在栏位。'
                        '具体歧义保留未知，不新造字段或移动既有内容。')
            prompt = priority + '\n\n' + prompt
        if self.extract_purpose == 'audit':
            prompt += ('\n本来源分路：audit。只识别审核和补写需用的原件身份、原表头、货物概述、计量口径、'
                       '可写与保护范围。货物只给审核实际用的概述及证据，不重复报关分路的逐行内容。'
                       '货物原文须逐格可回读；若同时引用描述和其他原格的编号，分别引用实际原格，不把未引用文字拼入描述。'
                       '不报报关逐行字段、包装组或逐行计价。')
        elif self.extract_purpose == 'customs':
            prompt += ('\n本来源分路：customs。只识别报关需要的原件角色、单号与原格、逐行报关事实、'
                       '组、表头、来源和数量金额；货物仍按全部实际原行。不要复述审核用货物概述、'
                       '审核指标、可写位置与保护范围。与审核路是同一原件，不是另一批货。')
        return prompt

    def build_ai_request(self, source_materials):
        prompt = self.row_review_prompt or self._task_prompt()
        parts = [prompt, f'\n本次阶段：{self.phase}。只返回此阶段JSON。']
        images = []
        for material in source_materials:
            parts.extend((f'\n来源定位（不是业务身份）：{material.source_name}', material.content))
            images.extend(material.images)
        if self.correction:
            parts.extend(('\n一次有界复核。保留有效来源事实，修正下述结构、来源或关系声明；依据上方相关原材料，不重述未受影响的结论。',
                          self.correction))
        self.call_count += 1
        prompt = '\n'.join(parts)
        self.request_stats.append(dict(phase=self.phase, reasoning_effort=self.effort,
            package_prompt_characters=len(prompt), package_prompt_utf8_bytes=len(prompt.encode('utf-8')),
            image_count=len(images), image_bytes=sum(len(image.data) for image in images),
            max_tokens_source='application_plan'))
        if self.extract_purpose:
            self.request_stats[-1]['extract_purpose'] = self.extract_purpose
        return AITextRequest(prompt, tuple(images), reasoning_effort=self.effort,
                             thinking_policy=None, attempt_timeout_seconds=ANSWER_WAIT_SECONDS)

    def parse_ai_response(self, response):
        self.last_response = response.content
        if self.request_stats:
            self.request_stats[-1]['response_characters'] = len(response.content)
            if response.usage is not None:
                self.request_stats[-1].update({key: getattr(response.usage, key)
                    for key in ('input_tokens', 'output_tokens', 'total_tokens')})
        start = response.content.find('{')
        if start < 0:
            raise ValueError('缺少顶层JSON对象')
        value, _ = json.JSONDecoder(parse_float=str).raw_decode(response.content[start:])
        if not isinstance(value, dict):
            raise ValueError('顶层必须为JSON对象')
        # 复核时模型有时照着复核材料的外层键把整份结果再包一层；内层才是本阶段结果。
        for wrapper in ('recognized_facts', 'recognized_relations'):
            if isinstance(value.get(wrapper), dict) and not ({'documents', 'groups', 'customs_links'} & set(value)):
                value = value[wrapper]
        self.response_keys = set(value)
        value = tidy(value)
        key = 'documents' if self.phase == 'EXTRACT' else 'groups'
        if self.phase == 'EXTRACT' and self.correction and 'patches' in value and 'documents' not in value:
            if isinstance(value.get('patches'), dict):
                value['patches'] = [value['patches']]
            if not isinstance(value.get('patches'), list):
                raise ValueError('$.patches必须为数组')
        else:
            if isinstance(value.get(key), dict):
                value[key] = [value[key]]
            elif self.phase == 'RELATE' and not isinstance(value.get(key), list):
                value[key] = []
            if not isinstance(value.get(key), list):
                raise ValueError(f'$.{key}必须为数组；没有结果用[]，不能遗漏')
            if self.phase == 'EXTRACT':
                self._known_roles(value['documents'])
                self._keyed_fields(value['documents'])
                self._require_content(value)
            elif self.phase == 'RELATE' and self.recovery == 'relations' and not _relates_anything(value):
                raise ValueError('复核回答整个空白')
            elif self.needs_relations and not self.correction:
                # 有提单和对照单据时，仅分组齐全不代表做过逐项对照。只要求至少一项，不按项数追问。
                if self.needs_header_checks:
                    if not any(check.get('field') and check.get('bl_id') and check.get('reference_ids')
                               for check in value.get('header_checks') or ()):
                        raise ValueError('对照关系整个空白')
                elif not _relates_anything(value):
                    raise ValueError('对照关系整个空白')
            elif self.needs_links and not self.correction and not any(value.get('customs_links') or ()):
                raise ValueError('逐行对应整个空白')
        # Optional null arrays mean no observations, not a failed batch.
        for optional in ('issues', 'equivalent_bl_views', 'customer_matches', 'notice_matches',
                         'reference_sets', 'cargo_checks', 'header_checks', 'template_plans', 'visual_requests'):
            if value.get(optional) is None:
                value[optional] = []
            elif not isinstance(value[optional], list):
                value[optional] = [value[optional]]
        if self.phase == 'RELATE':
            for group in value['groups']:
                if isinstance(group, dict):
                    for optional in ('invoice_ids', 'pl_ids', 'bl_ids', 'shipping_notice_ids', 'measurements', 'limitations'):
                        if group.get(optional) is None:
                            group[optional] = []
        # Additional explanatory keys are not a reason to discard source facts.
        return value

    def _known_roles(self, documents):
        """识别服务偶尔不用约定的词写单据种类，或漏写。这样的单据后面哪里都用不上，会被当成“没有放”。"""
        for doc in documents:
            if not isinstance(doc, dict):
                continue
            role = text(doc.get('role')).strip().lower()
            word = ''.join(filter(str.isalpha, role))
            role = _ROLE_WORDS.get(word, word if word in KNOWN_ROLES else role)
            if role not in KNOWN_ROLES and not _is_blank_document(doc):
                if self.folder == 'draft_bl':
                    role = 'bl'  # 使用者放在待核对提单里，内容也读出来了，只是没有按约定写种类。
                elif self.folder == 'drafts_and_bl' and not self.correction:
                    raise ValueError('$.documents[].role必须用约定的种类')
            if role or 'role' in doc:
                doc['role'] = role

    def _keyed_fields(self, documents):
        """识别服务偶尔把发票、箱单、提单的 fields 写成一串没有名字的值，程序不知道哪个值是哪一项：
        先重问一次，仍这样就只舍去 fields。出货通知的这种写法由 _normalize_notice_fields 处理。
        只列了各项的名字、没有一项写内容或位置的，也重问一次；不然表头各项不核对，报告也不提。"""
        for doc in documents:
            if not isinstance(doc, dict) or text(doc.get('role')).lower() not in _CONTENT_ROLES:
                continue
            fields = doc.get('fields')
            # 通知文件夹里认出的发票、箱单、提单这一遍只用种类，不必重问。
            if fields and not self.correction and not self.reference_context and (
                    isinstance(fields, list) or not any(name in json_text(fields) for name in ('"value"', '"ref"'))):
                raise ValueError('$.documents[].fields必须按字段键给出value和ref')
            if isinstance(fields, list):
                doc['fields'] = {}

    def _require_content(self, value):
        """识别服务偶尔正常结束却只交回空壳；先按已有的一次重问处理，不当成“没有这份单据”。"""
        documents = value['documents']
        if not documents and self.folder in {'drafts_and_bl', 'draft_bl'} and not self.correction and not value.get('visual_requests'):
            raise ValueError('$.documents是空的')
        if not documents or value.get('visual_requests') or not all(map(_is_blank_document, documents)):
            return
        # 通知文件夹里认出的发票、箱单、提单只报种类，由后面的完整读法取内容。
        if self.reference_context and any(isinstance(doc, dict) and text(doc.get('role')) for doc in documents):
            return
        # 重问后仍只写出单据种类的照旧往下走；连种类都没有的，报告这份文件没有读到。
        if not self.correction or not any(isinstance(doc, dict) and text(doc.get('role')) for doc in documents):
            raise ValueError('$.documents里没有任何原件内容')

    def invoke(self, service, materials):
        started = monotonic()
        count = len(self.request_stats)
        try:
            with self.request_gate if self.request_gate is not None else nullcontext():
                started = monotonic()
                return structure_business_input(self, service, materials)
        finally:
            if len(self.request_stats) > count:
                ended = monotonic()
                self.request_stats[-1]['elapsed_ms'] = round((ended - started) * 1000)
                if self.extract_purpose:
                    self.request_stats[-1].update(started_monotonic=started, finished_monotonic=ended)

    def run(self, service, materials):
        try:
            return self.invoke(service, materials)
        except AIStructuringError as error:
            length = _length_failure(error)
            if (self.review_used if length else self.retried or not isinstance(error, StructuredResultError)):
                raise
            if length:
                self.review_used = True
            else:
                self.retried = True
            self.recovery = 'length' if length else 'structure'
            self.effort = self.policy.get('binding_review_effort', 'low')
            # An unusable/truncated response is not source evidence. Repeating
            # its whole body can consume the recovery's input/output budget.
            self.correction = json_text({'failure': self.recovery,
                'instruction': '依据所附原件重新给出完整有效JSON；不续写截断正文。使用已有布局/原格引用，省去重复原值、空键和逐行推理说明，保留全部真实货行、零值与关系。'})
            return self.invoke(service, materials)
        finally:
            # Raw provider payloads are used only for the one in-memory repair.
            self.last_response = self.correction = ''


_PURCHASE_PRICING_FIELDS = frozenset({'value_added_tax', 'tax_included', 'tax_term', 'customs_currency'})
_PURCHASE_HEADER_FIELDS = frozenset({'po_number', 'factory', 'factory_code', 'pi_number'})
NOTICE_QUANTITY_BASIS_FIELDS = (
    'customs_quantity_unit_declared', 'customs_quantity_basis', 'customs_packing_basis',
    'customs_quantity_unit',
)
_NOTICE_PRICING_FIELDS = ('customs_amount_basis', 'customs_declarant_note')
_NOTICE_CUSTOMS_FIELDS = frozenset({
    *NOTICE_QUANTITY_BASIS_FIELDS,
    'currency', 'customs_currency', 'export_currency', 'customs_shipper',
})
_C1_INVOICE_HEADER_FIELDS = frozenset({'invoice_no', 'invoice_date', 'buyer_name', 'buyer_address', 'trade_term', 'trade_place'})
_C1_PL_HEADER_FIELDS = frozenset({
    'pl_date', 'port_of_loading', 'final_destination', 'final_destination_country',
    'trade_term', 'trade_place', 'bottom_marks', 'bottom_brand', 'container_seal', 'invoice_no',
    'shipping_marks', 'shipping_mark', 'marks', 'marks_and_numbers',
})
_AUDIT_SCOPE_FIELDS = frozenset({
    'port_of_loading', 'port_of_discharge', 'vessel', 'voyage', 'vessel_voyage',
    'container_seal', 'notify_relation', 'container_type', 'freight_term',
    'place_of_delivery', 'place_of_receipt', 'final_destination', 'forwarding_agent', 'forwarding_agent_name',
    'forwarder_name', 'forwarder_address', 'forwarder_contact',
    'shipping_marks', 'shipping_mark', 'marks', 'marks_and_numbers',
    *(f'{party}_{part}' for party in ('shipper', 'consignee', 'notify') for part in ('name', 'address', 'contact')),
})
_SELLER_EVIDENCE_FIELDS = frozenset({'seller_name', 'seller_address', 'seller_contact'})
# 只作对照用：客户 PO 号对提单唛头，贸易条款帮助判断运费应是预付还是到付。
_REFERENCE_FIELDS = frozenset({'customer_po_no', 'trade_term'})
_MARK_FIELDS = frozenset({'shipping_marks', 'shipping_mark', 'marks', 'marks_and_numbers'})
_BL_PO_FIELDS = ('customer_po_no', 'po_numbers', 'po_number', 'po_no')
_FREIGHT_CHOICE = re.compile(r'freight\s+(?:prepaid|collect)', re.I)
_CONTAINER_UNIT = re.compile(r'containers?|container\(s\)|cntrs?|个?柜|集装箱', re.I)


def _notice_fields_for_purposes(purposes):
    return ((_AUDIT_SCOPE_FIELDS if 'review_report' in purposes else set())
            | (_NOTICE_CUSTOMS_FIELDS if {'customs_workbooks', 'packing_handoff'} & set(purposes) else set())
            | (set(_NOTICE_PRICING_FIELDS) if 'customs_workbooks' in purposes else set()))


def _normalize_notice_fields(doc):
    items = doc.get('fields')
    if doc.get('role') != 'shipping_notice' or not isinstance(items, list):
        return
    fields, ambiguous, observations = {}, set(), []
    for entry in items:
        if not isinstance(entry, dict):
            continue
        key = entry.get('key')
        if not isinstance(entry.get('ref'), dict):
            continue
        if not key and _FREIGHT_CHOICE.fullmatch(text(entry.get('value')).strip()):
            key = 'freight_term'  # 没写名字，但值本身就是运费条款的固定写法，不会是别的项
        if not isinstance(key, str) or not key:
            if isinstance(entry.get('value'), str) and entry['value']:
                observations.append({k: entry[k] for k in ('value', 'ref', 'confirmed', 'scope') if k in entry})
            continue
        item = {k: v for k, v in entry.items() if k != 'key'}
        if key in {'cargo', 'metrics'}:
            collection = doc.get(key)
            if not isinstance(collection, list):
                collection = doc[key] = []
            if item not in collection:
                collection.append(item)
        elif key in fields and fields[key] != item:
            ambiguous.add(key)
        else:
            fields[key] = item
    doc['fields'] = {key: item for key, item in fields.items() if key not in ambiguous}
    if observations:
        doc['_unclassified_notice_observations'] = observations


def _normalize_party_fields(doc, source, document_number):
    fields = doc.get('fields')
    if not isinstance(fields, dict):
        return []
    sheet = doc.get('sheet')
    errors = []
    parts = ('name', 'address', 'contact')
    for role in ('shipper', 'consignee', 'notify'):
        nested = fields.get(role)
        for part in parts:
            key = f'{role}_{part}'
            alternate = (fields.get(f'{role}.{part}'), nested.get(part) if isinstance(nested, dict) else None)
            if not any(isinstance(item, dict) for item in alternate):
                continue
            bound = {}
            for item in (fields.get(key), *alternate):
                ref = item.get('ref') if isinstance(item, dict) else None
                if (not isinstance(ref, dict) or ref.get('sheet', sheet) != sheet
                        or ref.get('document_id') or item.get('document_id')):
                    continue
                try:
                    value, location = source.field_value(item, sheet=sheet, label=key)
                except (ValueError, KeyError, TypeError):
                    continue
                if value:
                    bound.setdefault(value, (item, location))
            if len(bound) == 1:
                selected, _ = next(iter(bound.values()))
                fields[key] = selected
            elif len(bound) > 1:
                first, *_ = bound.values()
                fields[key] = {**first[0], 'confirmed': False}
                errors.append(dict(document=document_number, field=key, ref=first[0]['ref'],
                    problem='同一主体字段的可回查声明不一致，请核对所列主体及原格。'
                            + '；'.join(location for _, location in bound.values())))
            fields.pop(f'{role}.{part}', None)
        if isinstance(nested, dict):
            remaining = {key: value for key, value in nested.items() if key not in parts}
            if remaining:
                fields[role] = remaining
            else:
                fields.pop(role)
    return errors


def _normalize_notice_notify_relation(doc, source):
    if doc.get('role') != 'shipping_notice':
        return
    fields = doc.get('fields')
    name = fields.get('notify_name') if isinstance(fields, dict) else None
    if not isinstance(name, dict) or name.get('same_as') != 'consignee':
        return
    sheet = doc.get('sheet')
    ref = name.get('ref')
    if (not isinstance(ref, dict) or ref.get('sheet', sheet) != sheet or ref.get('document_id')
            or name.get('document_id')):
        return
    try:
        value, _ = source.field_value(name, sheet=sheet, label='Notify显式关系')
    except (ValueError, KeyError, TypeError):
        return
    if not value:
        return
    explicit = fields.get('notify_relation')
    if explicit is not None:
        if (not isinstance(explicit, dict) or explicit.get('same_as') != 'consignee'
                or explicit.get('ref') != ref or explicit.get('value') != name.get('value')):
            return  # Keep competing declarations for the existing comparison.
    else:
        fields['notify_relation'] = name
    fields.pop('notify_name')


def _bound_notice_observations(doc, source):
    observations = []
    claims = doc.get('_unclassified_notice_observations')
    for claim in claims if isinstance(claims, list) else ():
        if not isinstance(claim, dict) or claim.get('confirmed') is False:
            continue
        ref = claim.get('ref')
        sheet = doc.get('sheet')
        if not isinstance(ref, dict) or (sheet and ref.get('sheet', sheet) != sheet):
            continue
        try:
            value, _ = source.field_value(claim, sheet=sheet, label='原件未分类观察')
        except (TypeError, ValueError, KeyError):
            continue
        if value and value == claim.get('value'):
            observation = {'value': value, 'ref': claim['ref']}
            if isinstance(claim.get('scope'), str) and claim['scope']:
                observation['model_scope'] = claim['scope']
            if observation not in observations:
                observations.append(observation)
    return observations


def _bound_notice_roles(doc, source, purposes):
    fields = doc.get('fields') or {}
    if not isinstance(fields, dict):
        return [], []
    needs = []
    if 'review_report' in purposes:
        needs.extend((('柜型', ('container_type',)), ('通知方名称或明确关系', ('notify_name', 'notify_relation'))))
    if 'customs_workbooks' in purposes:
        needs.extend((('报关件数口径', NOTICE_QUANTITY_BASIS_FIELDS), ('报关金额口径', _NOTICE_PRICING_FIELDS)))

    covered = set()
    decided = set()
    for key, claim in fields.items():
        if not isinstance(claim, dict):
            continue
        if claim.get('confirmed') is False and not claim.get('value'):
            decided.add(key)
            continue
        try:
            value, location = source.field_value(claim, sheet=doc.get('sheet'), label=key)
        except (TypeError, ValueError, KeyError):
            continue
        if value:
            covered.add((location, value))
            decided.add(key)

    observations = []
    for entry in _bound_notice_observations(doc, source):
        location = source.location(entry['ref'], sheet=doc.get('sheet'))
        if (location, entry['value']) not in covered:
            observations.append(entry)
    return [(label, keys) for label, keys in needs if not decided.intersection(keys)], observations


def _notice_role_feedback(documents, source, purposes):
    feedback = []
    for index, doc in enumerate(documents, 1):
        if not isinstance(doc, dict) or doc.get('role') != 'shipping_notice':
            continue
        missing, observations = _bound_notice_roles(doc, source, purposes)
        if missing and observations:
            fields = {label: keys for label, keys in missing}
            feedback.append(dict(document=index, notice_role_gaps=fields, unclassified_observations=observations,
                problem='这份本票出货通知仍有可回查原文，已选用途的若干关键角色没有得到可绑定事实。'
                        '逐项查看下列实际原格，只给缺项中能从原件确定的字段和值；没有该事项或不适用于本票时明确保留无值，'
                        '不要重抄已有字段，也不要将普通金额、币种、品名或包装计数当成申报口径。'))
    return feedback


def _prune_doc_for_purposes(doc, purposes):
    _normalize_notice_fields(doc)
    raw_fields = doc.get('fields')
    if isinstance(raw_fields, dict) and 'customs_header_row' in raw_fields:
        chr_item = raw_fields.pop('customs_header_row')
        if 'customs_header_row' not in doc:
            chr_val = chr_item.get('value') if isinstance(chr_item, dict) else chr_item
            if isinstance(chr_val, int):
                doc['customs_header_row'] = chr_val
            elif isinstance(chr_val, str) and chr_val.strip().isdecimal():
                doc['customs_header_row'] = int(chr_val.strip())
    role = str(doc.get('role') or '').lower()
    if role == 'shipping_notice' and isinstance(raw_fields, dict):
        shipper = raw_fields.pop('shipper', None)
        if isinstance(shipper, dict):
            for part in ('name', 'address', 'contact'):
                item = shipper.get(part)
                ref = item.get('ref') if isinstance(item, dict) else None
                if isinstance(ref, dict) and not ref.get('document_id'):
                    raw_fields.setdefault('shipper_' + part, item)
    if not purposes:
        return
    purpose_set = set(purposes)
    has_audit = 'review_report' in purpose_set
    has_final = 'final_workbooks' in purpose_set
    has_customs = 'customs_workbooks' in purpose_set
    has_c1 = bool(purpose_set & {'customs_workbooks', 'packing_handoff'})

    allowed_fields = None
    if role == 'bl' and isinstance(raw_fields, dict) and not _MARK_FIELDS & set(raw_fields):
        # 提单上印的 PO 号就是唛头；识别服务多半照 Invoice 的叫法写成客户 PO 号。
        if key := next((name for name in _BL_PO_FIELDS if raw_fields.get(name)), None):
            raw_fields['shipping_marks'] = raw_fields.pop(key)
    if role == 'bl' and isinstance(doc.get('metrics'), list):  # 几个柜已在柜型里核对，不是货物数量。
        doc['metrics'] = [item for item in doc['metrics']
                          if not (isinstance(item, dict) and _CONTAINER_UNIT.fullmatch(text(item.get('unit')).strip()))]
    if role == 'bl':
        allowed_fields = _AUDIT_SCOPE_FIELDS if (has_audit or has_final) else set()
    elif role == 'shipping_notice':
        allowed_fields = _notice_fields_for_purposes(purpose_set)
    elif role == 'purchase_order':
        allowed_fields = _PURCHASE_HEADER_FIELDS if has_c1 else set()
        if has_customs:
            allowed_fields |= _PURCHASE_PRICING_FIELDS
    elif role in {'product_master', 'packaging_master', 'factory_master', 'delivery_table'}:
        allowed_fields = set()
    elif role == 'invoice':
        allowed_fields = (((_AUDIT_SCOPE_FIELDS | _SELLER_EVIDENCE_FIELDS | _REFERENCE_FIELDS) if (has_audit or has_final) else set())
                          | (_C1_INVOICE_HEADER_FIELDS if has_c1 else set())
                          | (_C1_PL_HEADER_FIELDS if (has_c1 and doc.get('pl_layout')) else set()))
    elif role == 'pl':
        allowed_fields = (((_AUDIT_SCOPE_FIELDS | _SELLER_EVIDENCE_FIELDS | _REFERENCE_FIELDS) if (has_audit or has_final) else set())
                          | (_C1_PL_HEADER_FIELDS if has_c1 else set()))

    if has_customs and role in {'invoice', 'pl', 'purchase_order'}:
        allowed_fields = allowed_fields | {'customs_amount_basis'}
    if 'packing_handoff' in purpose_set and role in {'invoice', 'pl'}:
        allowed_fields = allowed_fields | {'customer_code', 'customer_name'}
    if allowed_fields is not None and isinstance(raw_fields, dict):
        doc['fields'] = {k: v for k, v in raw_fields.items() if k in allowed_fields}
    if not has_c1 and isinstance(doc.get('c1_header'), dict):
        header = doc['c1_header']
        doc['c1_header'] = ({'bottom_marks': header['bottom_marks']}
                            if has_audit and role in {'invoice', 'pl'} and 'bottom_marks' in header else {})
    if role in {'purchase_order', 'product_master', 'packaging_master', 'factory_master', 'delivery_table'}:
        doc['metrics'] = []
        doc['targets'] = []
        doc['cargo'] = []
    elif role == 'shipping_notice' and not has_audit:
        doc['metrics'] = []
    elif role in {'invoice', 'pl'} and not has_audit:
        metrics = doc.get('metrics') or []
        doc['metrics'] = [m for m in metrics if isinstance(m, dict) and m.get('kind') == 'quantity'] if has_c1 else []
    if role not in {'invoice', 'pl'} or not (has_final or has_customs):
        doc['targets'] = []
    if not has_audit and role != 'bl':
        doc['cargo'] = []


def _declared_field_value(source, doc, key, item):
    sheet = doc.get('sheet')
    if doc.get('role') == 'shipping_notice' and key in _NOTICE_PRICING_FIELDS and isinstance(item, dict):
        ref = item.get('ref')
        cells = ref.get('cells') if isinstance(ref, dict) else None
        value = item.get('value')
        if (source.workbook is not None and isinstance(cells, list) and len(cells) > 1
                and isinstance(value, str) and value and item.get('confirmed') is not False):
            if (ref.get('sheet', sheet) != sheet or 'cell' in ref
                    or not all(isinstance(c, str) for c in cells) or len(set(cells)) != len(cells)):
                raise ValueError('通知金额说明的引用格不明确')
            location = source.location(ref, sheet=sheet, label=key)
            parts = [source.workbook[sheet][c].value for c in cells]
            if all(isinstance(part, str) and part for part in parts):
                if any(value == separator.join(parts) for separator in ('', ' ', '\n')):
                    return value, location
            raise ValueError('通知金额说明未完整对应所引原格原文')
    return source.field_value(item, sheet=sheet, label=key)


def _relates_anything(value):
    """只列出一份单据的分组没有形成对照；其他列表仍可独立提供有效内容。"""
    if any(isinstance(item, list) and any(item) for name, item in value.items() if name not in {'issues', 'groups'}):
        return True
    for group in value.get('groups') or ():
        if isinstance(group, dict):
            ids = {ident for key in ('invoice_ids', 'pl_ids', 'bl_ids', 'shipping_notice_ids')
                   if isinstance(group.get(key), list) for ident in group[key] if isinstance(ident, str) and ident}
            if len(ids) >= 2:
                return True
    return False


def _one_cell_each(metrics):
    """A model may describe a component group compactly with ref.cells.
    Expand only that representation; keep its role/scope/aggregation."""
    found = []
    for metric in metrics:
        ref = metric.get('ref') or {} if isinstance(metric, dict) else {}
        ref = ref if isinstance(ref, dict) else {}
        cells = ref.get('cells')
        if isinstance(cells, list) and cells and not ref.get('cell'):
            found.extend({**metric, 'ref': {**{k:v for k,v in ref.items() if k != 'cells'}, 'cell':cell}}
                         for cell in cells)
        else:
            found.append(metric)
    return found


def _source_feedback(payload, source, purposes=()):
    errors = []
    for index, doc in enumerate(payload['documents']):
        if not isinstance(doc, dict):
            continue
        if doc.get('role') == 'shipping_notice':
            _normalize_notice_fields(doc)
        errors.extend(_normalize_party_fields(doc, source, index + 1))
        _prune_doc_for_purposes(doc, purposes)
        _normalize_notice_notify_relation(doc, source)
        doc['metrics'] = _one_cell_each(doc.get('metrics') or [])
        fields = doc.get('fields') or {}
        # Respect the model's own source span instead of treating its retained
        # label as part of the business value. No header vocabulary is coded.
        for target in doc.get('targets') or []:
            keys = target.get('fields') if isinstance(target, dict) else None
            if not isinstance(keys, list) or len(keys) != 1 or not isinstance(keys[0], str):
                continue
            item = fields.get(keys[0])
            if not isinstance(item, dict):
                continue
            ref = item.get('ref') or {}
            if ref.get('cell') != target.get('cell') or ref.get('sheet', doc.get('sheet')) != target.get('sheet', doc.get('sheet')):
                continue
            before, prefix, suffix = (text(target.get(k)) for k in ('before', 'prefix', 'suffix'))
            if before.startswith(prefix) and before.endswith(suffix) and len(prefix)+len(suffix) <= len(before):
                if comparable(item.get('value')) == comparable(before):
                    item['value'] = before[len(prefix):len(before)-len(suffix) if suffix else len(before)]
        # Field names are the write protocol, not a source-header vocabulary.
        # Let the model choose the supported meaning; never alias it in code.
        from .business import FIELD_LABELS, container_seal_contains_own_type, unprotected_container_spacing
        if source.workbook is not None and doc.get('role') in {'invoice', 'pl'}:
            header = doc.get('c1_header')
            cabinet = fields.get('container_type') or (header.get('container_type') if isinstance(header, dict) else None)
            for bucket in (fields, header):
                if not isinstance(bucket, dict) or 'container_seal' not in bucket or not cabinet:
                    continue
                scoped = {**doc, 'fields': {'container_seal': bucket['container_seal'], 'container_type': cabinet}}
                if container_seal_contains_own_type(scoped, source, only_type=True):
                    bucket.pop('container_seal')
        if doc.get('role') == 'bl' and container_seal_contains_own_type(doc, source):
            errors.append(dict(document=index+1, field='container_seal',
                ref=fields['container_seal'].get('ref'),
                problem='柜封混入了同一原页另列的柜型。只重判柜号和封号组合，沿用实际原页位置；柜型单列，不写进柜封。'))
        for target in doc.get('targets') or []:
            if not isinstance(target, dict):
                continue
            target_fields = target.get('fields')
            if not isinstance(target_fields, list) or not target_fields or any(
                    not isinstance(key, str) or key not in FIELD_LABELS for key in target_fields):
                errors.append(dict(document=index+1, target=target,
                    supported_fields=list(FIELD_LABELS),
                    problem='补写语义键不在执行合同中；请按原栏位含义选择支持的字段并保持fields和targets一致。只可审核的字段不列targets，不自动改名或删除有效栏位。'))
        # Conflicting semantic declarations go back to the model. Do not
        # silently remove protection or override the model's chosen target.
        if source.workbook is not None:
            regions = []
            for position, protected in enumerate(doc.get('protected_ranges') or []):
                try:
                    sheet, bounds = protected_region(protected, doc.get('sheet'), source.workbook.sheetnames)
                    regions.append((protected, sheet, bounds))
                except (ValueError, TypeError) as error:
                    errors.append(dict(document=index+1, protected_range_index=position,
                        protected_range=protected, problem=str(error)))
            for target in doc.get('targets') or []:
                if not isinstance(target, dict):
                    continue
                name = target.get('sheet', doc.get('sheet'))
                try:
                    cell = source.workbook[name][target.get('cell')]
                    if text(target.get('before')) != text(cell.value):
                        errors.append(dict(document=index+1, target=target, actual_before=text(cell.value),
                            problem='before必须为该锚点完整原文（含标签和原分隔），不是剔除标签后的空业务值。请依据原文重判prefix/suffix和补写字段，不改原单据。'))
                    before, prefix, suffix = (text(target.get(k)) for k in ('before', 'prefix', 'suffix'))
                    if unprotected_container_spacing(doc, source, target, before, prefix, suffix):
                        errors.append(dict(document=index+1, target=target, actual_before=before,
                            problem='柜封为空，但目标区段把标签与柜型间的原分隔空白一并删了。只修正该落点，'
                                    '根据原格将隔开标签及柜型的原字符留在prefix和suffix，保留原标签、柜型和分隔。'))
                    conflicts = []
                    for protected, protected_sheet, bounds in regions:
                        left, top, right, bottom = bounds
                        if protected_sheet == name and left <= cell.column <= right and top <= cell.row <= bottom:
                            conflicts.append(protected)
                    if conflicts:
                        errors.append(dict(document=index+1, ref=dict(sheet=name, cell=cell.coordinate),
                            original=text(cell.value), fields=target.get('fields'), protected_ranges=conflicts,
                            problem='同次识别将已有补写位置同时列入保护区。请根据原表业务含义重判落点或保护范围；不直接移除保护，不覆盖无关明细、编号、日期或条款。'))
                except (ValueError, KeyError, TypeError, AttributeError) as error:
                    errors.append(dict(document=index+1, target=target, problem='补写位置或保护范围无法回查：' + str(error)))
        metrics = [m for m in doc.get('metrics') or [] if isinstance(m, dict) and m.get('confirmed') is not False]
        literal_fields = list((doc.get('fields') or {}).items()) + [('货物内容', item) for item in doc.get('cargo') or []]
        if (doc.get('role') == 'invoice' and doc.get('identity')
                and (not purposes or set(purposes) & {'review_report', 'final_workbooks', 'customs_workbooks'})):
            literal_fields.append(('单据编号', {'value': doc['identity'], 'ref': doc.get('identity_ref', {})}))
        # 本行品牌也是原文事实；错格引用与普通字段一起进入既有来源复核。
        for row in doc.get('customs_rows') or []:
            claim = row.get('customs_assessment') if isinstance(row, dict) else None
            item = claim.get('line_brand') if isinstance(claim, dict) else None
            if isinstance(item, dict) and not (item.get('ref') or {}).get('visual'):
                literal_fields.append(('line_brand', item))
        for label, item in literal_fields:
            try:
                _declared_field_value(source, doc, label, item)
            except (ValueError, KeyError, TypeError) as error:
                problem = str(error)
                if label == '单据编号':
                    problem += '；请在本 Invoice 原页重判 identity 和 identity_ref；若同一错误引用也用于 c1_header.invoice_no，请一并更正。无法定位时留空，不借其他文件确认。'
                errors.append(dict(document=index+1, field=label, ref=item.get('ref') if isinstance(item, dict) else None,
                                   problem=problem))
        if doc.get('role') == 'product_master':
            for row in doc.get('customs_rows') or []:
                if not isinstance(row, dict):
                    continue
                sheet = (row.get('anchor') or {}).get('sheet', doc.get('sheet'))
                for label, item in (row.get('fields') or {}).items():
                    if not isinstance(item, dict) or not isinstance(item.get('value'), str):
                        continue
                    ref = item.get('ref') or {}
                    if not isinstance(ref, dict) or ref.get('visual'):
                        continue
                    try:
                        source.field_value(item, sheet=sheet, label=label)
                    except (ValueError, KeyError, TypeError) as error:
                        original = None
                        if source.workbook is not None:
                            try:
                                original = '\n'.join(text(source.workbook[ref.get('sheet', sheet)][cell].value)
                                                     for cell in ref.get('cells') or [ref.get('cell')])
                            except (ValueError, KeyError, TypeError, AttributeError):
                                pass
                        errors.append(dict(document=index+1, field=label, ref=ref,
                            model_value=item.get('value'), original=original,
                            problem=str(error) + '；请按所引原格重判该字段，程序不代改值。'))
        read_values, missing = {}, []
        for position, metric in enumerate(metrics):
            if not text(metric.get('unit')).strip():
                continue  # A3: 原件自身缺失单位（如无单位数量格）不触发浪费的复核调用
            try:
                read_values[position] = source.measurement(metric, sheet=doc.get('sheet'))
            except MissingFormulaCache:
                missing.append((position, metric))
            except (ValueError, KeyError, TypeError) as error:
                if str(error) == '原来源未给出明确单位':
                    continue
                errors.append(dict(document=index+1, kind=metric.get('kind'), ref=metric.get('ref'),
                                   scope=metric.get('scope'), aggregation=metric.get('aggregation'),
                                   unit_ref=metric.get('unit_ref'), problem=str(error)))
        # An uncertain formula total may still have readable detail. Ask the
        # model to recover that scope; do not promote the uncertain value.
        for metric in doc.get('metrics') or []:
            if not isinstance(metric, dict) or metric.get('confirmed') is not False or metric.get('aggregation') != 'total':
                continue
            ref = metric.get('ref')
            if not isinstance(ref, dict):
                continue
            fact = source.facts.get((ref.get('sheet', doc.get('sheet')), ref.get('cell')))
            if fact is not None and fact.is_formula:
                try:
                    fact.numeric_value()
                except ValueError:
                    missing.append((-1, metric))
        for position, metric in missing:
            components = [(i, m) for i, m in enumerate(metrics)
                if m.get('kind') == metric.get('kind') and m.get('scope') == metric.get('scope')
                and (m.get('kind') != 'quantity' or m.get('unit_basis', m.get('unit')) == metric.get('unit_basis', metric.get('unit')))
                and m.get('aggregation') == 'component']
            complete = bool(components) and all(m.get('components_complete') is True and i in read_values
                                                for i, m in components)
            if complete:
                complete = len({read_values[i]['location'] for i, _ in components}) == len(components)
            if metric.get('aggregation') == 'total' and complete:
                continue  # A usable complete detail set already supplies this total.
            ref = metric.get('ref') or {}
            formula = ''
            if source.workbook is not None:
                formula = text(source.workbook[ref.get('sheet', doc.get('sheet'))][ref['cell']].value)
            errors.append(dict(document=index+1, kind=metric.get('kind'), scope=metric.get('scope'),
                ref=ref, formula=formula, recognized_components=len(components),
                problem='原公式没有数字缓存，且同指标/范围尚无明确完整、可读、不重复的明细集合。请依据原公式引用与原表上下文补齐或澄清明细及其完整性；不要凭另一份单据反推或编造缓存。'))
        errors.extend(dict(document=index+1, **item) for item in _group_span_feedback(doc, source))
        errors.extend(dict(document=index+1, **item) for item in _group_total_feedback(doc))
        from .source_layout import master_layout_feedback
        errors.extend(master_layout_feedback(doc, source, index=index))
    return errors


GROUP_TOTALS = ('pallet_count', 'group_net_kg', 'group_gross_kg', 'group_cbm')


PRICING_KEY_PROBLEM = ('计价行的金额和币种须用协议键 customs_amount、customs_currency 声明（整列时写在 pl_layout.columns）；'
                       '本来源给了金额类字段却没有任何 customs_amount，或只给了币种没有金额。请按原件改用这两个键，'
                       '原件确实没有金额就在 issues 说明。')


def _pricing_key_feedback(documents, source=None):
    """键名是写入协议：模型把金额写成别的键时交给同一次复核改正，代码里不起别名、不猜哪个键是金额。"""
    def keys(doc):
        layout = doc.get('pl_layout') if isinstance(doc.get('pl_layout'), dict) else {}
        columns = layout.get('columns') if isinstance(layout.get('columns'), dict) else {}
        yield set(columns)
        for row in doc.get('customs_rows') or ():
            if isinstance(row, dict) and isinstance(row.get('fields'), dict):
                yield set(row['fields'])
    docs = [(i, d) for i, d in enumerate(documents) if isinstance(d, dict)]
    sets = {i: list(keys(d)) for i, d in docs}
    priced = any('customs_amount' in k for found in sets.values() for k in found)
    protocol = {'customs_amount', 'customs_currency', 'complete_unit_price', 'pricing_quantity', 'pricing_unit',
                'currency_decimals'}

    def drifted(found):
        # 模型自己起的金额类键名（amount、currency、unit_price 等）说明原件有计价内容，只是没按协议键写。
        return any(isinstance(name, str) and name not in protocol
                   and any(word in name.lower() for word in ('amount', 'currency', 'price'))
                   for k in found for name in k)
    from .source_layout import _col_index
    from .exchange_sources import price_cell_conflicts

    workbook = getattr(source, 'workbook', None)
    feedback = []
    for index, doc in docs:
        for row, key, problem in price_cell_conflicts(doc, source):
            feedback.append(dict(document=index + 1, role=doc['role'], invoice_pricing=doc['role'] == 'invoice',
                                 anchor=row['anchor'], field=key, ref=row['fields'][key]['ref'], problem=problem))
        visual = doc.get('customs_columns')
        declared_currency = visual.get('customs_currency') if isinstance(visual, dict) else None
        sheet = doc.get('sheet')
        if (doc.get('role') == 'invoice' and declared_currency is not None
                and workbook is not None and sheet in workbook.sheetnames
                and any('customs_amount' in k for k in sets[index])
                and not any('customs_currency' in k for k in sets[index])):
            ws = workbook[sheet]
            column = _col_index(ws, declared_currency)
            if column is not None:
                item = dict(document=index + 1, role='invoice', field='customs_currency', invoice_pricing=True,
                            column=declared_currency,
                            problem='已在可见布局声明币种列，但计价行没有绑定币种。请引用原件明确标注币种的格，'
                                    '将同范围共用值补到 pl_layout.columns.customs_currency，或按计价行补。'
                                    '列中金额数字不等于币种。原件确未写明就说明，不猜值。')
                row = doc.get('customs_header_row')
                if type(row) is int and 1 <= row <= ws.max_row:
                    cell = ws.cell(row, column)
                    if cell.value not in (None, ''):
                        item['ref'] = dict(sheet=sheet, cell=cell.coordinate)
                feedback.append(item)
        partial = any('customs_currency' in k and 'customs_amount' not in k for k in sets[index])
        if partial or (not priced and drifted(sets[index])):
            feedback.append(dict(document=index + 1, role=doc.get('role'), invoice_pricing=doc.get('role') == 'invoice',
                                 problem=PRICING_KEY_PROBLEM))
    return feedback


def _english_description_feedback(documents, source):
    """Clarify the semantic role of a column selected by the model, without aliasing it."""
    from .source_layout import _col_index

    workbook = source.workbook
    if workbook is None:
        return []
    feedback = []
    for index, doc in enumerate(documents, 1):
        if not isinstance(doc, dict) or doc.get('role') not in {'invoice', 'pl'}:
            continue
        layout = doc.get('pl_layout')
        if not isinstance(layout, dict) or not layout.get('rows'):
            continue
        sheet = layout.get('sheet') or doc.get('sheet')
        columns = layout.get('columns')
        if sheet not in workbook.sheetnames or not isinstance(columns, dict) or columns.get('english_description'):
            continue
        if any(isinstance(row, dict) and (row.get('fields') or {}).get('english_description')
               for row in doc.get('customs_rows') or []):
            continue
        ws = workbook[sheet]
        column = _col_index(ws, columns.get('description'))
        if column is None:
            continue
        item = dict(document=index, role=doc['role'], field='english_description', column=columns['description'],
                    problem='PL已经声明实际货物行及description列，但英文描述角色尚未给出。只复核此已声明列与货物范围：'
                            '若原件确是同一批货物的英文描述，给 pl_layout.columns.english_description 及实际原列；'
                            '若只个别行有独立英文原格，只给适用行及原格。中文、混合货描、包装说明等不要自动当英语描述，'
                            '不同角色保留现有description，确无英文原据可保留未知。不要翻译或借其他文件补。')
        header_row = doc.get('customs_header_row')
        if type(header_row) is int and 1 <= header_row <= ws.max_row:
            cell = ws.cell(header_row, column)
            if cell.value not in (None, ''):
                item['ref'] = dict(sheet=sheet, cell=cell.coordinate)
        feedback.append(item)
    return feedback


INVOICE_ROWS_CODE = 'INVOICE_PRICING_ROWS_MISSING'
INVOICE_ROWS_PROBLEM = ('本 Invoice 没有声明任何计价行。报关金额要从 Invoice 的计价行取：请按原件用 customs_rows 逐行给出'
                        '各计价行（anchor 为实际行号，fields 给 customs_amount、customs_currency，以及原件有的 customer_model、'
                        'quantity、pi_number、po_number），或在同页 pl_layout 里声明；原件确实没有逐行金额就在 issues 说明。')


def _invoice_rows_feedback(documents):
    """报关时只给行号、不含字段的发票明细也交同一次复核补齐；程序不替模型找行。"""
    found = []
    for index, doc in enumerate(documents):
        if not isinstance(doc, dict) or str(doc.get('role') or '').lower() != 'invoice':
            continue
        layout = doc.get('pl_layout') if isinstance(doc.get('pl_layout'), dict) else {}
        rows = doc.get('customs_rows') or ()
        if not layout.get('rows') and not any(isinstance(row, dict) and row.get('fields') for row in rows):
            found.append(dict(document=index + 1, role='invoice', code=INVOICE_ROWS_CODE,
                              invoice_pricing=True, problem=INVOICE_ROWS_PROBLEM))
    return found


def _c1_header_feedback(documents):
    """在已有来源复核里指出业务字段缺失；不据此增加复核轮次或填值。"""
    found = []
    for index, doc in enumerate(documents):
        if not isinstance(doc, dict):
            continue
        role = doc.get('role')
        required = set()
        if role == 'invoice':
            required.update(('invoice_no', 'invoice_date', 'buyer_name', 'buyer_address'))
        if role == 'pl' or (role == 'invoice' and doc.get('pl_layout')):
            required.update(('pl_date', 'port_of_loading', 'final_destination', 'trade_term', 'trade_place', 'bottom_marks'))
        layout = doc.get('pl_layout') if isinstance(doc.get('pl_layout'), dict) else {}
        if role == 'pl' or (role == 'invoice' and layout):
            header = doc.get('customs_header_row', layout.get('customs_header_row'))
            if type(header) is not int or header < 1:
                found.append(dict(document=index+1, missing_header_fields=['customs_header_row'],
                    problem='未声明原PL表头行，可见报关扩展列无法生成。请依据原表填写customs_header_row，'
                            '给出原有列标题所在行；无法确认则说明，不猜行号。'))
        given = set(doc.get('fields') or {}) | set(doc.get('c1_header') or {})
        missing = sorted(required - given)
        if missing:
            found.append(dict(document=index + 1, missing_header_fields=missing,
                problem='这些C1表头字段尚未给出。请回读本份原件，有明确业务值才在fields或c1_header给值与原格ref；'
                        'identity、invoice_numbers和其他主体角色不替代这些字段。无原文或角色不明仍保留未知，不猜填。'))
    return found


def _quantity_unit_feedback(documents):
    """§15.3：已识别PL数量却未识别产品单位时，交已有的同一次来源复核。"""
    found = []
    for index, doc in enumerate(documents):
        if not isinstance(doc, dict):
            continue
        layout = doc.get('pl_layout') if isinstance(doc.get('pl_layout'), dict) else {}
        if doc.get('role') != 'pl' and not (doc.get('role') == 'invoice' and layout):
            continue
        columns = layout.get('columns') if isinstance(layout.get('columns'), dict) else {}
        if columns.get('quantity_unit'):
            continue
        rows = doc.get('customs_rows') if isinstance(doc.get('customs_rows'), list) else []
        by_row = {r.get('anchor', {}).get('row'): r.get('fields', {}) for r in rows
                  if isinstance(r, dict) and isinstance(r.get('anchor'), dict)
                  and isinstance(r.get('fields'), dict)}
        numbers = layout.get('rows') if isinstance(layout.get('rows'), list) else list(by_row)
        missing = [n for n in numbers if type(n) is int and
                   (columns.get('quantity') or by_row.get(n, {}).get('quantity')) and
                   not by_row.get(n, {}).get('quantity_unit')]
        if missing:
            found.append(dict(document=index + 1, source_rows=missing,
                problem='这些PL货物行已识别产品数量，但没有产品单位，报关数量将无法确定。请回读原件逐行单位或明确的表头单位，'
                        '写quantity_unit及原格ref；全列同单位可在pl_layout.columns给带value/ref的对象。'
                        '混合或原件缺失仍保留未知，不从报关单位倒填。并核对本文件原有的发票号、发票日期、PL日期、'
                        'PL目的地（以及已明确写出国家时的英文PL最终目的国final_destination_country，只写港口未写国家时留空）和表底唛头是否已写进fields或c1_header；identity/invoice_numbers不替代这些取值依据。'))
    return found


def _group_total_feedback(doc):
    """Physical groups were declared, yet no group total: ask once whether the original has such columns."""
    layout = doc.get('pl_layout') if isinstance(doc.get('pl_layout'), dict) else {}
    columns = layout.get('columns') if isinstance(layout.get('columns'), dict) else {}
    rows = doc.get('customs_rows') if isinstance(doc.get('customs_rows'), list) else []
    if not layout.get('groups') or set(columns) & set(GROUP_TOTALS) or any(
            isinstance(r, dict) and isinstance(r.get('fields'), dict) and set(r['fields']) & set(GROUP_TOTALS) for r in rows):
        return []
    return [dict(declared_groups=len(layout['groups']), group_totals=list(GROUP_TOTALS),
        problem='已声明物理组，但未声明任何组总值。若原表有托数、组净重、组毛重或组材积等原列，请在pl_layout.columns给出：'
                '跨行合并的组值格计一次，单行组的本行数值即该组总值；工厂或供应商简称若在原表某列（含只在首行写一次的合并格），'
                '也在columns给factory。原件确无这些列则不必补。')]


def _group_span_feedback(doc, source):
    """Declared physical-group rows outside the anchor's own original cell go back to the model once."""
    from openpyxl.utils.cell import coordinate_from_string
    layout = doc.get('pl_layout') if isinstance(doc.get('pl_layout'), dict) else {}
    sheet = layout.get('sheet', doc.get('sheet'))
    if source.workbook is None or sheet not in source.workbook.sheetnames:
        return []
    ws, found = source.workbook[sheet], []
    for group in layout.get('groups') or []:
        ref = group.get('ref') if isinstance(group, dict) else None
        rows = group.get('rows') if isinstance(group, dict) else None
        try:
            column, row = coordinate_from_string(ref['cell'])
            col = ws[ref['cell']].column
        except (TypeError, KeyError, ValueError, AttributeError):
            continue
        if not isinstance(rows, list):
            continue
        if any(a.min_col <= col <= a.max_col and a.min_row <= row <= a.max_row and a.max_row > a.min_row
               for a in ws.merged_cells.ranges):
            continue  # a multi-row merged anchor already fixes its members
        outside = [i for i in rows if type(i) is int and i != row]
        if outside:
            found.append(dict(group=group, anchor_row=row, rows_outside_anchor=outside,
                problem='物理组成员行不在锚点原格内；请依据托号、托尺寸、组材积等原列核对这些行是否与锚点同在一个物理托上，'
                        '不在则从该组移除，确无依据时只保留锚点行。'))
    return found


def unread_measures(documents, role):
    """一份文件里，这类单据各页合起来仍没有读到的计量项。

    提单没读到的项目无从核对；箱单没读到的会改用出货通知对照。两种情况都不会自己显出来。
    """
    docs = [doc for doc in documents if isinstance(doc, dict)]
    if not any(text(doc.get('role')).lower() == role for doc in docs):
        return []
    views = {'bl'} if role == 'bl' else {'invoice', 'pl'}  # 发票和箱单常在同一个文件里，写在哪一页都算读到。
    read = {metric.get('kind') for doc in docs if text(doc.get('role')).lower() in views
            for metric in doc.get('metrics') or [] if isinstance(metric, dict) and metric.get('confirmed') is not False}
    kinds = (('gross_weight', '毛重'), ('volume', '体积'))
    # 箱单的件数有多种单位，没有同单位的数时报告本来就写“无法核对”，这里不重复。
    return [label for kind, label in ((('quantity', '件数'),) if role == 'bl' else ()) + kinds if kind not in read]


def _measure_feedback(documents, purposes):
    if purposes and 'review_report' not in purposes:
        return []
    found = []
    for role, name in (('bl', '提单'), ('pl', '箱单')):
        missing = unread_measures(documents, role)
        if not {'毛重', '体积'}.intersection(missing):
            continue
        first = next(i for i, doc in enumerate(documents, 1)
                     if isinstance(doc, dict) and text(doc.get('role')).lower() == role)
        found.append(dict(document=first, kind='、'.join(missing), unread_measures=missing,
            problem=f'metrics里没有这份{name}的' + '、'.join(missing) + '。请回看原件的货物栏和合计行，'
                    '原件写明的按metrics合同补齐数值、单位、位置和整票范围；原件确实没写的不补，不估算。'))
    return found


def _format_ref_location(ref):
    if isinstance(ref, list):
        locs = [_format_ref_location(r) for r in ref]
        return '、'.join(l for l in locs if l)
    if not isinstance(ref, dict):
        return text(ref).strip()
    parts = []
    if ref.get('sheet'):
        parts.append(text(ref['sheet']).strip())
    if ref.get('cell'):
        parts.append(text(ref['cell']).strip())
    elif isinstance(ref.get('cells'), list) and ref['cells']:
        parts.append('、'.join(text(c).strip() for c in ref['cells'] if text(c).strip()))
    elif ref.get('row') is not None:
        parts.append(f"第{ref['row']}行")
    if ref.get('page') is not None:
        parts.append(f"第{ref['page']}页")
    if ref.get('region'):
        parts.append(display_page_region(ref['region']))
    return ' / '.join(p for p in parts if p)


def _format_issue_text(item):
    if not isinstance(item, dict):
        return text(item).strip()
    body = ''
    for key in ('summary', 'message', 'question', 'reason', 'problem', 'detail', 'description', 'text', 'note', 'issue', 'title'):
        val = text(item.get(key)).strip()
        if val:
            body = val
            break
    loc = _format_ref_location(item.get('ref')) if item.get('ref') is not None else ''
    if not loc:
        loc = _format_ref_location({k: item[k] for k in ('sheet', 'cell', 'cells', 'row', 'page', 'region') if k in item})
    if not body:
        extras = ('action', 'effect', 'question_text', 'explanation')
        body = '；'.join(value for key in extras if (value := text(item.get(key)).strip()))
    if body and loc and loc not in body:
        return f'{body}（{loc}）'
    return body or loc


def _extract_visual_requests(payload, source, purposes):
    sheets = source.workbook.sheetnames if source.workbook is not None else ()
    pages = {image.page_number for image in source.material.images}
    requests = []
    notice_fields = _notice_fields_for_purposes(purposes) | {'identity', 'invoice_numbers', 'scope_notes'}
    for request in payload.get('visual_requests') or ():
        if not isinstance(request, dict):
            continue
        sheet, page, field = (request.get(key) for key in ('sheet', 'page', 'field'))
        if sheets and sheet not in sheets:
            continue
        if not sheets and (type(page) is not int or page not in pages):
            continue
        if purposes and isinstance(field, str) and field:
            owners = [doc for doc in payload.get('documents') or ()
                      if isinstance(doc, dict) and (not sheets or doc.get('sheet') == sheet)]
            # A declared notice field has an explicit purpose boundary. A legacy
            # question without a field can still concern a necessary unbound fact.
            if (owners and all(doc.get('role') == 'shipping_notice' for doc in owners)
                    and field not in notice_fields):
                continue
        requests.append(request)
    return requests


def _review_material(source, requests, visual_service, *, available_images=()):
    def matches(image, request):
        return ((source.workbook is None or image.worksheet_name == request.get('sheet'))
                and (request.get('page') is None or image.page_number == request['page']))

    if source.workbook is not None:
        sheets = tuple(dict.fromkeys(request.get('sheet') for request in requests))
        if not sheets or any(sheet not in source.workbook.sheetnames for sheet in sheets):
            raise ValueError('视觉请求未指定本来源的有效工作表')
        # Page-specific images from the first response already came from this frozen source.
        images = available_images
        if not all(request.get('page') is not None and any(matches(image, request) for image in images)
                   for request in requests):
            if visual_service is None:
                raise ValueError('本次未提供按需工作表视觉服务')
            try:
                images = tuple(visual_service(source.name, sheets))
            except SubprocessError as error:  # conversion timeout; the cell text is still complete
                raise ValueError('工作表转换成图片没有完成') from error
    else:
        images = source.material.images
    if not requests or not all(any(matches(image, request) for image in images) for request in requests):
        raise ValueError('请求的原始页图不可用')
    return _template_material(source, tuple(image for image in images
                                           if any(matches(image, request) for request in requests)))


def _merge_metric_patch(original, changes, sheet, *, source=None):
    # An explicit empty array retains its meaning of withdrawing all metrics.
    if not isinstance(changes, list) or not changes:
        return changes

    def identity(metric):
        if not isinstance(metric, dict) or not metric.get('kind') or not metric.get('scope'):
            return None
        if not isinstance(metric.get('ref'), dict) or not metric['ref']:
            return None
        ref = dict(metric['ref'])
        if 'cell' in ref or 'cells' in ref:
            ref.setdefault('sheet', sheet)
        return (metric['kind'], metric['scope'], metric.get('aggregation'),
                json.dumps(ref, ensure_ascii=False, sort_keys=True))

    def units(metric):
        ref = metric.get('unit_ref') or metric.get('ref')
        unit_ref = dict(ref) if isinstance(ref, dict) else {}
        if 'cell' in unit_ref:
            unit_ref.setdefault('sheet', sheet)
        return comparable(metric.get('unit')), comparable(metric.get('unit_basis')), unit_ref

    def same_original_measurement(left, right):
        # A rewritten range label can still describe the original whole-document
        # quantity. Require the same original numeric anchor and unit dimension.
        old_identity, new_identity = identity(left), identity(right)
        return (old_identity is not None and new_identity is not None
                and old_identity[0] == new_identity[0] == 'quantity'
                and old_identity[2] == new_identity[2] == 'total'
                and old_identity[3] == new_identity[3]
                and left.get('whole_document') is True and right.get('whole_document') is True
                and units(left)[1] == units(right)[1])

    def binds(metric):
        try:
            source.measurement(metric, sheet=sheet)
        except (ValueError, KeyError, TypeError):
            return False
        return True

    merged = list(original) if isinstance(original, list) else []
    for change in _one_cell_each(changes):  # 首答已经逐格拆开；不先拆，同一格会算两次，整项合计就不能用
        key = identity(change)
        matches = [i for i, metric in enumerate(merged) if key is not None and key == identity(metric)]
        if matches:
            exact = [i for i in matches if units(merged[i]) == units(change)]
            targets = exact or matches
            if len(targets) == 1:
                merged[targets[0]] = change
            continue
        if (source is not None and key is not None and change.get('confirmed') is not False
                and isinstance(change.get('unit_ref'), dict)):
            near = [i for i, metric in enumerate(merged) if same_original_measurement(metric, change)]
            if len(near) == 1:
                prior = merged[near[0]]
                if (isinstance(prior.get('unit_ref'), dict) and prior.get('confirmed') is not False
                        and not binds(prior)):
                    if binds(change):
                        merged[near[0]] = change
                    continue
        merged.append(change)
    return merged


def _merge_packing_observations(row, changes):
    """只在同一货物行、同一包装口径能唯一对应时更新栏目。"""
    if not changes:
        return
    original = row.get('packing_observations') or []
    if isinstance(original, dict):
        original = [original]
    if isinstance(changes, dict):
        changes = [changes]
    if not isinstance(original, list) or not isinstance(changes, list):
        return
    by_basis = defaultdict(list)
    for obs in changes:
        if isinstance(obs, dict) and isinstance(obs.get('basis'), str):
            by_basis[obs['basis']].append(obs)
    for basis, updates in by_basis.items():
        matches = [obs for obs in original if isinstance(obs, dict) and obs.get('basis') == basis]
        if not matches:
            original.extend(deepcopy(updates))
            row['packing_observations'] = original
        elif len(matches) == len(updates) == 1 and isinstance(updates[0].get('fields'), dict):
            fields = matches[0].setdefault('fields', {})
            if isinstance(fields, dict):
                fields.update(deepcopy(updates[0]['fields']))


def _merge_cargo_patch(original, changes, source, sheet):
    if not isinstance(changes, list) or not changes or not isinstance(original, list):
        return changes

    def position(item):
        ref = item.get('ref') if isinstance(item, dict) else None
        if not isinstance(ref, dict):
            return None
        cells = ref.get('cells') or [ref.get('cell')]
        if not isinstance(cells, list) or not all(isinstance(cell, str) and cell for cell in cells):
            return None
        target_sheet = ref.get('sheet', sheet)
        return (target_sheet, tuple(cells)) if isinstance(target_sheet, str) else None

    def readable(item):
        try:
            return bool(source.field_value(item, sheet=sheet, label='货物内容')[0])
        except (ValueError, KeyError, TypeError):
            return False

    indices = {}
    for index, item in enumerate(original):
        if (key := position(item)) is not None:
            indices.setdefault(key, []).append(index)
    merged = list(original)
    for change in changes:
        matches = indices.get(position(change), ())
        if not matches:
            merged.append(change)
        elif len(matches) == 1:
            index, = matches
            # A bad replacement from the same cell cannot remove an already
            # readable fact. An explicit withdrawal keeps its existing meaning.
            if change.get('confirmed') is False or readable(change) or not readable(original[index]):
                merged[index] = change
    return merged


SLOT_ROLES = {'customs_master': 'product_master', 'packing_terms': 'packaging_master'}


_AUDIT_PURPOSES = frozenset({'review_report', 'final_workbooks'})
_CUSTOMS_PURPOSES = frozenset({'customs_workbooks', 'packing_handoff'})
_CUSTOMS_DOC_KEYS = ('customs_rows', 'customs_header_row', 'customs_columns', 'pl_layout', 'master_layout', 'master_layouts')
_AUDIT_DOC_KEYS = ('targets', 'protected_ranges', 'cargo', 'metrics', 'metric_scopes_disjoint', 'total_scope')


def _split_documents(audit, customs, source):
    def key(doc):
        return text(doc.get('role')).lower(), text(doc.get('sheet'))

    def staged(payload, stage):
        docs = [dict(d, role=text(d.get('role')).lower()) for d in payload.get('documents', ()) if isinstance(d, dict)]
        for doc in docs:
            if stage == 'audit':
                for name in _CUSTOMS_DOC_KEYS:
                    doc.pop(name, None)
                if isinstance(doc.get('c1_header'), dict):
                    doc['c1_header'] = {k: v for k, v in doc['c1_header'].items() if k == 'bottom_marks'}
            else:
                for name in _AUDIT_DOC_KEYS:
                    doc.pop(name, None)
                fields = doc.get('fields')
                if isinstance(fields, dict):
                    c1_fields = _C1_INVOICE_HEADER_FIELDS | _C1_PL_HEADER_FIELDS
                    doc['fields'] = {k: v for k, v in fields.items() if k not in _AUDIT_SCOPE_FIELDS or k in c1_fields}
        return docs

    def legal_identity(doc):
        try:
            return source.field_value({'value': doc.get('identity'), 'ref': doc.get('identity_ref')},
                                      sheet=doc.get('sheet'), label='单据编号')[0]
        except (ValueError, TypeError, KeyError):
            return ''

    def merge_roles(left, right):
        old = legal_identity(left)
        new = legal_identity(right)
        if old and new and comparable(old) != comparable(new):
            left['identity'] = ''
            left.pop('identity_ref', None)
            issues.append('同一原表角色的分路结果指向不同原单据号，暂不合并相关报关范围，请核对原件。')
            return
        elif new and not old or not left.get('identity') and 'identity' in right:
            for name in ('identity', 'identity_ref'):
                if name in right:
                    left[name] = right[name]
        if not left.get('invoice_numbers') and right.get('invoice_numbers'):
            left['invoice_numbers'] = right['invoice_numbers']
        for name in _CUSTOMS_DOC_KEYS:
            if name in right:
                left[name] = right[name]
        for name in ('fields', 'c1_header'):
            if isinstance(right.get(name), dict):
                current = left.get(name)
                if not isinstance(current, dict):
                    current = {}
                left[name] = ({**right[name], **current} if name == 'fields' else {**current, **right[name]})

    audit_docs, customs_docs = staged(audit, 'audit'), staged(customs, 'customs')
    audit_count = Counter(key(doc) for doc in audit_docs)
    custom_count = Counter(key(doc) for doc in customs_docs)
    by_audit = {key(doc): doc for doc in audit_docs}
    docs = list(audit_docs)
    issues = [*audit.get('issues', ()), *customs.get('issues', ())]
    for doc in customs_docs:
        identity = key(doc)
        if not audit_count[identity]:
            docs.append(doc)
        elif audit_count[identity] == custom_count[identity] == 1:
            merge_roles(by_audit[identity], doc)
        else:
            issue = '同一原表角色有多组分路范围，缺少唯一对应；保留已有审核事实，相关报关行待确认。'
            if issue not in issues:
                issues.append(issue)
    visuals = [*audit.get('visual_requests', ()), *customs.get('visual_requests', ())]
    return {'documents': docs, 'issues': issues, 'visual_requests': visuals}


def _extract_split(step, service, source, material, customs_material):
    audit = RecognitionStep(step.descriptor, 'EXTRACT', step.policy,
        purposes=tuple(p for p in step.purposes if p in _AUDIT_PURPOSES), request_gate=step.request_gate, extract_purpose='audit')
    customs = RecognitionStep(step.descriptor, 'EXTRACT', step.policy,
        purposes=tuple(p for p in step.purposes if p in _CUSTOMS_PURPOSES), request_gate=step.request_gate, extract_purpose='customs')
    audit.folder = customs.folder = step.folder
    work = ((audit, (material,)), (customs, (customs_material,)))
    results, failures = {}, {}
    with ThreadPoolExecutor(max_workers=2, thread_name_prefix='bl-extract') as pool:
        pending = [(job, pool.submit(copy_context().run, job.invoke, service, materials)) for job, materials in work]
        for job, future in pending:
            try:
                results[job] = future.result()
            except AIStructuringError as error:
                failures[job] = error
    # 两路各自可以因回答残缺重问一次，不互相占用；已经可用的那一路不再问。
    # 真实例：2026-12-25 同一份箱单两路都交回残缺，只重问了审核一路，货物行整份没有读出来。
    for job, materials in work:
        error = failures.get(job)
        length = error is not None and _length_failure(error)
        if error is not None and (not step.review_used if length else isinstance(error, StructuredResultError)):
            step.review_used = step.review_used or length
            step.recovery = 'length' if length else 'structure'
            job.effort = job.policy.get('binding_review_effort', 'low')
            step.effort = job.effort
            job.correction = json_text({'failure': step.recovery,
                'instruction': '只按本分路目标从所附原件重新给出完整JSON，不续写截断内容，保留全部实有货行和原格。'})
            try:
                results[job] = job.invoke(service, materials)
                failures.pop(job)
            except AIStructuringError as revised:
                failures[job] = revised
    for job, _ in work:
        step.request_stats.extend(job.request_stats)
        step.call_count += job.call_count
        job.last_response = job.correction = ''
    if not results:
        raise next(iter(failures.values()))
    payload = _split_documents(results.get(audit, {}), results.get(customs, {}), source)
    if audit in failures:
        payload['issues'].append('本工作簿审核与补写来源未识别完整，保留可回查的报关原件事实。')
    customs_missing = customs in failures
    if customs_missing:
        payload['issues'].append('本工作簿报关逐行来源未识别完整，保留可回查的审核与原表。')
    return payload, customs_missing


def _read_purchase_identity(doc, source):
    ref = doc.get('identity_ref')
    sheet = doc.get('sheet')
    if (not isinstance(ref, dict) or ref.get('sheet', sheet) != sheet
            or sheet not in source.workbook.sheetnames or not doc.get('identity')):
        return None
    try:
        return source.field_value({'value': doc['identity'], 'ref': ref}, sheet=sheet, label='单据编号')
    except (ValueError, TypeError, KeyError):
        return None


def _read_purchase_row_field(row, field, source, *, default_sheet=None):
    from openpyxl.utils.cell import coordinate_from_string

    anchor = row.get('anchor')
    item = (row.get('fields') or {}).get(field) if isinstance(row.get('fields'), dict) else None
    ref = item.get('ref') if isinstance(item, dict) else None
    if not isinstance(anchor, dict) or not isinstance(ref, dict):
        return None
    sheet = anchor.get('sheet', default_sheet)
    if (sheet not in source.workbook.sheetnames or ref.get('sheet', sheet) != sheet
            or type(anchor.get('row')) is not int):
        return None
    try:
        if coordinate_from_string(ref['cell'])[1] == anchor['row']:
            value, location = source.field_value(item, sheet=sheet, label=field)
            return (value, location) if value else None
    except (ValueError, TypeError, KeyError):
        return None
    return None


def _normalize_purchase_rows(documents, source):
    # The typed PO header may be followed by its model-declared detail records
    # at the same array level. Adopt by explicit original anchor and one PO
    # header on that worksheet; never guess past multiple document scopes.
    owner_by_sheet = defaultdict(list)
    for doc in documents:
        if isinstance(doc, dict) and doc.get('role') and doc.get('sheet'):
            owner_by_sheet[doc['sheet']].append(doc)
    recognized = []
    for doc in documents:
        if not isinstance(doc, dict) or not set(doc) <= {'anchor', 'fields', 'customs_assessment'}:
            recognized.append(doc)
            continue
        anchor = doc.get('anchor')
        fields = doc.get('fields')
        if not isinstance(anchor, dict) or not isinstance(fields, dict):
            recognized.append(doc)
            continue
        candidates = owner_by_sheet.get(anchor.get('sheet'), ())
        if (len(candidates) != 1 or candidates[0].get('role') != 'purchase_order'
                or not _read_purchase_identity(candidates[0], source)
                or not any(_read_purchase_row_field(doc, field, source) for field in fields)):
            recognized.append(doc)
            continue
        owner = candidates[0]
        existing = owner.get('customs_rows')
        if existing is None:
            existing = owner['customs_rows'] = []
        if not isinstance(existing, list):
            recognized.append(doc)
            continue
        occupied = [row for row in existing if isinstance(row, dict) and isinstance(row.get('anchor'), dict)
                    and row['anchor'].get('sheet', owner['sheet']) == anchor['sheet']
                    and row['anchor'].get('row') == anchor['row']]
        if not occupied:
            existing.append(doc)
        elif len(occupied) != 1 or occupied[0] != doc:
            recognized.append(doc)
    return recognized


def _purchase_role_feedback(documents, source):
    feedback = []
    for index, doc in enumerate(documents, 1):
        if not isinstance(doc, dict) or doc.get('role') != 'other' or not _read_purchase_identity(doc, source):
            continue
        rows = [row for row in doc.get('customs_rows') or () if isinstance(row, dict)
                and isinstance(row.get('anchor'), dict) and row['anchor'].get('sheet') == doc.get('sheet')
                and _read_purchase_row_field(row, 'customs_model', source)]
        if rows:
            feedback.append(dict(document=index, field='采购订单角色', ref=doc['identity_ref'],
                purchase_role_rows=[{'anchor': row['anchor'], 'customs_model': row['fields']['customs_model']} for row in rows],
                problem='原件已有可回读的单据标识及印刷型号明细，但首答将其列为其他资料。请按原表自身用途确认是否为采购订单；确认时仅更正role并保留原明细，非采购单时保留原角色。'))
    return feedback


def _pl_rows_feedback(documents, source):
    from .source_layout import apply_pl_layout
    from openpyxl.utils.cell import coordinate_from_string
    from openpyxl.utils.exceptions import CellCoordinatesException

    if source.workbook is None:
        return []
    laid = apply_pl_layout(deepcopy(documents), source)
    pending = []
    for index, doc in enumerate(documents, 1):
        if not isinstance(doc, dict) or doc.get('role') != 'pl' or doc.get('sheet') not in source.workbook.sheetnames:
            continue
        sheet = doc['sheet']
        if any(isinstance(row, dict) and row.get('fields') and isinstance(row.get('anchor'), dict)
               and row['anchor'].get('sheet', sheet) == sheet and type(row['anchor'].get('row')) is int
               for row in laid[index - 1].get('customs_rows') or ()):
            continue  # A partial omission still uses the existing PL cell coverage contract.
        claims = []
        for cargo in doc.get('cargo') or ():
            ref = cargo.get('ref') if isinstance(cargo, dict) else None
            if not isinstance(ref, dict) or ref.get('sheet', sheet) != sheet:
                continue
            cells = ref.get('cells') or [ref.get('cell')]
            try:
                if not isinstance(cells, list) or not cells:
                    continue
                physical_rows = {coordinate_from_string(cell)[1] for cell in cells if isinstance(cell, str)}
                if len(physical_rows) != 1 or not all(isinstance(cell, str) for cell in cells):
                    continue
                words, _ = source.field_value(cargo, sheet=sheet, label='装箱货物原文')
            except (KeyError, TypeError, ValueError, CellCoordinatesException):
                continue
            if words:
                claims.append({'row': next(iter(physical_rows)), 'value': words, 'ref': ref})
        if claims:
            pending.append(dict(document=index, missing_pl_rows=claims, sheet=sheet,
                problem='本装箱单已识别有原格货物，但报关分路没有交付本表货物行。请按所引原行和本表真实范围补'
                        'customs_rows 或 pl_layout，并核明细表头、数量和产品单位、型号、引用及包装组。'
                        '保持本表实际装箱来源，不能把发票计价行搬进装箱单。'))
    return pending


def _purchase_rows_feedback(documents, source, known_scopes):
    from openpyxl.utils.cell import range_boundaries

    feedback = []
    for index, doc in enumerate(documents, 1):
        if not isinstance(doc, dict) or doc.get('role') != 'purchase_order' or not _read_purchase_identity(doc, source):
            continue
        sheet = doc['sheet']
        worksheet = source.workbook[sheet]
        scope_key = (sheet, doc['identity'])
        scopes = known_scopes.setdefault(scope_key, [])
        for entry in doc.get('cargo') or ():
            ref = entry.get('ref') if isinstance(entry, dict) and entry.get('confirmed') is not False else None
            if not isinstance(ref, dict) or ref.get('sheet', sheet) != sheet:
                continue
            if ref.get('range'):
                try:
                    left, top, right, bottom = range_boundaries(ref['range'])
                    if not (1 <= left <= right <= worksheet.max_column and 1 <= top <= bottom <= worksheet.max_row):
                        continue
                    supported = any(cell.value not in (None, '') for row in worksheet.iter_rows(
                        min_row=top, max_row=bottom, min_col=left, max_col=right) for cell in row)
                except (TypeError, ValueError):
                    supported = False
            else:
                try:
                    supported = bool(source.field_value(entry, sheet=sheet, label='采购货物范围')[0])
                except (TypeError, ValueError, KeyError):
                    supported = False
            if supported and ref not in scopes:
                scopes.append(ref)
        supported_rows = {worksheet[ref['cell']].row for ref in scopes
                          if isinstance(ref.get('cell'), str) and not ref.get('cells')}
        existing_rows = {
            row['anchor']['row'] for row in doc.get('customs_rows') or ()
            if isinstance(row, dict) and isinstance(row.get('fields'), dict)
            and any(_read_purchase_row_field(row, field, source, default_sheet=sheet) for field in row['fields'])
        }
        missing = sorted(supported_rows - existing_rows)
        if scopes and (not existing_rows or missing):
            gaps = [ref for ref in scopes if ref.get('cell') and worksheet[ref['cell']].row in missing]
            feedback.append(dict(document=index, purchase_row_scope=gaps or list(scopes), ref=doc['identity_ref'],
                **({'missing_purchase_rows': [{'sheet': sheet, 'row': n} for n in missing]} if missing else {}),
                problem=('已选采购订单的原件货物范围可回查，但没有可用采购明细行。' if not existing_rows else
                         '原件已列出这些货物行且原文可核对，但尚缺对应的采购明细；已经通过的原行此次不重报。')
                        + '只按这些原件给 customs_rows 的实际锚点和有据字段，各行印刷报关型号独立引用原格。'
                          '不补造业务行号、型号或跨行对应；确无可核数据时说明原因。'))
    return feedback


def extract_source(descriptor, service, source, *, visual_service=None, policy=None, purposes=(), request_gate=None,
                   allow_split=False, selected_purchase=False, misplaced=False):
    material_id = 'drafts_and_bl' if misplaced else getattr(source.snapshot, 'material_id', None)
    step = RecognitionStep(descriptor, 'EXTRACT', policy, purposes=purposes, request_gate=request_gate,
                           reference_context=material_id == 'customer_and_scope')
    step.folder = material_id
    split = (allow_split and source.workbook is not None and material_id == 'drafts_and_bl'
             and 'customs_workbooks' in purposes and bool(_AUDIT_PURPOSES.intersection(purposes)))
    material = initial_material(source)
    extra_issues = []
    if source.workbook is not None and getattr(source, 'noncell_visual_sheets', ()):
        # Cell extraction cannot tell whether a floating option is checked.
        # Supply its existing sheet images in the first request, not a new call
        # or a business-key/coordinate rule that interprets the control state.
        try:
            material = _review_material(source,
                [dict(sheet=name) for name in source.noncell_visual_sheets], visual_service)
            material = AITextMaterial(material.source_name, material.content +
                '\n原工作簿含绘图或浮动控件，其勾选状态不在单元格文字中。已提供原工作表图像；请结合图像判断选中/未选及各标记归属，不能只凭文本没有勾号断言未选。', material.images)
        except (ValueError, KeyError, TypeError, RuntimeError, OSError):
            extra_issues.append('表内有绘图或浮动控件（例如勾选框），这次没能取得页面图片，勾选状态没有核实，请打开原件核对；单元格文字已照常识别。')
            material = AITextMaterial(material.source_name, material.content +
                '\n原工作簿含绘图或浮动控件，当前未取得原图，无法从单元格文字确定其勾选状态；相关选项保留未知并说明。', material.images)
    def record_visuals(material):
        source.c1_reviewed_images.update((image.worksheet_name, image.page_number) for image in material.images
                                         if image.source_sha256 == source.snapshot.sha256)
    if material.images and source.workbook is None:
        step.initial_effort = step.effort = step.policy["initial_effort"]
    audit_material = material
    material, merged_stats = with_merged_view(material, source, purposes)
    # The coverage contract (pl_layout.unused_columns) is part of the customs prompt only.
    guarded = 'customs_workbooks' in set(purposes) and source.workbook is not None

    def _has_c1_header_clue(doc, missing):
        fields = doc.get('fields') or {}
        if 'buyer_name' in missing and any(
            isinstance(fields.get(k), dict) and text(fields[k].get('value')).strip()
            for k in ('consignee_name', 'applicant_name')
        ):
            return True
        if 'buyer_address' in missing and any(
            isinstance(fields.get(k), dict) and text(fields[k].get('value')).strip()
            for k in ('consignee_address', 'applicant_address')
        ):
            return True
        if 'bottom_marks' in missing and any(
            isinstance(fields.get(k), dict) and text(fields[k].get('value')).strip()
            for k in ('shipping_marks', 'shipping_mark', 'marks', 'marks_and_numbers')
        ):
            return True
        return False

    def _has_quantity_unit_clue(documents):
        pkg_units = {'carton', 'cartons', 'ctn', 'ctns', 'pallet', 'pallets', 'plt', 'plts',
                     'box', 'boxes', 'case', 'cases', 'pkg', 'pkgs', '箱', '纸箱', '托', '托盘', '卡板'}
        for doc in documents:
            if not isinstance(doc, dict):
                continue
            for m in doc.get('metrics') or []:
                if isinstance(m, dict) and m.get('kind') == 'quantity':
                    u = text(m.get('unit')).strip()
                    if u and u.casefold() not in pkg_units:
                        return True
        return False

    slot_role = SLOT_ROLES.get(material_id)

    known_purchase_scopes = {}

    def all_feedback(value):
        from .source_layout import apply_master_layout

        # 专用材料槽的角色须在首答及补丁的基础档展开前确定。
        if slot_role:
            for doc in value['documents']:
                if isinstance(doc, dict) and text(doc.get('role')).lower() not in {
                    'invoice', 'pl', 'bl', 'shipping_notice', 'purchase_order',
                }:
                    doc['role'] = slot_role
        if set(purposes) & {'customs_workbooks', 'packing_handoff'}:
            value['documents'] = apply_master_layout(value['documents'], source)
        from .po_selection import PO_SLOTS

        possible_purchase = material_id in PO_SLOTS and source.workbook is not None and 'customs_workbooks' in purposes
        if possible_purchase:
            value['documents'] = _normalize_purchase_rows(value['documents'], source)
        found = _purchase_role_feedback(value['documents'], source) if possible_purchase else []
        if possible_purchase and (selected_purchase or material_id == PO_SLOTS[1]):
            found += _purchase_rows_feedback(value['documents'], source, known_purchase_scopes)
        found += _source_feedback(value, source, purposes=purposes)
        found += _notice_role_feedback(value['documents'], source, purposes)
        if not step.reference_context:  # 通知文件夹里认出的提单先只报种类，由后面的完整读法取内容。
            found += _measure_feedback(value['documents'], purposes)
        # P1 cell-level completeness: uncited PL row cells go to the same single review.
        if guarded:
            if split:
                found += _pl_rows_feedback(value['documents'], source)
            found += (coverage_feedback(value['documents'], source) + _pricing_key_feedback(value['documents'], source)
                      + _invoice_rows_feedback(value['documents'])
                      + _english_description_feedback(value['documents'], source))
            headers = _c1_header_feedback(value['documents'])
            # 可见扩展是重要项：缺原表头行本身即可进入同一次来源复核。
            physical = [item for item in headers if 'customs_header_row' in item['missing_header_fields']]
            found += physical
            qu_fb = _quantity_unit_feedback(value['documents'])
            remaining_headers = [item for item in headers if item not in physical]
            if not found:
                if qu_fb and _has_quantity_unit_clue(value['documents']):
                    found += qu_fb
                for item in remaining_headers:
                    idx = item.get('document')
                    doc = value['documents'][idx - 1] if type(idx) is int and 1 <= idx <= len(value['documents']) else {}
                    if _has_c1_header_clue(doc, set(item.get('missing_header_fields') or ())):
                        found.append(item)
            if found:
                for item in qu_fb:
                    if item not in found:
                        found.append(item)
                for item in remaining_headers:
                    if item not in found:
                        found.append(item)
        return found

    def _build_extract_correction(payload, feedback, requests, *, customs_missing=False):
        affected = {item.get('document') for item in feedback if isinstance(item.get('document'), int)}
        req_sheets = {r['sheet'] for r in requests if r.get('sheet')}
        pdf_visual = requests and source.workbook is None
        summaries = []
        for idx, doc in enumerate(payload.get('documents') or [], 1):
            if not isinstance(doc, dict):
                continue
            if idx not in affected and not (pdf_visual or doc.get('sheet') in req_sheets):
                continue
            item_errs = [e for e in feedback if e.get('document') == idx]
            part = {'document': idx, 'role': doc.get('role'), 'sheet': doc.get('sheet')}
            if doc.get('role') == 'shipping_notice':
                observations = _bound_notice_observations(doc, source)
                if observations and not any(e.get('notice_role_gaps') for e in item_errs):
                    part['unclassified_observations'] = observations
            err_fields = {e.get('field') for e in item_errs if e.get('field')}
            if err_fields and isinstance(doc.get('fields'), dict):
                part['fields'] = {k: doc['fields'][k] for k in err_fields if k in doc['fields']}
            cargo_refs = [item.get('ref') for item in item_errs if item.get('field') == '货物内容']
            if cargo_refs:
                # Correct the original referenced cells. The complete
                # source is already above; do not repeat rejected descriptions.
                part['cargo'] = [{key: item[key] for key in ('ref', 'scope', 'confirmed') if key in item}
                                 for item in doc.get('cargo') or ()
                                 if isinstance(item, dict) and item.get('ref') in cargo_refs]
            if '采购订单角色' in err_fields or any(e.get('purchase_row_scope') for e in item_errs):
                part['identity'], part['identity_ref'] = doc.get('identity'), doc.get('identity_ref')
            if '单据编号' in err_fields:
                part['identity'], part['identity_ref'] = doc.get('identity'), doc.get('identity_ref')
                header = doc.get('c1_header')
                if isinstance(header, dict) and 'invoice_no' in header:
                    part['c1_header'] = {'invoice_no': header['invoice_no']}
            if any('target' in e or 'protected_ranges' in e or 'protected_range' in e for e in item_errs):
                part['targets'] = doc.get('targets', [])
                part['protected_ranges'] = doc.get('protected_ranges', [])
            if any('kind' in e for e in item_errs):
                part['metrics'] = doc.get('metrics', [])
            if any('missing_header_fields' in e for e in item_errs):
                part['c1_header'] = doc.get('c1_header', {})
                if 'customs_header_row' in doc:
                    part['customs_header_row'] = doc['customs_header_row']
            if any('master_layout' in e or 'bad_columns' in e or e.get('role') in {'product_master', 'packaging_master', 'factory_master'} for e in item_errs):
                for k in ('master_layout', 'master_layouts'):
                    if k in doc:
                        part[k] = doc[k]
            if any(e.get('code') in (COVERAGE_CODE, INVOICE_ROWS_CODE) or 'source_rows' in e
                   or 'declared_groups' in e or e.get('field') == 'english_description' for e in item_errs):
                if 'pl_layout' in doc:
                    part['pl_layout'] = doc['pl_layout']
            if req_sheets and doc.get('sheet') in req_sheets:
                for k in ('fields', 'targets', 'protected_ranges', 'c1_header'):
                    if k in doc and k not in part:
                        part[k] = doc[k]
            summaries.append(part)
        return json_text({
            'affected_documents': summaries,
            'source_feedback': feedback,
            **({'visual_requests': requests} if requests else {}),
            'instruction': (
                '依据完整原材料和具体反馈只返回修正补丁：'
                '{"patches":[{"document":文档序号(从1开始),...仅写需要修改或补充的键...}],"issues":[]}。'
                '未提及的文档、字段和行自动保留首轮结果，不要重抄整份documents或未受影响的基础档/货物行。'
                '工作簿货物描述只返回被点名原格的更正，参照已附完整原文，避免沿用未通过的旧描述。'
                '已确认并撤回某项时沿用ref并给confirmed=false。'
                'metrics只给需新增或更正的完整计量项。纠正同一原量时保留kind、scope、aggregation及数值ref，'
                '单位回读不符时用本源实际单位原格给unit_ref；仅名称的列标题或相邻数值格不替代单位。'
                '撤回单项时按原身份给confirmed=false。真实改换业务范围时，撤回原项再给新项。'
                '仅在撤回该文档全部计量项时返回metrics=[]。'
                '包装组或品牌仅补本次反馈涉及且有原据的行，按原行锚点给 customs_rows 和该行 customs_assessment，'
                '不重抄已有的逐行字段。复核涉及 PL 目的地时，同一原格明确写出的国家可一并给独立 '
                'c1_header.final_destination_country 和原格，不能由港口推断。'
            ) + (
                '\n报关分路未返回可用逐行结果，审核分路没有承担报关逐行识别。'
                '先完成上方实际反馈中需要的修正；本次既有来源复核同时补齐该工作簿缺失的报关逐行范围，'
                '该范围全部受影响，不限于单独点名的计价格。继续用patches保留已有审核事实与补写计划。'
                '结合原单据角色和原件，按pl_layout或customs_rows给完整原货物行。'
                '逐项回看每行的PI号、采购PO号、原来源引用（pi_number、po_number、source_reference，'
                '可用列声明或逐行原格），以及产品、金额与币种。包装组可在pl_layout.groups给有据的锚点ref、'
                '成员rows、包装口径basis；也可在原货物行的customs_assessment给pack_basis和physical_group及原格。'
                '两种写法都须保留有据的托数、净重、毛重、材积及其作用范围。'
                '品牌按本行标志与同页表底唛头的实际适用范围给已有customs_assessment及原格。'
                '真实未知仍留空或待核；不凭合计反推各组，不用型号替代原采购引用，不把包装标签直接当产品品牌。'
                if customs_missing else '若确需整表重出也可返回documents。'
            ) + (
                ('逐条查看visual_requests所指原件页图区段，回答原问题，只纠正明确受影响的字段或落点。'
                 if requests else '')
                + ('若受影响通知有unclassified_observations，同时在本次复核中填入能从原件确定、且为已选用途所需的已有字段键。'
                   '重点区分柜型与柜封、本票申报件数口径与实际包装、采购原币口径与后续换汇。'
                   '分别保留原格与原文，不按观察顺序或文字片段强配角色；仍不明确时不补字段。'
                   if any(d.get('unclassified_observations') for d in summaries) else '')
                + '无法确定的项目列issues，不猜值、不直接解除保护。'
            ),
        })

    def _merge_extract_patches(payload, revised, feedback, *, view_review=False):
        if 'documents' in revised and any(item.get('missing_pl_rows') for item in feedback):
            patches = []
            original_docs = payload['documents']
            for document in revised['documents']:
                if not isinstance(document, dict):
                    continue
                matching = [i for i, original in enumerate(original_docs, 1) if isinstance(original, dict)
                            and original.get('role') == document.get('role')
                            and original.get('sheet') == document.get('sheet')]
                if len(matching) == 1:
                    patches.append({**document, 'document': matching[0]})
            revised = {'patches': patches, 'issues': revised.get('issues') or []}
        if 'patches' not in revised or 'documents' in revised:
            return revised
        from copy import deepcopy
        merged = deepcopy(payload)
        docs = merged.setdefault('documents', [])
        missing_pl_sheets = {item['sheet'] for item in feedback if item.get('missing_pl_rows')}
        for patch in revised.get('patches') or []:
            if not isinstance(patch, dict):
                continue
            idx = patch.get('document')
            target = None
            if type(idx) is int and 1 <= idx <= len(docs):
                target = docs[idx - 1]
            elif patch.get('sheet') or patch.get('role'):
                for cand in docs:
                    if isinstance(cand, dict) and (not patch.get('sheet') or cand.get('sheet') == patch.get('sheet')) and (not patch.get('role') or cand.get('role') == patch.get('role')):
                        target = cand
                        break
            if target is None:
                if patch.get('role') and not missing_pl_sheets:
                    docs.append({k: v for k, v in patch.items() if k != 'document'})
                continue
            layout = patch.get('pl_layout')
            position = next(i for i, item in enumerate(docs, 1) if item is target)
            affected = [item for item in feedback if item.get('document') == position]
            if (isinstance(layout, dict) and target.get('role') == 'invoice'
                    and layout.get('sheet', target.get('sheet')) in missing_pl_sheets):
                patch = {key: value for key, value in patch.items() if key != 'pl_layout'}
                layout = None  # This physical PL is already an independent view.
            if any(item.get('missing_pl_rows') for item in affected):
                original_sheet = target.get('sheet')
                if patch.get('role', 'pl') != 'pl' or patch.get('sheet', original_sheet) != original_sheet:
                    continue
                if isinstance(layout, dict) and layout.get('sheet', original_sheet) != original_sheet:
                    patch = {key: value for key, value in patch.items() if key != 'pl_layout'}
                    layout = None
                if isinstance(patch.get('customs_rows'), list):
                    patch = {**patch, 'customs_rows': [
                        row for row in patch['customs_rows'] if isinstance(row, dict)
                        and isinstance(row.get('anchor'), dict)
                        and row['anchor'].get('sheet', original_sheet) == original_sheet]}
            if (target.get('role') == 'invoice' and affected and not view_review
                    and all(item.get('invoice_pricing') for item in affected) and isinstance(layout, dict)):
                from .source_layout import bind_invoice_pricing_columns

                bind_invoice_pricing_columns(target, layout, source)
                patch = {key: value for key, value in patch.items() if key != 'pl_layout'}
            for dict_key in ('fields', 'c1_header', 'pl_layout', 'master_layout'):
                if isinstance(patch.get(dict_key), dict):
                    bucket = target.setdefault(dict_key, {})
                    for subk, subv in patch[dict_key].items():
                        if subv is None:
                            bucket.pop(subk, None)
                        elif subk == 'columns' and dict_key in ('pl_layout', 'master_layout') and isinstance(bucket.get('columns'), dict) and isinstance(subv, dict):
                            cols = bucket['columns']
                            for col_k, col_v in subv.items():
                                if col_v is None:
                                    cols.pop(col_k, None)
                                else:
                                    cols[col_k] = col_v
                        else:
                            bucket[subk] = subv
            if 'metrics' in patch:
                target['metrics'] = _merge_metric_patch(target.get('metrics'), patch['metrics'], target.get('sheet'), source=source)
            if 'cargo' in patch:
                target['cargo'] = (_merge_cargo_patch(target.get('cargo'), patch['cargo'], source, target.get('sheet'))
                                   if source.workbook is not None and target.get('role') in {'invoice', 'pl'} else patch['cargo'])
            for replace_key in ('customs_header_row', 'targets', 'protected_ranges', 'master_layouts', 'role', 'sheet', 'identity', 'identity_ref', 'invoice_numbers', 'scope_notes'):
                if replace_key in patch:
                    target[replace_key] = patch[replace_key]
            if isinstance(patch.get('customs_rows'), list):
                missing_purchase_rows = {(item['sheet'], item['row']) for error in affected
                                         for item in error.get('missing_purchase_rows', ())}
                existing = target.setdefault('customs_rows', [])
                by_key = {(r.get('anchor', {}).get('sheet', target.get('sheet')), r.get('anchor', {}).get('row')): r
                          for r in existing if isinstance(r, dict) and isinstance(r.get('anchor'), dict)}
                for prow in patch['customs_rows']:
                    if not isinstance(prow, dict):
                        continue
                    anchor = prow.get('anchor') or {}
                    k = (anchor.get('sheet', target.get('sheet')), anchor.get('row'))
                    if missing_purchase_rows and k not in missing_purchase_rows:
                        continue
                    if k in by_key:
                        if isinstance(prow.get('fields'), dict):
                            by_key[k].setdefault('fields', {}).update(prow['fields'])
                        if isinstance(prow.get('customs_assessment'), dict):
                            by_key[k].setdefault('customs_assessment', {}).update(prow['customs_assessment'])
                        _merge_packing_observations(by_key[k], prow.get('packing_observations'))
                    else:
                        existing.append(prow)
            if any(k in patch for k in ('master_layout', 'master_layouts')):
                if isinstance(patch.get('customs_rows'), list):
                    target['customs_rows'] = deepcopy(patch['customs_rows'])
                else:
                    target.pop('customs_rows', None)
        merged_issues = [msg for i in (merged.get('issues') or []) if (msg := _format_issue_text(i))]
        for iss in revised.get('issues') or []:
            msg = _format_issue_text(iss)
            if msg and msg not in merged_issues:
                merged_issues.append(msg)
        merged['issues'] = merged_issues
        return merged

    record_visuals(material)
    if split:
        payload, customs_missing = _extract_split(step, service, source, audit_material, material)
    else:
        payload = step.run(service, (material,))
        customs_missing = False
    feedback = all_feedback(payload)
    first_gaps = sum(1 for item in feedback if item.get('code') == COVERAGE_CODE)
    requests = _extract_visual_requests(payload, source, purposes)
    if requests and step.review_used:
        extra_issues.append('一次复核已用于结构纠正，所请求视觉未执行；相应内容仍待确认。')
    if requests and not step.review_used:
        try:
            material = with_merged_view(_review_material(
                source, requests, visual_service, available_images=material.images), source, purposes)[0]
        except (ValueError, KeyError, TypeError, RuntimeError, OSError) as error:
            extra_issues.append(f'所请求视觉未完成：{type(error).__name__}；相关未确定字段保留未确定，不影响其余来源。')
            requests = []
    if (feedback or requests) and not step.review_used:
        # A2: 只传受影响文档与反馈，要求返回修正补丁（兼容整表返回）。
        step.correction = _build_extract_correction(payload, feedback, requests, customs_missing=customs_missing)
        step.review_used = True
        step.recovery = 'source'
        semantic = requests or any(item.get('protected_ranges') or item.get('code') in (COVERAGE_CODE, INVOICE_ROWS_CODE)
                                   for item in feedback)
        step.effort = step.policy['review_effort'] if semantic else step.policy.get('binding_review_effort', 'low')
        reviewed_non_orders = set()
        try:
            record_visuals(material)
            revised = step.invoke(service, (material,))
            if 'documents' not in revised:
                # A targeted answer may explicitly affirm that this is another
                # document type; absence of an answer still leaves the doubt.
                targets = {item['document'] for item in feedback if item.get('purchase_role_rows')}
                reviewed_non_orders = {item['document'] for item in revised.get('patches') or ()
                    if isinstance(item, dict) and item.get('role') == 'other'
                    and type(item.get('document')) is int and item['document'] in targets}
            payload = _merge_extract_patches(payload, revised, feedback, view_review=bool(requests) or customs_missing)
        except AIStructuringError as error:
            extra_issues.append('本来源的疑点未完成复核，仍保留首轮可回查事实。')
        finally:
            step.last_response = step.correction = ''
        feedback = [item for item in all_feedback(payload)
                    if not (item.get('purchase_role_rows') and item['document'] in reviewed_non_orders)]
    coverage_open = pl_coverage_gaps(payload['documents'], source) if guarded else []
    source.coverage_gaps = coverage_open
    extra_issues.extend(coverage_notices(coverage_open))
    feedback = [item for item in feedback if item.get('code') != COVERAGE_CODE]
    if any(item.get('missing_pl_rows') for item in feedback):
        extra_issues.append('报关用途尚缺已识别装箱单的实际货物行；仅有原资料或客户副本，不能作为报关交换数据。')
    if feedback and step.review_used:
        for item in feedback:
            if item.get('notice_role_gaps') or item.get('unread_measures'):
                continue  # Both have their own user notice.
            if item.get('code') == INVOICE_ROWS_CODE:
                extra_issues.append('这份 Invoice 的计价行没有识别出来，报关金额可能不全；请核对报关明细交换里的金额。')
                continue
            ref = item.get('ref') or item.get('target') or {}
            ref = ref if isinstance(ref, dict) else {}
            position = ' / '.join(text(ref.get(key)) for key in ('sheet', 'cell') if ref.get(key))
            label = item.get('field') or item.get('kind') or '来源声明'
            number = item.get('document')
            if type(number) is int and 1 <= number <= len(payload['documents']):
                doc = payload['documents'][number - 1]
                if isinstance(doc, dict) and doc.get('role') == 'shipping_notice':
                    field = doc.get('fields', {}).get(label)
                    if isinstance(field, dict) and field.get('ref') == item.get('ref'):
                        # An uncorrected notice field cannot become a trusted
                        # relation fact; other independently read facts survive.
                        doc['fields'][label] = {**field, 'confirmed': False}
            if label in _NOTICE_PRICING_FIELDS:
                from .business import DISPLAY_LABELS
                label = DISPLAY_LABELS[label]
                cells = ref.get('cells')
                if not ref.get('cell') and isinstance(cells, list) and all(isinstance(c, str) for c in cells):
                    position = ' / '.join((position, ', '.join(cells))).strip(' /')
                position = ' / '.join(item for item in (label, position) if item)
            extra_issues.append(f'来源待确认：{position or label}；{item["problem"]}')
    documents, issues = [], extra_issues
    from .source_layout import apply_master_layout, apply_pl_layout
    cargo_aliases = {}
    recognized = (apply_master_layout(apply_pl_layout(payload['documents'], source, cargo_aliases=cargo_aliases), source)
                  if set(purposes) & {'customs_workbooks', 'packing_handoff'} else payload['documents'])
    for index, value in enumerate(recognized):
        if not isinstance(value, dict):
            issues.append('忽略无法读取的单个文档记录；其余来源继续')
            continue
        doc = dict(value)
        if not isinstance(doc.get('customs_columns', {}), dict):
            doc.pop('customs_columns', None)
        doc['id'] = f'{source.source_id}.d{index + 1}'
        doc['source_id'] = source.source_id
        doc['source_name'] = source.name
        doc.pop('_cargo_alias_of', None)
        if (invoice_index := cargo_aliases.get(id(value))) is not None:
            doc['_cargo_alias_of'] = f'{source.source_id}.d{invoice_index}'
        doc['role'] = text(doc.get('role')).lower()
        if doc.get('identity'):
            try:
                source.field_value({'value': doc['identity'], 'ref': doc.get('identity_ref', {})},
                                   sheet=doc.get('sheet'), label='单据编号')
            except (ValueError, KeyError, TypeError):
                issues.append('单据编号未能回查所指来源，保留其他字段；不能按该编号强行关联')
                doc['identity'] = ''
        for key in ('targets', 'metrics', 'protected_ranges', 'invoice_numbers', 'customer_codes', 'customers', 'cargo', 'customs_rows'):
            if not isinstance(doc.get(key), list):
                doc[key] = []
        if not isinstance(doc.get('fields'), dict):
            doc['fields'] = {}
        for customer_index, customer in enumerate(doc['customers']):
            if isinstance(customer, dict):
                customer['id'] = f"{doc['id']}.c{customer_index + 1}"
                customer['source_id'] = source.source_id
                customer.setdefault('sheet', doc.get('sheet'))
        valid_customs=[]
        for row_index, row in enumerate(doc['customs_rows']):
            if not isinstance(row,dict) or not isinstance(row.get('fields'),dict):
                issues.append('报关扩展明细结构无效；未猜补');continue
            anchor=row.get('anchor',{})
            sheet=anchor.get('sheet',doc.get('sheet'));number=anchor.get('row')
            if source.workbook is not None and (sheet not in source.workbook.sheetnames or type(number) is not int or number<1 or number>source.workbook[sheet].max_row):
                issues.append('报关扩展明细没有有效原行定位');continue
            valid_customs.append({**row,'id':f"{doc['id']}.g{row_index+1}",'anchor':{**anchor,'sheet':sheet}})
        doc['customs_rows']=valid_customs
        documents.append(doc)
    issues += [msg for i in payload.get('issues', []) if (msg := _format_issue_text(i))] if isinstance(payload.get('issues'), list) else []
    for gap in _notice_role_feedback(documents, source, purposes):
        issues.append('本次出货通知有原文可回查，尚未确认' + '、'.join(gap['notice_role_gaps'])
                      + '的字段用途。请核对该通知；如本票需要使用这些依据，在原件明确标示用途和出货范围后可重新运行。')
    first_routes = {}
    for stats in step.request_stats:
        if stats.get('extract_purpose'):
            first_routes.setdefault(stats['extract_purpose'], stats)
    split_timing = {}
    if len(first_routes) == 2:
        values = first_routes.values()
        first_start = min(item['started_monotonic'] for item in values)
        last_start = max(item['started_monotonic'] for item in values)
        first_end = min(item['finished_monotonic'] for item in values)
        last_end = max(item['finished_monotonic'] for item in values)
        split_timing = dict(first_extract_wall_ms=round((last_end - first_start) * 1000),
                            first_extract_overlap_ms=round(max(0, first_end - last_start) * 1000))
    # 原始时刻是小数，内核不接受；只保留上面换算好的整数毫秒。
    for stats in step.request_stats:
        stats.pop('started_monotonic', None)
        stats.pop('finished_monotonic', None)
    source.recognition_stats = dict(logical_calls=step.call_count, reviewed=step.review_used,
        original_characters=len(source.material.content),
        prompt_characters=step.request_stats[-1]['package_prompt_characters'],
        initial_effort=step.initial_effort, review_effort=step.effort if step.review_used else None,
        requested_visuals=len(payload.get('visual_requests') or []),
        recovery=step.recovery, requests=step.request_stats,
        merged_view=merged_stats.to_dict() if merged_stats is not None else None,
        coverage=dict(first_pass_gaps=first_gaps, open_gaps=[dict(sheet=g.sheet, column=g.column, rows=list(g.rows))
                                                             for g in coverage_open]) if guarded else None)
    source.recognition_stats.update(split_timing)
    return documents, issues


def resolve_template_plans(documents, sources, relations, *, purposes=('customs_workbooks',)):
    """Validate model-authored template decisions against originals, never BL values."""
    resolved = deepcopy(documents)
    plans = relations.get('template_plans') or []
    questions = _template_view_questions(documents, sources, purposes)
    trade_questions = {q['document_id']: q['original_evidence']['trade_term']['ref'] for q in questions
                       if '原格成交术语及独立地点' in q['unresolved']}
    seal_questions = {q['document_id']: q['original_evidence']['container_seal_slot']['ref'] for q in questions
                      if '本视图柜封原栏是否已核为空' in q['unresolved']}
    errors = []
    for doc in resolved:
        ident = doc['id']
        if doc.get('role') not in {'invoice', 'pl'}:
            continue
        revisions = [p for p in plans if isinstance(p, dict) and p.get('document_id') == ident
                     and isinstance(p.get('fields', {}), dict)
                     and (isinstance(p.get('targets'), list) or ('targets' not in p and p.get('fields')
                          and p['fields'].keys() <= {'trade_term', 'trade_place', 'container_seal'}))]
        if len(revisions) != 1:
            continue  # Without one applicable revision keep the original, source-bound plan.
        plan = revisions[0]
        fields = plan.get('fields', {})
        trade_keys = {'trade_term', 'trade_place'}
        expected_ref = trade_questions.get(ident)
        trade_values = [fields.get(key) for key in ('trade_term', 'trade_place')]
        def same_original(item):
            ref = item.get('ref') if isinstance(item, dict) else None
            sheet = doc.get('sheet')
            return (isinstance(ref, dict) and not ref.get('cells') and not ref.get('document_id')
                    and isinstance(expected_ref, dict) and ref.get('cell') == expected_ref.get('cell')
                    and ref.get('sheet', sheet) == expected_ref.get('sheet', sheet) and item.get('value'))

        if not all(same_original(item) for item in trade_values):
            plan = {**plan, 'fields': {key: value for key, value in fields.items() if key not in trade_keys}}
        if 'targets' not in plan and 'container_seal' in plan.get('fields', {}):
            claim = plan['fields']['container_seal']
            expected = seal_questions.get(ident)
            if not (isinstance(claim, dict) and expected and claim.get('value') == ''
                    and claim.get('confirmed') is True and claim.get('ref') == expected):
                plan = {**plan, 'fields': {key: value for key, value in plan['fields'].items()
                                          if key != 'container_seal'}}
        candidate = deepcopy(doc)
        candidate['targets'] = deepcopy(plan.get('targets', doc['targets']))
        candidate['fields'].update(deepcopy(plan.get('fields', {})))
        if 'protected_ranges' in plan:
            candidate['protected_ranges'] = deepcopy(plan['protected_ranges'])
        validation = deepcopy(candidate)
        validation['metrics'], validation['cargo'] = [], []
        changed_keys = set(plan.get('fields', {})) | {key for target in plan.get('targets', ())
                       if isinstance(target, dict) and isinstance(target.get('fields'), list)
                       for key in target['fields'] if isinstance(key, str)}
        if 'container_seal' in changed_keys:
            changed_keys.add('container_type')  # read-only evidence for the protected original suffix
        validation['fields'] = {key: item for key, item in candidate['fields'].items() if key in changed_keys}
        issues = _source_feedback({'documents': [validation]}, sources[doc['source_id']])
        for key, item in plan.get('fields', {}).items():
            old_item = doc['fields'].get(key)
            if isinstance(old_item, dict) and old_item.get('value') and isinstance(item, dict) and not item.get('value'):
                issues.append(dict(field=key, problem='模板复核不能清空已提取的非空原值作为审核依据；保留原值，写入值另取BL。'))

        # A malformed protection revision cannot remove the preceding protection.
        # Recheck the proposed targets against that retained boundary instead.
        if any('protected_range_index' in item for item in issues):
            candidate['protected_ranges'] = deepcopy(doc.get('protected_ranges', []))
            validation['protected_ranges'] = candidate['protected_ranges']
            issues.extend(_source_feedback({'documents': [validation]}, sources[doc['source_id']]))
        bad_fields = {item['field'] for item in issues if 'field' in item}
        candidate['fields'] = deepcopy(doc['fields'])
        candidate['fields'].update({key: item for key, item in validation['fields'].items()
                                    if key not in bad_fields})
        for key in set(plan.get('fields', {})) & {'trade_term', 'trade_place'} - bad_fields:
            item = candidate['fields'].get(key)
            if not isinstance(item, dict) or not item.get('value') or item.get('confirmed') is False:
                continue
            header = candidate.setdefault('c1_header', {})
            old = header.get(key)
            if isinstance(old, dict) and old.get('ref') != item.get('ref'):
                try:
                    if sources[doc['source_id']].field_value(old, sheet=doc.get('sheet'), label=key)[0]:
                        continue  # Independent competing evidence remains visible.
                except (TypeError, ValueError, KeyError):
                    pass
            header[key] = item
        targets = deepcopy(doc.get('targets', [])) if 'targets' not in plan else []
        for target in candidate['targets'] if 'targets' in plan else ():
            if not isinstance(target, dict):
                continue
            keys = target.get('fields')
            own_sheet = target.get('sheet', doc.get('sheet')) == doc.get('sheet')
            if not own_sheet:
                issues.append(dict(target=target, problem='模板计划引用了其他视图的落点，请在本单据原表定位补写栏。'))
            invalid = (not own_sheet or not isinstance(keys, list) or any(not isinstance(key, str)
                       or key in bad_fields for key in keys))
            for issue in issues:
                ref = issue.get('ref') or {}
                invalid |= (issue.get('target') == target or
                    ('field' not in issue and ref.get('cell') == target.get('cell')
                     and ref.get('sheet', doc.get('sheet')) == target.get('sheet', doc.get('sheet'))))
            if not invalid:
                targets.append(target)
                continue
            # Keep only the old decision for this failed slot, never veto all
            # other independently bound fields/targets in the same workbook.
            for old in doc.get('targets', []):
                if (isinstance(old, dict) and old.get('cell') == target.get('cell')
                        and old.get('sheet', doc.get('sheet')) == target.get('sheet', doc.get('sheet'))
                        and (not isinstance(keys, list) or old.get('fields') == keys)
                        and old not in targets):
                    targets.append(deepcopy(old))
        candidate['targets'] = targets
        errors.extend(dict(document_id=ident, **item) for item in issues)
        doc.update(candidate)
    return resolved, errors


LINK_CLAIMS = ('amount_row_id', 'amount_basis', 'amount_scope', 'amount_method', 'price_group', 'pack_basis',
               'physical_group', 'brand_status', 'line_brand', 'declarant_scope', 'unit_match', 'goods_match')


def _nest_link_claims(result):
    """口径声明写在 customs_links[] 顶层或 assessment 里都接受；统一收进 assessment，已有的不覆盖。"""
    links = result.get('customs_links')
    if not isinstance(links, list):
        links = result['customs_links'] = []
    # 数组里夹带的说明文字等非对象项不是对应关系，丢弃，避免后续按对象读取时出错。
    links[:] = [link for link in links if isinstance(link, dict)]
    for link in links:
        claim = link.get('assessment') if isinstance(link.get('assessment'), dict) else {}
        for key in LINK_CLAIMS:
            if key in link and claim.get(key) in (None, '', {}):
                claim[key] = link[key]
        if claim:
            link['assessment'] = claim


def _apply_pricing_review(links, revised, affected):
    pricing = {'amount_row_id', 'amount_basis', 'amount_scope', 'amount_method', 'price_group'}
    amendments = defaultdict(list)
    for link in revised:
        row = link.get('pl_row')
        if isinstance(row, str) and row in affected and isinstance(link.get('assessment'), dict):
            amendments[row].append(link['assessment'])
    for link in links:
        candidates = amendments.get(link.get('pl_row'), ())
        if len(candidates) != 1:
            continue
        amendment = candidates[0]
        old = link.get('assessment') or {}
        if not amendment:
            link['assessment'] = {k: v for k, v in old.items() if k not in pricing | {'amount_method_ref'}}
            continue
        if 'amount_row_id' in amendment and amendment['amount_row_id'] != old.get('amount_row_id'):
            continue
        updates = {k: v for k, v in amendment.items() if k in pricing}
        if 'amount_method' in updates:
            old.pop('amount_method_ref', None)
        scope = updates.get('amount_scope')
        if (scope.get('value') if isinstance(scope, dict) else scope) == '本行':
            old.pop('price_group', None)
            updates.pop('price_group', None)
        old.update(updates)
        link['assessment'] = old


def _evidence_review_material(documents, sources, feedback, by_row):
    from .exchange_sources import declared_source_rows

    facts = _relation_facts(documents, sources, mode='rows')
    rows = {row['id']: (owner, row) for owner in facts for row in owner.get('customs_rows', ())}
    referenced = set(by_row)
    for link in feedback:
        referenced.update(declared_source_rows(link))
    master_docs = {
        rows[rid][0]['id'] for fields in by_row.values() for rid in fields.get('product_master', ())
        if rid in rows
    }
    selected = []
    reference_only = by_row and all(set(fields) == {'purchase_reference'} for fields in by_row.values())
    for doc in facts:
        if reference_only:
            found = [row for row in doc.get('customs_rows', ()) if row['id'] in referenced]
            if doc['role'] not in {'pl', 'purchase_order'} or not found:
                continue
            header = {key: value for key, value in doc.items() if key in
                      {'id', 'source_id', 'source_name', 'role', 'sheet', 'identity', 'identity_ref'}}
            row_keys = {'po_number', 'pi_number', 'pi_reference', 'pi_ref_header', 'po_line', 'source_reference',
                        'factory', 'customer_model', 'customs_model', 'english_description'}
            header['customs_rows'] = [
                {'id': row['id'], 'anchor': row['anchor'],
                 'fields': {key: value for key, value in row.get('fields', {}).items() if key in row_keys}}
                for row in found]
            selected.append(header)
            continue
        if doc['id'] in master_docs:
            selected.append(doc)
            continue
        if doc.get('role') in {'shipping_notice', 'grouping'}:
            selected.append(doc)
            continue
        known = [row for row in doc.get('customs_rows', ()) if row['id'] in referenced]
        if known:
            selected.append({**doc, 'customs_rows': known})
    return AITextMaterial('recognized-source-facts.json', _row_relation_text(selected, sources, customs=False)), rows


def _apply_row_evidence_review(links, revised, by_row, rows, purchase_facts=()):
    amendments, purchase_amendments = defaultdict(list), defaultdict(list)
    for item in revised:
        if isinstance(item, dict) and isinstance(item.get('pl_row'), str) and item['pl_row'] in by_row:
            amendments[item['pl_row']].append(item)
    for item in purchase_facts if isinstance(purchase_facts, list) else ():
        rid = item.get('pl_row') if isinstance(item, dict) else None
        if isinstance(rid, str) and 'purchase_reference' in by_row.get(rid, {}):
            purchase_amendments[rid].append(item)
    pricing_rows = {rid for rid, fields in by_row.items() if fields.get('pricing_method')}
    targeted_pricing = [
        item for rid in pricing_rows for item in amendments[rid]
        if len(amendments[rid]) == 1 and isinstance(item.get('assessment'), dict)
    ]
    _apply_pricing_review(links, targeted_pricing, pricing_rows)
    for link in links:
        rid = link.get('pl_row')
        changed = amendments.get(rid, ())
        if rid not in by_row or len(changed) > 1 or (not changed and not purchase_amendments.get(rid)):
            continue
        updated = changed[0] if changed else {}
        flags = by_row[rid]
        if 'purchase_reference' in flags:
            keys = ('po_number', 'po_line', 'source_reference')
            assessment = updated.get('assessment')
            nested = assessment.get('pl_purchase_facts') if isinstance(assessment, dict) else None
            claims = {}
            ambiguous = set()
            for candidate in (updated.get('pl_purchase_facts'), nested, updated.get('fields'), updated,
                              *purchase_amendments.get(rid, ())):
                if not isinstance(candidate, dict):
                    continue
                for key in keys:
                    value = candidate.get(key)
                    if isinstance(value, dict) or (key == 'source_reference' and isinstance(value, list)):
                        if claims.setdefault(key, value) != value:
                            ambiguous.add(key)
            if claims and not ambiguous:
                link['pl_purchase_facts'] = claims
        if 'product_master' in flags and isinstance(updated.get('source_rows'), list):
            # Only the targeted role may change. Leave every other approved
            # source and assessment untouched even if a reply repeats it.
            allowed_docs = {rows[i][0]['id'] for i in flags['product_master'] if i in rows}
            candidates = updated['source_rows']
            if all(isinstance(i, str) and i in rows for i in candidates):
                replacements = list(dict.fromkeys(i for i in candidates
                                   if rows[i][0].get('role') == 'product_master' and rows[i][0]['id'] in allowed_docs))
                invalid = any(rows[i][0].get('role') == 'product_master' and rows[i][0]['id'] not in allowed_docs
                              for i in candidates)
                if not invalid and (not flags.get('product_identity_candidates') or len(replacements) <= 1):
                    rest = [i for i in link.get('source_rows') or () if i not in flags['product_master']]
                    link['source_rows'] = rest + replacements
                    if len(replacements) == 1:
                        link.pop('_unconfirmed_product_master', None)
        assessment = updated.get('assessment') or {}
        if 'unit_match' in flags or 'product_master' in flags:
            if 'goods_match' in assessment:
                link.setdefault('assessment', {})['goods_match'] = assessment['goods_match']
            if isinstance(assessment.get('unit_match'), dict):
                link.setdefault('assessment', {})['unit_match'] = assessment['unit_match']


def _merge_relation_review(previous, revised, provided):
    """Omitted sections retain their established facts; each revised plan is complete."""
    result = deepcopy(previous)
    for key in provided:
        if key == 'template_plans':
            plans = revised.get(key) or []
            changed = {plan.get('document_id') for plan in plans if isinstance(plan, dict)}
            result[key] = [plan for plan in result.get(key, [])
                           if not isinstance(plan, dict) or plan.get('document_id') not in changed] + plans
        else:
            result[key] = revised[key]
    return result


_MAIN_SKIP_ROLES = frozenset({'product_master', 'packaging_master', 'factory_master', 'purchase_order', 'delivery_table'})
_ROW_STRIP_KEYS = ('targets', 'protected_ranges', 'metrics', 'cargo', 'visual_requests', 'other_bl_facts', 'customs_columns', 'customs_header_row')


def _relation_facts(documents, sources, *, mode='full'):
    from .exchange_sources import FIELDS, bound
    from .exchange_data import NUMBERS
    numeric = {semantic for column, semantic in FIELDS.items() if column in NUMBERS}
    numeric.update({'customs_amount', 'pricing_quantity', 'complete_unit_price', 'currency_decimals'})
    facts = []
    for original in documents:
        role = str(original.get('role') or '').lower()
        if mode == 'main' and role in _MAIN_SKIP_ROLES:
            continue
        if mode == 'rows' and role == 'bl':
            continue
        skip_keys = {'customers', 'customer_codes', '_cargo_alias_of', '_unclassified_notice_observations'}
        if mode == 'main':
            skip_keys.add('customs_rows')
        elif mode == 'rows':
            skip_keys.update(_ROW_STRIP_KEYS)
        doc = deepcopy({key: value for key, value in original.items() if key not in skip_keys})
        if mode == 'rows' and role in {'invoice', 'pl'}:
            doc['fields'] = {key: value for key, value in doc.get('fields', {}).items()
                             if key not in _SELLER_EVIDENCE_FIELDS}
        if mode == 'main' and isinstance(doc.get('pl_layout'), dict):
            doc['pl_layout'] = {key: value for key, value in doc['pl_layout'].items()
                                if key not in {'columns', 'cartons', 'unused_columns'}}
        elif doc.get('customs_rows') and isinstance(doc.get('pl_layout'), dict):
            # Expanded rows already carry column/observation bindings. Keep the
            # declared goods scope and physical groups for cross-source reasoning.
            doc['pl_layout'] = {key: value for key, value in doc['pl_layout'].items()
                                if key not in {'columns', 'cartons'}}
        source = (sources or {}).get(doc.get('source_id'))
        if role == 'shipping_notice' and source is not None:
            observations = _bound_notice_observations(original, source)
            if observations:
                doc['unclassified_observations'] = observations
        pricing_headers = {'shipping_notice': _NOTICE_PRICING_FIELDS, 'purchase_order': _PURCHASE_PRICING_FIELDS}
        if role in pricing_headers and isinstance(doc.get('fields'), dict):
            fields = doc['fields']
            for key in pricing_headers[role]:
                if key not in fields:
                    continue
                try:
                    value = _declared_field_value(source, doc, key, fields[key])[0] if source else ''
                except (ValueError, KeyError, TypeError):
                    value = ''
                if not value:
                    fields.pop(key)
        if source is not None and 'customs_rows' in doc:
            for row in doc.get('customs_rows', []):
                for key, item in row.get('fields', {}).items():
                    if key not in numeric or not isinstance(item, dict):
                        continue
                    try:
                        value = bound(source, item, row.get('anchor', {}).get('sheet', doc.get('sheet')), numeric=True)
                        if value is not None:
                            item['value'] = str(value[0])
                        else:
                            item.pop('value', None)
                    except (ValueError, KeyError, TypeError, ArithmeticError):
                        item.pop('value', None)
                        item['confirmed'] = False
        facts.append(doc)
    return facts


def _row_relation_text(documents, sources, *, customs):
    # Keep valid JSON and every original fact, but put an ID and its physical
    # anchor first on each row. The model must return the ID of that same record.
    encoded = []
    for document in documents:
        if not document.get('customs_rows'):
            encoded.append(json_text(document))
            continue
        header = json_text({key: value for key, value in document.items() if key != 'customs_rows'})
        rows = (json_text({**{key: row[key] for key in ('id', 'anchor') if key in row}, **row})
                for row in document['customs_rows'])
        separator = ',' if header != '{}' else ''
        encoded.append(header[:-1] + separator + '"customs_rows":[\n' + ',\n'.join(rows) + '\n]}')
    from .exchange_sources import pending_brand_scope

    pending = []
    for document in documents:
        source = (sources or {}).get(document.get('source_id'))
        if customs and source is not None and document.get('role') == 'pl':
            scope = pending_brand_scope(document, source)
            if scope is not None:
                pending.append(scope)
    targets = ',"pending_pl_brand_reviews":' + json_text(pending) if pending else ''
    return '{"documents":[\n' + ',\n'.join(encoded) + '\n]' + targets + '}'


def _template_view_questions(documents, sources, purposes):
    questions = []
    for doc in documents:
        role = doc.get('role')
        source = (sources or {}).get(doc.get('source_id'))
        if role not in {'invoice', 'pl'} or source is None or source.workbook is None:
            continue
        sheet = doc.get('sheet')
        fields = doc.get('fields', {})
        header = doc.get('c1_header') or {}
        own_evidence = {}
        missing = []
        def seen(key, claim):
            ref = claim.get('ref') if isinstance(claim, dict) else None
            if not isinstance(ref, dict) or ref.get('sheet', sheet) != sheet:
                return None
            try:
                value, _ = source.field_value(claim, sheet=sheet, label=key)
            except (TypeError, ValueError, KeyError):
                return None
            return {'value': value, 'ref': claim['ref']} if value else None

        if 'final_workbooks' in purposes:
            targets = {key for target in doc.get('targets', ()) if isinstance(target, dict)
                       and target.get('sheet', sheet) == sheet for key in (target.get('fields') or ())
                       if isinstance(key, str)}
            for key in ('shipper_name', 'shipper_address', 'seller_name', 'seller_address'):
                if (item := seen(key, fields.get(key))):
                    own_evidence[key] = item
            if own_evidence and 'shipper_address' not in targets:
                missing.append('本视图发货人地址补写落点')
            claim = fields.get('container_seal')
            if claim is None or (isinstance(claim, dict) and claim.get('value') == ''
                                 and claim.get('confirmed') is False):
                ref = claim.get('ref') if claim is not None else {}
                intended = [target for target in doc.get('targets', ()) if isinstance(target, dict)
                            and target.get('fields') == ['container_seal'] and target.get('sheet', sheet) == sheet]
                if (len(intended) == 1 and isinstance(ref, dict) and not ref.get('cells')
                        and ref.get('sheet', sheet) == sheet and ref.get('document_id', doc['id']) == doc['id']):
                    target, = intended
                    cell = target.get('cell')
                    before, prefix, suffix = (target.get(key) for key in ('before', 'prefix', 'suffix'))
                    cabinet = seen('container_type', fields.get('container_type'))
                    if (isinstance(cell, str) and ref.get('cell', cell) == cell and cabinet
                            and cabinet['ref'].get('cell') == cell and isinstance(suffix, str)
                            and cabinet['value'] in suffix and isinstance(prefix, str) and isinstance(before, str)):
                        overlap = len(prefix) + len(suffix) - len(before)
                        try:
                            actual = source.workbook[sheet][cell].value
                        except (KeyError, TypeError, ValueError):
                            actual = None
                        if (actual == before and overlap > 0 and prefix[-overlap:].strip(' ') == ''
                                and prefix[:-overlap] + suffix == before and before.startswith(prefix)):
                            own_evidence['container_seal_slot'] = dict(ref=dict(sheet=sheet, cell=cell),
                                before=before, prefix=prefix, suffix=suffix, container_type=cabinet)
                            missing.append('本视图柜封原栏是否已核为空')
        if 'customs_workbooks' in purposes and isinstance(header, dict):
            term = seen('trade_term', header.get('trade_term')) or seen('trade_term', fields.get('trade_term'))
            place = seen('trade_place', header.get('trade_place')) or seen('trade_place', fields.get('trade_place'))
            if term and not place:
                own_evidence['trade_term'] = term
                missing.append('原格成交术语及独立地点')
        if missing:
            questions.append({'document_id': doc['id'], 'sheet': sheet,
                              'unresolved': missing, 'original_evidence': own_evidence})
    return questions


def relate_documents(descriptor, service, documents, *, relation_feedback=None, template_materials=(),
                     visual_review=None, sources=None, purposes=(), independent_row_feedback=None):
    # Cross-source reasoning consumes extracted source facts, not modified files.
    # Numeric totals used by code are rebound to originals independently.
    c1 = set(purposes) & {'customs_workbooks', 'packing_handoff'}
    customs = 'customs_workbooks' in c1
    only_c1 = bool(c1) and not (set(purposes) - c1)
    # 同时选了审核／客户用单据和报关／包装目的时，逐行报关对应另用一个并行请求：
    # 一次请求既做提单审核、补写计划又做逐行对应，材料多时模型会漏掉逐行对应（BL 重测 2026-11-10）。
    row_step = RecognitionStep(descriptor, 'RELATE', purposes=tuple(c1)) if c1 and set(purposes) - c1 else None
    step = RecognitionStep(descriptor, 'RELATE', purposes=tuple(p for p in purposes if p not in c1) if row_step else purposes)
    # 箱单有货物行时，逐行对应整个空白也是没有答，不是没有对应。
    goods_read = any(doc.get('role') == 'pl' and doc.get('customs_rows') for doc in documents)
    step.needs_relations = not only_c1 and len(documents) > 1
    roles = {doc.get('role') for doc in documents}
    step.needs_header_checks = 'bl' in roles and bool(roles & {'invoice', 'pl'})
    (row_step or step).needs_links = bool(c1) and goods_read
    view_questions = _template_view_questions(documents, sources, purposes)
    if row_step is not None:
        main_material = AITextMaterial('recognized-source-facts.json',
                                       json_text({'documents': _relation_facts(documents, sources, mode='main'),
                                                  **({'template_view_questions': view_questions} if view_questions else {})}))
        row_material = AITextMaterial('recognized-source-facts.json',
                                      _row_relation_text(_relation_facts(documents, sources, mode='rows'), sources, customs=customs))
    else:
        facts = _relation_facts(documents, sources, mode='full' if only_c1 else 'main')
        main_material = AITextMaterial('recognized-source-facts.json',
                                       _row_relation_text(facts, sources, customs=customs) if only_c1 else json_text({'documents': facts,
                                           **({'template_view_questions': view_questions} if view_questions else {})}))
        row_material = main_material
        if only_c1:
            template_materials = ()
    materials = (main_material, *template_materials)
    def revise_rows(result, relation_step, row_feedback):
        if row_feedback and not relation_step.review_used:
            relation_step.review_used = True
            relation_step.recovery = 'relations'
            relation_step.effort = relation_step.policy['review_effort']
            only_pricing = all(item.get('pricing_method') is True for item in row_feedback)
            prior_links = result.get('customs_links', [])
            has_evidence = any(item.get('row_evidence') for item in row_feedback)
            scoped = has_evidence and all(
                isinstance(item['customs_link'].get('pl_row'), str)
                and (item.get('pricing_method') is True or item.get('row_evidence')) for item in row_feedback)
            evidence_by_row = defaultdict(dict)
            repair_material = row_material
            if scoped:
                for item in row_feedback:
                    ident = item['customs_link']['pl_row']
                    evidence_by_row[ident].update(item.get('row_evidence') or {'pricing_method': True})
                repair_material, repair_rows = _evidence_review_material(documents, sources,
                    [item['customs_link'] for item in row_feedback], evidence_by_row)
            feedback_rows = {item['customs_link']['pl_row'] for item in row_feedback} if only_pricing or scoped else set()
            pricing_instruction = ('若明确采用本次本行原额，必须给amount_method={"value":"本次行额","ref":原行额格}和amount_scope。'
                                   '若仍采用数量乘单价，须引用已识别的完整单价、同单位和本次数量原据，不能沿用缺单位的旧算法。'
                                   '没有可用路径时给assessment={}撤回计价；省略amount_method不是切换。')
            if scoped:
                roles = {key for flags in evidence_by_row.values() for key in flags}
                instructions = '只返回受影响PL行的customs_links；未点名行和字段保留。'
                if 'purchase_reference' in roles:
                    instructions += ('采购原引用修正放实际pl_row的pl_purchase_facts。'
                        '以各自原格引完整source_reference，只有有据时给纯po_number和po_line。'
                        '原引用逐格保留；纯号只由已选采购单头证明时引用该表头。'
                        '禁止按编号形状推断。')
                if 'product_master' in roles:
                    instructions += '主档修改以本行source_rows中的实际主档行ID呈现。'
                if roles & {'unit_match', 'product_master'}:
                    instructions += ('商品基础档是否为同一种货放assessment.goods_match（相同／不同／不明确），'
                                     '单位判断放assessment.unit_match，并引用同一已选依据。')
                if 'pricing_method' in roles:
                    instructions += '计价修正放同一pl_row的assessment。' + pricing_instruction
            elif only_pricing:
                instructions = '只返回指定PL行的customs_links，每行只改assessment中的计价字段。' + pricing_instruction
            else:
                instructions = '返回修订后的完整customs_links（顶层键仍为customs_links，不要再包一层）。复用已给事实和精确id；无依据的关系保留未知。'
            purchase_only = scoped and all(set(flags) == {'purchase_reference'} for flags in evidence_by_row.values())
            if purchase_only:
                instructions = ('只解决所列行的采购原引用及采购身份。完整source_reference逐格引用当前PL原文。'
                                '若同一PL原格的确给出可独立认定的纯单号或明细标识，po_number、po_line引该PL原格。'
                                '若纯单号只由已选采购单证明，po_number引已选采购单实际单号格，并给该单的document_id；'
                                '采购行上的印刷型号和行号仍由已选采购行证实，不当作PL字段的原格。'
                                '若两张采购单均有独立依据，保留疑问。保留其他未点名字段，不回复金额、单位等无关结果。'
                                '回复示例：{"customs_links":[{"pl_row":"原行ID","pl_purchase_facts":'
                                '{"source_reference":[{"value":"完整原引用","ref":{"sheet":"原表","cell":"引用格"}}],'
                                '"po_number":{"value":"该采购单号","ref":{"document_id":"已选采购单ID","sheet":"采购原表","cell":"单号原格"}}}}]}。'
                                '多个真实引用分别给原文与位置；没有证据的字段省略。')
            if scoped or only_pricing:
                focus = ('本次只纠正已点名PL采购引用' if purchase_only
                         else '本次只纠正所列PL行及反馈指出的字段或计价办法')
                relation_step.row_review_prompt = ('用户本次选择：customs_workbooks（最终Invoice和PL（报关）与C1）。' + focus
                    + '。依据本次反馈和对应原格返回局部结果，保留其它已通过关系。')
            relation_step.correction = json_text({
                **({} if purchase_only else {'recognized_relations': {'customs_links':
                    [link for link in prior_links if link.get('pl_row') in feedback_rows]
                    if only_pricing or scoped else prior_links}}),
                'relation_feedback': row_feedback,
                'instruction': instructions})
            for link in prior_links:
                checks = evidence_by_row.get(link.get('pl_row'), {})
                if checks.get('product_identity_candidates'):
                    link['_unconfirmed_product_master'] = [
                        *checks['product_master'], *checks['product_identity_candidates']]
            try:
                revised = relation_step.invoke(service, (repair_material,))
                if ('customs_links' in relation_step.response_keys or
                        (scoped and 'pl_purchase_facts' in relation_step.response_keys)):
                    _nest_link_claims(revised)
                    if scoped:
                        _apply_row_evidence_review(prior_links, revised.get('customs_links') or [],
                                                   evidence_by_row, repair_rows, revised.get('pl_purchase_facts'))
                    elif only_pricing:
                        _apply_pricing_review(prior_links, revised['customs_links'], feedback_rows)
                    else:
                        result['customs_links'] = revised['customs_links']
            except AIStructuringError as error:
                result.setdefault('issues', []).append(
                    '一次逐行对应复核未完成（' + safe_failure_diagnostic(error).code + '），保留首轮事实。')
            finally:
                relation_step.last_response = relation_step.correction = ''
                relation_step.row_review_prompt = ''

    def row_work():
        row_result = row_step.run(service, (row_material,))
        _nest_link_claims(row_result)
        if independent_row_feedback is not None:
            revise_rows(row_result, row_step, independent_row_feedback(row_result))
        return row_result

    main_failed = False
    if row_step is None:
        result = step.run(service, materials)
    else:
        import contextvars
        from concurrent.futures import ThreadPoolExecutor
        with ThreadPoolExecutor(max_workers=2) as pool:
            main = pool.submit(contextvars.copy_context().run, step.run, service, materials)
            rows = pool.submit(contextvars.copy_context().run, row_work)
            try:
                result = main.result()
            except AIStructuringError as main_error:
                # 主关系失败时不丢弃已成功的逐行对应；两者都失败则照常抛出。
                row_result = rows.result()
                main_failed = True
                result = {key: [] for key in ('groups', 'equivalent_bl_views', 'reference_sets', 'notice_matches',
                                              'cargo_checks', 'header_checks', 'template_plans',
                                              'customer_matches', 'visual_requests')}
                result['customs_links'] = row_result.get('customs_links') or []
                result['issues'] = ['对应关系识别未完成（' + safe_failure_diagnostic(main_error).code
                                    + '）；逐行报关对应已取得并保留'] + list(row_result.get('issues') or [])
            else:
                try:
                    row_result = rows.result()
                    result['customs_links'] = row_result.get('customs_links') or []
                    result.setdefault('issues', []).extend(row_result.get('issues') or [])
                except AIStructuringError as error:
                    result['customs_links'] = []
                    result.setdefault('issues', []).append(
                        '逐行报关对应未完成（' + safe_failure_diagnostic(error).code + '），相关字段待补。')
    _nest_link_claims(result)
    feedback = relation_feedback(result) if relation_feedback is not None else []
    if row_step is not None or only_c1:
        relation_step = row_step or step
        row_feedback = [item for item in feedback if item.get('customs_link')]
        feedback = [item for item in feedback if not item.get('customs_link')]
        if only_c1 and independent_row_feedback is not None:
            row_feedback = [*row_feedback, *independent_row_feedback(result)]
        revise_rows(result, relation_step, row_feedback)
    requests = [request for request in result.get('visual_requests', []) if isinstance(request, dict)]
    visual_materials, visual_issues = (), []
    if main_failed:
        requests, feedback = [], []  # 主请求已失败：无可复核的主关系，不再发主关系复核请求
    if requests and not step.review_used:
        if visual_review is not None:
            visual_materials, visual_issues = visual_review(requests)
        else:
            visual_issues = ['关系复核所需原图本次未取得；相关未确定字段保留未知。']
    elif requests:
        visual_issues = ['一次复核已使用，关系阶段所请求的额外视觉未执行；相关字段待确认。']
    if (feedback or visual_materials) and not step.review_used:
        step.review_used = True
        step.recovery = 'relations'
        semantic = visual_materials or any(item.get('group') or item.get('protected_ranges') or item.get('customs_link')
                                           for item in feedback)
        step.effort = step.policy['review_effort'] if semantic else step.policy.get('binding_review_effort', 'low')
        involved = {item.get('document_id') for item in feedback if item.get('document_id')}
        for item in feedback:
            group = item.get('group') or {}
            for key in ('invoice_ids', 'pl_ids', 'bl_ids', 'shipping_notice_ids'):
                involved.update(i for i in group.get(key, []) if isinstance(i, str))
        involved.update(request.get('document_id') for request in requests if request.get('document_id'))
        names = {doc['source_name'] for doc in documents if doc['id'] in involved}
        selected = [m for m in template_materials if not names or m.source_name in names]
        replacements = {m.source_name: m for m in visual_materials}
        selected = [replacements.pop(m.source_name, m) for m in selected] + list(replacements.values())
        prior = {'groups': result.get('groups', []), 'template_plans': [p for p in result.get('template_plans', [])
                  if isinstance(p, dict) and (not involved or p.get('document_id') in involved)]}
        if any(item.get('customs_link') for item in feedback):
            prior['customs_links'] = result.get('customs_links', [])
        step.correction = json_text({'recognized_relations': prior, 'relation_feedback': feedback,
            'instruction': '只返回需要修订的顶层部分，省略部分继承首轮。template_plans只返回受影响document的完整计划，撤回该文档目标仍用targets=[]。其他数组若修订须给该部分完整结果。复用已给事实和精确id，不重抄无关货行、金额或审核文字；无依据的关系保留未知。'})
        try:
            revised = step.invoke(service, (main_material, *selected))
            result = _merge_relation_review(result, revised, step.response_keys)
            _nest_link_claims(result)
        except AIStructuringError as error:
            result.setdefault('issues', []).append('一次关系复核未完成（' + safe_failure_diagnostic(error).code + '），保留首轮事实。')
        finally:
            step.last_response = step.correction = ''
    result.setdefault('issues', []).extend(visual_issues)
    result['issues'] = [msg for i in (result.get('issues') or []) if (msg := _format_issue_text(i))]
    result['_recognition'] = dict(logical_calls=step.call_count, reviewed=step.review_used,
        recovery=step.recovery, requests=step.request_stats)
    if row_step is not None:
        result['_recognition'].update(logical_calls=step.call_count + row_step.call_count,
            requests=step.request_stats + row_step.request_stats,
            row_links=dict(logical_calls=row_step.call_count, reviewed=row_step.review_used, recovery=row_step.recovery))
    return result
