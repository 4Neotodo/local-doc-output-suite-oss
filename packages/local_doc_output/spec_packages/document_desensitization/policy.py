"""Source-bound plans, detail protection and per-batch simulated identities."""
from __future__ import annotations

import json
import secrets
import string
from dataclasses import dataclass


class NeedsReview(ValueError):
    """A particular file cannot safely satisfy the preservation contract."""

    def __init__(self, message, *, retryable=True, user=None):
        super().__init__(message)  # For the model's correction and the processing record.
        self.retryable = retryable
        self.user = user  # Cause and next step in the user's words, when the user can act on it.


class SimulationDoesNotFit(NeedsReview):
    def __init__(self, group, message):
        super().__init__(message, retryable=False,
                         user='原来的位置太短，放不下模拟信息。可以改选“清空第三方信息”后重新处理，或手工处理。')
        self.group = group


FIELDS = frozenset({'name', 'address', 'phone', 'email', 'website', 'contact', 'logo', 'stamp'})
PRICE_FIELDS = frozenset({'unit_price', 'summary_amount', 'summary_words'})
MODES = frozenset({'none', 'blank', 'fake'})


def parse_object(text):
    value = text.strip()
    if value.startswith('```') and value.endswith('```'):
        value = value.split('\n', 1)[1].rsplit('```', 1)[0].strip()
    def pairs(items):
        result = {}
        for key, item in items:
            if key in result:
                raise NeedsReview('识别响应含重复字段，待检查')
            result[key] = item
        return result
    try:
        result = json.loads(value, object_pairs_hook=pairs,
                            parse_constant=lambda item: (_ for _ in ()).throw(ValueError(item)))
    except (ValueError, TypeError) as error:
        raise NeedsReview('识别结果不是完整有效的JSON，待检查') from error
    if type(result) is not dict:
        raise NeedsReview('识别结果结构不完整，待检查')
    return result


ROLE_LABELS = {'name': '公司名称', 'address': '地址', 'phone': '电话传真', 'email': '邮箱', 'website': '网址',
               'contact': '联系人', 'logo': 'Logo', 'stamp': '印章', 'unit_price': '单价',
               'summary_amount': '汇总金额', 'summary_words': '汇总的文字金额'}


def blank(text):
    return ''.join(character if character in '\r\n\t' else ' ' for character in text)


def overlaps(left, right):
    return left[0] < right[2] and right[0] < left[2] and left[1] < right[3] and right[1] < left[3]


def rectangle(value, where='未注明的位置'):
    if (type(value) is not list or len(value) != 4
            or any(type(item) not in (int, float) or not 0 <= item <= 1 for item in value)
            or value[0] >= value[2] or value[1] >= value[3]):
        raise NeedsReview('识别结果没有给出可用的位置框，无法确定要处理或保留哪一块：' + where)
    return tuple(value)


def is_own(entities, key):
    entity = entities.get(key)
    return entity is not None and entity['party'] == 'own' and entity['own_confident'] is True


def add_uncertain(plan, source, mode, reference, reason, *, exact=False):
    """Clear a located but unresolved position; the user restores it if it should stay."""
    label = ROLE_LABELS.get(reference.get('field'), '内容类型不明')
    if 'page' in reference:
        # 计划只含选项启用的目标；可信本公司和已绑定的保留值都不能清。
        clear = selected_targets(plan, mode, clear_prices=True)
        keep = [target for target in plan['targets'] if target not in clear] + plan['retained']
        bound, = source.uncertain_targets(reference, keep)
        merged = [target for target in clear + plan['uncertain'] if source.references_overlap(bound, target)]
        if merged:
            source.merge_uncertain(bound, merged, keep)
            for key in ('targets', 'uncertain'):
                plan[key] = [target for target in plan[key] if target not in merged]
        plan['uncertain'].append({**bound, 'note': label + '：' + reason})
        return

    def same(target):
        return (target['id'] == reference['id'] if 'id' in reference else
                source.references_overlap(target, reference))
    keep = [target for target in plan['targets'] if mode == 'blank' and target['field'] not in PRICE_FIELDS
            and is_own(plan['entities'], target.get('entity')) and same(target)]
    chosen = [target for target in plan['targets'] if same(target) and target not in keep]
    if exact and not any(source.references_overlap(target, reference) for target in chosen + plan['uncertain']):
        chosen = []
    else:
        exact = False
    targets = source.uncertain_targets(reference, keep, exact)
    if exact is False:
        plan['uncertain'] = [target for target in plan['uncertain'] if not same(target)]
    plan['targets'] = [target for target in plan['targets'] if target not in chosen]
    plan['uncertain'] += [{**target, 'note': label + '：' + reason} for target in targets]


def validate_plan(value, source, mode='blank', clear_prices=False, *, final=False):
    """Bind actionable locations; explanations are not an executable contract.

    ``final`` means no correction is left: a located but unresolved target is
    cleared and listed instead of failing the file (human_spec section 4).

    human_spec §§2–4: roles come from the model. Formula protection, source
    quotes, coverage and intersections are facts checked against the file.
    """
    if (value.get('complete') is not True or type(value.get('entities')) is not list
            or type(value.get('targets')) is not list or type(value.get('protected')) is not list):
        raise NeedsReview('识别未能完整确定处理位置及产品明细范围，待检查')
    covered = value.get('covered_parts')
    # human_spec section 4: coverage annotations do not edit data. Require
    # every real part; actionable targets remain source-bound below.
    if (type(covered) is not list or any(type(item) is not str for item in covered)
            or not set(source.part_ids).issubset(covered)):
        raise NeedsReview('识别未覆盖全部工作表或文档部分，待检查')
    entities = {}
    for entity in value['entities']:
        if (type(entity) is not dict or type(entity.get('id')) is not str or not entity['id']
                or entity['id'] in entities or type(entity.get('name')) is not str
                or entity.get('party') not in {'own', 'third', 'unknown'}
                or type(entity.get('own_confident')) is not bool):
            raise NeedsReview('公司身份声明不完整或重复，待检查')
        entities[entity['id']] = entity
    protected = source.protection(value['protected'])
    retained = value.get('retained', [])
    if type(retained) is not list:
        raise NeedsReview('关键保留值的位置未提供，待检查')
    bound_retained = []
    for reference in retained:
        if type(reference) is not dict:
            raise NeedsReview('关键保留值的来源位置无效，待检查')
        try:
            bound_retained.append(source.validate_reference(dict(reference)))
        except NeedsReview:
            if not final:  # An unusable kept-value note never authorises an edit.
                raise
    targets, uncertain = [], []
    formulas, visible = [], []
    occupied = set()

    def bind(item):
        if item.get('field') not in FIELDS | PRICE_FIELDS:
            raise NeedsReview('目标字段未绑定到本规格允许的处理角色，待检查')
        price = item['field'] in PRICE_FIELDS
        if (price and not clear_prices) or (not price and mode == 'none'):
            return
        if not price and item.get('entity') not in entities:
            raise NeedsReview('身份目标缺少可对应的公司实体，待检查')
        target = {key: val for key, val in item.items() if not key.startswith('_')}
        if (not price and mode == 'blank' and entities[item['entity']]['party'] == 'own'
                and entities[item['entity']]['own_confident'] is True
                and target.get('id') in getattr(source, 'header_footer_parts', {})):
            # This header is retained by selected_targets; bind its quote without requiring editing.
            targets.append(source.validate_reference(target))
            return
        # Physical formula / field markers take priority over a model target.
        if price and source.formula_target(target):
            formulas.append(source.location(target))
            visible.append(target)
            return
        if item.get('confident_location') is False:
            raise NeedsReview('识别不能确定具体位置：' + source.location(target))
        source.validate_target(target, protected, occupied)
        if any(source.references_overlap(target, reference) for reference in bound_retained):
            raise NeedsReview('清除目标与明确保留值位置重叠：' + source.location(target))
        targets.append(target)

    if any(type(item) is not dict for item in value['targets']):
        raise NeedsReview('目标字段未绑定到本规格允许的处理角色，待检查')
    requested = [dict(item) for item in value['targets']]
    source.assign_repeated_quotes(requested)
    for item in requested:
        try:
            bind(item)
        except NeedsReview as error:
            if not final or not error.retryable:
                raise
            if not (mode == 'blank' and item.get('field') in FIELDS and is_own(entities, item.get('entity'))):
                uncertain.append(item)
    plan = {'entities': entities, 'targets': targets, 'uncertain': [], 'protected': protected,
            'retained': bound_retained, 'formula_locations': formulas,
            'visible': visible + source.visible_references(value.get('visible_amounts')) if clear_prices else [],
            'visible_known': type(value.get('visible_amounts')) is list}
    for item in uncertain:
        add_uncertain(plan, source, mode, item, '识别结果和原件对不上，或说不清具体是哪一块')
    return plan


def selected_targets(plan, mode, clear_prices=False):
    if mode not in MODES:
        raise NeedsReview('请选择有效的脱敏模式')
    selected = []
    for item in plan['targets']:
        if item['field'] in PRICE_FIELDS:
            if clear_prices:
                selected.append(item)
        elif mode != 'none' and (mode == 'fake'
                or not (plan['entities'][item['entity']]['party'] == 'own'
                        and plan['entities'][item['entity']]['own_confident'] is True)):
            selected.append(item)
    return selected


def merge_scope_plans(source_id, source, scopes, plans):
    """Combine already bound plans; namespace references, never infer identities."""
    if not set(source.part_ids).issubset(part for scope in scopes for part in scope.part_ids):
        raise NeedsReview('识别未覆盖全部工作表或文档部分，待检查')
    result = {'entities': {}, 'targets': [], 'uncertain': [], 'protected': set(), 'retained': [], 'formula_locations': [],
              'visible': [], 'visible_known': True}
    for scope in scopes:
        plan = plans[scope.key]
        keys = {key: json.dumps([source_id, scope.key, key], ensure_ascii=False, separators=(',', ':'))
                for key in plan['entities']}
        result['entities'].update({keys[key]: {**entity, 'id': keys[key]}
                                   for key, entity in plan['entities'].items()})
        for target in plan['targets']:
            target = dict(target)
            if target.get('entity') in keys:
                target['entity'] = keys[target['entity']]
            result['targets'].append(target)
        result['uncertain'].extend(plan.get('uncertain', ()))
        result['protected'].update(plan['protected'])
        result['retained'].extend(plan.get('retained', ()))
        result['formula_locations'].extend(plan.get('formula_locations', ()))
        result['visible'].extend(plan.get('visible', ()))
        result['visible_known'] = result['visible_known'] and plan.get('visible_known', True)
    return result


@dataclass
class FakeBatch:
    groups: dict[str, str]
    values: dict[tuple[str, str], str]

    @classmethod
    def create(cls, sources, groups):
        lengths = {}
        for source_id, source, plan in sources:
            for target in selected_targets(plan, 'fake'):
                if target['field'] in {'logo', 'stamp'}:
                    continue
                key = (groups[source_id + ':' + target['entity']], target['field'])
                length = len(target['before'])
                lengths[key] = min(length, lengths.get(key, length))
        tokens = {group: ''.join(secrets.choice(string.ascii_uppercase) for _ in range(4))
                  for group in set(groups.values())}
        if len(set(tokens.values())) != len(tokens):
            raise NeedsReview('模拟身份发生重复，请重新生成本批')
        values = {}
        for (group, field), length in lengths.items():
            if length < 2:
                raise SimulationDoesNotFit(group, '可替换区域过短，无法一致放入模拟内容，待检查')
            token = tokens[group]
            candidates = {
                'name': [f'Demo {token} Ltd.', f'Demo {token}', token],
                'address': [f'123 Sample Road, {token}', f'Demo {token}', token],
                'contact': [f'Alex {token}', token],
                'phone': [f'+1 202 555 01{secrets.randbelow(100):02d}', '000-0000', '0000'],
                'email': [f'{token.lower()}@example.invalid'],
                'website': [f'https://{token.lower()}.invalid', f'{token.lower()}.invalid'],
            }[field]
            match = next((item for item in candidates if len(item) <= length), None)
            if match is None:
                # Never turn an invalid-domain address into a real contact by truncating it.
                if field in {'email', 'website'}:
                    raise SimulationDoesNotFit(group, '联系方式区域过短，无法保版式放入模拟地址，待检查')
                match = token[:length]
            values[group, field] = match
        for group, token in tokens.items():
            values[group, 'logo'] = 'SIM ' + token
            values[group, 'stamp'] = 'SIM ' + token
        return cls(groups, values)

    def replacement(self, source_id, target):
        group = self.groups[source_id + ':' + target['entity']]
        value = self.values[group, target['field']]
        if target['field'] in {'logo', 'stamp'}:
            return value
        if len(value) > len(target['before']):
            raise NeedsReview('修正后的目标无法放入本批已冻结模拟资料，待检查', retryable=False)
        return value.ljust(len(target['before']))


class FrozenFakeBatch:
    """Keep the generated batch fixed while a file corrects source references."""

    def __init__(self, batch, plans):
        self.batch, self.plans = batch, plans

    def replacement(self, source_id, target):
        return self.batch.replacement(source_id, target)

    @staticmethod
    def _claims(entity):
        aliases = entity.get('aliases', ())
        aliases = [aliases] if isinstance(aliases, str) else aliases if isinstance(aliases, list) else []
        return entity['name'], frozenset(alias for alias in aliases if isinstance(alias, str))

    @staticmethod
    def _position(target):
        return tuple(json.dumps(target.get(key), sort_keys=True, ensure_ascii=False)
                     for key in ('id', 'page', 'rect', 'start', 'end', 'before', 'field'))

    def align(self, source_id, plan):
        """An ID rename may reuse the same original evidence; new identities cannot."""
        original = self.plans[source_id]
        previous = {self._position(target): target['entity']
                    for target in selected_targets(original, 'fake')}
        targets = selected_targets(plan, 'fake')
        keys = {}
        for key in {target['entity'] for target in targets}:
            entity = plan['entities'][key]
            candidates = {previous[self._position(target)] for target in targets
                          if target['entity'] == key and self._position(target) in previous}
            if key in original['entities'] and self._claims(entity) == self._claims(original['entities'][key]):
                candidates.add(key)
            if len(candidates) != 1:
                raise NeedsReview('修正后的公司身份无法沿用本批已冻结对应，待检查', retryable=False)
            old = candidates.pop()
            if self._claims(entity) != self._claims(original['entities'][old]):
                raise NeedsReview('修正后的公司身份已改变，本文件待检查', retryable=False)
            keys[key] = old
        aligned = {**plan, 'entities': {keys.get(key, key): {**entity, 'id': keys.get(key, key)}
                                      for key, entity in plan['entities'].items()},
                   'targets': [{**target, **({'entity': keys[target['entity']]}
                                if target.get('entity') in keys else {})} for target in plan['targets']]}
        for target in selected_targets(aligned, 'fake'):
            try:
                self.replacement(source_id, target)
            except KeyError as error:
                raise NeedsReview('修正后的公司字段无法沿用本批已冻结模拟资料，待检查', retryable=False) from error
        return aligned

