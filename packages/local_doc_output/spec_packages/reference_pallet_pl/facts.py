"""Source-backed expression evaluation and semantic association boundary."""
import json,re,time
from dataclasses import replace
from pathlib import Path
from copy import deepcopy
from collections import Counter
from decimal import Decimal, localcontext
from .planner import dec,integer,ReferenceFailure,fail,normalize_observations
from .source_date import verified_day
from .baseline.local_review import request, decode as decode_response
from local_doc_output.ai_structuring import AITextRequest, safe_failure_diagnostic
from local_doc_output.phase_b.errors import request_diagnostic_context, RunContractError, RunInputCancelled
from local_doc_output.source_materials import validate_cell_coordinate

FACTORS={'cm':Decimal(1),'mm':Decimal('.1'),'m':Decimal(100),'kg':Decimal(1),'g':Decimal('.001'),'count':Decimal(1),'m3':Decimal(1000000),'cm3':Decimal(1),'mm3':Decimal('.001')}
ALIASES={'cm':('cm','厘米','公分'),'mm':('mm','毫米'),'m':('m','米'),'kg':('kg','kgs','公斤','千克'),'g':('g','克')}

def cell_text(fact):
    return json.loads(fact.value_text) if fact.value_type == 'STRING' else fact.value_text

class Evidence:
    def __init__(self,cells,packaging_sources,active_rows=None,blocked_cells=None,spans=None):
        self.cells=cells; self.sources=set(packaging_sources); self.active_rows=active_rows or {}; self.blocked_cells=blocked_cells or {}
        self.spans=spans or {}
    def canonical_ref(self,ref):
        if not isinstance(ref,dict): raise ValueError('missing cell reference')
        name,sheet,cell=(ref.get(k) for k in ('source','sheet','cell'))
        row,column=validate_cell_coordinate(cell)
        for worksheet,anchor,start,end,label in self.spans.get(name,()):
            first,last=label.split(':',1)
            _,left=validate_cell_coordinate(first);_,right=validate_cell_coordinate(last)
            if worksheet==sheet and start<=row<=end and left<=column<=right:
                return {**ref,'cell':anchor}
        return ref
    def cell(self,ref,*,packing=True):
        ref=self.canonical_ref(ref)
        name,sheet,cell=(ref.get(k) for k in ('source','sheet','cell'))
        if packing and name not in self.sources: raise ValueError('not a selected packaging source')
        if (sheet,cell) in self.blocked_cells.get(name,set()): raise ValueError('superseded manual master value')
        try: fact=self.cells[name][(sheet,cell)]
        except (KeyError,TypeError): raise ValueError('source coordinate does not exist') from None
        if fact.value_text is None: raise ValueError('empty source cell')
        if name in self.active_rows:
            row=int(re.search(r'\d+$',cell).group())
            if row!=1 and (sheet,row) not in self.active_rows[name]: raise ValueError('inactive master row')
        return fact
    def refs(self,refs,*,packing=True):
        if not isinstance(refs,list) or not refs: raise ValueError('missing provenance')
        for ref in refs: self.cell(ref,packing=packing)
        result=[]
        for ref in refs:
            canonical=self.canonical_ref(ref)
            if canonical not in result: result.append(deepcopy(canonical))
        return result
    def number(self,expr,*,kind='count'):
        if expr is None: return None
        with localcontext() as context:
            context.prec=1000
            value,powers=self._evaluate(expr)
            expected={'count':(0,0),'length':(1,0),'mass':(0,1),'volume':(3,0)}[kind]
            if powers!=expected: raise ValueError('source expression has wrong physical dimension')
            return value / Decimal(1000000) if kind == 'volume' else value
    def pallet_count(self,fact):
        """A single pallet is an evidenced entity, not the numeric value of its ID."""
        if not isinstance(fact,dict):
            raise ValueError('托数缺少单托身份或原托数量的角色证据')
        role = fact.get('role')
        if role == 'single_pallet':
            if fact.get('quantity') is not None:
                raise ValueError('单托身份不能同时作为托数量表达式')
            refs = self.refs([fact.get('identity'),fact.get('role_ref')])
            return Decimal(1), refs
        if role == 'pallet_quantity':
            if fact.get('identity') is not None:
                raise ValueError('原托数量不能同时声明为单托身份')
            refs = self.refs(numeric_refs(fact.get('quantity')) + [fact.get('role_ref')])
            count = self.number(fact.get('quantity'))
            integer(count, positive=True)
            return count, refs
        raise ValueError('托数须区分single_pallet与pallet_quantity，不能直接使用无角色EXPR')
    def _evaluate(self,expr,depth=0):
        if depth>8 or not isinstance(expr,dict): raise ValueError('numbers must have source expressions')
        op=expr.get('op')
        if op=='cell':
            fact=self.cell(expr); raw=cell_text(fact).strip()
            if 'component' in expr:
                values=re.split(r'\s*[*×xX]\s*',raw)
                if len(values)!=3 or type(expr['component']) is not int or expr['component'] not in (0,1,2): raise ValueError('invalid dimension component')
                raw=values[expr['component']]
            n=dec(raw.replace(',','')); unit=expr.get('unit')
            if unit not in FACTORS: raise ValueError('unsupported or missing source unit')
            if unit!='count':
                value=cell_text(self.cell(expr.get('unit_ref'))).casefold().replace('³','3').replace('²','2')
                tokens=re.findall(r'(?<![a-z])(?:cbm|mm|cm|kg|kgs|m|g)(?:\^?[23])?(?![a-z])|千克|公斤|厘米|公分|毫米|(?<!千)克|(?<!厘|毫)米',value)
                aliases={'kgs':'kg','千克':'kg','公斤':'kg','克':'g','厘米':'cm','公分':'cm','毫米':'mm','米':'m','cbm':'m3','m^3':'m3','cm^3':'cm3','mm^3':'mm3'}
                declared={aliases.get(v,v) for v in tokens}
                if declared!={unit}: raise ValueError('source unit is absent, conflicting, or different')
            return n*FACTORS[unit], (3,0) if unit in ('m3','cm3','mm3') else (1,0) if unit in ('cm','mm','m') else (0,1) if unit in ('kg','g') else (0,0)
        args=expr.get('args')
        if op not in ('add','multiply','divide') or not isinstance(args,list) or not 2<=len(args)<=100:
            raise ValueError('unsupported evidence expression')
        values=[self._evaluate(a,depth+1) for a in args]
        value,powers=values[0]
        for n,dimensions in values[1:]:
            if op=='add':
                if dimensions!=powers: raise ValueError('cannot add different physical dimensions')
                value+=n
            else:
                if op=='divide' and n==0: raise ValueError('zero divisor')
                value=value*n if op=='multiply' else value/n
                powers=tuple(a+b if op=='multiply' else a-b for a,b in zip(powers,dimensions))
        return value,powers
    def boolean(self,fact):
        if fact is None: return None
        if not isinstance(fact,dict) or type(fact.get('value')) is not bool: raise ValueError('explicit boolean evidence required')
        refs=self.refs(fact.get('refs'))
        quote=fact.get('quote')
        if not isinstance(quote,str) or not quote.strip() or not any(quote in cell_text(self.cell(r)) for r in refs):
            raise ValueError('boolean statement is not present in source')
        return fact['value']


def generate(service, prompt, materials, deadline, *, stage, evidence, effort=None, repair_effort=None, corrections=False,
             thinking_policy=None, attempt_timeout_seconds=None):
    """Packaging has its own response shape, not an Invoice/PL document shape."""
    current_prompt = prompt
    with request_diagnostic_context(group_id=stage, source_names=tuple(m.source_name for m in materials)):
        for attempt in range(1 if corrections else 2):
            req = request(current_prompt, materials, deadline,
                effort if attempt == 0 else repair_effort)
            if isinstance(req, AITextRequest) and (thinking_policy is not None or attempt_timeout_seconds is not None):
                updates = {}
                if thinking_policy == 'omit':
                    updates['thinking_policy'] = None
                elif thinking_policy is not None:
                    updates['thinking_policy'] = thinking_policy
                if attempt_timeout_seconds is not None:
                    updates['attempt_timeout_seconds'] = attempt_timeout_seconds
                req = replace(req, **updates)
            event = {'stage':stage, 'sources':[m.source_name for m in materials], 'review':bool(attempt)}
            try:
                if time.monotonic() >= deadline:
                    raise TimeoutError('estimated PL fact deadline reached')
                response = service.generate_text(req)
            except Exception as error:
                if not corrections or isinstance(error, (RunInputCancelled, RunContractError)):
                    raise
                code = safe_failure_diagnostic(error).code
                category = getattr(error, 'operation_diagnostic', {}).get('category')
                if (category in ('authentication_or_permission', 'rate_limit', 'budget')
                        or getattr(error.__cause__, 'code', None) == 402):
                    raise
                if not isinstance(error, TimeoutError) and code not in ('PROVIDER_INCOMPLETE', 'PROVIDER_TRANSPORT_FAILED'):
                    raise
                event['invalid_response'] = 'TimeoutError' if isinstance(error, TimeoutError) else code
                evidence.append(event)
                return {'corrections':[]}, False
            evidence.append(event)
            try:
                value = decode_response(response)
                if corrections:
                    if not isinstance(value,dict) or set(value)!={'corrections'} or not isinstance(value['corrections'],list):
                        raise ValueError('fact review requires only a corrections array')
                elif any(not isinstance(value.get(key), list) for key in ('observations','pallets','matches')):
                    raise ValueError('packaging facts require observations, pallets and matches arrays')
                return value, bool(attempt)
            except (ValueError, TypeError, RecursionError) as error:
                if corrections:
                    evidence[-1]['invalid_response'] = str(error)[:1000]
                    return {'corrections':[]}, False
                if attempt:
                    raise
                current_prompt = (prompt+'\n仅修复本次完整事实JSON的结构，不新增包装规则或方案。'
                    '\n必须有observations、pallets、matches数组；无法确认的事实留空。'
                    '\n结构错误：'+str(error)[:1000]+'\n上次返回：\n'+response.content[:16000])


def _length_units(expression):
    if isinstance(expression,list):return {u for item in expression for u in _length_units(item)}
    if not isinstance(expression,dict):return set()
    if expression.get('op')=='cell':return {expression.get('unit')}-{'count'}
    return _length_units(expression.get('args'))


def centimetres_written_as_mm(expression, size, direct, count=1):
    """规格第7节：原件尺寸单位写毫米、按它算的材积正好是原件材积的千分之一时，尺寸实为厘米；返回厘米尺寸，否则 None。

    只看毫米：材积把升写成立方米也会差1000倍，单位写厘米的不能据此改。"""
    if size is None or not direct or not count or _length_units(expression)!={'mm'}:
        return None
    fixed=[v.quantize(Decimal(1)) if v==v.to_integral_value() else v.normalize() for v in (value*10 for value in size)]
    volume=fixed[0]*fixed[1]*fixed[2]*count/Decimal(1000000)
    rounding=Decimal(1).scaleb(direct.as_tuple().exponent)/2
    return fixed if abs(volume-direct)<=max(direct/100,rounding) else None


def numeric_refs(expression):
    if not isinstance(expression,dict):return []
    if expression.get('op')=='cell':return [{k:expression[k] for k in ('source','sheet','cell')}]
    return [r for arg in expression.get('args',[]) for r in numeric_refs(arg)]


def measurement_refs(expression, depth=0, *, physical_values=False, include_units=True):
    """Numeric and unit citations, including all supported size forms."""
    if depth>8:
        return []
    if isinstance(expression,list):
        return [ref for item in expression for ref in measurement_refs(item,depth,physical_values=physical_values,include_units=include_units)]
    if not isinstance(expression,dict):
        return []
    if expression.get('op')=='cell':
        if physical_values and expression.get('unit')=='count':
            return []
        refs = [{key:expression.get(key) for key in ('source','sheet','cell')}]
        if include_units and not physical_values and expression.get('unit')!='count' and isinstance(expression.get('unit_ref'),dict):
            refs.append({key:expression['unit_ref'].get(key) for key in ('source','sheet','cell')})
        return refs
    args = expression.get('args',[])
    return [ref for arg in args for ref in measurement_refs(arg,depth+1,physical_values=physical_values,include_units=include_units)] if isinstance(args,list) else []


MEASUREMENT_FIELDS = {'size':'尺寸','cbm':'材积','net':'净重','gross':'毛重','tare':'托自重'}


class _ReviewedRecord(dict):
    """Local correction provenance; JSON keys cannot create these attributes."""
    withdrawals = ()
    coverage_refs = ()


def _withdrawals(record):
    return record.withdrawals if isinstance(record,_ReviewedRecord) else ()


def _withdrawn_refs(record, *, coverage=False):
    refs = list(record.coverage_refs) if isinstance(record,_ReviewedRecord) else []
    for note in _withdrawals(record):
        if coverage:
            expr = note['expression']
            for item in expr if isinstance(expr,list) else [expr]:
                refs.extend(numeric_refs(item))  # Includes every original count factor.
        else:
            refs.extend(note['refs'])
    return refs


def _source_ambiguity_shape(note):
    return (isinstance(note,dict) and set(note)=={'field','kind','value_ref','quote'}
            and isinstance(note.get('field'),str) and note['field'] in MEASUREMENT_FIELDS
            and note.get('kind') in ('unit','scope')
            and isinstance(note.get('value_ref'),dict)
            and set(note['value_ref'])=={'source','sheet','cell'}
            and all(isinstance(v,str) and v for v in note['value_ref'].values())
            and isinstance(note.get('quote'),str) and bool(note['quote'].strip())
            and any(char.isdecimal() for char in note['quote']))


def source_ambiguities(record, verified, evidence):
    """Cited, record-bound unresolved measurements; never change numeric facts."""
    notes = record.get('source_ambiguities')
    if not isinstance(record.get('id'),str) or not record['id'] or not isinstance(notes,list):
        return []
    accepted = []
    for note in notes:
        if not _source_ambiguity_shape(note):
            continue
        field = note['field']
        if field not in verified or verified[field] is not None:
            continue
        try:
            ref = evidence.refs([note['value_ref']])[0]
            quote = str(cell_text(evidence.cell(ref)))
            if note['quote']!=quote:
                continue
            expression = record.get(field)
            own = [evidence.canonical_ref(r) for r in measurement_refs(expression,physical_values=True)]
            if expression is not None:
                if ref not in own:
                    continue
            elif ref not in evidence.refs(record.get('refs')):
                continue
            other = [r for key in ('pcs',*MEASUREMENT_FIELDS) if key!=field
                     for r in measurement_refs(record.get(key))]
            other += [r for part in record.get('parts',[]) if isinstance(part,dict)
                      for r in measurement_refs(part.get('cartons'))]
            count = record.get('pallet_count')
            if isinstance(count,dict):
                other += measurement_refs(count.get('quantity'))
                other += [count[key] for key in ('identity','role_ref') if isinstance(count.get(key),dict)]
            for key in ('is_tail','gross_includes_pallet'):
                fact = record.get(key)
                if isinstance(fact,dict) and isinstance(fact.get('refs'),list):
                    other += fact['refs']
            if ref in [evidence.canonical_ref(r) for r in other]:
                continue
            if any(isinstance(record.get(key),str) and quote.strip().casefold()==record[key].strip().casefold()
                   for key in ('customer','factory','factory_short_name','item')):
                continue
            accepted_note = {**note,'value_ref':ref,'quote':quote}
            if accepted_note not in accepted:
                accepted.append(accepted_note)
        except (ValueError,TypeError,KeyError,RecursionError):
            continue
    return accepted


def check_history_coverage(history,evidence,spans,extra_refs=()):
    """Shared identity or group measurements cannot omit member carton rows."""
    carton_refs=[ref for part in history.get('parts',[]) for ref in numeric_refs(part.get('cartons'))]
    dimensions = history.get('size')
    expressions = ([dimensions] if isinstance(dimensions,dict) else list(dimensions or [])) + [history.get(k) for k in ('cbm','net','gross','tare')]
    count = history.get('pallet_count') or {}
    if count.get('role') == 'single_pallet':
        expressions.append({'op':'cell', **count['identity']})
    elif count.get('role') == 'pallet_quantity':
        expressions.append(count.get('quantity'))
    expressions += [{'op':'cell',**ref} for ref in extra_refs]
    for expression in expressions:
        for anchor in numeric_refs(expression):
            anchor=evidence.canonical_ref(anchor)
            source,sheet,cell=(anchor[k] for k in ('source','sheet','cell'))
            for merge_sheet,merge_anchor,start,end,label in spans.get(source,[]):
                if (sheet,cell)!=(merge_sheet,merge_anchor):continue
                refs=[r for r in carton_refs if (r['source'],r['sheet'])==(source,sheet) and start<=int(re.search(r'\d+$',r['cell'])[0])<=end]
                columns={re.match('[A-Z]+',r['cell'])[0] for r in refs}
                covered={int(re.search(r'\d+$',r['cell'])[0]) for r in refs}
                required=set()
                for (name,address),fact in evidence.cells[source].items():
                    row=int(re.search(r'\d+$',address)[0]);column=re.match('[A-Z]+',address)[0]
                    if name==sheet and start<=row<=end and column in columns:
                        try:amount=dec(cell_text(fact))
                        except (ValueError,TypeError):continue
                        if amount>0:required.add(row)
                if required-covered:
                    raise ReferenceFailure('REFERENCE_FACT_EXTRACTION_FAILED',[{'source':source,'sheet':sheet,'row':label,'reason':'历史共享托组识别未覆盖原箱数所在行 '+','.join(map(str,sorted(required-covered)))+'；不可把其中部分产品当作完整历史托复用。'}])


def expand_source_keys(value, keys):
    if isinstance(value, list):
        return [expand_source_keys(item, keys) for item in value]
    if isinstance(value, dict):
        return {key: keys.get(item, item) if key == 'source' and isinstance(item, str)
                else expand_source_keys(item, keys) for key, item in value.items()}
    return value


def expand_source_contexts(value, cells, sources):
    """Expand local citation syntax only; all evidence checks remain in decode."""
    expanded = deepcopy(value)
    sheets = {source:{sheet for sheet,_ in cells.get(source,{})} for source in sources}
    def location(value):
        if isinstance(value,dict):
            source, sheet = value.get('source'), value.get('sheet')
            if (isinstance(source,str) and source and isinstance(sheet,str) and sheet
                    and sheet in sheets.get(source,set())):
                return {'source':source,'sheet':sheet}
        return None
    def ref(value, context):
        return {**context,'cell':value} if isinstance(value,str) and context else value
    def refs(value, context):
        if isinstance(value,dict) and isinstance(value.get('refs'),list):
            value['refs'] = [ref(item,context) for item in value['refs']]
    def expression(value, context, depth=0):
        if not isinstance(value,dict) or depth>8:
            return
        if value.get('op')=='cell':
            # Treat source/sheet as a pair; never complete a partial cross-source ref.
            if 'source' not in value and 'sheet' not in value and context:
                value.update(context)
            if 'unit_ref' in value:
                value['unit_ref'] = ref(value['unit_ref'],location(value))
        elif value.get('op') in ('add','multiply','divide') and isinstance(value.get('args'),list):
            for arg in value['args']:
                expression(arg,context,depth+1)
    for collection in ('observations','pallets'):
        for record in expanded.get(collection,[]):
            if not isinstance(record,dict):
                continue
            context = location(record.pop('source_context',None))
            refs(record,context)
            fields = ('pcs','size','cbm','net','gross') if collection=='observations' else tuple(MEASUREMENT_FIELDS)
            for key in fields:
                item = record.get(key)
                for expr in item if key=='size' and isinstance(item,list) else [item]:
                    expression(expr,context)
            refs(record.get('is_tail' if collection=='observations' else 'gross_includes_pallet'),context)
            notes = record.get('source_ambiguities')
            if isinstance(notes,list):
                for note in notes:
                    if isinstance(note,dict) and 'value_ref' in note:
                        note['value_ref'] = ref(note['value_ref'],context)
            if collection=='pallets':
                parts = record.get('parts')
                if isinstance(parts,list):
                    for part in parts:
                        if isinstance(part,dict):
                            expression(part.get('cartons'),context)
                count = record.get('pallet_count')
                if isinstance(count,dict):
                    expression(count.get('quantity'),context)
                    for key in ('identity','role_ref'):
                        if key in count:
                            count[key] = ref(count[key],context)
    return expanded


FACT_CORRECTION_FIELDS = {
    'observations': frozenset(('refs','customer','factory','factory_short_name','item','description',
        'specification','packaging','unit','factory_confirmed','pcs','net','gross','cbm','size','is_tail','source_ambiguities')),
    'pallets': frozenset(('refs','complete','parts','pallet_count','size','cbm','net','gross','tare','gross_includes_pallet','source_ambiguities')),
    'matches': frozenset(('refs','observation_ids','unresolved_observation_ids','tail_observation_id','reason') + tuple(
        field+'_relation_confirmed' for field in ('customer','factory','item','specification','packaging','unit'))),
}


def _correction_expression_shape(value, depth=0):
    """Only guard traversal shape; Evidence still decides validity and units."""
    if value is None:
        return True
    if not isinstance(value,dict) or depth>8:
        return False
    if value.get('op')=='cell':
        return all(isinstance(value.get(key),str) for key in ('source','sheet','cell'))
    args = value.get('args',[])
    return isinstance(args,list) and all(_correction_expression_shape(arg,depth+1) for arg in args)


def _correction_field_shape(key, value):
    if value is None:
        return True
    if key=='source_ambiguities':
        return isinstance(value,list) and all(_source_ambiguity_shape(note) for note in value)
    if key=='refs':
        return isinstance(value,list) and all(isinstance(ref,dict) and all(
            isinstance(ref.get(k),str) for k in ('source','sheet','cell')) for ref in value)
    if key=='parts':
        return isinstance(value,list) and bool(value) and all(isinstance(part,dict)
            and isinstance(part.get('pack'),str) and bool(part['pack'])
            and 'cartons' in part and _correction_expression_shape(part['cartons']) for part in value)
    if key in ('observation_ids','unresolved_observation_ids'):
        return isinstance(value,list) and all(isinstance(item,str) and bool(item) for item in value)
    if key=='size':
        if isinstance(value,list) and len(value)==1:
            value = value[0]
        if isinstance(value,dict):
            return value.get('op')=='cell' and 'component' not in value and _correction_expression_shape(value)
        return isinstance(value,list) and len(value)==3 and all(_correction_expression_shape(item) for item in value)
    if key in ('pcs','net','gross','cbm','tare'):
        return _correction_expression_shape(value)
    if key=='pallet_count':
        return isinstance(value,dict) and _correction_expression_shape(value.get('quantity'))
    if key in ('is_tail','gross_includes_pallet'):
        return isinstance(value,dict)
    if key in ('complete','factory_confirmed') or key.endswith('_relation_confirmed'):
        return type(value) is bool
    return isinstance(value,str)


def _review_measurements(record, evidence):
    """Read existing measurement gates without assigning any source roles."""
    verified = {}
    for key in ('pcs',*MEASUREMENT_FIELDS,'is_tail','gross_includes_pallet'):
        try:
            value = record.get(key)
            if key in ('is_tail','gross_includes_pallet'):
                value = evidence.boolean(value)
            elif key=='size':
                if isinstance(value,list) and len(value)==1:
                    value = value[0]
                if isinstance(value,dict) and value.get('op')=='cell' and 'component' not in value:
                    value = [{**value,'component':axis} for axis in range(3)]
                value = [evidence.number(axis,kind='length') for axis in value] if isinstance(value,list) and len(value)==3 else None
                if value is not None and any(axis is None or axis<=0 for axis in value):
                    value = None
            else:
                value = evidence.number(value,kind='count' if key=='pcs' else 'volume' if key=='cbm' else 'mass')
                if value is not None and value<0:
                    value = None
            verified[key] = value
        except (ValueError,TypeError,KeyError,ArithmeticError,RecursionError):
            verified[key] = None
    return verified


def _validate_withdrawals(original, fields, notes, evidence):
    """Validate citations/binding; the review model determines the source role."""
    if evidence is None or not isinstance(notes,list) or not notes:
        raise ValueError('measurement withdrawals require evidence and a nonempty list')
    before, accepted, seen = _review_measurements(original,evidence), [], set()
    for note in notes:
        if (not isinstance(note,dict) or set(note)!={'field','value_ref','quote','source_role','role_refs'}
                or not isinstance(note.get('field'),str) or note['field'] not in MEASUREMENT_FIELDS
                or not isinstance(note.get('source_role'),str) or not note['source_role'].strip()
                or not isinstance(note.get('value_ref'),dict)
                or set(note['value_ref'])!={'source','sheet','cell'}
                or not all(isinstance(v,str) and v for v in note['value_ref'].values())
                or not isinstance(note.get('quote'),str) or not note['quote'].strip()
                or not any(char.isdecimal() for char in note['quote'])
                or not _correction_field_shape('refs',note.get('role_refs'))):
            raise ValueError('invalid measurement withdrawal evidence')
        field = note['field']
        if field in seen or field not in fields or fields[field] is not None or before[field] is None:
            raise ValueError('withdrawal requires one explicit null for a numerically verified measurement')
        seen.add(field)
        expression = original[field]
        ref = evidence.refs([note['value_ref']])[0]
        own = [evidence.canonical_ref(r) for r in measurement_refs(expression,physical_values=True)]
        if ref not in own or note['quote']!=str(cell_text(evidence.cell(ref))):
            raise ValueError('withdrawal requires the original field value and its complete quote')
        role_refs = evidence.refs(note['role_refs'])
        if not any(r!=ref for r in role_refs):
            raise ValueError('withdrawal requires separate source role evidence')
        refs = evidence.refs(original.get('refs',[]) + measurement_refs(expression) + role_refs)
        accepted.append({**deepcopy(note),'value_ref':ref,'role_refs':role_refs,
                         'expression':deepcopy(expression),'refs':refs})
    return accepted


def _guard_measurement_correction(original, candidate, evidence, withdrawals=()):
    before = _review_measurements(original,evidence)
    after = _review_measurements(candidate,evidence)
    withdrawn = {note['field'] for note in withdrawals}
    for note in (*_withdrawals(original),*withdrawals):
        field = note['field']
        expr = candidate.get(field)
        refs = [evidence.canonical_ref(ref) for item in (expr if isinstance(expr,list) else [expr])
                for ref in numeric_refs(item)]
        if note['value_ref'] in refs:
            raise ValueError('cannot reuse a withdrawn source value for that field: '+field)
        old = note['expression']
        old_refs = [evidence.canonical_ref(ref) for item in (old if isinstance(old,list) else [old])
                    for ref in numeric_refs(item)]
        if any(_source_ambiguity_shape(item) and item['field']==field
               and evidence.canonical_ref(item['value_ref']) in old_refs
               for item in candidate.get('source_ambiguities') or []):
            raise ValueError('known inapplicable source role is not an unresolved measurement: '+field)
    # Keep already validated unresolved notes when a patch adds another note.
    retained = [note for note in source_ambiguities(original,before,evidence)
                if after.get(note['field']) is None]
    if retained:
        candidate['source_ambiguities'] = deepcopy(candidate.get('source_ambiguities') or [])
        candidate['refs'] = deepcopy(candidate.get('refs') or [])
        for note in retained:
            if note not in candidate['source_ambiguities']:
                candidate['source_ambiguities'].append(note)
            if candidate.get(note['field']) is None and note['value_ref'] not in candidate['refs']:
                candidate['refs'].append(note['value_ref'])
    for key, value in before.items():
        if value is not None and after[key] is None and key not in withdrawn:
            raise ValueError('cannot clear a verified measurement: '+key)
    cleared = [key for key in MEASUREMENT_FIELDS
               if original.get(key) is not None and before[key] is None and candidate.get(key) is None]
    if cleared:
        # A new refs list alone must not rebind an old rejected field to another value.
        bound = source_ambiguities({**original,'source_ambiguities':candidate.get('source_ambiguities')},before,evidence)
        accepted = source_ambiguities(candidate,after,evidence)
        for key in cleared:
            if not any(note['field']==key and note in bound for note in accepted):
                raise ValueError('cleared rejected measurement requires its validated source_ambiguities: '+key)
            # Keep the rejected expression as a local provenance/coverage carrier.
            # Its decoded value stays unknown; no unit or numeric fact is invented.
            # This also retains shared count leaves across later patches to parts.
            candidate[key] = deepcopy(original[key])
    if retained:
        accepted = source_ambiguities(candidate,after,evidence)
        if any(note not in accepted for note in retained):
            raise ValueError('cannot discard a validated unresolved source_ambiguity')


def apply_fact_corrections(value, response, *, source_keys=None, unavailable=(), evidence=None):
    """Atomically set fields on existing unique records; keep all other facts."""
    merged, rejected = deepcopy(value), []
    if not isinstance(response,dict) or set(response)!={'corrections'} or not isinstance(response['corrections'],list):
        return merged, [{'reason':'invalid corrections envelope'}]
    # Remember source member links before and throughout this one response.
    # Removing the observation that carried a shared value cannot erase its group.
    history_members = [set() for _ in merged.get('pallets',[])]
    def remember_members(position, record):
        parts = record.get('parts') if isinstance(record,dict) else None
        if isinstance(parts,list):
            history_members[position].update(part['pack'] for part in parts
                if isinstance(part,dict) and isinstance(part.get('pack'),str))
    for position, history in enumerate(merged.get('pallets',[])):
        remember_members(position,history)
    for index, change in enumerate(response['corrections']):
        try:
            if not isinstance(change,dict) or not isinstance(change.get('collection'),str):
                raise ValueError('invalid correction locator')
            collection = change['collection']
            if collection not in FACT_CORRECTION_FIELDS:
                raise ValueError('unknown collection')
            identity = 'line_id' if collection=='matches' else 'id'
            locator = {'collection',identity,'set'}
            if set(change) not in (locator,locator|{'withdrawals'}) or not isinstance(change.get(identity),str) or not change[identity]:
                raise ValueError('invalid correction locator')
            records = [(position,record) for position,record in enumerate(merged.get(collection,[])) if isinstance(record,dict)
                       and record.get(identity)==change[identity]]
            if len(records)!=1:
                raise ValueError('unknown or ambiguous record identity')
            position, original = records[0]
            fields = change['set']
            if not isinstance(fields,dict) or not fields or not set(fields)<=FACT_CORRECTION_FIELDS[collection]:
                raise ValueError('invalid or immutable correction field')
            if not all(_correction_field_shape(key,item) for key,item in fields.items()):
                raise ValueError('invalid correction field shape')
            candidate = {**original, **expand_source_keys(fields,source_keys or {})}
            # A corrected ref/complete flag can expose previously unused containers.
            if collection=='matches':
                if not all(_correction_field_shape(key,candidate.get(key)) for key in ('observation_ids','unresolved_observation_ids','tail_observation_id')):
                    raise ValueError('invalid match member shape')
            if collection=='pallets':
                if candidate.get('parts') is None:
                    candidate['complete'] = False
                if candidate.get('complete') is True:
                    parts = candidate['parts']
                    if not isinstance(parts,list) or not parts or any(not isinstance(part,dict)
                            or not isinstance(part.get('pack'),str) for part in parts):
                        raise ValueError('invalid history member shape')
                    expressions = [part.get('cartons') for part in parts] + [candidate.get(key) for key in ('cbm','net','gross','tare')]
                    if isinstance(candidate.get('size'),list):
                        expressions += candidate['size']
                    if isinstance(candidate.get('pallet_count'),dict):
                        expressions.append(candidate['pallet_count'].get('quantity'))
                    if any(isinstance(expr,dict) and not _correction_expression_shape(expr) for expr in expressions):
                        raise ValueError('invalid history expression shape')
            withdrawals = []
            if 'withdrawals' in change:
                if collection not in ('observations','pallets'):
                    raise ValueError('withdrawals only apply to measurements')
                withdrawals = _validate_withdrawals(original,fields,
                    expand_source_keys(change['withdrawals'],source_keys or {}),evidence)
            if evidence is not None and collection in ('observations','pallets'):
                _guard_measurement_correction(original,candidate,evidence,withdrawals)
            if isinstance(original,_ReviewedRecord) or withdrawals:
                candidate = _ReviewedRecord(candidate)
                candidate.withdrawals = deepcopy((*_withdrawals(original),*withdrawals))
                candidate.coverage_refs = deepcopy(original.coverage_refs) if isinstance(original,_ReviewedRecord) else ()
            # Replace only after every guard succeeds; later patches keep local provenance.
            merged[collection][position] = candidate
            if collection=='pallets':
                remember_members(position,candidate)
        except (ValueError,TypeError,RecursionError) as error:
            rejected.append({'index':index,'reason':str(error)[:1000]})
    withdrawn = {record.get('id'):_withdrawn_refs(record,coverage=True)
                 for record in merged.get('observations',[]) if isinstance(record,_ReviewedRecord)}
    for position, history in enumerate(merged.get('pallets',[])):
        refs = [ref for pid in sorted(history_members[position]) for ref in withdrawn.get(pid,())]
        if refs:
            history = history if isinstance(history,_ReviewedRecord) else _ReviewedRecord(history)
            retained = list(history.coverage_refs)
            for ref in refs:
                if ref not in retained:
                    retained.append(deepcopy(ref))
            history.coverage_refs = tuple(retained)
            merged['pallets'][position] = history
    # Preserve disabled groups even if a correction changes their refs as well.
    if unavailable:
        for original, history in zip(value.get('pallets',[]),merged.get('pallets',[])):
            if not isinstance(history,dict):
                continue
            for record in (original,history):
                refs = record.get('refs') if isinstance(record,dict) else None
                if isinstance(refs,list) and any(isinstance(ref,dict) and ref.get('source') in unavailable for ref in refs):
                    history['complete'] = False
                    break
    return merged, rejected


def missing_history_measurements(value, result):
    """Only useful empty weight facts of accepted, PI-related complete units."""
    raw = [record for record in value.get('pallets',[]) if isinstance(record,dict)
           and isinstance(record.get('id'),str) and record['id']]
    counts = Counter(record['id'] for record in raw)
    originals = {record['id']:record for record in raw if counts[record['id']]==1}
    used = {pid for target in result['targets'] for pid in target['observation_ids']}
    packs = {record['id']:record for record in result['observations']}
    missing = []
    for history in result['historical_pallets']:
        original = originals.get(history.get('id'))
        members = [part['pack'] for part in history['parts']]
        if original is None or not members or any(pid not in used for pid in members):
            continue
        gross = history['gross']
        if gross is not None and history['gross_includes_pallet'] is True:
            continue
        if gross is None and not all(packs[pid].get('gross') is not None for pid in members):
            continue
        fields = []
        if original.get('tare') is None and history['tare'] is None:
            fields.append('tare')
        if gross is not None and original.get('gross_includes_pallet') is None:
            fields.append('gross_includes_pallet')
        if fields:
            missing.append({'collection':'pallets','id':history['id'],'fields':fields})
    return missing


def fact_review_context(value):
    """Losslessly separate existing relation claims from measurement expressions.

    This is request organization, not evidence or a candidate search. Keep every
    raw observation, including unselected ones and duplicate IDs, for the model.
    """
    remaining = deepcopy(value)
    relations = {'matches':remaining.pop('matches',[]),'observations':[]}
    fields = ('customer','factory','factory_short_name','factory_confirmed','item',
              'description','specification','packaging','unit','refs')
    for record in remaining.get('observations',[]):
        if isinstance(record,dict):
            identity = {'id':record['id']} if 'id' in record else {}
            relations['observations'].append({**identity, **{
                key:record.pop(key) for key in fields if key in record}})
    return relations, remaining


def relation_field_pairs(value, invoice):
    """Align only existing ID links; literal differences never decide relations."""
    fields = {'customer':'_customer_code','factory':'factory_code','item':'item_no',
              'description_group':'description_group','description':'description',
              'specification':'specification','packaging':'packaging_method','unit':'quantity_unit'}
    def indexed(records, key):
        result = {}
        for index, record in enumerate(records):
            if isinstance(record,dict) and isinstance(record.get(key),str) and record[key]:
                result.setdefault(record[key],[]).append((index,record))
        return result
    lines = indexed(invoice.get('lines',[]),'line_id')
    observations = indexed(value.get('observations',[]),'id')
    result = []
    for index, match in enumerate(value.get('matches',[])):
        if not isinstance(match,dict):
            continue
        line_id = match.get('line_id')
        current = lines.get(line_id,[]) if isinstance(line_id,str) else []
        linked = {}
        for key in ('observation_ids','tail_observation_id','unresolved_observation_ids'):
            members = [match.get(key)] if key=='tail_observation_id' else match.get(key)
            for pid in members if isinstance(members,list) else []:
                if isinstance(pid,str) and pid:
                    roles = linked.setdefault(pid,[])
                    if key not in roles:
                        roles.append(key)
        view = {'match_index':index,'line_id':line_id,'current_line_indices':[i for i,_ in current],
                'previous_claims':{key:deepcopy(match[key]) for key in FACT_CORRECTION_FIELDS['matches']
                                   if key.endswith('_relation_confirmed') and key in match},
                'candidates':[]}
        for pid, roles in linked.items():
            historical = observations.get(pid,[])
            pairs = []
            for li, line in current:
                left = {field:line.get(key,invoice.get('customer_code') if field=='customer' else None)
                        for field,key in fields.items()}
                for oi, observation in historical:
                    pairs.append({'line_index':li,'observation_index':oi,'differences':{
                        field:{'current':deepcopy(left[field]),'historical':deepcopy(observation.get(field))}
                        for field in fields if left[field]!=observation.get(field)}})
            view['candidates'].append({'observation_id':pid,'referenced_by':roles,
                'observation_indices':[i for i,_ in historical],'field_pairs':pairs})
        result.append(view)
    return result


def extract(package, service, materials, raw_invoice, *, master_rows=None, timeout=600, deadline=None, visual_service=None,
            packing_scope='same_customer'):
    """One selected-source fact pass shared by every deterministic candidate."""
    pi_names = set(package._shipping_source_names)
    sources = [m.source_name for m in materials if m.source_name not in pi_names]
    prompt = Path(__file__).with_name('reference_prompt.txt').read_text(encoding='utf-8')
    if packing_scope == 'same_factory':
        prompt += ('\n本次跨客户，只按同工厂。先按工厂和产品本身判断，不把包装变体当作产品差异。'
                   '未写客户或属于本批客户的资料仍按默认范围处理，不因没印工厂就排除；只有明确属于其他客户的资料才必须写明工厂并确认同厂。'
                   '同厂且产品完整规格（含料厚、产品尺寸、表面处理等）、包装方式、装量及单位确认一致，就采用。'
                   '客户不同、客户货号不同、外箱尺寸或重量不同，均不是排除理由；外箱不同正是要分别保留的包装变体。'
                   '保留实际客户，异货号同品确认 item_relation_confirmed，所有适用观察分别列入 observation_ids，不跨来源提前合并。'
                   '工厂不同或产品规格有任何一项相反，即使同名或同货号也不采用。')
    prompt += '\nPACKAGING_SOURCES ' + json.dumps(sources, ensure_ascii=False)
    prompt += '\nCURRENT_PI_LINES ' + json.dumps(raw_invoice, ensure_ascii=False, default=str)
    source_keys = {'@'+str(i):m.source_name for i,m in enumerate(materials,1)}
    prompt += '\nSOURCE_KEYS ' + json.dumps(source_keys,ensure_ascii=False)
    prompt += '\nsource_context、CELLREF和EXPR的source优先使用SOURCE_KEYS中的短键，程序会恢复完整文件名再核验。同记录重复来源定位优先使用source_context短写。只返回紧凑JSON，不重复说明或无用字段；同一箱观察复用ID，net/gross没有整组直接值时可留null，由程序据成员箱数汇总，不重复展开每箱重量公式。每个完整历史托及其成员仍须保留，不能为节省篇幅遗漏或按比例平均。'
    if master_rows is not None:
        prompt += '\nMASTER_ACTIVE_ROWS ' + json.dumps(master_rows, ensure_ascii=False, default=str)
    events = []
    value, _ = generate(service, prompt, materials, deadline or time.monotonic()+timeout,
                        stage='estimated-pl-facts', evidence=events, effort='low', repair_effort='low',
                        attempt_timeout_seconds=300.0)
    value = expand_source_keys(value, source_keys)
    value = expand_source_contexts(value, package._source_cells, sources)
    # Optional bounded visual completion is part of this single fact stage,
    # before any candidate exists. Never render or request unselected sources.
    visual_materials, unavailable = materials, []
    visual_requests = value.get('visual_requests', [])
    if isinstance(visual_requests, list) and visual_requests:
        requested = {r.get('source'):r for r in visual_requests if isinstance(r,dict) and r.get('source') in sources}
        completed, unavailable = [], []
        for material in materials:
            request_item = requested.get(material.source_name)
            if request_item is None:
                completed.append(material)
                continue
            try:
                if visual_service is None:
                    raise ValueError('visual service unavailable')
                sheets = request_item.get('worksheets')
                if not isinstance(sheets,list) or any(not isinstance(v,str) for v in sheets):
                    sheets = None
                images = visual_service(material.source_name,tuple(sheets) if sheets else None)
                completed.append(replace(material,images=tuple(images)))
                events.append({'stage':'estimated-pl-visual','source':material.source_name,'images':len(images)})
            except Exception as error:
                unavailable.append(material.source_name)
                completed.append(material)
                events.append({'stage':'estimated-pl-visual','source':material.source_name,'unavailable':type(error).__name__})
        visual_materials = tuple(completed)
        if requested and len(unavailable)<len(requested):
            previous_dates = value.get('source_dates') or []
            value,_ = generate(service,prompt+'\n已提供请求的选定原件图片，请完成同一事实识别，返回同一完整JSON，不生成方案。',
                               tuple(completed),deadline or time.monotonic()+timeout,
                               stage='estimated-pl-facts-visual',evidence=events,effort='low',repair_effort='low',
                               attempt_timeout_seconds=300.0)
            value = expand_source_keys(value, source_keys)
            value = expand_source_contexts(value, package._source_cells, sources)
            value['source_dates'] = [*previous_dates, *(value.get('source_dates') or [])]
        for source in unavailable:
            value.setdefault('issues',[]).append({'type':'visual_unavailable','reason':'请求的原件视觉未能取得；受影响历史组合不引用，已知产品和箱信息继续。','source':source})
            for h in value.get('pallets',[]):
                if (isinstance(h,dict) and isinstance(h.get('refs'),list)
                        and any(isinstance(r,dict) and r.get('source')==source for r in h['refs'])):
                    h['complete']=False
    active = {name: {(r['sheet'],r['row']) for r in records} for name,records in (master_rows or {}).items()}
    from .actual_review import merged_spans
    spans = {m.source_name:list(merged_spans(m)) for m in materials if m.source_name in sources}
    def decoded(raw):
        raw = deepcopy(raw)
        if master_rows is not None:
            from .master import bind_contract
            raw = bind_contract(raw, master_rows)
        return decode(raw, raw_invoice, package._source_cells, sources, active, spans=spans, packing_scope=packing_scope)
    result = decoded(value)
    feedback = [item for item in result['issues'] if item.get('requires_fact_review')]
    missing = missing_history_measurements(value,result) if master_rows is None else []
    if feedback or missing:
        # Rejected claims and useful empty history facts share the one correction.
        # Unresolved values after this pass never trigger another model call.
        short = {name:key for key,name in source_keys.items()}
        review_prompt = prompt + '\nFACT_CONTRACT_REVIEW：本次仅返回字段更正，替代前文的完整事实JSON输出要求；不改变PI事实、不设计方案。先按前文本票关系合同核对全部已有matches（已选、空关联及未决），再处理计量来源角色和MISSING_MEASUREMENTS；两项共用本次唯一更正，不另起调用。'
        review_prompt += '\nRELATION_REVIEW_CONTEXT是既有matches及全部原观察的身份/完整描述/引用；PREVIOUS_FACTS保留其余字段和计量，两部分以同一原id对应。它们是上次声明的无损分组，不是原件新增证据或正确结论。CURRENT_PI_LINES及完整选定材料仍是关系核对依据；原观察未复述的订单分段、原数量、公共描述和工厂上下文须回查原表。REJECTED_CLAIMS中的conflicts只表示程序逐字差异，不表示已判定真实身份/规格冲突。更正观察refs时须保留同id关系区已有的身份/公共上下文引用，并合入本次所需计量引用，不能只回其中一部分。'
        review_prompt += '\nLINKED_RELATION_FIELDS仅按已有line_id和观察ID对齐已选、尾箱及未决候选，显示前次提取字段的逐字差异（含单侧空缺和完整描述）及原previous_claims；数组位置只用于区分重复ID，不可用来更正定位。它不搜索或推荐候选，不提供新证据或预设结论。即使已经声称true、未进入REJECTED_CLAIMS的已选候选，也须逐项回查原件和公共上下文；缺值、未复述细节或有文字差异都不自动表示冲突，未列差异也不证明适用。'
        review_prompt += '\n对每个已有PI行和候选分别复核：所选observation_ids、双侧refs及reason是否支持完整商品、生产厂角色和适用变体/范围；也回查空关联及unresolved_observation_ids，不能因先前选择或布尔值而锁定结论。可用本票联合证据确认跨语言/详略兼容关系，无须另有厂名别名证书；同号、同订单、同数量或唯一候选本身仍不能确认同厂。不能将未重复配件说成相反，也不能将PI独有的关键属性移植到历史泛称。真正未决保留具体连接缺口，不把全部差异一概拒绝或全部确认。'
        review_prompt += '\n同货号、同订单、同数量可能共同定位同一原记录，不能按三项机械相加成为生产厂、完整规格及包装的独立证明。须说明来源怎样连接本条商品及双方生产厂角色：有据的名称语义、公共工厂归属及可区分规格变体可以联合支持；只有泛称、关键属性仅在PI一侧且双方明示厂名仍无可支持连接时，保留未决，不移植PI属性来确认。'
        review_prompt += '\n有据时更正为正确既有观察ID，并同步双侧完整refs、简短reason及相关关系位；refs包括决定判断的商品、工厂原文、公共上下文及所用范围依据。实际未决的既有ID放unresolved_observation_ids，并从已选标准/尾箱ID中移出；确认后从未决列表移出。先逐候选判断，再汇总本行关系位，不能把一个观察的true套给未闭合的另一个。未决不会通过清空factory或factory_confirmed绕过；不建立全局映射。'
        review_prompt += '\n唯一输出结构为{"corrections":[]}，每项用collection及唯一已有id定位observations/pallets，用collection及唯一已有line_id定位matches，并以set给出需更正的顶层字段；withdrawals仍按既有协议置于set同级。未提及的记录和字段全部保留；不新增、删除记录，不改id/line_id，不重发完整数组。'
        review_prompt += '\n关系核对之后还须检查本次所用CBM（包括数值/单位已通过者）的单箱、原商品小计或完整托组范围、原数量及单位依据；数值能算不表示字段角色正确。仅真实单箱或同产品原行小计可按同记录原箱数换算，托外廓乘原托数的总材积及混组材积不能除箱数。真实适用的尺寸/直接材积矛盾仍保留，不以凑平为目标。核对MISSING_MEASUREMENTS列出的历史单元空缺：空缺不代表原件必有值，须核对表头、独立包装物行、原数量/单件自重及合计公式；明确适用于该完整单元才补EXPR或BOOLFACT，未提供或范围/口径未确认仍为空，不从差额推值、不均摊、不猜含托口径。'
        review_prompt += '\n被拒绝计量若可确认真实单位和范围，修正EXPR及真实unit_ref；仍无法确认就保留原EXPR、不提交该字段更正，程序已从经核验的物理叶引用展示完整原文及失败原因，明确仅为未通过的来源声明，不把它当数值事实。无需逐条重发未知说明或为补说明设null，更不得为数值/单位未通过者提交withdrawals。若主动设null，仍须在同一set保留source_ambiguities及包含原值坐标的完整refs。quote取输入的完整值文本：NUMBER原数值、FORMULA的CACHED_NUMBER完整缓存数值、STRING完整字符串；所有精度原样保留，不用formula公式串替代、不缩写长小数或四舍五入。kind按真实未决单位或范围填写，仍须通过既有原文/数值/字段关联/完整成员核验；不能借别条观察或普通issues.reason补说明。数值有效但原角色明确不适用时，才按前文withdrawals协议在set同级提交凭证并将该字段设null，不能伪造unit/scope未知；旧表达式和原引用由程序保留，原托量仍留在适用完整托组或来源追溯，不均摊为箱值。除此之外不得清空已有有效计量/口径，不为补注释改变matches或选用另一观察；补得托自重也不必强制确认毛重口径。'
        review_prompt += '\nset中EXPR、CELLREF、布尔证据使用完整标准结构，每个引用显式写source/sheet/cell，source仍可用SOURCE_KEYS短键；本次更正禁止source_context及坐标字符串短写，不继承旧记录上下文，合并后仍核验来源。parts若更正必须一次给出该托全部成员，接受原coverage核验，不能仅回变动成员或空数组；parts=null表示该托成员无法确认。无需更正或无法修复时返回{"corrections":[]}，程序不再复核。'
        review_prompt += '\nCORRECTION_FIELDS ' + json.dumps({key:sorted(fields) for key,fields in FACT_CORRECTION_FIELDS.items()},ensure_ascii=False)
        review_prompt += '\nLINKED_RELATION_FIELDS ' + json.dumps(expand_source_keys(relation_field_pairs(value,raw_invoice),short),ensure_ascii=False,separators=(',',':'),default=str)
        review_prompt += '\nREJECTED_CLAIMS ' + json.dumps(expand_source_keys(feedback,short),ensure_ascii=False)
        review_prompt += '\nMISSING_MEASUREMENTS ' + json.dumps(missing,ensure_ascii=False,separators=(',',':'))
        relations, remaining = fact_review_context(value)
        review_prompt += '\nRELATION_REVIEW_CONTEXT ' + json.dumps(expand_source_keys(relations,short),ensure_ascii=False,separators=(',',':'))
        review_prompt += '\nPREVIOUS_FACTS ' + json.dumps(expand_source_keys(remaining,short),ensure_ascii=False,separators=(',',':'))
        now = time.monotonic()
        review_deadline = min(deadline if deadline is not None else now + timeout, now + 300)
        corrections,_ = generate(service,review_prompt,visual_materials,review_deadline,
                           stage='estimated-pl-fact-contract-review',evidence=events,effort='low',
                           thinking_policy='omit',attempt_timeout_seconds=300.0,corrections=True)
        value, rejected = apply_fact_corrections(value,corrections,source_keys=source_keys,unavailable=unavailable,
            evidence=Evidence(package._source_cells,sources,active,spans=spans))
        if rejected:
            events[-1]['rejected_corrections'] = rejected
        result = decoded(value)
    result['extraction_events'] = events
    return result


def decode(value, invoice, cells, sources, active_rows=None, blocked_cells=None, spans=None, packing_scope='same_customer'):
    """Bad or missing local facts degrade only their affected records/fields."""
    evidence = Evidence(cells, sources, active_rows, blocked_cells, spans)
    dates = {}
    for item in value.get('source_dates') or []:
        if not isinstance(item, dict):
            continue
        try:
            original = cell_text(evidence.cell({'source':item['source'], 'sheet':item['sheet'], 'cell':item['ref']}))
            if day := verified_day(item.get('date'), original):
                dates[item['source'], item['sheet']] = day
        except (ValueError, KeyError, TypeError):
            continue

    def bind_source(record, result, customer):
        locations = {(r['source'], r['sheet']) for r in result['refs']}
        origins = []
        for source, sheet in sorted(locations):
            day = record.get('updated_on', '') if source in evidence.active_rows else dates.get((source, sheet), '')
            origins.append(dict(source=source, sheet=sheet, customer=customer, date=day))
        result['origins'] = origins
        result['updated_on'] = origins[0]['date'] if len(origins) == 1 else ''

    packs, pallets, issues = [], [], []
    ambiguity_refs = {}
    failed_measurements = {}
    def issue(reason, record, *, review=False):
        issues.append({'reason':reason,'record_id':record.get('id'),
                       'line_id':record.get('line_id'),'refs':deepcopy(record.get('refs',[])),
                       'requires_fact_review':review})
    def numeric_issue(record, key, error):
        reason = key+'未能核验，留空：'+str(error)
        refs, originals = [], []
        if key in MEASUREMENT_FIELDS:
            failed_measurements.setdefault(id(record),set()).add(key)
            for ref in measurement_refs(record.get(key),physical_values=True):
                try:
                    ref = evidence.refs([ref])[0]
                    if ref in refs:
                        continue
                    quote = str(cell_text(evidence.cell(ref)))
                    refs.append(ref)
                    originals.append(ref['source']+' / '+ref['sheet']+'!'+ref['cell']+' '+json.dumps(quote,ensure_ascii=False))
                except (ValueError,TypeError,KeyError,RecursionError):
                    continue
        if originals:
            reason += ('；该未通过表达式引用的来源原文：'+'；'.join(originals)
                       +'。这是未通过校验的来源声明，未作为确定物理量采用，不据此补单位、补值或补造合计。')
        issue(reason,record,review=True)
        issues[-1]['field'] = key
        issues[-1]['value_refs'] = deepcopy(refs)
        if originals:
            issues[-1].update(type='rejected_measurement',field=key)
        else:
            issues[-1]['type'] = 'unverified_measurement'
        for ref in refs:
            if ref not in issues[-1]['refs']:
                issues[-1]['refs'].append(ref)
    def rejected_measurement_refs(record):
        refs = []
        for key in MEASUREMENT_FIELDS:
            if key not in failed_measurements.get(id(record),()):
                continue
            # Coverage needs every original numeric leaf, including count factors.
            # Unit labels are not shared physical quantities or member boundaries.
            for ref in measurement_refs(record.get(key),include_units=False):
                try:
                    ref = evidence.refs([ref])[0]
                    if ref not in refs:
                        refs.append(ref)
                except (ValueError,TypeError,KeyError,RecursionError):
                    continue
        return refs
    def numeric(record, key, kind='count'):
        try:
            number = evidence.number(record.get(key), kind=kind)
            if number is not None and number < 0:
                raise ValueError('negative physical quantity')
            return number
        except (ValueError, TypeError, KeyError, ArithmeticError) as error:
            numeric_issue(record,key,error)
            return None
    def boolean(record, key):
        try:
            return evidence.boolean(record.get(key))
        except (ValueError, TypeError, KeyError) as error:
            issue(key+'未能核验，留空：'+str(error), record, review=True)
            issues[-1].update(type='unverified_boolean', field=key)
            return None
    def size(record):
        values = record.get('size')
        if isinstance(values,list) and len(values)==1:
            values = values[0]
        if isinstance(values,dict) and values.get('op')=='cell' and 'component' not in values:
            # One original three-axis cell travels once; existing axis/unit checks remain.
            values = [{**values,'component':axis} for axis in range(3)]
        if not isinstance(values, list) or len(values) != 3:
            return None
        try:
            result = [evidence.number(v,kind='length') for v in values]
            if any(v is not None and v < 0 for v in result):
                raise ValueError('negative physical quantity')
        except (ValueError,TypeError,KeyError,ArithmeticError) as error:
            numeric_issue(record,'size',error)
            return None
        return result if all(v is not None and v > 0 for v in result) else None
    def retain_measurement_refs(record, result):
        refs = [ref for key in ('pcs',*MEASUREMENT_FIELDS) if result.get(key) is not None
                for ref in measurement_refs(record.get(key))]
        result['refs'] = evidence.refs(result['refs'] + refs + _withdrawn_refs(record))
    def report_withdrawals(record):
        for note in _withdrawals(record):
            field = note['field']
            issues.append({'type':'measurement_role_correction','record_id':record.get('id'),
                           'field':field,'source_role':note['source_role'],'quote':note['quote'],
                           'withdrawn_expression':deepcopy(note['expression']),
                           'reason':(MEASUREMENT_FIELDS[field]+'原值 '+json.dumps(note['quote'],ensure_ascii=False)
                                     +' 经本次字段更正确认为“'+note['source_role']
                                     +'”，不适用于此字段；已撤回此取值，原表达式及引用保留追溯和完整成员核验。'),
                           'refs':evidence.refs(note['refs']),'requires_fact_review':False})
    def correct_size_unit(record, result, count=1):
        fixed = centimetres_written_as_mm(record.get('size'),result['size'],result['cbm'],count)
        if fixed is None:
            return
        volume = fixed[0]*fixed[1]*fixed[2]*count/Decimal(1000000)
        issues.append({'type':'size_unit_corrected','record_id':record.get('id'),'field':'size',
                       'reason':(f"原件尺寸单位写的是毫米，按毫米算材积只有 {volume/1000:f} m³，原件材积是 {result['cbm']:f} m³，"
                                 '正好差1000倍；尺寸已按厘米采用，材积与原件一致。'),
                       'original_cbm':result['cbm'],'size_cm':fixed,'refs':evidence.refs(result['refs']),
                       'requires_fact_review':False})
        # 材积取按厘米尺寸算出的值：与原件相同，只可能差原件的四舍五入，并与成品公式一致
        result['size'], result['cbm'] = fixed, volume
    def report_ambiguities(record, result, notes):
        for note in notes:
            field = note['field']
            reason = (MEASUREMENT_FIELDS[field]+'来源原文 '+json.dumps(note['quote'],ensure_ascii=False)
                      +' 的'+('单位' if note['kind']=='unit' else '计量范围')
                      +'未确认；此原文未作为确定物理量采用，不据此补值或补造合计。')
            if field in ('cbm','size'):
                reason += ('该记录材积采用已核验尺寸计算。' if result.get('size') is not None else
                           '该记录材积采用已核验直接值。' if result.get('cbm') is not None else
                           '该记录材积仍未知，受影响完整合计留空。')
            issues.append({'type':'source_ambiguity','record_id':record.get('id'),'field':field,
                           'reason':reason,'refs':evidence.refs(result['refs']+[note['value_ref']]),
                           'value_refs':[deepcopy(note['value_ref'])],
                           'requires_fact_review':False})
    counts = Counter(record.get('id') for record in value.get('observations', [])
                     if isinstance(record,dict) and isinstance(record.get('id'),str))
    for record in value.get('observations', []):
        if not isinstance(record, dict):
            continue
        try:
            report_withdrawals(record)
            if not isinstance(record.get('id'), str) or not record['id'] or counts[record['id']] != 1:
                raise ValueError('包装观察ID缺失或重复')
            refs = evidence.refs(record.get('refs'))
            result = {k:record.get(k) for k in ('id','customer','factory','factory_short_name','item','description','specification','packaging','unit')}
            result['refs'] = refs
            source_text = ' '.join(str(cell_text(evidence.cell(r))) for r in refs).casefold()
            # Validate cited identity literals, without inferring roles by location,
            # model prefix or filenames. Unknown factory still permits carton use.
            for field in ('customer','factory','item','factory_short_name'):
                literal = result.get(field)
                if literal is not None and (not isinstance(literal,str) or literal.strip().casefold() not in source_text):
                    issue(field+'缺少已引用原文依据，保留未知。', record, review=True)
                    issues[-1].update(type='unverified_identity', field=field)
                    result[field] = None
            if record.get('factory_confirmed') is not True:
                result['factory'] = None
                result['factory_short_name'] = None
            result.update(pcs=numeric(record,'pcs'), net=numeric(record,'net','mass'), gross=numeric(record,'gross','mass'),
                          cbm=numeric(record,'cbm','volume'), size=size(record), is_tail=boolean(record,'is_tail'))
            retain_measurement_refs(record,result)
            correct_size_unit(record,result)
            notes = source_ambiguities(record,result,evidence)
            ambiguity_refs[record['id']] = ([note['value_ref'] for note in notes]
                + _withdrawn_refs(record,coverage=True) + rejected_measurement_refs(record))
            report_ambiguities(record,result,notes)
            bind_source(record, result, result['customer'])
            packs.append(result)
        except (ValueError, KeyError, TypeError) as error:
            issue('包装观察未采用：'+str(error), record, review=True)
            issues[-1]['type'] = 'rejected_observation'
    by_id = {p['id']:p for p in packs}
    for history in value.get('pallets', []):
        if not isinstance(history, dict):
            continue
        try:
            report_withdrawals(history)
            if history.get('complete') is not True:
                raise ValueError('完整历史成员关系未确认')
            refs = evidence.refs(history.get('refs'))
            count, count_refs = evidence.pallet_count(history.get('pallet_count'))
            refs = evidence.refs(refs + count_refs)
            parts = []
            for part in history.get('parts', []):
                if part.get('pack') not in by_id:
                    raise ValueError('存在未知或未采用的历史成员')
                cartons = numeric(part,'cartons')
                integer(cartons, positive=True)
                refs = evidence.refs(refs + measurement_refs(part.get('cartons')))
                parts.append({'pack':part['pack'],'cartons':cartons})
            result = {'id':history.get('id'), 'complete':True, 'parts':parts, 'refs':refs,
                            'pallet_count_fact':deepcopy(history['pallet_count']),
                            'pallet_count':count, 'size':size(history), 'cbm':numeric(history,'cbm','volume'),
                            'net':numeric(history,'net','mass'), 'gross':numeric(history,'gross','mass'),
                            'tare':numeric(history,'tare','mass'),
                            'gross_includes_pallet':boolean(history,'gross_includes_pallet')}
            retain_measurement_refs(history,result)
            if result['gross_includes_pallet'] is not None:
                result['refs'] = evidence.refs(result['refs']+history['gross_includes_pallet']['refs'])
            notes = source_ambiguities(history,result,evidence)
            extra_refs = _withdrawn_refs(history,coverage=True) + [note['value_ref'] for note in notes] + [ref for part in parts
                         for ref in ambiguity_refs.get(part['pack'],[])]
            correct_size_unit(history,result,count)
            check_history_coverage(history,evidence,spans or {},extra_refs)
            result['refs'] = evidence.refs(result['refs'] + extra_refs)
            report_ambiguities(history,result,notes)
            customers = dict.fromkeys(by_id[p['pack']]['customer'] for p in parts if by_id[p['pack']]['customer'])
            bind_source(history, result, '、'.join(customers))
            pallets.append(result)
        except ReferenceFailure as error:
            for detail in error.issues:
                issue('此历史托组未引用：'+detail['reason'], history, review=True)
                issues[-1]['type'] = 'rejected_pallet'
        except (ValueError, KeyError, TypeError, ArithmeticError) as error:
            issue('此历史托组未引用：'+str(error), history, review=history.get('complete') is True)
            issues[-1]['type'] = 'rejected_pallet'
    matches = {}
    for match in value.get('matches', []):
        if not isinstance(match,dict):
            continue
        try:
            if match.get('line_id') in matches:
                matches[match['line_id']] = {}
                raise ValueError('同一PI行有重复关联')
            evidence.refs(match.get('refs'),packing=False)
            matches[match['line_id']] = match
        except (ValueError,KeyError,TypeError) as error:
            issue('本行包装关联未确定：'+str(error),match,review=True)
            issues[-1]['type'] = 'rejected_match'
    targets = []
    for line in invoice.get('lines', []):
        target = {'line_id':line.get('line_id'),'quantity':line.get('quantity'),
                  'pi_no':line.get('pi_no'),'po_no':line.get('customer_po_no') or line.get('po_no'),
                  'source_pi_line_no':line.get('source_pi_line_no'), 'source_ref':line.get('source_ref'),
                  'source_name':line.get('_source_name'),'item':line.get('item_no'),
                  'description':line.get('description'),'description_group':line.get('description_group'),
                  'specification':line.get('specification'),
                  'packaging':line.get('packaging_method'),
                  'factory':line.get('factory_code'), 'unit':line.get('quantity_unit'),
                  'customer':line.get('_customer_code', invoice.get('customer_code'))}
        match = matches.get(line.get('line_id'), {})
        refs = match.get('refs', [])
        both = (any(r.get('source') in sources for r in refs)
                and any(r.get('source') == line.get('_source_name') for r in refs))
        def applicable(pid):
            pack = by_id.get(pid)
            if pack is None:
                return False
            conflicts = [field for field in ('customer','factory','item','specification','packaging','unit')
                         if target[field] and pack.get(field) and str(target[field]).strip().casefold()!=str(pack[field]).strip().casefold()]
            if packing_scope == 'same_factory' and 'customer' in conflicts:
                if not pack.get('factory') and match.get('customer_relation_confirmed') is not True:
                    return False
                conflicts.remove('customer')
            if any(match.get(field+'_relation_confirmed') is not True for field in conflicts):
                issue('双方原文字段不同，对应关系尚未确认；受影响观察未采用，须结合本票来源判断差异或实际冲突。',match,review=True)
                issues[-1]['type'] = 'unresolved_relation'
                issues[-1]['conflicts'] = {field:{'current':target[field],'historical':pack[field]} for field in conflicts}
                return False
            return True
        selected = []
        tail_id = None
        if both:
            for pid in match.get('observation_ids') or []:
                if pid not in selected and applicable(pid):
                    selected.append(pid)
            candidate_tail = match.get('tail_observation_id')
            if candidate_tail is not None and applicable(candidate_tail):
                tail_id = candidate_tail
        target.update(observation_ids=selected, tail_observation_id=tail_id,
                      tail_identity_confirmed=tail_id is not None,
                      match_reason=match.get('reason'),match_refs=refs)
        if not selected:
            issue('本行尚无明确适用包装依据；保留产品、数量并输出未知包装。',target)
            issues[-1]['type'] = 'no_applicable_packaging'
        targets.append(target)
    packs, pallets, _, aliases = normalize_observations(
        packs, pallets, targets=targets, cross=packing_scope == 'same_factory')
    for target in targets:
        target['observation_ids'] = list(dict.fromkeys(aliases[pid] for pid in target['observation_ids']))
        target['tail_observation_id'] = aliases.get(target['tail_observation_id'])
    # Free-form remarks remain trace-only; typed notes add only validated quotes
    # for unresolved measurements, never numeric overrides or review requests.
    model_issues = [r for r in value.get('issues',[]) if isinstance(r,dict)]
    model_issues += [{'collection':collection,'record_id':record.get('id'),
                      'source_ambiguities':record['source_ambiguities']}
                     for collection in ('observations','pallets') for record in value.get(collection,[])
                     if isinstance(record,dict) and record.get('source_ambiguities')]
    return {'targets':targets,'observations':packs,'historical_pallets':pallets,'issues':issues,'rules':{},
            'model_issues':deepcopy(model_issues)}
