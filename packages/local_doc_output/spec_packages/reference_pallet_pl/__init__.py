"""Scenario one: one pre-shipment PI and up to three historical-reuse PLs."""
from datetime import date
from decimal import Decimal
from pathlib import Path
import hashlib
import json
import time

from local_doc_output.ai_structuring import AI_TEXT_GENERATION_CAPABILITY, AITextService
from local_doc_output.phase_b.runtime import CandidateArtifact, PackageExecutionResult, PackageRunContext
from .baseline import InvoicePLSpecificationPackage, _text_material
from .baseline.implementation import InvoicePLValidationError
from . import planner, facts, master, preship, output, notice_adapter


def _json_value(value):
    return json.loads(json.dumps(value,ensure_ascii=False,default=str))


class ReferencePalletPLPackage(InvoicePLSpecificationPackage):
    def execute(self, context):
        if not isinstance(context,PackageRunContext) or context.manifest.package_id != self.descriptor.package_id:
            raise ValueError('package context identity mismatch')
        services = context.services.services
        service = services.get(AI_TEXT_GENERATION_CAPABILITY)
        if not isinstance(service,AITextService):
            raise ValueError('kernel did not provide the declared AI service')
        self._document_date = services.get('run.document_date')
        if type(self._document_date) is not date:
            raise ValueError('document date is not frozen')
        mode = planner.input_mode(s.material_id for s in context.material_snapshots)
        options = dict(services.get('run.declared-options') or {})
        scope = options.get('packing_scope', 'same_customer')
        if scope == 'same_customer':
            options.pop('packing_scope', None)
        expected_mode = options.get('use_customer_packing_master','history')
        if mode != expected_mode:
            raise ValueError('selected packaging source differs from frozen run option')
        material_names = [s.source_name for s in context.material_snapshots]
        if len(material_names) != len(set(material_names)):
            raise ValueError('source names must identify one selected original')
        materials = tuple(_text_material(s) for s in context.material_snapshots)
        self._bind_source_materials(materials,enforce_request_image_limits=False)
        self._shipping_source_names = tuple(s.source_name for s in context.material_snapshots if s.material_id=='shipping_pi')
        self._shipping_source_name = self._shipping_source_names[0]
        self._source_roles = {s.source_name:s.material_id for s in context.material_snapshots}
        self._source_hashes = {s.source_name:s.sha256 for s in context.material_snapshots}
        self._source_workbooks = {}
        for snapshot in context.material_snapshots:
            if snapshot.material_id != 'shipping_pi':
                continue
            raw = getattr(snapshot.content_view,'editable_workbook',None)
            if raw is None and snapshot.source_name.lower().endswith('.xlsx'):
                raw = snapshot.snapshot_path.read_bytes()
            if raw is not None:
                self._source_workbooks[snapshot.source_name] = raw
        identities = [{'material_id':s.material_id,'source_name':s.source_name,'sha256':s.sha256} for s in context.material_snapshots]
        deadline = time.monotonic()+services.get('run.invoice_timeout_seconds',900.0)
        current = preship.extract(self,service,tuple(m for m in materials if m.source_name in self._shipping_source_names),
                                 visual_service=services.get('workbook.visuals.on-demand'),deadline=deadline)
        master_rows = None
        master_issues = []
        if mode=='master':
            master_rows = {}
            for snapshot in context.material_snapshots:
                if snapshot.material_id=='customer_packing_master':
                    rows = master.read_master(snapshot)
                    master_rows[snapshot.source_name] = rows
                    master_issues.extend(rows.issues)
            master_rows, conflicts = master.reconcile_current_rows(master_rows)
            master_issues.extend(conflicts)
        identified = facts.extract(self,service,materials,current['raw_invoice'],master_rows=master_rows,deadline=deadline,packing_scope=scope,
                                   visual_service=services.get('workbook.visuals.on-demand'))
        digest = hashlib.sha256(json.dumps({'materials':identities,'options':options},sort_keys=True,ensure_ascii=False).encode()).hexdigest()
        seed = int(digest[:16],16)
        planned = planner.plan_many(identified['targets'],identified['observations'],identified['historical_pallets'],seed=seed,packing_scope=scope)
        input_selection = services.get('run.input-selection') or {}
        selected_directory = (input_selection.get('reference_directories') or {}).get('customer_packing_master')
        source_detail = '本次包装依据：'+('客户产品包装基础表' if mode=='master' else '历史 PL')
        if selected_directory:
            source_detail += '（'+selected_directory+'）'
        source_detail += '；实际采用文件：'+'、'.join(i['source_name'] for i in identities)+ '。'
        warnings = [{'reason':source_detail}] + current['warnings'] + master_issues + identified['issues']
        visible_master_issues = [m for m in master_issues if m.get('kind') != 'manual_exclusion']
        aliases = output.source_aliases(identities, scope)
        for plan in planned['plans']:
            plan['source_aliases'] = aliases
            plan['warnings'] = [w for w in current['warnings'] if w.get('differences')] + visible_master_issues + identified['issues'] + plan['warnings']
        structured_notices = notice_adapter.build_notices(
            source_detail=source_detail,
            identities=identities,
            current_warnings=current['warnings'],
            master_issues=master_issues,
            identified_issues=identified['issues'],
            targets=identified['targets'],
            planned_plans=planned['plans'],
            planned_diagnostics=planned['diagnostics'],
        )
        root = context.candidate_directory
        if root.is_symlink() or not root.is_dir():
            raise ValueError('candidate directory must be an assigned regular directory')
        names = ['预出货PI.xlsx']
        for plan in planned['plans']:
            label = '优先及保底方案' if set(plan['roles'])=={'preferred','fallback'} else output.ROLE_NAMES[plan['roles'][0]]
            # There can be two random alternates when preferred and fallback
            # coincide. Stable enumeration prevents a filename collision.
            filename = '预估PL_'+label+'.xlsx'
            if filename in names:
                filename = '预估PL_'+label+'2.xlsx'
            names.append(filename)
        paths = [root/name for name in names]
        if any(p.exists() or p.is_symlink() for p in paths):
            raise ValueError('candidate output name already exists')
        created = []
        try:
            pi_layout, pl_layout = output.LAYOUTS[current['invoice']['layout']]
            notes = output.scope_notes(aliases)
            for path, plan in zip(paths[1:], planned['plans']):
                notes.extend(output.adoption_notes(plan, path.stem.removeprefix('预估PL_') + '：'))
            output.write_pi(paths[0],current['invoice'],current['images'],warnings,self._document_date,pi_layout,notes)
            created.append(paths[0])
            for path,plan in zip(paths[1:],planned['plans']):
                output.write_pl(path,current['invoice'],plan,mode,identities,self._document_date,pl_layout,
                                current['raw_invoice'],current['images'],path.stem.removeprefix('预估PL_'))
                created.append(path)
        except Exception:
            # Only this candidate's prevalidated new filenames. Formal outputs
            # and prior history are owned exclusively by the kernel transaction.
            for path in paths:
                if path.exists() and not path.is_symlink() and path.is_file():
                    try:
                        path.unlink()
                    except OSError:
                        pass
            raise
        detail = (
            source_detail
            + '\n一份预出货PI与各预估PL覆盖同一批产品。各PL互为替代；未知包装字段及受影响完整合计已留空，说明见文件。'
            + '\n确认并保存后，如需查看历史输出或恢复已保存文件的手工修改，可在“结果”页的“历史版本与恢复”操作。'
        )
        self._estimated_feedback = {'user_detail':'',
                                    'machine_diagnostics':{'user_notices':structured_notices,
                                                           'warnings':_json_value(warnings)}}
        return PackageExecutionResult(
            artifacts=tuple([CandidateArtifact('preship_pi',paths[0])] + [CandidateArtifact('estimated_pl',p) for p in paths[1:]]),
            state_value=None,
            user_summary=f'已生成一份预出货 PI 和 {len(planned["plans"])} 份预估 PL，待确认并保存。',
            user_detail=detail,
            machine_diagnostics=_json_value({'scenario':'estimated-pl-preship-pi:v1','packaging_mode':mode,
                'material_identities':identities,'input_selection':input_selection,
                'pi_source_order':current['source_order'],'pi_sequences':current['sequences'],
                'pi_header_source':current['invoice']['header_source'],
                'pi_header_differences':current['invoice']['header_differences'],
                'commercial_quantity_totals':current['invoice']['quantity_totals'],
                'commercial_currency_totals':current['invoice']['currency_totals'],
                'candidate_selection':planned['diagnostics'],
                'plans':[{k:p[k] for k in ('roles','groups','lines','totals','remaining_cartons','comparison_cartons','warnings')} for p in planned['plans']],
                'fact_workflow':{'pi':current['events'],'reviews':current['reviews'],'packaging':identified['extraction_events']},
                'packaging_model_remarks':identified.get('model_issues',[]),
                'user_notices':structured_notices,
                'warnings':warnings}))

    def run_feedback(self):
        return getattr(self,'_estimated_feedback',{'user_detail':'','machine_diagnostics':{}})

    def describe_failure(self,error):
        current = error
        for _ in range(8):
            if current is None:
                break
            if isinstance(current,planner.ReferenceFailure):
                return '本次所选输入未满足运行要求，已阻断生成，已保存正式结果保留不变。\n'+'\n'.join(str(i.get('reason','')) for i in current.issues)
            if isinstance(current,InvoicePLValidationError):
                return '所选出货 PI 未识别到可用业务明细，本次已阻断生成，已保存正式结果保留不变。'
            current = current.__cause__ or current.__context__
        return super().describe_failure(error)


def create_spec_package(descriptor):
    return ReferencePalletPLPackage(descriptor)
