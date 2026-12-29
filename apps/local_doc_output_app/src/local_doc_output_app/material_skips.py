"""只记确定的原件问题；提示始终取本次输入名，不记旧路径或模型内容。"""
from __future__ import annotations

import hashlib
import json
from collections import Counter

from local_doc_output.phase_b.errors import MaterialFileError, input_file_message
from local_doc_output.phase_b.user_notices import notice, source_location
from local_doc_output.phase_b.workspaces import ensure_contained
from local_doc_output.source_materials import MAX_AI_IMAGES
from .source_import import IMPORT_REGISTRY_FILENAME, _read_json, _write_json, user_root


class FileFailures:
    def __init__(self, workspace, batch, manifest):
        self.batch = batch
        self.manifest = manifest
        self.path = ensure_contained(workspace.root, workspace.metadata_directory / 'input-failures.json')
        self.known = _read_json(self.path)
        self.new = {}
        self.rejected = {}
        self.original_names = None

    @staticmethod
    def conversion_key(options, identity):
        # The desktop supplies its frozen executable fingerprints. An arbitrary
        # caller-owned adapter without an identity must not share that cache.
        if identity is None:
            renderer = options.get('workbook_page_renderer')
            if renderer is None:
                return None
            from .app import LibreOfficeWorkbookPageRenderer, _sheet_range_tool_identity
            if type(renderer) is not LibreOfficeWorkbookPageRenderer or not renderer._configured_executable:
                return None
            identity = _sheet_range_tool_identity(renderer._configured_executable)
        conditions = (identity, MAX_AI_IMAGES, sorted((k, v) for k, v in options.items() if type(v) is bool))
        return hashlib.sha256(json.dumps(conditions, sort_keys=True).encode()).hexdigest()

    def lookup(self, item, conditions):
        if conditions is None:
            return None
        key = self.cache_key(item, conditions)
        return self.new.get(key) or self.known.get(key)

    @staticmethod
    def cache_key(item, conditions):
        media = item.path.suffix.lower() if conditions == 'ingress' else item.media_type
        return f'{conditions}:{media}:{item.sha256}'

    def reject(self, item, category, substep, conditions=None):
        self.rejected[item.material_id, item.source_name] = (category, substep)
        if conditions is not None:
            self.new[self.cache_key(item, conditions)] = category

    def diagnostic(self, item):
        if self.original_names is None:
            registry = _read_json(user_root(self.batch.workspace_root) / IMPORT_REGISTRY_FILENAME)
            self.original_names = {(row.get('material_id'), row.get('stored_name'), row.get('sha256')):
                                   row.get('original_name') for row in registry.get('entries', []) if isinstance(row, dict)}
        category, substep = self.rejected[item.material_id, item.source_name]
        return {'component': 'material_io', 'responsibility': 'input',
                'category': category, 'stage': 'PREFLIGHT', 'substep': substep,
                'material_label': item.display_name, 'source_names': [item.source_name],
                'original_name': self.original_names.get((item.material_id, item.source_name, item.sha256)),
                'external_source': not item.path.is_relative_to(self.batch.incoming_root)}

    def check(self, snapshots, skipped):
        if not self.rejected:
            return
        from .reference_inputs import input_issues, INPUT_CAPABILITY
        if self.new:
            _write_json(self.path, {**self.known, **self.new})
            self.new.clear()
        counts = Counter(s.material_id for s in snapshots)
        missing = {status.material_id for status in self.batch.materials if counts[status.material_id] < status.minimum}
        invalid = self.batch.input_policy == INPUT_CAPABILITY and input_issues(self.manifest, counts)
        excluded = [item for item in self.batch.files if (item.material_id, item.source_name) in self.rejected]
        if not snapshots or missing or invalid:
            item = next((entry for entry in excluded if entry.material_id in missing), excluded[0])
            detail = self.diagnostic(item)
            error = MaterialFileError(detail['category'])
            error.operation_diagnostic = detail
            error.detail = input_file_message(detail)
            raise error
        if skipped is not None:
            skipped.extend(self.diagnostic(item) for item in excluded)


def bind_prepared_inputs(services, batch, snapshots, skipped):
    from dataclasses import replace
    from .services import bind_input_selection
    if skipped:
        included = {(s.material_id, s.source_name) for s in snapshots}
        batch = replace(batch, files=tuple(item for item in batch.files if (item.material_id, item.source_name) in included))
        notices = [notice(level='important', category='recognition', kind='missing',
                          title=f"{row['material_label']}：《{row['source_names'][0]}》未能处理",
                          message=input_file_message(row), sources=[source_location(row['source_names'][0])]) for row in skipped]
        services = replace(services, services={**services.services, 'run.input-notices': notices})
    return bind_input_selection(services, batch), batch
