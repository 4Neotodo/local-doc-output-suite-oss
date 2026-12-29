"""只分发最近一次确认保存的指定交付物；保存历史本身就是待放清单。"""
from pathlib import Path

from local_doc_output.phase_b.workspaces import WorkspaceLayout
from . import source_import as folders
from .archiving import _copy_to_temp_verified


def _destination(root, manifest):
    value = folders.distribution_folder(root)
    label = manifest.output_distribution['label']
    if not value:
        raise ValueError(f'请先到“设置”的导入来源文件夹中填写{label}。')
    try:
        directory = folders.checked_destination(root, value, folders.load_source_folders(root, manifest))
        next(directory.iterdir(), None)
        return directory
    except (OSError, ValueError) as exc:
        raise ValueError(f'无法使用{label}：{value}。请在“设置”中检查文件夹。') from exc


def _place(source, target, expected, owned):
    if source.is_symlink() or not source.is_file() or folders._sha256_file(source)[1] != expected:
        return '输出文件已被替换或修改。请恢复确认保存时的文件，重新放入后再处理。'
    temp = _copy_to_temp_verified(source, target.parent, expected)
    try:
        key = str(target)
        if target.is_symlink():
            return '目标是链接，请移走或改名。'
        if target.exists():
            actual = folders._sha256_file(target)[1]
            if actual == expected:
                return None  # 同内容跳过，不能因此取得外来文件的覆盖权。
            if actual != owned.get(key):
                return '同名文件被改过或不是本功能放的，请移走或改名。'
            temp.replace(target)
        else:
            temp.rename(target)
        owned[key] = expected
    finally:
        temp.unlink(missing_ok=True)


def status(root: Path, manifest, *, place=False):
    layout = WorkspaceLayout.at(root)
    ledger = folders.user_root(root) / 'distribution.json'
    state = folders._read_json(ledger)
    for path in sorted(layout.history.glob('*.json'), key=lambda p: p.stat().st_mtime_ns, reverse=True):
        record = folders._read_json(path)
        if record.get('disposition') == 'COMMITTED':
            break
    else:
        return 0, []
    if state.get('run') != record['run_id']:
        state = {'run': record['run_id'], 'owned': state.get('owned', {}), 'done': [], 'errors': {}}
    done, errors = state['done'], state['errors']
    for item in record['candidate_artifacts']:
        if item['deliverable_id'] != manifest.output_distribution['deliverable_id'] or not item['formal']:
            continue
        name = item['filename']
        if name in done:
            continue
        if not place:
            errors.setdefault(name, '尚未放入。')
            continue
        try:
            dest = _destination(root, manifest) / Path(name).name
            problem = _place(layout.formal_output_current / name, dest, item['sha256'], state['owned'])
        except ValueError as exc:
            problem = str(exc)
        except OSError:
            problem = '文件被占用或无法写入。请关闭文件并检查文件夹权限。'
        if problem:
            errors[name] = problem
        else:
            errors.pop(name, None)
            done.append(name)
        folders._write_json(ledger, state)
    return len(done), [f'{name}：{reason}' for name, reason in errors.items()]


def issues(root, manifest):
    try:
        _destination(root, manifest)
    except ValueError as exc:
        return [str(exc)]
    if status(root, manifest)[1]:
        return ['上次保存的文件还没放完，请到“结果”页点“重新放入”。']
    return []
