"""来源目录只读扫描。目录项只提供身份线索，不提供材料归属。"""
from __future__ import annotations

import hashlib
import io
import os
import stat
import zlib
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from zipfile import BadZipFile, ZipFile

from local_doc_output.phase_b.manifest import MAX_MATERIAL_BYTES

_CLOUD = 0x400000 | 0x40000 | 0x1000  # RECALL_ON_DATA_ACCESS / RECALL_ON_OPEN / OFFLINE
_HIDDEN = 0x2 | 0x4  # hidden / system
_TEMPORARY = 0x100


def _attributes(info):
    return getattr(info, 'st_file_attributes', 0)


@dataclass
class Source:
    path: Path
    size: int
    modified: int
    relative: dict[str, str] = field(default_factory=dict)
    digest: str = ''
    copy: Path | None = None

    def read(self, staging: Path) -> Path:
        if self.copy is not None:
            return self.copy
        data = self.path.read_bytes()
        after = self.path.stat()
        if (len(data), after.st_size, after.st_mtime_ns) != (self.size, self.size, self.modified):
            raise OSError('文件正在变化')
        digest = hashlib.sha256(data).hexdigest()
        if (self.digest and digest != self.digest) or not _complete(self.path.suffix.lower(), data):
            raise OSError('文件未就绪')
        self.digest = digest
        destination = staging / (digest + self.path.suffix.lower())
        if not destination.exists():
            destination.write_bytes(data)
        self.copy = destination
        return destination

    def identify(self, memory, staging):
        key = os.path.normcase(str(self.path))
        row = memory.get(key)
        if row and row[:2] == [self.size, self.modified]:
            self.digest = row[2]
        else:
            self.read(staging)
            memory[key] = [self.size, self.modified, self.digest]


class SourceTypeMismatch(ValueError):
    """原件确实是另一种格式，不能靠重新编码预览来掩盖。"""


class UnreadablePreview(ValueError):
    """非 Office 原件打不开，不能得出无关结论。"""


def _complete(suffix: str, data: bytes) -> bool:
    from local_doc_output.phase_b.materials import _expected_media_type, detect_material_media_type
    from local_doc_output.phase_b.errors import MaterialIngressError
    # PDF 的严格解析在预览取字时做一次，不预先遍历全部页。
    if suffix == '.pdf' and data.startswith(b'%PDF-'):
        return True
    try:
        actual = detect_material_media_type(data)
    except MaterialIngressError as error:
        if suffix in {'.xlsx', '.docx', '.xls', '.doc'}:
            return False
        raise UnreadablePreview from error
    if actual != _expected_media_type(Path('source' + suffix)):
        raise SourceTypeMismatch
    if suffix in {'.xlsx', '.docx'}:
        try:
            with ZipFile(io.BytesIO(data)) as archive:
                return archive.testzip() is None
        except (BadZipFile, RuntimeError, EOFError, OSError, zlib.error):
            return False
    if suffix not in {'.xls', '.doc'}:
        return True
    import olefile
    try:
        with olefile.OleFileIO(io.BytesIO(data), raise_defects=olefile.DEFECT_INCORRECT) as ole:
            if len(data) % ole.sectorsize:
                return False
            if suffix == '.doc':
                streams = ['WordDocument', *(name for name in ('0Table', '1Table') if ole.exists(name))]
            else:
                streams = ['Workbook' if ole.exists('Workbook') else 'Book']
            return all(len(ole.openstream(name).read()) == ole.get_size(name) for name in streams)
    except (OSError, ValueError, IndexError):
        return False


def _entries(root, application_root, report):
    pending = [root]
    while pending:
        directory = pending.pop()
        try:
            with os.scandir(directory) as entries:
                ordered = sorted(entries, key=lambda entry: entry.name.casefold())
        except OSError:
            report.issues.append(f'无法查看来源文件夹：{directory}。请检查文件夹是否可用。')
            continue
        children = []
        for entry in ordered:
            try:
                info = entry.stat(follow_symlinks=False)
            except OSError:
                continue
            attributes = _attributes(info)
            if (attributes & _HIDDEN or stat.S_ISLNK(info.st_mode)
                    or getattr(info, 'st_reparse_tag', 0) == 0xA0000003):  # Windows junction
                continue
            path = Path(entry.path)
            if stat.S_ISDIR(info.st_mode):
                if (path != application_root and not attributes & _CLOUD
                        and not (hasattr(entry, 'is_junction') and entry.is_junction())):
                    children.append(path)
            elif stat.S_ISREG(info.st_mode):
                yield path, info, attributes
        pending.extend(reversed(children))


def scan(workspace_root, materials, settings, extensions, now, report):
    from .source_import import DATE_REQUIRED_ROLES, _normalized_folder, SourceImportError
    application_root = workspace_root.resolve().parent.parent
    sources = {}
    offline, waiting, oversized = set(), set(), set()
    for item in materials:
        spec = settings.get(item.material_id)
        if not spec:
            report.unconfigured.append(item.display_name)
            continue
        start = spec.get('start_date')
        if item.role in DATE_REQUIRED_ROLES and not start:
            report.issues.append(f'《{item.display_name}》还没有设置扫描导入起始日期，请在设置中填写后再导入。')
            continue
        accepted = extensions(item)
        if not accepted:
            continue
        for folder in spec['folders']:
            try:
                root = _normalized_folder(folder, workspace_root)
            except SourceImportError as error:
                report.issues.append(f'{item.display_name}：{error}。请在设置中修改。')
                continue
            for path, info, attributes in _entries(root, application_root, report):
                if (path.suffix.lower() not in accepted or path.name.startswith(('~', '.'))
                        or attributes & _TEMPORARY or not info.st_size):
                    continue
                if attributes & _CLOUD:
                    offline.add(path)
                    continue
                if start and datetime.fromtimestamp(info.st_mtime).date().isoformat() < start:
                    continue
                if now.timestamp() - info.st_mtime < 60:
                    waiting.add(path)
                    continue
                relative = (Path(root.name) / path.relative_to(root)).as_posix()
                if info.st_size > MAX_MATERIAL_BYTES:
                    if path not in oversized:
                        report.failed.append(f'{item.display_name}：{relative}（超过单文件大小限制）')
                        oversized.add(path)
                    continue
                source = sources.setdefault(path, Source(path, info.st_size, info.st_mtime_ns))
                source.relative.setdefault(item.material_id, relative)
    report.offline = len(offline)
    report.waiting = len(waiting)
    return sources.values()
