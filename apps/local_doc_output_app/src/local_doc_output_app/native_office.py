"""Narrow, kernel-brokered native edits for legacy Excel and Word copies."""
from __future__ import annotations

import json
import os
from pathlib import Path
import subprocess
from time import monotonic, sleep
import uuid


class NativeOfficeError(ValueError):
    pass


SCRIPT = r'''
param([string]$Request)
$ErrorActionPreference = 'Stop'
$task = Get-Content -LiteralPath $Request -Raw -Encoding UTF8 | ConvertFrom-Json
$app = $null
$doc = $null
$owned = $false
try {
    if ($task.kind -eq 'excel') {
        $old = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object Id)
        $app = New-Object -ComObject Excel.Application
    } else {
        $old = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
        $app = New-Object -ComObject Word.Application
    }
    Add-Type -TypeDefinition 'using System; using System.Runtime.InteropServices; public class OwnerWindow { [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint processId); }'
    [uint32]$officeId = 0
    if ($task.kind -eq 'excel') {
        [void][OwnerWindow]::GetWindowThreadProcessId([IntPtr]$app.Hwnd, [ref]$officeId)
    } else {
        $created = @(Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object { $old -notcontains $_.Id })
        if ($created.Count -eq 1) { $officeId = $created[0].Id }
    }
    if ($officeId -eq 0 -or $old -contains [int]$officeId) { throw 'Office未能创建独立实例，待检查' }
    $owned = $true
    $process = Get-Process -Id $officeId
    @{ pid = $officeId; started = $process.StartTime.ToUniversalTime().Ticks } | ConvertTo-Json | Set-Content -LiteralPath $task.owner -Encoding UTF8
    $app.Visible = $false
    $app.AutomationSecurity = 3
    if ($task.kind -eq 'excel') {
        $app.DisplayAlerts = $false
        $app.AskToUpdateLinks = $false
        $app.EnableEvents = $false
        $doc = $app.Workbooks.Open($task.source, 0, $true)
        if ($doc.HasVBProject) { throw '旧格式含宏，待检查' }
        foreach ($edit in $task.edits) {
            $sheet = $doc.Worksheets.Item($edit.part)
            if ($edit.cell) {
                $range = $sheet.Range($edit.cell)
                if ($range.HasFormula -or [string]$range.Value2 -cne $edit.before) { throw '原单元格内容或公式与定位不一致' }
                # Assign one character at a time to retain the cell's rich text.
                for ($i = $edit.after.Length - 1; $i -ge 0; $i--) {
                    if ($edit.before[$i] -cne $edit.after[$i]) { $range.Characters($i + 1, 1).Text = [string]$edit.after[$i] }
                }
            } else { throw '旧Excel的页眉、图形或附加属性需人工检查' }
        }
        $format = if ($task.action -eq 'prepare') { 51 } else { 56 }
        $doc.SaveAs($task.destination, $format)
    } else {
        $app.DisplayAlerts = 0
        $doc = $app.Documents.Open($task.source, $false, $true, $false)
        if ($doc.HasVBProject) { throw '旧格式含宏，待检查' }
        if ($task.action -eq 'layout') {
            $doc.Repaginate()
            $positions = @()
            foreach ($paragraph in $doc.Paragraphs) {
                $start = $paragraph.Range.Duplicate
                $end = $paragraph.Range.Duplicate
                $start.Collapse(1)
                $end.SetRange([Math]::Max($end.Start, $end.End - 1), [Math]::Max($end.Start, $end.End - 1))
                $positions += ,@([int]$start.Information(3), [double]$start.Information(6), [int]$end.Information(3), [double]$end.Information(6))
            }
            @{pages=$doc.ComputeStatistics(2); paragraphs=$positions} | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $task.destination -Encoding UTF8
        } else {
        foreach ($edit in $task.edits) {
            if ($edit.part -ne 'word/document.xml') { throw '旧Word页眉、页脚、图形或附加属性需人工检查' }
            $range = $doc.Paragraphs.Item([int]$edit.paragraph + 1).Range
            $value = ([string]$range.Text).TrimEnd([char[]]@([char]13, [char]7))
            if ($value -cne $edit.before) { throw '原段落与定位不一致' }
            for ($i = $edit.after.Length - 1; $i -ge 0; $i--) {
                if ($edit.before[$i] -cne $edit.after[$i]) {
                    $character = $range.Duplicate
                    $character.SetRange($range.Start + $i, $range.Start + $i + 1)
                    $character.Text = [string]$edit.after[$i]
                }
            }
        }
        $format = if ($task.action -eq 'prepare') { 16 } else { 0 }
        $doc.SaveAs2($task.destination, $format)
        }
    }
    @{ ok = $true } | ConvertTo-Json | Set-Content -LiteralPath $task.result -Encoding UTF8
} catch {
    @{ ok = $false; error = '本机Office未能可靠完成原格式读写，待检查'; category = [string]$_.CategoryInfo.Category; hresult = $_.Exception.HResult } | ConvertTo-Json | Set-Content -LiteralPath $task.result -Encoding UTF8
    exit 1
} finally {
    if ($owned) {
        if ($null -ne $doc) { $doc.Close($false) }
        if ($null -ne $app) { $app.Quit() }
    }
    if ($null -ne $doc) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($doc) }
    if ($null -ne $app) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
'''


def _written(result):
    try:
        return json.loads(result.read_text(encoding='utf-8-sig')).get('ok') is True
    except (OSError, ValueError):  # 还没有写，或正在写
        return False


class NativeOfficeService:
    def _run(self, action, source, destination, scratch, edits=()):
        from .app import _office_process
        if os.name != 'nt':
            raise NativeOfficeError('处理旧版 Office 格式文件需要本机安装 Windows 版 Microsoft Office。')
        token = uuid.uuid4().hex
        script = Path(scratch) / (token + '.ps1')
        request = Path(scratch) / (token + '.json')
        result = Path(scratch) / (token + '.result.json')
        owner = Path(scratch) / (token + '.owner.json')
        script.write_text(SCRIPT, encoding='utf-8-sig')
        request.write_text(json.dumps(dict(action=action, source=str(Path(source).resolve()),
            destination=str(Path(destination).resolve()), edits=edits,
            kind='excel' if Path(source).suffix.lower() in {'.xls', '.xlsx'} else 'word',
            result=str(result), owner=str(owner)), ensure_ascii=False), encoding='utf-8-sig')
        shell = str(Path(os.environ['SystemRoot']) / 'System32/WindowsPowerShell/v1.0/powershell.exe')
        try:
            try:
                failed = _office_process([shell, '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass',
                                          '-File', str(script), '-Request', str(request)], timeout=120, env=dict(os.environ),
                                         finished=lambda: _written(result)).returncode
            except subprocess.TimeoutExpired:
                # 文件已经写好，只是 Office 关不掉（2026-12-25 三轮 27 次转换有 9 次）：不再当作失败，由下面结束它。
                if not _written(result):
                    raise
                failed = 0
            if failed or not _written(result):
                raise NativeOfficeError('本机 Office 未能按原有格式完成读写，请人工检查原文件。')
        finally:
            # COM servers can be launched by DCOM outside the launcher's process
            # tree. Stop only the independently created instance recorded above,
            # and require its exact start time to avoid a recycled PID.
            if owner.is_file():
                cleanup = Path(scratch) / (token + '.cleanup.ps1')
                try:
                    cleanup.write_text("param([string]$Owner)\n$r=Get-Content -LiteralPath $Owner -Raw | ConvertFrom-Json\n"
                        "$p=Get-Process -Id $r.pid -ErrorAction SilentlyContinue\n"
                        "if ($p -and $p.StartTime.ToUniversalTime().Ticks -eq $r.started) { $p | Stop-Process -Force }\n", encoding='utf-8-sig')
                    _office_process([shell, '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass',
                                     '-File', str(cleanup), '-Owner', str(owner)], timeout=60, env=dict(os.environ))
                except (subprocess.TimeoutExpired, OSError):
                    pass  # 清理超时或被拒绝不代表文件还被占用。
        deadline = monotonic() + 30
        while True:
            try:
                os.replace(destination, destination)
                return
            except PermissionError as error:
                remaining = deadline - monotonic()
                if remaining <= 0:
                    raise NativeOfficeError('旧版格式文件转换好后仍被本机 Office 占用，请关闭 Excel、Word 后重新处理。') from error
                sleep(min(.2, remaining))

    def prepare(self, source, scratch):
        suffix = '.xlsx' if Path(source).suffix.lower() == '.xls' else '.docx'
        destination = Path(scratch) / ('inspect-' + uuid.uuid4().hex + suffix)
        self._run('prepare', source, destination, scratch)
        return destination

    def apply(self, original, source, targets, destination, replacement, scratch):
        edits = {}
        for target in targets:
            unit = source.original_units[target['id']]
            if (unit['kind'] != 'text' or unit.get('metadata') or unit.get('header_footer')
                    or unit.get('drawing') or any(ord(char) > 0xffff for char in unit.get('text', ''))):
                raise NativeOfficeError('旧版格式文件要修改的内容涉及图片、页眉或复杂对象，无法自动替换，请人工检查后处理。')
            edit = edits.setdefault(target['id'], dict(part=unit['part'], cell=unit.get('cell'),
                paragraph=unit.get('paragraph'), before=unit['text'], after=unit['text']))
            edit['after'] = edit['after'][:target['start']] + replacement(target) + edit['after'][target['end']:]
        self._run('apply', original, destination, scratch, list(edits.values()))
        normalized = self.prepare(destination, scratch)
        checked = type(source)(normalized, source.name, source.sha256)
        if checked.part_ids != source.part_ids or set(checked.original_units) != set(source.original_units):
            raise NativeOfficeError('旧版格式文件保存后结构发生变化，未采用该结果，请人工检查。')
        for identifier, unit in source.original_units.items():
            if unit.get('metadata'):
                continue  # Office may refresh its own created/modified timestamps.
            other = checked.original_units[identifier]
            expected = edits.get(identifier, {}).get('after', unit.get('text'))
            if other.get('text') != expected or other.get('formula') != unit.get('formula'):
                raise NativeOfficeError('旧版格式文件保存后，其他无关内容或公式发生了变化，未采用该结果，请人工检查。')
            if unit['kind'] == 'image' and source.members[unit['media']] != checked.members[other['media']]:
                raise NativeOfficeError('旧版格式文件保存后图片内容发生变化，未采用该结果，请人工检查。')

    def verify_word_layout(self, original, output, scratch):
        layouts=[]
        for source in (original, output):
            target=Path(scratch)/('layout-'+uuid.uuid4().hex+'.json')
            self._run('layout',source,target,scratch)
            layouts.append(json.loads(target.read_text(encoding='utf-8-sig')))
        before,after=layouts
        if before['pages']!=after['pages'] or len(before['paragraphs'])!=len(after['paragraphs']):
            raise NativeOfficeError('Word 文件保存后页数或段落结构发生变化，未采用该结果，请人工检查。')
        for left,right in zip(before['paragraphs'],after['paragraphs'],strict=True):
            if (left[0]!=right[0] or left[2]!=right[2] or min(left[1],left[3],right[1],right[3])<0
                    or abs(left[1]-right[1])>0.75 or abs(left[3]-right[3])>0.75):
                raise NativeOfficeError('Word 文件保存后出现换行、分页或表格高度变化，未采用该结果，请人工检查。')
