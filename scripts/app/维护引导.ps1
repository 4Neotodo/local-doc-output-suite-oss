# Windows PowerShell 5.1. The destructive Python process is always outside the
# application root. No download, pip, elevation, registry, or scheduled task.
param($Action = 'uninstall', $Ticket = '', $BootstrapSha = '', [switch]$Cancel, $CallerWorkingDirectory = '', [switch]$SelectTarget)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
$Utf8 = New-Object System.Text.UTF8Encoding($false, $true)
$MaxManifest = 8MB
$MaxFile = 512MB
$MaxTotal = 4GB
$nonInteractive = $args -contains '--non-interactive'
$transcribing = $false
$maintenanceLog = ''
if (-not $Ticket -and $Action -eq 'update') {
    Write-Host '应用换版请先退出并卸载旧应用，再使用新版完整安装包。设置和文件保留；功能包仍可单独更新。'
    exit 2
}

function Assert-Direct([string]$Path) {
    $cursor = [IO.Path]::GetFullPath($Path)
    while ($cursor) {
        if (Test-Path -LiteralPath $cursor) {
            $item = Get-Item -Force -LiteralPath $cursor
            if (($item.Attributes -band [IO.FileAttributes]::ReparsePoint) -ne 0) {
                throw 'Indirect maintenance path rejected.'
            }
        }
        $parent = [IO.Path]::GetDirectoryName($cursor)
        if ($parent -eq $cursor) { break }
        $cursor = $parent
    }
}

function Remove-CompletedBootstrap([string]$Root) {
    # Only called after successful maintenance, full bootstrap verification and
    # absence of pending/handoff state. Windows may briefly retain an executable.
    for ($attempt = 0; $attempt -lt 3; $attempt++) {
        Assert-Direct $Root
        try {
            if (Test-Path -LiteralPath $Root) {
                Remove-Item -LiteralPath $Root -Recurse -Force
            }
            return
        } catch [IO.IOException] {
            $cleanupError = $_.Exception.Message
        } catch [UnauthorizedAccessException] {
            $cleanupError = $_.Exception.Message
        }
        if ($attempt -lt 2) { Start-Sleep -Milliseconds 500 }
    }
    # The application removal already succeeded. A temporary cleanup failure
    # must not claim that user data recovery or maintenance is still pending.
    Write-Warning ('临时维护副本未清理，不影响已完成的操作：' + $Root + '；' + $cleanupError)
}

function Get-Sha([string]$Path) {
    # Keep Windows PowerShell 5.1 independent of inherited module paths.
    $stream = [IO.File]::OpenRead($Path)
    $algorithm = [Security.Cryptography.SHA256]::Create()
    try {
        return [BitConverter]::ToString($algorithm.ComputeHash($stream)).Replace('-', '').ToLowerInvariant()
    } finally {
        $algorithm.Dispose()
        $stream.Dispose()
    }
}

function Assert-Bootstrap([string]$Root, [string]$Expected) {
    Assert-Direct $Root
    $manifestPath = Join-Path $Root 'BOOTSTRAP.json'
    Assert-Direct $manifestPath
    if ($Expected -cnotmatch '^[a-f0-9]{64}$') { throw 'Missing bootstrap hash.' }
    $info = Get-Item -LiteralPath $manifestPath -Force
    if ($info.PSIsContainer -or $info.Length -gt $MaxManifest -or (Get-Sha $manifestPath) -cne $Expected) {
        throw 'Bootstrap manifest identity mismatch.'
    }
    $manifest = $Utf8.GetString([IO.File]::ReadAllBytes($manifestPath)) | ConvertFrom-Json
    if ($manifest.schema_version -cne 'ldos-external-maintenance-bootstrap:v1' -or
        $manifest.request_id -cnotmatch '^[a-f0-9]{32}$' -or
        @($manifest.files).Count -lt 1 -or @($manifest.files).Count -gt 20000) {
        throw 'Bootstrap manifest contract mismatch.'
    }
    $expectedFiles = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([StringComparer]::OrdinalIgnoreCase)
    $expectedDirs = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $components = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([StringComparer]::OrdinalIgnoreCase)
    [long]$total = 0
    foreach ($record in $manifest.files) {
        $name = [string]$record.path
        if (-not $name -or $name -cne $name.Normalize([Text.NormalizationForm]::FormC) -or
            $name.Contains('\') -or $name.StartsWith('/') -or $name -match '[\x00-\x1f<>:"|?*]') {
            throw 'Noncanonical bootstrap path.'
        }
        $parts = $name.Split('/')
        $partial = ''
        for ($index = 0; $index -lt $parts.Count; $index++) {
            $part = $parts[$index]
            if (-not $part -or $part -in @('.', '..') -or $part.EndsWith('.') -or $part.EndsWith(' ') -or
                $part -match '^(?i:con|prn|aux|nul|com[1-9]|lpt[1-9])(?:\.|$)') { throw 'Unsafe bootstrap path.' }
            $partial = if ($partial) { $partial + '/' + $part } else { $part }
            if ($components.ContainsKey($partial) -and $components[$partial] -cne $partial) { throw 'Case-colliding bootstrap paths.' }
            $components[$partial] = $partial
            if ($index -lt $parts.Count - 1) {
                if ($expectedFiles.ContainsKey($partial)) { throw 'Bootstrap file/directory collision.' }
                [void]$expectedDirs.Add($partial)
            }
        }
        if ($expectedFiles.ContainsKey($name) -or $expectedDirs.Contains($name) -or $name -ieq 'BOOTSTRAP.json') {
            throw 'Duplicate/self-referential bootstrap inventory.'
        }
        if ($record.byte_length -isnot [long] -and $record.byte_length -isnot [int]) { throw 'Invalid bootstrap size.' }
        [long]$size = $record.byte_length
        if ($size -lt 0 -or $size -gt $MaxFile -or [string]$record.sha256 -cnotmatch '^[a-f0-9]{64}$') {
            throw 'Invalid bootstrap file identity.'
        }
        $total += $size
        if ($total -gt $MaxTotal) { throw 'Oversized bootstrap.' }
        $expectedFiles.Add($name, $record)
    }
    $expectedFiles.Add('BOOTSTRAP.json', $null)
    $queue = New-Object 'System.Collections.Generic.Queue[string]'
    $queue.Enqueue($Root)
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    while ($queue.Count -gt 0) {
        $dir = $queue.Dequeue()
        foreach ($item in Get-ChildItem -LiteralPath $dir -Force) {
            if (($item.Attributes -band [IO.FileAttributes]::ReparsePoint) -ne 0) {
                throw 'Indirect maintenance path rejected.'
            }
            $relative = $item.FullName.Substring($Root.TrimEnd('\').Length + 1).Replace('\', '/')
            if ($item.PSIsContainer) {
                if (-not $expectedDirs.Contains($relative)) { throw 'Unknown bootstrap directory.' }
                $queue.Enqueue($item.FullName)
            } else {
                if (-not $expectedFiles.ContainsKey($relative)) { throw 'Unknown bootstrap file.' }
                $record = $expectedFiles[$relative]
                if ($relative -ine 'BOOTSTRAP.json' -and
                    ($item.Length -ne $record.byte_length -or (Get-Sha $item.FullName) -cne $record.sha256)) {
                    throw 'Bootstrap file bytes differ.'
                }
                [void]$seen.Add($relative)
            }
        }
    }
    if ($seen.Count -ne $expectedFiles.Count) { throw 'Incomplete bootstrap tree.' }
    $request = $Utf8.GetString([IO.File]::ReadAllBytes((Join-Path $Root 'REQUEST.json'))) | ConvertFrom-Json
    if ($request.schema_version -cne 'ldos-external-maintenance-request:v1' -or
        $request.request_id -cne $manifest.request_id) { throw 'Bootstrap request identity differs.' }
    $expectedRoot = [IO.Path]::GetFullPath((Join-Path $request.config.control_home ('maintenance\bootstrap-' + $request.request_id)))
    if (-not [string]::Equals($expectedRoot, $Root, [StringComparison]::OrdinalIgnoreCase)) {
        throw 'Bootstrap is outside its exact controlled root.'
    }
    return $request
}

function Get-ExplorerHint([string]$Target) {
    # 独立管道限时查询，不因某个资源管理器窗口无响应而挡住“重试”。
    $job = $null
    try {
        $query = [PowerShell]::Create()
        $null = $query.AddScript({
            param($Target)
            foreach ($window in (New-Object -ComObject Shell.Application).Windows()) {
                try {
                    $path = $window.Document.Folder.Self.Path
                    if ($path -eq $Target -or $path.StartsWith($Target + '\', [StringComparison]::OrdinalIgnoreCase)) {
                        $path
                    }
                } catch { }
            }
        }).AddArgument($Target)
        $job = $query.BeginInvoke()
        if ($job.AsyncWaitHandle.WaitOne(1000)) {
            $query.EndInvoke($job) | Select-Object -Unique -First 3 | ForEach-Object { "资源管理器正在显示此路径：$_" }
        }
    } catch { } finally {
        if ($query -and (-not $job -or $job.IsCompleted)) { $query.Dispose() }
    }
}

try {
    if (-not $Ticket) {
        Write-Host '正在准备应用维护，请稍候……'
        try {
            $maintenanceLog = Join-Path ([IO.Path]::GetTempPath()) ('LDOS-maintenance-' + [Guid]::NewGuid().ToString('N') + '.log')
            $null = Start-Transcript -LiteralPath $maintenanceLog -Force
            $transcribing = $true
            Write-Host ('本次记录：' + $maintenanceLog)
        } catch { Write-Host '本次记录无法保存，请保留窗口中的提示。' }
        if ($Action -ne 'uninstall') { throw 'Invalid maintenance action.' }
        $originalWorkingDirectory = if ($CallerWorkingDirectory) { $CallerWorkingDirectory } elseif ($env:LDOS_MAINTENANCE_CALLER_CWD) { $env:LDOS_MAINTENANCE_CALLER_CWD } else { (Get-Location).Path }
        $sourceRoot = [IO.Path]::GetFullPath($PSScriptRoot)
        Assert-Direct $sourceRoot
        $python = Join-Path $sourceRoot 'runtime\python.exe'
        if (-not (Test-Path -LiteralPath $python -PathType Leaf)) {
            throw 'SOURCE_CHECKOUT_IS_NOT_A_RELEASE: controlled runtime is missing.'
        }
        $bundle = ''; $confirmation = ''; $targetRoot = $sourceRoot
        if ($SelectTarget -and $args -notcontains '--target') {
            if ($nonInteractive) { throw '非交互卸载旧版时请指定 --target。' }
            Add-Type -AssemblyName System.Windows.Forms
            $picker = New-Object Windows.Forms.FolderBrowserDialog
            $picker.Description = '选择需要卸载的旧版应用文件夹（包含 runtime 的文件夹），工作数据会保留'
            if ($picker.ShowDialog() -ne [Windows.Forms.DialogResult]::OK) { exit 1 }
            $targetRoot = [IO.Path]::GetFullPath($picker.SelectedPath)
            $picker.Dispose()
        }
        # Retain the original CLI spellings without evaluating command text.
        for ($i = 0; $i -lt $args.Count; $i++) {
            switch -Exact ($args[$i]) {
                '--target' { $i++; if ($i -ge $args.Count) { throw '--target requires a path.' }; $targetRoot = [IO.Path]::GetFullPath([string]$args[$i]) }
                '--bundle' { $i++; if ($i -ge $args.Count) { throw '--bundle requires a path.' }; $bundle = [string]$args[$i] }
                '--confirm' { $i++; if ($i -ge $args.Count) { throw '--confirm requires a value.' }; $confirmation = [string]$args[$i] }
                '--non-interactive' { $nonInteractive = $true }
                default { throw ('Unknown maintenance argument: ' + $args[$i]) }
            }
        }
        if ($bundle) {
            if (-not [IO.Path]::IsPathRooted($bundle)) { $bundle = Join-Path $originalWorkingDirectory $bundle }
            $bundle = [IO.Path]::GetFullPath($bundle)
        }
        if ($Action -eq 'uninstall' -and -not $confirmation -and -not $nonInteractive) {
            Add-Type -AssemblyName System.Windows.Forms
            $answer = [Windows.Forms.MessageBox]::Show(
                "卸载应用：`n$targetRoot`n`n配置、规格包、输入、输出和历史保留。安装目录内新增或修改的文件也会保留，并显示保留位置。",
                '确认卸载应用（保留数据）', [Windows.Forms.MessageBoxButtons]::YesNo, [Windows.Forms.MessageBoxIcon]::Warning)
            if ($answer -ne [Windows.Forms.DialogResult]::Yes) { exit 1 }
            $confirmation = 'UNINSTALL_APPLICATION_KEEP_DATA'
        }
        # The preparation child must finish and unload its runtime before the
        # external PowerShell/Python child begins any rename or removal.
        Set-Location -LiteralPath ([Environment]::GetFolderPath('Windows'))
        $commandArgs = @('-I', '-B', '-m', 'local_doc_output_app', 'prepare-maintenance', '--operation', $Action)
        $commandArgs += @('--target', $targetRoot)
        if ($bundle) { $commandArgs += @('--bundle', $bundle) }
        if ($confirmation) { $commandArgs += @('--confirm', $confirmation) }
        Write-Host '正在检查安装内容并准备维护环境……'
        $lines = & $python @commandArgs
        $prepareExit = $LASTEXITCODE
        if ($prepareExit -ne 0) {
            [Console]::Error.WriteLine('维护准备未完成。请根据上方原因处理；需要协助时，请把本次记录交给维护人员。')
            exit $prepareExit
        }
        $pointer = ($lines -join "`n") | ConvertFrom-Json
        $external = [IO.Path]::GetFullPath([string]$pointer.bootstrap_root)
        Write-Host '正在校验维护环境……'
        $request = Assert-Bootstrap $external ([string]$pointer.bootstrap_sha256)
        $powershell = Join-Path ([Environment]::GetFolderPath('Windows')) 'System32\WindowsPowerShell\v1.0\powershell.exe'
        if ($request.operation -ne $Action -or $request.config.app_bundle_root -ne $targetRoot) {
            throw '维护请求与本次确认的操作或应用目录不同。'
        }
        $modeArgs = @()
        if ($nonInteractive) { $modeArgs += '--non-interactive' }
        & $powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $external '维护引导.ps1') -Ticket $external -BootstrapSha $pointer.bootstrap_sha256 @modeArgs
        exit $LASTEXITCODE
    }
    $root = [IO.Path]::GetFullPath([string]$Ticket).TrimEnd('\')
    $request = Assert-Bootstrap $root ([string]$BootstrapSha)
    if (-not [string]::Equals([IO.Path]::GetFullPath($PSCommandPath), (Join-Path $root '维护引导.ps1'), [StringComparison]::OrdinalIgnoreCase)) {
        throw 'Worker bootstrap script is not the verified external copy.'
    }
    Set-Location -LiteralPath ([IO.Path]::GetDirectoryName($root))
    $commandArgs = @('-I', '-B', '-m', 'local_doc_output_app', 'maintenance-worker', '--root', $root, '--bootstrap-sha256', [string]$BootstrapSha)
    $uninstall = $request.operation -eq 'uninstall'
    $cancelBlocked = $false
    while ($true) {
        $workerArgs = $commandArgs
        if ($Cancel) { $workerArgs += '--cancel' }
        else { Write-Host $(if ($uninstall) { '正在卸载应用，文件与历史会保留……' } else { '正在安装更新，请勿关闭窗口……' }) }
        $output = & (Join-Path $root 'runtime\python.exe') @workerArgs
        $workerExit = $LASTEXITCODE
        $message = $output -join "`n"
        if ($message) { Write-Host $message }
        if ($Cancel -or -not $uninstall -or $workerExit -notin 4, 5) { break }
        $timer = [Diagnostics.Stopwatch]::StartNew()
        $hint = (Get-ExplorerHint $request.config.app_bundle_root) -join "`n"
        Write-Host ('资源管理器查询用时 {0} 毫秒。' -f $timer.ElapsedMilliseconds)
        if ($hint) { Write-Host $hint; $message += "`n$hint" }
        $retry = $false
        if (-not $nonInteractive) {
            Add-Type -AssemblyName System.Windows.Forms
            $message += "`n`n" + '处理后点“重试”继续卸载；点“取消”稍后处理。'
            $answer = [Windows.Forms.MessageBox]::Show($message, '暂时无法卸载应用',
                [Windows.Forms.MessageBoxButtons]::RetryCancel, [Windows.Forms.MessageBoxIcon]::Warning)
            $retry = $answer -eq [Windows.Forms.DialogResult]::Retry
        }
        if (-not $retry) {
            if ($workerExit -eq 5) {
                Write-Host '卸载进度已保留。解除占用后重新双击卸载入口，会继续这次卸载。'
                exit 5
            }
            $Cancel = $true
            $cancelBlocked = $true
        }
        $null = Assert-Bootstrap $root ([string]$BootstrapSha)
    }
    if ($workerExit -eq 0 -or (-not $uninstall -and $workerExit -eq 4)) {
        # Python has exited. Revalidate before deleting only this known external
        # copy. No user directory and no target suite is recursively removed here.
        $null = Assert-Bootstrap $root ([string]$BootstrapSha)
        $maintenance = [IO.Path]::GetDirectoryName($root)
        if ((Test-Path -LiteralPath (Join-Path $maintenance 'pending.json')) -or
            (Test-Path -LiteralPath (Join-Path $maintenance 'handoff.json'))) {
            throw 'Maintenance still pending; external recovery copy retained.'
        }
        Remove-CompletedBootstrap $root
        if ($Cancel) {
            Write-Host '已取消。解除占用后重新双击卸载入口即可。'
            if ($cancelBlocked) { exit 4 }
        } elseif ($workerExit -eq 0) {
            Write-Host $(if ($request.operation -eq 'uninstall') { '应用已卸载，工作数据已保留。若上方 retained_files_root 有路径，新增或修改的资料保留在该处。' } else { '更新已完成，可以启动应用。' })
        }
    } else {
        [Console]::Error.WriteLine('维护未完成。保留外置副本；请运行控制目录 maintenance\恢复维护.cmd，勿删除数据或备份。')
    }
    exit $workerExit
} catch {
    [Console]::Error.WriteLine('维护未完成：' + $_.Exception.Message)
    [Console]::Error.WriteLine('请保留本次记录；如已生成“恢复维护.cmd”，请先运行该入口。')
    exit 2
} finally {
    if ($transcribing) {
        Write-Host ('本次记录：' + $maintenanceLog)
        try { $null = Stop-Transcript } catch { }
    }
    if (-not $Ticket -and -not $nonInteractive) {
        $null = Read-Host '按 Enter 关闭窗口'
    }
}
