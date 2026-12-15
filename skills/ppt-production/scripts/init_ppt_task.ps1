# Initialize or resume a PPT revision in the current project's tmp folder.
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidateLength(1, 100)]
    [ValidatePattern('^[\p{L}\p{M}\p{N}_-][\p{L}\p{M}\p{N} _.-]*$')]
    [string]$TaskName,
    [string]$SourcePptx,
    [ValidateRange(1, 2147483647)]
    [int[]]$TargetPages,
    [ValidateSet('powerpoint', 'wps', 'soffice')]
    [string]$Engine
)

$ErrorActionPreference = 'Stop'
if ($TaskName -match '[. ]$' -or $TaskName -match '^(CON|PRN|AUX|NUL|COM[0-9¹²³]|LPT[0-9¹²³])(\.|$)') {
    throw 'TaskName must be a valid directory name without a trailing space or period.'
}

function Assert-LocalItem([string]$Path) {
    $item = Get-Item -LiteralPath $Path -Force -ErrorAction SilentlyContinue
    if ($item -and ($item.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
        throw "Linked files and directories are not supported here: $Path"
    }
}

$root = (Get-Location).ProviderPath
$rootPrefix = $root.TrimEnd('\', '/') + [IO.Path]::DirectorySeparatorChar
$comparison = if ($IsWindows) { [StringComparison]::OrdinalIgnoreCase } else { [StringComparison]::Ordinal }
$tmpDir = Join-Path $root 'tmp'
$taskDir = Join-Path $tmpDir $TaskName
$handoffPath = Join-Path $taskDir 'handoff.md'
Assert-LocalItem $tmpDir
Assert-LocalItem $taskDir
Assert-LocalItem $handoffPath
if ([IO.File]::Exists($handoffPath)) {
    Write-Output $handoffPath
    return
}

if (-not $SourcePptx -or -not $TargetPages -or -not $Engine) {
    throw 'A new task requires SourcePptx, TargetPages, and Engine.'
}
$source = Get-Item -LiteralPath $SourcePptx -Force
if ($source.PSIsContainer -or $source.Extension -ne '.pptx' -or
    -not $source.FullName.StartsWith($rootPrefix, $comparison)) {
    throw 'SourcePptx must be a PPTX file inside the current project.'
}
for ($part = $source; $part -and -not $part.FullName.Equals($root, $comparison); ) {
    Assert-LocalItem $part.FullName
    $part = if ($part.PSIsContainer) { $part.Parent } else { $part.Directory }
}

[void][IO.Directory]::CreateDirectory($taskDir)
$lockPath = Join-Path $taskDir '.init.lock'
Assert-LocalItem $lockPath
$lock = [IO.File]::Open($lockPath, 'OpenOrCreate', 'Write', 'None')
try {
    Assert-LocalItem $handoffPath
    if ([IO.File]::Exists($handoffPath)) {
        Write-Output $handoffPath
        return
    }

    foreach ($name in 'backup', 'render-target', 'render-final', 'audit') {
        $directory = Join-Path $taskDir $name
        Assert-LocalItem $directory
        [void][IO.Directory]::CreateDirectory($directory)
    }

    $hash = (Get-FileHash -LiteralPath $source.FullName -Algorithm SHA256).Hash
    $backupRelative = "backup/$($source.BaseName).before-edit-$($hash.Substring(0, 12)).pptx"
    $backup = Join-Path $taskDir $backupRelative
    Assert-LocalItem $backup
    if (-not [IO.File]::Exists($backup)) {
        $partialBackup = Join-Path $taskDir ('.backup-' + [guid]::NewGuid().ToString('N') + '.tmp')
        try {
            [IO.File]::Copy($source.FullName, $partialBackup)
            if ((Get-FileHash -LiteralPath $partialBackup -Algorithm SHA256).Hash -ne $hash) {
                throw 'The source changed during backup. Retry with a stable version.'
            }
            [IO.File]::Move($partialBackup, $backup)
        } finally {
            [IO.File]::Delete($partialBackup)
        }
    } elseif ((Get-FileHash -LiteralPath $backup -Algorithm SHA256).Hash -ne $hash) {
        throw 'The existing backup does not match the current source.'
    }

    $pages = ($TargetPages | Sort-Object -Unique) -join ', '
    $sourceRelative = [IO.Path]::GetRelativePath($root, $source.FullName)
    $handoff = @"
# PPT 任务交接

以下源文件路径相对于项目根目录，备份路径相对于本任务目录。

- 源文件：$sourceRelative
- 源文件 SHA-256：$hash
- 当前 PPTX / 版本：
- 目标页（从 1 开始）：$pages
- 目标对象与修改内容：
- 修改前备份：$backupRelative
- 导出引擎：$Engine
- 最终 PPTX / PDF 路径：
- 验收记录（已打开检查的页、沿用既有验收的页及依据）：
- 已完成：已初始化并校验修改前备份。
- 待完成：
"@
    $partialHandoff = Join-Path $taskDir ('.handoff-' + [guid]::NewGuid().ToString('N') + '.tmp')
    try {
        [IO.File]::WriteAllText($partialHandoff, $handoff + [Environment]::NewLine, [Text.UTF8Encoding]::new($false))
        [IO.File]::Move($partialHandoff, $handoffPath)
    } finally {
        [IO.File]::Delete($partialHandoff)
    }
    Write-Output $handoffPath
} finally {
    $lock.Dispose()
}
