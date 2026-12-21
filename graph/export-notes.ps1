<#
.SYNOPSIS
  把 OneNote 的 .one 文件批量导出为 Markdown，供 NoteRAG 索引。

.DESCRIPTION
  这是 NoteRAG 的笔记导入环节。NoteRAG 只负责"对已导出的 Markdown 提问"，
  把 OneNote 笔记变成 Markdown 这一步由本脚本完成。

  相对早期版本的三处改进：
    1. 不再依赖 Python —— 只用到 Windows 自带的 Windows PowerShell 5.1
    2. 不再写死用户名路径 —— 通过 $env:LOCALAPPDATA 定位
    3. 自动兼容中文版/英文版 Office —— 备份目录名在中文版是「备份」，
       在英文版是「Backup」，本脚本两种都会尝试

  输出目录结构与 OneNote 备份目录一致，便于对照原文：
      <安装目录>\graph\onenote_markdown\<相对子目录>\<文件名>.md
      备份根目录下的文件放在 _root 子目录中

.PARAMETER Source
  OneNote 备份目录。不指定时自动探测。

.PARAMETER OutDir
  Markdown 输出目录。不指定时默认为脚本同级的 onenote_markdown。

.EXAMPLE
  .\export-notes.ps1
  自动探测备份目录并导出。

.EXAMPLE
  .\export-notes.ps1 -Source "D:\我的OneNote备份"
  指定目录导出。

.NOTES
  若自动探测失败，通常是因为 OneNote 的"自动备份"没开启：
    在 OneNote 中打开「文件 → 选项 → 保存和备份」，
    确认「自动备份我的笔记本」已勾选，然后重新打开该笔记本触发一次备份。
#>
[CmdletBinding()]
param(
    [string]$Source,
    [string]$OutDir
)

$ErrorActionPreference = 'Stop'

# 让 PowerShell 5.1 能正确按 UTF-8 解码 export_one.exe 的标准输出（中文笔记必需）
try {
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
} catch {
    # 无控制台宿主（例如被其它程序调用）时忽略
}

$ScriptDir  = Split-Path -Parent $MyInvocation.MyCommand.Path
$InteropDir = Join-Path $ScriptDir 'interop'
$ExportExe  = Join-Path $InteropDir 'export_one.exe'

if (-not (Test-Path -LiteralPath $ExportExe)) {
    Write-Host "错误：找不到导出程序。" -ForegroundColor Red
    Write-Host "  期望路径：$ExportExe"
    Write-Host "  请确认 NoteRAG 安装完整（graph\interop\export_one.exe 应当存在）。"
    exit 2
}

if ([string]::IsNullOrEmpty($OutDir)) {
    $OutDir = Join-Path $ScriptDir 'onenote_markdown'
}

# ============================================================================
#  自动探测 OneNote 备份目录
# ============================================================================
function Find-OneNoteBackupDir {
    $base = Join-Path $env:LOCALAPPDATA 'Microsoft\OneNote'
    if (-not (Test-Path -LiteralPath $base)) { return $null }

    # 主路径：16.0（Office 2016/2019/365）、15.0（Office 2013）
    # 目录名：中文版为「备份」，英文版为「Backup」
    $versions = @('16.0', '15.0')
    $names    = @('备份', 'Backup')
    foreach ($v in $versions) {
        foreach ($n in $names) {
            $p = Join-Path $base (Join-Path $v $n)
            if (Test-Path -LiteralPath $p) { return $p }
        }
    }

    # 兜底：在版本目录下找任意一个"直接含有 .one 文件"的子目录
    foreach ($v in $versions) {
        $vp = Join-Path $base $v
        if (-not (Test-Path -LiteralPath $vp)) { continue }
        $subDirs = Get-ChildItem -LiteralPath $vp -Directory -ErrorAction SilentlyContinue
        foreach ($d in $subDirs) {
            $hit = Get-ChildItem -LiteralPath $d.FullName -Filter '*.one' -Recurse -ErrorAction SilentlyContinue |
                   Select-Object -First 1
            if ($hit) { return $d.FullName }
        }
    }
    return $null
}

if ([string]::IsNullOrEmpty($Source)) {
    $Source = Find-OneNoteBackupDir
    if ([string]::IsNullOrEmpty($Source)) {
        Write-Host "错误：未能自动找到 OneNote 备份目录。" -ForegroundColor Red
        Write-Host ""
        Write-Host "可能的原因和解决办法："
        Write-Host "  1) OneNote 的自动备份没有开启"
        Write-Host "     打开 OneNote →「文件」→「选项」→「保存和备份」，"
        Write-Host "     勾选「自动备份我的笔记本」，然后打开一次笔记本触发备份。"
        Write-Host "  2) 你的 OneNote 笔记本不在默认位置"
        Write-Host "     请改用：.\export-notes.ps1 -Source ""你的备份目录路径"""
        Write-Host ""
        Write-Host "已尝试过以下位置："
        Write-Host "  $env:LOCALAPPDATA\Microsoft\OneNote\16.0\备份"
        Write-Host "  $env:LOCALAPPDATA\Microsoft\OneNote\16.0\Backup"
        Write-Host "  $env:LOCALAPPDATA\Microsoft\OneNote\15.0\备份"
        Write-Host "  $env:LOCALAPPDATA\Microsoft\OneNote\15.0\Backup"
        exit 3
    }
}

if (-not (Test-Path -LiteralPath $Source)) {
    Write-Host "错误：指定的源目录不存在：$Source" -ForegroundColor Red
    exit 4
}

if (-not (Test-Path -LiteralPath $OutDir)) {
    New-Item -ItemType Directory -Path $OutDir -Force | Out-Null
}

Write-Host "OneNote 备份目录：$Source"
Write-Host "Markdown 输出到：$OutDir"
Write-Host ""

# ============================================================================
#  逐个导出
# ============================================================================
$srcFull = (Resolve-Path -LiteralPath $Source).Path.TrimEnd('\')
$outFull = (Resolve-Path -LiteralPath $OutDir).Path.TrimEnd('\')

$files = Get-ChildItem -LiteralPath $srcFull -Filter '*.one' -Recurse -File -ErrorAction SilentlyContinue

if (-not $files -or $files.Count -eq 0) {
    Write-Host "在源目录下没有找到任何 .one 文件。" -ForegroundColor Yellow
    Write-Host "请确认路径是否正确，以及 OneNote 是否已经完成过一次备份。"
    exit 5
}

$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$okCount   = 0
$failCount = 0
$total     = $files.Count
$index     = 0

foreach ($f in $files) {
    $index++
    $relDir = $f.DirectoryName.Substring($srcFull.Length).TrimStart('\')
    if ([string]::IsNullOrEmpty($relDir)) { $relDir = '_root' }

    $targetDir = Join-Path $outFull $relDir
    if (-not (Test-Path -LiteralPath $targetDir)) {
        New-Item -ItemType Directory -Path $targetDir -Force | Out-Null
    }
    $baseName = [System.IO.Path]::GetFileNameWithoutExtension($f.Name)
    $targetMd = Join-Path $targetDir ($baseName + '.md')

    Write-Host ("[{0}/{1}] {2}" -f $index, $total, $f.FullName)

    try {
        $content = & $ExportExe $f.FullName 2>$null
        $exitCode = $LASTEXITCODE
    } catch {
        $content = $null
        $exitCode = -1
    }

    $text = ($content | Out-String)
    if ($exitCode -eq 0 -and -not [string]::IsNullOrWhiteSpace($text)) {
        [System.IO.File]::WriteAllText($targetMd, $text, $utf8NoBom)
        Write-Host ("    [成功] {0} 字节 -> {1}" -f $text.Length, $targetMd) -ForegroundColor Green
        $okCount++
    } else {
        Write-Host ("    [失败] 退出码={0} 输出={1}" -f $exitCode, $text) -ForegroundColor Red
        $failCount++
    }
}

Write-Host ""
Write-Host ("=== 汇总：共 {0} 个 .one 文件，成功 {1}，失败 {2} ===" -f $total, $okCount, $failCount)
if ($okCount -gt 0) {
    Write-Host ""
    Write-Host "下一步：打开 NoteRAG，在「知识库」页点「一键索引」把这些笔记灌进知识库。"
}
if ($failCount -gt 0) { exit 1 }
exit 0
