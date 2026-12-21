$ErrorActionPreference = 'Stop'
$repo = (Resolve-Path (Join-Path $PSScriptRoot '..\..')).Path
$temp = Join-Path ([System.IO.Path]::GetTempPath()) ('NoteRAG-ServiceCheck-' + [Guid]::NewGuid().ToString('N'))
$csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
New-Item -ItemType Directory -Path $temp | Out-Null
try {
    $sources = @(
        (Join-Path $repo 'noterag\NoteRAG.App\SettingsStore.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\ChatModels.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\IngestModels.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\SseChatClient.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\WeknoraClient.cs'),
        (Join-Path $PSScriptRoot '_check_chat_service.cs')
    )
    & $csc -nologo -target:exe -codepage:65001 "-out:$temp\ServiceCheck.exe" `
        '-r:System.Runtime.Serialization.dll' '-r:System.Security.dll' @sources
    if ($LASTEXITCODE -ne 0) { throw "Service check compilation failed: $LASTEXITCODE" }
    & (Join-Path $temp 'ServiceCheck.exe')
    if ($LASTEXITCODE -ne 0) { throw "Configured chat service check failed: $LASTEXITCODE" }
}
finally {
    Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue
}
