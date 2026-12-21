param([string]$Out = 'IndexHarness.exe')

$root = 'D:\NoteRAG'
$app = Join-Path $root 'noterag\NoteRAG.App'
$assets = Join-Path $root 'assets\out'
$csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'

$src = @(
  'ChatModels.cs','SseChatClient.cs','IngestModels.cs','KnowledgeStats.cs',
  'SettingsStore.cs','StateStore.cs','PathResolver.cs','EngineManager.cs','WeknoraClient.cs',
  'IngestService.cs','LocalEmbeddingSetup.cs',
  (Join-Path $root 'tools\qa\index_harness.cs')
)

Push-Location $app
try {
  & $csc -nologo -target:exe -codepage:65001 "-out:$Out" `
    -r:System.Security.dll -r:System.Web.Extensions.dll -r:System.IO.Compression.dll -r:System.IO.Compression.FileSystem.dll `
    "-win32icon:$(Join-Path $assets 'noterag.ico')" @src
  if ($LASTEXITCODE -ne 0) { throw "csc failed $LASTEXITCODE" }
  Write-Host "built $Out"
}
finally { Pop-Location }
