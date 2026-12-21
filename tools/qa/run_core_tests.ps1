$ErrorActionPreference = 'Stop'
$repo = (Resolve-Path (Join-Path $PSScriptRoot '..\..')).Path
$temp = Join-Path ([System.IO.Path]::GetTempPath()) ('NoteRAG-CoreTests-' + [Guid]::NewGuid().ToString('N'))
$csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
New-Item -ItemType Directory -Path $temp | Out-Null
try {
    $sources = @(
        (Join-Path $repo 'noterag\NoteRAG.App\SettingsStore.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\StateStore.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\ChatModels.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\ChatHistoryStore.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\IngestModels.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\SseChatClient.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\OneNoteInterop.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\OneNotePageMap.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\OneNoteBridgeService.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\OneNoteComService.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\OneNoteDockTracker.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\CodeSyntaxHighlighter.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\LatexMathRenderer.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\MermaidDiagramRenderer.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\OneNoteSelectionEditor.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\LiveMarkdownEngine.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\SourceResolver.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\WeknoraClient.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\MarkdownToHtml.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\IngestService.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\PathResolver.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\EngineManager.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\LocalEmbeddingSetup.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\OneNoteAddinHealth.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\DiagnosticsExporter.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\UpdateService.cs'),
        (Join-Path $repo 'noterag\NoteRAG.App\KnowledgeStats.cs'),
        (Join-Path $PSScriptRoot '_test_core.cs')
    )
    & $csc -nologo -target:exe -codepage:65001 "-out:$temp\CoreTests.exe" `
        '-r:System.Runtime.Serialization.dll' '-r:System.Security.dll' '-r:System.Windows.Forms.dll' '-r:System.Drawing.dll' '-r:CustomMarshalers.dll' '-r:System.IO.Compression.dll' '-r:System.IO.Compression.FileSystem.dll' '-r:System.Web.Extensions.dll' @sources
    if ($LASTEXITCODE -ne 0) { throw "Test harness compilation failed: $LASTEXITCODE" }
    & (Join-Path $temp 'CoreTests.exe')
    if ($LASTEXITCODE -ne 0) { throw "Core tests failed: $LASTEXITCODE" }
}
finally {
    Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue
}
