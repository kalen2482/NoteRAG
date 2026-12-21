$ErrorActionPreference = 'Stop'
$root = 'D:\NoteRAG\noterag\NoteRAG.App'
$csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$out = 'D:\NoteRAG\tools\qa\layout_probe.exe'
$src = @(
    'D:\NoteRAG\tools\qa\layout_probe.cs',
    (Join-Path $root 'Theme.cs'),
    (Join-Path $root 'ChatModels.cs'),
    (Join-Path $root 'SourceResolver.cs'),
    (Join-Path $root 'Ui\CardPanel.cs'),
    (Join-Path $root 'Ui\ChatBubble.cs'),
    (Join-Path $root 'Ui\Markdown.cs'),
    (Join-Path $root 'Ui\ScrollPanel.cs')
)
Push-Location $root
try {
    & $csc '-nologo' '-target:winexe' '-codepage:65001' "-out:$out" '-r:System.Drawing.dll' '-r:System.Windows.Forms.dll' $src
    if ($LASTEXITCODE -ne 0) { throw "csc failed: $LASTEXITCODE" }
}
finally { Pop-Location }
Write-Host ("built " + $out)
