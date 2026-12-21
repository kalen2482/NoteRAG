$ErrorActionPreference = 'Stop'
$csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$out = 'D:\NoteRAG\tools\qa\send_ask.exe'
Get-Process -Name send_ask -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
& $csc '-nologo' '-target:exe' '-codepage:65001' "-out:$out" '-r:System.Drawing.dll' '-r:System.Windows.Forms.dll' 'D:\NoteRAG\tools\qa\send_ask.cs'
if ($LASTEXITCODE -ne 0) { throw "csc failed: $LASTEXITCODE" }
Write-Host ("built " + $out)
