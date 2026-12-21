$ErrorActionPreference = 'Stop'
$repo = (Resolve-Path (Join-Path $PSScriptRoot '..\..')).Path

Write-Host '=== [1/3] Building NoteRAG.exe & NoteRAG.Connect.dll ==='
Stop-Process -Name 'NoteRAG' -Force -ErrorAction SilentlyContinue
& (Join-Path $repo 'noterag\build.ps1')
if ($LASTEXITCODE -ne 0) { throw "Build failed: $LASTEXITCODE" }

Write-Host '=== [2/3] Running C# Core + Mock-LLM SSE Tests ==='
& (Join-Path $repo 'tools\qa\run_core_tests.ps1')
if ($LASTEXITCODE -ne 0) { throw "Core tests failed: $LASTEXITCODE" }

Write-Host '=== [3/3] Running Headless Edge WebView2 GUI Tests ==='
& (Join-Path $repo 'tools\qa\run_gui_tests.ps1')
if ($LASTEXITCODE -ne 0) { throw "GUI tests failed: $LASTEXITCODE" }

Write-Host 'ALL_QA_GATES_PASSED=OK'
