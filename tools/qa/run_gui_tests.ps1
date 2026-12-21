$ErrorActionPreference = 'Stop'
$node = (Get-Command node -ErrorAction Stop).Source
$script = Join-Path $PSScriptRoot 'test_webui_gui.mjs'
& $node $script
if ($LASTEXITCODE -ne 0) { throw "WebUI GUI tests failed with exit code $LASTEXITCODE" }
