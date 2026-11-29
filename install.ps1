<#
.SYNOPSIS
    One-step Windows setup for biovia-draw-mcp:
    1. Builds bin\BioviaEngine.exe against your locally installed BIOVIA Draw assemblies.
    2. Runs a health check.
    3. Prints ready-to-paste MCP client configuration snippets.
#>
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path

Write-Host "=== [1/3] Building BioviaEngine.exe ===" -ForegroundColor Cyan
& powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root 'build.ps1')

Write-Host "`n=== [2/3] Running BIOVIA Draw health check ===" -ForegroundColor Cyan
$engine = Join-Path $root 'bin\BioviaEngine.exe'
$health = & $engine health
Write-Host $health

$python = (Get-Command python -ErrorAction SilentlyContinue).Source
if (-not $python) { $python = "python" }
$serverPy = (Join-Path $root 'server.py') -replace '\\', '/'
$pyFwd = $python -replace '\\', '/'

Write-Host "`n=== [3/3] Add this entry to your MCP client config ===" -ForegroundColor Green
@"
{
  "mcpServers": {
    "biovia-draw": {
      "command": "$pyFwd",
      "args": [
        "$serverPy"
      ]
    }
  }
}
"@ | Write-Host
