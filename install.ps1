<#
.SYNOPSIS
    One-step Windows setup for biovia-draw-mcp:
    1. Builds bin\BioviaEngine.exe against your locally installed BIOVIA Draw assemblies.
    2. Runs a health check.
    3. Prints ready-to-paste MCP client configuration snippets (Antigravity, Codex CLI, Claude Desktop, Cursor).
    4. Optionally registers the server directly in OpenAI Codex CLI (-ConfigureCodex).
#>
param(
    [switch]$ConfigureCodex
)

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

if ($ConfigureCodex) {
    Write-Host "`n=== Registering in OpenAI Codex CLI (%USERPROFILE%\.codex\config.toml) ===" -ForegroundColor Cyan
    $codexDir = Join-Path $env:USERPROFILE '.codex'
    $codexToml = Join-Path $codexDir 'config.toml'
    New-Item -ItemType Directory -Force -Path $codexDir | Out-Null
    $existing = if (Test-Path $codexToml) { Get-Content $codexToml -Raw -Encoding UTF8 } else { "" }
    if ($existing -match '(?m)^\[mcp_servers\.biovia-draw\]') {
        Write-Host "Entry [mcp_servers.biovia-draw] already exists in $codexToml" -ForegroundColor Yellow
    } else {
        $block = @"

[mcp_servers.biovia-draw]
command = "$pyFwd"
args = [
  "-u",
  "$serverPy"
]
startup_timeout_sec = 30
tool_timeout_sec = 180
"@
        Add-Content -Path $codexToml -Value $block -Encoding UTF8
        Write-Host "Added [mcp_servers.biovia-draw] to $codexToml" -ForegroundColor Green
    }
}

Write-Host "`n=== [3/3] Client configuration snippets ===" -ForegroundColor Green
Write-Host "`n--- Antigravity / Claude Desktop / Cursor (JSON) ---" -ForegroundColor Cyan
@"
{
  "mcpServers": {
    "biovia-draw": {
      "command": "$pyFwd",
      "args": [
        "-u",
        "$serverPy"
      ]
    }
  }
}
"@ | Write-Host

Write-Host "`n--- OpenAI Codex CLI (%USERPROFILE%\.codex\config.toml) ---" -ForegroundColor Cyan
@"
[mcp_servers.biovia-draw]
command = "$pyFwd"
args = [
  "-u",
  "$serverPy"
]
startup_timeout_sec = 30
tool_timeout_sec = 180
"@ | Write-Host

Write-Host "`nOr run via Codex CLI:" -ForegroundColor DarkGray
Write-Host "  codex mcp add biovia-draw -- `"$pyFwd`" -u `"$serverPy`"" -ForegroundColor DarkGray
