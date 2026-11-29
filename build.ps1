<#
.SYNOPSIS
    Compiles BioviaEngine.exe against the locally installed BIOVIA Draw .NET GAC assemblies.
    Supports BIOVIA Draw 2020-2026+ automatically without hardcoded versions.
#>
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$binDir = Join-Path $root 'bin'
New-Item -ItemType Directory -Force -Path $binDir | Out-Null

$csc = 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (-not (Test-Path $csc)) {
    throw ".NET Framework 4.x 64-bit compiler not found at $csc"
}

$gacRoots = @(
    'C:\Windows\Microsoft.NET\assembly\GAC_64',
    'C:\Windows\Microsoft.NET\assembly\GAC_MSIL'
)

function Find-BioviaAssembly([string]$asmName) {
    foreach ($gac in $gacRoots) {
        $dir = Join-Path $gac $asmName
        if (Test-Path $dir) {
            $dll = Get-ChildItem $dir -Recurse -Filter "$asmName.dll" -ErrorAction SilentlyContinue |
                Sort-Object FullName -Descending |
                Select-Object -First 1
            if ($dll) { return $dll.FullName }
        }
    }
    return $null
}

$foundation = Find-BioviaAssembly 'MDL.Draw.Foundation'
$renderer   = Find-BioviaAssembly 'MDL.Draw.Renderer'
$clipboard  = Find-BioviaAssembly 'MDL.Draw.Clipboard'

if (-not $foundation -or -not $renderer -or -not $clipboard) {
    throw "BIOVIA Draw .NET assemblies (MDL.Draw.Foundation/Renderer/Clipboard) were not found in Windows GAC. Please install BIOVIA Draw first."
}

Write-Host "Using BIOVIA Draw assemblies:"
Write-Host "  $foundation"
Write-Host "  $renderer"
Write-Host "  $clipboard"

& $csc /nologo /optimize+ /platform:x64 /target:exe `
    "/out:$binDir\BioviaEngine.exe" `
    /r:System.Drawing.dll /r:System.Xml.dll /r:System.Web.Extensions.dll /r:Microsoft.CSharp.dll `
    "/r:$foundation" "/r:$renderer" "/r:$clipboard" `
    "$root\engine\BioviaEngine.cs"

if ($LASTEXITCODE -ne 0) {
    throw "Compilation failed with exit code $LASTEXITCODE"
}

Write-Host "Built $binDir\BioviaEngine.exe successfully."
