<#
.SYNOPSIS
    One-command build for PPT Shortcut Master.

.DESCRIPTION
    Regenerates the command catalog from tools\commands.table.txt, then builds
    the whole solution with the .NET SDK's Roslyn compiler (no Visual Studio or
    MSBuild required - see docs\IMPLEMENTATION_NOTES.md for why).

    Output lands in src\PPTShortcutMaster.AddIn\bin\<Configuration>\net48\ with
    all dependency DLLs side by side, which is what tools\register.ps1 points at.

.PARAMETER Configuration
    Release (default) or Debug.

.PARAMETER SkipCatalog
    Do not regenerate data\commands.json.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File tools\build.ps1
    powershell -ExecutionPolicy Bypass -File tools\build.ps1 -Configuration Debug
#>
[CmdletBinding()]
param(
    [ValidateSet('Release', 'Debug')]
    [string]$Configuration = 'Release',
    [switch]$SkipCatalog
)

$ErrorActionPreference = 'Stop'

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Definition
$repoRoot  = Split-Path -Parent $scriptDir
Set-Location $repoRoot

$dotnet = Get-Command dotnet -ErrorAction SilentlyContinue
if (-not $dotnet) { throw 'dotnet CLI not found on PATH. Install the .NET SDK (8.0 or later).' }

if (-not $SkipCatalog) {
    Write-Host '=== Generating command catalog ==='
    & powershell -ExecutionPolicy Bypass -File (Join-Path $scriptDir 'gen-commands.ps1')
    if ($LASTEXITCODE -ne 0) { throw 'Catalog generation failed.' }
    Write-Host ''
}

Write-Host "=== Building solution ($Configuration) ==="
& dotnet build (Join-Path $repoRoot 'PPTShortcutMaster.sln') -c $Configuration -v minimal --nologo
if ($LASTEXITCODE -ne 0) { throw 'Build failed.' }

$addInOut = Join-Path $repoRoot ("src\PPTShortcutMaster.AddIn\bin\{0}\net48" -f $Configuration)
$pocOut   = Join-Path $repoRoot ("PPTShortcutMaster.PoC\bin\{0}\net48" -f $Configuration)
$scanOut  = Join-Path $repoRoot ("tools\CommandScanner\bin\{0}\net48" -f $Configuration)

Write-Host ''
Write-Host '=== Build output ==='
Write-Host "Add-in    : $addInOut"
if (Test-Path $pocOut)  { Write-Host "PoC       : $pocOut\PPTShortcutMaster.PoC.exe" }
if (Test-Path $scanOut) { Write-Host "Scanner   : $scanOut\PPTShortcutMaster.CommandScanner.exe" }

Write-Host ''
Write-Host '=== Next steps ==='
Write-Host '  1. powershell -ExecutionPolicy Bypass -File tools\register.ps1 -Configuration ' $Configuration
Write-Host '  2. Start PowerPoint; the add-in tab (labelled in Chinese) should appear.'
Write-Host '  3. Run the scanner to validate native commands on this Office build:'
Write-Host ('     & "' + (Join-Path $scanOut 'PPTShortcutMaster.CommandScanner.exe') + '" --launch --report tools\scan-report.md')
Write-Host '  4. Check logs at %AppData%\PPTShortcutMaster\Logs'
