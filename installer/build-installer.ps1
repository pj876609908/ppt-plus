<#
.SYNOPSIS
    Builds the PPT Shortcut Master MSI installer with WiX.

.DESCRIPTION
    Uses the WiX .NET global tool (no Visual Studio required). WiX v5 is used
    deliberately: v7 requires accepting the Open Source Maintenance Fee EULA,
    which is a licensing decision that should not be made silently by a script.

    Steps:
      1. locate wix.exe (PATH, then %USERPROFILE%\.dotnet\tools)
      2. install the matching Util + UI extensions (idempotent)
      3. build the solution
      4. compute the real assembly full name from the built DLL, so the COM
         registration in the MSI can never drift from the assembly identity
      5. wix build -> dist\PPTShortcutMaster-<version>-x64.msi

    This script is ASCII-only. Windows PowerShell 5.1 reads BOM-less .ps1 files
    using the system ANSI code page, which mis-decodes UTF-8 Chinese text.

.PARAMETER Configuration
    Release (default) or Debug.

.PARAMETER Version
    Product version, e.g. 1.0.0 (normalised to 1.0.0.0 for MSI).

.PARAMETER SkipBuild
    Reuse existing build output instead of rebuilding.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File installer\build-installer.ps1
#>
[CmdletBinding()]
param(
    [ValidateSet('Release', 'Debug')]
    [string]$Configuration = 'Release',
    [string]$Version = '2.0.3',
    [switch]$SkipBuild
)

$ErrorActionPreference = 'Stop'

$installerDir = Split-Path -Parent $MyInvocation.MyCommand.Definition
$repoRoot     = Split-Path -Parent $installerDir
Set-Location $repoRoot

# MSI product version must be major.minor.build.revision with major <= 255
$parts = $Version.Split('.')
if ($parts.Count -eq 3) { $Version = "$Version.0" }
elseif ($parts.Count -ne 4) { throw "Version must have 3 or 4 parts, got: $Version" }

# ---- 1. locate wix ----
$wix = Get-Command wix -ErrorAction SilentlyContinue
if ($wix) {
    $wixExe = $wix.Source
} else {
    $candidate = Join-Path $env:USERPROFILE '.dotnet\tools\wix.exe'
    if (Test-Path $candidate) { $wixExe = $candidate }
    else { throw 'wix not found. Install it with: dotnet tool install --global wix --version 5.0.2' }
}

$wixVersionRaw = (& $wixExe --version | Out-String).Trim()
$wixVersion = $wixVersionRaw.Split('+')[0]
Write-Host "WiX: $wixExe (version $wixVersion)"

# ---- 2. extensions ----
foreach ($ext in @('WixToolset.Util.wixext', 'WixToolset.UI.wixext')) {
    Write-Host "Ensuring extension $ext/$wixVersion ..."
    & $wixExe extension add -g "$ext/$wixVersion" 2>&1 | Out-Null
    # Already-installed is not an error
}
Write-Host ''

# ---- 3. build ----
if (-not $SkipBuild) {
    Write-Host "=== Building solution ($Configuration) ==="
    & dotnet build (Join-Path $repoRoot 'PPTShortcutMaster.sln') -c $Configuration -v minimal --nologo
    if ($LASTEXITCODE -ne 0) { throw 'Build failed.' }
    Write-Host ''
}

$addInDir   = Join-Path $repoRoot ("src\PPTShortcutMaster.AddIn\bin\{0}\net48" -f $Configuration)
$scannerDir = Join-Path $repoRoot ("tools\CommandScanner\bin\{0}\net48" -f $Configuration)
$addInDll   = Join-Path $addInDir 'PPTShortcutMaster.AddIn.dll'

if (-not (Test-Path $addInDll)) { throw "Add-in DLL not found: $addInDll (build first)" }

# ---- 4. assembly identity, taken from the actual built DLL ----
$asmName = [System.Reflection.AssemblyName]::GetAssemblyName($addInDll)
$assemblyFullName = $asmName.FullName
Write-Host "Assembly: $assemblyFullName"

if ($assemblyFullName -notlike '*PublicKeyToken=null*') {
    Write-Warning 'Assembly is strong-named. The MSI registers it via CodeBase, not the GAC; that still works, but a GAC install would be more robust.'
}

# ---- 5. build the MSI ----
$distDir = Join-Path $repoRoot 'dist'
if (-not (Test-Path $distDir)) { New-Item -ItemType Directory -Path $distDir | Out-Null }
$msiPath = Join-Path $distDir ("PPTShortcutMaster-{0}-x64.msi" -f $Version)

$catalog = Join-Path $repoRoot 'data\commands.json'
if (-not (Test-Path $catalog)) {
    throw "data\commands.json not found. Run tools\gen-commands.ps1 first."
}

Write-Host ''
Write-Host '=== Building MSI ==='
& $wixExe build (Join-Path $installerDir 'PPTShortcutMaster.wxs') `
    -arch x64 `
    -ext WixToolset.Util.wixext `
    -ext WixToolset.UI.wixext `
    -d "ProductVersion=$Version" `
    -d "AddInDir=$addInDir" `
    -d "ScannerDir=$scannerDir" `
    -d "InstallerDir=$installerDir" `
    -d "RepoRoot=$repoRoot" `
    -d "ProgId=PPTShortcutMaster.Connect" `
    -d "ClassGuid={7C4E1A2B-9D3F-4B6A-8E5C-2A1F0D6B4C31}" `
    -d "ClassName=PPTShortcutMaster.AddIn.Connect" `
    -d "AssemblyFullName=$assemblyFullName" `
    -out $msiPath

if ($LASTEXITCODE -ne 0) { throw "wix build failed (exit $LASTEXITCODE)." }

$size = (Get-Item $msiPath).Length
Write-Host ''
Write-Host "Installer built: $msiPath ($([math]::Round($size/1KB,1)) KB)"
Write-Host ''
Write-Host "Install  : msiexec /i `"$msiPath`""
Write-Host "Silent   : msiexec /i `"$msiPath`" /qn"
Write-Host "Uninstall: msiexec /x `"$msiPath`""
Write-Host ''
Write-Host 'Requires elevation (per-machine install into Program Files).'
Write-Host 'Covers 32-bit and 64-bit Office on 64-bit Windows: the CLSID is written into'
Write-Host 'both registry views (RegClsid + RegClsid32), and the assembly is AnyCPU.'
Write-Host 'Not for 32-bit Windows - that needs a separate -arch x86 package.'
Write-Host 'PowerPoint is closed via Restart Manager if it'
Write-Host 'locks a file being replaced (upgrade scenario); a fresh install is silent.'
Write-Host 'The .wixpdb next to the MSI holds installer debug info - keep it if you need'
Write-Host 'to diagnose a failed install, do not ship it.'
