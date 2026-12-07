<#
.SYNOPSIS
    Dumps the interesting tables out of a built MSI, so the package can be
    verified without installing it.

.DESCRIPTION
    Reading the MSI database is read-only and needs no elevation, which makes it
    the only way to check the package in an environment where an actual install
    is not possible. The tables that matter most here are Registry (the COM
    activation keys - a wrong CodeBase means PowerPoint silently fails to load
    the add-in) and LaunchCondition (a condition referencing an undefined
    property evaluates false and blocks every install, forever).

    WindowsInstaller COM objects are awkward from PowerShell: Record.FieldCount
    comes back empty through a direct member access and needs InvokeMember, and
    Record has no Close method at all (calling one raises DISP_E_UNKNOWNNAME).
    Everything else works with ordinary member access.

    This script is ASCII-only (see build-installer.ps1 for why).

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File installer\inspect-msi.ps1
.EXAMPLE
    powershell -ExecutionPolicy Bypass -File installer\inspect-msi.ps1 -Path dist\foo.msi
#>
[CmdletBinding()]
param(
    [string]$Path
)

$ErrorActionPreference = 'Stop'

if (-not $Path) {
    $here = Split-Path -Parent $MyInvocation.MyCommand.Definition
    $dist = Join-Path (Split-Path -Parent $here) 'dist'
    $found = @(Get-ChildItem -Path $dist -Filter '*.msi' -ErrorAction SilentlyContinue |
               Sort-Object LastWriteTime -Descending)
    if ($found.Count -eq 0) { throw "No .msi found in $dist" }
    $Path = $found[0].FullName
}
$Path = (Resolve-Path $Path).Path

$getProperty = [System.Reflection.BindingFlags]::GetProperty
$tick = [char]96   # MSI SQL quotes reserved identifiers with a backtick

# Record.FieldCount is the one member PowerShell cannot reach directly (it comes
# back empty); everything else - OpenDatabase, OpenView, Execute, Fetch,
# StringData(i) - works through normal COM member access. Note that Record has
# NO Close method; calling one raises DISP_E_UNKNOWNNAME.
function Get-FieldCount($rec) {
    return $rec.GetType().InvokeMember('FieldCount', $getProperty, $null, $rec, $null)
}

$installer = New-Object -ComObject WindowsInstaller.Installer
$db = $installer.OpenDatabase($Path, 0)

$script:Db = $db
function Get-Rows($sql) {
    $view = $script:Db.OpenView($sql)
    # Execute/Close are void COM methods, but PowerShell still emits a null for
    # them - which would prepend blank rows to the result. Swallow both.
    [void]$view.Execute()
    $list = New-Object System.Collections.Generic.List[string]
    while ($true) {
        $rec = $view.Fetch()
        if ($null -eq $rec) { break }
        $count = Get-FieldCount $rec
        $vals = @()
        for ($i = 1; $i -le $count; $i++) { $vals += , $rec.StringData($i) }
        $list.Add(($vals -join ' | '))
    }
    [void]$view.Close()
    return $list
}

# MSI SQL has no SELECT *, and bare identifiers such as Key or Type are reserved
# words. Read the real column list from _Columns and backtick-quote every name,
# so any table can be dumped without guessing at its schema.
function Get-Columns($table) {
    # _Columns' own first column is named Table, which is reserved, so every
    # identifier here has to be backtick-quoted too.
    $rows = Get-Rows "SELECT ${tick}Name${tick} FROM _Columns WHERE ${tick}Table${tick} = '$table' ORDER BY ${tick}Number${tick}"
    return @($rows | Where-Object { $_ -and $_.Trim().Length -gt 0 })
}

function Get-TableNames {
    # Database.Tables is not exposed over IDispatch; the _Tables pseudo-table is
    $rows = Get-Rows 'SELECT Name FROM _Tables'
    return @($rows | Where-Object { $_ -and $_.Trim().Length -gt 0 })
}

Write-Host "MSI: $Path"
$fi = Get-Item $Path
Write-Host ("Size: {0:N0} KB   Modified: {1}" -f ($fi.Length / 1KB), $fi.LastWriteTime)
Write-Host ''

$tables = Get-TableNames

function Show-Section($title, $sql) {
    Write-Host "===== $title ====="
    try {
        $rows = Get-Rows $sql
        if (-not $rows -or $rows.Count -eq 0) { Write-Host '  (empty)' }
        else { $rows | ForEach-Object { Write-Host "  $_" } }
    } catch {
        Write-Host "  query failed: $($_.Exception.Message)"
    }
    Write-Host ''
}

function Show-Table($name) {
    if ($tables -notcontains $name) {
        Write-Host "===== $name ===== (absent)"
        Write-Host ''
        return
    }
    try {
        $cols = Get-Columns $name
        $quoted = ($cols | ForEach-Object { $tick + $_ + $tick }) -join ', '
        Show-Section $name "SELECT $quoted FROM $name"
    } catch {
        Write-Host "===== $name ====="
        Write-Host "  could not read columns: $($_.Exception.Message)"
        Write-Host ''
    }
}

Show-Table 'Property'
Show-Table 'LaunchCondition'
Show-Table 'AppSearch'
Show-Table 'RegLocator'
Show-Table 'Signature'
Show-Table 'Upgrade'
Show-Table 'Directory'
Show-Table 'File'
Show-Table 'Component'
Show-Table 'Registry'
Show-Table 'RemoveFolder'
Show-Table 'RemoveFile'
Show-Table 'Feature'
Show-Table 'Media'
Show-Table 'Wix4CloseApplication'
Show-Table 'CustomAction'
Show-Table 'InstallExecuteSequence'

Write-Host '===== All tables ====='
Write-Host ("  " + ($tables -join ', '))
