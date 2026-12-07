<#
.SYNOPSIS
    Generates data/commands.json from tools/commands.table.txt

.DESCRIPTION
    This script is intentionally ASCII-only. All Chinese text lives in
    tools/commands.table.txt, which is read with an explicit UTF-8 encoding.

    Why: Windows PowerShell 5.1 reads .ps1 files without a BOM using the system
    ANSI code page. On a zh-CN system that is GBK, whose trail-byte range
    includes 0x7C ('|'). A UTF-8 Chinese character immediately followed by the
    '|' delimiter can therefore be decoded as a single GBK character, silently
    eating the delimiter. Keeping non-ASCII out of the script removes the whole
    class of failure and keeps the frequently-edited catalog as pure data.

    Catalog semantics (see plan section 5):
      - Interop / Custom / Composite commands are implemented by this add-in
        against the PowerPoint object model, so availability = Verified.
      - Mso commands call CommandBars.ExecuteMso with an idMso. There is no
        public API to enumerate idMso values at runtime, so each entry carries
        a list of candidate spellings and starts as Unverified.
        tools/CommandScanner probes them against the user's actual Office build
        and writes the result to
        %AppData%\PPTShortcutMaster\Database\verification.json, which
        CommandRegistry.MergeOverrides applies at runtime.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File tools\gen-commands.ps1
#>
[CmdletBinding()]
param(
    [string]$TableFile = '',
    [string]$OutFile = ''
)

$ErrorActionPreference = 'Stop'

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Definition
if ([string]::IsNullOrWhiteSpace($scriptDir)) { $scriptDir = (Get-Location).Path }
$repoRoot = Split-Path -Parent $scriptDir

if ([string]::IsNullOrWhiteSpace($TableFile)) { $TableFile = Join-Path $scriptDir 'commands.table.txt' }
if ([string]::IsNullOrWhiteSpace($OutFile))   { $OutFile   = Join-Path $repoRoot 'data\commands.json' }

if (-not (Test-Path $TableFile)) { throw "Table file not found: $TableFile" }

$utf8 = New-Object System.Text.UTF8Encoding($false)
$lines = [System.IO.File]::ReadAllLines($TableFile, $utf8)

function Esc([string]$s) {
    if ($null -eq $s) { return '' }
    $t = $s.Replace('\', '\\').Replace('"', '\"')
    $t = $t.Replace("`r", '').Replace("`n", ' ').Replace("`t", ' ')
    return $t
}

$comments  = New-Object System.Collections.ArrayList
$commands  = New-Object System.Collections.ArrayList
$stats     = @{ Interop = 0; Mso = 0; Composite = 0; Custom = 0 }
$categories = New-Object System.Collections.ArrayList
$lineNo = 0

foreach ($raw in $lines) {
    $lineNo++
    $line = $raw.TrimEnd()
    if ($line.Trim().Length -eq 0) { continue }

    if ($line.StartsWith('#')) {
        [void]$comments.Add($line.Substring(1).Trim())
        continue
    }

    $f = $line -split '\|'
    if ($f.Count -lt 10) {
        throw ("Line {0}: expected 10 '|'-separated fields, got {1}.`n  {2}" -f $lineNo, $f.Count, $line)
    }

    $id    = $f[0].Trim()
    $zh    = $f[1].Trim()
    $en    = $f[2].Trim()
    $cat   = $f[3].Trim()
    $type  = $f[4].Trim()
    $cands = $f[5].Trim()
    $ctx   = $f[6].Trim()
    $min   = $f[7].Trim()
    $max   = $f[8].Trim()
    $kw    = $f[9].Trim()

    if ($id.Length -eq 0) { throw "Line $lineNo : empty id" }
    if ($categories.IndexOf($cat) -lt 0) { [void]$categories.Add($cat) }

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine('    {')
    [void]$sb.AppendLine('      "id": "' + (Esc $id) + '",')
    [void]$sb.AppendLine('      "name": "' + (Esc $zh) + '",')
    [void]$sb.AppendLine('      "nameEn": "' + (Esc $en) + '",')
    [void]$sb.AppendLine('      "category": "' + (Esc $cat) + '",')
    [void]$sb.AppendLine('      "executionType": "' + (Esc $type) + '",')

    switch ($type) {
        'Mso' {
            $list = @()
            if ($cands.Length -gt 0) {
                $list = @($cands -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
            }
            if ($list.Count -eq 0) { throw "Line $lineNo : Mso command '$id' has no idMso candidates" }
            [void]$sb.AppendLine('      "commandId": "' + (Esc $list[0]) + '",')
            # plan section 5.2: never claim Verified without an actual run
            [void]$sb.AppendLine('      "availability": "Unverified",')
            $candJson = ($list | ForEach-Object { '"' + (Esc $_) + '"' }) -join ', '
            [void]$sb.AppendLine('      "idMsoCandidates": [' + $candJson + '],')
        }
        'Composite' {
            [void]$sb.AppendLine('      "commandId": null,')
            [void]$sb.AppendLine('      "availability": "Verified",')
            if ($id -eq 'center_on_slide') {
                [void]$sb.AppendLine('      "subCommands": ["center_on_slide_horizontal", "center_on_slide_vertical"],')
            }
        }
        default {
            # Interop / Custom: implemented by this add-in, behaviour is under our control
            [void]$sb.AppendLine('      "commandId": null,')
            [void]$sb.AppendLine('      "availability": "Verified",')
        }
    }

    if ($ctx.Length -gt 0) {
        $ctxList = @($ctx -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        $ctxJson = ($ctxList | ForEach-Object { '"' + (Esc $_) + '"' }) -join ', '
        [void]$sb.AppendLine('      "contexts": [' + $ctxJson + '],')
    } else {
        [void]$sb.AppendLine('      "contexts": ["Any"],')
    }

    if ($min.Length -gt 0) { [void]$sb.AppendLine('      "minShapeCount": ' + $min + ',') }
    if ($max.Length -gt 0) { [void]$sb.AppendLine('      "maxShapeCount": ' + $max + ',') }
    [void]$sb.AppendLine('      "keywords": "' + (Esc $kw) + '",')
    [void]$sb.AppendLine('      "description": "' + (Esc $en) + '"')
    [void]$sb.Append('    }')

    [void]$commands.Add($sb.ToString())
    if ($stats.ContainsKey($type)) { $stats[$type]++ } else { $stats[$type] = 1 }
}

if ($commands.Count -eq 0) { throw 'No command rows parsed - check the table file.' }

# duplicate id check
$seen = @{}
foreach ($cmdText in $commands) {
    if ($cmdText -match '"id":\s*"([^"]+)"') {
        $cid = $Matches[1]
        if ($seen.ContainsKey($cid)) { throw "Duplicate command id: $cid" }
        $seen[$cid] = $true
    }
}

$hb = New-Object System.Text.StringBuilder
[void]$hb.AppendLine('{')
[void]$hb.AppendLine('  "_comment": [')
for ($i = 0; $i -lt $comments.Count; $i++) {
    $sep = if ($i -eq $comments.Count - 1) { '' } else { ',' }
    [void]$hb.AppendLine('    "' + (Esc $comments[$i]) + '"' + $sep)
}
[void]$hb.AppendLine('  ],')
[void]$hb.AppendLine('  "version": 1,')
[void]$hb.AppendLine('  "generatedBy": "tools/gen-commands.ps1",')
[void]$hb.AppendLine('  "generatedAtUtc": "' + (Get-Date).ToUniversalTime().ToString('o') + '",')
[void]$hb.AppendLine('  "categories": [' + (($categories | ForEach-Object { '"' + (Esc $_) + '"' }) -join ', ') + '],')
[void]$hb.AppendLine('  "commands": [')
[void]$hb.AppendLine(($commands -join ",`r`n"))
[void]$hb.AppendLine('  ]')
[void]$hb.Append('}')

$outPath = [System.IO.Path]::GetFullPath($OutFile)
$outDir  = [System.IO.Path]::GetDirectoryName($outPath)
if (-not (Test-Path $outDir)) { New-Item -ItemType Directory -Force -Path $outDir | Out-Null }
[System.IO.File]::WriteAllText($outPath, $hb.ToString(), $utf8)

# validate that what we wrote parses as JSON
Add-Type -AssemblyName System.Web.Extensions
$ser = New-Object System.Web.Script.Serialization.JavaScriptSerializer
$ser.MaxJsonLength = [int]::MaxValue
try {
    $null = $ser.DeserializeObject([System.IO.File]::ReadAllText($outPath, $utf8))
} catch {
    throw "Generated JSON failed validation: $($_.Exception.Message)"
}

$verified = $stats['Interop'] + $stats['Custom'] + $stats['Composite']
Write-Host "Wrote: $outPath"
Write-Host ("  total commands : {0}" -f $commands.Count)
Write-Host ("  categories     : {0}" -f $categories.Count)
Write-Host ("  Verified       : {0}  (Interop {1} + Custom {2} + Composite {3})" -f $verified, $stats['Interop'], $stats['Custom'], $stats['Composite'])
Write-Host ("  Unverified Mso : {0}  (probe with tools/CommandScanner)" -f $stats['Mso'])
