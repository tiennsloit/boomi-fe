"use strict";
// The files that travel inside a bundle and run on the customer's Windows
// machine. No Node.js needed there: apply.cmd calls PowerShell, which ships
// with Windows 11. Kept ASCII-only so Windows PowerShell 5.1 reads it correctly.

const APPLY_PS1 = String.raw`param(
    [string]$Target,
    [switch]$DryRun
)
$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$manifest = Get-Content -Raw -Path (Join-Path $here 'manifest.json') | ConvertFrom-Json
$latin = [Text.Encoding]::GetEncoding(28591)

# Hash of a file with CRLF treated as LF, so a customer copy that only differs
# by line endings counts as the same.
function Get-LfHash([string]$path) {
    $text = $latin.GetString([IO.File]::ReadAllBytes($path)).Replace("` + "`r`n" + String.raw`", "` + "`n" + String.raw`")
    $sha = [Security.Cryptography.SHA256]::Create()
    return (($sha.ComputeHash($latin.GetBytes($text)) | ForEach-Object { $_.ToString('x2') }) -join '')
}

# Names of the variables in an env file that have a value. Values are never read out.
function Get-EnvKeys([string]$path) {
    $set = @{}
    if (Test-Path -LiteralPath $path) {
        foreach ($line in (Get-Content -LiteralPath $path)) {
            if ($line -match '^\s*([A-Za-z0-9_]+)\s*=\s*(.*?)\s*$') {
                $set[$Matches[1]] = ($Matches[2].Trim('"', "'").Length -gt 0)
            }
        }
    }
    return $set
}

Write-Host ''
Write-Host "Sync bundle made $($manifest.createdAt) from commit $($manifest.sourceCommit)" -ForegroundColor Cyan

if (-not $Target) {
    $Target = Read-Host 'Path of the customer folder (the one that contains the UI app and the messaging API folders)'
}
$Target = $Target.Trim().Trim('"')
if (-not (Test-Path -LiteralPath $Target -PathType Container)) {
    Write-Host "Folder not found: $Target" -ForegroundColor Red
    exit 1
}

# 1. The bundle must be intact.
$bad = 0
foreach ($f in $manifest.files) {
    $src = Join-Path $here ('files\' + ($f.target -replace '/', '\'))
    if (-not (Test-Path -LiteralPath $src)) {
        Write-Host "MISSING from bundle: $($f.target)" -ForegroundColor Red
        $bad++
    } elseif ((Get-LfHash $src) -ne $f.sha256) {
        Write-Host "DAMAGED in bundle:   $($f.target)" -ForegroundColor Red
        $bad++
    }
}
if ($bad -gt 0) {
    Write-Host 'The bundle is damaged. Nothing was changed. Copy it over again.' -ForegroundColor Red
    exit 1
}

# 2. Copy what differs, keeping a backup of every file that is replaced.
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$backup = Join-Path $Target ('.sync-backup\' + $stamp)
$counts = @{ NEW = 0; CHANGED = 0; SAME = 0 }
foreach ($f in $manifest.files) {
    $rel = $f.target -replace '/', '\'
    $dest = Join-Path $Target $rel
    $src = Join-Path $here ('files\' + $rel)
    $state = 'NEW'
    if (Test-Path -LiteralPath $dest) {
        if ((Get-LfHash $dest) -eq $f.sha256) { $state = 'SAME' } else { $state = 'CHANGED' }
    }
    $counts[$state]++
    $color = 'Yellow'
    if ($state -eq 'SAME') { $color = 'DarkGray' }
    Write-Host ('{0,-8} {1}' -f $state, $f.target) -ForegroundColor $color
    if ($DryRun -or $state -eq 'SAME') { continue }
    if ($state -eq 'CHANGED') {
        $saved = Join-Path $backup $rel
        New-Item -ItemType Directory -Force -Path (Split-Path -Parent $saved) | Out-Null
        Copy-Item -LiteralPath $dest -Destination $saved -Force
    }
    New-Item -ItemType Directory -Force -Path (Split-Path -Parent $dest) | Out-Null
    Copy-Item -LiteralPath $src -Destination $dest -Force
}

Write-Host ''
if ($DryRun) {
    Write-Host "Dry run: $($counts.NEW) new, $($counts.CHANGED) changed, $($counts.SAME) already up to date. Nothing was written." -ForegroundColor Cyan
} else {
    Write-Host "Done: $($counts.NEW) new, $($counts.CHANGED) changed, $($counts.SAME) already up to date." -ForegroundColor Green
    if ($counts.CHANGED -gt 0) { Write-Host "Replaced files were saved in $backup" }
}

# 3. Will it run? Check the customer's settings by name only.
$problems = 0
$envKeys = Get-EnvKeys (Join-Path $Target $manifest.envFile)
Write-Host ''
Write-Host "Settings in $($manifest.envFile) (names only):"
foreach ($key in $manifest.requiredKeys) {
    if ($envKeys.ContainsKey($key) -and $envKeys[$key]) {
        Write-Host "  ok       $key" -ForegroundColor DarkGray
    } else {
        Write-Host "  MISSING  $key  (required)" -ForegroundColor Red
        $problems++
    }
}
foreach ($key in $manifest.optionalKeys) {
    if ($envKeys.ContainsKey($key) -and $envKeys[$key]) {
        Write-Host "  set      $key  (optional)" -ForegroundColor DarkGray
    } else {
        Write-Host "  not set  $key  (optional)" -ForegroundColor DarkGray
    }
}

$script = Join-Path $Target ($manifest.buildScript -replace '/', '\')
if (Test-Path -LiteralPath $script) {
    $text = Get-Content -Raw -LiteralPath $script
    if ($text -match '(?s)PRODUCTION_ENV_KEYS\s*=\s*\[(.*?)\]') {
        $allowed = $Matches[1]
        foreach ($key in $manifest.productionKeys) {
            $isSet = $envKeys.ContainsKey($key) -and $envKeys[$key]
            if ($isSet -and ($allowed -notmatch ('["'']' + [regex]::Escape($key) + '["'']'))) {
                Write-Host "  NOT SHIPPED  $key is set but is not in PRODUCTION_ENV_KEYS in $($manifest.buildScript), so the deployed bundle will not have it." -ForegroundColor Red
                $problems++
            }
        }
    }
} else {
    Write-Host "  note: $($manifest.buildScript) not found, so the production allowlist was not checked." -ForegroundColor Yellow
}

Write-Host ''
if ($problems -gt 0) {
    Write-Host "$problems problem(s) above need fixing before the build will work." -ForegroundColor Red
    exit 2
}
Write-Host 'Next: rebuild the customer bundle with the folder''s usual build command.' -ForegroundColor Cyan
`;

const APPLY_CMD = [
  "@echo off",
  "rem Usage:  apply.cmd \"C:\\path\\to\\customer-folder\"        (add /dry to only show what would change)",
  "setlocal",
  "set \"TARGET=%~1\"",
  "set \"DRY=\"",
  "if /i \"%~1\"==\"/dry\" (set \"DRY=-DryRun\" & set \"TARGET=\")",
  "if /i \"%~2\"==\"/dry\" set \"DRY=-DryRun\"",
  "powershell -NoProfile -ExecutionPolicy Bypass -File \"%~dp0apply.ps1\" -Target \"%TARGET%\" %DRY%",
  "set \"RC=%ERRORLEVEL%\"",
  "echo.",
  "pause",
  "exit /b %RC%",
  ""
].join("\r\n");

function bundleReadme(manifest) {
  return [
    "SYNC BUNDLE",
    "===========",
    `Made: ${manifest.createdAt}`,
    `From commit: ${manifest.sourceCommit}`,
    `Files: ${manifest.files.length}`,
    "",
    "To apply it on a Windows 11 machine:",
    "  1. Unzip this bundle anywhere.",
    "  2. Double-click apply.cmd, or in a terminal run:",
    "       apply.cmd \"C:\\path\\to\\customer-folder\"",
    "     Add /dry after the path to only look: apply.cmd \"C:\\path\" /dry",
    "",
    "It checks the bundle is intact, backs up every file it replaces (in a",
    ".sync-backup folder inside the customer folder), copies the files, and then",
    "checks the customer's .env by variable NAME only. Values are never read out.",
    "",
    "Files in this bundle:",
    ...manifest.files.map((file) => `  ${file.target}  (${file.bytes} bytes)`),
    ""
  ].join("\r\n");
}

module.exports = { APPLY_PS1, APPLY_CMD, bundleReadme };
