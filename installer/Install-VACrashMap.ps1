<#
.SYNOPSIS
    Installs or removes the Virginia Crash Map Python macro for MicroStation / OpenRoads.

.DESCRIPTION
    Copies VA_Crash_Map_MicroStation.py into a per-user folder and into every
    MicroStation "Macros" folder found under C:\ProgramData\Bentley (or the
    folder given with -Target). A manifest of installed copies is written so
    -Uninstall removes exactly what was installed.

.EXAMPLE
    .\Install-VACrashMap.ps1
    .\Install-VACrashMap.ps1 -Target "D:\CAD\Standards\Macros"
    .\Install-VACrashMap.ps1 -Uninstall
#>
[CmdletBinding()]
param(
    [string[]]$Target,
    [switch]$Uninstall,
    [switch]$Quiet
)

$ErrorActionPreference = 'Stop'
$ScriptName = 'VA_Crash_Map_MicroStation.py'
$AppDir = Join-Path $env:LOCALAPPDATA 'VA_Crash_Map'
$Manifest = Join-Path $AppDir 'installed.txt'

function Say($msg, $color = 'Gray') { Write-Host $msg -ForegroundColor $color }

function Find-Source {
    foreach ($p in @((Join-Path $PSScriptRoot $ScriptName),
                     (Join-Path (Split-Path $PSScriptRoot -Parent) "src\$ScriptName"))) {
        if (Test-Path $p) { return (Resolve-Path $p).Path }
    }
    throw "Cannot find $ScriptName next to the installer or in ..\src."
}

function Find-MacroFolders {
    $roots = Get-ChildItem 'C:\ProgramData\Bentley' -Directory -ErrorAction SilentlyContinue |
        ForEach-Object { Join-Path $_.FullName 'Configuration' } | Where-Object { Test-Path $_ }
    foreach ($root in $roots) {
        Get-ChildItem $root -Directory -Recurse -Filter 'Macros' -ErrorAction SilentlyContinue |
            Where-Object { $_.FullName -match '\\(Standards|Organization)\\Macros$' } |
            ForEach-Object { $_.FullName }
    }
}

if ($Uninstall) {
    if (-not (Test-Path $Manifest)) { Say 'Nothing to uninstall (no manifest found).' Yellow; return }
    foreach ($file in Get-Content $Manifest) {
        if ($file -and (Test-Path $file)) {
            try { Remove-Item $file -Force; Say "Removed  $file" Green }
            catch { Say "Could not remove $file : $($_.Exception.Message)" Red }
        }
    }
    Remove-Item $AppDir -Recurse -Force -ErrorAction SilentlyContinue
    Say 'Virginia Crash Map uninstalled.' Cyan
    return
}

$source = Find-Source
$version = (Select-String -Path $source -Pattern '^APP_VERSION\s*=\s*"([^"]+)"').Matches[0].Groups[1].Value
Say "Installing Virginia Crash Map v$version" Cyan

New-Item -ItemType Directory -Force $AppDir | Out-Null
$installed = New-Object System.Collections.Generic.List[string]
$local = Join-Path $AppDir $ScriptName
Copy-Item $source $local -Force
$installed.Add($local)
Say "Copied   $local" Green

$targets = if ($Target) { $Target } else { @(Find-MacroFolders) }
if (-not $targets) {
    Say 'No MicroStation Macros folder was found under C:\ProgramData\Bentley.' Yellow
    Say "Use the copy in $AppDir, or rerun with -Target <folder>." Yellow
}
foreach ($dir in $targets) {
    try {
        New-Item -ItemType Directory -Force $dir | Out-Null
        $dest = Join-Path $dir $ScriptName
        Copy-Item $source $dest -Force
        $installed.Add($dest)
        Say "Copied   $dest" Green
    } catch {
        Say "Skipped  $dir : $($_.Exception.Message) (try running as administrator)" Yellow
    }
}

$installed | Set-Content $Manifest -Encoding ASCII
Get-ChildItem $installed -ErrorAction SilentlyContinue | Unblock-File -ErrorAction SilentlyContinue

Say ''
Say 'Done. To run it in MicroStation or OpenRoads:' Cyan
Say '  Utilities > Python Manager > Load/Run VA_Crash_Map_MicroStation.py'
Say "  Or key in:  python run `"$local`""
Say 'To remove it later, run Install.bat /uninstall.'
if (-not $Quiet) { Read-Host 'Press Enter to close' | Out-Null }
