#Requires -Version 5.1
#Requires -PSEdition Desktop
# No Office instance or COM registration. All runs use an isolated desktop, one at a time.
[CmdletBinding()]
param(
    [ValidateSet('All','x86','x64')][string]$Architecture = 'All',
    [ValidateSet('Both','Light','Dark')][string]$Theme = 'Both',
    [ValidateSet(100,125,150,175,200)][int[]]$ScalePercent = @(100,125,150,175,200)
)
$ErrorActionPreference = 'Stop'
$windows64 = [Environment]::Is64BitOperatingSystem
if ($Architecture -eq 'x64' -and !$windows64) { throw 'x64 requires a 64-bit Windows system.' }
$arches = if ($Architecture -ne 'All') { $Architecture } elseif ($windows64) { 'x86','x64' } else { 'x86' }
$themes = if ($Theme -eq 'Both') { 'Light','Dark' } else { $Theme }
$runner = Join-Path $PSScriptRoot 'live-office-pane.ps1'
$count = 0
foreach ($arch in $arches) {
    $system = if ($windows64 -and $arch -eq 'x86') { 'SysWOW64' }
        elseif ($windows64 -and ![Environment]::Is64BitProcess) { 'Sysnative' }
        else { 'System32' }
    $shell = Join-Path $env:SystemRoot "$system\WindowsPowerShell\v1.0\powershell.exe"
    foreach ($percent in $ScalePercent) {
        foreach ($scheme in $themes) {
            Write-Host "Layout trial $arch $scheme $percent%"
            & $shell -NoProfile -STA -ExecutionPolicy Bypass -File $runner -HostApp Layout -ScalePercent $percent -Theme $scheme
            if ($LASTEXITCODE) { throw "Layout failed for $arch $scheme $percent%" }
            $count++
        }
    }
}
if (!$count) { throw 'No layout tests were run.' }
Write-Host "PASS $count isolated WinForms layout trials (simulated scales, no Office host)"
