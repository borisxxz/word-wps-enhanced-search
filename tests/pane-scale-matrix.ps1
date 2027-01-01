#Requires -Version 5.1
#Requires -PSEdition Desktop
# No Office instance or COM registration. All runs use an isolated desktop, one at a time.
[CmdletBinding()]
param(
    [ValidateSet('Both','Light','Dark')][string]$Theme = 'Both',
    [ValidateSet(100,125,150,175,200)][int[]]$ScalePercent = @(100,125,150,175,200)
)
$ErrorActionPreference = 'Stop'
. (Join-Path (Split-Path -Parent $PSScriptRoot) 'installers\windows-x64.ps1')
$themes = if ($Theme -eq 'Both') { 'Light','Dark' } else { $Theme }
$runner = Join-Path $PSScriptRoot 'live-office-pane.ps1'
$count = 0
$shell = Join-Path $PSHOME 'powershell.exe'
foreach ($percent in $ScalePercent) {
    foreach ($scheme in $themes) {
        Write-Host "Layout trial x64 $scheme $percent%"
        & $shell -NoProfile -STA -ExecutionPolicy Bypass -File $runner -HostApp Layout -ScalePercent $percent -Theme $scheme
        if ($LASTEXITCODE) { throw "Layout failed for x64 $scheme $percent%" }
        $count++
    }
}
if (!$count) { throw 'No layout tests were run.' }
Write-Host "PASS $count isolated WinForms layout trials (simulated scales, no Office host)"
