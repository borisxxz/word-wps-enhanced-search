#Requires -Version 5.1
#Requires -PSEdition Desktop
# Optional real Word test. Run in a disposable Office profile with the same bitness as Word.
[CmdletBinding()]
param(
    [switch]$TraceStartup,
    [switch]$CrossScreen,
    [switch]$RequireMixedDpi,
    [ValidateSet('System', 'Light', 'Dark')][string]$Theme = 'System',
    [ValidateSet(0, 100, 125, 150, 175, 200)][int]$ScalePercent = 0
)

# Keep the original command for existing test runs.
& (Join-Path $PSScriptRoot 'live-office-pane.ps1') -HostApp Word @PSBoundParameters
