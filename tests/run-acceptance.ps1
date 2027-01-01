#Requires -Version 5.1
#Requires -PSEdition Desktop
[CmdletBinding()]
param(
    [ValidateSet('Inventory','Displays','WordScreens','Offline','Layout','Word32','WPS32','Installer','Wizard','InstalledWord','InstalledWPS')][string]$Check = 'Offline',
    [switch]$AllowTemporaryWpsEntry,
    [switch]$CrossScreen,
    [switch]$RequireMixedDpi
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
if ($AllowTemporaryWpsEntry -and $Check -ne 'WPS32') { throw 'Only WPS32 accepts -AllowTemporaryWpsEntry.' }
if ($CrossScreen -and $Check -ne 'Word32') { throw 'Only Word32 accepts -CrossScreen.' }

if ($RequireMixedDpi -and $Check -notin 'Displays','WordScreens') {
    throw 'Use -RequireMixedDpi with Displays or WordScreens.'
}

function Invoke-DesktopCheck {
    param([string]$File, [string[]]$Options, [string]$Shell = (Join-Path $PSHOME 'powershell.exe'))
    $script = Join-Path $PSScriptRoot $File
    & $Shell -NoProfile -STA -ExecutionPolicy Bypass -File $script @Options
    if ($LASTEXITCODE) { throw "$File failed with code $LASTEXITCODE." }
}

# Verify package files before running the included add-in or loading any native code.
$manifest = Join-Path $root 'ACCEPTANCE.sha256'
if (Test-Path -LiteralPath $manifest) {
    $seen = @{}
    foreach ($line in [IO.File]::ReadAllLines($manifest)) {
        if ($line -notmatch '^([a-f0-9]{64})  ([A-Za-z0-9_./-]+)$') { throw 'Invalid package manifest.' }
        $hash,$file = $Matches[1],$Matches[2]
        if ($file.StartsWith('/') -or $file.Split('/') -contains '..' -or $seen.ContainsKey($file)) { throw "Unexpected path: $file" }
        $seen[$file] = $true
        if ((Get-FileHash -LiteralPath (Join-Path $root $file) -Algorithm SHA256).Hash -ne $hash) { throw "Checksum mismatch: $file" }
    }
    foreach ($folder in 'tests','win-com','dist','core','wps-js','installers') {
        foreach ($file in Get-ChildItem -LiteralPath (Join-Path $root $folder) -File -Recurse) {
            $name = $file.FullName.Substring($root.Length + 1).Replace('\','/')
            if (!$seen.ContainsKey($name)) { throw "Unexpected file in acceptance kit: $name" }
        }
    }
    Write-Host "PASS $($seen.Count) package checksums"
} elseif (!(Test-Path -LiteralPath (Join-Path $root 'build.ps1') -PathType Leaf)) {
    throw 'Missing ACCEPTANCE.sha256. Extract the kit into a new directory.'
}

. (Join-Path $PSScriptRoot 'office-image.ps1')
if ($Check -eq 'Inventory') {
    Write-Host "Windows PowerShell client $([IntPtr]::Size * 8)-bit. Registry view only, no activation."
    foreach ($app in 'Word','WPS') {
        try {
            $info = Get-OfficeHostImage -HostApp $app
            Write-Host "$app $($info.Architecture) $($info.Version)"
        } catch { Write-Host "UNAVAILABLE $app ($($_.Exception.Message))" }
    }
    return
}
if ($Check -in 'Displays','WordScreens') {
    $options = @()
    if ($RequireMixedDpi) { $options += '-RequireMixedDpi' }
    if ($Check -eq 'Displays') {
        Invoke-DesktopCheck 'display-smoke.ps1' $options
        return
    }
    $word = Get-OfficeHostImage -HostApp Word
    $folder = if ($word.Architecture -eq 'x86' -and [Environment]::Is64BitOperatingSystem) { 'SysWOW64' }
        elseif ($word.Architecture -eq 'x64' -and ![Environment]::Is64BitProcess) { 'Sysnative' }
        else { 'System32' }
    $shell = Join-Path $env:SystemRoot "$folder\WindowsPowerShell\v1.0\powershell.exe"
    Invoke-DesktopCheck 'live-word-pane.ps1' (@('-TraceStartup','-CrossScreen') + $options) $shell
    return
}
if ($Check -eq 'Layout') {
    Invoke-DesktopCheck 'pane-scale-matrix.ps1'
    return
}
if ($Check -eq 'Installer') {
    Invoke-DesktopCheck 'installer-lifecycle.ps1'
    Invoke-DesktopCheck 'registration-smoke.ps1'
    Invoke-DesktopCheck 'wps-profile-smoke.ps1'
    Write-Host 'PASS installer checks with isolated registry and user directories. No Office process started.'
    return
}
if ($Check -eq 'Wizard') {
    Invoke-DesktopCheck 'installer-lifecycle.ps1' @('-Wizard')
    return
}
if ($Check -in 'InstalledWord','InstalledWPS') {
    Invoke-DesktopCheck 'live-com-smoke.ps1' @('-HostApp',$Check.Substring('Installed'.Length))
    return
}
if ($Check -eq 'Offline') {
    Invoke-DesktopCheck 'native-arch-smoke.ps1' @('-RequireX86')
    Invoke-DesktopCheck 'pane-scale-matrix.ps1' @('-Theme','Dark','-ScalePercent','200')
    Write-Host 'PASS local native checks. No Office process started.'
    return
}

# Check the host from a fresh 32-bit registry view, then verify the actual range process too.
$extra = @()
if ($AllowTemporaryWpsEntry) { $extra += '-AllowTemporaryWpsEntry' }
if ($CrossScreen) { $extra += '-CrossScreen' }
if ([Environment]::Is64BitProcess) {
    $shell = Join-Path $env:SystemRoot 'SysWOW64\WindowsPowerShell\v1.0\powershell.exe'
    & $shell -NoProfile -STA -ExecutionPolicy Bypass -File $PSCommandPath -Check $Check @extra
    if ($LASTEXITCODE) { throw "$Check failed or the required host is unavailable." }
    return
}
$app = if ($Check -eq 'Word32') { 'Word' } else { 'WPS' }
$info = Get-OfficeHostImage -HostApp $app
if ($info.Architecture -ne 'x86') {
    throw "$Check requires x86 $app. Found $($info.Architecture) $($info.Version). No host started."
}
if ($Check -eq 'WPS32' -and !$AllowTemporaryWpsEntry) {
    throw 'WPS32 pane testing needs explicit permission for one temporary AddinsWL value. See ACCEPTANCE.md.'
}
Invoke-DesktopCheck 'live-range-smoke.ps1' @('-HostApp',$app,'-ExpectedHostArchitecture','x86')
Invoke-DesktopCheck 'live-office-pane.ps1' (@('-HostApp',$app,'-TraceStartup') + $extra)
Write-Host "PASS $Check ranges and docked pane in a 32-bit host"
