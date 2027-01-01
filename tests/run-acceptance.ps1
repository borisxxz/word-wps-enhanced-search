#Requires -Version 5.1
#Requires -PSEdition Desktop
[CmdletBinding()]
param(
    [ValidateSet('Inventory','Displays','WordScreens','Offline','Layout','Word64','WPS64','Installer','Wizard','InstalledWord','InstalledWPS')][string]$Check = 'Offline',
    [switch]$AllowTemporaryWpsEntry,
    [switch]$CrossScreen,
    [switch]$RequireMixedDpi
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
if ($AllowTemporaryWpsEntry -and $Check -ne 'WPS64') { throw 'Only WPS64 accepts -AllowTemporaryWpsEntry.' }
if ($CrossScreen -and $Check -ne 'Word64') { throw 'Only Word64 accepts -CrossScreen.' }

if ($RequireMixedDpi -and $Check -notin 'Displays','WordScreens') {
    throw 'Use -RequireMixedDpi with Displays or WordScreens.'
}

function Invoke-DesktopCheck {
    param([string]$File, [string[]]$Options)
    $script = Join-Path $PSScriptRoot $File
    & (Join-Path $PSHOME 'powershell.exe') -NoProfile -STA -ExecutionPolicy Bypass -File $script @Options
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
    Write-Host "Windows PowerShell client $([IntPtr]::Size * 8)-bit. Checking host registrations and files without activation."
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
    Invoke-DesktopCheck 'live-word-pane.ps1' (@('-TraceStartup','-CrossScreen') + $options)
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
    Invoke-DesktopCheck 'native-arch-smoke.ps1'
    Invoke-DesktopCheck 'pane-scale-matrix.ps1' @('-Theme','Dark','-ScalePercent','200')
    Write-Host 'PASS local native checks. No Office process started.'
    return
}

$extra = @()
if ($AllowTemporaryWpsEntry) { $extra += '-AllowTemporaryWpsEntry' }
if ($CrossScreen) { $extra += '-CrossScreen' }
$app = if ($Check -eq 'Word64') { 'Word' } else { 'WPS' }
$info = Get-OfficeHostImage -HostApp $app
if ($Check -eq 'WPS64' -and !$AllowTemporaryWpsEntry) {
    throw 'WPS64 pane testing needs explicit permission for one temporary AddinsWL value. See ACCEPTANCE.md.'
}
Invoke-DesktopCheck 'live-range-smoke.ps1' @('-HostApp',$app)
Invoke-DesktopCheck 'live-office-pane.ps1' (@('-HostApp',$app,'-TraceStartup') + $extra)
Write-Host "PASS $Check ranges and docked pane in x64 $app $($info.Version)"
