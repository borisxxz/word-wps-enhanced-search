#Requires -Version 5.1
# Exercise the Windows JS installer only inside a new, temporary roaming profile.
param([string]$PackageRoot = (Split-Path -Parent $PSScriptRoot))
$ErrorActionPreference = 'Stop'
# Keep relative paths anchored to the kit even if PowerShell starts in a fallback directory.
$reference = Split-Path -Parent $PSScriptRoot
$PackageRoot = [IO.Path]::GetFullPath([IO.Path]::Combine($reference, $PackageRoot))
$entryPoint = (Resolve-Path -LiteralPath (Join-Path $PackageRoot 'installers\install-wps-js.ps1')).ProviderPath
if ($PSBoundParameters.ContainsKey('PackageRoot')) {
    $paths = @('installers\install-wps-js.ps1','installers\wps-files.txt',
        'installers\windows-x64.ps1','installers\WindowsArchitecture.cs')
    $paths += [IO.File]::ReadAllLines((Join-Path $reference 'installers\wps-files.txt')) | ForEach-Object { "dist\wps-js\EnhancedSearch_1.0.0\$_" }
    foreach ($path in $paths) {
        if ((Get-FileHash -LiteralPath (Join-Path $reference $path)).Hash -ne (Get-FileHash -LiteralPath (Join-Path $PackageRoot $path)).Hash) {
            throw "WPS package differs from the test build: $path"
        }
    }
    Write-Host 'PASS Windows JS installer and payload match this build'
}
$temp = [IO.Path]::GetFullPath([IO.Path]::GetTempPath())
$name = 'es_js_test_' + [guid]::NewGuid().ToString('N')
$root = (New-Item -ItemType Directory -Path (Join-Path $temp $name)).FullName
$original = $env:APPDATA
function Invoke-ProfileTrial([bool]$Remove = $false, [bool]$ShouldFail = $false) {
    if ($env:APPDATA -eq $original -or $env:APPDATA -ne (Join-Path $root '临时 用户')) { throw 'Unexpected profile.' }
    try {
        & $entryPoint -Uninstall:$Remove | Out-Null
    } catch {
        if ($ShouldFail) { return }
        throw
    }
    if ($ShouldFail) { throw 'Expected profile protection to reject this installation.' }
}
try {
    $env:APPDATA = (New-Item -ItemType Directory -Path (Join-Path $root '临时 用户')).FullName
    $dir = Join-Path $env:APPDATA 'kingsoft\wps\jsaddons'
    $folder = Join-Path $dir 'EnhancedSearch_1.0.0'
    $xml = Join-Path $dir 'publish.xml'
    $main = Join-Path $folder 'main.js'
    Invoke-ProfileTrial
    $digest = (Get-FileHash -LiteralPath $main).Hash
    $before = [IO.File]::ReadAllBytes($xml)
    foreach ($invalid in '<jsplugins><jsplugin>','<other/>','', '<!DOCTYPE jsplugins><jsplugins/>') {
        [IO.File]::WriteAllText($xml, $invalid)
        Invoke-ProfileTrial $false $true
        Invoke-ProfileTrial $true $true
        if ([IO.File]::ReadAllText($xml) -cne $invalid -or (Get-FileHash -LiteralPath $main).Hash -ne $digest) {
            throw 'Unrecognized publish.xml or payload was changed.'
        }
    }
    Write-Host 'PASS Windows WPS JS corrupt, empty, wrong root and DTD profile protection'
    [IO.File]::WriteAllBytes($xml,$before)
    [IO.File]::WriteAllText($main, 'obsolete')
    Invoke-ProfileTrial
    Invoke-ProfileTrial
    if ((Get-FileHash -LiteralPath $main).Hash -ne $digest) { throw 'Repair failed.' }
    Invoke-ProfileTrial $true
    Invoke-ProfileTrial $true
    if (Test-Path -LiteralPath $folder) { throw 'Clean folder left behind.' }
    Write-Host 'PASS Windows WPS JS install, repair, repeat, uninstall'
    [void][IO.Directory]::CreateDirectory($folder)
    [IO.File]::WriteAllText($main,'foreign')
    Invoke-ProfileTrial $false $true
    Invoke-ProfileTrial $true
    if ([IO.File]::ReadAllText($main) -cne 'foreign') { throw 'Unregistered file overwritten.' }
    [IO.File]::Delete($main)
    $fixture = @'
<jsplugins><!--keep--><jsplugin version="1.0.0" type="wps" enable="disable" name="EnhancedSearch"></jsplugin>
<jsplugin name='EnhancedSearch' version='1.0.0' type='wps'/>
<jsplugin name='EnhancedSearch' version='1.0.0' type='et'/><custom data='keep'/></jsplugins>
'@
    [IO.File]::WriteAllText($xml, $fixture)
    $sibling = Join-Path $folder 'unrelated.txt'
    [IO.File]::WriteAllText($sibling,'keep')
    Invoke-ProfileTrial
    $doc = [xml][IO.File]::ReadAllText($xml)
    $all = $doc.SelectNodes("//jsplugin[@type='wps']")
    if ($all.Count -ne 1 -or $all[0].GetAttribute('enable') -cne 'disable') { throw 'Duplicate or re-enabled entry.' }
    [IO.File]::WriteAllText($main, 'local edit')
    Invoke-ProfileTrial $true
    $doc = [xml][IO.File]::ReadAllText($xml)
    if ($doc.SelectNodes('//jsplugin').Count -ne 1 -or !$doc.SelectSingleNode("//jsplugin[@type='et']") -or
        !$doc.SelectSingleNode("//custom[@data='keep']") -or !$doc.OuterXml.Contains('<!--keep-->') -or
        [IO.File]::ReadAllText($sibling) -cne 'keep' -or [IO.File]::ReadAllText($main) -cne 'local edit') {
        throw 'Shared profile, mixed file or local edit changed.'
    }
    if (Get-ChildItem -LiteralPath $dir -Filter '.enhanced-search-*' -Force) { throw 'Unfinished update.' }
    Write-Host 'PASS Windows WPS JS collision, duplicate, disabled state, shared XML and edited payload'
} finally {
    $env:APPDATA = $original
    $item = Get-Item -LiteralPath $root -Force
    if ($item.FullName -ne (Join-Path $temp $name) -or $item.Name -notmatch '^es_js_test_[0-9a-f]{32}$' -or
        $item.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw 'Unexpected test directory.' }
    if (Get-ChildItem -LiteralPath $root -Recurse -Force | Where-Object { $_.Attributes -band [IO.FileAttributes]::ReparsePoint }) {
        throw 'Unexpected link inside WPS test folder.'
    }
    Remove-Item -LiteralPath $item.FullName -Recurse -Force
}
Write-Host 'PASS temporary Windows JS profile removed'
