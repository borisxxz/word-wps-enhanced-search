#Requires -Version 5.1
# Verify a local build before testing the files extracted from its two ZIPs.
[CmdletBinding()]
param([Parameter(Mandatory)][string]$Directory)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
. (Join-Path $root 'installers\build-common.ps1')
Add-Type -AssemblyName System.IO.Compression.FileSystem
$version = Get-EnhancedSearchVersion
$tag = "v$version"
$release = (Get-Item -LiteralPath (Resolve-EnhancedSearchBuildPath $Directory) -Force).FullName
$setup = "WordEnhancedSearch-Setup-$tag.exe"
$wps = "WordEnhancedSearch-WPS-JS-$tag.zip"
$kit = "WordEnhancedSearch-Acceptance-$tag.zip"
$qa = Join-Path $release 'qa'
$desktop = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'

function Test-AssetChecksums {
    param([string]$Folder, [string[]]$Names, [string]$Manifest = 'SHA256SUMS.txt')
    $records = [IO.File]::ReadAllLines((Join-Path $Folder $Manifest))
    if ($records.Count -ne $Names.Count) { throw "Unexpected size of $Manifest" }
    $seen = @{}
    foreach ($line in $records) {
        if ($line -cnotmatch '^([a-f0-9]{64})  (.+)$') { throw "Malformed $Manifest" }
        $hash, $name = $Matches[1], $Matches[2]
        if ($Names -cnotcontains $name -or $seen.ContainsKey($name)) { throw "Unexpected file in $Manifest" }
        $seen[$name] = $true
        $path = Join-Path $Folder $name
        Assert-BuildPath $Folder $path
        if ((Get-FileHash -LiteralPath $path).Hash -ne $hash) { throw "Checksum mismatch: $name" }
    }
    Write-Host "PASS $($seen.Count) checksums in $Manifest"
}

function Expand-LocalPackage {
    param([string]$Path, [string]$Output, [string]$Manifest)
    $archive = [IO.Compression.ZipFile]::OpenRead($Path)
    $seen = @{}
    try {
        foreach ($entry in $archive.Entries) {
            $name = $entry.FullName
            if ($name -notmatch '^[A-Za-z0-9_-][A-Za-z0-9_.-]*(/[A-Za-z0-9_-][A-Za-z0-9_.-]*)*$' -or
                $seen.ContainsKey($name)) { throw "Invalid ZIP path: $name" }
            if ($name -like 'dist/win-com/*' -and $name -cnotin 'dist/win-com/EnhancedSearchAddIn.dll','dist/win-com/native/x64/enhanced_search_core.dll') {
                throw "Unexpected Windows payload in test kit: $name"
            }
            $seen[$name] = $true
            if ($name -ceq $Manifest) { continue }
            # Do not execute extracted code unless it matches the local source or exact local build.
            $original = Join-Path $root $name
            Assert-BuildPath $root $original
            $inputStream = $entry.Open()
            try { $hash = (Get-FileHash -InputStream $inputStream).Hash }
            finally { $inputStream.Dispose() }
            if ($hash -ne (Get-FileHash -LiteralPath $original).Hash) { throw "Package differs from build: $name" }
        }
    } finally { $archive.Dispose() }
    [IO.Compression.ZipFile]::ExtractToDirectory($Path, $Output)
    $names = @($seen.Keys | Where-Object { $_ -cne $Manifest })
    Test-AssetChecksums $Output $names $Manifest
    if ($Manifest -eq 'SHA256SUMS.txt') {
        $allowed = @('LICENSE','WPS-JS.md') + @(Get-VerifiedWpsFiles)
        if (Compare-Object $allowed $names -CaseSensitive) { throw 'Unexpected contents of WPS-only package.' }
    }
}

Test-AssetChecksums $release @($setup,$wps,"Release-$tag.md")
Test-AssetChecksums $qa @($kit)
$exe = Join-Path $release $setup
Assert-EnhancedSearchVersion $exe $version
Assert-PortableBinary $exe
Assert-PortableBinary (Join-Path $root 'dist\win-com\EnhancedSearchAddIn.dll')
if ((Get-FileHash -LiteralPath $exe).Hash -ne (Get-FileHash -LiteralPath (Join-Path $root "dist\$setup")).Hash) {
    throw 'The standalone installer differs from the local build.'
}
$embedded = [Text.Encoding]::UTF8.GetString([IO.File]::ReadAllBytes($exe))
$manifest = [regex]::Match($embedded, '(?s)<assembly xmlns="urn:schemas-microsoft-com:asm.v1".*?</assembly>')
if (!$manifest.Success) { throw 'Missing setup manifest.' }
[xml]$xml = $manifest.Value
if ($xml.assembly.assemblyIdentity.version -cne "$version.0") { throw 'Wrong embedded manifest version.' }
if ($xml.assembly.assemblyIdentity.processorArchitecture -cne 'amd64') { throw 'Expected an x64 setup manifest.' }
$managed = Join-Path $root 'dist\win-com\EnhancedSearchAddIn.dll'
$native = Join-Path $root 'dist\win-com\native\x64\enhanced_search_core.dll'
Assert-EnhancedSearchVersion $managed $version
Assert-X64Image $native
Assert-PortableBinary $native
Write-Host "PASS x64 installer and manifest $tag, x64 COM add-in and Rust DLL"
Write-Host 'PASS no local source or Windows user paths detected in release binaries'

$temp = [IO.Path]::GetFullPath([IO.Path]::GetTempPath())
$id = 'es_release_test_' + [guid]::NewGuid().ToString('N')
$work = (New-Item -ItemType Directory -Path (Join-Path $temp $id)).FullName
try {
    $js = Join-Path $work 'WPS JS'
    $acceptance = Join-Path $work 'test kit [QA] #1 %20'
    Expand-LocalPackage (Join-Path $release $wps) $js 'SHA256SUMS.txt'
    Expand-LocalPackage (Join-Path $qa $kit) $acceptance 'ACCEPTANCE.sha256'
    if ((Get-FileHash -LiteralPath (Join-Path $acceptance "dist\$setup")).Hash -ne (Get-FileHash -LiteralPath $exe).Hash) {
        throw 'Acceptance kit setup differs from release EXE.'
    }
    & $desktop -NoProfile -STA -ExecutionPolicy Bypass -File (Join-Path $acceptance 'tests\wps-profile-smoke.ps1') -PackageRoot '..\WPS JS'
    if ($LASTEXITCODE) { throw 'WPS distribution profile test failed.' }
    & $desktop -NoProfile -STA -ExecutionPolicy Bypass -File (Join-Path $acceptance 'tests\native-arch-smoke.ps1')
    if ($LASTEXITCODE) { throw 'Native tests from the extracted acceptance kit failed.' }
    & $desktop -NoProfile -STA -ExecutionPolicy Bypass -File (Join-Path $acceptance 'tests\run-acceptance.ps1') -Check Installer
    if ($LASTEXITCODE) { throw 'Packaged installer tests failed.' }
} finally {
    $item = Get-Item -LiteralPath $work -Force
    if ($item.FullName -ne (Join-Path $temp $id) -or $item.Name -ne $id -or
        $item.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw 'Unexpected release test folder.' }
    if (Get-ChildItem -LiteralPath $work -Recurse -Force | Where-Object { $_.Attributes -band [IO.FileAttributes]::ReparsePoint }) {
        throw 'Unexpected link inside release test folder.'
    }
    Remove-Item -LiteralPath $work -Recurse -Force
}
Write-Host 'PASS extracted WPS distribution, acceptance kit, installer identity and profile cleanup'
