#Requires -Version 5.1
# Runs the packaged setup entry point inside an isolated worker. No Office host is started.
[CmdletBinding()]
param(
    [string]$SetupPath,
    [switch]$Wizard,
    [string]$SnapshotDirectory
)
$ErrorActionPreference = 'Stop'
# Windows PowerShell may start with $PWD under System32 if the kit path contains
# brackets. Resolve relative inputs and outputs from the kit, never that fallback.
$kit = Split-Path -Parent $PSScriptRoot
. (Join-Path $kit 'installers\windows-x64.ps1')
$dist = Join-Path $kit 'dist'
if (!$SetupPath) {
    $candidates = @(Get-ChildItem -LiteralPath $dist -Filter 'WordEnhancedSearch-Setup-v*.exe' -File)
    if ($candidates.Count -ne 1) { throw 'Build one setup EXE or select the current build with -SetupPath.' }
    $SetupPath = $candidates[0].FullName
} else { $SetupPath = [IO.Path]::GetFullPath([IO.Path]::Combine($kit, $SetupPath)) }
$SetupPath = (Resolve-Path -LiteralPath $SetupPath).ProviderPath
$bin = (Resolve-Path -LiteralPath (Join-Path $dist 'win-com')).ProviderPath
Assert-X64Image $SetupPath
Assert-X64Image (Join-Path $bin 'EnhancedSearchAddIn.dll')
Assert-X64Image (Join-Path $bin 'native\x64\enhanced_search_core.dll')
$sources = @('installer-sandbox.cs', 'installer-lifecycle.cs', 'installer-wizard.cs', 'installed-activation.cs', 'isolated-diagnostics.cs') | ForEach-Object { Join-Path $PSScriptRoot $_ }
if ($SnapshotDirectory) {
    if (!$Wizard) { throw 'Use -Wizard to capture screenshots.' }
    $SnapshotDirectory = [IO.Path]::GetFullPath([IO.Path]::Combine($kit, $SnapshotDirectory))
    $SnapshotDirectory = (New-Item -ItemType Directory -Path $SnapshotDirectory).FullName
}
Write-Host 'Isolated installer test x64'
$compiler = Join-Path $env:SystemRoot 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$temp = [IO.Path]::GetFullPath([IO.Path]::GetTempPath())
$name = 'es_install_test_' + [guid]::NewGuid().ToString('N')
$dir = (New-Item -ItemType Directory -Path (Join-Path $temp $name)).FullName
try {
    $worker = Join-Path $dir 'Lifecycle.exe'
    & $compiler /nologo /codepage:65001 /platform:x64 "/out:$worker" /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:System.Xml.dll "/r:$bin\EnhancedSearchAddIn.dll" @sources
    if ($LASTEXITCODE) { throw 'Could not compile installer worker.' }
    if ($Wizard) {
        & $worker $SetupPath $bin --wizard
        $result = $LASTEXITCODE
        if ($SnapshotDirectory) {
            foreach ($shot in Get-ChildItem -LiteralPath $dir -File -Filter 'wizard-*.png') {
                [IO.File]::Copy($shot.FullName, (Join-Path $SnapshotDirectory "x64-$($shot.Name)"))
            }
        }
        if ($result) { throw "Isolated wizard failed for x64" }
    } else {
        & $worker $SetupPath $bin
        if ($LASTEXITCODE) { throw "Installer lifecycle failed for x64" }
        $self = Join-Path $dir 'self 100% & 中文'
        $uninstaller = Join-Path $self 'Uninstall.exe'
        $limit = [DateTime]::UtcNow.AddSeconds(20)
        while ([IO.File]::Exists($uninstaller) -and [DateTime]::UtcNow -lt $limit) { Start-Sleep -Milliseconds 100 }
        if ([IO.File]::Exists($uninstaller)) { throw 'Self-removal timeout.' }
        if ([IO.File]::ReadAllText((Join-Path $self 'keep.txt')) -cne 'untouched') { throw 'Self-removal damaged a sibling.' }
        Write-Host 'PASS delayed self-removal deleted only Uninstall.exe'
        # Use a fresh process so the activated COM DLLs do not lock the lifecycle fixtures.
        & $worker $SetupPath $bin --activation
        if ($LASTEXITCODE) { throw "Isolated CLR COM activation failed for x64" }
    }
} finally {
    $item = Get-Item -LiteralPath $dir -Force
    if ($item.FullName -ne (Join-Path $temp $name) -or $item.Name -notmatch '^es_install_test_[0-9a-f]{32}$' -or
        $item.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw 'Unexpected test folder.' }
    if (Get-ChildItem -LiteralPath $dir -Recurse -Force | Where-Object { $_.Attributes -band [IO.FileAttributes]::ReparsePoint }) {
        throw 'Unexpected link inside test folder.'
    }
    Remove-Item -LiteralPath $dir -Recurse -Force
    if (Test-Path -LiteralPath $dir) { throw 'Test folder remains.' }
}
Write-Host 'PASS isolated setup lifecycle and temporary folder cleanup'
