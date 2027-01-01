# Portable, offline acceptance kit. No Office activation, installation or network access.
[CmdletBinding()]
param([string]$OutputPath, [string]$SetupPath)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
if (!$OutputPath) { $OutputPath = Join-Path $root 'dist\EnhancedSearch-acceptance.zip' }
. (Join-Path $root 'installers\build-common.ps1')
. (Join-Path $root 'installers\archive.ps1')
$OutputPath = Resolve-EnhancedSearchBuildPath $OutputPath
$version = Get-EnhancedSearchVersion
Assert-EnhancedSearchVersion (Join-Path $root 'dist\win-com\EnhancedSearchAddIn.dll') $version
$files = @(
    'LICENSE', 'ACCEPTANCE.md', 'WPS-JS.md',
    'dist/win-com/EnhancedSearchAddIn.dll',
    'dist/win-com/native/x86/enhanced_search_core.dll',
    'dist/win-com/native/x64/enhanced_search_core.dll',
    'tests/run-acceptance.ps1', 'tests/office-image.ps1', 'tests/native-arch-smoke.ps1',
    'tests/adapter-range-smoke.cs', 'tests/isolated-diagnostics.cs', 'tests/live-range-smoke.ps1', 'tests/live-office-pane.ps1',
    'tests/live-com-smoke.ps1', 'tests/preferences-smoke.ps1',
    'tests/installer-lifecycle.ps1', 'tests/installer-sandbox.cs', 'tests/installer-lifecycle.cs', 'tests/installer-wizard.cs',
    'tests/installed-activation.cs', 'tests/isolated-input.cs',
    'tests/registration-smoke.ps1', 'tests/wps-profile-smoke.ps1',
    'tests/live-word-pane.ps1', 'tests/pane-layout-smoke.ps1', 'tests/pane-scale-matrix.ps1',
    'tests/display-probe.cs', 'tests/display-smoke.ps1',
    'tests/office-pane-smoke.cs', 'tests/word-monitor-smoke.cs', 'tests/wps-pane-smoke.cs',
    'tests/search-engine.test.js', 'tests/taskpane-smoke.cjs', 'tests/synthetic-wps.cjs',
    'tests/wps-profile-smoke.py', 'tests/live-wps-jsapi.js',
    'installers/install-win.ps1', 'installers/uninstall-win.ps1'
)
foreach ($file in ($files -like '*.dll')) { Assert-PortableBinary (Join-Path $root $file) }
$files += @(Get-VerifiedWpsFiles)
if ($SetupPath) {
    $setup = Get-Item -LiteralPath (Resolve-EnhancedSearchBuildPath $SetupPath)
    if ($setup.Directory.FullName -ne (Join-Path $root 'dist') -or $setup.Name -notmatch '^WordEnhancedSearch-Setup-v\d+\.\d+\.\d+\.exe$') {
        throw 'Select the setup EXE built in dist.'
    }
    if ($setup.Name -cne "WordEnhancedSearch-Setup-v$version.exe") { throw 'Mismatched setup filename.' }
    Assert-EnhancedSearchVersion $setup.FullName $version
    $files += 'dist/' + $setup.Name
}
# Include only the sources required for the independent pane copy and browser tests.
foreach ($file in Get-ChildItem -LiteralPath (Join-Path $root 'win-com') -Filter '*.cs' -File) {
    $files += 'win-com/' + $file.Name
}
foreach ($name in Get-WpsPackageFiles) {
    if ($name -eq 'taskpane.html') { continue }
    if ($name.StartsWith('core/')) { $files += $name } else { $files += "wps-js/$name" }
}
New-VerifiedPackage -Root $root -Files $files -OutputPath $OutputPath -Manifest ACCEPTANCE.sha256
