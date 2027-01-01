# Portable, offline acceptance kit. No Office activation, installation or network access.
[CmdletBinding()]
param([string]$OutputPath, [string]$SetupPath)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
if (!$OutputPath) { $OutputPath = Join-Path $root 'dist\EnhancedSearch-acceptance.zip' }
$output = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
if ([IO.Path]::GetExtension($output) -ne '.zip') { throw 'Expected a .zip output.' }

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$plugin = 'dist/wps-js/EnhancedSearch_1.0.0'
$files = @(
    'LICENSE', 'ACCEPTANCE.md',
    'dist/win-com/EnhancedSearchAddIn.dll',
    'dist/win-com/native/x86/enhanced_search_core.dll',
    'dist/win-com/native/x64/enhanced_search_core.dll',
    'tests/run-acceptance.ps1', 'tests/office-image.ps1', 'tests/native-arch-smoke.ps1',
    'tests/adapter-range-smoke.cs', 'tests/isolated-diagnostics.cs', 'tests/live-range-smoke.ps1', 'tests/live-office-pane.ps1',
    'tests/live-com-smoke.ps1', 'tests/preferences-smoke.ps1',
    'tests/installer-lifecycle.ps1', 'tests/installer-sandbox.cs', 'tests/installer-lifecycle.cs', 'tests/installer-wizard.cs',
    'tests/registration-smoke.ps1', 'tests/wps-profile-smoke.ps1',
    'tests/live-word-pane.ps1', 'tests/pane-layout-smoke.ps1', 'tests/pane-scale-matrix.ps1',
    'tests/office-pane-smoke.cs', 'tests/word-monitor-smoke.cs', 'tests/wps-pane-smoke.cs',
    'tests/search-engine.test.js', 'tests/taskpane-smoke.cjs', 'tests/synthetic-wps.cjs',
    'tests/wps-profile-smoke.py', 'tests/live-wps-jsapi.js',
    'installers/install-wps-js.sh', 'installers/uninstall-wps-js.sh',
    'installers/wps-files.txt', 'installers/wps-profile.py', 'installers/install-wps-js.ps1',
    'installers/install-win.ps1', 'installers/uninstall-win.ps1',
    "$plugin/taskpane.html"
)
if ($SetupPath) {
    $setup = Get-Item -LiteralPath $SetupPath
    if ($setup.Directory.FullName -ne (Join-Path $root 'dist') -or $setup.Name -notmatch '^WordEnhancedSearch-Setup-v\d+\.\d+\.\d+\.exe$') {
        throw 'Select the setup EXE built in dist.'
    }
    $files += 'dist/' + $setup.Name
}
# Only source types needed to run the isolated tests. Exclude local data, logs and debug builds.
foreach ($dir in 'win-com','core','wps-js') {
    foreach ($file in Get-ChildItem -LiteralPath (Join-Path $root $dir) -File -Recurse) {
        $relative = $file.FullName.Substring($root.Length+1).Replace('\','/')
        if ($relative -notmatch '^(win-com/[\w-]+\.cs|core/(src/(bridge|engine|i18n)|ui)/[\w-]+\.(js|css|html)|wps-js/(index\.html|main\.js|ribbon\.xml|wps-search-adapter\.js))$') { continue }
        $files += $relative
        if ($dir -eq 'win-com') { continue }
        $bundled = "$plugin/" + ($relative -replace '^wps-js/','')
        if ((Get-FileHash -LiteralPath $file.FullName).Hash -ne (Get-FileHash -LiteralPath (Join-Path $root $bundled)).Hash) {
            throw "Rebuild the stale WPS package: $relative"
        }
        $files += $bundled
    }
}
$expected = [IO.File]::ReadAllLines((Join-Path $root 'installers\wps-files.txt'))
$bundledFiles = @($files | Where-Object { $_.StartsWith("$plugin/") } | ForEach-Object { $_.Substring($plugin.Length + 1) })
if (Compare-Object -ReferenceObject $expected -DifferenceObject $bundledFiles -CaseSensitive) { throw 'WPS file list mismatch.' }
$records = foreach ($relative in $files | Sort-Object -Unique) {
    $file = Get-Item -LiteralPath (Join-Path $root $relative)
    if (!$file.Length -or ($file.Attributes -band [IO.FileAttributes]::ReparsePoint)) { throw "Invalid kit input: $relative" }
    [pscustomobject]@{ Name = $relative; Path = $file.FullName; Hash = (Get-FileHash -LiteralPath $file.FullName).Hash.ToLowerInvariant() }
}

# Use POSIX entry names even under Windows PowerShell 5.1.
$stream = [IO.File]::Open($output, 'CreateNew', 'Write', 'None')
try {
    $zip = [IO.Compression.ZipArchive]::new($stream, 'Create', $true)
    try {
        foreach ($item in $records) {
            [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, $item.Path, $item.Name, 'Optimal')
        }
        $writer = [IO.StreamWriter]::new($zip.CreateEntry('ACCEPTANCE.sha256').Open(), [Text.UTF8Encoding]::new($false))
        try {
            $writer.NewLine = [char]10
            foreach ($item in $records) { $writer.WriteLine("$($item.Hash)  $($item.Name)") }
        } finally { $writer.Dispose() }
    } finally { $zip.Dispose() }
} finally { $stream.Dispose() }

$zip = [IO.Compression.ZipFile]::OpenRead($output)
try {
    if ($zip.Entries.Count -ne $records.Count + 1) { throw 'Unexpected ZIP entry count.' }
    foreach ($item in $records) {
        $stream = $zip.GetEntry($item.Name).Open()
        try {
            if ((Get-FileHash -InputStream $stream).Hash -ne $item.Hash) { throw "Bad ZIP entry: $($item.Name)" }
        } finally { $stream.Dispose() }
    }
} finally { $zip.Dispose() }
Write-Host "PASS $($records.Count) verified acceptance files plus ACCEPTANCE.sha256"
Get-FileHash -LiteralPath $output
