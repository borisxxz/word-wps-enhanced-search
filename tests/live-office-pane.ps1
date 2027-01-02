#Requires -Version 5.1
#Requires -PSEdition Desktop
# Layout runs without Office. For real hosts use a disposable profile and the host's bitness.
[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidateSet('Word', 'WPS', 'Layout')][string]$HostApp,
    [switch]$AllowTemporaryWpsEntry,
    [switch]$TraceStartup,
    [switch]$PreferencesOnly,
    [switch]$CrossScreen,
    [switch]$RequireMixedDpi,
    [ValidatePattern('\A[0-9a-f]{16}\z')][string]$TestId = [guid]::NewGuid().ToString('N').Substring(0, 16),
    [ValidateSet('System', 'Light', 'Dark')][string]$Theme = 'System',
    [ValidateSet(0, 100, 125, 150, 175, 200)][int]$ScalePercent = 0
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
if ($RequireMixedDpi -and (!$CrossScreen -or $ScalePercent)) {
    throw 'Use -RequireMixedDpi with -CrossScreen and without simulated scaling.'
}
if ($CrossScreen -and $HostApp -ne 'Word') { throw 'Use -HostApp Word for -CrossScreen.' }
if ($PreferencesOnly -and $HostApp -ne 'Layout') { throw 'Use -HostApp Layout for -PreferencesOnly.' }
if ($HostApp -eq 'WPS' -and !$AllowTemporaryWpsEntry) {
    throw 'WPS needs explicit permission via -AllowTemporaryWpsEntry for one temporary AddinsWL value.'
}
if ($HostApp -ne 'WPS' -and $AllowTemporaryWpsEntry) { throw 'The WPS allowlist option is only for -HostApp WPS.' }
if ($CrossScreen) {
    $check = @('-RequirePair')
    if ($RequireMixedDpi) { $check += '-RequireMixedDpi' }
    & (Join-Path $PSHOME 'powershell.exe') -NoProfile -STA -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'display-smoke.ps1') @check
    if ($LASTEXITCODE) { throw 'Display preflight failed before registration or host activation.' }
}
. (Join-Path $PSScriptRoot 'office-image.ps1')
$image = Get-OfficeHostImage -HostApp $HostApp
$hostExe = $image.Path
$arch = $image.Architecture
$native = Join-Path $root "dist\win-com\native\$arch\enhanced_search_core.dll"
if (!(Test-Path -LiteralPath $native -PathType Leaf)) { throw "Build the $arch native core before this test." }

$framework = [Runtime.InteropServices.RuntimeEnvironment]::GetRuntimeDirectory()
$name = 'EsPane' + $TestId.ToLowerInvariant()
$connect = [guid]::NewGuid()
$pane = [guid]::NewGuid()
$dir = [IO.Path]::GetFullPath([IO.Path]::Combine([IO.Path]::GetTempPath(), $name))
$work = New-Item -ItemType Directory -Path $dir
try {
    # Only remap COM identity, private profile/log paths and explicitly requested display inputs.
    # Fail closed if the source changes, particularly if settings would use the normal profile.
    $edits = [ordered]@{
        'A1E45D10-6C2B-4B9E-9A11-5E80D2010001' = $connect.ToString('D')
        'A1E45D10-6C2B-4B9E-9A11-5E80D2010002' = $pane.ToString('D')
        '"EnhancedSearchAddIn.Connect"' = '"' + $name + '.Connect"'
        '"EnhancedSearchAddIn.TaskPaneControl"' = '"' + $name + '.Pane"'
        'Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData)' = 'NativeBootstrap.AssemblyDir'
        'Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData)' = 'NativeBootstrap.AssemblyDir'
        'WordEnhancedSearch.Storage.v1' = "$name.Storage.v1"
    }
    if ($Theme -ne 'System') {
        $dark = ($Theme -eq 'Dark').ToString().ToLowerInvariant()
        $edits['bool Dark = IsDarkTheme();'] = "bool Dark = $dark;"
    }
    if ($ScalePercent) {
        $dpi = [int](96 * $ScalePercent / 100)
        $edits['int dpi = GetDeviceCaps(dc, 88);'] = "int dpi = $dpi;"
    }
    $matched = @{}
    $sources = foreach ($file in Get-ChildItem -LiteralPath (Join-Path $root 'win-com') -Filter '*.cs' -File) {
        $source = [IO.File]::ReadAllText($file.FullName)
        foreach ($pattern in $edits.Keys) {
            if ($source.Contains($pattern)) {
                $source = $source.Replace($pattern, $edits[$pattern])
                $matched[$pattern] = $true
            }
        }
        if ($ScalePercent -and $file.Name -eq 'SearchPaneControl.cs') {
            # A real point font still uses the machine DPI. Simulate its pixel size as well
            # as the layout, without changing the system font or double-scaling on high-DPI PCs.
            $fonts = [regex]'new Font\(("[^"]+"), ([\d.]+F), (FontStyle\.\w+)\)'
            if (!$fonts.IsMatch($source) -or $fonts.Replace($source, '').Contains('new Font(')) {
                throw 'Check the test font sizes against the current pane source.'
            }
            $source = $fonts.Replace($source, ('new Font($1, $2 * ' + $dpi + 'f / 72f, $3, GraphicsUnit.Pixel)'))
        }
        $copy = Join-Path $dir $file.Name
        [IO.File]::WriteAllText($copy, $source, [Text.Encoding]::UTF8)
        $copy
    }
    foreach ($pattern in $edits.Keys) {
        if (!$matched[$pattern]) { throw "Missing isolation or display setting in source: $pattern" }
    }
    $out = New-Item -ItemType Directory -Path (Join-Path $dir "native\$arch") -Force
    Copy-Item -LiteralPath $native -Destination $out.FullName
    $dll = Join-Path $dir $(if ($HostApp -eq 'Layout') { 'EnhancedSearchAddIn.dll' } else { "$name.dll" })
    $defines = @()
    if ($TraceStartup) { $defines += '/define:PANE_TIMING' }
    & (Join-Path $framework 'csc.exe') /nologo /target:library /platform:x64 /optimize+ @defines "/out:$dll" `
        /reference:System.dll /reference:System.Core.dll /reference:System.Drawing.dll /reference:System.Windows.Forms.dll `
        /reference:System.Web.Extensions.dll /reference:Microsoft.CSharp.dll @sources
    if ($LASTEXITCODE) { throw "Could not compile the private $HostApp test copy." }

    Write-Host "$HostApp $arch $($image.Version) test $name (theme $Theme, scale $ScalePercent, 0 means system)"
    if ($HostApp -eq 'Layout' -and ($PreferencesOnly -or $ScalePercent -eq 200)) {
        # A short-lived process keeps the private DLL unlocked for cleanup. No windows are shown.
        & $hostExe -NoProfile -STA -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'preferences-smoke.ps1') -BinDir $dir
        if ($LASTEXITCODE) { throw 'Private preferences check failed.' }
        if ($PreferencesOnly) { return }
    }
    $driver = Join-Path $dir 'PaneSmoke.exe'
    $tests = @('office-pane-smoke.cs', 'wps-pane-smoke.cs') | ForEach-Object { Join-Path $PSScriptRoot $_ }
    if ($CrossScreen) {
        if ($RequireMixedDpi) { $tests += '/define:REQUIRE_MIXED_DPI' }
        $tests += '/reference:System.Drawing.dll', '/reference:System.Windows.Forms.dll',
            (Join-Path $PSScriptRoot 'display-probe.cs'), (Join-Path $PSScriptRoot 'word-monitor-smoke.cs')
    }
    & (Join-Path $framework 'csc.exe') /nologo /codepage:65001 /target:exe "/platform:$arch" "/out:$driver" `
        /reference:System.dll /reference:System.Core.dll /reference:Microsoft.CSharp.dll `
        "/reference:$framework\WPF\WindowsBase.dll" "/reference:$framework\WPF\UIAutomationClient.dll" `
        "/reference:$framework\WPF\UIAutomationTypes.dll" @tests
    if ($LASTEXITCODE) { throw 'Could not compile the docked pane driver.' }

    if ($HostApp -eq 'Layout') {
        # Keep focus checks off the interactive desktop, with no COM registration.
        Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'pane-layout-smoke.ps1') -Destination $dir
        Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'isolated-input.cs') -Destination $dir
        Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'adapter-range-smoke.cs') -Destination $dir
        & $driver Layout $hostExe $ScalePercent
        if ($LASTEXITCODE) { throw 'Standalone layout check failed.' }
        return
    }
    $target = if ($HostApp -eq 'WPS') { 'WpsWithTemporaryEntry' } else { 'Word' }
    & $driver $target $hostExe $dll $connect $pane
    $driverExit = $LASTEXITCODE
    $log = Join-Path $dir 'WordEnhancedSearch\logs\addin.log'
    # A private desktop can still receive a modifier with an arrow. A modified
    # shortcut does not exercise the expected navigation path. Never resend keys.
    if ($TraceStartup -and (Test-Path -LiteralPath $log) -and
        (Select-String -LiteralPath $log -Pattern '\[PaneStartup\] result arrow=(Up|Down), (Control|Shift|Alt)\b' -Quiet)) {
        throw "Expected plain arrow keys. The host reported a modifier in the pane trace (worker exit $driverExit)."
    }
    if ($driverExit) { throw "$HostApp pane test failed." }
    if (Select-String -LiteralPath $log -Pattern '\[ERROR\]|SelectMatch failed|CreateCTP failed' -Quiet) {
        throw 'The private plug-in logged an error, a failed selection or a fallback window.'
    }
} finally {
    if ($TraceStartup) {
        $timing = Join-Path $dir 'WordEnhancedSearch\logs\addin.log'
        if (Test-Path -LiteralPath $timing) {
            Select-String -LiteralPath $timing -SimpleMatch '[PaneStartup]' -ErrorAction SilentlyContinue |
                ForEach-Object { Write-Host $_.Line }
        }
    }
    $path = (Resolve-Path -LiteralPath $work.FullName).ProviderPath
    if ($path -ne $dir -or $work.Name -ne $name -or
        (Get-Item -LiteralPath $path).Attributes -band [IO.FileAttributes]::ReparsePoint -or
        @(Get-ChildItem -LiteralPath $path -Recurse -Force -Attributes ReparsePoint).Count) {
        throw "Unexpected test directory. Refusing cleanup of $path"
    }
    Remove-Item -LiteralPath $path -Recurse -Force
    if (Test-Path -LiteralPath $path) { throw "Temporary test directory remains: $path" }
}
