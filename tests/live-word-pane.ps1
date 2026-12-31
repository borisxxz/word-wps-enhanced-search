#Requires -Version 5.1
#Requires -PSEdition Desktop
# Optional real Word test. Run in a disposable Office profile with the same bitness as Word.
[CmdletBinding()]
param(
    [ValidateSet('System', 'Light', 'Dark')][string]$Theme = 'System',
    [ValidateSet(0, 100, 125, 150, 200)][int]$ScalePercent = 0
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$word = (Get-Item -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE').GetValue('').Trim('"')
if (!(Test-Path -LiteralPath $word -PathType Leaf)) { throw 'Word is not installed in this registry view.' }
$bin = [IO.BinaryReader]::new([IO.File]::OpenRead($word))
try {
    $bin.BaseStream.Position = 0x3c
    $bin.BaseStream.Position = $bin.ReadInt32() + 4
    $machine = $bin.ReadUInt16()
} finally { $bin.Dispose() }
$arch = if ($machine -eq 0x8664) { 'x64' } elseif ($machine -eq 0x14c) { 'x86' } else { throw 'Expected x86 or x64 Word.' }
if (($arch -eq 'x64') -ne [Environment]::Is64BitProcess) { throw "Run $arch Windows PowerShell to match Word." }
$native = Join-Path $root "dist\win-com\native\$arch\enhanced_search_core.dll"
if (!(Test-Path -LiteralPath $native -PathType Leaf)) { throw "Build the $arch native core before this test." }

$framework = [Runtime.InteropServices.RuntimeEnvironment]::GetRuntimeDirectory()
$refs = @('Microsoft.CSharp', 'System.Core')
foreach ($lib in 'UIAutomationClient', 'UIAutomationTypes', 'WindowsBase') {
    $refs += Join-Path $framework "WPF\$lib.dll"
}
Add-Type -ReferencedAssemblies $refs -TypeDefinition ([IO.File]::ReadAllText((Join-Path $PSScriptRoot 'word-pane-smoke.cs')))

$name = 'EsPane' + [guid]::NewGuid().ToString('N').Substring(0,16)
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
    $sources = foreach ($file in Get-ChildItem -Path (Join-Path $root 'win-com') -Filter '*.cs' -File) {
        $source = [IO.File]::ReadAllText($file.FullName)
        foreach ($pattern in $edits.Keys) {
            if ($source.Contains($pattern)) {
                $source = $source.Replace($pattern, $edits[$pattern])
                $matched[$pattern] = $true
            }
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
    $dll = Join-Path $dir "$name.dll"
    & (Join-Path $framework 'csc.exe') /nologo /target:library /platform:anycpu /optimize+ "/out:$dll" `
        /reference:System.dll /reference:System.Core.dll /reference:System.Drawing.dll /reference:System.Windows.Forms.dll `
        /reference:System.Web.Extensions.dll /reference:Microsoft.CSharp.dll @sources
    if ($LASTEXITCODE) { throw 'Could not compile the private Word test copy.' }
    Write-Host "Word $arch test $name (theme $Theme, scale $ScalePercent, 0 means system)"
    [WordPaneSmoke]::Run($word, $dll, $connect, $pane)
} finally {
    $path = (Resolve-Path -LiteralPath $work.FullName).ProviderPath
    if ($path -ne $dir -or $work.Name -ne $name -or
        (Get-Item -LiteralPath $path).Attributes -band [IO.FileAttributes]::ReparsePoint -or
        @(Get-ChildItem -LiteralPath $path -Recurse -Force -Attributes ReparsePoint).Count) {
        throw "Unexpected test directory. Refusing cleanup of $path"
    }
    Remove-Item -LiteralPath $path -Recurse -Force
}
