[CmdletBinding()]
param([switch]$SkipRustBuild)

$ErrorActionPreference = "Stop"
$root = $PSScriptRoot
. (Join-Path $root 'installers\build-common.ps1')
$version = Get-EnhancedSearchVersion
$env:PATH = "$env:USERPROFILE\.cargo\bin;$env:PATH"

$inet = Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Internet Settings' -ErrorAction SilentlyContinue
if ($inet.ProxyEnable -eq 1 -and $inet.ProxyServer) {
    $rawProxy = [string]$inet.ProxyServer
    $p = $rawProxy
    if ($rawProxy -match '(?:^|;)https?=([^;]+)') { $p = $Matches[1] }
    if ($p -notmatch '^https?://') { $p = "http://$p" }
    $env:HTTP_PROXY = $p
    $env:HTTPS_PROXY = $p
}

$distWin = Join-Path $root "dist\win-com"
$distWps = Join-Path $root "dist\wps-js\EnhancedSearch_1.0.0"

foreach ($dir in $distWin, $distWps) { Assert-BuildPath $root $dir }

# 1. Pin the target even when Cargo or the active toolchain defaults to another architecture.
$rustDir = Join-Path $root "rust-core"
$targetDir = Join-Path $rustDir 'target'
$target = 'x86_64-pc-windows-msvc'
if (-not $SkipRustBuild) {
    Write-Host "[Plugin 1] Building Rust core (release x64) ..."
    $originalFlags = $env:CARGO_ENCODED_RUSTFLAGS
    Push-Location -LiteralPath $rustDir
    try {
        # Rust panics can retain file!() paths even after stripping symbols.
        # Cargo's encoded format keeps paths with spaces in a single argument.
        $flags = @()
        if ($originalFlags) { $flags += $originalFlags }
        elseif ($env:RUSTFLAGS) { $flags += @($env:RUSTFLAGS -split '\s+' | Where-Object { $_ }) }
        if ($env:USERPROFILE) { $flags += "--remap-path-prefix=$env:USERPROFILE=/user" }
        if ($env:CARGO_HOME) { $flags += "--remap-path-prefix=$env:CARGO_HOME=/cargo" }
        if ($env:RUSTUP_HOME) { $flags += "--remap-path-prefix=$env:RUSTUP_HOME=/rustup" }
        $flags += "--remap-path-prefix=$root=/project"
        $env:CARGO_ENCODED_RUSTFLAGS = $flags -join [char]31
        cargo build --locked --release --target $target --target-dir $targetDir
        if ($LASTEXITCODE -ne 0) { throw "cargo build failed: $LASTEXITCODE" }

    } finally {
        $env:CARGO_ENCODED_RUSTFLAGS = $originalFlags
        Pop-Location
    }
}

# SkipRustBuild reuses Cargo artifacts, never an older DLL already in dist.
$rustDll = Join-Path $targetDir "$target\release\enhanced_search_core.dll"
if (!(Test-Path -LiteralPath $rustDll -PathType Leaf)) { throw "Missing x64 Rust DLL: $rustDll" }
Assert-X64Image $rustDll
$destination = Join-Path $distWin 'native\x64\enhanced_search_core.dll'
Assert-BuildPath $root $destination
$digest = (Get-FileHash -LiteralPath $rustDll).Hash
if (!(Test-Path -LiteralPath $destination) -or (Get-FileHash -LiteralPath $destination).Hash -ne $digest) {
    [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($destination))
    Copy-Item -LiteralPath $rustDll -Destination $destination -Force
    if ((Get-FileHash -LiteralPath $destination).Hash -ne $digest) { throw 'Copy failed for x64' }
}

# 2. Compile zero-browser WinForms COM Add-in (auto-discover all win-com\*.cs)
$csc = "$env:SystemRoot\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (-not (Test-Path $csc)) { throw "Could not locate .NET Framework 4.x csc.exe" }

$outDll = Join-Path $distWin "EnhancedSearchAddIn.dll"
Assert-BuildPath $root $outDll
if (Test-Path -LiteralPath $outDll) {
    try {
        [IO.File]::OpenWrite($outDll).Close()
    } catch {
        $bak = $outDll + ".old." + [Guid]::NewGuid().ToString("N").Substring(0, 6)
        Write-Host "[Plugin 1] Host currently holds $outDll; staging previous file to $(Split-Path -Leaf $bak)"
        Assert-BuildPath $root $bak
        Move-Item -LiteralPath $outDll -Destination $bak
    }
}

$csFiles = @(Get-ChildItem -LiteralPath (Join-Path $root "win-com") -File -Filter "*.cs" | Sort-Object Name | ForEach-Object { $_.FullName })
if ($csFiles.Count -eq 0) { throw "No C# source files found under win-com\" }

Write-Host "[Plugin 1] Compiling zero-browser WinForms COM shell ($($csFiles.Count) files): $outDll ..."
$args = @(
    "/nologo",
    "/codepage:65001",
    "/target:library",
    "/platform:x64",
    "/optimize+",
    "/out:$outDll",
    "/reference:System.dll",
    "/reference:System.Core.dll",
    "/reference:System.Drawing.dll",
    "/reference:System.Windows.Forms.dll",
    "/reference:System.Web.Extensions.dll",
    "/reference:Microsoft.CSharp.dll"
) + $csFiles

& $csc @args
if ($LASTEXITCODE -ne 0) { throw "csc.exe failed with exit code $LASTEXITCODE" }

Assert-EnhancedSearchVersion $outDll $version

# 3. Copy only the offline files used by the JS installer, without removing a directory tree.
$html = Get-WpsTaskPaneHtml
foreach ($name in Get-WpsPackageFiles) {
    $target = Join-Path $distWps $name
    Assert-BuildPath $root $target
    [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($target))
    if ($name -eq 'taskpane.html') {
        [IO.File]::WriteAllText($target, $html, [Text.UTF8Encoding]::new($false))
    } else {
        $file = if ($name.StartsWith('core/')) { $name } else { "wps-js/$name" }
        $source = Join-Path $root $file
        Assert-BuildPath $root $source
        [IO.File]::Copy($source, $target, $true)
    }
}

Write-Host "[Plugin 1] Build complete v$version (ZERO WebView2):"
Write-Host "  Win COM : $distWin"
Write-Host "  WPS JS  : $distWps"
