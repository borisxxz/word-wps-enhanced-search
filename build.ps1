param(
    [switch]$SkipRustBuild,
    [switch]$RequireX86
)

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

# 1. Build Rust core cdylib (x64 + optional/required x86 for 32-bit Word/WPS)
$rustDir = Join-Path $root "rust-core"
$targetDir = Join-Path $rustDir 'target'
$x86Target = $null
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
        cargo build --locked --release --target-dir $targetDir
        if ($LASTEXITCODE -ne 0) { throw "cargo build failed: $LASTEXITCODE" }

        $installedTargets = ""
        try { $installedTargets = (rustup target list --installed 2>$null) -join "`n" } catch {}
        if ($installedTargets -match 'i686-pc-windows-msvc') {
            $x86Target = 'i686-pc-windows-msvc'
        } elseif (($installedTargets -match 'i686-pc-windows-gnu') -and (Get-Command i686-w64-mingw32-gcc -ErrorAction SilentlyContinue)) {
            $x86Target = 'i686-pc-windows-gnu'
        }

        if ($x86Target) {
            Write-Host "[Plugin 1] Building Rust core (release x86 via $x86Target) ..."
            cargo build --locked --release --target-dir $targetDir --target $x86Target
            if ($LASTEXITCODE -ne 0) {
                if ($RequireX86) { throw "x86 Rust build ($x86Target) failed ($LASTEXITCODE)" }
                $x86Target = $null
                Write-Warning "[Plugin 1] Optional x86 Rust build failed ($LASTEXITCODE); continuing with x64 only."
            }
        } elseif ($RequireX86) {
            throw "RequireX86 was specified, but no usable 32-bit Rust target (i686-pc-windows-msvc or i686-pc-windows-gnu + i686-w64-mingw32-gcc) was found."
        }
    } finally {
        $env:CARGO_ENCODED_RUSTFLAGS = $originalFlags
        Pop-Location
    }
}

# SkipRustBuild reuses Cargo artifacts, never an older DLL already in dist.
$rustDll = Join-Path $targetDir 'release\enhanced_search_core.dll'
if (!(Test-Path -LiteralPath $rustDll -PathType Leaf)) { throw "Missing Rust DLL: $rustDll" }
if ($SkipRustBuild) {
    foreach ($target in 'i686-pc-windows-msvc','i686-pc-windows-gnu') {
        if (Test-Path -LiteralPath (Join-Path $targetDir "$target\release\enhanced_search_core.dll") -PathType Leaf) {
            $x86Target = $target
            break
        }
    }
}
$native = [ordered]@{ x64 = $rustDll }
if ($x86Target) {
    $native.x86 = Join-Path $targetDir "$x86Target\release\enhanced_search_core.dll"
} elseif ($RequireX86) {
    throw "Missing required x86 Rust DLL in $targetDir"
} elseif (Test-Path -LiteralPath (Join-Path $distWin 'native\x86\enhanced_search_core.dll')) {
    throw 'An old x86 DLL is present in dist. Rebuild the x86 target or move the outdated DLL before building x64 only.'
}
foreach ($arch in $native.Keys) {
    $source = $native[$arch]
    $destination = Join-Path $distWin "native\$arch\enhanced_search_core.dll"
    Assert-BuildPath $root $destination
    $digest = (Get-FileHash -LiteralPath $source).Hash
    if ((Test-Path -LiteralPath $destination) -and (Get-FileHash -LiteralPath $destination).Hash -eq $digest) { continue }
    [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($destination))
    Copy-Item -LiteralPath $source -Destination $destination -Force
    if ((Get-FileHash -LiteralPath $destination).Hash -ne $digest) { throw "Copy failed for $arch" }
}

# 2. Compile zero-browser WinForms COM Add-in (auto-discover all win-com\*.cs)
$csc = "$env:SystemRoot\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (-not (Test-Path $csc)) { $csc = "$env:SystemRoot\Microsoft.NET\Framework\v4.0.30319\csc.exe" }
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
    "/platform:anycpu",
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
