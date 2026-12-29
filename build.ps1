param(
    [switch]$SkipRustBuild,
    [switch]$RequireX86
)

$ErrorActionPreference = "Stop"
$root = $PSScriptRoot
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

New-Item -ItemType Directory -Force -Path (Join-Path $distWin "native\x64"), $distWps | Out-Null
Get-ChildItem -Path $distWin -Filter "*.old.*" -Recurse -ErrorAction SilentlyContinue | ForEach-Object {
    try { Remove-Item -Force $_.FullName -ErrorAction Stop } catch {}
}

# 1. Build Rust core cdylib (x64 + optional/required x86 for 32-bit Word/WPS)
$rustDir = Join-Path $root "rust-core"
$x86Target = $null
if (-not $SkipRustBuild) {
    Write-Host "[Plugin 1] Building Rust core (release x64) ..."
    Push-Location $rustDir
    try {
        cargo build --release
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
            cargo build --release --target $x86Target
            if ($LASTEXITCODE -ne 0) {
                if ($RequireX86) { throw "x86 Rust build ($x86Target) failed ($LASTEXITCODE)" }
                Write-Warning "[Plugin 1] Optional x86 Rust build failed ($LASTEXITCODE); continuing with x64 only."
            }
        } elseif ($RequireX86) {
            throw "RequireX86 was specified, but no usable 32-bit Rust target (i686-pc-windows-msvc or i686-pc-windows-gnu + i686-w64-mingw32-gcc) was found."
        }
    } finally {
        Pop-Location
    }
}

$rustDll = Join-Path $rustDir "target\release\enhanced_search_core.dll"
if (-not (Test-Path $rustDll)) { throw "Missing Rust DLL: $rustDll" }
$destRustDll = Join-Path $distWin "native\x64\enhanced_search_core.dll"
if ((-not $SkipRustBuild) -or (-not (Test-Path $destRustDll))) {
    try {
        Copy-Item -Force $rustDll $destRustDll
    } catch {
        Move-Item -Force $destRustDll ($destRustDll + ".old." + [Guid]::NewGuid().ToString("N").Substring(0, 6))
        Copy-Item -Force $rustDll $destRustDll
    }
}

$rust32Candidates = @(
    (Join-Path $rustDir "target\i686-pc-windows-msvc\release\enhanced_search_core.dll"),
    (Join-Path $rustDir "target\i686-pc-windows-gnu\release\enhanced_search_core.dll")
)
$rust32Dll = $rust32Candidates | Where-Object { Test-Path $_ } | Select-Object -First 1
if ($rust32Dll) {
    New-Item -ItemType Directory -Force -Path (Join-Path $distWin "native\x86") | Out-Null
    Copy-Item -Force $rust32Dll (Join-Path $distWin "native\x86\enhanced_search_core.dll")
}

# 2. Compile zero-browser WinForms COM Add-in (auto-discover all win-com\*.cs)
$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (-not (Test-Path $csc)) { $csc = "C:\Windows\Microsoft.NET\Framework\v4.0.30319\csc.exe" }
if (-not (Test-Path $csc)) { throw "Could not locate .NET Framework 4.x csc.exe" }

$outDll = Join-Path $distWin "EnhancedSearchAddIn.dll"
if (Test-Path $outDll) {
    try {
        [IO.File]::OpenWrite($outDll).Close()
    } catch {
        $bak = $outDll + ".old." + [Guid]::NewGuid().ToString("N").Substring(0, 6)
        Write-Host "[Plugin 1] Host currently holds $outDll; staging previous file to $(Split-Path -Leaf $bak)"
        Move-Item -Force $outDll $bak
    }
}

$csFiles = @(Get-ChildItem -Path (Join-Path $root "win-com") -Filter "*.cs" | Sort-Object Name | ForEach-Object { $_.FullName })
if ($csFiles.Count -eq 0) { throw "No C# source files found under win-com\" }

Write-Host "[Plugin 1] Compiling zero-browser WinForms COM shell ($($csFiles.Count) files): $outDll ..."
$args = @(
    "/nologo",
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

# 3. Assemble macOS/Linux WPS JSAPI offline package (clean core/ to avoid nested core/core/)
$destCore = Join-Path $distWps "core"
if (Test-Path $destCore) { Remove-Item -Recurse -Force $destCore }
Copy-Item -Force (Join-Path $root "wps-js\ribbon.xml") $distWps
Copy-Item -Force (Join-Path $root "wps-js\index.html") $distWps
Copy-Item -Force (Join-Path $root "wps-js\main.js") $distWps
Copy-Item -Force (Join-Path $root "wps-js\wps-search-adapter.js") $distWps
Copy-Item -Recurse -Force (Join-Path $root "core") $destCore

$coreHtml = Get-Content -Raw -Encoding UTF8 (Join-Path $root "core\ui\index.html")
$wpsHtml = $coreHtml -replace 'href="styles\.css"', 'href="core/ui/styles.css"'
$wpsHtml = $wpsHtml -replace 'src="\.\./src/', 'src="core/src/'
$wpsHtml = $wpsHtml -replace 'src="app\.js"', 'src="core/ui/app.js"'
$wpsHtml = $wpsHtml -replace '<!-- Optional WPS JSAPI host adapter when running inside WPS JSAPI -->', '<script src="wps-search-adapter.js"></script>'
if ($wpsHtml -match 'src="\.\./src/') { throw "Unrewritten relative script path detected in taskpane.html" }
[System.IO.File]::WriteAllText((Join-Path $distWps "taskpane.html"), $wpsHtml, (New-Object System.Text.UTF8Encoding($false)))

Write-Host "[Plugin 1] Build complete (ZERO WebView2):"
Write-Host "  Win COM : $distWin"
Write-Host "  WPS JS  : $distWps"
