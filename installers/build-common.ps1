# Shared inputs for local builds, the installer and release packaging.
. (Join-Path $PSScriptRoot 'windows-x64.ps1')
function Resolve-EnhancedSearchBuildPath {
    param([Parameter(Mandatory)][string]$Path)
    # PowerShell 5.1 can fall back to $PSHOME when the working directory contains
    # brackets. Keep build arguments relative to the source root in every shell.
    $base = Split-Path -Parent $PSScriptRoot
    return [IO.Path]::GetFullPath([IO.Path]::Combine($base, $Path))
}

function Get-EnhancedSearchVersion {
    param([string]$Expected)
    $source = Join-Path (Split-Path -Parent $PSScriptRoot) 'win-com\ProductInfo.cs'
    $matchesInSource = [regex]::Matches([IO.File]::ReadAllText($source), '(?m)^\s*public const string Version = "(\d+\.\d+\.\d+)";\s*$')
    if ($matchesInSource.Count -ne 1) { throw 'Expected one product version in win-com/ProductInfo.cs.' }
    $value = $matchesInSource[0].Groups[1].Value
    if ($value -cne ([version]$value).ToString(3)) { throw "Invalid product version: $value" }
    if ($Expected -and $Expected -cne $value) { throw "Version mismatch: expected $Expected, source is $value." }
    return $value
}

function Assert-EnhancedSearchVersion {
    param([string]$Path, [string]$Version)
    Assert-X64Image $Path
    $info = [Diagnostics.FileVersionInfo]::GetVersionInfo($Path)
    if ($info.ProductVersion -cne $Version -or $info.FileVersion -cne "$Version.0" -or
        [Reflection.AssemblyName]::GetAssemblyName($Path).Version.ToString() -cne "$Version.0") {
        throw "Expected product $Version. Rebuild $Path"
    }
}

function Assert-BuildPath {
    param([string]$Root, [string]$Path)
    $full = [IO.Path]::GetFullPath($Path)
    if (!$full.StartsWith($Root.TrimEnd('\') + '\', [StringComparison]::OrdinalIgnoreCase)) {
        throw "Unexpected build path: $full"
    }
    for ($p = $full; $p -and $p -ne $Root; $p = [IO.Path]::GetDirectoryName($p)) {
        $item = Get-Item -LiteralPath $p -Force -ErrorAction SilentlyContinue
        if ($item -and $item.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw "Unexpected link: $p" }
    }
}

function Assert-PortableBinary {
    param([string]$Path)
    $bytes = [IO.File]::ReadAllBytes($Path)
    $source = Split-Path -Parent $PSScriptRoot
    foreach ($encoding in [Text.Encoding]::UTF8, [Text.Encoding]::Unicode) {
        $text = $encoding.GetString($bytes).Replace('\','/')
        foreach ($prefix in $source,$env:USERPROFILE,$env:CARGO_HOME,$env:RUSTUP_HOME) {
            if (!$prefix -or $prefix.Length -le 3) { continue }
            $needle = $prefix.Replace('\','/').TrimEnd('/') + '/'
            if ($text.IndexOf($needle,[StringComparison]::OrdinalIgnoreCase) -ge 0) {
                throw "Local build path in $([IO.Path]::GetFileName($Path)). Rebuild the binaries with build.ps1."
            }
        }
        if ($text -match '[a-z]:/users/[^/\x00\r\n]+/(?:\.cargo|\.rustup|AppData)/') {
            throw "Windows user path in $([IO.Path]::GetFileName($Path)). Rebuild the binaries with build.ps1."
        }
    }
}

function Get-WpsPackageFiles {
    $names = [IO.File]::ReadAllLines((Join-Path $PSScriptRoot 'wps-files.txt'))
    if ($names.Count -ne @($names | Sort-Object -Unique).Count -or
        ($names -cnotmatch '^(?:core/(?:src/(?:bridge|engine|i18n)|ui)/[\w-]+\.(?:js|css|html)|index\.html|main\.js|wps-search-adapter\.js|ribbon\.xml|taskpane\.html)$')) {
        throw 'Invalid or duplicate WPS package name.'
    }
    foreach ($required in 'taskpane.html','index.html','ribbon.xml','main.js','wps-search-adapter.js','core/ui/index.html') {
        if ($names -cnotcontains $required) { throw "Missing WPS package entry: $required" }
    }
    return $names
}

function Get-WpsTaskPaneHtml {
    $root = Split-Path -Parent $PSScriptRoot
    $html = [IO.File]::ReadAllText((Join-Path $root 'core\ui\index.html'))
    $html = $html.Replace('href="styles.css"', 'href="core/ui/styles.css"')
    $html = $html.Replace('src="../src/', 'src="core/src/').Replace('src="app.js"', 'src="core/ui/app.js"')
    $html = $html.Replace('<!-- Optional WPS JSAPI host adapter when running inside WPS JSAPI -->', '<script src="wps-search-adapter.js"></script>')
    $files = @(Get-WpsPackageFiles)
    foreach ($match in [regex]::Matches($html, '(?:src|href)="([^"]+)"')) {
        if ($files -cnotcontains $match.Groups[1].Value) { throw "Missing taskpane resource: $($match.Value)" }
    }
    foreach ($script in 'wps-search-adapter.js','core/ui/app.js') {
        if (!$html.Contains('src="' + $script + '"')) { throw "Missing taskpane script: $script" }
    }
    return $html
}

# Use the exact same WPS files and installation scripts in both ZIPs.
function Get-VerifiedWpsFiles {
    $root = Split-Path -Parent $PSScriptRoot
    $folder = 'dist/wps-js/EnhancedSearch_1.0.0'
    'installers/install-wps-js.sh'
    'installers/uninstall-wps-js.sh'
    'installers/wps-files.txt'
    'installers/wps-profile.py'
    'installers/install-wps-js.ps1'
    'installers/windows-x64.ps1'
    'installers/WindowsArchitecture.cs'
    foreach ($name in Get-WpsPackageFiles) {
        $relative = "$folder/$name"
        $path = Join-Path $root $relative
        Assert-BuildPath $root $path
        if ($name -eq 'taskpane.html') {
            if ([IO.File]::ReadAllText($path) -cne (Get-WpsTaskPaneHtml)) { throw "Stale WPS template: $name" }
        } else {
            $source = if ($name.StartsWith('core/')) { $name } else { "wps-js/$name" }
            if ((Get-FileHash -LiteralPath $path).Hash -ne (Get-FileHash -LiteralPath (Join-Path $root $source)).Hash) {
                throw "Rebuild the stale WPS package: $name"
            }
        }
        $relative
    }
}
