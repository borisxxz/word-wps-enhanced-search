#Requires -Version 5.1
# Local only. Builds fresh DLLs, a Windows installer, the WPS JS distribution and a separate test kit.
[CmdletBinding()]
param([string]$Version, [string]$OutputDirectory, [string]$RustToolchain)
$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
. (Join-Path $root 'installers\build-common.ps1')
. (Join-Path $root 'installers\archive.ps1')
$Version = Get-EnhancedSearchVersion -Expected $Version
$tag = "v$Version"
$notes = Join-Path $root "docs\releases\$tag.md"
if (!(Test-Path -LiteralPath $notes -PathType Leaf)) { throw "Missing release notes for $tag." }
if (!$OutputDirectory) { $OutputDirectory = Join-Path $root "dist\release-$tag" }
$destination = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDirectory)
if (Test-Path -LiteralPath $destination) { throw 'Release destination already exists. Choose a new -OutputDirectory.' }

$setup = "WordEnhancedSearch-Setup-$tag.exe"
$wps = "WordEnhancedSearch-WPS-JS-$tag.zip"
$kit = "WordEnhancedSearch-Acceptance-$tag.zip"
$exe = Join-Path $root "dist\$setup"
$desktop = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
$flags = $env:RUSTFLAGS
$encoded = $env:CARGO_ENCODED_RUSTFLAGS
$previousToolchain = $env:RUSTUP_TOOLCHAIN
try {
    # Do not leak the build's proxy / PATH settings or CRT selection into the calling shell.
    if ($RustToolchain) { $env:RUSTUP_TOOLCHAIN = $RustToolchain }
    $env:CARGO_ENCODED_RUSTFLAGS = $null
    $env:RUSTFLAGS = '-C target-feature=+crt-static'
    & $desktop -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root 'build.ps1') -RequireX86
    if ($LASTEXITCODE) { throw 'Universal core build failed.' }
} finally {
    $env:RUSTFLAGS = $flags
    $env:CARGO_ENCODED_RUSTFLAGS = $encoded
    $env:RUSTUP_TOOLCHAIN = $previousToolchain
}
& (Join-Path $root 'tests\native-arch-smoke.ps1') -RequireX86
& (Join-Path $root 'installers\gui-setup\build-installer.ps1') -Version $Version -SkipCoreBuild

function Write-AssetChecksums {
    param([string]$Directory, [string[]]$Names)
    $lines = foreach ($name in $Names | Sort-Object) {
        $hash = (Get-FileHash -LiteralPath (Join-Path $Directory $name) -Algorithm SHA256).Hash.ToLowerInvariant()
        "$hash  $name"
    }
    [IO.File]::WriteAllText((Join-Path $Directory 'SHA256SUMS.txt'), ($lines -join [char]10) + [char]10, [Text.Encoding]::ASCII)
}

# The final directory appears only after the extracted packages pass their checks.
$parent = [IO.Path]::GetDirectoryName($destination)
$stageName = '.es_release_' + [guid]::NewGuid().ToString('N')
$stage = Join-Path $parent $stageName
Assert-BuildPath $parent $destination
Assert-BuildPath $parent $stage
if (!(Test-Path -LiteralPath $parent -PathType Container)) { throw "No output parent directory: $parent" }
if ((Get-Item -LiteralPath $parent -Force).Attributes -band [IO.FileAttributes]::ReparsePoint) { throw 'Linked release parent.' }
$created = New-Item -ItemType Directory -Path $stage
try {
    [IO.File]::Copy($exe, (Join-Path $stage $setup))
    [IO.File]::Copy($notes, (Join-Path $stage "Release-$tag.md"))
    $files = @('LICENSE','WPS-JS.md') + @(Get-VerifiedWpsFiles)
    New-VerifiedPackage -Root $root -Files $files -OutputPath (Join-Path $stage $wps) -Manifest SHA256SUMS.txt | Out-Null
    Write-AssetChecksums $stage @($setup,$wps,"Release-$tag.md")

    $qa = (New-Item -ItemType Directory -Path (Join-Path $stage 'qa')).FullName
    & (Join-Path $root 'tests\build-acceptance.ps1') -OutputPath (Join-Path $qa $kit) -SetupPath $exe | Out-Null
    Write-AssetChecksums $qa @($kit)
    & (Join-Path $root 'tests\release-smoke.ps1') -Directory $stage

    if ($created.FullName -ne $stage -or $created.Parent.FullName -ne $parent -or
        [IO.Path]::GetDirectoryName($destination) -ne $parent -or (Test-Path -LiteralPath $destination)) {
        throw 'Unexpected release path.'
    }
    Assert-BuildPath $parent $stage
    [IO.Directory]::Move($stage, $destination)
    Write-Host "PASS $tag release files in $destination. Separate acceptance kit in qa."
} finally {
    if (Test-Path -LiteralPath $stage) {
        $item = Get-Item -LiteralPath $stage -Force
        if ($item.FullName -ne $created.FullName -or $item.Name -ne $stageName -or $item.Parent.FullName -ne $parent -or
            $item.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw 'Unexpected release staging folder.' }
        if (Get-ChildItem -LiteralPath $stage -Force -Recurse | Where-Object { $_.Attributes -band [IO.FileAttributes]::ReparsePoint }) {
            throw 'Unexpected link in staging folder.'
        }
        Remove-Item -LiteralPath $stage -Recurse -Force
    }
}
