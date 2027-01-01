param(
    [string]$Version,
    [switch]$SkipCoreBuild
)

$ErrorActionPreference = "Stop"
$setupDir = $PSScriptRoot
$pluginRoot = Split-Path -Parent (Split-Path -Parent $setupDir)

. (Join-Path $pluginRoot 'installers\build-common.ps1')
$Version = Get-EnhancedSearchVersion -Expected $Version
$outExe = Join-Path $pluginRoot "dist\WordEnhancedSearch-Setup-v$Version.exe"
Assert-BuildPath $pluginRoot $outExe

if (-not $SkipCoreBuild) {
    Write-Host "[Installer 1] Building plugin core first..."
    & (Join-Path $pluginRoot "build.ps1") -SkipRustBuild
}

$winComDir = Join-Path $pluginRoot "dist\win-com"
$dllPath = Join-Path $winComDir "EnhancedSearchAddIn.dll"
$native64 = Join-Path $winComDir "native\x64\enhanced_search_core.dll"
$native32 = Join-Path $winComDir "native\x86\enhanced_search_core.dll"
foreach ($file in $dllPath,$native64,$native32) { Assert-BuildPath $pluginRoot $file }
if (-not (Test-Path -LiteralPath $dllPath) -or (-not (Test-Path -LiteralPath $native64) -and -not (Test-Path -LiteralPath $native32))) {
    throw "Missing build output in $winComDir. Run build.ps1 first."
}

Assert-EnhancedSearchVersion $dllPath $Version
foreach ($file in $dllPath,$native64,$native32) {
    if (Test-Path -LiteralPath $file -PathType Leaf) { Assert-PortableBinary $file }
}

$tmpDir = Join-Path ([IO.Path]::GetTempPath()) ("es_setup_build_" + [Guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path $tmpDir | Out-Null

try {
    # 1. Generate multi-resolution PNG-in-ICO app icon (16, 32, 48, 256)
    Add-Type -AssemblyName System.Drawing
    $icoPath = Join-Path $tmpDir "app.ico"
    $sizes = @(16, 32, 48, 256)
    $pngList = New-Object System.Collections.Generic.List[byte[]]

    foreach ($sz in $sizes) {
        $bmp = New-Object System.Drawing.Bitmap($sz, $sz, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
        $g = [System.Drawing.Graphics]::FromImage($bmp)
        $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
        $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
        $g.Clear([System.Drawing.Color]::Transparent)
        $s = $sz / 64.0

        $path = New-Object System.Drawing.Drawing2D.GraphicsPath
        $rad = [float](14 * $s); $d = $rad * 2
        $rx = [float](2 * $s); $ry = [float](2 * $s); $rw = [float](60 * $s); $rh = [float](60 * $s)
        $path.AddArc($rx, $ry, $d, $d, 180, 90)
        $path.AddArc($rx + $rw - $d, $ry, $d, $d, 270, 90)
        $path.AddArc($rx + $rw - $d, $ry + $rh - $d, $d, $d, 0, 90)
        $path.AddArc($rx, $ry + $rh - $d, $d, $d, 90, 90)
        $path.CloseFigure()

        $br = New-Object System.Drawing.Drawing2D.LinearGradientBrush(
            (New-Object System.Drawing.PointF(0, 0)),
            (New-Object System.Drawing.PointF($sz, $sz)),
            [System.Drawing.Color]::FromArgb(37, 99, 235),
            [System.Drawing.Color]::FromArgb(29, 78, 216))
        $g.FillPath($br, $path)

        $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::White, [float]([Math]::Max(1.6, 5.2 * $s)))
        $pen.StartCap = [System.Drawing.Drawing2D.LineCap]::Round
        $pen.EndCap = [System.Drawing.Drawing2D.LineCap]::Round
        $g.DrawEllipse($pen, [float](16 * $s), [float](16 * $s), [float](23 * $s), [float](23 * $s))
        $g.DrawLine($pen, [float](36.5 * $s), [float](36.5 * $s), [float](48 * $s), [float](48 * $s))

        $starBr = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(254, 240, 138))
        $g.FillEllipse($starBr, [float](42 * $s), [float](13 * $s), [float](9 * $s), [float](9 * $s))

        $ms = New-Object System.IO.MemoryStream
        $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
        $pngList.Add($ms.ToArray())
        $ms.Dispose(); $starBr.Dispose(); $pen.Dispose(); $br.Dispose(); $path.Dispose(); $g.Dispose(); $bmp.Dispose()
    }

    $icoFs = [IO.File]::Create($icoPath)
    $bw = New-Object System.IO.BinaryWriter($icoFs)
    $bw.Write([UInt16]0); $bw.Write([UInt16]1); $bw.Write([UInt16]$sizes.Count)
    $offset = 6 + 16 * $sizes.Count
    for ($i = 0; $i -lt $sizes.Count; $i++) {
        $dim = if ($sizes[$i] -ge 256) { [byte]0 } else { [byte]$sizes[$i] }
        $bw.Write($dim); $bw.Write($dim); $bw.Write([byte]0); $bw.Write([byte]0)
        $bw.Write([UInt16]1); $bw.Write([UInt16]32)
        $bw.Write([UInt32]$pngList[$i].Length)
        $bw.Write([UInt32]$offset)
        $offset += $pngList[$i].Length
    }
    for ($i = 0; $i -lt $sizes.Count; $i++) { $bw.Write($pngList[$i]) }
    $bw.Close(); $icoFs.Close()

    # 2. Pack Payload.zip
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $stageDir = Join-Path $tmpDir "payload"
    New-Item -ItemType Directory -Force -Path $stageDir | Out-Null
    Copy-Item -LiteralPath $dllPath -Destination $stageDir -Force
    Copy-Item -LiteralPath $icoPath -Destination $stageDir -Force
    if (Test-Path -LiteralPath $native64) {
        New-Item -ItemType Directory -Force -Path (Join-Path $stageDir "native\x64") | Out-Null
        Copy-Item -LiteralPath $native64 -Destination (Join-Path $stageDir "native\x64") -Force
    }
    if (Test-Path -LiteralPath $native32) {
        New-Item -ItemType Directory -Force -Path (Join-Path $stageDir "native\x86") | Out-Null
        Copy-Item -LiteralPath $native32 -Destination (Join-Path $stageDir "native\x86") -Force
    }

    $zipPath = Join-Path $tmpDir "Payload.zip"
    [System.IO.Compression.ZipFile]::CreateFromDirectory($stageDir, $zipPath, [System.IO.Compression.CompressionLevel]::Optimal, $false)

    # 3. Compile standalone GUI Setup.exe
    $csc = "$env:SystemRoot\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
    if (-not (Test-Path $csc)) { $csc = "$env:SystemRoot\Microsoft.NET\Framework\v4.0.30319\csc.exe" }
    $manifest = Join-Path $tmpDir "setup.manifest"
    [xml]$manifestXml = [IO.File]::ReadAllText((Join-Path $setupDir 'setup.manifest'))
    $manifestXml.assembly.assemblyIdentity.SetAttribute('version', "$Version.0")
    $manifestXml.Save($manifest)
    $selfCleanup = Join-Path $setupDir "RemoveSelf.ps1"
    $csFiles = @(
        (Join-Path $pluginRoot "win-com\ProductInfo.cs"),
        (Join-Path $setupDir "SetupConfig.cs"),
        (Join-Path $setupDir "SetupFiles.cs"),
        (Join-Path $setupDir "SetupRegistry.cs"),
        (Join-Path $setupDir "SetupWizard.cs")
    )

    Write-Host "[Installer 1] Compiling single-file GUI installer: $outExe ..."
    & $csc /nologo /codepage:65001 /target:winexe /optimize+ /platform:anycpu /out:$outExe `
        /win32icon:$icoPath `
        /win32manifest:$manifest `
        "/resource:$zipPath,Payload.zip" `
        "/resource:$selfCleanup,RemoveSelf.ps1" `
        /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll `
        /r:System.IO.Compression.dll /r:System.IO.Compression.FileSystem.dll `
        $csFiles
    if ($LASTEXITCODE -ne 0) { throw "csc.exe failed ($LASTEXITCODE)" }

    Assert-EnhancedSearchVersion $outExe $Version
    $kb = [Math]::Round((Get-Item -LiteralPath $outExe).Length / 1KB, 1)
    Write-Host "[Installer 1] Built successfully: $outExe ($kb KB)" -ForegroundColor Green
} finally {
    $path = Get-Item -LiteralPath $tmpDir -Force
    if ($path.FullName -ne [IO.Path]::GetFullPath($tmpDir) -or $path.Name -notmatch '^es_setup_build_[0-9a-f]{32}$' -or
        $path.Parent.FullName -ne [IO.DirectoryInfo]::new([IO.Path]::GetTempPath()).FullName.TrimEnd('\') -or
        ($path.Attributes -band [IO.FileAttributes]::ReparsePoint)) { throw 'Unexpected setup build folder.' }
    if (Get-ChildItem -LiteralPath $path.FullName -Recurse -Force | Where-Object { $_.Attributes -band [IO.FileAttributes]::ReparsePoint }) {
        throw 'Unexpected link inside setup build folder.'
    }
    Remove-Item -LiteralPath $path.FullName -Recurse -Force
}
