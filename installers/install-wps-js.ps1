param([switch]$Uninstall)
$ErrorActionPreference = 'Stop'
# Keep removal available after a host change. Never start WPS to detect its bitness.
if (!$Uninstall) {
    . (Join-Path $PSScriptRoot 'windows-x64.ps1')
    $wpsArch = [PluginSetup.WindowsArchitecture]::HostArchitecture('WPS')
    if ($wpsArch -and $wpsArch -ne 'x64') { throw "仅支持 x64 版 WPS 文字。检测结果为 $wpsArch，未更改插件配置。" }
}
$pluginName = 'EnhancedSearch'
$pluginVer = '1.0.0'
$folder = "$($pluginName)_$pluginVer"
if (!$env:APPDATA -or ![IO.Path]::IsPathRooted($env:APPDATA)) { throw 'Invalid APPDATA.' }
$addons = [IO.Path]::GetFullPath((Join-Path $env:APPDATA 'kingsoft\wps\jsaddons'))
$target = Join-Path $addons $folder
$xml = Join-Path $addons 'publish.xml'
$source = Join-Path (Split-Path -Parent $PSScriptRoot) "dist\wps-js\$folder"

function Assert-PhysicalPath([string]$Path, [string]$Base) {
    $full = [IO.Path]::GetFullPath($Path)
    if (!$full.StartsWith($Base.TrimEnd('\') + '\', [StringComparison]::OrdinalIgnoreCase)) { throw 'Unexpected file path.' }
    for ($p = $full; $p -and $p -ne $Base; $p = [IO.Path]::GetDirectoryName($p)) {
        $item = Get-Item -LiteralPath $p -Force -ErrorAction SilentlyContinue
        if ($item -and ($item.Attributes -band [IO.FileAttributes]::ReparsePoint)) { throw "Unexpected link: $p" }
    }
}

Assert-PhysicalPath $xml $env:APPDATA
Assert-PhysicalPath $target $env:APPDATA
$doc = [Xml.XmlDocument]::new()
$doc.XmlResolver = $null
$doc.PreserveWhitespace = $true
$initial = $null
if ([IO.File]::Exists($xml)) {
    $initial = (Get-FileHash -LiteralPath $xml).Hash
    $settings = [Xml.XmlReaderSettings]::new()
    $settings.DtdProcessing = 'Prohibit'
    $settings.XmlResolver = $null
    $reader = [Xml.XmlReader]::Create($xml, $settings)
    try { $doc.Load($reader) } finally { $reader.Close() }
    if ($doc.DocumentElement.Name -cne 'jsplugins') { throw 'Unexpected publish.xml root element.' }
} else {
    $doc.LoadXml('<?xml version="1.0" encoding="UTF-8"?><jsplugins/>')
}
$root = $doc.DocumentElement
$matchesInFile = @($root.SelectNodes('jsplugin') | Where-Object {
    $_.GetAttribute('name') -ceq $pluginName -and $_.GetAttribute('version') -ceq $pluginVer -and
    $_.GetAttribute('type') -cin @('wps','')
})
if ($Uninstall -and !$matchesInFile.Count) { Write-Host '[OK] No matching WPS registration.'; return }
$enabled = if ($matchesInFile.Count) { $matchesInFile[0].GetAttribute('enable') }
foreach ($node in $matchesInFile) { [void]$root.RemoveChild($node) }
if (!$Uninstall) {
    $entry = $doc.CreateElement('jsplugin')
    $entry.SetAttribute('name', $pluginName)
    $entry.SetAttribute('version', $pluginVer)
    $entry.SetAttribute('type', 'wps')
    $entry.SetAttribute('url', 'file://')
    if (!$enabled) { $enabled = 'enable_dev' }
    $entry.SetAttribute('enable', $enabled)
    [void]$root.AppendChild($entry)
}

# Validate all inputs before writing any files. Keep unrelated and locally edited files on removal.
$names = [IO.File]::ReadAllLines((Join-Path $PSScriptRoot 'wps-files.txt'))
if (($names | Sort-Object -Unique).Count -ne $names.Count -or 'taskpane.html' -notin $names -or
    'main.js' -notin $names -or 'ribbon.xml' -notin $names) { throw 'Incomplete WPS file list.' }
$changes = @()
$folders = @{}
foreach ($name in $names) {
    if ($name -cnotmatch '^[A-Za-z0-9_-]+(/[A-Za-z0-9_-]+)*\.[a-z]+$') { throw 'Invalid WPS file name.' }
    $src = Join-Path $source $name
    $dest = Join-Path $target $name
    Assert-PhysicalPath $src $source
    Assert-PhysicalPath $dest $env:APPDATA
    if ([IO.Directory]::Exists($dest)) { throw "Unexpected directory: $dest" }
    $present = [IO.File]::Exists($dest)
    $available = [IO.File]::Exists($src)
    if (!$available -and !$Uninstall) { throw "Missing WPS package file: $src" }
    $same = $present -and $available -and (Get-FileHash -LiteralPath $src).Hash -eq (Get-FileHash -LiteralPath $dest).Hash
    if ($Uninstall) {
        if ($present -and !$same) { Write-Host "[KEEP] Changed or unverified file: $name" }
        if ($same) { $changes += @{ Path = $dest; Present = $true; Source = $null } }
    } elseif (!$same) {
        if ($present -and !$matchesInFile.Count) { throw "Unregistered file with the same name: $name" }
        $changes += @{ Path = $dest; Present = $present; Source = $src }
    }
    for ($parent = [IO.Path]::GetDirectoryName($dest); $parent -and $parent -ne $addons; $parent = [IO.Path]::GetDirectoryName($parent)) {
        $folders[$parent] = $true
    }
}

[void][IO.Directory]::CreateDirectory($addons)
$work = Join-Path $addons ('.enhanced-search-' + [guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $work)
$pending = Join-Path $work 'publish.xml'
$done = [Collections.Stack]::new()
$success = $false
try {
    $doc.Save($pending)
    foreach ($change in $changes) {
        $file = $change.Path
        [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($file))
        if ($change.Present) {
            $change.Backup = Join-Path $work ([guid]::NewGuid().ToString('N'))
            [IO.File]::Move($file, $change.Backup)
        }
        $done.Push($change)
        if ($change.Source) { [IO.File]::Copy($change.Source, $file); $change.Copied = $true }
    }
    if ($initial) {
        if ((Get-FileHash -LiteralPath $xml).Hash -ne $initial) { throw 'Shared publish.xml changed. Quit WPS and retry.' }
        [IO.File]::Replace($pending, $xml, (Join-Path $work 'previous.xml'))
    } else {
        [IO.File]::Move($pending, $xml)
    }
    $success = $true
} finally {
    while ($done.Count) {
        $change = $done.Pop()
        if (!$success -and $change.Copied) { [IO.File]::Delete($change.Path) }
        if ($change.Backup) {
            if ($success) { [IO.File]::Delete($change.Backup) }
            else { [IO.File]::Move($change.Backup, $change.Path) }
        }
    }
    [IO.File]::Delete($pending)
    if ($success) { [IO.File]::Delete((Join-Path $work 'previous.xml')) }
    [IO.Directory]::Delete($work, $false)
}
if ($Uninstall) {
    foreach ($path in $folders.Keys | Sort-Object Length -Descending) {
        if ([IO.Directory]::Exists($path) -and ![IO.Directory]::GetFileSystemEntries($path).Length) {
            [IO.Directory]::Delete($path, $false)
        }
    }
    Write-Host "[OK] Uninstalled $pluginName."
} else { Write-Host "[OK] Installed $pluginName. Restart WPS Writer." }
