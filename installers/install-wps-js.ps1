param(
    [switch]$Uninstall
)

$ErrorActionPreference = "Stop"
$pluginName = "EnhancedSearch"
$pluginVer  = "1.0.0"
$addonsDir  = Join-Path $env:APPDATA "kingsoft\wps\jsaddons"
$targetDir  = Join-Path $addonsDir "${pluginName}_${pluginVer}"
$publishXml = Join-Path $addonsDir "publish.xml"

function Update-PublishXml([string]$xmlPath, [string]$name, [string]$ver, [bool]$removeOnly) {
    [xml]$doc = New-Object System.Xml.XmlDocument
    $loaded = $false
    if ((Test-Path $xmlPath) -and ((Get-Item $xmlPath).Length -gt 0)) {
        try { $doc.Load($xmlPath); $loaded = ($doc.DocumentElement -ne $null) } catch { $loaded = $false }
    }
    if (-not $loaded) {
        $doc.LoadXml('<?xml version="1.0" encoding="UTF-8"?><jsplugins></jsplugins>')
    }
    $root = $doc.DocumentElement
    $toRemove = @()
    foreach ($n in $root.ChildNodes) {
        if ($n.Name -eq "jsplugin" -and $n.Attributes["name"] -and $n.Attributes["name"].Value -eq $name) {
            $toRemove += $n
        }
    }
    foreach ($n in $toRemove) { [void]$root.RemoveChild($n) }
    if (-not $removeOnly) {
        $el = $doc.CreateElement("jsplugin")
        $el.SetAttribute("name", $name)
        $el.SetAttribute("version", $ver)
        $el.SetAttribute("type", "wps")
        $el.SetAttribute("url", "file://")
        $el.SetAttribute("enable", "enable_dev")
        [void]$root.AppendChild($el)
    }
    $settings = New-Object System.Xml.XmlWriterSettings
    $settings.Indent = $true
    $settings.Encoding = New-Object System.Text.UTF8Encoding($false)
    $w = [System.Xml.XmlWriter]::Create($xmlPath, $settings)
    try { $doc.Save($w) } finally { $w.Close() }
}

if ($Uninstall) {
    if (Test-Path $targetDir) { Remove-Item -Recurse -Force $targetDir }
    if (Test-Path $publishXml) { Update-PublishXml $publishXml $pluginName $pluginVer $true }
    Write-Host "[OK] Uninstalled $pluginName WPS JSAPI add-in." -ForegroundColor Green
    exit 0
}

$srcDir = Join-Path (Split-Path -Parent $PSScriptRoot) "dist\wps-js\${pluginName}_${pluginVer}"
if (-not (Test-Path $srcDir)) {
    throw "未找到 WPS JSAPI 构建产物: $srcDir ，请先运行 ..\build.ps1"
}

New-Item -ItemType Directory -Force -Path $addonsDir | Out-Null
if (Test-Path $targetDir) { Remove-Item -Recurse -Force $targetDir }
Copy-Item -Recurse -Force $srcDir $targetDir

Update-PublishXml $publishXml $pluginName $pluginVer $false

Write-Host "[成功] 已安装 WPS JSAPI 离线插件到 $targetDir ，重启 WPS 生效。" -ForegroundColor Green
