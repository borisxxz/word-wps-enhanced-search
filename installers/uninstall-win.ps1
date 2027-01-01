param(
    [switch]$PurgeData
)

$ErrorActionPreference = "Stop"

$connectGuid = "{A1E45D10-6C2B-4B9E-9A11-5E80D2010001}"
$connectProg = "EnhancedSearchAddIn.Connect"
$paneGuid    = "{A1E45D10-6C2B-4B9E-9A11-5E80D2010002}"
$paneProg    = "EnhancedSearchAddIn.TaskPaneControl"

foreach ($view in @([Microsoft.Win32.RegistryView]::Registry64, [Microsoft.Win32.RegistryView]::Registry32)) {
    $hkcu = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
    try {
        foreach ($sub in @(
            "Software\Classes\$connectProg",
            "Software\Classes\CLSID\$connectGuid",
            "Software\Classes\$paneProg",
            "Software\Classes\CLSID\$paneGuid"
        )) {
            $hkcu.DeleteSubKeyTree($sub, $false)
        }
    } finally {
        $hkcu.Close()
    }
}

$hkcu = [Microsoft.Win32.Registry]::CurrentUser
$hkcu.DeleteSubKeyTree("Software\Microsoft\Office\Word\Addins\$connectProg", $false)
$paths = @('Software\Kingsoft\Office\WPS\AddinsWL','Software\Kingsoft\Office\6.0\wps\AddinsWL')
$office = $hkcu.OpenSubKey('Software\Microsoft\Office')
if ($office) {
    try {
        foreach ($version in $office.GetSubKeyNames()) {
            if ($version -match '^\d+\.\d+$') { $paths += "Software\Microsoft\Office\$version\Word\Resiliency\DoNotDisableAddinList" }
        }
    } finally { $office.Dispose() }
}
foreach ($path in $paths) {
    $key = $hkcu.OpenSubKey($path, $true)
    if ($key) {
        try { $key.DeleteValue($connectProg, $false) }
        finally { $key.Dispose() }
    }
}

if ($PurgeData) {
    foreach ($base in $env:APPDATA,$env:LOCALAPPDATA) {
        if (!$base -or ![IO.Path]::IsPathRooted($base)) { throw 'Invalid user data path.' }
    }
    $roaming = [IO.Path]::GetFullPath((Join-Path $env:APPDATA 'WordEnhancedSearch'))
    $local = [IO.Path]::GetFullPath((Join-Path $env:LOCALAPPDATA 'WordEnhancedSearch'))
    $logs = Join-Path $local 'logs'
    foreach ($folder in $roaming,$local,$logs) {
        if ((Test-Path -LiteralPath $folder) -and ((Get-Item -LiteralPath $folder -Force).Attributes -band [IO.FileAttributes]::ReparsePoint)) {
            throw "Unexpected link: $folder"
        }
    }
    $files = @()
    if (Test-Path -LiteralPath $roaming) {
        $files += Get-ChildItem -LiteralPath $roaming -File -Force | Where-Object { $_.Name -cmatch '^storage\.json(?:\.bak|\.[0-9a-fA-F]{32}\.tmp)?$' }
    }
    if (Test-Path -LiteralPath $logs) {
        $files += Get-ChildItem -LiteralPath $logs -File -Force | Where-Object { $_.Name -cmatch '^addin\.log(?:\.[12])?$' }
    }
    foreach ($file in $files) {
        if ($file.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw "Unexpected file link: $($file.Name)" }
    }
    foreach ($file in $files) { Remove-Item -LiteralPath $file.FullName }
    foreach ($folder in $logs,$local,$roaming) {
        if ([IO.Directory]::Exists($folder) -and ![IO.Directory]::GetFileSystemEntries($folder).Length) {
            [IO.Directory]::Delete($folder, $false)
        }
    }
    Write-Host '已清理增强搜索的设置文件和诊断日志。' -ForegroundColor Yellow
}
Write-Host '已注销当前用户的增强搜索加载项。' -ForegroundColor Green
