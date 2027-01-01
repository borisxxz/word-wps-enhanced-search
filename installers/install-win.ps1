param(
    [string]$DistDir = (Join-Path (Split-Path -Parent $PSScriptRoot) "dist\win-com")
)

$ErrorActionPreference = "Stop"

$dllPath = Join-Path $DistDir "EnhancedSearchAddIn.dll"
if (-not (Test-Path -LiteralPath $dllPath)) {
    throw "未找到编译产物: $dllPath 。请先运行 ..\build.ps1"
}
$dllPath = (Resolve-Path -LiteralPath $dllPath).Path

$native64 = Join-Path $DistDir "native\x64\enhanced_search_core.dll"
$native32 = Join-Path $DistDir "native\x86\enhanced_search_core.dll"
$hasX64 = Test-Path -LiteralPath $native64
$hasX86 = Test-Path -LiteralPath $native32
if (-not $hasX64 -and -not $hasX86) {
    throw "未找到 Rust 核心原生库 (native\x64 或 native\x86)，请先完整运行 ..\build.ps1"
}

$asm = [System.Reflection.AssemblyName]::GetAssemblyName($dllPath)
$asmFullName = $asm.FullName
# Match .NET Framework RegAsm /codebase. PowerShell 7 may not supply AssemblyName.CodeBase.
# Keep spaces, Unicode, '#' and literal '%' unchanged for the CLR class factory.
$codeBase = $asm.CodeBase
if (!$codeBase) {
    $prefix = if ($dllPath.StartsWith('\\')) { 'file:' } else { 'file:///' }
    $codeBase = $prefix + $dllPath.Replace('\','/')
}

$connectGuid  = "{A1E45D10-6C2B-4B9E-9A11-5E80D2010001}"
$connectProg  = "EnhancedSearchAddIn.Connect"
$connectClass = "EnhancedSearchAddIn.Connect"

$paneGuid     = "{A1E45D10-6C2B-4B9E-9A11-5E80D2010002}"
$paneProg     = "EnhancedSearchAddIn.TaskPaneControl"
$paneClass    = "EnhancedSearchAddIn.SearchPaneControl"

function Register-ComClassInView($view, $guid, $progId, $className, $isControl) {
    $hkcu = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
    try {
        $pKey = $hkcu.CreateSubKey("Software\Classes\$progId")
        $pKey.SetValue("", $className)
        $pClsid = $pKey.CreateSubKey("CLSID")
        $pClsid.SetValue("", $guid)
        $pClsid.Close(); $pKey.Close()

        $cKey = $hkcu.CreateSubKey("Software\Classes\CLSID\$guid")
        $cKey.SetValue("", $className)
        $ip = $cKey.CreateSubKey("InprocServer32")
        $ip.SetValue("", "mscoree.dll")
        $ip.SetValue("ThreadingModel", "Both")
        $ip.SetValue("Class", $className)
        $ip.SetValue("Assembly", $asmFullName)
        $ip.SetValue("RuntimeVersion", "v4.0.30319")
        $ip.SetValue("CodeBase", $codeBase)
        $ip.Close()

        $pi = $cKey.CreateSubKey("ProgId")
        $pi.SetValue("", $progId)
        $pi.Close()

        $cat = $cKey.CreateSubKey("Implemented Categories\{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}")
        $cat.Close()

        if ($isControl) {
            $ctrl = $cKey.CreateSubKey("Control")
            $ctrl.Close()
            $misc = $cKey.CreateSubKey("MiscStatus")
            $misc.SetValue("", "0")
            $misc1 = $misc.CreateSubKey("1")
            $misc1.SetValue("", "131473")
            $misc1.Close(); $misc.Close()
        }
        $cKey.Close()
    } finally {
        $hkcu.Close()
    }
}

function Unregister-ComClsidInView($view) {
    # Note: Software\Classes\<ProgID> is SHARED between 32/64-bit views in Windows; ONLY CLSID is redirected!
    $hkcu = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
    try {
        foreach ($sub in @(
            "Software\Classes\CLSID\$connectGuid",
            "Software\Classes\CLSID\$paneGuid"
        )) {
            $hkcu.DeleteSubKeyTree($sub, $false)
        }
    } finally {
        $hkcu.Close()
    }
}

if (![Environment]::Is64BitOperatingSystem -and !$hasX86) { throw "32-bit Windows requires the x86 search core." }
$registeredArchs = @()
if ($hasX64 -and [Environment]::Is64BitOperatingSystem) {
    Register-ComClassInView ([Microsoft.Win32.RegistryView]::Registry64) $connectGuid $connectProg $connectClass $false
    Register-ComClassInView ([Microsoft.Win32.RegistryView]::Registry64) $paneGuid    $paneProg    $paneClass    $true
    $registeredArchs += "64位"
} else {
    Unregister-ComClsidInView ([Microsoft.Win32.RegistryView]::Registry64)
}

if ($hasX86) {
    Register-ComClassInView ([Microsoft.Win32.RegistryView]::Registry32) $connectGuid $connectProg $connectClass $false
    Register-ComClassInView ([Microsoft.Win32.RegistryView]::Registry32) $paneGuid    $paneProg    $paneClass    $true
    $registeredArchs += "32位"
} else {
    Unregister-ComClsidInView ([Microsoft.Win32.RegistryView]::Registry32)
}

# Word and WPS share this add-in entry. Preserve disabled states and all crash records.
$hkcu = [Microsoft.Win32.Registry]::CurrentUser
$word = $hkcu.CreateSubKey("Software\Microsoft\Office\Word\Addins\$connectProg")
try {
    $word.SetValue('FriendlyName', '增强搜索 (Enhanced Search)')
    $word.SetValue('Description', 'Word/WPS 强化搜索插件，支持正则、布尔、简繁模糊、格式过滤与批量清洗')
    if ($null -eq $word.GetValue('LoadBehavior')) {
        $word.SetValue('LoadBehavior', 3, [Microsoft.Win32.RegistryValueKind]::DWord)
    }
} finally { $word.Dispose() }
foreach ($path in 'Software\Kingsoft\Office\WPS\AddinsWL','Software\Kingsoft\Office\6.0\wps\AddinsWL') {
    $list = $hkcu.CreateSubKey($path)
    try {
        if ($null -eq $list.GetValue($connectProg)) { $list.SetValue($connectProg, '') }
    } finally { $list.Dispose() }
}
Write-Host "已为当前用户注册增强搜索（$($registeredArchs -join ' / ')）。重启宿主后检查加载项状态。" -ForegroundColor Green
Write-Host $dllPath
