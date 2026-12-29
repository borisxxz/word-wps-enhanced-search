param(
    [string]$DistDir = (Join-Path (Split-Path -Parent $PSScriptRoot) "dist\win-com")
)

$ErrorActionPreference = "Stop"

$dllPath = Join-Path $DistDir "EnhancedSearchAddIn.dll"
if (-not (Test-Path $dllPath)) {
    throw "未找到编译产物: $dllPath 。请先运行 ..\build.ps1"
}
$dllPath = (Resolve-Path $dllPath).Path

$native64 = Join-Path $DistDir "native\x64\enhanced_search_core.dll"
$native32 = Join-Path $DistDir "native\x86\enhanced_search_core.dll"
$hasX64 = Test-Path $native64
$hasX86 = Test-Path $native32
if (-not $hasX64 -and -not $hasX86) {
    throw "未找到 Rust 核心原生库 (native\x64 或 native\x86)，请先完整运行 ..\build.ps1"
}

$asm = [System.Reflection.AssemblyName]::GetAssemblyName($dllPath)
$asmFullName = $asm.FullName
$codeBase = (New-Object System.Uri($dllPath)).AbsoluteUri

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

function Clear-OfficeResiliency($progId, $dllLeaf) {
    $officeVersions = @("15.0", "16.0")
    $officeRoot = "HKCU:\Software\Microsoft\Office"
    if (Test-Path $officeRoot) {
        Get-ChildItem -Path $officeRoot -ErrorAction SilentlyContinue | ForEach-Object {
            if ($_.PSChildName -match '^\d+\.\d+$' -and ($officeVersions -notcontains $_.PSChildName)) {
                $officeVersions += $_.PSChildName
            }
        }
    }
    foreach ($ver in $officeVersions) {
        $resBase = "HKCU:\Software\Microsoft\Office\$ver\Word\Resiliency"
        # Protect add-in from automatic slow-load disabling
        $dndPath = Join-Path $resBase "DoNotDisableAddinList"
        if (-not (Test-Path $dndPath)) { New-Item -Path $dndPath -Force | Out-Null }
        Set-ItemProperty -Path $dndPath -Name $progId -Type DWord -Value 1

        # Remove our own entry from CrashingAddinList if present
        $crashPath = Join-Path $resBase "CrashingAddinList"
        if (Test-Path $crashPath) {
            $props = Get-ItemProperty -Path $crashPath -ErrorAction SilentlyContinue
            if ($props) {
                $props.PSObject.Properties | Where-Object { $_.Name -notlike "PS*" } | ForEach-Object {
                    $valStr = ""
                    if ($_.Value -is [byte[]]) {
                        $valStr = [System.Text.Encoding]::Unicode.GetString($_.Value)
                    } else {
                        $valStr = [string]$_.Value
                    }
                    if ($_.Name -like "*$progId*" -or $valStr -like "*$progId*" -or $valStr -like "*$dllLeaf*") {
                        Remove-ItemProperty -Path $crashPath -Name $_.Name -Force -ErrorAction SilentlyContinue
                    }
                }
            }
        }

        # Remove ONLY our own entry from DisabledItems (UTF-16LE binary blobs)
        $disPath = Join-Path $resBase "DisabledItems"
        if (Test-Path $disPath) {
            $dProps = Get-ItemProperty -Path $disPath -ErrorAction SilentlyContinue
            if ($dProps) {
                $dProps.PSObject.Properties | Where-Object { $_.Name -notlike "PS*" } | ForEach-Object {
                    if ($_.Value -is [byte[]]) {
                        $decoded = [System.Text.Encoding]::Unicode.GetString($_.Value)
                        if ($decoded -like "*$progId*" -or $decoded -like "*$dllLeaf*") {
                            Remove-ItemProperty -Path $disPath -Name $_.Name -Force -ErrorAction SilentlyContinue
                            Write-Host "  [已清除 Office $ver 禁用项] $($_.Name)" -ForegroundColor Yellow
                        }
                    }
                }
            }
        }
    }
}

$registeredArchs = @()
if ($hasX64) {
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

# Register Microsoft Word Add-in (also read by WPS Office on Windows)
$wordAddinPath = "HKCU:\Software\Microsoft\Office\Word\Addins\$connectProg"
if (-not (Test-Path $wordAddinPath)) { New-Item -Path $wordAddinPath -Force | Out-Null }
Set-ItemProperty -Path $wordAddinPath -Name "FriendlyName" -Value "增强搜索 (Enhanced Search)"
Set-ItemProperty -Path $wordAddinPath -Name "Description"  -Value "Word/WPS 强化搜索插件：正则+宏、布尔/邻近、简繁模糊、格式过滤与批量清洗"
Set-ItemProperty -Path $wordAddinPath -Name "LoadBehavior" -Type DWord -Value 3

Clear-OfficeResiliency $connectProg "EnhancedSearchAddIn.dll"

# Register WPS Office COM Add-in Whitelist (HKCU) — NEVER use New-Item -Force on existing shared key!
$wpsWlPaths = @(
    "HKCU:\Software\Kingsoft\Office\WPS\AddinsWL",
    "HKCU:\Software\Kingsoft\Office\6.0\wps\AddinsWL"
)
foreach ($wl in $wpsWlPaths) {
    if (-not (Test-Path $wl)) { New-Item -Path $wl -Force | Out-Null }
    Set-ItemProperty -Path $wl -Name $connectProg -Value ""
}

$archSummary = $registeredArchs -join " / "
Write-Host ""
Write-Host "[成功] 插件一「增强搜索」已完成免管理员 HKCU 注册（已注册架构：$archSummary）！" -ForegroundColor Green
Write-Host "  DLL 路径 : $dllPath"
if (-not $hasX86) {
    Write-Host "  架构提示 : 当前仅包含 64 位原生 Rust 核心，因此仅注册 64 位 Word/WPS 视图；如需支持 32 位 Office，请安装 Rust target i686-pc-windows-gnu 后重新 build.ps1。" -ForegroundColor Yellow
}
Write-Host "  提示     : 请重启 Microsoft Word 或 WPS 文字即可在顶部看到「增强搜索」选项卡。"
Write-Host "  WPS 提示 : 若 WPS 首次未显示，请在 WPS「文件 -> 选项 -> 信任中心」勾选“启用所有第三方COM加载项”并重启。"
