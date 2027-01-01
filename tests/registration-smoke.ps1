#Requires -Version 5.1
# Keep process-scoped HKCU redirection in a fresh child of the same PowerShell edition.
param([switch]$Worker)
$ErrorActionPreference = 'Stop'
if ([Environment]::OSVersion.Platform -ne 'Win32NT') { throw 'Windows only.' }
if (!$Worker) {
    $exe = if ($PSVersionTable.PSEdition -eq 'Core') { 'pwsh.exe' } else { 'powershell.exe' }
    & (Join-Path $PSHOME $exe) -NoProfile -STA -ExecutionPolicy Bypass -File $PSCommandPath -Worker
    if ($LASTEXITCODE) { throw 'Script registration test failed.' }
    return
}
$source = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'installer-sandbox.cs'))
Add-Type -TypeDefinition ($source + @'
public static class RegistrationWorker {
    public static void Run(Action test) { InstallerSandbox.Run(test); }
    public static void Hosts(string root, bool word64, bool wps64) { InstallerSandbox.HostImages(root, word64, wps64); }
}
'@)
$testRoot = Split-Path -Parent $PSScriptRoot
. (Join-Path $testRoot 'installers\windows-x64.ps1')
$install = Join-Path $testRoot 'installers\install-win.ps1'
$remove = Join-Path $testRoot 'installers\uninstall-win.ps1'
$temp = [IO.Path]::GetFullPath([IO.Path]::GetTempPath())
$name = 'es_reg_test_' + [guid]::NewGuid().ToString('N')
$dir = (New-Item -ItemType Directory -Path (Join-Path $temp $name)).FullName
$roam, $local = $env:APPDATA, $env:LOCALAPPDATA
try {
    $env:APPDATA = (New-Item -ItemType Directory -Path (Join-Path $dir 'roaming')).FullName
    $env:LOCALAPPDATA = (New-Item -ItemType Directory -Path (Join-Path $dir 'local')).FullName
    $data = (New-Item -ItemType Directory -Path (Join-Path $env:APPDATA 'WordEnhancedSearch')).FullName
    $logs = [IO.Directory]::CreateDirectory((Join-Path $env:LOCALAPPDATA 'WordEnhancedSearch\logs')).FullName
    $purge = @((Join-Path $data 'storage.json'), (Join-Path $data 'storage.json.bak'),
        (Join-Path $data 'storage.json.0123456789abcdef0123456789abcdef.tmp'),
        (Join-Path $logs 'addin.log'), (Join-Path $logs 'addin.log.2'))
    $keep = @((Join-Path $data 'other.txt'), (Join-Path $logs 'other.log'), (Join-Path $logs 'addin.log.3'))
    foreach ($path in ($purge + $keep)) { [IO.File]::WriteAllText($path,'sample') }

    $binary = Join-Path $dir ('COM ' + [char]0x4e2d + [char]0x6587 + ' #1 100% %20')
    foreach ($namePart in 'EnhancedSearchAddIn.dll','native\x64\enhanced_search_core.dll') {
        $from = Join-Path (Join-Path $testRoot 'dist\win-com') $namePart
        $to = Join-Path $binary $namePart
        [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($to))
        [IO.File]::Copy($from, $to)
    }
    [RegistrationWorker]::Run([Action]{
        $user = [Microsoft.Win32.Registry]::CurrentUser
        $token = $user.GetValue('EsInstallerTestOwner')
        if ($token -notmatch '^[0-9a-f]{32}$') { throw 'Unexpected registry context.' }
        foreach ($view in 'Registry64','Registry32') {
            $hive = [Microsoft.Win32.RegistryKey]::OpenBaseKey('CurrentUser',$view)
            try { if ($hive.GetValue('EsInstallerTestOwner') -ne $token) { throw 'Unmapped registry view.' } }
            finally { $hive.Dispose() }
        }
        $prog = 'EnhancedSearchAddIn.Connect'
        $word = 'Software\Microsoft\Office\Word\Addins\' + $prog
        $lists = @('Software\Kingsoft\Office\WPS\AddinsWL','Software\Kingsoft\Office\6.0\wps\AddinsWL')
        $disabled = 'Software\Microsoft\Office\16.0\Word\Resiliency\DisabledItems'
        foreach ($path in ($lists + $disabled)) {
            $key = $user.CreateSubKey($path)
            try { $key.SetValue('Other.Connect', 'must keep even text containing ' + $prog) }
            finally { $key.Dispose() }
        }
        [RegistrationWorker]::Hosts($dir,$false,$false)
        $blocked = $false
        try { & $install -DistDir $binary } catch { if ($_.Exception.Message -notmatch 'x64') {throw}; $blocked=$true }
        if (!$blocked -or $user.OpenSubKey($word) -or $user.OpenSubKey('Software\Classes\' + $prog)) {
            throw 'A 32-bit-only host should stop before registration.'
        }
        $js = Join-Path $testRoot 'installers\install-wps-js.ps1'
        $jsRoot = Join-Path $env:APPDATA 'kingsoft\wps\jsaddons'
        $blocked = $false
        try { & $js } catch { if ($_.Exception.Message -notmatch 'x64') {throw}; $blocked = $true }
        if (!$blocked -or (Test-Path -LiteralPath $jsRoot)) { throw 'JS installer modified the profile for x86 WPS.' }
        [RegistrationWorker]::Hosts($dir,$false,$true)
        & $js
        $jsFile = Join-Path $jsRoot 'EnhancedSearch_1.0.0\main.js'
        if (!(Test-Path -LiteralPath $jsFile -PathType Leaf)) { throw 'Missing JS add-in for x64 WPS.' }
        [RegistrationWorker]::Hosts($dir,$true,$false)
        & $js -Uninstall
        if (Test-Path -LiteralPath $jsFile) { throw 'JS add-in could not be removed after a host change.' }
        Write-Host 'PASS WPS JS rejected x86, accepted x64 and allowed removal after a host change'
        & $install -DistDir $binary
        foreach ($list in $lists) {
            $key = $user.OpenSubKey($list)
            try { if ($null -ne $key.GetValue($prog)) { throw 'An incompatible WPS host received permission.' } }
            finally { $key.Dispose() }
        }
        Write-Host 'PASS script registration rejected incompatible hosts, skipped x86 WPS on mixed hosts'
        [RegistrationWorker]::Hosts($dir,$true,$true)
        & $install -DistDir $binary
        $key = $user.OpenSubKey($word,$true)
        try {
            if ($key.GetValue('LoadBehavior') -ne 3) { throw 'Startup not registered.' }
            $key.SetValue('LoadBehavior',2)
        } finally { $key.Dispose() }
        & $install -DistDir $binary
        $key = $user.OpenSubKey($word)
        try { if ($key.GetValue('LoadBehavior') -ne 2) { throw 'Disabled state changed.' } }
        finally { $key.Dispose() }
        $expected = 'file:///' + (Join-Path $binary 'EnhancedSearchAddIn.dll').Replace('\','/')
        foreach ($id in '1','2') {
            $ip = $user.OpenSubKey("Software\Classes\CLSID\{A1E45D10-6C2B-4B9E-9A11-5E80D201000$id}\InprocServer32")
            try { if (!$ip -or $ip.GetValue('CodeBase') -cne $expected) { throw 'Wrong script CodeBase.' } }
            finally { if ($ip) { $ip.Dispose() } }
        }
        Write-Host 'PASS literal script CodeBase for both classes with space, Unicode, # and %20'
        foreach ($list in $lists) {
            $key = $user.OpenSubKey($list)
            try { if ($null -eq $key.GetValue($prog)) { throw 'Missing WPS entry.' } }
            finally { $key.Dispose() }
        }
        & $remove
        foreach ($path in ($purge + $keep)) { if (![IO.File]::Exists($path)) { throw 'Normal uninstall removed data.' } }
        if ($env:APPDATA -ne (Join-Path $dir 'roaming') -or $env:LOCALAPPDATA -ne (Join-Path $dir 'local')) {
            throw 'Unexpected data roots.'
        }
        & $remove -PurgeData
        foreach ($path in $purge) { if ([IO.File]::Exists($path)) { throw 'Named data file remains.' } }
        foreach ($path in $keep) { if ([IO.File]::ReadAllText($path) -cne 'sample') { throw 'Unrelated file changed.' } }
        if ($user.OpenSubKey($word) -or $user.OpenSubKey('Software\Classes\' + $prog)) { throw 'Registration remains.' }
        foreach ($path in ($lists + $disabled)) {
            $key = $user.OpenSubKey($path)
            try {
                if ($null -ne $key.GetValue($prog) -or $key.GetValue('Other.Connect') -cne ('must keep even text containing ' + $prog)) {
                    throw 'Shared list changed.'
                }
            } finally { $key.Dispose() }
        }
        Write-Host 'PASS script registration, opt-out, shared lists, normal uninstall and explicit purge'
    })
} finally {
    $env:APPDATA = $roam
    $env:LOCALAPPDATA = $local
    $item = Get-Item -LiteralPath $dir -Force
    if ($item.FullName -ne (Join-Path $temp $name) -or $item.Name -notmatch '^es_reg_test_[0-9a-f]{32}$' -or
        $item.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw 'Unexpected test directory.' }
    if (Get-ChildItem -LiteralPath $dir -Recurse -Force | Where-Object { $_.Attributes -band [IO.FileAttributes]::ReparsePoint }) {
        throw 'Unexpected link inside registration test folder.'
    }
    Remove-Item -LiteralPath $item.FullName -Recurse -Force
}
