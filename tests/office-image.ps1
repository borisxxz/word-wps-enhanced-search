. (Join-Path (Split-Path -Parent $PSScriptRoot) 'installers\windows-x64.ps1')

function Get-OfficeHostImage {
    param([Parameter(Mandatory)][ValidateSet('Word','WPS','Layout')][string]$HostApp)
    $path = if ($HostApp -eq 'Layout') { Join-Path $PSHOME 'powershell.exe' }
        else { [PluginSetup.WindowsArchitecture]::FindHost($HostApp) }
    if (!$path) { throw "Cannot find $HostApp in App Paths or its COM server registration." }
    $file = Get-Item -LiteralPath $path
    $arch = [PluginSetup.WindowsArchitecture]::ReadImage($file.FullName)
    if ($arch -ne 'x64') { throw "Unsupported $HostApp architecture $arch. Only x64 is supported. No host started." }
    [pscustomobject]@{
        HostApp = $HostApp
        Path = $file.FullName
        Version = $file.VersionInfo.FileVersion
        Architecture = $arch
    }
}

function Initialize-OfficeSmokeWindow {
if (!('RangeSmokeWindow' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class RangeSmokeWindow {
    [DllImport("kernel32.dll", SetLastError=true)]
    static extern IntPtr OpenProcess(int access, bool inherit, int pid);
    [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)]
    static extern bool QueryFullProcessImageName(IntPtr process, int flags, System.Text.StringBuilder path, ref int length);
    [DllImport("kernel32.dll")] static extern bool CloseHandle(IntPtr handle);
    public static string ImagePath(int pid) {
        var process = OpenProcess(0x1000, false, pid); // PROCESS_QUERY_LIMITED_INFORMATION
        if (process == IntPtr.Zero) throw new System.ComponentModel.Win32Exception();
        try {
            int length = 32768;
            var path = new System.Text.StringBuilder(length);
            if (!QueryFullProcessImageName(process, 0, path, ref length)) throw new System.ComponentModel.Win32Exception();
            return path.ToString();
        } finally { CloseHandle(process); }
    }
    [DllImport("user32.dll")]
    static extern uint GetWindowThreadProcessId(IntPtr hwnd, out int pid);
    public static int ProcessId(int hwnd) {
        int pid;
        GetWindowThreadProcessId(new IntPtr(hwnd), out pid);
        return pid;
    }
}
'@
}
}
