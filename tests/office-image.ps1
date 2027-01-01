# Read the PE header instead of inferring Office bitness from PowerShell or the install path.
function Get-OfficeImageArchitecture {
    param([Parameter(Mandatory)][string]$Path)
    $bin = [IO.BinaryReader]::new([IO.File]::Open($Path, 'Open', 'Read', 'ReadWrite'))
    try {
        if ($bin.BaseStream.Length -lt 64 -or $bin.ReadUInt16() -ne 0x5a4d) { throw "Missing DOS header in $Path" }
        $bin.BaseStream.Position = 0x3c
        $offset = $bin.ReadInt32()
        if ($offset -lt 64 -or $offset -gt ($bin.BaseStream.Length - 6)) { throw "Invalid PE offset in $Path" }
        $bin.BaseStream.Position = $offset
        if ($bin.ReadUInt32() -ne 0x4550) { throw "Missing PE header in $Path" }
        switch ($bin.ReadUInt16()) {
            0x8664 { 'x64' }
            0x014c { 'x86' }
            default { throw "Expected an x86 or x64 executable: $Path" }
        }
    } finally { $bin.Dispose() }
}

function Get-OfficeHostImage {
    param([Parameter(Mandatory)][ValidateSet('Word','WPS','Layout')][string]$HostApp)
    $path = switch ($HostApp) {
        'WPS' {
            $key = 'Registry::HKEY_CLASSES_ROOT\KWPS.Application\CLSID'
            if (!(Test-Path -LiteralPath $key)) { throw 'No KWPS.Application CLSID in this registry view.' }
            $clsid = (Get-Item -LiteralPath $key).GetValue('')
            $server = "Registry::HKEY_CLASSES_ROOT\CLSID\$clsid\LocalServer32"
            if (!(Test-Path -LiteralPath $server)) { throw 'No WPS LocalServer32 in this registry view.' }
            $command = (Get-Item -LiteralPath $server).GetValue('')
            if ($command -notmatch '^\s*"?([^"]*\\wps\.exe)"?(?:\s|$)') { throw 'Cannot identify the WPS COM server.' }
            $Matches[1]
        }
        'Word' {
            $key = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE'
            if (!(Test-Path -LiteralPath $key)) { throw 'No WINWORD.EXE App Paths entry in this registry view.' }
            (Get-Item -LiteralPath $key).GetValue('').Trim('"')
        }
        'Layout' { Join-Path $PSHOME 'powershell.exe' }
    }
    if (!(Test-Path -LiteralPath $path -PathType Leaf)) { throw "$HostApp is not installed in this registry view." }
    $file = Get-Item -LiteralPath $path
    [pscustomobject]@{
        HostApp = $HostApp
        Path = $file.FullName
        Version = $file.VersionInfo.FileVersion
        Architecture = Get-OfficeImageArchitecture -Path $file.FullName
    }
}
