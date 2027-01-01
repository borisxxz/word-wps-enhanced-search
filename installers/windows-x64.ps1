# Shared by builds, per-user registration and the self-contained Windows test kit.
if (![Environment]::Is64BitProcess -or $env:PROCESSOR_ARCHITECTURE -ne 'AMD64') {
    throw 'Use x64 Windows PowerShell or PowerShell on x64 Windows. 32-bit hosts are not supported.'
}
if (!('PluginSetup.WindowsArchitecture' -as [type])) {
    Add-Type -TypeDefinition ([IO.File]::ReadAllText((Join-Path $PSScriptRoot 'WindowsArchitecture.cs')))
}

function Assert-X64Image {
    param([Parameter(Mandatory)][string]$Path)
    $arch = [PluginSetup.WindowsArchitecture]::ReadImage($Path)
    if ($arch -ne 'x64') { throw "Expected an x64 image, found $arch in $Path" }
}
