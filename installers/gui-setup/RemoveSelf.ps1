# Embedded resource. Only remove the original uninstaller after the wizard has exited.
& {
    $ErrorActionPreference = 'Stop'
    $file = $env:ES_UNINSTALL_FILE
    if (!$file -or [IO.Path]::GetFileName($file) -cne 'Uninstall.exe' -or
        [IO.Path]::GetFullPath($file) -cne $file -or $env:ES_UNINSTALL_HASH -notmatch '^[0-9A-F]{64}$') { return }
    try { $owner = [Diagnostics.Process]::GetProcessById([int]$env:ES_UNINSTALL_PARENT) }
    catch [ArgumentException] { $owner = $null }
    if ($owner) { $owner.WaitForExit() }
    $directory = [IO.Path]::GetDirectoryName($file)
    if (!$directory -or $directory -eq [IO.Path]::GetPathRoot($file)) { return }
    for ($p = $file; $p; $p = [IO.Path]::GetDirectoryName($p)) {
        if ([IO.File]::GetAttributes($p) -band [IO.FileAttributes]::ReparsePoint) { return }
    }
    if ([IO.File]::Exists([IO.Path]::Combine($directory,'EnhancedSearchAddIn.dll'))) { return }
    # PSModulePath can refer to the PowerShell 7 version of Microsoft.PowerShell.Utility.
    # Keep the check independent of module discovery in Windows PowerShell.
    $sha = [Security.Cryptography.SHA256]::Create()
    try {
        $stream = [IO.File]::OpenRead($file)
        try { $hash = [BitConverter]::ToString($sha.ComputeHash($stream)).Replace('-', '') }
        finally { $stream.Dispose() }
    } finally { $sha.Dispose() }
    if ($hash -cne $env:ES_UNINSTALL_HASH) { return }
    [IO.File]::Delete($file)
    try { [IO.Directory]::Delete($directory, $false) } catch [IO.IOException] { }
}
