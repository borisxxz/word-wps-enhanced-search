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
    if ((Get-FileHash -LiteralPath $file -Algorithm SHA256).Hash -ne $env:ES_UNINSTALL_HASH) { return }
    [IO.File]::Delete($file)
    try { [IO.Directory]::Delete($directory, $false) } catch [IO.IOException] { }
}
