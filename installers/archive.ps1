# Create a new portable ZIP from a list of relative names. No directory enumeration in the archive.
function New-VerifiedPackage {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Root,
        [Parameter(Mandatory)][string[]]$Files,
        [Parameter(Mandatory)][string]$OutputPath,
        [ValidateSet('ACCEPTANCE.sha256','SHA256SUMS.txt')][string]$Manifest
    )
    $ErrorActionPreference = 'Stop'
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $output = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
    if ([IO.Path]::GetExtension($output) -ne '.zip') { throw 'Expected a .zip output.' }
    $records = [ordered]@{}
    # Keep punctuation and case ordering identical across PowerShell 5.1 and 7.
    $sorted = $Files.Clone()
    [Array]::Sort($sorted, [StringComparer]::OrdinalIgnoreCase)
    foreach ($name in $sorted) {
        if ($name -notmatch '^[A-Za-z0-9_-][A-Za-z0-9_.-]*(/[A-Za-z0-9_-][A-Za-z0-9_.-]*)*$' -or
            $records.Contains($name) -or $name -eq $Manifest) { throw "Invalid or duplicate archive name: $name" }
        $path = Join-Path $Root $name
        Assert-BuildPath $Root $path
        $file = Get-Item -LiteralPath $path -Force
        if ($file.PSIsContainer -or !$file.Length) { throw "Invalid package input: $name" }
        $records[$name] = (Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash.ToLowerInvariant()
    }
    $lines = foreach ($name in $records.Keys) { "$($records[$name])  $name" }
    $bytes = [Text.Encoding]::UTF8.GetBytes(($lines -join [char]10) + [char]10)
    $stream = [IO.File]::Open($output, 'CreateNew', 'Write', 'None')
    $complete = $false
    try {
        try {
            $zip = [IO.Compression.ZipArchive]::new($stream, 'Create', $true)
            try {
                foreach ($name in $records.Keys) {
                    $path = Join-Path $Root $name
                    [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, $path, $name, 'Optimal')
                }
                $entry = $zip.CreateEntry($Manifest).Open()
                try { $entry.Write($bytes, 0, $bytes.Length) } finally { $entry.Dispose() }
            } finally { $zip.Dispose() }
        } finally { $stream.Dispose() }

        $manifestStream = [IO.MemoryStream]::new($bytes)
        try { $records[$Manifest] = (Get-FileHash -InputStream $manifestStream).Hash }
        finally { $manifestStream.Dispose() }
        $archive = [IO.Compression.ZipFile]::OpenRead($output)
        try {
            if ($archive.Entries.Count -ne $records.Count) { throw 'Unexpected ZIP entry count.' }
            foreach ($name in $records.Keys) {
                $entry = $archive.GetEntry($name).Open()
                try {
                    if ((Get-FileHash -InputStream $entry).Hash -ne $records[$name]) { throw "Bad ZIP entry: $name" }
                } finally { $entry.Dispose() }
            }
        } finally { $archive.Dispose() }
        $complete = $true
    } finally {
        if (!$complete) { [IO.File]::Delete($output) }
    }
    Write-Host "PASS $($Files.Count) verified files plus $Manifest"
    Get-FileHash -LiteralPath $output
}
