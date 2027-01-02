#Requires -Version 7.4
# Compare public downloads with the reviewed digests, without a prior dist/ or API login.
# -CheckMetadata additionally requires authenticated gh and cnb CLIs (read access).
[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidatePattern('^v[0-9]+\.[0-9]+\.[0-9]+$')][string]$Tag,
    [switch]$Historical,
    [switch]$CheckMetadata,
    [switch]$Save
)
$ErrorActionPreference = 'Stop'
$PSNativeCommandUseErrorActionPreference = $false
$root = Split-Path -Parent $PSScriptRoot
$github = 'borisxxz/word-wps-enhanced-search'
$cnb = 'boris007/word-wps-enhanced-search'
$release = "Release-$Tag.md"
$names = @($release, "WordEnhancedSearch-Setup-$Tag.exe", "WordEnhancedSearch-WPS-JS-$Tag.zip", 'SHA256SUMS.txt')
$expected = @{}
foreach ($row in [IO.File]::ReadAllLines((Join-Path $root "docs/releases/$Tag.sha256"))) {
    if ($row -cnotmatch '^([a-f0-9]{64})  (.+)$' -or $Matches[2] -cnotin $names -or $expected.ContainsKey($Matches[2])) {
        throw 'Unexpected or duplicate entry in the reviewed manifest.'
    }
    $expected[$Matches[2]] = $Matches[1]
}
if ($expected.Count -ne $names.Count) { throw 'Incomplete reviewed manifest.' }

function Read-Refs([string]$Url) {
    for ($attempt = 1; $attempt -le 2; $attempt++) {
        $lines = git -C $root ls-remote --exit-code $Url 'refs/heads/main' $ref ($ref + '^{}')
        if (!$LASTEXITCODE) { break }
        if ($attempt -eq 2) { throw "Cannot read remote refs at $Url. Check the network and retry." }
    }
    if ($lines -cnotcontains ($object + [char]9 + $ref) -or
        $lines -cnotcontains ($commit + [char]9 + $ref + '^{}')) {
        throw "Missing or different annotated tag at $Url"
    }
    $head = @($lines | Where-Object { $_.EndsWith([char]9 + 'refs/heads/main') })
    if ($head.Count -ne 1) { throw "Missing main at $Url" }
    return ($head[0] -split '\s+')[0]
}

$ref = "refs/tags/$Tag"
$object = git -C $root rev-parse --verify ($ref + '^{tag}')
if ($LASTEXITCODE) { throw 'Fetch the annotated release tag first.' }
$commit = git -C $root rev-parse --verify ($ref + '^{commit}')
if ($LASTEXITCODE) { throw 'Missing release commit.' }
$source = git -C $root show ($commit + ":docs/releases/$Tag.md")
if ($LASTEXITCODE) { throw 'Missing tagged release notes.' }
$notes = ($source -join [char]10).Trim()
$ghHead = Read-Refs "https://github.com/$github.git"
$cnbHead = Read-Refs "https://cnb.cool/$cnb.git"
"PASS both annotated tags $object point to $commit"
if (!$Historical) {
    if ($ghHead -cne $cnbHead) { throw 'The two main branches differ.' }
    # A maintenance commit may follow the last release. Never move main or the tag to match.
    git -C $root merge-base --is-ancestor $commit $ghHead
    if ($LASTEXITCODE) { throw 'Fetch current main and confirm that it contains the release commit.' }
    "PASS both main branches contain the release and point to $ghHead"
}

function Read-Page([string]$Site) {
    if ($Site -eq 'GitHub') {
        $endpoint = if ($Historical) { "releases/tags/$Tag" } else { 'releases/latest' }
        $raw = gh api --hostname github.com --method GET "repos/$github/$endpoint"
        if ($LASTEXITCODE) { throw 'GitHub release lookup failed.' }
        return ($raw -join [char]10) | ConvertFrom-Json
    }
    $cmd = @('get-latest-release')
    if ($Historical) { $cmd = @('get-release-by-tag','--tag',$Tag) }
    $raw = cnb releases @cmd --repo $cnb --verbose
    if ($LASTEXITCODE) { throw 'CNB release lookup failed.' }
    return (($raw -join [char]10) | ConvertFrom-Json).data
}

function Read-PublicFile([string]$Url, [string]$Label) {
    for ($attempt = 1; $attempt -le 3; $attempt++) {
        try {
            $web = Invoke-WebRequest -Uri $Url -TimeoutSec 60 -MaximumRedirection 8 -SkipHttpErrorCheck
        } catch [Net.Http.HttpRequestException], [OperationCanceledException] {
            if ($attempt -eq 3) { throw "Connection failed downloading $Label." }
            continue
        }
        if ($web.StatusCode -eq 200) { return ,$web.RawContentStream.ToArray() }
        if ($attempt -eq 3 -or $web.StatusCode -notin 408,429,500,502,503,504) {
            throw "HTTP $($web.StatusCode) downloading $Label."
        }
    }
}

$originals = @{}
foreach ($site in 'GitHub','CNB') {
    $prefix = if ($site -eq 'GitHub') { "https://github.com/$github/releases/download/$Tag" }
              else { "https://cnb.cool/$cnb/-/releases/download/$Tag" }
    if ($CheckMetadata) {
        $page = Read-Page $site
        if ($page.tag_name -cne $Tag -or $page.draft -ne $false -or $page.prerelease -ne $false -or
            !$page.published_at -or $page.name -cne "$Tag - Enhanced Search for Word & WPS" -or
            !$page.body -or $page.body.Replace([string][char]13,'').Trim() -cne $notes -or
            $page.assets.Count -ne $names.Count -or ($site -eq 'CNB' -and !$Historical -and !$page.is_latest)) {
            throw "$site release status, title, notes or asset count mismatch."
        }
        "PASS $site stable release, title, notes and asset count"
    }
    foreach ($name in $names) {
        $url = "$prefix/$name"
        # Only fixed public download URLs. Do not send CLI credentials or save redirect URLs.
        $bytes = Read-PublicFile $url "$site $name"
        $sha = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes)).ToLowerInvariant()
        if ($sha -cne $expected[$name]) { throw "$site digest mismatch for $name" }
        if ($CheckMetadata) {
            $items = @($page.assets | Where-Object name -CEQ $name)
            $a = $items[0]
            if ($items.Count -ne 1 -or $a.browser_download_url -cne $url -or $a.size -ne $bytes.Length -or
                ($site -eq 'CNB' -and ($a.hash_algo -cne 'sha256' -or $a.hash_value -cne $sha)) -or
                ($site -eq 'GitHub' -and ($a.state -cne 'uploaded' -or $a.digest -cne ('sha256:' + $sha)))) {
                throw "$site metadata mismatch for $name"
            }
        }
        if ($site -eq 'GitHub') { $originals[$name] = $bytes }
        elseif (![Linq.Enumerable]::SequenceEqual([byte[]]$bytes, [byte[]]$originals[$name])) {
            throw "Downloads differ for $name"
        }
        "PASS $site $name $($bytes.Length) bytes SHA256 $sha"
    }
}
if ([Text.Encoding]::UTF8.GetString($originals[$release]).Replace([string][char]13,'').Trim() -cne $notes) {
    throw 'Published notes differ from the tagged source.'
}
$manifest = [Text.Encoding]::ASCII.GetString($originals['SHA256SUMS.txt']).TrimEnd() -split '\r?\n'
if ($manifest.Count -ne 3) { throw 'Expected three published checksum entries.' }
foreach ($name in $names[0..2]) {
    if ($manifest -cnotcontains ($expected[$name] + '  ' + $name)) { throw "Published checksum mismatch for $name" }
}
if ($Save) {
    $dir = Join-Path $root "dist/published-$Tag"
    foreach ($path in (Join-Path $root 'dist'),$dir) {
        $item = Get-Item -LiteralPath $path -Force -ErrorAction SilentlyContinue
        if (!$item) { $item = New-Item -ItemType Directory -Path $path }
        if (!$item.PSIsContainer -or ($item.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
            throw "Expected an ordinary directory at $path"
        }
    }
    foreach ($name in $names) {
        $file = Join-Path $dir $name
        if (Test-Path -LiteralPath $file) {
            $item = Get-Item -LiteralPath $file -Force
            if ($item.PSIsContainer -or ($item.Attributes -band [IO.FileAttributes]::ReparsePoint) -or
                (Get-FileHash -LiteralPath $file).Hash -ne $expected[$name]) {
                throw "Refusing to replace $file"
            }
            continue
        }
        $out = [IO.File]::Open($file, 'CreateNew', 'Write')
        try { $out.Write($originals[$name]) } finally { $out.Dispose() }
        if ((Get-FileHash -LiteralPath $file).Hash -ne $expected[$name]) { throw "Write failed for $name" }
    }
    "PASS local originals in $dir"
}
"PASS $Tag identical public files on both sites"
