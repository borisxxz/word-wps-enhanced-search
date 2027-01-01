#Requires -PSEdition Desktop
param(
    [Parameter(Mandatory = $true)]
    [ValidateSet("Word", "WPS")]
    [string]$HostApp,
    [ValidateSet('x86','x64')][string]$ExpectedHostArchitecture,
    [string]$BinDir
)

# Windows PowerShell 5.1, STA. No add-in registration, existing document or desktop keystrokes.
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'office-image.ps1')
if ($ExpectedHostArchitecture) {
    $image = Get-OfficeHostImage -HostApp $HostApp
    if ($image.Architecture -ne $ExpectedHostArchitecture) {
        throw "Expected $ExpectedHostArchitecture $HostApp, found $($image.Architecture). No host started."
    }
}
if (!$BinDir) { $BinDir = Join-Path (Split-Path -Parent $PSScriptRoot) 'dist\win-com' }
Add-Type -AssemblyName System.Windows.Forms
Add-Type -Path (Join-Path $BinDir 'EnhancedSearchAddIn.dll')
if (!('IsolatedDiagnostics' -as [type])) { Add-Type -Path (Join-Path $PSScriptRoot 'isolated-diagnostics.cs') }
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

function Assert-RangeCheck($condition, $message) {
    if (!$condition) { throw "[$HostApp] $message" }
}

function Invoke-Document($method, [hashtable]$parameters = @{}) {
    if ($method -ne 'endUndoGroup') {
        Assert-RangeCheck (!$app.Visible -and $app.Documents.Count -eq 2 -and
            $app.ActiveDocument.FullName -in $pathA, $pathB) 'Lost the isolated test session.'
    }
    $request = [Collections.Generic.Dictionary[string,object]]::new()
    foreach ($key in $parameters.Keys) { $request[$key] = $parameters[$key] }
    $adapter.HandleRpc("doc.$method", $request)
}

function Find-TestHits($scope = 'body', $query = '甲方') {
    $scan = Invoke-Document extractSegments @{
        selectionOnly = $scope -eq 'selection'
        headersFooters = $scope -eq 'headers'
        body = $scope -eq 'body'
        tables = $false; textBoxes = $false; footnotes = $false; deferPages = $true
    }
    $result = [EnhancedSearchAddIn.RustCoreBridge]::Invoke('search', @{
        segments = $scan['segments']
        options = @{ mode = 'regex'; query = $query }
    })
    $result['matches']
}

function Test-Replacement([object[]]$hits, $newText, $count, $skipped = 0) {
    $plan = [EnhancedSearchAddIn.RustCoreBridge]::Invoke('build_replace_plan', @{
        matches = $hits; template = $newText
    })
    $result = Invoke-Document replaceMatches @{ replacements = $plan }
    Assert-RangeCheck ($result['count'] -eq $count -and $result['skipped'] -eq $skipped) `
        "Expected $count replacements and $skipped skipped, got $($result['count']) and $($result['skipped'])."
}

function Select-TestHit($hit) {
    Invoke-Document selectMatch @{
        segmentId = $hit['segmentId']; start = $hit['start']; length = $hit['length']; expectedText = $hit['matchText']
    }
}

function Test-Position($hit, $target) {
    $result = Select-TestHit $hit
    $sel = $app.Selection
    Assert-RangeCheck ($result['ok'] -and $sel.StoryType -eq $target.StoryType -and
        $sel.Start -eq $target.Start -and $sel.End -eq $target.End -and $sel.Text -ceq $hit['matchText']) `
        "Wrong selection for $($hit['segmentId']) at $($hit['start']). Expected story $($target.StoryType) [$($target.Start),$($target.End)), got $($sel.StoryType) [$($sel.Start),$($sel.End))."
}

function Test-StaleHit($hit) {
    $previous = $app.Selection.Range.Duplicate
    $result = Select-TestHit $hit
    $sel = $app.Selection
    Assert-RangeCheck (!$result['ok'] -and $sel.StoryType -eq $previous.StoryType -and
        $sel.Start -eq $previous.Start -and $sel.End -eq $previous.End) "Stale hit redirected in $($hit['segmentId'])."
    Test-Replacement $hit '乙方' 0 1
}

# Where-Object wraps hits in PSObject. Pass the same raw dictionaries the WinForms pane supplies.
function Test-ScopedHighlights([Collections.Generic.Dictionary[string,object][]]$hits, $valid, $untouched) {
    foreach ($range in $valid) { $range.HighlightColorIndex = 4 }
    foreach ($range in $untouched) { $range.HighlightColorIndex = 3 }
    $hl = Invoke-Document highlightMatches @{ matches = $hits; color = 'yellow' }
    Assert-RangeCheck ($hl['count'] -eq $valid.Count) "Expected $($valid.Count) highlights in $($hits[0]['segmentId']), got $($hl['count'])."
    foreach ($range in $valid) { Assert-RangeCheck ($range.HighlightColorIndex -eq 7) 'Valid hit was not highlighted.' }
    foreach ($range in $untouched) { Assert-RangeCheck ($range.HighlightColorIndex -eq 3) 'Highlighted stale or out-of-scope text.' }
    $clear = Invoke-Document clearTempHighlights
    Assert-RangeCheck ($clear['count'] -eq $valid.Count) 'Wrong number of restored highlights.'
    foreach ($range in $valid) { Assert-RangeCheck ($range.HighlightColorIndex -eq 4) 'Failed to restore a valid hit.' }
    foreach ($range in $untouched) { Assert-RangeCheck ($range.HighlightColorIndex -eq 3) 'Clear changed an unrelated color.' }
}

function Test-ChangedDocument([scriptblock]$operation) {
    try { & $operation | Out-Null }
    catch {
        if ($_.Exception.Message -match 'Active document changed') { return }
        throw
    }
    throw "[$HostApp] Expected the active document guard to reject this operation."
}

function Switch-TestDocument($doc) {
    Assert-RangeCheck ($doc.FullName -in $pathA, $pathB -and
        [RangeSmokeWindow]::ProcessId($doc.ActiveWindow.Hwnd) -eq $owner) 'Unexpected document or window owner.'
    $doc.Activate()
    Assert-RangeCheck ($app.ActiveDocument.FullName -eq $doc.FullName -and $app.Documents.Count -eq 2) 'Unexpected active document.'
}

function Test-BodyAndHighlights {
    Switch-TestDocument $a
    $hits = @(Find-TestHits)
    Assert-RangeCheck ($hits.Count -eq 2 -and $hits[0]['start'] -eq 2 -and $hits[1]['start'] -eq 5) 'Unexpected UTF-16 offsets.'
    Test-Position $hits[1] ($a.Range(5, 7))
    $a.Range(5, 7).Text = '丙方'
    Test-StaleHit $hits[1]
    Assert-RangeCheck ($a.Content.Text -ceq "😀甲方+丙方。`r" -and $b.Content.Text -ceq "$sample`r") 'A stale replacement changed another occurrence.'
    Write-Host "[$HostApp] PASS stale second hit after emoji"

    $a.Range(5, 7).Text = '甲方'
    $a.Range(2, 3).HighlightColorIndex = 4
    $a.Range(3, 4).HighlightColorIndex = 3
    $hits = @(Find-TestHits)
    $mixed = Invoke-Document highlightMatches @{ matches = @($hits[0]); color = 'yellow' }
    Assert-RangeCheck ($mixed['count'] -eq 0 -and $a.Range(2, 3).HighlightColorIndex -eq 4 -and
        $a.Range(3, 4).HighlightColorIndex -eq 3) 'Temporary highlight overwrote mixed colors.'
    $a.Range(2, 4).HighlightColorIndex = 4
    $b.Range(2, 4).HighlightColorIndex = 3
    $hits = @(Find-TestHits)
    $hl = Invoke-Document highlightMatches @{ matches = @($hits[0]); color = 'yellow' }
    Assert-RangeCheck ($hl['count'] -eq 1 -and $a.Range(2, 4).HighlightColorIndex -eq 7) 'Could not highlight A.'
    Switch-TestDocument $b
    Test-ChangedDocument { Test-Replacement $hits[1] '乙方' 0 1 }
    $other = @(Find-TestHits)
    Test-Replacement $hits[1] '乙方' 0 1
    Assert-RangeCheck ($a.Content.Text -ceq "$sample`r" -and $b.Content.Text -ceq "$sample`r") 'Old scan changed a document.'
    $hl = Invoke-Document highlightMatches @{ matches = @($other[0]); color = 'yellow' }
    Assert-RangeCheck ($hl['count'] -eq 1 -and $b.Range(2, 4).HighlightColorIndex -eq 7) 'Could not highlight B.'
    $clear = Invoke-Document clearTempHighlights
    Assert-RangeCheck ($clear['count'] -eq 1 -and $b.Range(2, 4).HighlightColorIndex -eq 3 -and
        $a.Range(2, 4).HighlightColorIndex -eq 7) 'Clearing B changed the highlight in A.'
    # Route WM_KEYDOWN through the query editor, without loading user profiles or sending desktop keys.
    $pane = [EnhancedSearchAddIn.SearchPaneControl]::new()
    try {
        $flags = [Reflection.BindingFlags]'Instance,NonPublic'
        $pane.GetType().GetField('_adapter', $flags).SetValue($pane, $adapter)
        $editor = $pane.GetType().GetField('_txtQuery', $flags).GetValue($pane)
        $esc = [Windows.Forms.Message]::Create($editor.Handle, 0x100, [IntPtr]27, [IntPtr]0)
        Assert-RangeCheck (!$editor.PreProcessMessage([ref]$esc) -and $a.Range(2, 4).HighlightColorIndex -eq 7) 'Esc was consumed in B with highlights only in A.'
        Switch-TestDocument $a
        Assert-RangeCheck ($editor.PreProcessMessage([ref]$esc) -and $a.Range(2, 4).HighlightColorIndex -eq 4 -and
            $b.Range(2, 4).HighlightColorIndex -eq 3) 'Esc did not restore A independently.'
        Assert-RangeCheck (!$editor.PreProcessMessage([ref]$esc)) 'Esc still handled after both highlights were cleared.'
    } finally { $pane.Dispose() }
    Write-Host "[$HostApp] PASS same-name switch, previous scan, mixed colors, independent highlights and pane Esc"
}

function Test-Selection {
    $outside = '甲方外'
    $inside = "$sample`r$sample"
    $a.Content.Text = $outside + $inside + '外甲方'
    $start = $outside.Length
    $a.Range($start, $start + $inside.Length).Select()
    $hits = @(Find-TestHits selection)
    Assert-RangeCheck ($hits.Count -eq 4) "Expected 4 hits within two clipped paragraphs, got $($hits.Count)."
    $targets = foreach ($offset in 2, 5, 11, 14) { $a.Range($start + $offset, $start + $offset + 2) }
    foreach ($i in 0..3) { Test-Position $hits[$i] $targets[$i] }
    $targets[1].Text = '丙方'
    Test-StaleHit $hits[1]
    $edited = "😀甲方+丙方。`r$sample"
    Assert-RangeCheck ($a.Content.Text -ceq ($outside + $edited + "外甲方`r")) 'Stale selection hit was redirected.'
    $end = $start + $inside.Length
    Test-ScopedHighlights $hits $targets[0, 2, 3] @($a.Range(0, 2), $a.Range($start + 5, $start + 7), $a.Range($end + 1, $end + 3))
    Test-Replacement $hits '委托方' 3 1
    Assert-RangeCheck ($a.Content.Text -ceq ($outside + $edited.Replace('甲方', '委托方') + "外甲方`r")) 'Replacement escaped the selected range.'
    Write-Host "[$HostApp] PASS clipped selection across two paragraphs, stale and length-changing edits"
}

function Test-HeadersAndFooters {
    $body = "$sample`r偶页`r奇页"
    $a.Content.Text = $body
    $a.Paragraphs.Item(2).Range.ParagraphFormat.PageBreakBefore = -1
    $a.Paragraphs.Item(3).Range.ParagraphFormat.PageBreakBefore = -1
    $section = $a.Sections.Item(1)
    $section.PageSetup.DifferentFirstPageHeaderFooter = -1
    $section.PageSetup.OddAndEvenPagesHeaderFooter = -1
    $stories = foreach ($i in 1..3) {
        foreach ($kind in 'Headers', 'Footers') {
            $label = $kind.Substring(0, 1) + $i
            $part = $section.$kind.Item($i)
            $part.Range.Text = $label + $sample
            $prefix = if ($kind -eq 'Headers') { 'hdr' } else { 'ftr' }
            @{ part = $part; label = $label; prefix = "${prefix}:1:${i}:1@" }
        }
    }
    $a.Repaginate()
    Assert-RangeCheck ($a.ComputeStatistics(2) -ge 3) 'Expected first, even and odd pages.'
    $types = $stories | ForEach-Object { [int]$_.part.Range.StoryType } | Sort-Object
    Assert-RangeCheck (($types -join ',') -eq '6,7,8,9,10,11') 'Expected all six header/footer stories.'
    $allHits = @(Find-TestHits headers)
    Assert-RangeCheck ($allHits.Count -eq 12) "Expected 12 header/footer hits, got $($allHits.Count)."
    foreach ($story in $stories) {
        $pair = @($allHits | Where-Object { $_['segmentId'].StartsWith($story.prefix) })
        Assert-RangeCheck ($pair.Count -eq 2) "Missing $($story.label) hits."
        # WPS can use a nonzero base offset even for a section's first header paragraph.
        $target = $story.part.Range
        $target.SetRange($target.Start + 7, $target.Start + 9)
        Test-Position $pair[1] $target
        $target.Text = '丙方'
        Test-StaleHit $pair[1]
        Assert-RangeCheck ($story.part.Range.Text -ceq ($story.label + "😀甲方+丙方。`r")) "Stale hit redirected in $($story.label)."
        $valid = $story.part.Range
        $valid.SetRange($valid.Start + 4, $valid.Start + 6)
        $changed = $story.part.Range
        $changed.SetRange($changed.Start + 7, $changed.Start + 9)
        Test-ScopedHighlights $pair @($valid) @($changed, $a.Range(2, 4))
        Test-Replacement $pair[0] '乙方' 1
    }
    foreach ($story in $stories) {
        Assert-RangeCheck ($story.part.Range.Text -ceq ($story.label + "😀乙方+丙方。`r")) "Wrong text in $($story.label)."
    }
    $bodyHits = @(Find-TestHits)
    Test-Position $bodyHits[0] ($a.Range(2, 4))
    Assert-RangeCheck ($a.Content.Text -ceq "$body`r") 'Header or footer action changed body text.'
    Write-Host "[$HostApp] PASS first, odd and even headers/footers and return to body"
}

function Test-BatchSwitch {
    Switch-TestDocument $a
    $before = $b.Content.Text
    Assert-RangeCheck ($b.Saved -and $before -ceq "$sample`r") 'Second document already modified.'
    Invoke-Document beginUndoGroup @{ label = 'Range smoke' } | Out-Null
    try {
        $firstRule = @(Find-TestHits body '甲方(?=\+)')
        Test-Replacement $firstRule '乙方' 1
        Switch-TestDocument $b
        Test-ChangedDocument { Find-TestHits }
    } finally { Invoke-Document endUndoGroup | Out-Null }
    Assert-RangeCheck ($a.Content.Text -ceq "😀乙方+甲方。`r" -and $b.Content.Text -ceq $before -and $b.Saved) 'Batch lost rule 1 or modified the new document.'
    Assert-RangeCheck (@(Find-TestHits).Count -eq 2) 'Batch guard not released.'
    $a.Content.Text = $sample
    Write-Host "[$HostApp] PASS batch switch kept rule 1, left B untouched and released the guard"
}

$sample = '😀甲方+甲方。'
$progId = if ($HostApp -eq 'Word') { 'Word.Application' } else { 'KWPS.Application' }
$processName = if ($HostApp -eq 'Word') { 'WINWORD' } else { 'wps' }
$dir = Join-Path ([IO.Path]::GetTempPath()) ('es_range_' + [guid]::NewGuid().ToString('N'))
$pathA = [IO.Path]::Combine($dir, 'a', 'range.docx')
$pathB = [IO.Path]::Combine($dir, 'b', 'range.docx')
$initial = @(Get-Process -Name $processName -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$owned = $false
$a = $b = $adapter = $null
$app = New-Object -ComObject $progId
try {
    $newIds = @(Get-Process -Name $processName | Where-Object { $_.Id -notin $initial } | Select-Object -ExpandProperty Id)
    Assert-RangeCheck (!$app.Visible -and $app.Documents.Count -eq 0 -and $app.Windows.Count -eq 0 -and $newIds.Count) 'Refusing to use a shared host.'
    $a = $app.Documents.Add()
    $owner = [RangeSmokeWindow]::ProcessId($a.ActiveWindow.Hwnd)
    $owned = $owner -in $newIds
    Assert-RangeCheck $owned 'Could not verify a new host window.'
    $alerts = $app.DisplayAlerts
    $activeImage = [RangeSmokeWindow]::ImagePath($owner)
    $hostArch = Get-OfficeImageArchitecture -Path $activeImage
    if ($ExpectedHostArchitecture) {
        Assert-RangeCheck ($ExpectedHostArchitecture -eq $hostArch) 'The active server differs from the requested architecture.'
    }
    $hostBuild = (Get-Item -LiteralPath $activeImage).VersionInfo.FileVersion
    [IsolatedDiagnostics]::Redirect([EnhancedSearchAddIn.WordSearchAdapter].Assembly, $dir)
    $app.DisplayAlerts = 0
    $a.Content.Text = $sample
    $format = 12 # wdFormatXMLDocument
    $off = $false
    $empty = ''
    New-Item -ItemType Directory -Path (Split-Path $pathA), (Split-Path $pathB) | Out-Null
    $a.SaveAs([ref]$pathA, [ref]$format, [ref]$off, [ref]$empty, [ref]$off)
    Copy-Item -LiteralPath $pathA -Destination $pathB
    $b = $app.Documents.Open([ref]$pathB, [ref]$off, [ref]$off, [ref]$off)
    Assert-RangeCheck ($a.FullName -eq $pathA -and $b.FullName -eq $pathB -and $a.Name -eq $b.Name) 'Expected two same-name documents.'
    Write-Host "[$HostApp $hostBuild $hostArch] Isolated process $owner, $([IntPtr]::Size * 8)-bit client"
    $adapter = [EnhancedSearchAddIn.WordSearchAdapter]::new($app)

    # Reopen exactly the same path. A FullName-only check would accept the previous live ranges.
    Switch-TestDocument $b
    $old = @(Find-TestHits)
    Assert-RangeCheck ($old.Count -eq 2) 'Expected two hits before closing B.'
    $discard = 0
    $b.Close([ref]$discard)
    $b = $null
    $b = $app.Documents.Open([ref]$pathB, [ref]$off, [ref]$off, [ref]$off)
    Assert-RangeCheck ($b.FullName -eq $pathB) 'Did not reopen B at its original path.'
    Switch-TestDocument $b
    Test-ChangedDocument { Test-Replacement $old[1] '乙方' 0 1 }
    Write-Host "[$HostApp] PASS rejected stale hits after reopening the identical path"

    Test-BatchSwitch
    Test-BodyAndHighlights
    Test-Selection
    Test-HeadersAndFooters
    [IsolatedDiagnostics]::Verify($dir)
} finally {
    if ($adapter) { $adapter.Dispose() }
    $discard = 0
    foreach ($doc in $b, $a) {
        if ($null -ne $doc) { try { $doc.Close([ref]$discard) } catch { Write-Warning $_ } }
    }
    if ($owned) {
        if (!$app.Visible -and $app.Documents.Count -eq 0) { $app.Quit([ref]$discard) }
        else { $app.DisplayAlerts = $alerts }
    }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
    foreach ($file in $pathA, $pathB) {
        if (Test-Path -LiteralPath $file) { Remove-Item -LiteralPath $file }
        $parent = Split-Path $file
        if (Test-Path -LiteralPath $parent) { [IO.Directory]::Delete($parent) }
    }
    $logs = Join-Path $dir 'logs'
    if (Test-Path -LiteralPath $logs) {
        [IO.File]::Delete((Join-Path $logs 'addin.log'))
        [IO.Directory]::Delete($logs)
    }
    if (Test-Path -LiteralPath $dir) { [IO.Directory]::Delete($dir) }
}
