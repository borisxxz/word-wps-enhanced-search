#Requires -PSEdition Desktop
param(
    [Parameter(Mandatory = $true)]
    [ValidateSet("Word", "WPS")]
    [string]$HostApp,
    [string]$BinDir
)

# Windows PowerShell 5.1, STA. No add-in registration, existing document or desktop keystrokes.
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'office-image.ps1')
$image = Get-OfficeHostImage -HostApp $HostApp
if (!$BinDir) { $BinDir = Join-Path (Split-Path -Parent $PSScriptRoot) 'dist\win-com' }
Add-Type -AssemblyName System.Windows.Forms
Add-Type -LiteralPath (Join-Path $PSScriptRoot 'isolated-input.cs') -ReferencedAssemblies System.Windows.Forms,System.Drawing
Add-Type -LiteralPath (Join-Path $BinDir 'EnhancedSearchAddIn.dll')
if (!('IsolatedDiagnostics' -as [type])) { Add-Type -LiteralPath (Join-Path $PSScriptRoot 'isolated-diagnostics.cs') }
Initialize-OfficeSmokeWindow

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

function Test-PaneReplacement {
    # The packaged WinForms editor runs on this thread. The document and undo stack belong
    # to the hidden, disposable host. Never load the user's pane preferences or post global keys.
    Switch-TestDocument $a
    $pane = [EnhancedSearchAddIn.SearchPaneControl]::new()
    $flags = [Reflection.BindingFlags]'Instance,NonPublic'
    $binding = $pane.GetType().GetField('_adapter', $flags)
    try {
        $binding.SetValue($pane, $adapter)
        $query = $pane.GetType().GetField('_txtQuery', $flags).GetValue($pane)
        $field = $pane.GetType().GetField('_txtReplace', $flags).GetValue($pane)
        $rows = $pane.GetType().GetField('_lvResults', $flags).GetValue($pane)
        $null = $rows.Handle
        $query.Text = '甲方'
        $steps = 1
        foreach ($value in '丙方', '新甲方', '') {
            Assert-RangeCheck (!$app.Visible -and $app.Documents.Count -eq 2 -and
                $app.ActiveDocument.FullName -eq $pathA -and $a.Content.Text -ceq "$sample`r" -and
                !$a.TrackRevisions -and $null -eq $pane.GetType().GetField('_loadedPrefs', $flags).GetValue($pane)) 'Invalid Enter fixture.'
            $field.Text = $value
            $pane.RunSearch()
            Assert-RangeCheck ($rows.Items.Count -eq 2 -and $app.Selection.Start -eq 2 -and
                $app.Selection.End -eq 4) 'Expected the first hit after the emoji.'
            [IsolatedInput]::Enter($field, $false, $false, $false)
            $first = "😀$value+甲方。`r"
            $right = 3 + $value.Length
            Assert-RangeCheck ($a.Content.Text -ceq $first -and $rows.Items.Count -eq 1) 'Wrong first replacement.'
            for ($i = 0; $i -lt 6; ++$i) {
                [IsolatedInput]::Enter($field, $true, ($i -eq 5), $false)
            }
            Assert-RangeCheck ($a.Content.Text -ceq $first -and $rows.Items.Count -eq 1 -and
                $app.Selection.Start -eq $right -and $app.Selection.End -eq ($right + 2) -and
                $app.Selection.Text -ceq '甲方') 'Enter repeat changed the next hit or lost its selection.'
            [IsolatedInput]::Enter($field, $false, $true, $false)
            Assert-RangeCheck ($a.Content.Text -ceq "😀$value+$value。`r" -and !$rows.Items.Count -and
                !$app.Visible -and $app.ActiveDocument.FullName -eq $pathA) 'Wrong result after a fresh Enter.'
            [void]$a.Undo([ref]$steps)
            Assert-RangeCheck ($a.Content.Text -ceq $first) 'One undo should restore only the second hit.'
            [void]$a.Undo([ref]$steps)
            Assert-RangeCheck ($a.Content.Text -ceq "$sample`r" -and $b.Content.Text -ceq "$sample`r" -and
                $b.Saved) 'Two undos should restore A without touching B.'
            Write-Host "[$HostApp] PASS direct Enter, length $($value.Length), six repeats, next hit $right, fresh Enter and two undos"
        }
    } finally {
        $binding.SetValue($pane, $null)
        $pane.Dispose()
    }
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
        Assert-RangeCheck (![IsolatedInput]::Escape($editor,$false) -and $a.Range(2, 4).HighlightColorIndex -eq 7) 'Esc was consumed in B with highlights only in A.'
        Switch-TestDocument $a
        Assert-RangeCheck (![IsolatedInput]::Escape($editor,$true) -and $a.Range(2, 4).HighlightColorIndex -eq 7) 'Ctrl+Esc cleared a highlight.'
        $a.Protect(3, $false, '')
        try {
            Assert-RangeCheck ($a.ProtectionType -eq 3) 'Expected read-only protection.'
            $rejected = $false
            try { Invoke-Document clearTempHighlights | Out-Null }
            catch {
                if ($_.Exception.Message -notmatch 'Document is (protected against editing|Read-Only)') { throw }
                $rejected = $true
            }
            Assert-RangeCheck ($rejected -and $a.Range(2, 4).HighlightColorIndex -eq 7) 'Cleared a protected document.'
        } finally { $a.Unprotect('') }
        $handled = [IsolatedInput]::Escape($editor,$false)
        $colorA = $a.Range(2, 4).HighlightColorIndex
        $colorB = $b.Range(2, 4).HighlightColorIndex
        Assert-RangeCheck ($handled -and $colorA -eq 4 -and $colorB -eq 3) "Esc restore failed, handled=$handled A=$colorA B=$colorB."
        Assert-RangeCheck (![IsolatedInput]::Escape($editor,$false)) 'Esc still handled after both highlights were cleared.'
        Write-Host "[$HostApp] PASS Ctrl+Esc preserved highlights, plain Esc restored only A, A=$colorA B=$colorB"
        Write-Host "[$HostApp] PASS protected document retained highlights for retry"
    } finally { $pane.Dispose() }
    Write-Host "[$HostApp] PASS same-name switch, previous scan, mixed colors, independent highlights and pane Esc"
}

function Test-LockedHighlights {
    Switch-TestDocument $a
    $a.Content.Text = 'AAxxAA'
    $cc = $a.ContentControls.Add(0, $a.Range(0,2))
    $start = $cc.Range.Start
    $end = $a.Content.End - 1
    $one = $a.Range($start, ($start + 2))
    $two = $a.Range(($end - 2), $end)
    $body = $a.Content.Text
    Assert-RangeCheck ($one.Text -ceq 'AA' -and $two.Text -ceq 'AA') 'Invalid content control fixture.'
    $pane = [EnhancedSearchAddIn.SearchPaneControl]::new()
    try {
        $flags = [Reflection.BindingFlags]'Instance,NonPublic'
        $pane.GetType().GetField('_adapter', $flags).SetValue($pane, $adapter)
        $editor = $pane.GetType().GetField('_txtQuery', $flags).GetValue($pane)
        $status = $pane.GetType().GetField('_lblStatus', $flags).GetValue($pane)
        # A locked hit can also roll back a successful neighboring highlight.
        $one.HighlightColorIndex = 3
        $two.HighlightColorIndex = 4
        $cc.LockContents = $true
        try {
            $hits = @(Find-TestHits 'body' 'AA')
            $hl = Invoke-Document highlightMatches @{ matches = $hits; color = 'yellow' }
            $after = $a.Range(($end - 2), $end).HighlightColorIndex
            Assert-RangeCheck ($one.HighlightColorIndex -eq 3 -and $after -eq 7 -and $hl['count'] -eq 1) 'Did not skip the locked hit.'
        } finally { $cc.LockContents = $false }
        $result = Invoke-Document clearTempHighlights
        Assert-RangeCheck ($result['count'] -eq 1 -and $one.HighlightColorIndex -eq 3 -and
            $two.HighlightColorIndex -eq 4 -and $a.Content.Text -ceq $body) 'Clear modified an unhighlighted hit.'
        Write-Host "[$HostApp] PASS confirmed one editable highlight with a locked hit, final 3/4"
        $action = [Collections.Generic.Dictionary[string,object]]::new()
        $action['type'] = 'highlight'
        $action['color'] = 'red'
        $one.HighlightColorIndex = 3
        $two.HighlightColorIndex = 4
        $hits = @(Find-TestHits 'body' 'AA')
        $hl = Invoke-Document highlightMatches @{ matches = $hits; color = 'yellow' }
        Assert-RangeCheck ($hl['count'] -eq 2 -and $one.HighlightColorIndex -eq 7 -and
            $two.HighlightColorIndex -eq 7) 'Missing temporary highlights before annotation.'
        $result = Invoke-Document annotateMatches @{ matches = $hits; action = $action }
        $clear = Invoke-Document clearTempHighlights
        Assert-RangeCheck ($result['count'] -eq 2 -and $result['skipped'] -eq 0 -and $clear['count'] -eq 0 -and
            $one.HighlightColorIndex -eq 6 -and $two.HighlightColorIndex -eq 6 -and
            $a.Content.Text -ceq $body) 'Clear removed a permanent color.'
        Write-Host "[$HostApp] PASS temporary 7/7 to permanent 6/6, nothing left to clear"
        $one.HighlightColorIndex = 3
        $two.HighlightColorIndex = 4
        $cc.LockContents = $true
        try {
            $hits = @(Find-TestHits 'body' 'AA')
            $result = Invoke-Document annotateMatches @{ matches = $hits; action = $action }
            $after = $a.Range(($end - 2), $end).HighlightColorIndex
            Assert-RangeCheck ($one.HighlightColorIndex -eq 3 -and $after -eq 6 -and
                $result['count'] -eq 1 -and $result['skipped'] -eq 1 -and
                $a.Content.Text -ceq $body) 'Expected one permanent color outside the locked hit.'
            Write-Host "[$HostApp] PASS locked permanent color, confirmed 1, skipped 1, final 3/6"
        } finally { $cc.LockContents = $false }
        foreach ($mode in 'Esc','Permanent','Batch') {
            $one.HighlightColorIndex = 3
            $two.HighlightColorIndex = 4
            $hits = @(Find-TestHits 'body' 'AA')
            $hl = Invoke-Document highlightMatches @{ matches = $hits; color = 'yellow' }
            Assert-RangeCheck ($hl['count'] -eq 2 -and $one.HighlightColorIndex -eq 7 -and
                $two.HighlightColorIndex -eq 7) 'Expected two temporary highlights.'
            $cc.LockContents = $true
            try {
                if ($mode -eq 'Esc') {
                    Assert-RangeCheck ([IsolatedInput]::Escape($editor,$false) -and
                        $status.AccessibleName -match '重试清除|Retry Clear') 'Esc did not report an incomplete restore.'
                } else {
                    if ($mode -eq 'Batch') { Invoke-Document beginUndoGroup @{ label = 'Locked highlight test' } | Out-Null }
                    $rejected = $false
                    try {
                        if ($mode -eq 'Permanent') {
                            Invoke-Document annotateMatches @{ matches = $hits; action = $action } | Out-Null
                        } else { Test-Replacement $hits[1] 'ZZ' 1 }
                    } catch {
                        if ($_.Exception.Message -notmatch 'highlights remain') { throw }
                        $rejected = $true
                    } finally {
                        if ($mode -eq 'Batch') { Invoke-Document endUndoGroup | Out-Null }
                    }
                    Assert-RangeCheck $rejected "$mode continued after a failed restore."
                }
                # Word can keep the successful write. WPS can roll it back at EndCustomRecord.
                $after = $a.Range(($end - 2), $end).HighlightColorIndex
                Assert-RangeCheck ($one.HighlightColorIndex -eq 7 -and $after -in 4,7 -and
                    $a.Content.Text -ceq $body) 'A locked hit or document text was modified.'
            } finally { $cc.LockContents = $false }
            if ($after -eq 4) { $two.HighlightColorIndex = 6 } # A manual edit must survive the retry.
            $expected = if ($after -eq 4) { 6 } else { 4 }
            Assert-RangeCheck ([IsolatedInput]::Escape($editor,$false) -and $one.HighlightColorIndex -eq 3 -and
                $two.HighlightColorIndex -eq $expected -and $a.Content.Text -ceq $body -and
                $status.AccessibleName -notmatch '重试清除|Retry Clear') 'Retry did not restore only the pending hits.'
            Assert-RangeCheck (![IsolatedInput]::Escape($editor,$false)) 'Retry retained completed highlights.'
            Write-Host "[$HostApp] PASS $mode locked highlight retry, after lock 7/$after, final 3/$expected"
        }
        # Keep the control locked for all rules. Only the second hit is editable.
        $one.HighlightColorIndex = 3
        $two.HighlightColorIndex = 4
        $hits = @(Find-TestHits body 'AA')
        $hl = Invoke-Document highlightMatches @{ matches = @($hits[1]); color = 'yellow' }
        Assert-RangeCheck ($hl['count'] -eq 1 -and $two.HighlightColorIndex -eq 7) 'Missing editable hit.'
        $cc.LockContents = $true
        try {
            Invoke-Document beginUndoGroup @{ label = 'Enhanced Search undo test' } | Out-Null
            try {
                Test-Replacement @(Find-TestHits body 'AA') 'BB' 1 1
                Test-Replacement @(Find-TestHits body 'BB') 'CC' 1
                Test-Replacement @(Find-TestHits body 'AA') 'ZZ' 0 1
            } finally { Invoke-Document endUndoGroup | Out-Null }
            $clear = Invoke-Document clearTempHighlights
            Assert-RangeCheck ($a.Content.Text -ceq "AAxxCC`r" -and $cc.Range.HighlightColorIndex -eq 3 -and
                $a.Range(($end - 2),$end).HighlightColorIndex -eq 4 -and $clear['count'] -eq 0) 'A locked hit canceled an earlier rule.'
            Assert-RangeCheck (!$app.Visible -and $app.Documents.Count -eq 2 -and
                $app.ActiveDocument.FullName -eq $pathA) 'Lost fixture before undo.'
            $steps = 1
            [void]$a.Undo([ref]$steps)
            Assert-RangeCheck ($a.Content.Text -ceq $body -and $cc.Range.HighlightColorIndex -eq 3 -and
                $a.Range(($end - 2),$end).HighlightColorIndex -eq 4) 'Undo should restore the text without temporary color.'
            Write-Host "[$HostApp] PASS two edits, locked hit skipped, one undo, final colors 3/4"

            $hits = @(Find-TestHits body 'AA')
            foreach ($kind in 'bold','color','comment') {
                $action['type'] = $kind
                $action['color'] = '#DC2626'
                $action['comment'] = 'Sample'
                $result = Invoke-Document annotateMatches @{ matches = $hits; action = $action }
                Assert-RangeCheck ($result['count'] -eq 1 -and $result['skipped'] -eq 1) "Expected one editable hit for $kind."
                if ($kind -eq 'bold') {
                    Assert-RangeCheck ($a.Range(($end - 2),$end).Font.Bold -and !$cc.Range.Font.Bold) 'Wrong bold range.'
                } elseif ($kind -eq 'color') {
                    Assert-RangeCheck ($a.Range(($end - 2),$end).Font.Color -eq 2500316 -and
                        $cc.Range.Font.Color -ne 2500316) 'Wrong text color.'
                } else {
                    Assert-RangeCheck ($a.Comments.Count -eq 1 -and $a.Comments.Item(1).Scope.Text -ceq 'AA') 'Missing comment.'
                    $a.Comments.Item(1).Delete()
                }
            }
            Write-Host "[$HostApp] PASS locked hit, bold, text color and comment on editable hit"
        } finally { $cc.LockContents = $false }
    } finally {
        $pane.Dispose()
        $cc.Delete($false)
    }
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

function Test-ManualHighlights {
    Switch-TestDocument $a
    $a.Content.Text = $sample
    $a.Range(2, 4).HighlightColorIndex = 4
    $a.Range(5, 7).HighlightColorIndex = 3
    $hits = @(Find-TestHits)
    $mark = Invoke-Document highlightMatches @{ matches = $hits; color = 'yellow' }
    Assert-RangeCheck ($mark['count'] -eq 2) 'Expected two temporary colors before manual edits.'
    $a.Range(2, 4).HighlightColorIndex = 6
    $a.Range(5, 6).HighlightColorIndex = 2
    $clear = Invoke-Document clearTempHighlights
    Assert-RangeCheck ($a.Range(2, 4).HighlightColorIndex -eq 6 -and
        $a.Range(5, 6).HighlightColorIndex -eq 2 -and $a.Range(6, 7).HighlightColorIndex -eq 3) `
        "Clear overwrote manual colors. Expected 6/2/3, got $($a.Range(2, 4).HighlightColorIndex)/$($a.Range(5, 6).HighlightColorIndex)/$($a.Range(6, 7).HighlightColorIndex)."
    Assert-RangeCheck ($clear['count'] -eq 1 -and (Invoke-Document clearTempHighlights)['count'] -eq 0 -and
        $a.Content.Text -ceq "$sample`r") 'Wrong restore count or text after manual edits.'
    Write-Host "[$HostApp] PASS manual colors preserved across whole and partial edits, final 6/2/3"
}

function Test-SaveAsHighlights {
    Switch-TestDocument $a
    $a.Content.Text = $sample
    $a.Range(2, 4).HighlightColorIndex = 4
    $a.Range(5, 7).HighlightColorIndex = 3
    $hits = @(Find-TestHits)
    $mark = Invoke-Document highlightMatches @{ matches = $hits; color = 'yellow' }
    Assert-RangeCheck ($mark['count'] -eq 2 -and $a.Range(2, 4).HighlightColorIndex -eq 7 -and
        $a.Range(5, 7).HighlightColorIndex -eq 7) 'Expected two temporary colors before Save As.'
    $a.SaveAs([ref]$pathCopy, [ref]$format, [ref]$off, [ref]$empty, [ref]$off)
    # Use the new path for the session guard only within this test.
    $pathA = $pathCopy
    Switch-TestDocument $a
    Test-ChangedDocument { Select-TestHit $hits[0] }
    Test-ChangedDocument { Test-Replacement $hits[1] '乙方' 0 1 }
    Switch-TestDocument $b
    Assert-RangeCheck ((Invoke-Document clearTempHighlights)['count'] -eq 0) 'Cleared an inactive copy.'
    Switch-TestDocument $a
    $clear = Invoke-Document clearTempHighlights
    Assert-RangeCheck ($clear['count'] -eq 2 -and $a.Range(2, 4).HighlightColorIndex -eq 4 -and
        $a.Range(5, 7).HighlightColorIndex -eq 3) "Save As lost the original colors. Restored $($clear['count']) of 2."
    Assert-RangeCheck ((Invoke-Document clearTempHighlights)['count'] -eq 0) 'Save As restored a color twice.'
    $fresh = @(Find-TestHits)
    Test-Position $fresh[1] ($a.Range(5, 7))
    Assert-RangeCheck ($a.FullName -eq $pathCopy -and !$app.Visible -and
        [RangeSmokeWindow]::ProcessId($a.ActiveWindow.Hwnd) -eq $owner) 'Lost the Save As fixture.'
    $a.Save()
    $discard = 0
    $a.Close([ref]$discard)
    $script:a = $null
    $script:a = $app.Documents.Open([ref]$pathCopy, [ref]$off, [ref]$off, [ref]$off)
    Switch-TestDocument $a
    Test-ChangedDocument { Select-TestHit $fresh[1] }
    Assert-RangeCheck ($a.Range(2, 4).HighlightColorIndex -eq 4 -and $a.Range(5, 7).HighlightColorIndex -eq 3 -and
        $a.Content.Text -ceq "$sample`r") 'The saved copy did not preserve both colors and the original text.'
    Write-Host "[$HostApp] PASS Save As kept both original colors through save and reopen, stale results rejected"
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
$pathCopy = [IO.Path]::Combine($dir, '另存 #1 %20.docx')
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
    $hostArch = [PluginSetup.WindowsArchitecture]::ReadImage($activeImage)
    Assert-RangeCheck ($hostArch -eq $image.Architecture) 'The active server is not x64.'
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

    Test-PaneReplacement
    Test-BatchSwitch
    Test-BodyAndHighlights
    Test-LockedHighlights
    Test-Selection
    Test-HeadersAndFooters
    Test-ManualHighlights
    Test-SaveAsHighlights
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
    if (Test-Path -LiteralPath $pathCopy) { Remove-Item -LiteralPath $pathCopy }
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
