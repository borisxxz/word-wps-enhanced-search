param(
    [string]$BinDir = (Join-Path (Split-Path -Parent $PSScriptRoot) 'dist\win-com'),
    [int]$ExpectedScalePercent = 0,
    [ValidatePattern('\AEsTest[0-9a-f]{32}\z')][string]$TestDesktop
)
# No COM host, real document, account, installation or persisted settings required.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type -LiteralPath (Join-Path $PSScriptRoot 'isolated-input.cs') -ReferencedAssemblies System.Windows.Forms,System.Drawing
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
// Simulate two same-named tabs sharing the same top-level window.
public sealed class FocusTestApp {
    public sealed class Document { public string FullName { get { return "same.docx"; } } }
    public Document ActiveDocument = new Document();
    public FocusTestApp Documents { get { return this; } }
    public int Count { get { return 2; } }
    public FocusTestApp Selection { get { return this; } }
    public int Start = 0, End = 4, StoryType = 1;
    public string Text { get { return "term"; } }
}
public static class PaneScrollStyle {
    [DllImport("kernel32.dll")] static extern int GetCurrentThreadId();
    [DllImport("user32.dll")] static extern IntPtr GetThreadDesktop(int tid);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)]
    static extern bool GetUserObjectInformation(IntPtr obj, int index, System.Text.StringBuilder value, int size, out int needed);
    public static bool OnDesktop(string name) {
        int needed;
        var value = new System.Text.StringBuilder(128);
        return GetUserObjectInformation(GetThreadDesktop(GetCurrentThreadId()),2,value,value.Capacity*2,out needed)
            && value.ToString() == name;
    }
    [DllImport("user32.dll", EntryPoint="GetWindowLongW")]
    private static extern int GetWindowLong(IntPtr window, int index);
    public static bool Horizontal(IntPtr window) { return (GetWindowLong(window, -16) & 0x00100000) != 0; }
    [DllImport("user32.dll")] private static extern bool SetWindowPos(IntPtr window, IntPtr after, int x, int y, int w, int h, uint flags);
    public static bool Resize(IntPtr window, int w, int h) {
        // WinForms caps managed form sizes at the monitor's tracking limit. Size the
        // borderless test window without moving, activating or changing its z-order.
        return SetWindowPos(window, IntPtr.Zero, 0, 0, w, h, 0x02 | 0x04 | 0x10);
    }
    [DllImport("user32.dll")] private static extern uint GetDpiForWindow(IntPtr window);
    public static uint Dpi(IntPtr window) {
        try { return GetDpiForWindow(window); }
        catch (EntryPointNotFoundException) { return 0; }
    }
}
'@
$report = $null
if ($TestDesktop) {
    if (![PaneScrollStyle]::OnDesktop($TestDesktop) -or (Split-Path -Leaf $PSScriptRoot) -notmatch '^EsPane[0-9a-f]{16}$') {
        throw 'Expected the private layout worker and test directory.'
    }
    $BinDir = $PSScriptRoot
    $path = Join-Path $BinDir 'pane-worker.log'
    [IO.File]::Open($path, 'CreateNew', 'Write').Dispose()
    $report = $path
    [IO.File]::AppendAllText($report, "PASS private layout desktop`r`n")
}
function Write-LayoutResult([string]$line) {
    if ($report) { [IO.File]::AppendAllText($report, "$line`r`n") }
    else { Write-Output $line }
}
trap {
    if ($report) { Write-LayoutResult "$_ $($_.InvocationInfo.PositionMessage)" }
    break
}
function Assert-ListFits([Windows.Forms.ListView]$list, [string]$name) {
    [Windows.Forms.Application]::DoEvents()
    $used = ($list.Columns | Measure-Object -Property Width -Sum).Sum
    if (!$list.Visible -or $used -gt $list.ClientSize.Width -or [PaneScrollStyle]::Horizontal($list.Handle) -or
        $list.ClientSize.Height -lt 2 * $list.Font.Height) {
        throw "$name does not fit at $width px, Chinese=$zh, rows=$($list.Items.Count), columns=$used, client=$($list.ClientSize)"
    }
}
function Assert-InView([Windows.Forms.Control]$control, [string]$name) {
    if (!$control.Visible -or $control.ClientSize.Width -le 0 -or $control.ClientSize.Height -le 0) {
        throw "$name is missing at $size, Chinese=$zh"
    }
    $area = $control.RectangleToScreen($control.ClientRectangle)
    for ($parent = $control.Parent; $parent; $parent = $parent.Parent) {
        if (!$parent.RectangleToScreen($parent.ClientRectangle).Contains($area)) {
            throw "$name ($area) is clipped by $($parent.GetType().Name) ($($parent.RectangleToScreen($parent.ClientRectangle))) at $size, Chinese=$zh"
        }
    }
}
function Assert-ButtonText([Windows.Forms.Button]$button) {
    $textSize = [Windows.Forms.TextRenderer]::MeasureText($button.Text, $button.Font, [Drawing.Size]::Empty,
        [Windows.Forms.TextFormatFlags]'NoPrefix,NoPadding,SingleLine')
    $needed = $textSize.Width + $button.Padding.Horizontal + 4
    if ($button.Image) { $needed += $button.Image.Width + 4 }
    if (!$button.Text.Trim() -or $needed -gt $button.ClientSize.Width -or $textSize.Height -gt $button.ClientSize.Height) {
        throw "Clipped '$($button.Text)' at $size, Chinese=$zh, width=$needed, client=$($button.ClientSize)"
    }
}
function Assert-Reachable([string]$field, [int]$lines = 1) {
    $control = $type.GetField($field, $flags).GetValue($pane)
    if ($control.ClientSize.Height -lt $lines * $control.Font.Height) {
        throw "$field needs $lines lines at $size, Chinese=$zh, client=$($control.ClientSize), line=$($control.Font.Height)"
    }
    if (!$control.Focus()) {
        throw "$field focus failed at $size, Chinese=$zh, visible=$($control.Visible), enabled=$($control.Enabled), canFocus=$($control.CanFocus), paneFocused=$($pane.ContainsFocus), active=$($pane.ActiveControl.AccessibleName)"
    }
    [Windows.Forms.Application]::DoEvents()
    Assert-InView $control $field
    if ($control -is [Windows.Forms.Button]) { Assert-ButtonText $control }
}
function Get-PaneField([string]$name) { $type.GetField($name, $flags).GetValue($pane) }
function Assert-Hint([string]$field, [string]$pattern) {
    $label = Get-PaneField $field
    $bounds = [Drawing.Size]::new($label.ClientSize.Width, [int]::MaxValue)
    $needed = [Windows.Forms.TextRenderer]::MeasureText($label.Text, $label.Font, $bounds,
        [Windows.Forms.TextFormatFlags]'NoPrefix,WordBreak')
    if (!$label.Visible -or $label.Text -notmatch $pattern -or $needed.Width -gt $label.ClientSize.Width -or
        $needed.Height -gt $label.ClientSize.Height) {
        throw "Unreadable $field '$($label.Text)' at $size, Chinese=$zh, needs $needed, bounds=$($label.Bounds), parent=$($label.Parent.DisplayRectangle)"
    }
    if ($label.AccessibleName -ne $label.Text -and
        ((Get-PaneField '_toolTip').GetToolTip($label) -ne $label.AccessibleName -or !$label.AccessibleName)) {
        throw "Missing full text for $field at $size"
    }
}
function Assert-FocusedQuery {
    Assert-InView $query 'Focused query'
    Assert-InView $queryButtons[1] 'Regex reference beside focused query'
    Assert-InView $queryButtons[2] 'Macro toggle beside focused query'
    if ($query.ClientSize.Height -lt 2 * $query.Font.Height) { throw 'Query must keep two input lines' }
    $header = $queryButtons[1].Parent
    $caption = $header.GetControlFromPosition(0,0)
    if ($header.GetColumnSpan($caption) -eq 1) { Assert-InView $caption 'Query caption' }
    if ($caption.AccessibleName -notmatch 'Enter.+Alt' -or ($caption.Text -ne $caption.AccessibleName -and
        (Get-PaneField '_toolTip').GetToolTip($caption) -ne $caption.AccessibleName)) {
        throw "Missing full query shortcut hint at $size, Chinese=$zh"
    }
    $hint = Get-PaneField '_lblQueryPlaceholder'
    if (!$query.Text -and (!$hint.Visible -or !$hint.Parent.ClientRectangle.Contains($hint.Bounds))) {
        throw "Query placeholder $($hint.Bounds) is clipped at $size, Chinese=$zh, client=$($query.ClientRectangle)"
    }
}
function Assert-ExpandedFilters {
    $macros = Get-PaneField '_macroButtons'
    if ($macros.Count -ne 12) { throw 'Missing macro shortcuts' }
    foreach ($button in $macros) {
        if (!$button.Visible) { throw 'Macro group did not expand' }
        Assert-ButtonText $button
    }
    foreach ($id in '_cboHlColor','_cboAnnoHlColor') {
        $box = Get-PaneField $id
        foreach ($color in $box.Items) {
            $textWidth = [Windows.Forms.TextRenderer]::MeasureText($color, $box.Font, [Drawing.Size]::Empty,
                [Windows.Forms.TextFormatFlags]'NoPrefix,NoPadding,SingleLine').Width
            if ($textWidth + $box.ItemHeight + 4 * $scale -gt $box.DropDownWidth) {
                throw "Color name '$color' does not fit in $id at $size"
            }
        }
    }
    foreach ($id in '_cboMode','_cboTemplates','_cboFuzzyDist','_cboFmtBold','_cboFmtItalic','_cboFmtUnderline','_cboFmtHl') {
        $box = Get-PaneField $id
        if (!$box.Parent.ClientRectangle.Contains($box.Bounds)) {
            throw "Clipped dropdown $id at $size, Chinese=$zh"
        }
    }
    foreach ($id in '_chkIgnoreCase','_chkMultiline','_chkSelectionOnly','_chkFullHalf','_chkPuncSpace','_chkScTc',
        '_chkScopeBody','_chkScopeTables','_chkScopeHeaders','_chkScopeTextBoxes','_chkScopeFootnotes','_chkEnableFormat') {
        $check = Get-PaneField $id
        if (!$check.Visible -or $check.Width -lt $check.PreferredSize.Width -or $check.AccessibleName -ne $check.Text) {
            throw "Clipped or untranslated $id at $size, Chinese=$zh"
        }
    }
    foreach ($id in '_cboTemplates','_btnRepAll','_chkScopeHeaders','_chkEnableFormat','_cboFmtUnderline','_cboFmtHl','_txtFmtMaxSz') {
        Assert-Reachable $id
    }
    if ($scroll.HorizontalScroll.Visible) { throw "Filters scroll horizontally at $size" }
}
[void][Reflection.Assembly]::LoadFrom((Join-Path $BinDir 'EnhancedSearchAddIn.dll'))
$pane = [EnhancedSearchAddIn.SearchPaneControl]::new()
$hostForm = [System.Windows.Forms.Form]::new()
try {
    $hostForm.Controls.Add($pane)
    $hostForm.StartPosition = 'Manual'
    $hostForm.FormBorderStyle = 'None'
    $hostForm.MaximumSize = [Drawing.Size]::new(4096,4096)
    $hostForm.Location = [Drawing.Point]::new(-16000,-16000)
    $hostForm.ShowInTaskbar = $false
    $hostForm.Show()
    $flags = [Reflection.BindingFlags]'NonPublic,Instance'
    $type = $pane.GetType()
    $scale = $type.GetField('_scale', $flags).GetValue($pane)
    Write-LayoutResult "Window DPI=$([PaneScrollStyle]::Dpi($pane.Handle)), layout scale=$scale, font height=$($pane.Font.Height) px"
    if ($ExpectedScalePercent -and ($scale * 100 -ne $ExpectedScalePercent -or
        $pane.Font.Unit -ne 'Pixel' -or $pane.Font.Size -ne 12 * $scale)) {
        throw 'The test copy must scale both dimensions and the 9 pt base font.'
    }
    $tabs = $type.GetField('_navBtns', $flags).GetValue($pane)
    $pages = $type.GetField('_pages', $flags).GetValue($pane)
    if (!$pages[0].Visible -or ($pages | Where-Object Visible).Count -ne 1) {
        throw 'The initial search page did not load'
    }
    $search = $type.GetField('_btnSearch',$flags).GetValue($pane)
    $split = $type.GetField('_splitSearch',$flags).GetValue($pane)
    $query = $type.GetField('_txtQuery', $flags).GetValue($pane)
    $queryButtons = @(
        $type.GetField('_ctxHelpBtns', $flags).GetValue($pane)['mode']
        $type.GetField('_btnOpenRegexRef', $flags).GetValue($pane)
        $type.GetField('_btnToggleMacros', $flags).GetValue($pane)
    )
    $rules = $type.GetField('_txtBatchRules', $flags).GetValue($pane)
    $retry = $type.GetField('_focusTimer', $flags).GetValue($pane)
    $lists = @('_lvResults','_lvBatchPreview')
    $exports = @($pages[2].Controls[0].Controls | ForEach-Object { $_.Controls } | Where-Object {
        $_ -is [Windows.Forms.Button] -and $_.AccessibleName -match ' (TXT|CSV)$'
    })
    if ($exports.Count -ne 2) { throw 'Expected TXT and CSV actions' }
    # Sizes in 96-DPI units. A short pane used to keep the splitter at its previous width.
    foreach ($size in '480x720','240x360','640x720','240x300','320x320','240x720','320x720') {
        $width,$height = $size.Split('x')
        $pixels = [Drawing.Size]::new(([int]$width*$scale),([int]$height*$scale))
        if (![PaneScrollStyle]::Resize($hostForm.Handle, $pixels.Width, $pixels.Height) -or $pane.ClientSize -ne $pixels) {
            throw "Could not size the pane to $size at scale $scale, got $($pane.ClientSize)"
        }
        foreach ($zh in $true,$false) {
            $type.GetField('_isZh',$flags).SetValue($pane,$zh)
            [void]$type.GetMethod('ApplyLanguage',$flags).Invoke($pane,@($false))
            foreach ($index in 0,1,2,3,0) {
                $tabs[$index].PerformClick()
                [Windows.Forms.Application]::DoEvents()
                if (!$pages[$index].Visible -or ($pages | Where-Object Visible).Count -gt 1) { throw 'Page selection failed' }
                if ($pages[$index].HorizontalScroll.Visible) { throw "Page $index scrolls horizontally at $size" }
                if ($tabs[$index].AccessibleName -ne $tabs[$index].Text) { throw 'Incorrect localized accessible name' }
                Assert-InView $tabs[$index] "Tab $index"
                Assert-InView ($type.GetField('_btnLang', $flags).GetValue($pane)) 'Language toggle'
                if ($index -lt 2) {
                    $list = $type.GetField($lists[$index], $flags).GetValue($pane)
                    Assert-ListFits $list $lists[$index]
                    if ($index -eq 0) {
                        Assert-InView $list 'Search results'
                        Assert-Hint '_lblEmptyResults' 'Enter'
                        Assert-Hint '_lblStatus' 'Ctrl\+F'
                        if ([int]$width -ge 480 -and (Get-PaneField '_lblStatus').Text -notmatch 'Shift\+F3') {
                            throw "Ready hint did not expand at $size"
                        }
                        if ([int]$height -le 360 -and (Get-PaneField '_lblEmptyResults').AccessibleName -notmatch 'Enter') {
                            throw "Missing accessible search hint at $size"
                        }
                        Assert-InView ($type.GetField('_btnClrHl',$flags).GetValue($pane)) 'Clear highlights'
                    } else {
                        Assert-Reachable '_lvBatchPreview' 3
                        Assert-Hint '_lblBatchEmpty' 'Preview|\u9884\u6f14'
                        Assert-Reachable '_txtBatchRules' 2
                        Assert-Reachable '_btnRunBatch'
                    }
                    $list.BeginUpdate()
                    try {
                        foreach ($row in 1..60) {
                            [void]$list.Items.Add([Windows.Forms.ListViewItem]::new([string[]]@('Body',"$row",'sample')))
                        }
                    } finally { $list.EndUpdate() }
                    Assert-ListFits $list $lists[$index]
                    $list.Items.Clear()
                } elseif ($index -eq 2) {
                    Assert-Reachable '_txtExtractPreview' 3
                    Assert-Reachable '_txtComment'
                    Assert-Reachable '_btnAnnoHl'
                    $caption = (Get-PaneField '_btnAnnoHl').AccessibleName
                    $full = if ($zh) { '^\u6c38\u4e45\u9ad8\u4eae$' } else { '^Permanent highlight$' }
                    if ($caption -notmatch $full) { throw "Unexpected permanent highlight caption '$caption' at $size" }
                    Assert-Reachable '_btnAnnoComment'
                    Assert-Reachable '_chkWithLoc'
                    foreach ($button in $exports) {
                        Assert-ButtonText $button
                        $format = $button.AccessibleName.Substring($button.AccessibleName.Length - 3)
                        if (!$button.Text.Contains($format) -or (!$zh -and $button.AccessibleName -ne "Export $format")) {
                            throw "Ambiguous $format export at $size, Chinese=$zh"
                        }
                    }
                } else {
                    Assert-Reachable '_lvRegexRef' 4
                    Assert-Reachable '_btnInsertRegexQuery'
                    Assert-Reachable '_btnInsertRegexReplace'
                    Assert-Reachable '_txtRegexFilter'
                }
            }
            $tabs[0].Focus() | Out-Null
            foreach ($key in 'Right','End','Left','Home') {
                $target = @{Right=1;End=3;Left=2;Home=0}[$key]
                $argsForKey = @([Windows.Forms.Message]::new(), [Windows.Forms.Keys]$key)
                $handled = $type.GetMethod('ProcessCmdKey',$flags).Invoke($pane,$argsForKey)
                if (!$handled -or !$tabs[$target].Focused -or !$pages[$target].Visible) { throw "Navigation failed for $key" }
            }
            if (!$search.Visible -or $search.Parent.Parent -ne $split.Panel1 -or $search.Parent.Bottom -gt $split.Panel1.Height) { throw 'Primary actions are not pinned' }
            Assert-InView $search 'Search button'
            foreach ($id in '_btnSearch','_btnHl','_btnClrHl','_btnRepOne','_btnRepAll','_btnToggleOpts','_btnToggleFmt') {
                Assert-ButtonText ($type.GetField($id, $flags).GetValue($pane))
            }
            foreach ($button in $queryButtons) {
                if (!$button.Parent.ClientRectangle.Contains($button.Bounds)) { throw "Clipped query button: $($button.Text)" }
            }
            $query.Text = 'test'
            $pane.FocusSearchInput()
            if (!$query.Focused -or $query.SelectedText -ne 'test' -or $retry.Enabled) { throw 'Expected immediate query focus and select-all' }
            $query.Clear()
            Assert-FocusedQuery
            if ($env:SEARCH_SCREENSHOTS) {
                $bmp = [Drawing.Bitmap]::new($pane.Width,$pane.Height)
                try {
                    $pane.DrawToBitmap($bmp,$pane.ClientRectangle)
                    $bmp.Save((Join-Path $env:SEARCH_SCREENSHOTS "native-$size-$zh.png"),[Drawing.Imaging.ImageFormat]::Png)
                } finally { $bmp.Dispose() }
            }
            Write-LayoutResult "PASS size=$size Chinese=$zh"
        }
    }
    # Shrinking Word should keep an already visible query in view during results navigation.
    # If the user scrolled to other settings instead, preserve that choice.
    $scroll = Get-PaneField '_searchScroll'
    $results = Get-PaneField '_lvResults'
    $replace = Get-PaneField '_txtReplace'
    $query.Text = 'check'
    $replace.Text = 'draft'
    [void]$results.Items.Add('first')
    [void]$results.Items.Add('second')
    (Get-PaneField '_lblEmptyResults').Visible = $false
    foreach ($scenario in 'search','replace','grow','hide-scrollbar','manual') {
        $size = "400x350 after $scenario"
        $grow = $scenario -in 'grow','hide-scrollbar'
        $w,$h = if ($grow) { 240,300 } else { 400,480 }
        if (![PaneScrollStyle]::Resize($hostForm.Handle, $w*$scale, $h*$scale)) { throw "Cannot prepare $size" }
        $pane.FocusSearchInput()
        if ($scenario -eq 'replace') {
            # Return by normal focus, without a second Ctrl+F to reveal the query.
            $argsForKey = @([Windows.Forms.Message]::new(), [Windows.Forms.Keys]'Control,H')
            if (!$type.GetMethod('ProcessCmdKey',$flags).Invoke($pane,$argsForKey) -or !$replace.Focused -or
                !$query.Focus()) { throw 'Cannot return to query from Ctrl+H' }
            Assert-InView $query 'Query after Ctrl+H'
        }
        $query.Select(1,2)
        if ($scenario -eq 'manual') {
            $scroll.AutoScrollPosition = [Drawing.Point]::new(0, $scroll.DisplayRectangle.Height)
            $manualY = $scroll.AutoScrollPosition.Y
        }
        if (!$results.Focus()) { throw 'Cannot focus results before resizing' }
        $results.Items[1].Focused = $true
        $results.Items[1].Selected = $true
        if ($scenario -eq 'replace') {
            [Windows.Forms.Application]::DoEvents()
            $size = '400x480 on return from Ctrl+H before resize'
            Assert-FocusedQuery
            if (!$results.Focused -or $query.SelectedText -ne 'he') { throw 'Revealing query tools changed focus or selection' }
            $size = "400x350 after $scenario"
        }
        if ($scenario -eq 'manual' -and $scroll.AutoScrollPosition.Y -ne $manualY) {
            throw 'Result focus overrode a deliberate scroll away from the query'
        }
        if ($grow) {
            # WinForms can clamp the offset before ClientSizeChanged, even with the bar still visible.
            $before = $scroll.AutoScrollPosition.Y
            $height = if ($scenario -eq 'grow') { 850 } else { 1600 }
            if (![PaneScrollStyle]::Resize($hostForm.Handle, 480*$scale, $height*$scale) -or
                $scroll.AutoScrollPosition.Y -le $before -or $scroll.VerticalScroll.Visible -ne ($scenario -eq 'grow')) {
                throw "Expected automatic scroll adjustment at 480x$height from $before to $($scroll.AutoScrollPosition.Y)"
            }
        }
        if (![PaneScrollStyle]::Resize($hostForm.Handle, 400*$scale, 350*$scale)) { throw 'Cannot shrink test window' }
        [Windows.Forms.Application]::DoEvents()
        if (!$results.Focused -or $results.FocusedItem.Index -ne 1 -or !$results.Items[1].Selected -or
            $query.Text -ne 'check' -or $query.SelectedText -ne 'he' -or $replace.Text -ne 'draft') {
            throw "Resize lost focus, selection or draft at $size"
        }
        if ($scenario -ne 'manual') { Assert-FocusedQuery }
        elseif ($scroll.AutoScrollPosition.Y -ne $manualY -or
            $query.PointToScreen([Drawing.Point]::Empty).Y -ge $scroll.PointToScreen([Drawing.Point]::Empty).Y) {
            throw 'Resize overrode a deliberate scroll away from the query'
        }
    }
    $results.Items.Clear()
    (Get-PaneField '_lblEmptyResults').Visible = $true
    $query.Clear()
    $replace.Clear()
    Write-LayoutResult 'PASS query tools and manual scroll on result focus before resize'
    Write-LayoutResult 'PASS query visibility after Ctrl+H and window resize, selection, drafts and manual scroll'
    # Keep all groups open while resizing. Narrow mode must retain values, focus and tab order.
    foreach ($id in '_btnToggleMacros','_btnToggleOpts','_btnToggleFmt') { (Get-PaneField $id).PerformClick() }
    $underline = Get-PaneField '_cboFmtUnderline'
    $underline.SelectedIndex = 2
    $style = Get-PaneField '_txtFmtStyle'
    $style.Text = 'Draft style'
    foreach ($size in '240x360','480x720','320x320','300x300','320x300','400x300') {
        $width,$height = $size.Split('x')
        [void]$style.Focus()
        if (![PaneScrollStyle]::Resize($hostForm.Handle, ([int]$width*$scale), ([int]$height*$scale)) -or !$style.Focused) {
            throw "Resizing to $size lost focus"
        }
        foreach ($zh in $true,$false) {
            $type.GetField('_isZh',$flags).SetValue($pane,$zh)
            [void]$type.GetMethod('ApplyLanguage',$flags).Invoke($pane,@($false))
            if ($style.Text -ne 'Draft style' -or $underline.SelectedIndex -ne 2) { throw "Lost filters at $size" }
            Assert-ExpandedFilters
            foreach ($key in 'Control,F','Control,H') {
                $field = if ($key -eq 'Control,F') { $query } else { Get-PaneField '_txtReplace' }
                [void]$field.Focus()
                $scroll.AutoScrollPosition = [Drawing.Point]::new(0, $scroll.DisplayRectangle.Height)
                $argsForKey = @([Windows.Forms.Message]::new(), [Windows.Forms.Keys]$key)
                if (!$type.GetMethod('ProcessCmdKey',$flags).Invoke($pane,$argsForKey) -or !$field.Focused) {
                    throw "Focus shortcut failed for $key"
                }
                Assert-InView $field $key
                if ($key -eq 'Control,F') { Assert-FocusedQuery }
            }
        }
        Write-LayoutResult "PASS expanded macros, options, formats and focus at $size in both languages"
    }
    # A system-aware Office child can keep the same DPI while the physical space allocated
    # to it changes. Model the client area of a fixed 480 x 720 pixel slot at each target
    # scale, with the pane's configured scale for its own coordinates. Never change OS DPI.
    $queryHandle = $query.Handle
    $listHandle = $results.Handle
    $startDpi = [PaneScrollStyle]::Dpi($pane.Handle)
    foreach ($zh in $true,$false) {
        $type.GetField('_isZh',$flags).SetValue($pane,$zh)
        [void]$type.GetMethod('ApplyLanguage',$flags).Invoke($pane,@($false))
        $query.Text = 'round trip'
        $pane.FocusSearchInput()
        [void]$results.Items.Add('first')
        [void]$results.Items.Add('second')
        (Get-PaneField '_lblEmptyResults').Visible = $false
        if (!$results.Focus()) { throw 'Cannot focus the result list before simulated display changes' }
        $results.Items[1].Focused = $true
        $results.Items[1].Selected = $true
        $index = 1
        foreach ($target in 100,125,150,175,200,175,150,125,100) {
            $width = [int](480 * $scale * 100 / $target)
            $height = [int](720 * $scale * 100 / $target)
            $size = "$width x $height px, simulated viewport $target%"
            if (![PaneScrollStyle]::Resize($hostForm.Handle,$width,$height)) { throw "Resize failed at $size" }
            [Windows.Forms.Application]::DoEvents()
            if ($pane.ClientSize.Width -ne $width -or $pane.ClientSize.Height -ne $height -or
                [PaneScrollStyle]::Dpi($pane.Handle) -ne $startDpi -or
                $query.Handle -ne $queryHandle -or $results.Handle -ne $listHandle -or
                !$results.Focused -or $results.SelectedIndices.Count -ne 1 -or
                $results.SelectedIndices[0] -ne $index -or $results.FocusedItem.Index -ne $index -or
                $query.Text -ne 'round trip' -or $style.Text -ne 'Draft style' -or $underline.SelectedIndex -ne 2) {
                throw "Lost bounds, pane state, filters, selection or focus at $size, Chinese=$zh"
            }
            Assert-FocusedQuery
            Assert-InView $results 'Results in simulated viewport'
            Assert-ListFits $results 'Search list in simulated viewport'
            if ($scroll.HorizontalScroll.Visible) { throw "Unexpected horizontal scroll at $size" }
            $index = 1 - $index
            [IsolatedInput]::Arrow($results.Handle,($index -eq 1))
            if ($results.SelectedIndices[0] -ne $index -or $results.FocusedItem.Index -ne $index) {
                throw "First arrow failed at $size, Chinese=$zh"
            }
        }
        $results.Items.Clear()
        (Get-PaneField '_lblEmptyResults').Visible = $true
        $query.Clear()
        Write-LayoutResult "PASS same pane through 9 simulated viewport steps 100-200-100%, first arrows, filters and focus, Chinese=$zh, window DPI=$startDpi"
    }
    $tabs[1].PerformClick()
    $profile = $type.GetField('_txtProfileName', $flags).GetValue($pane)
    $profile.Text = 'Draft'
    $rules.Text = 'input => output'
    $type.GetField('_btnLang', $flags).GetValue($pane).PerformClick()
    if ($profile.Text -ne 'Draft' -or $rules.Text -ne 'input => output') {
        throw 'Language switch reset the batch draft'
    }
    # An empty search or preview is distinct from the initial instructions.
    $type.GetField('_resultOptions',$flags).SetValue($pane,'{}')
    $type.GetField('_batchSummaryIsDefault',$flags).SetValue($pane,$false)
    $restoreMessage = [EnhancedSearchAddIn.WordSearchAdapter].GetField('RestorePending', [Reflection.BindingFlags]'Static,NonPublic').GetRawConstantValue()
    $type.GetMethod('SetStatus',$flags).Invoke($pane,@($restoreMessage,$true))
    foreach ($width in 240,640) {
        $size = "$width x 300"
        if (![PaneScrollStyle]::Resize($hostForm.Handle, ($width*$scale), (300*$scale))) { throw "Cannot test restore hint at $size" }
        foreach ($zh in $true,$false) {
            $type.GetField('_isZh',$flags).SetValue($pane,$zh)
            [void]$type.GetMethod('ApplyLanguage',$flags).Invoke($pane,@($false))
            [Windows.Forms.Application]::DoEvents()
            $pattern = if ($zh) { '\u91cd\u8bd5\u6e05\u9664' } else { 'Retry Clear' }
            Assert-Hint '_lblStatus' $pattern
        }
    }
    Write-LayoutResult 'PASS retry clear action and full accessible status in both languages'
    $normalStatusHeight = (Get-PaneField '_lblStatus').Parent.Height
    foreach ($annotation in $true,$false) {
        $type.GetMethod('SetEditStatus',$flags).Invoke($pane,@(1234,567,$annotation))
        foreach ($width in 240,640,240) {
            $size = "$width x 300"
            if (![PaneScrollStyle]::Resize($hostForm.Handle, ($width*$scale), (300*$scale))) { throw "Cannot test counts at $size" }
            [Windows.Forms.Application]::DoEvents()
            Assert-Hint '_lblStatus' '1234.*567'
            foreach ($zh in $true,$false) {
                $type.GetField('_isZh',$flags).SetValue($pane,$zh)
                [void]$type.GetMethod('ApplyLanguage',$flags).Invoke($pane,@($false))
                [Windows.Forms.Application]::DoEvents()
                $pattern = if ($zh) { '1234.*\u8df3\u8fc7.*567' } else { '1234.*(567 skipped|skipped 567)' }
                Assert-InView (Get-PaneField '_lblStatus') 'Edit status'
                Assert-Hint '_lblStatus' $pattern
                Assert-ButtonText (Get-PaneField '_btnOpenLog')
                $full = if ($zh) {
                    $verb = if ($annotation) { '\u6807\u6ce8' } else { '\u66ff\u6362' }
                    "^\u5df2$verb 1234 .*\u8df3\u8fc7 567 \u5904$"
                } elseif ($annotation) { '^Annotated 1234, skipped 567$' } else { '^Replaced 1234, skipped 567$' }
                if ((Get-PaneField '_lblStatus').AccessibleName -notmatch $full) { throw "Incomplete edit status at $size" }
            }
        }
    }
    Write-LayoutResult 'PASS annotation and replace counts and full accessible status in both languages'
    $type.GetMethod('SetStatus',$flags).Invoke($pane,@('Test error',$true))
    $status = Get-PaneField '_lblStatus'
    if ($status.AccessibleName -or (Get-PaneField '_toolTip').GetToolTip($status)) { throw 'Stale edit description' }
    if ($status.Parent.Height -ne $normalStatusHeight) { throw 'Status bar did not return to normal height' }
    foreach ($size in '240x300','640x720') {
        $width,$height = $size.Split('x')
        if (![PaneScrollStyle]::Resize($hostForm.Handle, ([int]$width*$scale), ([int]$height*$scale))) {
            throw "Could not resize to $size for empty results"
        }
        foreach ($zh in $true,$false) {
            $type.GetField('_isZh',$flags).SetValue($pane,$zh)
            [void]$type.GetMethod('ApplyLanguage',$flags).Invoke($pane,@($false))
            foreach ($index in 0,1) {
                $tabs[$index].PerformClick()
                [Windows.Forms.Application]::DoEvents()
                $field = if ($index -eq 0) { '_lblEmptyResults' } else { '_lblBatchEmpty' }
                $pattern = if ($zh) { '\u672a(\u627e\u5230|\u547d\u4e2d)' } else { 'No matches found' }
                Assert-Hint $field $pattern
                if ((Get-PaneField '_lblStatus').Text -ne 'Test error') { throw 'Layout replaced the status' }
            }
        }
    }
    Write-LayoutResult 'PASS empty results and error status after resize and language change'
    $tabs[0].PerformClick()
    $results = Get-PaneField '_lvResults'
    [void]$results.Items.Add('one')
    [void]$results.Items.Add('two')
    if (!$results.Focus()) { throw 'Could not focus the test results' }
    $results.Items[0].Selected = $true
    $results.Items[0].Focused = $false
    if ($results.FocusedItem -or $results.SelectedIndices[0] -ne 0) { throw 'Invalid list focus fixture' }
    foreach ($step in @(@($true,1),@($true,1),@($false,0),@($false,0))) {
        $prior = $results.SelectedIndices[0]
        if ($prior -ne $step[1]) { $results.Items[$prior].Focused = $false }
        $modifiers = [Windows.Forms.Control]::ModifierKeys
        [IsolatedInput]::Arrow($results.Handle,$step[0])
        if ($results.SelectedIndices.Count -ne 1 -or $results.SelectedIndices[0] -ne $step[1] -or
            $results.FocusedItem.Index -ne $step[1]) {
            throw "Arrow down=$($step[0]) modifiers=$modifiers from $prior expected row $($step[1]), selected $($results.SelectedIndices[0]), focused $($results.FocusedItem.Index)"
        }
    }
    foreach ($step in @(@('Shift, F3',1),@('F3',0))) {
        $argsForKey = @([Windows.Forms.Message]::new(), [Windows.Forms.Keys]$step[0])
        if (!$type.GetMethod('ProcessCmdKey',$flags).Invoke($pane,$argsForKey) -or
            $results.SelectedIndices[0] -ne $step[1] -or $results.FocusedItem.Index -ne $step[1]) {
            throw "Cycle failed for $($step[0])"
        }
    }
    $results.Items.Clear()
    Write-LayoutResult 'PASS one arrow from a selected row without a focused item, no wrap at list edges'
    # The ActiveX container can still be unavailable on the first timer tick.
    [void]$tabs[0].Focus()
    $query.Text = 'late host'
    $query.Visible = $false
    $pane.FocusSearchInput()
    Start-Sleep -Milliseconds ($retry.Interval + 50)
    [Windows.Forms.Application]::DoEvents()
    if (!$retry.Enabled) { throw 'Stopped waiting for the editor before its host was ready' }
    $query.Visible = $true
    Start-Sleep -Milliseconds ($retry.Interval + 50)
    [Windows.Forms.Application]::DoEvents()
    if ($retry.Enabled -or !$query.Focused -or $query.SelectedText -ne 'late host') {
        throw 'A delayed host failed to focus and select the query'
    }
    Write-LayoutResult 'PASS focus after delayed editor readiness'
    $app = [FocusTestApp]::new()
    $adapter = [EnhancedSearchAddIn.WordSearchAdapter]::new($app)
    $adapterField = $type.GetField('_adapter',$flags)
    # Do not attach storage or load the user's preferences.
    $adapterField.SetValue($pane,$adapter)
    try {
        foreach ($change in 'document','caret','story','expiry','unchanged') {
            [void]$tabs[0].Focus()
            $query.Visible = $false
            $pane.FocusSearchInput()
            if (!$retry.Enabled) { throw "No pending request for $change" }
            if ($change -eq 'document') { $app.ActiveDocument = [FocusTestApp+Document]::new() }
            if ($change -eq 'caret') { $app.Start++ }
            if ($change -eq 'story') { $app.StoryType = 7 }
            if ($change -eq 'expiry') {
                $type.GetField('_focusDeadline',$flags).SetValue($pane,[Diagnostics.Stopwatch]::GetTimestamp())
            }
            $query.Visible = $true
            Start-Sleep -Milliseconds ($retry.Interval + 50)
            [Windows.Forms.Application]::DoEvents()
            if ($retry.Enabled) { throw "Pending request did not stop after $change" }
            if ($change -eq 'unchanged') {
                if (!$query.Focused -or $query.SelectedText -ne 'term') { throw 'Lost the original selection' }
            } elseif (!$tabs[0].Focused) { throw "Stale focus request after $change" }
        }
    } finally {
        $adapterField.SetValue($pane,$null)
        $adapter.Dispose()
    }
    Write-LayoutResult 'PASS delayed focus respects document, selection and timeout'
    # Keep the editor unavailable for the initial attempt, then move focus before the retry.
    [void]$tabs[0].Focus()
    $query.Visible = $false
    $pane.FocusSearchInput()
    if (!$retry.Enabled) { throw 'Expected a pending focus retry' }
    $query.Visible = $true
    [void]$tabs[1].Focus()
    Start-Sleep -Milliseconds ($retry.Interval * 2)
    [Windows.Forms.Application]::DoEvents()
    if ($retry.Enabled -or !$tabs[1].Focused) { throw 'The pending retry moved focus from another control' }
    $query.Visible = $false
    $pane.FocusSearchInput()
    $pane.SwitchToTab(1)
    if ($retry.Enabled) { throw 'Tab switch must cancel the pending focus retry' }
    $pane.FocusSearchInput()
    $pane.Hide()
    if ($retry.Enabled) { throw 'Hiding the pane must cancel the pending focus retry' }
    $pane.Show()
    $pane.FocusSearchInput()
    $pane.Dispose()
    if ($retry.Enabled) { throw 'Disposing the pane must stop the pending focus retry' }
    Write-LayoutResult 'PASS deferred query focus cancellation on tab change, hide and disposal'

    # Word can load and request focus before assigning either dimension of its pane.
    $pane = [EnhancedSearchAddIn.SearchPaneControl]::new()
    $pane.Dock = 'None'
    $pane.Size = [Drawing.Size]::Empty
    $hostForm.Controls.Add($pane)
    $pages = Get-PaneField '_pages'
    $query = Get-PaneField '_txtQuery'
    $retry = Get-PaneField '_focusTimer'
    $query.Text = 'term'
    $pane.FocusSearchInput()
    foreach ($bounds in [Drawing.Size]::Empty,[Drawing.Size]::new(474,0),[Drawing.Size]::new(0,782)) {
        $pane.Size = $bounds
        [Windows.Forms.Application]::DoEvents()
        if (!$pane.IsHandleCreated -or !$retry.Enabled -or $query.IsHandleCreated -or
            @($pages | Where-Object IsHandleCreated).Count) {
            throw "Expected a pending search without child page handles at $bounds"
        }
    }
    $pane.Dock = 'Fill'
    Start-Sleep -Milliseconds ($retry.Interval + 50)
    [Windows.Forms.Application]::DoEvents()
    if (!$pages[0].Visible -or !$query.Focused -or $query.SelectedText -cne 'term' -or $retry.Enabled) {
        throw 'The first usable size did not restore search focus and the selected query'
    }

    # A previously shown editor can still accept focus when its host is empty.
    $tab = (Get-PaneField '_navBtns')[0]
    if (!$tab.Focus()) { throw 'Could not place focus on the search tab' }
    $pane.Dock = 'None'
    $pane.Size = [Drawing.Size]::Empty
    $pane.FocusSearchInput()
    [Windows.Forms.Application]::DoEvents()
    if (!$tab.Focused -or !$retry.Enabled) { throw 'Empty pane moved focus into an invisible editor' }
    $pane.SwitchToTab(1)
    $pane.SwitchToTab(3)
    $pane.Dock = 'Fill'
    [Windows.Forms.Application]::DoEvents()
    if ($retry.Enabled -or $query.Focused -or !$pages[3].Visible -or $pages[1].IsHandleCreated -or
        @($pages | Where-Object Visible).Count -ne 1) {
        throw 'Resizing did not honor the last ribbon request or cancel pending search focus'
    }
    $pane.Dispose()
    Write-LayoutResult 'PASS empty pane waits for both dimensions, honors the last tab and defers search focus'

    $pane = [EnhancedSearchAddIn.SearchPaneControl]::new()
    $pane.SwitchToTab(1)
    $hostForm.Controls.Add($pane)
    [Windows.Forms.Application]::DoEvents()
    $pages = Get-PaneField '_pages'
    if (!$pages[1].Visible -or ($pages | Where-Object Visible).Count -ne 1) {
        throw 'Loading the pane overrode a ribbon request for the batch page'
    }
    Write-LayoutResult 'PASS search by default and batch when requested before load'
    if ($TestDesktop) {
        # The isolated driver redirects logs and storage, and supplies an in-memory document.
        Add-Type -LiteralPath (Join-Path $PSScriptRoot 'adapter-range-smoke.cs') -ReferencedAssemblies (Join-Path $BinDir 'EnhancedSearchAddIn.dll')
        $test = [AdapterRangeSmoke+Application]::new()
        $test.ActiveDocument = [AdapterRangeSmoke+Document]::new()
        $test.ActiveDocument.FullName = 'key-test.docx'
        $test.Open = @($test.ActiveDocument)
        $adapter = [EnhancedSearchAddIn.WordSearchAdapter]::new($test)
        $adapterField = $type.GetField('_adapter',$flags)
        $adapterField.SetValue($pane,$adapter)
        try {
            $pane.SwitchToTab(0)
            $results = Get-PaneField '_lvResults'
            $query = Get-PaneField '_txtQuery'
            $replace = Get-PaneField '_txtReplace'
            # Model Enter/Esc forwarded before the IME finishes. Only this private
            # desktop uses WM_IME_CHAR. The user's active input method is unchanged.
            $doc = $test.ActiveDocument
            $term = [string][char]0x7532 + [char]0x65b9
            $newTerm = [string][char]0x4e19 + [char]0x65b9
            $prefix = [char]::ConvertFromUtf32(0x1f600)
            $original = "$prefix$term+$term.`r"
            $highlight = $type.GetMethod('HighlightAllMatches', $flags)
            foreach ($preprocess in $true, $false) {
                $doc.Text = $original
                $doc.Selected = -1
                $doc.Color = 4
                $doc.SecondColor = 3
                $query.Clear()
                $replace.Clear()
                if (!$query.Focus()) { throw 'Cannot focus the query for composition.' }
                [IsolatedInput]::Composition($query,$true)
                [IsolatedInput]::CommitText($query,$term)
                [IsolatedInput]::EditorKey($query,'Enter',$false,$false,$preprocess)
                [IsolatedInput]::Composition($query,$false)
                # A busy host can dispatch several keydowns before any queued WM_CHAR.
                [IsolatedInput]::EditorKey($query,'Enter',$true,$false,$preprocess)
                [IsolatedInput]::EditorKey($query,'Enter',$true,$true,$preprocess)
                [Windows.Forms.Application]::DoEvents()
                if ($query.Text -cne $term -or $doc.Selected -ne -1) { throw 'IME Enter or its repeat started a search.' }
                [IsolatedInput]::EditorKey($query,'Enter',$false,$true,$preprocess)
                [Windows.Forms.Application]::DoEvents()
                if ($query.Text -cne $term -or $doc.Selected -ne 2 -or $results.Items.Count -ne 2) {
                    throw 'Fresh Enter after composition did not select the first hit.'
                }
                $doc.Selected = -1
                [IsolatedInput]::EditorKey($query,'Control,Enter',$false,$true,$preprocess)
                [Windows.Forms.Application]::DoEvents()
                if ($query.Text -cne $term -or $doc.Selected -ne 2) { throw 'Ctrl+Enter must still search.' }
                $query.Select($term.Length,0)
                [IsolatedInput]::EditorKey($query,'Enter',$false,$true,$preprocess)
                [IsolatedInput]::EditorKey($query,'Shift,Enter',$false,$true,$preprocess)
                [Windows.Forms.Application]::DoEvents()
                if ($query.Text -cne "$term`r`n" -or !$query.CanUndo) { throw 'Shift+Enter must insert an undoable line break.' }
                $query.Undo()
                if ($query.Text -cne $term) { throw 'Undo should remove only the line break.' }
                if (!$replace.Focus()) { throw 'Cannot focus the replacement editor.' }
                $highlight.Invoke($pane,@())
                if ($doc.Color -ne 7 -or $doc.SecondColor -ne 7) { throw 'Expected two temporary highlights.' }
                # A form can route a dialog key to a button before the editor sees KeyDown.
                $defaultButton = Get-PaneField '_btnRepOne'
                $hostForm.CancelButton = $defaultButton
                [IsolatedInput]::Composition($replace,$true)
                [IsolatedInput]::EditorKey($replace,'Escape',$false,$false,$preprocess)
                [IsolatedInput]::Composition($replace,$false)
                [IsolatedInput]::EditorKey($replace,'Escape',$true,$true,$preprocess)
                [Windows.Forms.Application]::DoEvents()
                $hostForm.CancelButton = $null
                $defaultButton.DialogResult = 'None'
                if ($doc.Text -cne $original -or $doc.Color -ne 7 -or $doc.SecondColor -ne 7) {
                    throw 'Candidate Esc or its repeat edited the document or cleared highlights.'
                }
                [IsolatedInput]::EditorKey($replace,'Escape',$false,$true,$preprocess)
                [Windows.Forms.Application]::DoEvents()
                if ($replace.Text -or $doc.Color -ne 4 -or $doc.SecondColor -ne 3) { throw 'Fresh Esc did not restore the original colors.' }
                $hostForm.AcceptButton = $defaultButton
                [IsolatedInput]::Composition($replace,$true)
                [IsolatedInput]::EditorKey($replace,'Enter',$false,$false,$preprocess)
                if ($doc.Text -cne $original) { throw 'IME Enter deleted a hit while the replacement was empty.' }
                [IsolatedInput]::CommitText($replace,$newTerm)
                [IsolatedInput]::Composition($replace,$false)
                [Windows.Forms.Application]::DoEvents()
                [IsolatedInput]::EditorKey($replace,'Enter',$true,$true,$preprocess)
                [Windows.Forms.Application]::DoEvents()
                if ($replace.Text -cne $newTerm -or $doc.Text -cne $original -or $doc.Selected -ne 2) {
                    throw 'IME text or the selected match changed unexpectedly.'
                }
                [IsolatedInput]::Composition($replace,$true)
                [IsolatedInput]::EditorKey($replace,'Enter',$false,$true,$preprocess)
                [Windows.Forms.Application]::DoEvents()
                $hostForm.AcceptButton = $null
                if ($replace.Text -cne $newTerm -or $doc.Text -cne $original) { throw 'Enter edited a hit during composition.' }
                # Focus loss can end a composition without delivering its end notification.
                if (!$query.Focus() -or !$replace.Focus()) { throw 'Could not switch editors.' }
                [IsolatedInput]::EditorKey($replace,'Enter',$false,$true,$preprocess)
                [Windows.Forms.Application]::DoEvents()
                if ($doc.Text -cne "$prefix$newTerm+$term.`r" -or $doc.Selected -ne 5 -or $results.Items.Count -ne 1) {
                    throw 'Fresh Enter after leaving the editor did not replace exactly one hit.'
                }
            }
            Write-LayoutResult 'PASS IME message simulation, Enter and Esc, repeats, delayed text, focus loss and fresh input'

            # Key repeat follows focus even if the original press went to the IME.
            $doc.Text = $original
            $doc.Color = 4
            $doc.SecondColor = 3
            $pane.RunSearch()
            $highlight.Invoke($pane,@())
            if (!$replace.Focus()) { throw 'Cannot focus the IME fixture.' }
            [IsolatedInput]::Composition($replace,$true)
            [IsolatedInput]::EditorKey($replace,'Escape',$false,$false,$true)
            [IsolatedInput]::Composition($replace,$false)
            $clear = Get-PaneField '_btnClrHl'
            if (!$clear.Focus()) { throw 'Cannot focus Clear Highlights.' }
            [void][IsolatedInput]::Escape($clear,$false,$true)
            if ($doc.Color -ne 7 -or $doc.SecondColor -ne 7) { throw 'An Esc repeat cleared highlights after focus moved.' }
            [IsolatedInput]::Enter($clear,$true,$true,$true)
            if ($doc.Color -ne 7 -or $doc.SecondColor -ne 7) { throw 'An Enter repeat cleared highlights after focus moved.' }
            [void][IsolatedInput]::Escape($clear,$false)
            if ($doc.Color -ne 4 -or $doc.SecondColor -ne 3) { throw 'Fresh Esc on a button did not restore both colors.' }
            $paint = Get-PaneField '_btnHl'
            if (!$paint.Focus()) { throw 'Cannot focus Highlight All.' }
            [IsolatedInput]::Enter($paint,$true,$true,$true)
            if ($doc.Color -ne 4 -or $doc.SecondColor -ne 3) { throw 'A repeated Enter painted the document.' }
            [IsolatedInput]::Enter($paint,$false,$true,$true)
            if ($doc.Color -ne 7 -or $doc.SecondColor -ne 7) { throw 'Fresh Enter did not highlight both hits.' }
            $pane.ClearHighlights()
            foreach ($target in (Get-PaneField '_btnSearch'), $results) {
                if (!$target.Focus()) { throw 'Cannot focus search or results.' }
                $doc.Selected = 5
                $pre = $target -ne $results
                [IsolatedInput]::Enter($target,$true,$true,$pre)
                if ($doc.Selected -ne 5) { throw 'Repeated Enter moved the selection after a focus change.' }
                [IsolatedInput]::Enter($target,$false,$true,$pre)
                if ($doc.Selected -ne 2) { throw 'Fresh Enter did not navigate to the first hit.' }
            }
            Write-LayoutResult 'PASS Enter and Esc repeats after moving to search buttons and results'

            $query.Text = 'abc'
            # An Office pane may deliver Enter directly, bypassing the form's default button.
            foreach ($case in @(@('_txtReplace',$true), @('_txtReplace',$false), @('_btnRepOne',$true), @('_btnRepOne',$false))) {
                $id,$preprocess = $case
                $target = Get-PaneField $id
                foreach ($text in 'XYZ','abcd','') {
                    $test.ActiveDocument.Text = "abc+abc.`r"
                    $replace.Text = $text
                    $pane.RunSearch()
                    if ($results.Items.Count -ne 2 -or !$target.Focus()) {
                        throw "Invalid Enter fixture at $id (preprocess=$preprocess). Results=$($results.Items.Count) status=$((Get-PaneField '_lblStatus').Text)"
                    }
                    [IsolatedInput]::Enter($target, $false, $false, $preprocess)
                    if ($test.ActiveDocument.Text -cne "$text+abc.`r" -or $results.Items.Count -ne 1) {
                        throw "First Enter failed at $id (preprocess=$preprocess). Text=$($test.ActiveDocument.Text) status=$((Get-PaneField '_lblStatus').Text)"
                    }
                    for ($i = 0; $i -lt 6; ++$i) {
                        [IsolatedInput]::Enter($target, $true, ($i -eq 5), $preprocess)
                    }
                    if ($test.ActiveDocument.Text -cne "$text+abc.`r" -or $results.Items.Count -ne 1 -or
                        $test.ActiveDocument.Selected -ne ($text.Length + 1) -or !$target.Focused) {
                        throw "Held Enter changed another match at $id (preprocess=$preprocess). Text=$($test.ActiveDocument.Text)"
                    }
                    [IsolatedInput]::Enter($target, $false, $true, $preprocess)
                    if ($test.ActiveDocument.Text -cne "$text+$text.`r" -or $results.Items.Count) {
                        throw "Fresh Enter did not replace the next match at $id (preprocess=$preprocess)"
                    }
                }
            }
        } finally {
            $adapterField.SetValue($pane,$null)
            $adapter.Dispose()
        }
        Write-LayoutResult 'PASS one replace or delete per Enter press in the replace field and Replace & Next button'
    }
} finally { $hostForm.Dispose() }
