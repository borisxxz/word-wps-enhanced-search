param([string]$BinDir = (Join-Path (Split-Path -Parent $PSScriptRoot) 'dist\win-com'))
# No COM host, real document, account, installation or persisted settings required.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class PaneScrollStyle {
    [DllImport("user32.dll", EntryPoint="GetWindowLongW")]
    private static extern int GetWindowLong(IntPtr window, int index);
    public static bool Horizontal(IntPtr window) { return (GetWindowLong(window, -16) & 0x00100000) != 0; }
}
'@
function Assert-ListFits([Windows.Forms.ListView]$list, [string]$name) {
    [Windows.Forms.Application]::DoEvents()
    $used = ($list.Columns | Measure-Object -Property Width -Sum).Sum
    if (!$list.Visible -or $used -gt $list.ClientSize.Width -or [PaneScrollStyle]::Horizontal($list.Handle) -or
        $list.ClientSize.Height -lt 2 * $list.Font.Height) {
        throw "$name does not fit at $width px, Chinese=$zh, rows=$($list.Items.Count), columns=$used, client=$($list.ClientSize)"
    }
}
function Assert-InView([Windows.Forms.Control]$control, [string]$name) {
    $area = $control.RectangleToScreen($control.ClientRectangle)
    for ($parent = $control.Parent; $parent; $parent = $parent.Parent) {
        if (!$parent.RectangleToScreen($parent.ClientRectangle).Contains($area)) {
            throw "$name is clipped by $($parent.GetType().Name) at $width px, Chinese=$zh"
        }
    }
}
[void][Reflection.Assembly]::LoadFrom((Join-Path $BinDir 'EnhancedSearchAddIn.dll'))
$pane = [EnhancedSearchAddIn.SearchPaneControl]::new()
$hostForm = [System.Windows.Forms.Form]::new()
try {
    $hostForm.Controls.Add($pane)
    $hostForm.StartPosition = 'Manual'
    $hostForm.Location = [Drawing.Point]::new(-16000,-16000)
    $hostForm.ShowInTaskbar = $false
    $hostForm.Show()
    $flags = [Reflection.BindingFlags]'NonPublic,Instance'
    $type = $pane.GetType()
    $tabs = $type.GetField('_navBtns', $flags).GetValue($pane)
    $pages = $type.GetField('_pages', $flags).GetValue($pane)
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
    # Shrinking after a wide layout can leave a stale Win32 horizontal scrollbar.
    foreach ($width in 480,240,640,320) {
        $hostForm.ClientSize = [Drawing.Size]::new($width,720)
        foreach ($zh in $true,$false) {
            $type.GetField('_isZh',$flags).SetValue($pane,$zh)
            [void]$type.GetMethod('ApplyLanguage',$flags).Invoke($pane,@($false))
            foreach ($index in 0,1,2,3,0) {
                $tabs[$index].PerformClick()
                [Windows.Forms.Application]::DoEvents()
                if (!$pages[$index].Visible -or ($pages | Where-Object Visible).Count -gt 1) { throw 'Page selection failed' }
                if ($tabs[$index].AccessibleName -ne $tabs[$index].Text) { throw 'Incorrect localized accessible name' }
                if ($index -lt 2) {
                    $list = $type.GetField($lists[$index], $flags).GetValue($pane)
                    Assert-ListFits $list $lists[$index]
                    if ($index -eq 1) {
                        if ($rules.ClientSize.Height -lt $rules.Font.Height -or $pages[1].HorizontalScroll.Visible) {
                            throw "Batch editor does not fit at $width px"
                        }
                        $pages[1].ScrollControlIntoView($list)
                        Assert-InView $list 'Batch preview'
                        $pages[1].ScrollControlIntoView($rules)
                        Assert-InView $rules 'Batch rules'
                    }
                    $list.BeginUpdate()
                    try {
                        foreach ($row in 1..60) {
                            [void]$list.Items.Add([Windows.Forms.ListViewItem]::new([string[]]@('Body',"$row",'sample')))
                        }
                    } finally { $list.EndUpdate() }
                    Assert-ListFits $list $lists[$index]
                    $list.Items.Clear()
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
            foreach ($button in $queryButtons) {
                if (!$button.Parent.ClientRectangle.Contains($button.Bounds)) { throw "Clipped query button: $($button.Text)" }
            }
            $query.Text = 'test'
            $pane.FocusSearchInput()
            if (!$query.Focused -or $query.SelectedText -ne 'test' -or $retry.Enabled) { throw 'Expected immediate query focus and select-all' }
            Assert-InView $query 'Focused query'
            $query.Clear()
            if ($env:SEARCH_SCREENSHOTS) {
                $bmp = [Drawing.Bitmap]::new($pane.Width,$pane.Height)
                try {
                    $pane.DrawToBitmap($bmp,$pane.ClientRectangle)
                    $bmp.Save((Join-Path $env:SEARCH_SCREENSHOTS "native-$width-$zh.png"),[Drawing.Imaging.ImageFormat]::Png)
                } finally { $bmp.Dispose() }
            }
            Write-Output "PASS width=$width Chinese=$zh"
        }
    }
    $tabs[1].PerformClick()
    $profile = $type.GetField('_txtProfileName', $flags).GetValue($pane)
    $profile.Text = 'Draft'
    $rules.Text = 'input => output'
    $type.GetField('_btnLang', $flags).GetValue($pane).PerformClick()
    if ($profile.Text -ne 'Draft' -or $rules.Text -ne 'input => output') {
        throw 'Language switch reset the batch draft'
    }
    $tabs[0].PerformClick()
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
    Write-Output 'PASS deferred query focus cancellation on tab change, hide and disposal'
} finally { $hostForm.Dispose() }
