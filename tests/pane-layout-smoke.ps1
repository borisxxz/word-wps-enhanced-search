param([string]$BinDir = (Join-Path (Split-Path -Parent $PSScriptRoot) 'dist\win-com'))
# No COM host, real document, account, installation or persisted settings required.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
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
    foreach ($width in 320,480,640) {
        $hostForm.ClientSize = [Drawing.Size]::new($width,720)
        foreach ($zh in $true,$false) {
            $type.GetField('_isZh',$flags).SetValue($pane,$zh)
            [void]$type.GetMethod('ApplyLanguage',$flags).Invoke($pane,@($false))
            foreach ($index in 0,1,2,3,0) {
                $tabs[$index].PerformClick()
                [Windows.Forms.Application]::DoEvents()
                if (!$pages[$index].Visible -or ($pages | Where-Object Visible).Count -gt 1) { throw 'Page selection failed' }
                if ($tabs[$index].AccessibleName -ne $tabs[$index].Text) { throw 'Incorrect localized accessible name' }
            }
            $tabs[0].Focus() | Out-Null
            foreach ($key in 'Right','End','Left','Home') {
                $target = @{Right=1;End=3;Left=2;Home=0}[$key]
                $argsForKey = @([Windows.Forms.Message]::new(), [Windows.Forms.Keys]$key)
                $handled = $type.GetMethod('ProcessCmdKey',$flags).Invoke($pane,$argsForKey)
                if (!$handled -or !$tabs[$target].Focused -or !$pages[$target].Visible) { throw "Navigation failed for $key" }
            }
            if (!$search.Visible -or $search.Parent.Parent -ne $split.Panel1 -or $search.Parent.Bottom -gt $split.Panel1.Height) { throw 'Primary actions are not pinned' }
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
} finally { $hostForm.Dispose() }
