#Requires -Version 5.1
#Requires -PSEdition Desktop
# Read-only, run in a fresh Windows PowerShell process. No Office activation or registration.
[CmdletBinding()]
param([switch]$RequirePair, [switch]$RequireMixedDpi)
$ErrorActionPreference = 'Stop'
Add-Type -LiteralPath (Join-Path $PSScriptRoot 'display-probe.cs') -ReferencedAssemblies System.Drawing,System.Windows.Forms
$probe = [DisplayProbe]::new()
try {
    $screens = $probe.Read()
    foreach ($screen in $screens) { Write-Host "Display $screen" }
    $pair = [DisplayProbe]::FindPair($screens, $RequireMixedDpi.IsPresent)
    if (!$pair) {
        if ($RequireMixedDpi) { throw 'Need two usable extended displays with different effective DPI. No host started.' }
        if ($RequirePair) { throw 'Need two extended displays with work areas of at least 1000 x 680. No host started.' }
        Write-Host 'UNAVAILABLE cross-screen pair'
    } else {
        $kind = if ($pair[0].Dpi -eq $pair[1].Dpi) { 'same' } else { 'mixed' }
        Write-Host "Display pair $($pair[0].Name) $($pair[0].Dpi) -> $($pair[1].Name) $($pair[1].Dpi) ($kind DPI)"
    }
} finally { $probe.Dispose() }

# Fixtures exercise selection and window-awareness rules only. Never substitute them for a real screen.
$bounds = [Drawing.Rectangle]::new(0,0,1920,1080)
$right = [Drawing.Rectangle]::new(1920,0,1920,1080)
$left = [Drawing.Rectangle]::new(-2560,0,2560,1440)
$tiny = [Drawing.Rectangle]::new(0,-600,800,600)
$main = [DisplayProbe+Display]::new('A',$bounds,$bounds,$true,96)
$same = [DisplayProbe+Display]::new('B',$right,$right,$false,96)
$clone = [DisplayProbe+Display]::new('C',$bounds,$bounds,$false,144)
$small = [DisplayProbe+Display]::new('D',$tiny,$tiny,$false,192)
if ([DisplayProbe]::FindPair(@($main,$clone,$small),$false) -or
    [DisplayProbe]::FindPair(@($main,$same,$clone,$small),$true) -or
    [DisplayProbe]::FindPair(@($main,$same),$false)[1] -ne $same) { throw 'Invalid display selection.' }
foreach ($dpi in 120,144,168,192) {
    $other = [DisplayProbe+Display]::new('E',$left,$left,$false,$dpi)
    foreach ($strict in $true,$false) {
        $chosen = [DisplayProbe]::FindPair(@($same,$main,$clone,$small,$other),$strict)
        if ($chosen[0] -ne $main -or $chosen[1] -ne $other) { throw 'Missed a usable mixed pair.' }
    }
    if ([DisplayProbe]::ExpectedDpi(0,144,$dpi) -ne 96 -or [DisplayProbe]::ExpectedDpi(1,144,$dpi) -ne 144 -or
        [DisplayProbe]::ExpectedDpi(2,144,$dpi) -ne $dpi) { throw 'Wrong per-window DPI rule.' }
}
Write-Host 'PASS synthetic display selection and awareness rules only. No Office process started.'
