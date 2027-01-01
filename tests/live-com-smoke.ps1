#Requires -PSEdition Desktop
param(
    [ValidateSet("Word", "WPS")][string]$HostApp = "Word",
    [switch]$AdapterOnly
)
$ErrorActionPreference = "Stop"
. (Join-Path $PSScriptRoot 'office-image.ps1')
$pluginRoot = Split-Path -Parent $PSScriptRoot
$bin = Join-Path $pluginRoot 'dist\win-com'
$arch = if ([Environment]::Is64BitProcess) { 'x64' } else { 'x86' }
$dllPath = Join-Path $bin 'EnhancedSearchAddIn.dll'
if (!$AdapterOnly) {
    $key = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey('Software\Classes\CLSID\{A1E45D10-6C2B-4B9E-9A11-5E80D2010001}\InprocServer32')
    if (!$key) { throw 'No matching per-user installation. No Office host started.' }
    try { $codeBase = [string]$key.GetValue('CodeBase') } finally { $key.Dispose() }
    if ($codeBase -notmatch '^file:///[A-Za-z]:/') { throw 'Expected a local installation path.' }
    # Read exactly what the CLR resolves, without treating '#' or '%20' as URL syntax.
    $dllPath = $codeBase.Substring(8).Replace('/','\')
    $installed = [IO.Path]::GetDirectoryName($dllPath)
    if ([IO.Path]::GetFileName($dllPath) -ne 'EnhancedSearchAddIn.dll') { throw 'Unexpected COM library.' }
    foreach ($relative in 'EnhancedSearchAddIn.dll',"native\$arch\enhanced_search_core.dll") {
        if ((Get-FileHash -LiteralPath (Join-Path $installed $relative)).Hash -ne (Get-FileHash -LiteralPath (Join-Path $bin $relative)).Hash) {
            throw "Installed file differs from the acceptance kit: $relative"
        }
    }
    $info = Get-OfficeHostImage -HostApp $HostApp
    if ($info.Architecture -ne $arch) { throw "Use $($info.Architecture) Windows PowerShell to match $HostApp." }
    Write-Host "PASS registered DLL and $arch native core match this build"
}
Initialize-OfficeSmokeWindow
Add-Type -AssemblyName System.Web.Extensions
Add-Type -LiteralPath $dllPath
Add-Type -LiteralPath (Join-Path $PSScriptRoot 'isolated-diagnostics.cs')

$jsSer = New-Object System.Web.Script.Serialization.JavaScriptSerializer
$jsSer.MaxJsonLength = 64 * 1024 * 1024

function Invoke-Rpc($adapter, $method, $obj) {
    if ($method -ne 'doc.endUndoGroup' -and (!$owned -or $app.Visible -or $app.Documents.Count -ne 1 -or
        $app.ActiveDocument.ActiveWindow.Hwnd -ne $doc.ActiveWindow.Hwnd)) { throw 'Lost the isolated document.' }
    $dict = if ($null -eq $obj) {
        New-Object 'System.Collections.Generic.Dictionary[string,object]'
    } else {
        $json = $obj | ConvertTo-Json -Depth 12 -Compress
        $jsSer.Deserialize($json, [System.Collections.Generic.Dictionary[string,object]])
    }
    return $adapter.HandleRpc($method, $dict)
}

function Invoke-Rust($method, $obj) {
    $dict = if ($null -eq $obj) {
        New-Object 'System.Collections.Generic.Dictionary[string,object]'
    } else {
        $json = $obj | ConvertTo-Json -Depth 12 -Compress
        $jsSer.Deserialize($json, [System.Collections.Generic.Dictionary[string,object]])
    }
    return [EnhancedSearchAddIn.RustCoreBridge]::Invoke($method, $dict)
}

$private = (New-Item -ItemType Directory -Path (Join-Path ([IO.Path]::GetTempPath()) ('es_live_' + [guid]::NewGuid().ToString('N')))).FullName
try {
[IsolatedDiagnostics]::Redirect([EnhancedSearchAddIn.WordSearchAdapter].Assembly, $private)
if (!$AdapterOnly) {
# 1. Verify COM ProgID registration, Ribbon XML & Native WinForms Control instantiation
$connectType = [Type]::GetTypeFromProgID("EnhancedSearchAddIn.Connect")
if (-not $connectType) { throw "EnhancedSearchAddIn.Connect ProgID not registered!" }
$connectObj = [Activator]::CreateInstance($connectType)
[xml]$ribbonXml = $connectObj.GetCustomUI("Microsoft.Word.Document")
if (-not $ribbonXml.customUI.ribbon.tabs.tab.label) { throw "Invalid Ribbon XML" }

# 1b. Verify GetRibbonImage returns valid COM IPictureDisp for EVERY Ribbon button!
if (-not ("SmokeEsRibbonCtrl" -as [type])) {
    Add-Type -ReferencedAssemblies $dllPath -TypeDefinition @"
public class SmokeEsRibbonCtrl : EnhancedSearchAddIn.IRibbonControl {
    public string Id { get; private set; }
    public object Context { get { return null; } }
    public string Tag { get { return ""; } }
    public SmokeEsRibbonCtrl(string id) { Id = id; }
}
"@
}
$btnNodes = $ribbonXml.SelectNodes("//*[@getImage='GetRibbonImage']")
if ($btnNodes.Count -lt 4) { throw "Expected >= 4 Ribbon buttons with getImage='GetRibbonImage', got $($btnNodes.Count)" }
foreach ($bn in $btnNodes) {
    $cid = $bn.GetAttribute("id")
    $pic = $connectObj.GetRibbonImage((New-Object SmokeEsRibbonCtrl($cid)))
    if ($null -eq $pic -or -not [System.Runtime.InteropServices.Marshal]::IsComObject($pic)) {
        throw "GetRibbonImage('$cid') did not return a valid COM IPictureDisp!"
    }
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pic)
}
Write-Host "[$HostApp][Plugin 1] Ribbon custom vector icons (PICTYPE_ICON IPictureDisp) OK ($($btnNodes.Count) buttons verified)"

$paneType = [Type]::GetTypeFromProgID("EnhancedSearchAddIn.TaskPaneControl")
if (-not $paneType) { throw "EnhancedSearchAddIn.TaskPaneControl ProgID not registered!" }
$paneObj = [Activator]::CreateInstance($paneType)
$paneObj.Dispose()
Write-Host "[$HostApp][Plugin 1] COM ProgID, Ribbon XML & WinForms Control OK (Tab=$($ribbonXml.customUI.ribbon.tabs.tab.label))"
}

# 2. Verify C# -> Rust DLL FFI directly (macros + validate_query)
$macrosRes = Invoke-Rust "get_macros" $null
if ($macrosRes["macros"].Count -lt 10) { throw "Rust get_macros returned unexpected count" }
$valBad = Invoke-Rust "validate_query" @{ options = @{ mode = "regex"; query = "[unclosed" } }
if ($valBad["valid"] -ne $false) { throw "Rust validate_query should reject [unclosed" }
Write-Host "[$HostApp][Plugin 1] C# -> Rust FFI (enhanced_search_core.dll) OK ($($macrosRes['macros'].Count) macros + validate_query)"

$progId = if ($HostApp -eq 'Word') { 'Word.Application' } else { 'KWPS.Application' }
$processName = if ($HostApp -eq 'Word') { 'WINWORD' } else { 'wps' }
$initial = @(Get-Process -Name $processName -ErrorAction SilentlyContinue | ForEach-Object Id)
$app = New-Object -ComObject $progId
$owned = $false
$doc = $adapter = $null
$discard = 0
try {
    $newIds = @(Get-Process -Name $processName | Where-Object { $_.Id -notin $initial } | ForEach-Object Id)
    if ($app.Visible -or $app.Documents.Count -or $app.Windows.Count -or !$newIds.Count) {
        throw 'Refusing to use a shared Office instance.'
    }
    $doc = $app.Documents.Add()
    try {
        $owner = [RangeSmokeWindow]::ProcessId($doc.ActiveWindow.Hwnd)
        $owned = $owner -in $newIds
        if (!$owned -or $app.Visible -or $app.Documents.Count -ne 1) { throw 'New hidden host was not verified.' }
        $alerts = $app.DisplayAlerts
        $actual = [RangeSmokeWindow]::ImagePath($owner)
        $hostArch = Get-OfficeImageArchitecture -Path $actual
        $version = (Get-Item -LiteralPath $actual).VersionInfo.FileVersion
        Write-Host "[$HostApp $version $hostArch] Isolated process $owner, $arch client"
        $app.DisplayAlerts = 0
        if (!$AdapterOnly) {
            if ($hostArch -ne $arch -or $actual -ne $info.Path) { throw 'The active server does not match the registered image.' }
            $limit = [DateTime]::UtcNow.AddSeconds(8)
            do {
                $registered = @($app.COMAddIns | Where-Object { $_.ProgId -eq 'EnhancedSearchAddIn.Connect' })
                if ($registered.Count -eq 1 -and $registered[0].Connect) { break }
                Start-Sleep -Milliseconds 150
            } while ([DateTime]::UtcNow -lt $limit)
            if ($registered.Count -ne 1 -or !$registered[0].Connect) {
                throw 'Expected one auto-connected EnhancedSearchAddIn.Connect. No manual connection was attempted.'
            }
            Write-Host "[$HostApp] PASS startup COMAddIns entry already connected"
        }
        if ($app.Visible -or $app.Documents.Count -ne 1 -or $app.ActiveDocument.ActiveWindow.Hwnd -ne $doc.ActiveWindow.Hwnd) {
            throw 'Lost the hidden test document.'
        }
        $doc.TrackRevisions = $false
        $r = $doc.Range()
        $r.Text = "第十二条 合同金额与条款`r甲方应支付 ¥120,000.00，签署日期 2026年12月28日，电话 13800138000。`r请访问官网 查看 foo 与 foo 的最终条款。`r"

        $p1 = $doc.Paragraphs.Item(1).Range
        $p1.Font.Bold = 1
        $p1.Font.Size = 16

        $p2 = $doc.Paragraphs.Item(2).Range
        $idxAmt = $p2.Text.IndexOf("¥120,000.00")
        if ($idxAmt -lt 0) { throw "Missing synthetic amount" }
        $amtRng = $p2.Duplicate
        $amtRng.SetRange($p2.Start + $idxAmt, $p2.Start + $idxAmt + 11)
        $amtRng.Font.Bold = 1
        $amtRng.Font.Color = 0x2626DC

        # Insert a real Word Hyperlink into Paragraph 3 before the two `foo` tokens!
        $p3 = $doc.Paragraphs.Item(3).Range
        $idxLink = $p3.Text.IndexOf("官网")
        if ($idxLink -ge 0) {
            $linkRng = $p3.Duplicate
            $linkRng.SetRange($p3.Start + $idxLink, $p3.Start + $idxLink + 2)
            $doc.Hyperlinks.Add($linkRng, "https://example.com/contract", [Type]::Missing, [Type]::Missing, "官网") | Out-Null
        }

        $endRng = $doc.Range($doc.Content.End - 1, $doc.Content.End - 1)
        $tbl = $doc.Tables.Add($endRng, 2, 2)
        $tbl.Cell(1, 1).Range.Text = "条款编号"
        $tbl.Cell(1, 2).Range.Text = "违约赔偿说明"
        $tbl.Cell(2, 1).Range.Text = "T-001"
        $tbl.Cell(2, 2).Range.Text = "若一方違約，應承擔違約賠償責任。"

        try { $doc.Sections.Item(1).Headers.Item(1).Range.Text = "机密文件页眉 2026" } catch {}

        $adapter = New-Object EnhancedSearchAddIn.WordSearchAdapter($app)

        $extRes = Invoke-Rpc $adapter "doc.extractSegments" @{
            body = $true; tables = $true; headersFooters = $true; textBoxes = $true; footnotes = $true; includeRuns = $true; deferPages = $true
        }
        $segs = $extRes["segments"]
        Write-Host "[$HostApp][Plugin 1] Extracted $($segs.Count) segments (deferPages=true)"

        # 3. End-to-end Rust search over live extracted segments: Regex+Macro + FormatFilter + lazy resolveMatchPages
        $rustSearch = [EnhancedSearchAddIn.RustCoreBridge]::Invoke("search", @{
            segments = $segs
            options = @{
                mode = "regex"
                query = "\money"
                formatFilter = @{ bold = $true; color = "#DC2626" }
            }
        })
        if ($rustSearch["matches"].Count -ne 1) { throw "Rust regex+formatFilter expected 1 hit, got $($rustSearch['matches'].Count)" }
        $hit = $rustSearch["matches"][0]
        if ($hit["matchText"] -ne "¥120,000.00") { throw "Unexpected matchText: $($hit['matchText'])" }
        $pgRes = Invoke-Rpc $adapter "doc.resolveMatchPages" @{ segmentIds = @($hit["segmentId"]) }
        if ($pgRes["pages"][$hit["segmentId"]] -lt 1) { throw "Lazy resolveMatchPages failed" }
        Write-Host "[$HostApp][Plugin 1] Live COM -> Rust Regex+Macro+FormatFilter + Lazy Page OK (P$($pgRes['pages'][$hit['segmentId']]))"

        # 4. End-to-end Rust Boolean + NEAR + SC/TC search across live table cell
        $rustBool = [EnhancedSearchAddIn.RustCoreBridge]::Invoke("search", @{
            segments = $segs
            options = @{
                mode = "boolean"
                query = "违约 NEAR/8 赔偿"
                scTcEquiv = $true
            }
        })
        if ($rustBool["matches"].Count -lt 1) { throw "Rust Boolean NEAR + SC/TC failed on live table cell" }
        Write-Host "[$HostApp][Plugin 1] Live COM -> Rust Boolean+NEAR+SC/TC OK ($($rustBool['matches'].Count) hit(s))"

        # 5. Track Changes safety + Highlight lossless clear (4 -> 7 -> 4) + Comment
        # WPS tracks the fixture's own formatting change. Prepare the original color first.
        $amtRng.HighlightColorIndex = 4 # wdBrightGreen
        $doc.TrackRevisions = $true
        if (!$doc.TrackRevisions -or $doc.Revisions.Count) { throw 'Expected a clean tracked document.' }
        $hlRes = Invoke-Rpc $adapter "doc.highlightMatches" @{
            matches = @(@{ segmentId = $hit["segmentId"]; start = $hit["start"]; length = $hit["length"]; matchText = $hit["matchText"] })
            color = "yellow"
        }
        if ($hlRes["count"] -ne 1 -or $amtRng.HighlightColorIndex -ne 7) { throw "Highlight did not apply yellow (got $($amtRng.HighlightColorIndex))" }
        $clrRes = Invoke-Rpc $adapter "doc.clearTempHighlights" $null
        if ($clrRes["count"] -ne 1 -or $amtRng.HighlightColorIndex -ne 4) { throw "Lossless clear failed: expected 4, got $($amtRng.HighlightColorIndex)" }
        if (-not $doc.TrackRevisions) { throw "TrackRevisions was not restored after highlight/clear!" }
        if ($doc.Revisions.Count) { throw 'Highlighting or restoring a color created a revision.' }
        Write-Host "[$HostApp][Plugin 1] TrackChanges-safe Highlight & lossless restore (4 -> 7 -> 4) OK"

        $annoRes = Invoke-Rpc $adapter "doc.annotateMatches" @{
            matches = @(@{ segmentId = $hit["segmentId"]; start = $hit["start"]; length = $hit["length"]; matchText = $hit["matchText"] })
            action = @{ type = "comment"; comment = "BMADSmokeCheck" }
        }
        if ($annoRes["count"] -ne 1 -or $doc.Comments.Count -lt 1) { throw "Batch annotate comment failed" }
        if (!$doc.TrackRevisions -or $doc.Revisions.Count) { throw 'Annotation changed tracking state or created a revision.' }
        Write-Host "[$HostApp][Plugin 1] Batch annotate (comment) OK"

        # 6. Multi-hit same-paragraph replace AFTER a live Hyperlink under TrackRevisions=true + UndoGroup!
        Invoke-Rpc $adapter "doc.beginUndoGroup" @{ label = "SmokeUndoGroup" } | Out-Null
        try {
            $fooHits = [EnhancedSearchAddIn.RustCoreBridge]::Invoke("search", @{
                segments = $segs
                options = @{ mode = "regex"; query = "foo" }
            })
            if ($fooHits["matches"].Count -ne 2) { throw "Expected 2 foo hits in hyperlink paragraph, got $($fooHits['matches'].Count)" }
            $fooPlan = [EnhancedSearchAddIn.RustCoreBridge]::Invoke("build_replace_plan", @{
                matches = $fooHits["matches"]
                template = '[$0#$i]'
            })
            $fooRep = Invoke-Rpc $adapter "doc.replaceMatches" @{ replacements = $fooPlan; undoLabel = "HyperlinkMultiReplace" }
            if ($fooRep["count"] -ne 2) { throw "Hyperlink paragraph multi-replace expected 2, got $($fooRep['count'])" }
            $p3After = $doc.Paragraphs.Item(3).Range.Text
            if ($p3After -notmatch '\[foo#1\].*\[foo#2\]') { throw "Multi-hit hyperlink paragraph replace mismatch: $p3After" }
            if ($doc.Hyperlinks.Count -lt 1 -or $doc.Hyperlinks.Item(1).Address -notlike "*example.com/contract*") {
                throw "Hyperlink was corrupted during paragraph replace!"
            }

            # 7. Rust build_replace_plan ($c2n) -> live COM sub-range replace
            $clauseHits = [EnhancedSearchAddIn.RustCoreBridge]::Invoke("search", @{
                segments = $segs
                options = @{ mode = "regex"; query = "第([一二三四五六七八九十]+)条" }
            })
            $plan = [EnhancedSearchAddIn.RustCoreBridge]::Invoke("build_replace_plan", @{
                matches = $clauseHits["matches"]
                template = '第$c2n(1)条'
            })
            $repRes = Invoke-Rpc $adapter "doc.replaceMatches" @{ replacements = $plan; undoLabel = "RustReplace" }
            if ($repRes["count"] -ne 1) { throw "Replace failed" }
        } finally {
            Invoke-Rpc $adapter "doc.endUndoGroup" $null | Out-Null
        }

        $p1After = $doc.Paragraphs.Item(1).Range.Text
        if ($p1After -notlike "*第12条*") { throw "Rust c2n replacement not reflected in live doc: $p1After" }
        if (-not $doc.TrackRevisions) { throw "TrackRevisions was not restored after replace!" }
        if ($doc.Revisions.Count -ne 0) { throw "Expected 0 phantom revisions when TrackRevisions suspended, got $($doc.Revisions.Count)" }
        Write-Host "[$HostApp][Plugin 1] Hyperlink multi-hit + c2n replace + TrackRevisions=true (0 ghost revisions) OK"

        # 8. ReadOnly / ProtectionType rejection check (wdAllowOnlyReading = 3)
        $doc.Protect(3, $false, "")
        if ($doc.ProtectionType -ne 3) { throw 'Failed to establish read-only protection.' }
        $rejected = $false
        try {
            Invoke-Rpc $adapter "doc.replaceMatches" @{ replacements = @(); undoLabel = "ShouldFail" } | Out-Null
        } catch {
            if ($_.Exception.Message -notmatch 'Document is (protected against editing|Read-Only)') { throw }
            $rejected = $true
        }
        try { $doc.Unprotect("") } catch {}
        if (-not $rejected) { throw "Protected/ReadOnly document should have been rejected by doc.replaceMatches!" }
        Write-Host "[$HostApp][Plugin 1] ReadOnly/Protected document guard OK"

        if ($AdapterOnly) { Write-Host "[$HostApp] PASS adapter checks only (registration and auto-load not tested)" }
        else { Write-Host "[$HostApp] PASS installed add-in and live adapter checks" }
    } finally {
        if ($adapter) { $adapter.Dispose() }
        if ($doc) { $doc.Close([ref]$discard) }
    }
} finally {
    if ($owned) {
        if (!$app.Visible -and $app.Documents.Count -eq 0) { $app.Quit([ref]$discard) }
        else { $app.DisplayAlerts = $alerts }
    }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
}
[IsolatedDiagnostics]::Verify($private)
} finally {
    $logs = Join-Path $private 'logs'
    if ([IO.Directory]::Exists($logs)) {
        [IO.File]::Delete((Join-Path $logs 'addin.log'))
        [IO.Directory]::Delete($logs)
    }
    [IO.Directory]::Delete($private)
}
