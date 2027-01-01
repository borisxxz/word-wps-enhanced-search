#Requires -PSEdition Desktop
# Only run against the private build prepared by live-office-pane.ps1 -HostApp Layout.
param([Parameter(Mandatory)][string]$BinDir)
$ErrorActionPreference = 'Stop'
$dir = Get-Item -LiteralPath $BinDir
if ($dir.Name -notmatch '^EsPane[0-9a-f]{16}$' -or $dir.Parent.FullName -ne [IO.Path]::GetTempPath().TrimEnd('\') -or
    $dir.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw 'Expected a private EsPane folder.' }
$storage = Join-Path $dir.FullName 'WordEnhancedSearch\storage.json'
if (Test-Path -LiteralPath $storage) { throw 'Private data folder must be fresh.' }
Add-Type -AssemblyName System.Windows.Forms
Add-Type -LiteralPath (Join-Path $BinDir 'EnhancedSearchAddIn.dll')
$type = [EnhancedSearchAddIn.SearchPaneControl]
$flags = [Reflection.BindingFlags]'Instance, NonPublic'
$adapter = [EnhancedSearchAddIn.WordSearchAdapter]::new($null)
$storagePath = $adapter.GetType().GetProperty('StorageFilePath',$flags).GetValue($adapter,$null)
if ($storagePath -ne $storage) { throw 'Data root was not redirected.' }
function Get-Field($pane, $name) {
    $type.GetField($name,$flags).GetValue($pane)
}
function Invoke-PreferenceAction($pane, $name) {
    $type.GetMethod($name,$flags).Invoke($pane,$null)
}
function Check-Loaded($pane) {
    if ((Get-Field $pane '_isZh') -or (Get-Field $pane '_cboMode').SelectedIndex -ne 2 -or
        (Get-Field $pane '_cboFuzzyDist').SelectedIndex -ne 1 -or !(Get-Field $pane '_chkIgnoreCase').Checked -or
        (Get-Field $pane '_chkScopeTables').Checked -or (Get-Field $pane '_cboHlColor').SelectedIndex -ne 4 -or
        (Get-Field $pane '_cboAnnoHlColor').SelectedIndex -ne 4 -or (Get-Field $pane '_txtComment').Text -cne 'Note' -or
        (Get-Field $pane '_txtProfileName').Text -cne 'Custom' -or (Get-Field $pane '_cboSaved').Items.Count -lt 2) {
        throw 'Pane did not restore stored preferences, profiles or saved patterns.'
    }
}
$fixture = @'
{"savedPatterns":[{"mode":0,"query":"sample","replace":"foo"}],"batchProfiles":[{"name":"Custom","rulesText":"a => b"}],"searchHistory":["one"],"unknownKey":"keep","uiPrefs":{"isZh":false,"mode":2,"fuzzyDist":1,"ignoreCase":true,"tables":false,"hlColorIdx":4,"comment":"Note","extra":"keep"}}
'@
[IO.File]::WriteAllText($storage,$fixture)
$a = $b = $reopened = $null
try {
    $a = [EnhancedSearchAddIn.SearchPaneControl]::new()
    $a.AttachAdapter($adapter)
    Check-Loaded $a
    $b = [EnhancedSearchAddIn.SearchPaneControl]::new()
    $b.AttachAdapter($adapter)
    Check-Loaded $b
    $wasRewritten = [IO.File]::ReadAllText($storage) -cne $fixture -or [IO.File]::Exists($storage + '.bak')
    Write-Host "Restoring preferences wrote to disk: $wasRewritten"
    (Get-Field $a '_txtQuery').Text = 'SavedInFirstPane'
    Invoke-PreferenceAction $a 'SaveCurrentPattern'
    (Get-Field $b '_cboHlColor').SelectedIndex = 3
    $record = [IO.File]::ReadAllText($storage) | ConvertFrom-Json
    $lost = $record.savedPatterns[0].query -cne 'SavedInFirstPane'
    Write-Host "Second pane dropped a new saved pattern: $lost"
    if ($wasRewritten -or $lost -or $record.unknownKey -cne 'keep' -or $record.uiPrefs.extra -cne 'keep') {
        throw 'Startup or a change to one setting overwrote unrelated preferences.'
    }
    if ($record.uiPrefs.hlColorIdx -ne 3 -or $record.batchProfiles[0].name -cne 'Custom' -or
        $record.searchHistory[0] -cne 'one') { throw 'Stored settings did not survive the second write.' }
    $reopened = [EnhancedSearchAddIn.SearchPaneControl]::new()
    $reopened.AttachAdapter($adapter)
    if ((Get-Field $reopened '_cboHlColor').SelectedIndex -ne 3 -or (Get-Field $reopened '_cboSaved').Items.Count -ne 3) {
        throw 'Saved patterns or colors were missing after reopening.'
    }
    Write-Host 'PASS startup restored preferences without writing, concurrent pane edits and reopen'
    $original = [IO.File]::ReadAllText($storage)
    (Get-Field $b '_txtQuery').Text = 'ConflictingNewPattern'
    Invoke-PreferenceAction $b 'SaveCurrentPattern'
    if ([IO.File]::ReadAllText($storage) -cne $original -or (Get-Field $b '_cboSaved').Items.Count -ne 3) {
        throw 'A stale favorites list was written or not refreshed.'
    }
    Invoke-PreferenceAction $b 'SaveCurrentPattern'
    $record = [IO.File]::ReadAllText($storage) | ConvertFrom-Json
    if ($record.savedPatterns[0].query -cne 'ConflictingNewPattern' -or $record.savedPatterns[1].query -cne 'SavedInFirstPane') {
        throw 'Retry did not keep both saved patterns.'
    }
    (Get-Field $a '_txtProfileName').Text = 'First profile'
    (Get-Field $a '_txtBatchRules').Text = 'a => 1'
    Invoke-PreferenceAction $a 'SaveBatchProfile'
    $original = [IO.File]::ReadAllText($storage)
    (Get-Field $b '_txtProfileName').Text = 'Second profile'
    (Get-Field $b '_txtBatchRules').Text = 'b => 2'
    Invoke-PreferenceAction $b 'SaveBatchProfile'
    if ([IO.File]::ReadAllText($storage) -cne $original -or (Get-Field $b '_txtBatchRules').Text -cne 'b => 2' -or
        (Get-Field $b '_txtProfileName').Text -cne 'Second profile') {
        throw 'A stale profile save changed the file or discarded the draft.'
    }
    Invoke-PreferenceAction $b 'SaveBatchProfile'
    (Get-Field $reopened '_chkIgnoreCase').Checked = $false
    $reopened.Dispose()
    $reopened = $null
    $record = [IO.File]::ReadAllText($storage) | ConvertFrom-Json
    if ($record.uiPrefs.ignoreCase -ne $false -or $record.uiPrefs.hlColorIdx -ne 3 -or $record.savedPatterns.Count -ne 3 -or
        $record.batchProfiles.Count -ne 3 -or $record.batchProfiles[1].name -cne 'First profile' -or $record.batchProfiles[2].name -cne 'Second profile') {
        throw 'Conflict retry or closing an older pane lost settings.'
    }
    Write-Host 'PASS conflicting lists refreshed, draft kept, retry and preference change on close'

    # Hold the same private mutex from another thread. A timed-out writer must not proceed.
    Add-Type -TypeDefinition @'
using System;
using System.Threading;
public sealed class PreferenceLock : IDisposable {
    readonly ManualResetEvent ready = new ManualResetEvent(false);
    readonly ManualResetEvent release = new ManualResetEvent(false);
    readonly Thread thread;
    public PreferenceLock(string name) {
        thread = new Thread(() => {
            using (var mutex = new Mutex(true, name)) {
                ready.Set();
                release.WaitOne(15000);
                mutex.ReleaseMutex();
            }
        });
        thread.IsBackground = true;
        thread.Start();
        if (!ready.WaitOne(5000)) throw new TimeoutException();
    }
    public void Dispose() { release.Set(); thread.Join(); ready.Dispose(); release.Dispose(); }
}
'@
    $original = [IO.File]::ReadAllText($storage)
    $mutexName = $adapter.GetType().GetField('StorageMutexName',[Reflection.BindingFlags]'Static, NonPublic').GetRawConstantValue()
    if ($mutexName -ne ('Local\' + $dir.Name + '.Storage.v1')) { throw 'Unexpected storage mutex.' }
    $mutex = [PreferenceLock]::new($mutexName)
    try {
        $request = [Collections.Generic.Dictionary[string,object]]::new()
        $request['key'] = 'locked'
        $request['value'] = 'must not be written'
        $blocked = $false
        try { [void]$adapter.HandleRpc('storage.set', $request) }
        catch { $blocked = $_.Exception.GetBaseException() -is [TimeoutException] }
        if (!$blocked -or [IO.File]::ReadAllText($storage) -cne $original) { throw 'A timed-out writer changed the file.' }
    } finally { $mutex.Dispose() }
    [IO.File]::WriteAllText($storage,'{broken')
    $backup = [IO.File]::ReadAllText($storage + '.bak')
    $reopened = [EnhancedSearchAddIn.SearchPaneControl]::new()
    $reopened.AttachAdapter($adapter)
    (Get-Field $reopened '_txtQuery').Text = 'Ignored'
    Invoke-PreferenceAction $reopened 'SaveCurrentPattern'
    $reopened.Dispose()
    $reopened = $null
    if ([IO.File]::ReadAllText($storage) -cne '{broken' -or [IO.File]::ReadAllText($storage + '.bak') -cne $backup) {
        throw 'Invalid settings or their backup were overwritten.'
    }
    Write-Host 'PASS timeout, invalid file and backup protection'
} finally {
    foreach ($pane in $a,$b,$reopened) { if ($pane) { $pane.Dispose() } }
    $adapter.Dispose()
}
