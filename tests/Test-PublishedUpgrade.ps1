#Requires -Version 7.4
# Replay the v1.3.0 -> v1.3.1 upgrade with published files and the original sandbox.
# Prepare dist/published-v*/ with Test-Published.ps1 -Save first. No network or live Office calls.
[CmdletBinding()]
param([switch]$Run)
$ErrorActionPreference = 'Stop'
if (!$IsWindows -or [IntPtr]::Size -ne 8) { throw 'Use PowerShell 7.4+ x64 on Windows.' }
$repo = Split-Path -Parent $PSScriptRoot
$revision = '0064f4237bd60a6f3a7850bdaaa99bfa64ada464'
$images = @{}
foreach ($tag in 'v1.3.0','v1.3.1') {
    $name = "WordEnhancedSearch-Setup-$tag.exe"
    $file = Join-Path $repo "dist/published-$tag/$name"
    $lines = [IO.File]::ReadAllLines((Join-Path $repo "docs/releases/$tag.sha256"))
    $bytes = [IO.File]::ReadAllBytes($file)
    $digest = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes)).ToLowerInvariant()
    if ($lines -cnotcontains "$digest  $name") { throw "Unexpected installer for $tag." }
    $images[$tag] = $bytes
}
'PASS verified v1.3.0 and v1.3.1 installers'
if (!$Run) { 'Use -Run for the isolated upgrade test.'; return }

# Extract only the two DLLs checked by the lifecycle test, from the exact bytes just verified.
function Copy-Payload([string]$Tag, [string]$Destination) {
    $bin = Join-Path $Destination 'win-com'
    [IO.Directory]::CreateDirectory((Join-Path $bin 'native/x64')) | Out-Null
    $path = Join-Path $Destination "WordEnhancedSearch-Setup-$Tag.exe"
    [IO.File]::WriteAllBytes($path, $images[$Tag])
    $assembly = [Reflection.Assembly]::Load([byte[]]$images[$Tag])
    $s = $assembly.GetManifestResourceStream('Payload.zip')
    try {
        $zip = [IO.Compression.ZipArchive]::new($s, 'Read')
        try {
            foreach ($relative in 'EnhancedSearchAddIn.dll','native/x64/enhanced_search_core.dll') {
                $entry = $zip.GetEntry($relative)
                if (!$entry) { throw "Missing $relative in $Tag" }
                [IO.Compression.ZipFileExtensions]::ExtractToFile($entry, (Join-Path $bin $relative))
            }
        } finally { $zip.Dispose() }
    } finally { $s.Dispose() }
}

$parent = (Get-Item -LiteralPath ([IO.Path]::GetTempPath())).FullName.TrimEnd('\')
$name = 'es_install_test_' + [guid]::NewGuid().ToString('N')
$base = [IO.Path]::Combine($parent, $name)
$tmp = (New-Item -ItemType Directory -Path $base).FullName
try {
    Copy-Payload 'v1.3.0' (Join-Path $tmp 'prior/dist')
    Copy-Payload 'v1.3.1' (Join-Path $tmp 'next/dist')
    $exe = Join-Path $tmp 'next/dist/WordEnhancedSearch-Setup-v1.3.1.exe'
    $core = Join-Path $tmp 'next/dist/win-com'
    $tests = (New-Item -ItemType Directory -Path (Join-Path $tmp 'tests')).FullName
    # Keep this historical regression independent of later edits to the product or test driver.
    $sources = foreach ($src in 'installer-sandbox.cs','installer-lifecycle.cs','installer-wizard.cs','installed-activation.cs','isolated-diagnostics.cs') {
        $code = git -C $repo show ($revision + ":tests/$src")
        if ($LASTEXITCODE) { throw 'A full clone including v1.3.1 is required.' }
        $target = Join-Path $tests $src
        [IO.File]::WriteAllLines($target, [string[]]$code, [Text.UTF8Encoding]::new($false))
        $target
    }
    $file = Join-Path $tests 'installer-lifecycle.cs'
    $source = [IO.File]::ReadAllText($file)
    $needle = '        if (mode == "--activation")'
    if ($source.IndexOf($needle) -lt 0 -or $source.IndexOf($needle) -ne $source.LastIndexOf($needle)) { throw 'Unexpected lifecycle driver.' }
    $extra = @'
        if (mode.Length == 0)
        {
            var current = setup;
            var currentBin = bin;
            string nextVersion = version;
            Require(nextVersion == "1.3.1", "Expected v1.3.1");
            var prior = Load(Path.Combine(root, "prior", "dist", "WordEnhancedSearch-Setup-v1.3.0.exe"));
            var priorBin = Path.Combine(root, "prior", "dist", "win-com");
            var oldVersion = (string)prior.GetType("PluginSetup.SetupConfig", true).GetField("Version").GetRawConstantValue();
            Require(oldVersion == "1.3.0", "Expected v1.3.0");
            Require(prior != current && Fingerprint(prior.Location) != Fingerprint(current.Location), "Need different installers");
            Require(Fingerprint(Path.Combine(priorBin, Managed)) != Fingerprint(Path.Combine(currentBin, Managed)), "Need different DLLs");
            var oldInstall = prior.GetType("PluginSetup.InstallerEngine", true).GetMethod("Install");
            var nextInstall = engine.GetMethod("Install");
            int count = 0;
            foreach (bool wps in new[] { true, false })
            foreach (bool apps in new[] { true, false })
            foreach (int behavior in new[] { 0, 2, 3 })
            {
                dir = Path.Combine(root, "升级 #1 %20 " + (++count));
                string doc = Path.Combine(dir, "keep.docx"), otherSample = Path.Combine(dir, "sub", "other.txt");
                Sample(doc); Sample(otherSample);
                bin = priorBin;
                setup = prior; version = oldVersion;
                oldInstall.Invoke(null, new object[] { dir, true, wps, apps, null });
                Put(Word + Prog, "LoadBehavior", behavior);
                CheckInstall(dir, wps, apps, behavior);
                foreach (string item in new[] { Managed, "Uninstall.exe" })
                {
                    using (File.Open(Path.Combine(dir, item), FileMode.Open, FileAccess.Read, FileShare.None))
                        Command(current, false);
                    CheckInstall(dir, wps, apps, behavior);
                    CheckData(true); CheckFile(doc); CheckFile(otherSample);
                }
                var stop = new InvalidOperationException("rollback at 94");
                Action<int,string> fault = (p,msg) => { if (p == 94) throw stop; };
                bool faultObserved = false;
                try { nextInstall.Invoke(null, new object[] { dir, true, !wps, !apps, fault }); }
                catch (TargetInvocationException ex) { if (ex.InnerException != stop) throw; faultObserved = true; }
                Require(faultObserved, "No failure checkpoint");
                CheckInstall(dir, wps, apps, behavior);
                CheckFile(doc); CheckFile(otherSample); CheckData(true);
                Require(Directory.GetFiles(dir, "*.setup-*", SearchOption.AllDirectories).Length == 0, "Stage files remain");
                setup = current; bin = currentBin; version = nextVersion;
                Command(setup, true);
                CheckInstall(dir, wps, apps, behavior);
                CheckFile(doc); CheckFile(otherSample); CheckData(true);
                File.Delete(Path.Combine(dir, Managed));
                Command(setup, true);
                CheckInstall(dir, wps, apps, behavior);
                Command(setup, true, "--uninstall");
                Removed(); CheckData(true); CheckFile(doc); CheckFile(otherSample);
                foreach (string f in Files) Require(!File.Exists(Path.Combine(dir, f)), "Payload remains");
                Console.WriteLine("PASS upgrade WPS={0} Apps={1} LoadBehavior={2} locks=2 rollback=1 repair=1 uninstall=1", wps, apps, behavior);
            }
            Console.WriteLine("PASS {0} combinations, original choices, payloads, unrelated files and data", count);
            return;
        }
'@
    [IO.File]::WriteAllText($file, $source.Replace($needle, $extra + [Environment]::NewLine + $needle), [Text.UTF8Encoding]::new($false))
    $exePath = Join-Path $tmp 'Lifecycle.exe'
    $compiler = Join-Path $env:SystemRoot 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
    & $compiler /nologo /codepage:65001 /platform:x64 "/out:$exePath" /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:System.Xml.dll "/r:$core\EnhancedSearchAddIn.dll" @sources
    if ($LASTEXITCODE) { throw 'Test build failed.' }
    & $exePath $exe $core
    if ($LASTEXITCODE) { throw 'Isolated upgrade failed.' }
} finally {
    $item = Get-Item -LiteralPath $tmp -Force
    if ($item.FullName -ne $base -or $item.Parent.FullName -ne $parent -or $item.Name -ne $name -or
        ($item.Attributes -band [IO.FileAttributes]::ReparsePoint) -or
        @(Get-ChildItem -LiteralPath $tmp -Force -Recurse -Attributes ReparsePoint).Count) { throw 'Unexpected temporary path.' }
    Remove-Item -LiteralPath $item.FullName -Force -Recurse
    if (Test-Path -LiteralPath $base) { throw 'Temporary folder remains.' }
    Write-Output 'PASS temporary files removed'
}
