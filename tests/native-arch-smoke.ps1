[CmdletBinding()]
param([string]$BinDir)

$ErrorActionPreference = "Stop"
if (!$BinDir) { $BinDir = Join-Path (Split-Path -Parent $PSScriptRoot) 'dist\win-com' }
$dllPath = Join-Path $BinDir "EnhancedSearchAddIn.dll"
. (Join-Path (Split-Path -Parent $PSScriptRoot) 'installers\windows-x64.ps1')
$native = Join-Path $BinDir 'native\x64\enhanced_search_core.dll'
foreach ($file in $dllPath,$native) { Assert-X64Image (Resolve-Path -LiteralPath $file).ProviderPath }

$tmp = Join-Path ([IO.Path]::GetTempPath()) ("es_arch_smoke_" + [Guid]::NewGuid().ToString("N"))
$created = New-Item -ItemType Directory -Path $tmp

try {
    $csPath = Join-Path $tmp "ArchSmoke.cs"
    $code = @'
using System;
using System.Collections.Generic;
using EnhancedSearchAddIn;

public static class ArchSmoke
{
    public static int Main()
    {
        try
        {
            const string arch = "x64";
            string root = System.IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, arch);
            IsolatedDiagnostics.Redirect(typeof(RustCoreBridge).Assembly, root);
            AdapterRangeSmoke.Run();
            var segs = new List<object>
            {
                new Dictionary<string, object>
                {
                    { "id", "p0" },
                    { "storyType", "body" },
                    { "page", 1 },
                    { "text", "合同总金额￥1280元整，使用 x64 引擎。" },
                    { "runs", new List<object>() }
                }
            };
            var opts = new Dictionary<string, object>
            {
                { "mode", "regex" },
                { "query", "\\money" }
            };
            var req = new Dictionary<string, object>
            {
                { "segments", segs },
                { "options", opts }
            };
            var res = RustCoreBridge.Invoke("search", req) as Dictionary<string, object>;
            IsolatedDiagnostics.Verify(root);
            if (res == null || !res.ContainsKey("matches"))
                throw new InvalidOperationException("Invalid response from RustCoreBridge (" + arch + ")");
            var matches = res["matches"] as System.Collections.ICollection;
            if (matches == null || matches.Count < 1)
                throw new InvalidOperationException("Expected >=1 match in " + arch);
            Console.WriteLine("[PASS] EnhancedSearch RustCoreBridge (" + arch + ") returned " + matches.Count + " match(es).");
            return 0;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("[FAIL] " + ex.GetType().Name + ": " + ex.Message);
            return 1;
        }
    }
}
'@
    [IO.File]::WriteAllText($csPath, $code, [Text.Encoding]::UTF8)

    # Copy AddIn + native into temp test folder so LoadLibrary resolves relative to assembly
    Copy-Item -LiteralPath $dllPath -Destination $tmp -Force
    $out = [IO.Directory]::CreateDirectory((Join-Path $tmp 'native\x64')).FullName
    Copy-Item -LiteralPath $native -Destination $out
    $exe = Join-Path $tmp 'smoke_x64.exe'
    $compiler = Join-Path $env:SystemRoot 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
    & $compiler /nologo /codepage:65001 /platform:x64 /out:$exe "/r:$(Join-Path $tmp 'EnhancedSearchAddIn.dll')" $csPath (Join-Path $PSScriptRoot 'adapter-range-smoke.cs') (Join-Path $PSScriptRoot 'isolated-diagnostics.cs')
    if ($LASTEXITCODE) { throw "csc failed for x64 ($LASTEXITCODE)" }
    & $exe
    if ($LASTEXITCODE) { throw "Native x64 FFI smoke test failed ($LASTEXITCODE)" }
} finally {
    $actual = Get-Item -LiteralPath $tmp -Force
    if ($actual.FullName -ne $created.FullName -or $actual.Name -notmatch '^es_arch_smoke_[0-9a-f]{32}$' -or
        $actual.Parent.FullName -ne [IO.DirectoryInfo]::new([IO.Path]::GetTempPath()).FullName.TrimEnd('\') -or
        ($actual.Attributes -band [IO.FileAttributes]::ReparsePoint)) { throw 'Unexpected smoke test folder.' }
    Remove-Item -LiteralPath $actual.FullName -Recurse -Force
}
