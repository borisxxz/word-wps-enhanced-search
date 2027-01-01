param(
    [string]$BinDir = (Join-Path (Split-Path -Parent $PSScriptRoot) "dist\win-com"),
    [switch]$RequireX86
)

$ErrorActionPreference = "Stop"
$dllPath = Join-Path $BinDir "EnhancedSearchAddIn.dll"
if (-not (Test-Path -LiteralPath $dllPath)) { throw "Missing managed DLL: $dllPath" }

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
            string arch = IntPtr.Size == 8 ? "x64" : "x86";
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
                    { "text", "合同总金额￥1280元整，支持32位与64位引擎。" },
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
    Copy-Item -Recurse -Force -LiteralPath (Join-Path $BinDir "native") -Destination (Join-Path $tmp "native")

    $archs = @(
        @{ Name = "x64"; Csc = "$env:SystemRoot\Microsoft.NET\Framework64\v4.0.30319\csc.exe"; Platform = "x64"; Native = (Join-Path $tmp "native\x64\enhanced_search_core.dll"); Required = $true },
        @{ Name = "x86"; Csc = "$env:SystemRoot\Microsoft.NET\Framework\v4.0.30319\csc.exe";   Platform = "x86"; Native = (Join-Path $tmp "native\x86\enhanced_search_core.dll"); Required = ($RequireX86 -or ![Environment]::Is64BitOperatingSystem) }
    )

    foreach ($a in $archs) {
        if ($a.Name -eq 'x64' -and ![Environment]::Is64BitOperatingSystem) {
            Write-Host '[SKIP] x64 cannot run on 32-bit Windows.'
            continue
        }
        if (-not (Test-Path -LiteralPath $a.Native)) {
            if ($a.Required) { throw "Missing required $($a.Name) native DLL: $($a.Native)" }
            Write-Host "[SKIP] $($a.Name) native DLL not present."
            continue
        }
        $exe = Join-Path $tmp "smoke_$($a.Name).exe"
        & $a.Csc /nologo /codepage:65001 /platform:$($a.Platform) /out:$exe "/r:$(Join-Path $tmp 'EnhancedSearchAddIn.dll')" $csPath (Join-Path $PSScriptRoot 'adapter-range-smoke.cs') (Join-Path $PSScriptRoot 'isolated-diagnostics.cs')
        if ($LASTEXITCODE -ne 0) { throw "csc failed for $($a.Name)" }
        & $exe
        if ($LASTEXITCODE -ne 0) { throw "Native $($a.Name) FFI smoke test failed ($LASTEXITCODE)" }
    }
} finally {
    $actual = Get-Item -LiteralPath $tmp -Force
    if ($actual.FullName -ne $created.FullName -or $actual.Name -notmatch '^es_arch_smoke_[0-9a-f]{32}$' -or
        $actual.Parent.FullName -ne [IO.DirectoryInfo]::new([IO.Path]::GetTempPath()).FullName.TrimEnd('\') -or
        ($actual.Attributes -band [IO.FileAttributes]::ReparsePoint)) { throw 'Unexpected smoke test folder.' }
    Remove-Item -LiteralPath $actual.FullName -Recurse -Force
}
