#Requires -Version 7.0
<#
.SYNOPSIS
    Two in-flight requests must overlap. A serial listener makes the pair take
    about twice the per-request hold.
#>
$ErrorActionPreference = 'Stop'
$port = 18785
$holdMs = 1200
$runner = Join-Path $PSScriptRoot 'Start-WebRunner.ps1'
$outLog = Join-Path ([System.IO.Path]::GetTempPath()) 'esr-parallel-test.out.log'
$errLog = Join-Path ([System.IO.Path]::GetTempPath()) 'esr-parallel-test.err.log'
Remove-Item $outLog, $errLog -ErrorAction SilentlyContinue

$env:ESR_TEST_HOLD_MS = "$holdMs"
$proc = Start-Process -FilePath 'pwsh' -ArgumentList @(
    '-NoProfile', '-File', $runner, '-Port', "$port", '-NoBrowser'
) -PassThru -WindowStyle Hidden -RedirectStandardOutput $outLog -RedirectStandardError $errLog

$client = $null
try {
    $up = $false
    foreach ($i in 1..60) {
        try {
            $ping = Invoke-WebRequest -Uri "http://127.0.0.1:$port/api/health" -UseBasicParsing -TimeoutSec 5
            if ($ping.StatusCode -eq 200) { $up = $true; break }
        } catch {
            Start-Sleep -Milliseconds 250
        }
    }
    if (-not $up) {
        $detail = "$(Get-Content $outLog, $errLog -Raw -ErrorAction SilentlyContinue)"
        throw "Runner did not start on port $port. $detail"
    }

    $client = [System.Net.Http.HttpClient]::new()
    $client.Timeout = [TimeSpan]::FromSeconds(8)
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $first = $client.GetAsync("http://127.0.0.1:$port/api/health")
    $second = $client.GetAsync("http://127.0.0.1:$port/api/health")
    $firstResult = $first.GetAwaiter().GetResult()
    $secondResult = $second.GetAwaiter().GetResult()
    $sw.Stop()
    if (-not $firstResult.IsSuccessStatusCode -or -not $secondResult.IsSuccessStatusCode) {
        throw "Health failed: $($firstResult.StatusCode) $($secondResult.StatusCode)"
    }
    if ($sw.ElapsedMilliseconds -ge ($holdMs + 700)) {
        throw "Two requests took $($sw.ElapsedMilliseconds)ms. Parallel handling would finish near ${holdMs}ms."
    }
    Write-Output "PASS pair_ms=$($sw.ElapsedMilliseconds) hold_ms=$holdMs"
} finally {
    Remove-Item Env:ESR_TEST_HOLD_MS -ErrorAction SilentlyContinue
    if ($client) { $client.Dispose() }
    if ($proc -and -not $proc.HasExited) {
        Stop-Process -Id $proc.Id -Force
    }
}
