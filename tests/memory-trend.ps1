<#
.SYNOPSIS
    Tests Test-MemoryTrend of excel-common.ps1, which decides whether Excel's memory keeps
    growing. Needs Windows, but no Excel.
.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File tests\memory-trend.ps1
#>
Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'excel-common.ps1')

# Private memory of Excel in MB, every 5 recalculations of 20,000 failing cells, without a leak.
# The comparison of medians that was used before failed for the first three.
$recorded = @(
    '133.1 144.3 133.2 133.5 133.7 133.7 133.7 133.7 133.7 134 133.7 145.2 148.5 138.6 137.5 137.5 137.5 148.8 148.8 137.5 126.2 137.5 134.1 134.1 122.8 145.4 145.4 134.1 156.7 145.5 145.5 156.8 145.5 156.7 145.4 156.7 145.4 145.4 156.7 156.7',
    '117.9 118.2 118.3 129.8 129.8 118.5 129.9 130.1 118.8 119 130.7 119.4 120.5 123.4 121.3 121 109.7 109.9 109.9 109.9 121.2 121.2 121.2 121.2 121.2 121.2 121.2 132.5 121.2 121.4 121.4 121.4 132.7 132.7 121.3 132.6 132.6 132.6 121.3 121.3',
    '132.3 143.6 132.4 144 132.7 132.7 144 133 133 133.2 132.9 131.2 124.2 124.4 124.4 124.4 124.4 124.4 124.4 124.4 124.4 124.4 124.4 124.4 124.4 124.4 135.7 124.5 124.5 124.5 135.8 124.5 124.4 135.7 124.4 135.7 135.7 135.7 124.4 124.4',
    '126.7 126.7 126.7 126.8 127.2 127.2 138.5 127.2 127.2 138.9 127.6 139.1 135.2 136.1 136.1 136.1 136.1 136.1 136.1 147.1 111.5 122.8 134.1 134.1 122.8 134.1 122.8 134.1 134.9 134.9 123.7 123.6 134.9 123.5 134.8 134.8 123.6 123.6 123.6 123.6',
    '131.1 131.5 131.6 143 131.9 132.3 132.4 132.6 143.9 144.1 132.8 155.6 155.6 160.2 160.2 148.9 157.3 157.4 157.4 157.4 157.4 157.4 121.6 132.9 132.9 121.7 121.7 121.7 121.7 121.9 121.9 122.1 122.1 133.4 122 122.2 122.4 122.4 133.7 133.7'
)
$failed = 0
function Expect([string]$Name, [bool]$Want, [double[]]$Samples) {
    $trend = Test-MemoryTrend $Samples
    $ok = $trend.Ok -eq $Want
    if (-not $ok) { $script:failed++ }
    Write-Host "$(if ($ok) { 'PASS' } else { 'FAIL' })  $Name  [$($trend.Details)]"
}
$number = 0
foreach ($line in $recorded) {
    $number++
    $samples = [double[]]($line -split ' ')
    Expect "recording $number" $true $samples
    # 32 bytes for each of the 100,000 calls between two samples.
    $i = 0
    Expect "recording $number with a leak" $false ($samples | ForEach-Object { $_ + 32 * 100000 / 1MB * $i++ })
}
Expect 'one large step' $true (@(100) * 30 + @(180) * 10)
Expect 'growth that ends in the warm-up' $true ((1..10 | ForEach-Object { 50 * $_ }) + @(500) * 30)
if ($failed) { Write-Host "TREND: FAIL ($failed)"; exit 1 }
Write-Host 'TREND: PASS'
exit 0
