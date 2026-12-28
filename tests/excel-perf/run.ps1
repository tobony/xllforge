<#
.SYNOPSIS
    Measures in real Excel how long each way of passing numbers takes. The
    results and how to read them are in docs/PERF.md.
.DESCRIPTION
    Build the benchmark add-in first:
    cargo build --release -p xllforge --example bench --target x86_64-pc-windows-msvc
    Each formula is alone in the workbook while it is timed. A time is one full
    recalculation, including the call through COM.
#>
[CmdletBinding()]
param(
    [string]$Dll = 'target\x86_64-pc-windows-msvc\release\examples\bench.dll',
    [int]$Rows = 1000,
    [int]$Columns = 100,
    [int]$Runs = 25
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '..\excel-common.ps1')

$session = $null
$xll = Join-Path $env:TEMP "xllforge_bench_$PID.xll"
try {
    Copy-Item -LiteralPath $Dll -Destination $xll
    $session = Start-ExcelSession
    $app = $session.App
    $sheet = $app.Workbooks.Add().Worksheets.Item(1)
    Import-Xll $session $xll
    $app.Calculation = -4135   # manual
    $app.ScreenUpdating = $false
    $threads = $app.MultiThreadedCalculation.ThreadCount
    $cpu = (Get-CimInstance Win32_Processor | Select-Object -First 1).Name
    Write-Host "$cpu; $threads calculation threads; manual calculation, screen updating off"
    Write-Host "$Rows x $Columns = $($Rows * $Columns) cells, $Runs runs after 3 warm-up runs, times in ms"

    $first = $sheet.Cells.Item(1, 1)
    $data = $sheet.Range($first, $sheet.Cells.Item($Rows, $Columns))
    $data.Formula2 = '=ROW()+COLUMN()/1000'
    $app.CalculateFull()
    $data.Value2 = $data.Value2
    $in = $data.Address($false, $false)
    $corner = $sheet.Cells.Item(1, $Columns + 2)
    $filled = $corner.Resize($Rows, $Columns)

    # Name, formula, whether every cell gets its own copy.
    $variants = @(
        @('empty workbook', $null, $false),
        @('Excel formula per cell', '=A1*2+1', $true),
        @('scalar B per cell', '=BENCH.SCALAR(A1,2)', $true),
        @('scalar Q per cell', '=BENCH.SCALARQ(A1,2)', $true),
        @('Excel array formula', "=$in*2+1", $false),
        @('broadcast, one call', "=BENCH.BROADCAST($in,2)", $false),
        @('Vec<Vec<f64>> through Q', "=BENCH.VECVEC($in,2)", $false),
        @('XlMatrix through K%', "=BENCH.MATRIX($in,2)", $false),
        @('Excel SUM', "=SUM($in)", $false),
        @('sum, Vec<Vec<f64>> through Q', "=BENCH.VECVECSUM($in)", $false),
        @('sum, XlMatrix through K%', "=BENCH.MATRIXSUM($in)", $false)
    )
    $expected = $sheet.Evaluate("SUM($in*2+1)")
    $sum = $sheet.Evaluate("SUM($in)")
    foreach ($parallel in $true, $false) {
        $app.MultiThreadedCalculation.Enabled = $parallel
        $table = foreach ($variant in $variants) {
            $name, $formula, $fill = $variant
            if ($fill) { $filled.Formula2 = $formula }
            elseif ($formula) { $corner.Formula2 = $formula }
            1..3 | ForEach-Object { $app.CalculateFull() }
            $times = foreach ($run in 1..$Runs) {
                $watch = [System.Diagnostics.Stopwatch]::StartNew()
                $app.CalculateFull()
                $watch.Elapsed.TotalMilliseconds
            }
            if ($formula) {
                $got = $app.WorksheetFunction.Sum($filled)
                $want = $(if ($formula -match 'SUM') { $sum } else { $expected })
                if ([Math]::Abs($got - $want) -gt 1e-6 * [Math]::Abs($want)) { throw "$name gives $got, not $want" }
            }
            [void]$filled.ClearContents()
            $sorted = @($times | Sort-Object)
            [pscustomobject]@{
                Path   = $name
                Median = '{0:n2}' -f $sorted[[int][Math]::Floor($sorted.Count / 2)]
                Min    = '{0:n2}' -f $sorted[0]
                Max    = '{0:n2}' -f $sorted[-1]
            }
        }
        Write-Host $(if ($parallel) { "--- $threads threads" } else { '--- one thread' })
        $table | Format-Table -AutoSize | Out-String | Write-Host
    }
}
finally {
    $app = $null; $sheet = $null; $first = $null; $data = $null; $corner = $null; $filled = $null
    Stop-ExcelSession $session
    Remove-Item -LiteralPath $xll -ErrorAction SilentlyContinue
}
