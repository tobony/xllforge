<#
.SYNOPSIS
    Measures in real Excel what each part of a call for one cell costs, and when Excel
    copies an XLOPER12 result. docs/PERF.md and docs/ABI-NOTES.md have the findings.
.DESCRIPTION
    Build the probe first:
    cargo build --release -p xllforge --example scalar_probe --target x86_64-pc-windows-msvc
    The variants take turns, so that a disturbance hits all of them.
#>
[CmdletBinding()]
param(
    [string]$Dll = 'target\x86_64-pc-windows-msvc\release\examples\scalar_probe.dll',
    [int]$Rows = 1000,
    [int]$Columns = 100,
    [int]$Runs = 25
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '..\excel-common.ps1')

$session = $null
$xll = Join-Path $env:TEMP "xllforge_scalar_probe_$PID.xll"
try {
    Copy-Item -LiteralPath $Dll -Destination $xll
    $session = Start-ExcelSession
    $app = $session.App
    $app.ScreenUpdating = $false
    $book = $app.Workbooks.Add()
    $sheet = $book.Worksheets.Item(1)
    Import-Xll $session $xll
    $app.Calculation = -4135   # manual
    $data = $sheet.Range($sheet.Cells.Item(1, 1), $sheet.Cells.Item($Rows, $Columns))
    $data.Formula2 = '=ROW()+COLUMN()/1000'
    $app.CalculateFull()
    $data.Value2 = $data.Value2
    $expected = $sheet.Evaluate("SUM($($data.Address())*2+1)")
    $filled = $sheet.Cells.Item(1, $Columns + 2).Resize($Rows, $Columns)

    # Function, whether it returns the right number.
    $variants = @(
        @('Excel', $true), @('S.B.BB', $true), @('S.B.BB.GUARD', $true), @('S.B.BB.ALLOC', $true),
        @('S.B.QQ', $true), @('S.Q.BB.CONST', $false), @('S.Q.BB.SLOT', $true),
        @('S.Q.BB.CALLBACK', $true), @('S.Q.BB.HEAP', $true), @('S.Q.QQ.CONST', $false),
        @('S.Q.QQ.SLOT', $true), @('S.Q.QQ.HEAP', $true), @('S.Q.QQ.FREEFN', $true),
        @('S.FRAMEWORK', $true), @('S.B.BB.MAIN', $true), @('S.Q.QQ.SLOT.MAIN', $true)
    )
    $mtc = $app.MultiThreadedCalculation
    $all = $mtc.ThreadCount
    Write-Host "$($Rows * $Columns) cells, median ms of $Runs full recalculations, $all or 1 threads"
    $times = @{}
    foreach ($round in 1..5) {
        foreach ($variant in $variants) {
            $name, $right = $variant
            $filled.Formula2 = if ($name -eq 'Excel') { '=A1*2+1' } else { "=$name(A1,2)" }
            foreach ($threads in $all, 1) {
                $mtc.Enabled = $threads -ne 1
                1..2 | ForEach-Object { $app.CalculateFull() }
                $key = "$name/$threads"
                if (-not $times.ContainsKey($key)) { $times[$key] = New-Object System.Collections.ArrayList }
                foreach ($run in 1..[Math]::Ceiling($Runs / 5)) {
                    $watch = [System.Diagnostics.Stopwatch]::StartNew()
                    $app.CalculateFull()
                    [void]$times[$key].Add($watch.Elapsed.TotalMilliseconds)
                }
            }
            if ($right) {
                $got = $app.WorksheetFunction.Sum($filled)
                if ([Math]::Abs($got - $expected) -gt 1e-6 * $expected) { throw "$name gives $got, not $expected" }
            }
        }
    }
    $table = foreach ($variant in $variants) {
        $row = [ordered]@{ Function = $variant[0] }
        foreach ($threads in $all, 1) {
            $sorted = @($times["$($variant[0])/$threads"] | Sort-Object)
            $row["$threads threads"] = '{0:n1}' -f $sorted[[int][Math]::Floor($sorted.Count / 2)]
            $row["min $threads"] = '{0:n1}' -f $sorted[0]
        }
        [pscustomobject]$row
    }
    $table | Format-Table -AutoSize | Out-String | Write-Host

    $mtc.Enabled = $true
    Write-Host '--- threads'
    foreach ($name in 'S.THREAD.B', 'S.THREAD.Q') {
        $filled.Formula2 = "=$name(A1)"
        $app.CalculateFull()
        $groups = @($filled.Value2 | Group-Object)
        Write-Host "$name ran on $($groups.Count) threads, cells on each: $(($groups | ForEach-Object { $_.Count }) -join ' ')"
    }
    foreach ($name in 'S.Q.BB.CALLBACK', 'S.Q.BB.HEAP') {
        $filled.Formula2 = "=$name(A1,2)"
        [void]$sheet.Evaluate('S.COUNT(1)')
        $app.CalculateFull()
        Write-Host "$name xlAutoFree12: $($sheet.Evaluate('S.COUNT(0)'))"
    }
    [void]$filled.Clear()

    Write-Host '--- when a result is copied: each call overwrites the previous result of its thread'
    $sheet.Range('A1').Value2 = 1; $sheet.Range('A2').Value2 = 2; $sheet.Range('A3').Value2 = 3
    $f = 'S.Q.BB.SLOT'; $q = 'S.Q.QQ.SLOT'
    # f(x) = 2x + 1 with k = 2
    $cases = @(
        @("=$f(A1,2)*100+$f(A2,2)", 305),
        @("=$q(A1,2)*100+$q(A2,2)", 305),
        @("=SUM($q(A1,2)*100,$q(A2,2)*10,$q(A3,2))", 357),
        @("=$q($q(A1,2),$q(A2,2))", 16),
        @("=$q($q($q(A1,2),$q(A2,2)),$q(A3,2))", 113),
        @("=LET(a,$q(A1,2),b,$q(A2,2),a*100+b)", 305),
        @("=IF($q(A1,2)=3,$q(A2,2),$q(A3,2))*10+$q(A1,2)", 53),
        @("=SUM($f(A1:A3,2)*{100;10;1})", 357),
        @("=SUM(MAP(A1:A3,LAMBDA(x,$q(x,2)))*{100;10;1})", 357),
        @("=CONCAT($q(A1,2),$q(A2,2),$q(A3,2))", '357'),
        @("=CHOOSE({1,2,3},$q(A1,2),$q(A2,2),$q(A3,2))", 3),
        @("=S.WHERE($q(A1,2),$q(A2,2))", '3 excel, 5 excel'),
        @("=S.WHERE($q(A1,2)+0,$q(A2,2))", '3 excel, 5 excel')
    )
    $cell = $filled.Cells.Item(1, 1)
    foreach ($case in $cases) {
        $cell.Formula2 = $case[0]
        $app.CalculateFull()
        $ok = if ("$($cell.Value2)" -ceq "$($case[1])") { 'ok   ' } else { 'WRONG' }
        Write-Host "$ok $($case[0]) gives $($cell.Value2), expected $($case[1])"
    }
    $run = $app.Run($q, 5, 2)
    Write-Host "Application.Run: $run, expected 11; Evaluate: $($sheet.Evaluate("$q(6,2)*100+$q(7,2)")), expected 1315"
}
finally {
    foreach ($name in 'app', 'sheet', 'book', 'data', 'filled', 'mtc', 'cell') { Set-Variable $name $null }
    Stop-ExcelSession $session
    Remove-Item -LiteralPath $xll -ErrorAction SilentlyContinue
}
