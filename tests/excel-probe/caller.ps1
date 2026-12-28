<#
.SYNOPSIS
    Measures xlfCaller, xlSheetNm and reference arguments. The findings are in docs/ABI-NOTES.md.
.DESCRIPTION
    Build the probe first:
    cargo build --release -p xllforge --example caller_probe --target x86_64-pc-windows-msvc
#>
[CmdletBinding()]
param([string]$Dll = 'target\x86_64-pc-windows-msvc\release\examples\caller_probe.dll')

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '..\excel-common.ps1')

function Show([string]$Name, [string]$Cell, [string]$Formula) {
    $sheet.Range($Cell).Formula2 = $Formula
    Write-Host ("{0,-28} {1,-34} {2}" -f $Name, "$Cell $Formula", $sheet.Range($Cell).Text)
    $sheet.Range($Cell).Clear() | Out-Null
}

$session = $null
try {
    $xll = Join-Path $env:TEMP "caller_probe_$PID.xll"
    Copy-Item -LiteralPath $Dll -Destination $xll
    $session = Start-ExcelSession
    $app = $session.App
    Import-Xll $session $xll
    $book = $app.Workbooks.Add()
    $sheet = $book.Worksheets.Item(1)
    $other = $book.Worksheets.Add()
    $other.Name = "Bob's data"
    $other.Range('B2').Value2 = 7
    # The sheet with the formulas is not the active one, to tell them apart.
    $other.Activate()

    Write-Host '--- functions without arguments'
    foreach ($f in 'P.ZERO', 'P.ZERO.NUMBER', 'P.TWICE.FIRST') { Show 'no argument' 'B3' "=$f()" }

    Write-Host '--- caller'
    foreach ($f in 'P.WHO', 'P.WHO.SAFE', 'P.WHO.MACRO') { Show 'one cell' 'B3' "=$f()" }
    Show 'K% argument' 'B3' '=P.WHO.BLOCK(1)'
    Show 'spilled' 'B3' '=P.WHO.SAFE()&{1;2}'
    $sheet.Range('D1:E2').FormulaArray = '=P.WHO.SAFE()'
    Write-Host "array formula D1:E2          $($sheet.Range('E2').Text)"
    $sheet.Range('D1:E2').Clear() | Out-Null
    $home1 = $sheet; $sheet = $other
    Show 'other sheet' 'C4' '=P.WHO.SAFE()'
    $sheet = $home1
    Write-Host "Evaluate                     $($sheet.Evaluate('P.WHO.SAFE()'))"
    Write-Host "Application.Run              $($app.Run('P.WHO.SAFE'))"
    [void]$book.Names.Add('who', '=P.WHO.SAFE()')
    Show 'defined name' 'B5' '=who'

    Write-Host '--- references'
    $sheet.Range('A1').Value2 = 1; $sheet.Range('A2').Formula2 = '=1/0'
    foreach ($f in 'P.REF', 'P.REF.SAFE', 'P.REF.VOLATILE', 'P.REF.VOLATILE.SAFE') {
        Show 'same sheet' 'B3' "=$f(A1:A2)"
        Show 'other sheet' 'B3' "=$f('Bob''s data'!B2)"
    }
    Show 'two areas' 'B3' '=P.REF((A1,A2))'
    Show 'omitted' 'B3' '=P.REF()'
    Show 'value' 'B3' '=P.REF(5)'
    Show 'spill reference' 'B3' '=P.REF(A1#)'

    Write-Host '--- order: a function that reads a cell which is calculated later'
    foreach ($f in 'P.REF', 'P.REF.SAFE', 'P.REF.VOLATILE', 'P.REF.VOLATILE.SAFE') {
        $sheet.Range('A10').Value2 = 5
        $sheet.Range('B10').Formula2 = "=$f(C10)"
        $sheet.Range('C10').Formula2 = '=P.SLOW(D10)'
        $sheet.Range('D10').Formula2 = '=P.SLOW(A10)'
        $sheet.Range('A10').Value2 = -5
        Write-Host "$f after an edit      $($sheet.Range('B10').Text)"
        $app.CalculateFullRebuild()
        Write-Host "$f after a rebuild    $($sheet.Range('B10').Text)"
    }

    Write-Host '--- cost'
    Show 'one call' 'B3' '=P.COST()'
    $sheet.Range('A20:A27').Formula2 = '=P.COST()'
    $app.CalculateFull()
    foreach ($row in 20..27) { Write-Host "  8 at a time: $($sheet.Range("A$row").Text)" }
}
finally {
    $sheet = $null; $home1 = $null; $other = $null; $book = $null; $app = $null
    Stop-ExcelSession $session
    Remove-Item -LiteralPath $xll -ErrorAction SilentlyContinue
}
