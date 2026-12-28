<#
.SYNOPSIS
    Measures how Excel treats FP12 (K%) values. The findings are in docs/ABI-NOTES.md.
.DESCRIPTION
    Build the probe first:
    cargo build --release -p xllforge --example fp12_probe --target x86_64-pc-windows-msvc
#>
[CmdletBinding()]
param(
    [string]$Dll = 'target\x86_64-pc-windows-msvc\release\examples\fp12_probe.dll',
    # Also returns impossible dimensions, which crashes Excel.
    [switch]$InvalidHeaders
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '..\excel-common.ps1')

function Show([string]$Name, [string]$Cell, [string]$Formula) {
    $sheet.Range($Cell).Formula2 = $Formula
    $value = $sheet.Range($Cell).Value2
    if ($value -is [int]) { $value = $sheet.Range($Cell).Text }
    Write-Host ("{0,-30} {1,-52} {2}" -f $Name, $Formula, $value)
}

function Count-Wrong([string]$Address, [double]$Expected) {
    $wrong = 0
    foreach ($v in $sheet.Range($Address).Value2) { if ($v -ne $Expected) { $wrong++ } }
    return $wrong
}

$session = $null
try {
    $xll = Join-Path $env:TEMP "fp12_probe_$PID.xll"
    Copy-Item -LiteralPath $Dll -Destination $xll
    $session = Start-ExcelSession
    Import-Xll $session $xll
    $sheet = $session.App.Workbooks.Add().Worksheets.Item(1)

    # A1:B2 numbers; D1 empty; E1 text; F1 numeric text; G1 TRUE; H1 error; I1 number
    $sheet.Range('A1').Value2 = 1; $sheet.Range('B1').Value2 = 2
    $sheet.Range('A2').Value2 = 3; $sheet.Range('B2').Value2 = 4
    $sheet.Range('E1').Value2 = 'text'
    $sheet.Range('F1').NumberFormat = '@'; $sheet.Range('F1').Value2 = '5'
    $sheet.Range('G1').Value2 = $true
    $sheet.Range('H1').Formula2 = '=NA()'
    $sheet.Range('I1').Value2 = 9

    Write-Host '--- arguments'
    Show 'numbers' 'K1' '=P.INFO(A1:B2)'
    Show 'one cell' 'K1' '=P.INFO(A1)'
    Show 'literal' 'K1' '=P.INFO(5)'
    Show 'literal text number' 'K1' '=P.INFO("5")'
    Show 'array literal' 'K1' '=P.INFO({1,2;3,4})'
    Show 'empty cell' 'K1' '=P.INFO(D1)'
    Show 'range with empty cell' 'K1' '=P.INFO(C1:D2)'
    Show 'numbers and empty' 'K1' '=P.INFO(A1:C2)'
    Show 'text' 'K1' '=P.INFO(E1)'
    Show 'range with text' 'K1' '=P.INFO(D1:E1)'
    Show 'text number cell' 'K1' '=P.INFO(F1)'
    Show 'range with text number' 'K1' '=P.INFO(F1:F2)'
    Show 'TRUE' 'K1' '=P.INFO(G1)'
    Show 'range with TRUE' 'K1' '=P.INFO(G1:G2)'
    Show 'error' 'K1' '=P.INFO(H1)'
    Show 'range with error' 'K1' '=P.INFO(H1:I1)'
    Show 'array with #DIV/0!' 'K1' '=P.INFO({1,#DIV/0!})'
    Show 'omitted' 'K1' '=P.INFO()'
    Show 'two areas' 'K1' '=P.INFO((A1:A2,B1:B2))'
    Show 'whole column' 'K1' '=P.INFO(A:A)'
    Show 'two whole columns' 'K1' '=P.INFO(A:B)'
    Show 'calls that reached the add-in' 'K1' '=P.STATS(1)'

    Write-Host '--- results'
    Show 'null pointer' 'A5' '=P.ODD(0)'
    Show '1x1 NaN' 'A5' '=P.ODD(8)'
    Show 'NaN, infinities, -0, denormal' 'A5' '=P.ODD(1)'
    Write-Host ('    cells: ' + ((1..6 | ForEach-Object { $sheet.Cells.Item(5, $_).Text }) -join ' | '))
    Show 'ISERROR per cell' 'A5' '=TEXTJOIN(",",FALSE,IFERROR(P.ODD(1),"error"))'
    $sheet.Range('A5').Clear() | Out-Null
    $other = $session.App.Workbooks.Item(1).Worksheets.Add()
    $sheet1 = $sheet; $sheet = $other
    Show 'full column' 'A1' '=P.ODD(5)'
    Write-Host ('    last cell: ' + $sheet.Range('A1048576').Text)
    $sheet.Range('A1').Clear() | Out-Null

    Write-Host '--- lifetime'
    $sheet = $sheet1
    Show 'nested' 'K1' '=P.INFO(P.RET(A1:B2,10))'
    Show 'two results, one thread' 'K1' '=P.TWO(P.RET(A1:B2,10),P.RET(A1:B2,20))'
    Show 'three levels' 'K1' '=P.INFO(P.RET(P.RET(P.RET(A1:B2,1),1),1))'
    Show 'sum of two results' 'K1' '=SUM(P.RET(A1:B2,10)+P.RET(A1:B2,20))'
    Show 'LET keeps a result' 'K1' '=LET(x,P.RET(A1:B2,10),y,P.RET(A1:B2,20),SUM(x)*1000+SUM(y))'
    $other.Range('A1:CV1000').Value2 = 1
    $other.Range('DA1').Formula2 = '=P.RET(A1:CV1000,1)'
    $other.Range('HA1').Formula2 = '=P.RET(A1:CV1000,2)'
    $other.Range('LA1').Formula2 = '=P.RET(DA1#,1)'
    for ($i = 0; $i -lt 20; $i++) { $session.App.CalculateFull() }
    $sheet = $other
    Write-Host ("wrong cells after 20 recalculations: " +
        "$(Count-Wrong 'DA1:GV1000' 2) $(Count-Wrong 'HA1:KV1000' 3) $(Count-Wrong 'LA1:OV1000' 3)")
    $sheet.Cells.Clear() | Out-Null
    foreach ($ms in 0, 0.05, 0.2, 1, 5, 50) {
        $sheet.Range('A1').Formula2 = "=P.LATE($ms)"
        Start-Sleep -Milliseconds 200
        Write-Host "overwritten $ms ms after returning: $(Count-Wrong 'A1:CV1000' 1) of 100000 cells wrong"
        $sheet.Range('A1').Clear() | Out-Null
    }
    Show 'totals' 'A1' '=P.STATS(2)'
    Write-Host "threads: $($session.App.MultiThreadedCalculation.ThreadCount)"
    $sheet = $null; $sheet1 = $null; $other = $null
    Stop-ExcelSession $session
    $session = $null

    if ($InvalidHeaders) {
        Write-Host '--- invalid headers, one Excel each'
        $names = @{ 2 = '0x0'; 3 = '0x3'; 4 = '-1x1'; 6 = '1048577x1'; 7 = '1x16385' }
        foreach ($kind in $names.Keys | Sort-Object) {
            $session = Start-ExcelSession
            Import-Xll $session $xll
            $sheet = $session.App.Workbooks.Add().Worksheets.Item(1)
            try { Show $names[$kind] 'A1' "=P.ODD($kind)" }
            catch { Write-Host "$($names[$kind]): $($_.Exception.Message)" }
            $sheet = $null
            Stop-ExcelSession $session
            $session = $null
        }
    }
}
finally {
    $sheet = $null; $sheet1 = $null; $other = $null
    Stop-ExcelSession $session
    Remove-Item -LiteralPath $xll -ErrorAction SilentlyContinue
}
