<#
.SYNOPSIS
    Tests the hello add-in in real Excel through COM. Works on Windows PowerShell 5.1.
.DESCRIPTION
    Starts its own Excel process, registers the XLL, evaluates formulas and
    compares the results. Prints a table and, as the last line, a JSON summary.
    Exit code 0 only if every check passed.
    With -Formula, tests another add-in: one formula that returns a number.
.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File tests\excel-e2e\run.ps1 -XllPath dist\win-x64\xllforge-hello.xll
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$XllPath,
    [string]$Formula,
    [double]$Expected,
    [switch]$Visible
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '..\excel-common.ps1')

# Error cells arrive through COM as Int32 HRESULTs: 0x800A0000 + the CVErr code.
$ErrDiv0 = -2146826281   # CVErr(2007), #DIV/0!
$ErrValue = -2146826273  # CVErr(2015), #VALUE!
$ErrNum = -2146826252    # CVErr(2036), #NUM!
$ErrNA = -2146826246     # CVErr(2042), #N/A

# Cell is where the formula goes. Expected maps cells to values; an Int32 is an
# error code, because worksheet numbers always arrive as Double.
$cases = @(
    @{ Cell = 'A1'; Formula = '=XF.ADD(2,3)'; Expected = @(, @('A1', 5.0)) }
    @{ Cell = 'A2'; Formula = '=XF.HELLO("Rust")'; Expected = @(, @('A2', 'Hello, Rust!')) }
    @{ Cell = 'A3'; Formula = '=XF.SAFEDIV(1,0)'; Expected = @(, @('A3', $ErrDiv0)) }
    @{ Cell = 'A4'; Formula = '=XF.SAFEDIV(6,3)'; Expected = @(, @('A4', 2.0)) }
    @{ Cell = 'A5'; Formula = '=XF.SUM({1,2;3,4})'; Expected = @(, @('A5', 10.0)) }
    @{ Cell = 'C1'; Formula = '=XF.SEQ(3)'; Expected = @(@('C1', 1.0), @('C2', 2.0), @('C3', 3.0)) }
    @{ Cell = 'A6'; Formula = '=XF.DEFAULT(5)'; Expected = @(, @('A6', 15.0)) }
    @{ Cell = 'A7'; Formula = '=XF.DEFAULT(5,2)'; Expected = @(, @('A7', 7.0)) }
    @{ Cell = 'A8'; Formula = '=XF.PANIC()'; Expected = @(, @('A8', $ErrValue)) }
    # Excel must still be alive and calculating after the panic.
    @{ Cell = 'A9'; Formula = '=XF.ADD(A1,A8*0+1)'; Expected = @(, @('A9', $ErrValue)) }
    @{ Cell = 'A10'; Formula = '=XF.ADD(20,22)'; Expected = @(, @('A10', 42.0)) }

    # Blocks of numbers (K%).
    @{ Cell = 'A11'; Formula = '=XF.MSUM(M1:N2)'; Expected = @(, @('A11', 10.0)) }
    @{ Cell = 'A12'; Formula = '=XF.MSUM(M2)'; Expected = @(, @('A12', 3.0)) }
    @{ Cell = 'A13'; Formula = '=XF.MSUM(M1:O2)'; Expected = @(, @('A13', 10.0)) }   # O is empty
    @{ Cell = 'A14'; Formula = '=XF.MSUM(M1:N3)'; Expected = @(, @('A14', $ErrValue)) }   # M3 is text
    @{ Cell = 'A15'; Formula = '=XF.MSUM(M4:N4)'; Expected = @(, @('A15', $ErrValue)) }   # M4 is #N/A
    @{ Cell = 'A16'; Formula = '=XF.MSUM(XF.SCALE(XF.SCALE(M1:N2,2),XF.MSUM(XF.SCALE(M1:N2,10))))'
        Expected = @(, @('A16', 2000.0)) }
    @{ Cell = 'E1'; Formula = '=XF.SCALE(M1:N2,10)'
        Expected = @(@('E1', 10.0), @('F1', 20.0), @('E2', 30.0), @('F2', 40.0)) }
    @{ Cell = 'E4'; Formula = '=XF.SCALE(M2,10)'; Expected = @(, @('E4', 30.0)) }
    @{ Cell = 'E6'; Formula = '=XF.SCALE({1E307,1},1E10)'; Expected = @(@('E6', $ErrNum), @('F6', 1e10)) }

    # One call for a whole range, with errors per cell.
    @{ Cell = 'H1'; Formula = '=XF.RATIO(M1:N2,M6:N7)'
        Expected = @(@('H1', 0.5), @('I1', $ErrDiv0), @('H2', 1.5), @('I2', $ErrDiv0)) }
    @{ Cell = 'H4'; Formula = '=XF.RATIO(M2:N4,2)'
        Expected = @(@('H4', 1.5), @('I4', 2.0), @('H5', $ErrValue), @('I5', 2.5), @('H6', $ErrNA), @('I6', 3.0)) }
    @{ Cell = 'H8'; Formula = '=XF.RATIO(6,M1:M2)'; Expected = @(@('H8', 6.0), @('H9', 2.0)) }
    @{ Cell = 'A17'; Formula = '=XF.RATIO(6,3)'; Expected = @(, @('A17', 2.0)) }
    @{ Cell = 'A18'; Formula = '=XF.RATIO(M1:N2,M1:M2)'; Expected = @(, @('A18', $ErrValue)) }

    # 100,000 cells. The checks compare every cell with Excel's own result.
    @{ Cell = 'EA1'; Formula = '=XF.SCALE(AA1:DV1000,2)'; Expected = @(@('EA1', 2054.0), @('HV1000', 2000252.0)) }
    @{ Cell = 'IA1'; Formula = '=XF.RATIO(AA1:DV1000,4)'; Expected = @(, @('IA1', 256.75)) }
    @{ Cell = 'A20'; Formula = '=SUM(ABS(EA1#-AA1:DV1000*2))'; Expected = @(, @('A20', 0.0)) }
    @{ Cell = 'A21'; Formula = '=SUM(ABS(IA1#-AA1:DV1000/4))'; Expected = @(, @('A21', 0.0)) }
    @{ Cell = 'A22'; Formula = '=XF.MSUM(AA1:DV1000)-SUM(AA1:DV1000)'; Expected = @(, @('A22', 0.0)) }
    @{ Cell = 'A23'; Formula = '=ROWS(EA1#)*1000+COLUMNS(EA1#)'; Expected = @(, @('A23', 1000100.0)) }
)

if ($Formula) { $cases = @(@{ Cell = 'A1'; Formula = $Formula; Expected = @(, @('A1', $Expected)) }) }

# Input for the range functions.
function Set-Inputs($Sheet) {
    # N7 and column O stay empty.
    $inputs = 'M1=1', 'N1=2', 'M2=3', 'N2=4', 'M3=text', 'N3=5', 'M4==NA()', 'N4=6', 'M6=2', 'N6=0', 'M7=2'
    foreach ($entry in $inputs) {
        [string]$cell, [string]$content = $entry -split '=', 2
        $Sheet.Range($cell).Formula2 = $content
    }
    $Sheet.Range('AA1:DV1000').Formula2 = '=ROW()*1000+COLUMN()'
}

function Format-Value($Value) {
    if ($null -eq $Value) { return '(empty)' }
    if ($Value -is [int]) { return "error $($Value + 2146828288)" }
    return [System.Convert]::ToString($Value, [System.Globalization.CultureInfo]::InvariantCulture)
}

function Test-Equal($Expected, $Actual) {
    if ($null -eq $Actual) { return $false }
    if ($Expected.GetType() -ne $Actual.GetType()) { return $false }
    if ($Expected -is [double]) { return [Math]::Abs($Expected - $Actual) -lt 1e-9 }
    return $Expected -ceq $Actual
}

$results = New-Object System.Collections.ArrayList
$summary = [ordered]@{
    ok = $false; passed = 0; failed = 0; excelVersion = $null; excelBitness = $null; xll = $XllPath; error = $null
}
$session = $null
$sheet = $null

try {
    $xll = (Resolve-Path -LiteralPath $XllPath).ProviderPath
    $summary.xll = $xll

    $session = Start-ExcelSession -Visible:$Visible
    $summary.excelVersion = $session.Version
    $summary.excelBitness = $session.Bitness
    $sheet = $session.App.Workbooks.Add().Worksheets.Item(1)
    Import-Xll $session $xll

    if (-not $Formula) { Set-Inputs $sheet }
    foreach ($case in $cases) {
        $case.Error = $null
        try { $sheet.Range($case.Cell).Formula2 = $case.Formula }
        catch { $case.Error = "cannot set formula: $($_.Exception.Message)" }
    }
    $session.App.CalculateFullRebuild()

    foreach ($case in $cases) {
        foreach ($check in $case.Expected) {
            $actualText = $case.Error
            $pass = $false
            if (-not $actualText) {
                try {
                    $cell = $sheet.Range($check[0])
                    $actual = $cell.Value2
                    $pass = Test-Equal $check[1] $actual
                    $actualText = "$(Format-Value $actual) [$($cell.Text)]"
                }
                catch { $actualText = "cannot read cell: $($_.Exception.Message)" }
            }
            [void]$results.Add([pscustomobject]@{
                Result   = $(if ($pass) { 'PASS' } else { 'FAIL' })
                Cell     = $check[0]
                Formula  = $case.Formula
                Expected = Format-Value $check[1]
                Actual   = $actualText
            })
        }
    }
}
catch {
    $summary.error = $_.Exception.Message
}
finally {
    $cell = $null; $sheet = $null
    Stop-ExcelSession $session
}

$results | Format-Table -AutoSize | Out-String -Width 200 | Write-Host
$summary.passed = @($results | Where-Object { $_.Result -eq 'PASS' }).Count
$summary.failed = @($results | Where-Object { $_.Result -eq 'FAIL' }).Count
$summary.ok = ($null -eq $summary.error) -and ($summary.failed -eq 0) -and ($summary.passed -gt 0)
if ($summary.error) { Write-Host "ERROR: $($summary.error)" }
Write-Output ($summary | ConvertTo-Json -Compress)
if ($summary.ok) { exit 0 } else { exit 1 }
