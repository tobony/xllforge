<#
.SYNOPSIS
    Checks every cell of many multi-threaded recalculations of the hello add-in, with
    numbers, errors and texts side by side.
.DESCRIPTION
    Single results are returned in memory that each calculation thread uses again and
    again. If Excel read it too late, or threads shared it, cells would show the values
    of others. The inputs change each time, so an old value counts as wrong too.
    Exit code 0 only if no cell was wrong.
.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File tests\excel-stress\run.ps1 -XllPath dist\win-x64\xllforge-hello.xll
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$XllPath,
    [int]$Cells = 100000,
    [int]$Recalculations = 200
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '..\excel-common.ps1')

# The kind of a cell is its row number modulo 10, in the order of the formulas below.
Add-Type -TypeDefinition @'
using System;

public static class StressCheck {
    static object Expected(int n, double g) {
        switch (n % 10) {
            case 0: return (n + g) / 4;
            case 1: return -2146826281; // #DIV/0!
            case 2: return -2146826252; // #NUM!
            case 3: return -2146826273; // #VALUE!
            case 4: return -2146826246; // #N/A
            case 5: return (n + g) / 2 / (n / 0.5);
            case 6: return n / 4.0 * 1000 + (g + 10);
            case 7: return (n + g) / 8;
            case 8: return "Hello, " + (n + g) + "!";
            default: return (n + g) / 16;
        }
    }

    // The number of wrong cells, with the first one as a text.
    public static int Count(object[,] cells, double generation, out string first) {
        int wrong = 0;
        first = "";
        for (int n = 1; n <= cells.GetLength(0); n++) {
            object want = Expected(n, generation), got = cells[n, 1];
            bool same = want is double && got is double
                ? Math.Abs((double)got - (double)want) <= 1e-12 * Math.Abs((double)want)
                : want.Equals(got);
            if (!same && wrong++ == 0) first = "row " + n + ": " + got + " instead of " + want;
        }
        return wrong;
    }
}
'@

$formulas = @(
    'XF.SAFEDIV(A1+$C$1,4)',
    'XF.SAFEDIV(A1,0)',
    'XF.HEAD(A1+1000)',
    'XF.SAFEDIV("x",A1)',
    'XF.SAFEDIV(NA(),A1)',
    'XF.SAFEDIV(XF.SAFEDIV(A1+$C$1,2),XF.SAFEDIV(A1,0.5))',
    'XF.SAFEDIV(A1,4)*1000+XF.DEFAULT($C$1)',
    'IFERROR(XF.SAFEDIV(A1,0),XF.SAFEDIV(A1+$C$1,8))',
    'XF.HELLO(A1+$C$1)',
    'XF.RATIO(A1+$C$1,16)'
)

$session = $null; $app = $null; $sheet = $null; $results = $null
$ok = $false
try {
    $xll = (Resolve-Path -LiteralPath $XllPath).ProviderPath
    $session = Start-ExcelSession
    $app = $session.App
    $sheet = $app.Workbooks.Add().Worksheets.Item(1)
    Import-Xll $session $xll
    $app.Calculation = -4135   # manual
    $app.ScreenUpdating = $false
    $sheet.Range("A1:A$Cells").Formula2 = '=ROW()'
    $app.Calculate()
    $sheet.Range("A1:A$Cells").Value2 = $sheet.Range("A1:A$Cells").Value2
    # The first ten rows, copied down. Row 10 is kind 0.
    foreach ($row in 1..10) {
        $sheet.Range("B$row").Formula2 = '=' + $formulas[$row % 10].Replace('A1', "A$row")
    }
    [void]$sheet.Range('B1:B10').Copy($sheet.Range("B1:B$Cells"))
    $results = $sheet.Range("B1:B$Cells")

    $threads = $app.MultiThreadedCalculation.ThreadCount
    Write-Host "$Cells cells, $Recalculations full recalculations, $threads calculation threads"
    $wrong = 0; $bad = 0; $first = ''
    for ($i = 1; $i -le $Recalculations; $i++) {
        $sheet.Range('C1').Value2 = $i * 7
        $app.CalculateFull()
        $count = [StressCheck]::Count($results.Value2, $i * 7, [ref]$first)
        if ($count) {
            $wrong += $count
            if ($bad++ -lt 5) { Write-Host "recalculation $($i): $count wrong cells, $first" }
        }
    }
    Write-Host "$([long]$Cells * $Recalculations) results checked, $wrong wrong"
    # Proves that the comparison finds something.
    $sheet.Range('C1').Value2 = 0
    $app.CalculateFull()
    $stale = [StressCheck]::Count($results.Value2, 7, [ref]$first)
    Write-Host "compared with another input, $stale cells differ"
    $ok = $wrong -eq 0 -and $stale -ge $Cells / 2
}
finally {
    $app = $null; $sheet = $null; $results = $null
    Stop-ExcelSession $session
}
if ($ok) { Write-Host 'STRESS: PASS'; exit 0 }
Write-Host 'STRESS: FAIL'
exit 1
