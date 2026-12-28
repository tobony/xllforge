<#
.SYNOPSIS
    Recalculates matrix functions of the hello add-in many times and checks that
    the memory of Excel stops growing.
.DESCRIPTION
    Exit code 0 only if the median private memory of the last quarter of the run is
    at most -LimitMB above that of the second quarter. One leaked result of the
    largest formula per recalculation would add more than 100 MB.
.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File tests\excel-soak\run.ps1 -XllPath dist\win-x64\xllforge-hello.xll
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$XllPath,
    [int]$Recalculations = 600,
    [double]$LimitMB = 10
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '..\excel-common.ps1')

function Get-Median([double[]]$Values) {
    $sorted = @($Values | Sort-Object)
    return $sorted[[int][Math]::Floor($sorted.Count / 2)]
}

$session = $null
$sheet = $null
$ok = $false
try {
    $xll = (Resolve-Path -LiteralPath $XllPath).ProviderPath
    $session = Start-ExcelSession
    $sheet = $session.App.Workbooks.Add().Worksheets.Item(1)
    Import-Xll $session $xll
    $session.App.Calculation = -4135   # manual
    $session.App.ScreenUpdating = $false
    $data = $sheet.Range('A1:CV1000')
    $data.Formula2 = '=ROW()*1000+COLUMN()'
    $data.Value2 = $data.Value2

    # Results of different sizes, so that threads replace their buffers.
    $formulas = @()
    foreach ($rows in 10, 100, 250, 500, 1000) {
        $formulas += "=XF.SCALE(A1:CV$rows,2)"
        $formulas += "=SUM(XF.SCALE(A1:CV$rows,3))"
        $formulas += "=XF.RATIO(A1:CV$rows,4)"
    }
    1..40 | ForEach-Object { $formulas += "=XF.SCALE(A1:C3,$_)" }
    $column = 105
    foreach ($formula in $formulas) {
        $sheet.Cells.Item(1, $column).Formula2 = $formula
        $column += 101
    }
    $threads = $session.App.MultiThreadedCalculation.ThreadCount
    Write-Host "$($formulas.Count) formulas, $threads calculation threads, $Recalculations full recalculations"

    $samples = New-Object System.Collections.ArrayList
    for ($i = 1; $i -le $Recalculations; $i++) {
        $session.App.CalculateFull()
        if ($i % 10 -eq 0) { [void]$samples.Add((Get-PrivateMB $session)) }
        if ($i -eq 1 -or $i % 50 -eq 0) { Write-Host "after $($i): $(Get-PrivateMB $session) MB private" }
    }
    $quarter = [int][Math]::Floor($samples.Count / 4)
    $early = Get-Median $samples.GetRange($quarter, $quarter)
    $late = Get-Median $samples.GetRange($samples.Count - $quarter, $quarter)
    $wrong = $sheet.Evaluate('SUM(ABS(XF.SCALE(A1:CV1000,2)-A1:CV1000*2))')
    Write-Host "median of the second quarter $early MB, of the last quarter $late MB; wrong by $wrong"
    $ok = (($late - $early) -le $LimitMB) -and ($wrong -eq 0)
}
finally {
    $sheet = $null; $data = $null
    Stop-ExcelSession $session
}
if ($ok) { Write-Host 'SOAK: PASS'; exit 0 }
Write-Host 'SOAK: FAIL'
exit 1
