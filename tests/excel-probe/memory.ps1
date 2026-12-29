<#
.SYNOPSIS
    Records the private memory of Excel over many recalculations, with failing or healthy
    cells of the hello add-in, or without any add-in. docs/TESTING.md has the findings.
.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File tests\excel-probe\memory.ps1 -XllPath dist\win-x64\xllforge-hello.xll -Kind failing -Recalculations 10000
#>
[CmdletBinding()]
param(
    [string]$XllPath,
    [Parameter(Mandatory = $true)][ValidateSet('failing', 'healthy', 'excel')][string]$Kind,
    [int]$Cells = 20000,
    [int]$Recalculations = 200,
    [int]$SampleEvery = 5
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '..\excel-common.ps1')

$session = $null; $app = $null; $sheet = $null
try {
    $session = Start-ExcelSession
    $app = $session.App
    $sheet = $app.Workbooks.Add().Worksheets.Item(1)
    if ($Kind -ne 'excel') { Import-Xll $session (Resolve-Path -LiteralPath $XllPath).ProviderPath }
    $app.Calculation = -4135   # manual
    $app.ScreenUpdating = $false
    $sheet.Range("P1:P$Cells").Formula2 = switch ($Kind) {
        'failing' { '=XF.HEAD(ROW()+1000)' }
        'healthy' { '=XF.HEAD(ROW()/1000000)' }
        'excel' { '=SQRT(-ROW())' }
    }
    $samples = New-Object System.Collections.ArrayList
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    for ($i = 1; $i -le $Recalculations; $i++) {
        $app.CalculateFull()
        if ($i % $SampleEvery -eq 0) { [void]$samples.Add((Get-PrivateMB $session)) }
    }
    $ms = [Math]::Round($watch.Elapsed.TotalMilliseconds / $Recalculations, 1)
    Write-Host "$Kind, $Cells cells, $Recalculations recalculations, $ms ms each, a sample every $SampleEvery"
    Write-Host 'tenth of the run: minimum, median, maximum in MB'
    $tenth = [int][Math]::Floor($samples.Count / 10)
    for ($part = 0; $part -lt 10; $part++) {
        $sorted = @($samples.GetRange($part * $tenth, $tenth) | Sort-Object)
        Write-Host ('{0,3}: {1} {2} {3}' -f ($part + 1), $sorted[0], $sorted[[int][Math]::Floor($tenth / 2)], $sorted[-1])
    }
    $steps = for ($i = 1; $i -lt $samples.Count; $i++) { [Math]::Round([Math]::Abs($samples[$i] - $samples[$i - 1]), 1) }
    $large = @($steps | Where-Object { $_ -ge 1 } | Group-Object | Sort-Object Count -Descending | Select-Object -First 6)
    Write-Host "steps of 1 MB or more: $(($large | ForEach-Object { "$($_.Count) x $($_.Name)" }) -join ', ')"
}
finally {
    $app = $null; $sheet = $null
    Stop-ExcelSession $session
}
