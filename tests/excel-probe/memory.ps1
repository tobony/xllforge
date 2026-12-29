<#
.SYNOPSIS
    Records the private memory of Excel over many recalculations of one formula, with or
    without an add-in. docs/TESTING.md has the findings.
.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File tests\excel-probe\memory.ps1 -XllPath dist\win-x64\xllforge-hello.xll -Formula '=XF.HEAD(ROW()+1000)' -Recalculations 10000
#>
[CmdletBinding()]
param(
    [string]$XllPath,
    [Parameter(Mandatory = $true)][string]$Formula,
    [int]$Cells = 20000,
    [int]$Recalculations = 200,
    [int]$SampleEvery = 5,
    [switch]$OneThread,
    # A formula for the first cells of a second sheet. It can refer to the others as Sheet1!P1.
    [string]$Extra = '',
    [int]$ExtraCells = 1,
    # For scalar_probe: 1 (ended) and 2 (canceled) register an empty handler for the event.
    [string]$Events = '',
    # Measure again after Excel had nothing to do for this many seconds.
    [int]$Idle = 0
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '..\excel-common.ps1')

$session = $null; $app = $null; $sheet = $null
$eventFile = Join-Path $env:TEMP 'xllforge_scalar_probe_events.txt'
try {
    if ($Events) { Set-Content -LiteralPath $eventFile -Value $Events -Encoding Ascii }
    $session = Start-ExcelSession
    $app = $session.App
    $sheet = $app.Workbooks.Add().Worksheets.Item(1)
    if ($XllPath) { Import-Xll $session (Resolve-Path -LiteralPath $XllPath).ProviderPath }
    $app.MultiThreadedCalculation.Enabled = -not $OneThread
    $app.Calculation = -4135   # manual
    $app.ScreenUpdating = $false
    $sheet.Range("P1:P$Cells").Formula2 = $Formula
    if ($Extra) { $app.ActiveWorkbook.Worksheets.Add().Range("H1:H$ExtraCells").Formula2 = $Extra }
    $samples = New-Object System.Collections.ArrayList
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    for ($i = 1; $i -le $Recalculations; $i++) {
        $app.CalculateFull()
        if ($i % $SampleEvery -eq 0) { [void]$samples.Add((Get-PrivateMB $session)) }
    }
    $ms = [Math]::Round($watch.Elapsed.TotalMilliseconds / $Recalculations, 1)
    if ($Events) { Write-Host "empty handlers for the events $Events" }
    if ($Extra) { Write-Host "$ExtraCells x $Extra" }
    Write-Host "$Formula$(if ($OneThread) { ', one thread' }), $Cells cells, $Recalculations recalculations, $ms ms each, a sample every $SampleEvery"
    Write-Host 'tenth of the run: minimum, median, maximum in MB'
    $kb = ($samples[-1] - $samples[[int]($samples.Count / 5)]) * 1024 / ($Recalculations * 0.8)
    Write-Host "from the first fifth to the end: $([Math]::Round($kb, 2)) KB for each recalculation"
    $tenth = [int][Math]::Floor($samples.Count / 10)
    for ($part = 0; $part -lt 10; $part++) {
        $sorted = @($samples.GetRange($part * $tenth, $tenth) | Sort-Object)
        Write-Host ('{0,3}: {1} {2} {3}' -f ($part + 1), $sorted[0], $sorted[[int][Math]::Floor($tenth / 2)], $sorted[-1])
    }
    $steps = for ($i = 1; $i -lt $samples.Count; $i++) { [Math]::Round([Math]::Abs($samples[$i] - $samples[$i - 1]), 1) }
    $large = @($steps | Where-Object { $_ -ge 1 } | Group-Object | Sort-Object Count -Descending | Select-Object -First 6)
    if ($Idle) {
        $before = Get-PrivateMB $session
        Start-Sleep $Idle
        Write-Host "after $Idle s without work: $before -> $(Get-PrivateMB $session) MB"
    }
    Write-Host "steps of 1 MB or more: $(($large | ForEach-Object { "$($_.Count) x $($_.Name)" }) -join ', ')"
}
finally {
    $app = $null; $sheet = $null
    Stop-ExcelSession $session
    Remove-Item -LiteralPath $eventFile -ErrorAction SilentlyContinue
}
