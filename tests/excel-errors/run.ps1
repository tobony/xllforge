<#
.SYNOPSIS
    Tests the error log of the hello add-in in real Excel: order, threads, memory,
    renamed workbooks and debug output.
.DESCRIPTION
    Exit code 0 only if every check passed.
.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File tests\excel-errors\run.ps1 -XllPath dist\win-x64\xllforge-hello.xll
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$XllPath,
    # Failing cells, recalculated this many times.
    [int]$Cells = 20000,
    [int]$Recalculations = 200,
    [double]$LimitMB = 10
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '..\excel-common.ps1')

# Receives what processes pass to OutputDebugString, like DebugView.
Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.IO.MemoryMappedFiles;
using System.Text;
using System.Threading;

public sealed class DebugListener : IDisposable {
    readonly MemoryMappedFile buffer = MemoryMappedFile.CreateNew("DBWIN_BUFFER", 4096);
    readonly EventWaitHandle ready = new EventWaitHandle(false, EventResetMode.AutoReset, "DBWIN_BUFFER_READY");
    readonly EventWaitHandle data = new EventWaitHandle(false, EventResetMode.AutoReset, "DBWIN_DATA_READY");
    readonly Thread thread;
    volatile bool stop;
    readonly List<string> lines = new List<string>();

    public DebugListener() {
        thread = new Thread(Run);
        thread.IsBackground = true;
        thread.Start();
    }

    void Run() {
        using (var view = buffer.CreateViewAccessor()) {
            var bytes = new byte[4092];
            ready.Set();
            while (!stop) {
                if (!data.WaitOne(100)) continue;
                int process = view.ReadInt32(0);
                view.ReadArray(4, bytes, 0, bytes.Length);
                int end = Array.IndexOf(bytes, (byte)0);
                string text = Encoding.Default.GetString(bytes, 0, end < 0 ? bytes.Length : end);
                lock (lines) lines.Add(process + " " + text.TrimEnd());
                ready.Set();
            }
        }
    }

    public string[] Lines() { lock (lines) return lines.ToArray(); }

    public void Dispose() {
        stop = true;
        thread.Join();
        buffer.Dispose(); ready.Dispose(); data.Dispose();
    }
}
'@

$script:failed = 0
function Check([string]$Name, [bool]$Ok, $Detail) {
    if (-not $Ok) { $script:failed++ }
    Write-Host ("{0}  {1}  [{2}]" -f $(if ($Ok) { 'PASS' } else { 'FAIL' }), $Name, $Detail)
}

function Get-Median([double[]]$Values) {
    $sorted = @($Values | Sort-Object)
    return $sorted[[int][Math]::Floor($sorted.Count / 2)]
}

$session = $null
$sheet = $null; $book = $null; $log = $null; $app = $null; $listener = $null
$saved = Join-Path $env:TEMP "xllforge errors $PID.xlsx"
try {
    $xll = (Resolve-Path -LiteralPath $XllPath).ProviderPath
    $session = Start-ExcelSession
    $app = $session.App
    $book = $app.Workbooks.Add()
    $sheet = $book.Worksheets.Item(1)
    Import-Xll $session $xll

    Write-Host '--- after an edit, without F9'
    $sheet.Range('D1').Formula2 = '=XF.LASTERROR()'
    $sheet.Range('D2').Formula2 = '=XF.LASTERROR(B1)'
    $sheet.Range('F1').Formula2 = '=XF.ERRORS(3)'
    $sheet.Range('B1').Formula2 = '=XF.HEAD(A1)'
    $sheet.Range('A1').Value2 = 150
    $want = "XF.HEAD, [$($book.Name)]$($sheet.Name)!B1: pressure 150 MPa is outside 0..100"
    Check 'LASTERROR(cell) is current' ($sheet.Range('D2').Value2 -ceq $want) $sheet.Range('D2').Value2
    Write-Host "      LASTERROR(): $($sheet.Range('D1').Value2)"
    Write-Host "      ERRORS(3):   $($sheet.Range('J1').Value2)"
    $sheet.Range('A1').Value2 = 151
    $want = $want.Replace('150', '151')
    Check 'LASTERROR(cell) follows the edit' ($sheet.Range('D2').Value2 -ceq $want) $sheet.Range('D2').Value2
    Write-Host "      LASTERROR(): $($sheet.Range('D1').Value2)"
    Write-Host "      ERRORS(3):   $($sheet.Range('J1').Value2)"
    $app.Calculate()
    Check 'LASTERROR() after F9' ($sheet.Range('D1').Value2 -ceq $want) $sheet.Range('D1').Value2
    Check 'ERRORS after F9' ($sheet.Range('J1').Value2 -ceq 'pressure 151 MPa is outside 0..100') $sheet.Range('J1').Value2
    $age = [Math]::Abs(((Get-Date) - [datetime]::ParseExact($sheet.Range('F1').Value2, 'yyyy-MM-dd HH:mm:ss.fff',
        [Globalization.CultureInfo]::InvariantCulture)).TotalSeconds)
    Check 'ERRORS shows local time' ($age -lt 60) $sheet.Range('F1').Value2
    $sheet.Range('A1').Value2 = 10
    Check 'LASTERROR(cell) is empty once repaired' ($sheet.Range('D2').Value2 -ceq '') $sheet.Range('D2').Value2

    Write-Host '--- renamed sheet and workbook'
    $sheet.Range('A1').Value2 = 152
    $sheet.Name = "Bob's data"
    $book.SaveAs($saved)
    $app.Calculate()
    $text = $sheet.Range('D2').Value2
    Check 'LASTERROR(cell) still finds the entry' ($text -like '*152 MPa*') $text

    Write-Host '--- callers that are not cells'
    [void]$app.Run('XF.HEAD', 160)
    $app.Calculate()
    $text = $sheet.Range('D1').Value2
    Check 'Application.Run has no cell' ($text -ceq 'XF.HEAD: pressure 160 MPa is outside 0..100') $text
    $sheet.Range('L1:M2').FormulaArray = '=XF.HEAD(161)'
    $app.Calculate()
    $text = $sheet.Range('D1').Value2
    Check 'array formula' ($text -like "*Bob's data!L1:M2: pressure 161*") $text
    [void]$sheet.Range('L1:M2').Clear()

    Write-Host "--- $Cells failing cells, $Recalculations recalculations"
    $sheet.Range('A1').Value2 = 10
    $app.Calculation = -4135   # manual
    $app.ScreenUpdating = $false
    $log = $book.Worksheets.Add()
    $sheet.Range("P1:P$Cells").Formula2 = '=XF.HEAD(ROW()+1000)'
    $log.Range('A1').Formula2 = '=XF.ERRORS(1000)'
    $log.Range("H1:H100").Formula2 = "=XF.LASTERROR('Bob''s data'!P1)"
    Write-Host "threads: $($app.MultiThreadedCalculation.ThreadCount)"
    $samples = New-Object System.Collections.ArrayList
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    for ($i = 1; $i -le $Recalculations; $i++) {
        $app.CalculateFull()
        if ($i % 5 -eq 0) { [void]$samples.Add((Get-PrivateMB $session)) }
    }
    $ms = [Math]::Round($watch.Elapsed.TotalMilliseconds / $Recalculations, 1)
    $quarter = [int][Math]::Floor($samples.Count / 4)
    $early = Get-Median $samples.GetRange($quarter, $quarter)
    $late = Get-Median $samples.GetRange($samples.Count - $quarter, $quarter)
    Write-Host "      MB: $($samples -join ' ')"
    Check 'memory is stable' (($late - $early) -le $LimitMB) "second quarter $early MB, last $late MB, $ms ms per recalculation"
    $app.Calculate()
    $rows = $log.Range('A1:E1000').Value2
    $ordered = $true; $right = $true; $distinct = @{}; $newer = $null
    for ($r = 1; $r -le 1000; $r++) {
        $time = $rows[$r, 1]
        if ($newer -and [string]::CompareOrdinal($time, $newer) -gt 0) { $ordered = $false }
        $newer = $time
        # The message must belong to the cell: P<n> fails with n + 1000.
        $n = [int]($rows[$r, 3] -replace '^.*!P', '')
        if ($rows[$r, 5] -cne "pressure $($n + 1000) MPa is outside 0..100" -or $rows[$r, 4] -cne '#NUM!') { $right = $false }
        $distinct[$n] = 1
    }
    Check '1000 entries, newest first' $ordered "$($rows[1, 1]) to $($rows[1000, 1])"
    Check 'message, cell and error belong together' $right "$($rows[1, 3]): $($rows[1, 5])"
    Check 'entries come from different cells' ($distinct.Count -gt 900) $distinct.Count
    Check 'Excel still calculates' ($sheet.Evaluate('XF.ADD(2,3)') -eq 5) 'XF.ADD'

    [void]$log.Cells.Clear()
    foreach ($kind in 'failing', 'healthy', 'failing', 'healthy') {
        $offset = if ($kind -eq 'failing') { 1000 } else { 0 }
        $sheet.Range("P1:P$Cells").Formula2 = "=XF.HEAD(ROW()/1000000+$offset)"
        $app.CalculateFull()
        $watch.Restart()
        for ($i = 0; $i -lt 50; $i++) { $app.CalculateFull() }
        Write-Host "      $kind cells: $([Math]::Round($watch.Elapsed.TotalMilliseconds / 50, 1)) ms per recalculation"
    }

    Write-Host '--- debug output'
    $listener = New-Object DebugListener
    [void]$app.Run('XF.HEAD', 170)
    Start-Sleep -Milliseconds 300
    $line = $listener.Lines() | Where-Object { $_ -like "$($session.Process.Id) xllforge: *" } | Select-Object -Last 1
    Check 'entry reaches a listener' ($line -like '*xllforge: #NUM! XF.HEAD: pressure 170 MPa is outside 0..100') $line
}
catch {
    Check 'script' $false "$($_.Exception.Message) $($_.InvocationInfo.PositionMessage)"
}
finally {
    if ($listener) { $listener.Dispose() }
    $sheet = $null; $book = $null; $log = $null; $app = $null
    Stop-ExcelSession $session
    Remove-Item -LiteralPath $saved -ErrorAction SilentlyContinue
}
if ($script:failed -eq 0) { Write-Host 'ERRORS: PASS'; exit 0 }
Write-Host 'ERRORS: FAIL'
exit 1
