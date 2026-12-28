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

# Error cells arrive through COM as Int32 HRESULTs: 0x800A0000 + the CVErr code.
$ErrDiv0 = -2146826281   # CVErr(2007), #DIV/0!
$ErrValue = -2146826273  # CVErr(2015), #VALUE!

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
)

if ($Formula) { $cases = @(@{ Cell = 'A1'; Formula = $Formula; Expected = @(, @('A1', $Expected)) }) }

function Get-PeBitness([string]$Path) {
    $stream = [System.IO.File]::Open($Path, 'Open', 'Read', 'ReadWrite')
    try {
        $reader = New-Object System.IO.BinaryReader($stream)
        $stream.Position = 0x3c
        $stream.Position = $reader.ReadInt32() + 4
        # 0x14c is x86; x64 and ARM64 Excel both load x64 add-ins.
        if ($reader.ReadUInt16() -eq 0x14c) { return 32 } else { return 64 }
    }
    finally { $stream.Dispose() }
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

Add-Type -Namespace XllForge -Name Native -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("user32.dll")]
public static extern uint GetWindowThreadProcessId(System.IntPtr window, out uint processId);
'@

$results = New-Object System.Collections.ArrayList
$summary = [ordered]@{
    ok = $false; passed = 0; failed = 0; excelVersion = $null; excelBitness = $null; xll = $XllPath; error = $null
}
$excel = $null
$workbooks = $null
$workbook = $null
$sheet = $null
$ownProcess = $null

try {
    $xll = (Resolve-Path -LiteralPath $XllPath).ProviderPath
    $summary.xll = $xll

    $before = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
    # New-Object always creates an instance; it never attaches to a running one.
    $excel = New-Object -ComObject Excel.Application
    [uint32]$excelPid = 0
    [void][XllForge.Native]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelPid)
    if ($excelPid -eq 0) { throw 'cannot determine the process id of the new Excel instance' }
    if ($before -contains [int]$excelPid) {
        # Not ours: drop the reference without quitting.
        [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
        $excel = $null
        throw "COM returned an Excel process that was already running (pid $excelPid); close it and retry"
    }
    $ownProcess = Get-Process -Id $excelPid
    [void]$ownProcess.Handle   # opened now, so the id cannot be reused before cleanup

    $excel.DisplayAlerts = $false
    $excel.Visible = [bool]$Visible
    $summary.excelVersion = "$($excel.Version).$($excel.Build)"
    $summary.excelBitness = Get-PeBitness (Join-Path $excel.Path 'EXCEL.EXE')
    Write-Host "Excel $($summary.excelVersion), $($summary.excelBitness)-bit, pid $excelPid"

    $xllBitness = Get-PeBitness $xll
    if ($xllBitness -ne $summary.excelBitness) {
        throw "the XLL is $xllBitness-bit but Excel is $($summary.excelBitness)-bit"
    }
    if (Get-Item -LiteralPath $xll -Stream 'Zone.Identifier' -ErrorAction SilentlyContinue) {
        throw "the XLL carries the mark of the web, so Excel blocks it; run Unblock-File '$xll'"
    }

    $workbooks = $excel.Workbooks
    $workbook = $workbooks.Add()
    $sheet = $workbook.Worksheets.Item(1)
    if (-not $excel.RegisterXLL($xll)) {
        throw 'RegisterXLL returned false: Excel did not load the add-in (blocked by policy, missing runtime DLL, or xlAutoOpen failed)'
    }

    foreach ($case in $cases) {
        $case.Error = $null
        try { $sheet.Range($case.Cell).Formula2 = $case.Formula }
        catch { $case.Error = "cannot set formula: $($_.Exception.Message)" }
    }
    $excel.CalculateFullRebuild()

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
    if ($null -ne $workbook) { try { $workbook.Close($false) } catch { } }
    if ($null -ne $excel) { try { $excel.Quit() } catch { } }
    foreach ($object in @($sheet, $workbook, $workbooks, $excel)) {
        if ($null -ne $object) {
            try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($object) } catch { }
        }
    }
    $cell = $null; $sheet = $null; $workbook = $null; $workbooks = $null; $excel = $null
    # Range objects created on the fly are released by the garbage collector.
    [GC]::Collect(); [GC]::WaitForPendingFinalizers(); [GC]::Collect()
    if ($null -ne $ownProcess -and -not $ownProcess.WaitForExit(10000)) {
        Write-Host "Excel (pid $($ownProcess.Id)) did not quit within 10 s; killing it"
        try { $ownProcess.Kill() } catch { }
    }
}

$results | Format-Table -AutoSize | Out-String -Width 200 | Write-Host
$summary.passed = @($results | Where-Object { $_.Result -eq 'PASS' }).Count
$summary.failed = @($results | Where-Object { $_.Result -eq 'FAIL' }).Count
$summary.ok = ($null -eq $summary.error) -and ($summary.failed -eq 0) -and ($summary.passed -gt 0)
if ($summary.error) { Write-Host "ERROR: $($summary.error)" }
Write-Output ($summary | ConvertTo-Json -Compress)
if ($summary.ok) { exit 0 } else { exit 1 }
