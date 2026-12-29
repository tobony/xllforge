<#
.SYNOPSIS
    Shows how Excel uses a real-time data server, for docs/RTD.md. Prints, does not judge.
.DESCRIPTION
    Build first:
    cargo build --release -p xllforge --features rtd --example rtd_check --target x86_64-pc-windows-msvc
#>
[CmdletBinding()]
param([string]$XllPath, [string[]]$Only)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '..\excel-common.ps1')
. (Join-Path $PSScriptRoot '..\excel-rtd-common.ps1')
$repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$work = Join-Path $env:TEMP "xllforge-rtd-probe-$PID"
[void](New-Item -ItemType Directory -Path $work)
if (-not $XllPath) { $XllPath = Join-Path $repo 'target\x86_64-pc-windows-msvc\release\examples\rtd_check.dll' }
$xll = Join-Path $work 'rtd_check.xll'
Copy-Item -LiteralPath $XllPath -Destination $xll

$original = Get-RtdThrottle
Write-Host "Interval in the registry: $(if ($null -eq $original) { 'none' } else { $original })"

# Runs one section in its own Excel and prints the trace.
function Section([string]$Name, [scriptblock]$Block) {
    if ($Only -and $Only -notcontains $Name) { return }
    Write-Host "===== $Name"
    Start-RtdTrace
    $s = Start-ExcelSession
    $dog = Start-Watchdog $s 120
    try {
        Write-Host "main thread $((Get-Process -Id $s.Process.Id).Threads[0].Id), default interval $($s.App.RTD.ThrottleInterval)"
        $s.App.RTD.ThrottleInterval = 200
        & $Block $s
    }
    catch { Write-Host "ERROR: $($_.Exception.Message)" }
    finally {
        Stop-ExcelSession $s
        if (-not $dog.HasExited) { $dog.Kill() }
        Write-Host "exit code $($s.Process.ExitCode), registry: $((Get-RtdRegistration) -join ' ')"
        Restore-RtdThrottle $original
        $trace = @(Get-RtdTrace)
        $trace | Select-Object -First 70 | ForEach-Object { Write-Host "  $_" }
        if ($trace.Count -gt 70) { Write-Host "  ... $($trace.Count) lines, the last:"; $trace | Select-Object -Last 15 | ForEach-Object { Write-Host "  $_" } }
        Stop-RtdTrace
    }
}

function Show($Sheet, [string[]]$Cells) {
    Write-Host ('  ' + (($Cells | ForEach-Object { "$_=$($Sheet.Range($_).Text)" }) -join '  '))
}

try {
    Section 'basic' {
        param($s)
        $sheet = $s.App.Workbooks.Add().Worksheets.Item(1)
        Import-Xll $s $xll
        Write-Host "registry: $((Get-RtdRegistration) -join ' ')"
        $sheet.Range('A1').Formula2 = '=R.TICK("a",100)'
        Show $sheet 'A1'
        Start-Sleep -Milliseconds 1500
        Show $sheet 'A1'
        $sheet.Range('A2').Formula2 = '=R.TICK("a",100)'
        $sheet.Range('A3').Formula2 = '=R.TICK("A",100)'
        Start-Sleep -Milliseconds 700
        Show $sheet 'A1', 'A2', 'A3'
        $sheet.Range('A1').ClearContents() | Out-Null
        Start-Sleep -Milliseconds 700
        $sheet.Range('A2:A3').ClearContents() | Out-Null
        Start-Sleep -Milliseconds 1000
        $sheet.Range('A1').Formula2 = '=R.TICK("b",100)'
        Start-Sleep -Milliseconds 700
        Show $sheet 'A1'
    }
    Section 'values' {
        param($s)
        $sheet = $s.App.Workbooks.Add().Worksheets.Item(1)
        Import-Xll $s $xll
        $row = 1
        foreach ($kind in 'number', 'true', 'whole', 'unicode', 'error', 'empty', 'nan', 'array', 'none', 'fail', 'panic',
            'thread-panic', 'text:0', 'text:255', 'text:256', 'text:1000', 'text:32767') {
            $sheet.Range("A$row").Formula2 = "=R.KIND(""$kind"")"
            $sheet.Range("B$row").Formula2 = "=R.LASTERROR(A$row)"
            $sheet.Range("C$row").Formula2 = "=TYPE(A$row)&"" ""&IFERROR(LEN(A$row),"""")"
            $row++
        }
        $sheet.Range('A30').Formula2 = '=R.THREADSAFE()'
        $sheet.Range('B30').Formula2 = '=R.LASTERROR(A30)'
        $sheet.Range('A31').Formula2 = '=R.SEVERAL(3,100)'
        $sheet.Range('A36').Formula2 = '=RTD("xllforge.xllforge",,"kind","number")'
        $sheet.Range('A37').Formula2 = '=RTD("xllforge.xllforge",,"tick",5,100)'
        $sheet.Range('F1:G2').FormulaArray = '=R.TICK("array",100)'
        $sheet.Range('A38').Formula2 = '=R.TICK(REPT("t",300),100)'
        $sheet.Range('B38').Formula2 = '=R.LASTERROR(A38)'
        $sheet.Range('A39').Formula2 = '=TYPE(REPT("x",256)&"")'
        Start-Sleep -Milliseconds 1500
        $s.App.Calculate()
        for ($i = 1; $i -lt $row; $i++) {
            $text = $sheet.Range("A$i").Text
            Write-Host "  $($sheet.Range("A$i").Formula2) -> $($text.Substring(0, [Math]::Min(20, $text.Length))) | $($sheet.Range("C$i").Text) | $($sheet.Range("B$i").Text)"
        }
        Show $sheet 'A30', 'B30', 'A31', 'A32', 'A33', 'A36', 'A37', 'F1', 'G2', 'A38', 'B38', 'A39'
    }
    Section 'unload' {
        param($s)
        $sheet = $s.App.Workbooks.Add().Worksheets.Item(1)
        Import-Xll $s $xll
        $sheet.Range('A1').Formula2 = '=R.TICK("a",50)'
        Start-Sleep -Milliseconds 700
        Show $sheet 'A1'
        $result = $s.App.ExecuteExcel4Macro('UNREGISTER("' + $xll + '")')
        Write-Host "unregister: $result"
        $loaded = @((Get-Process -Id $s.Process.Id).Modules | Where-Object { $_.FileName -eq $xll }).Count
        Write-Host "still loaded: $loaded, registry: $((Get-RtdRegistration) -join ' ')"
        Start-Sleep -Milliseconds 1000
        Show $sheet 'A1'
        Import-Xll $s $xll
        $s.App.CalculateFull()
        Start-Sleep -Milliseconds 1000
        Show $sheet 'A1'
    }
    Section 'reopen' {
        param($s)
        $file = Join-Path $work 'saved.xlsx'
        $book = $s.App.Workbooks.Add()
        $sheet = $book.Worksheets.Item(1)
        Import-Xll $s $xll
        $sheet.Range('A1').Formula2 = '=R.TICK("saved",100)'
        Start-Sleep -Milliseconds 1200
        Show $sheet 'A1'
        $book.SaveAs($file, 51)
        $book.Close($false)
        Start-Sleep -Milliseconds 800
        Write-Host 'open again'
        $book = $s.App.Workbooks.Open($file)
        $sheet = $book.Worksheets.Item(1)
        Show $sheet 'A1'
        Start-Sleep -Milliseconds 1500
        Show $sheet 'A1'
    }
    Section 'reopen-new' {
        param($s)
        $file = Join-Path $work 'saved.xlsx'
        Import-Xll $s $xll
        $book = $s.App.Workbooks.Open($file)
        $sheet = $book.Worksheets.Item(1)
        Show $sheet 'A1'
        Start-Sleep -Milliseconds 1500
        Show $sheet 'A1'
    }
    Section 'reopen-late' {
        param($s)
        $book = $s.App.Workbooks.Open((Join-Path $work 'saved.xlsx'))
        $sheet = $book.Worksheets.Item(1)
        Show $sheet 'A1'
        Import-Xll $s $xll
        Start-Sleep -Milliseconds 1000
        Show $sheet 'A1'
        $s.App.CalculateFull()
        Start-Sleep -Milliseconds 1000
        Show $sheet 'A1'
    }
    Section 'quit' {
        param($s)
        $sheet = $s.App.Workbooks.Add().Worksheets.Item(1)
        Import-Xll $s $xll
        $sheet.Range('A1').Formula2 = '=R.TICK("a",50)'
        $sheet.Range('A2').Formula2 = '=R.FAST("f")'
        Start-Sleep -Milliseconds 1000
        Show $sheet 'A1', 'A2'
    }
}
finally {
    Restore-RtdThrottle $original
    Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
    Write-Host "Afterwards: interval $(Get-RtdThrottle), registry: $((Get-RtdRegistration) -join ' ')"
}
