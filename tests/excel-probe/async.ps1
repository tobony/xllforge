<#
.SYNOPSIS
    Measures asynchronous functions and calculation events. The findings are in docs/ASYNC.md.
.DESCRIPTION
    Build the probe first:
    cargo build --release -p xllforge --example async_probe --target x86_64-pc-windows-msvc
    The sections after 'typed' use the keyboard. Leave mouse and keyboard alone meanwhile.
#>
[CmdletBinding()]
param(
    [string]$Dll = 'target\x86_64-pc-windows-msvc\release\examples\async_probe.dll',
    [string[]]$Only
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '..\excel-common.ps1')
. (Join-Path $PSScriptRoot '..\intellisense-e2e\desktop.ps1')
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
$log = Join-Path $env:TEMP 'xllforge-async-probe.log'
Remove-Item -LiteralPath $log -ErrorAction SilentlyContinue
$script:read = 0

function Show-Log([int]$First = 40) {
    if (-not (Test-Path -LiteralPath $log)) { return }
    $lines = @(Get-Content -LiteralPath $log -Encoding UTF8)
    $new = @($lines | Select-Object -Skip $script:read)
    $script:read = $lines.Count
    $new | Select-Object -First $First | ForEach-Object { Write-Host "    log $_" }
    if ($new.Count -gt $First) { Write-Host "    log ... $($new.Count - $First) more" }
}

function Section([string]$Name, [scriptblock]$Block) {
    if ($Only -and $Only -notcontains $Name) { return }
    Write-Host "--- $Name"
    $sheet.Cells.Clear() | Out-Null
    try { & $Block } catch { Write-Host "    FAILED: $($_.Exception.Message)" }
    Start-Sleep -Milliseconds 100
    Show-Log
}

# Runs an action and says how long it took and what the cells show.
function Step([string]$Name, [scriptblock]$Action, [string[]]$Cells) {
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    & $Action | Out-Null
    $ms = $watch.ElapsedMilliseconds
    $state = $app.CalculationState
    $texts = foreach ($cell in $Cells) { "$cell=$($sheet.Range($cell).Text)" }
    Write-Host ("  {0,-34} {1,5} ms, state {2}, {3}" -f $Name, $ms, $state, ($texts -join ' '))
}

$session = $null
$watchdog = $null
try {
    $xll = Join-Path $env:TEMP "async_probe_$PID.xll"
    Copy-Item -LiteralPath $Dll -Destination $xll
    $session = Start-ExcelSession -Visible
    $app = $session.App
    $watchdog = Start-Watchdog $session 400
    $sheet = $app.Workbooks.Add().Worksheets.Item(1)
    Import-Xll $session $xll
    Show-Log

    Section 'one' {
        Step 'enter A.SLOW(1,1500)' { $sheet.Range('A1').Formula2 = '=A.SLOW(1,1500)' } 'A1'
        Start-Sleep -Milliseconds 500
        Step 'after 0.5 s' { } 'A1'
        Start-Sleep -Milliseconds 1500
        Step 'after 2 s' { } 'A1'
        Step 'enter A.FIRST(5)' { $sheet.Range('A2').Formula2 = '=A.FIRST(5)' } 'A2'
        Start-Sleep -Milliseconds 300
        Step 'later' { } 'A2'
    }
    Section 'responsive' {
        Step 'enter A.SAFE(1,2000)' { $sheet.Range('A1').Formula2 = '=A.SAFE(1,2000)' } 'A1'
        Step 'enter B1 =1+1' { $sheet.Range('B1').Formula2 = '=1+1' } 'A1', 'B1'
        Step 'enter C1 =A1+1' { $sheet.Range('C1').Formula2 = '=A1+1' } 'A1', 'B1', 'C1'
        Step 'evaluate SUM(1,2)' { $script:sum = $app.Evaluate('SUM(1,2)') } 'A1'
        Start-Sleep -Milliseconds 2500
        Step 'later' { } 'A1', 'B1', 'C1'
    }
    Section 'recalculate' {
        $sheet.Range('A1').Formula2 = '=A.SAFE(1,300)'
        $sheet.Range('A2').Formula2 = '=A1+A.SAFE(2,300)'
        Start-Sleep -Milliseconds 1500
        Show-Log
        Step 'CalculateFull' { $app.CalculateFull() } 'A1', 'A2'
        Step 'at once' { } 'A1', 'A2'
        Start-Sleep -Milliseconds 1000
        Step 'after 1 s' { } 'A1', 'A2'
        Step 'CalculateUntilAsyncQueriesDone' { $app.CalculateFull(); $app.CalculateUntilAsyncQueriesDone() } 'A1', 'A2'
        Start-Sleep -Milliseconds 1000
        Step 'Evaluate' { $script:e = $sheet.Evaluate('A.SAFE(3,300)') } 'A1'
        Write-Host "    Evaluate gave $($script:e)"
        try { Step 'Application.Run' { $script:e = $app.Run('A.SAFE', 4, 300) } 'A1'; Write-Host "    Run gave $($script:e)" }
        catch { Write-Host "    Run failed: $($_.Exception.Message)" }
    }
    Section 'kinds' {
        foreach ($k in 0..3 + 5) { $sheet.Range("A$(1 + 4 * $k)").Formula2 = "=A.KIND($k)" }
        $sheet.Range('F1').Formula2 = '=SUM(A.KIND(4))'
        $sheet.Range('G1').Formula2 = '=A.NOW(7)'
        $sheet.Range('H1').Formula2 = '=A.NOW(1)+A.NOW(2)*10'
        $sheet.Range('I1').Formula2 = '=A.TWICE(9)'
        Start-Sleep -Milliseconds 800
        Step 'values' { } 'A1', 'A5', 'B6', 'A9', 'A13', 'A21', 'F1', 'G1', 'H1', 'I1'
    }
    Section 'nested' {
        $sheet.Range('A1').Formula2 = '=A.SAFE(A.SAFE(1,200)+A.SAFE(2,200),200)'
        $sheet.Range('A3').Formula2 = '=IF(A.SAFE(1,100)=1,A.SAFE(5,100),A.SAFE(6,100))'
        Start-Sleep -Milliseconds 1500
        Step 'values' { } 'A1', 'A3'
    }
    Section 'edit while pending' {
        $sheet.Range('A1').Value2 = 1
        $sheet.Range('B1').Formula2 = '=A.SAFE(A1,1500)'
        Start-Sleep -Milliseconds 200
        Step 'A1 = 2' { $sheet.Range('A1').Value2 = 2 } 'B1'
        Start-Sleep -Milliseconds 200
        Step 'A1 = 3' { $sheet.Range('A1').Value2 = 3 } 'B1'
        Start-Sleep -Milliseconds 2500
        Step 'later' { } 'B1'
        $sheet.Range('B1').Formula2 = '=A.SAFE(A1,1000)'
        Start-Sleep -Milliseconds 100
        Step 'clear B1' { $sheet.Range('B1').Clear() } 'B1'
        Start-Sleep -Milliseconds 1500
    }
    Section 'many' {
        $sheet.Range('A1:A1000').Formula2 = '=A.SAFE(ROW(),500)'
        Start-Sleep -Milliseconds 3000
        Write-Host "    sum $($app.WorksheetFunction.Sum($sheet.Range('A1:A1000')))"
    }
    Section 'calls' {
        $sheet.Range('A1').Formula2 = '=A.CALLS(8)'
        Start-Sleep -Milliseconds 800
        Step 'value' { } 'A1'
    }
    Section 'busy' {
        # A blocking function next to an asynchronous one that finishes first.
        $sheet.Range('A1:A2').Formula2 = '=IF(ROW()=1,A.SAFE(1,100),A.BUSY(800))'
        Start-Sleep -Milliseconds 1200
        Step 'values' { } 'A1', 'A2'
    }
    # From here on like a user: calls through COM wait until a calculation has finished.
    $id = $session.Process.Id
    [XllForge.Desktop]::Activate($app.Hwnd, $id)
    function Send-Keys([string]$Text) { foreach ($c in $Text.ToCharArray()) { [XllForge.Desktop]::Type($id, "$c") }; [XllForge.Desktop]::Key($id, 13) }
    # Formulas in A1:A<n> that take the time in Z1 when F9 is pressed.
    function Start-Pending([int]$Count, [int]$Milliseconds) {
        $app.Calculation = -4135   # manual
        $sheet.Range('Z1').Value2 = 1
        $sheet.Range("A1:A$Count").Formula2 = '=A.SAFE(ROW(),$Z$1)'
        Start-Sleep -Milliseconds 300
        $sheet.Range('Z1').Value2 = $Milliseconds
        $sheet.Range('D1').Select() | Out-Null
        Start-Sleep -Milliseconds 200
        Show-Log 0
        [XllForge.Desktop]::Key($id, 0x78)
        Start-Sleep -Milliseconds 300
    }
    Section 'typed' {
        $sheet.Range('A1').Select() | Out-Null
        Send-Keys '=A.SAFE(1,3000)'
        foreach ($i in 1..12) {
            Step "poll $i" { $script:sum = $app.Evaluate('SUM(1,2)') } 'A1'
            Start-Sleep -Milliseconds 300
        }
        Show-Log
        Send-Keys '=A.SAFE(2,2000)'
        Start-Sleep -Milliseconds 300
        Send-Keys '5'
        Step 'typed 5' { } 'A2', 'A3'
        Start-Sleep -Milliseconds 300
        Step 'later' { } 'A2', 'A3'
        Start-Sleep -Milliseconds 2500
        Step 'later' { } 'A2', 'A3'
    }
    # Without COM, which would wait: what the user sees, and whether the window answers.
    # UI Automation reads the cells through the window.
    $hwnd = $app.Hwnd
    $root = [System.Windows.Automation.AutomationElement]::FromHandle([IntPtr]$hwnd)
    function Read-Cell([string]$Name) {
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        $condition = New-Object System.Windows.Automation.PropertyCondition ([System.Windows.Automation.AutomationElement]::AutomationIdProperty, $Name)
        $cell = $root.FindFirst('Descendants', $condition)
        if ($null -eq $cell) { return "$Name not found" }
        $value = $cell.GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern).Current.Value
        return "$Name='$value' ($($watch.ElapsedMilliseconds) ms)"
    }
    function Show-Window([string]$Name) {
        Write-Host "  $($Name): window answers in $([XllForge.Desktop]::Ping($hwnd, 500)) ms, $(Read-Cell 'A1') $(Read-Cell 'A3')"
    }
    Section 'window' {
        Start-Pending 3 2500
        foreach ($i in 1..4) { Show-Window "F9 $i"; Start-Sleep -Milliseconds 300 }
        Start-Sleep -Milliseconds 2000
        Show-Window 'done'
        $app.Calculation = -4105   # automatic
        $sheet.Range('Z1').Select() | Out-Null
        Start-Sleep -Milliseconds 200
        Send-Keys '2600'
        Start-Sleep -Milliseconds 300
        foreach ($i in 1..4) { Show-Window "after an edit $i"; Start-Sleep -Milliseconds 300 }
        Start-Sleep -Milliseconds 2000
        Show-Window 'done'
    }
    Section 'screen' {
        $picture = Join-Path $env:TEMP "async_probe_$PID.png"
        $window = [XllForge.Desktop]::Find($id, 'XLMAIN')
        Start-Pending 12 4000
        Write-Host "  F9: $(Read-Window $window $picture)"
        Start-Sleep -Milliseconds 4500
        Write-Host "  done: $(Read-Window $window $picture)"
        $app.Calculation = -4135
        $sheet.Range('Z1').Value2 = 4000
        $app.Calculation = -4105
        Start-Sleep -Milliseconds 300
        $app.Calculation = -4135
        $sheet.Range('B1:B12').Formula2 = '=IF($Z$1>4000,A.SAFE(ROW(),$Z$1),"idle")'
        $app.Calculation = -4105
        $sheet.Range('Z1').Select() | Out-Null
        Send-Keys '4001'
        Start-Sleep -Milliseconds 1000
        Write-Host "  edit: $(Read-Window $window $picture)"
        [XllForge.Desktop]::Escape($id)
        Start-Sleep -Milliseconds 500
        Write-Host "  canceled: $(Read-Window $window $picture)"
        Remove-Item -LiteralPath $picture
    }
    Section 'blocking function' {
        # The same wait in an ordinary function, for comparison.
        foreach ($function in 'A.BUSY($Z$1)', 'A.SAFE(1,$Z$1)') {
            $app.Calculation = -4135
            $sheet.Range('Z1').Value2 = 1
            $sheet.Range('A1:A64').Formula2 = "=$function"
            $sheet.Range('Z1').Value2 = 1000
            $sheet.Range('D1').Select() | Out-Null
            Start-Sleep -Milliseconds 200
            [XllForge.Desktop]::Key($id, 0x78)
            Start-Sleep -Milliseconds 300
            $watch = [System.Diagnostics.Stopwatch]::StartNew()
            [XllForge.Desktop]::Escape($id)
            while ($app.CalculationState -eq 1) { }
            Write-Host "  $($function): Excel answers $($watch.ElapsedMilliseconds) ms after Esc, state $($app.CalculationState)"
            Start-Sleep -Milliseconds 1500
            Show-Log 0
        }
    }
    Section 'abort' {
        foreach ($function in 'A.ABORT', 'A.ABORT.MAIN') {
            foreach ($count in 1, 16) {
                $app.Calculation = -4135
                $sheet.Cells.Clear() | Out-Null
                $sheet.Range('Z1').Value2 = 1
                $sheet.Range("A1:A$count").Formula2 = "=$function(`$Z`$1)"
                $sheet.Range('Z1').Value2 = 1500
                $sheet.Range('D1').Select() | Out-Null
                Start-Sleep -Milliseconds 200
                Show-Log 0
                [XllForge.Desktop]::Key($id, 0x78)
                Start-Sleep -Milliseconds 400
                $watch = [System.Diagnostics.Stopwatch]::StartNew()
                [XllForge.Desktop]::Escape($id)
                $state = $app.CalculationState
                Write-Host "  $function x $($count): Excel stops $($watch.ElapsedMilliseconds) ms after Esc"
                Show-Log
            }
        }
    }
    Section 'interrupt' {
        foreach ($mode in 'manual', 'automatic') {
            foreach ($key in 'letter', '7', 'Down', 'Esc') {
                $app.Calculation = -4135
                $sheet.Range('Z1').Value2 = 1
                $sheet.Range('A1').Formula2 = '=A.SAFE(1,$Z$1)'
                if ($mode -eq 'automatic') { $app.Calculation = -4105 }
                $sheet.Range('Z1').Select() | Out-Null
                Start-Sleep -Milliseconds 200
                if ($mode -eq 'automatic') { Send-Keys '2000' }
                else { $sheet.Range('Z1').Value2 = 2000; [XllForge.Desktop]::Key($id, 0x78) }
                Start-Sleep -Milliseconds 500
                Show-Log 0
                switch ($key) {
                    'letter' { [XllForge.Desktop]::Type($id, 'x') }
                    '7' { [XllForge.Desktop]::Key($id, 0x37) }
                    'Down' { [XllForge.Desktop]::Key($id, 0x28) }
                    'Esc' { [XllForge.Desktop]::Escape($id) }
                }
                Start-Sleep -Milliseconds 400
                Write-Host "  $mode, $($key): $(Read-Cell 'A1')"
                Show-Log
                Start-Sleep -Milliseconds 1800
                Show-Log
                [XllForge.Desktop]::Escape($id)
                Start-Sleep -Milliseconds 2600
                Show-Log 0
            }
        }
    }
    Section 'pending' {
        Start-Pending 3 2000
        Step 'pending' { } 'A1', 'A3'
        Step 'read a property' { $script:n = $app.ActiveSheet.Name } 'A1'
        Step 'evaluate' { $script:sum = $sheet.Evaluate('SUM(1,2)') } 'A1'
        Step 'change D1' { $sheet.Range('D1').Value2 = 9 } 'A1', 'D1'
        Start-Sleep -Milliseconds 2300
        Step 'later' { } 'A1', 'A3'
    }
    Section 'escape' {
        Start-Pending 3 2000
        [XllForge.Desktop]::Escape($id)
        Start-Sleep -Milliseconds 300
        Step 'after Esc' { } 'A1', 'A3'
        Show-Log
        Start-Sleep -Milliseconds 2300
        Step 'later' { } 'A1', 'A3'
        [XllForge.Desktop]::Key($id, 0x78)
        Start-Sleep -Milliseconds 2500
        Step 'after F9' { } 'A1', 'A3'
    }
    Section 'edit' {
        Start-Pending 3 2000
        Send-Keys '7'
        Step 'typed 7' { } 'A1', 'D1'
        Show-Log
        Start-Sleep -Milliseconds 2500
        Step 'later' { } 'A1', 'A3', 'D1'
        [XllForge.Desktop]::Key($id, 0x78)
        Start-Sleep -Milliseconds 2500
        Step 'after F9' { } 'A1', 'A3'
    }
    Section 'close workbook' {
        $first = $sheet
        $extra = $app.Workbooks.Add()
        $sheet = $extra.Worksheets.Item(1)
        Start-Pending 20 1500
        Show-Log 4
        Step 'close' { $extra.Close($false); $script:sheet = $first; Set-Variable sheet $first -Scope 1 } @()
        $sheet = $first
        Start-Sleep -Milliseconds 2000
        Step 'after' { } 'A1'
    }
    Section 'unregister event' {
        # Numbers as xlEventRegister gave them.
        $numbers = @(Get-Content -LiteralPath $log | Select-String ': status 0 type \S+ (?:Int|Num)\((\d+)' | ForEach-Object { $_.Matches[0].Groups[1].Value })
        Write-Host "    event numbers $numbers"
        $sheet.Range('A1').Formula2 = "=A.EVENTS($(if ($numbers) { $numbers[0] } else { 1 }))"
        Step 'answer' { } 'A1'
        $sheet.Range('A2').Formula2 = '=A.SAFE(2,50)'
        Start-Sleep -Milliseconds 500
    }
    Section 'unload while pending' {
        Start-Pending 5 1500
        Show-Log 8
        Step 'UNREGISTER' { $app.ExecuteExcel4Macro("UNREGISTER(""$xll"")") } 'A1'
        Start-Sleep -Milliseconds 2000
        Show-Log
        Step 'recalculate after unload' { $sheet.Range('C1').Formula2 = '=1+1'; $app.CalculateFull() } 'A1', 'C1'
        Start-Sleep -Milliseconds 300
        Step 'load again' { Import-Xll $session $xll } 'A1'
        $sheet.Range('A7').Formula2 = '=A.SAFE(7,50)'
        Start-Sleep -Milliseconds 500
        Step 'value' { } 'A1', 'A7'
    }
    Section 'never' {
        $app.Calculation = -4105
        $sheet.Range('A1').Select() | Out-Null
        Send-Keys '=A.NEVER(1)'
        Start-Sleep -Milliseconds 500
        [XllForge.Desktop]::Escape($id)
        Start-Sleep -Milliseconds 500
        Step 'after Esc' { } 'A1', 'A2'
        Step 'enter C1' { $sheet.Range('C1').Formula2 = '=2+2' } 'A1', 'C1'
    }
}
finally {
    if ($watchdog) { Stop-Process -Id $watchdog.Id -ErrorAction SilentlyContinue }
    $sheet = $null; $extra = $null; $app = $null
    Stop-ExcelSession $session
    if ($session) { Write-Host "exit code $($session.Process.ExitCode)" }
    Show-Log
    Remove-Item -LiteralPath $xll, $log -ErrorAction SilentlyContinue
}
