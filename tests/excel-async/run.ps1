<#
.SYNOPSIS
    Asynchronous functions in real Excel: results, load, keyboard interrupts, closing and
    unloading while calls are pending, and memory.
.DESCRIPTION
    Build the add-ins first:
        cargo xtask build --release --target x64
        cargo build --release -p xllforge --features async --example async_check --target x86_64-pc-windows-msvc
    Excel answers no other program while results are pending, so parts of this test press
    keys. Leave mouse and keyboard alone while it runs. It needs an unlocked desktop.
    Exit code 0 only if every check passed.
.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File tests\excel-async\run.ps1
#>
[CmdletBinding()]
param(
    [string]$XllPath = 'dist\win-x64\xllforge-hello.xll',
    [string]$CheckDll = 'target\x86_64-pc-windows-msvc\release\examples\async_check.dll',
    [string[]]$Only,
    [int]$Rounds = 5,
    [int]$MemoryCycles = 1000
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '..\excel-common.ps1')
. (Join-Path $PSScriptRoot '..\excel-startup.ps1')
. (Join-Path $PSScriptRoot '..\intellisense-e2e\desktop.ps1')

$ErrValue = -2146826273  # CVErr(2015), #VALUE!
$ErrNum = -2146826252    # CVErr(2036), #NUM!
$VkF9 = 0x78; $VkF4 = 0x73
$script:failures = 0
$script:session = $null; $script:app = $null; $script:sheet = $null; $script:id = 0
$script:watchdog = $null
$hello = (Resolve-Path -LiteralPath $XllPath).ProviderPath
$folder = Join-Path $env:TEMP "xllforge_async_$PID"
$check = Join-Path $folder 'async_check.xll'

function Check([string]$Name, [bool]$Ok, [string]$Details) {
    if (-not $Ok) { $script:failures++ }
    Write-Host ("  {0}  {1}{2}" -f $(if ($Ok) { 'PASS' } else { 'FAIL' }), $Name, $(if ($Details) { " ($Details)" }))
}

# A new Excel with both add-ins, killed if it hangs.
function Open-Excel {
    $script:session = Start-ExcelSession -Visible
    $script:watchdog = Start-Watchdog $session 600
    $script:app = $session.App
    $script:id = $session.Process.Id
    $script:sheet = $app.Workbooks.Add().Worksheets.Item(1)
    Import-Xll $session $hello
    Import-Xll $session $check
}

function Close-Excel([string]$Name) {
    $process = $session.Process
    $script:sheet = $null; $script:app = $null
    Stop-ExcelSession $session
    Stop-Process -Id $watchdog.Id -ErrorAction SilentlyContinue
    $script:session = $null
    Check "$Name Excel exits normally" ($process.HasExited -and $process.ExitCode -eq 0) "exit code $($process.ExitCode)"
}

function Section([string]$Name, [scriptblock]$Block) {
    if ($Only -and $Only -notcontains $Name) { return }
    Write-Host "--- $Name"
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        Open-Excel
        & $Block
        Close-Excel $Name
    }
    catch {
        Check $Name $false "$($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)"
        $script:sheet = $null; $script:app = $null
        if ($session) { Stop-ExcelSession $session; $script:session = $null }
        if ($watchdog) { Stop-Process -Id $watchdog.Id -ErrorAction SilentlyContinue }
    }
    Write-Host "  $([int]$watch.Elapsed.TotalSeconds) s"
}

function Get-Counts {
    $started, $finished, $canceled = "$($app.Run('C.COUNTS'))" -split ' '
    return @{ Started = [int]$started; Finished = [int]$finished; Canceled = [int]$canceled }
}

# Puts a formula that takes $Z$1 milliseconds in A1:A<n> and calculates it like a user, with
# F9. The functions are running when this returns. Needs manual calculation.
function Start-Pending([string]$Formula, [int]$Count, [int]$Milliseconds) {
    $app.Calculation = -4135   # manual
    $sheet.Range('A:A').Clear() | Out-Null
    $sheet.Range('Z1').Value2 = 0
    $sheet.Range("A1:A$Count").Formula2 = $Formula
    $sheet.Range('Z1').Value2 = $Milliseconds
    $sheet.Range('D1').Select() | Out-Null
    [XllForge.Desktop]::Activate($app.Hwnd, $id)
    Start-Sleep -Milliseconds 200
    [XllForge.Desktop]::Key($id, $VkF9)
    Start-Sleep -Milliseconds 300
}

# Whether the DLL is really gone from the memory of Excel.
function Test-Unloaded([string]$Path) {
    $session.Process.Refresh()
    return -not @($session.Process.Modules | Where-Object { $_.FileName -eq $Path }).Count
}

function Get-Median([double[]]$Values) {
    $sorted = @($Values | Sort-Object)
    return $sorted[[int][Math]::Floor($sorted.Count / 2)]
}

# The section "unload" adds an add-in to Excel's list. Excel writes the list when it exits.
$registry = Get-ExcelRegistry
New-Item -ItemType Directory -Path $folder | Out-Null
try {
    Copy-Item -LiteralPath $CheckDll -Destination $check

    Section 'results' {
        $formulas = [ordered]@{
            A1 = '=XF.SLOWADD(2,3,200)'; A2 = '=XF.SLOWADD(A1,10,0)'; A3 = '=XF.SLOWADD(1,1,-5)'
            A4 = '=XF.LASTERROR(A3)'; A5 = '=XF.SLOWADD("x",1,0)'; A6 = '=C.PANIC("why")'
            A7 = '=LEFT(C.LASTERROR(A6),200)'; A8 = '=SUM(C.WAIT({1;2;3},50))'; C1 = '=C.GRID(3,2)'
            A9 = '=SUM(C.GRID(1000,100))'; A10 = '=IF(C.WAIT(1,20)=1,C.WAIT(5,20),0)'
        }
        foreach ($cell in $formulas.Keys) { $sheet.Range($cell).Formula2 = $formulas[$cell] }
        $app.CalculateFull()
        $value = { param($cell) $sheet.Range($cell).Value2 }
        Check 'a value' ((& $value 'A1') -eq 5)
        Check 'a call that depends on another' ((& $value 'A2') -eq 15)
        Check 'an error of the function' ((& $value 'A3') -eq $ErrNum)
        $text = & $value 'A4'
        Check 'its message' ($text -like 'XF.SLOWADD, *!A3: cannot wait -5 ms, only 0 to 60000') $text
        Check 'a wrong argument' ((& $value 'A5') -eq $ErrValue)
        Check 'a panic' ((& $value 'A6') -eq $ErrValue)
        $text = & $value 'A7'
        Check 'its message' ($text -like 'C.PANIC, *!A6: panic: deliberate panic: why*(*async_check.rs:*') $text
        Check 'a range for a single value' ((& $value 'A8') -eq $ErrValue)
        Check 'an array spills' ((& $value 'C1') -eq 1001 -and (& $value 'D3') -eq 3002)
        Check '100,000 cells' ((& $value 'A9') -eq 50055050000) "$(& $value 'A9')"
        Check 'inside IF' ((& $value 'A10') -eq 5)
        # A volatile function must not start the next calculation with its result.
        $sheet.Range('A12').Formula2 = '=C.VOLATILE()'
        Start-Sleep -Milliseconds 500
        $first = & $value 'A12'
        Start-Sleep -Milliseconds 1500
        Check 'volatile, but not without end' ((& $value 'A12') -eq $first)
        $app.Calculate()
        Check 'volatile' ((& $value 'A12') -gt $first)
        Check 'Application.Run' ($app.Run('XF.SLOWADD', 1, 2, 50) -eq 3)
        Check 'Evaluate' ($sheet.Evaluate('XF.SLOWADD(1,3,50)') -eq 4)
    }

    Section 'load' {
        $app.Calculation = -4135
        # Every formula has another result, and Excel compares all of them.
        $sheet.Range('A1:A1000').Formula2 = '=XF.SLOWADD(ROW(),0.5,100)'
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        $app.CalculateFull()
        $seconds = $watch.Elapsed.TotalSeconds
        $wrong = $sheet.Evaluate('SUMPRODUCT(--(A1:A1000<>ROW(A1:A1000)+0.5))')
        Check '1000 pending calls of 100 ms' ($wrong -eq 0 -and $seconds -lt 20) ('{0:n1} s instead of 100 s, {1} wrong' -f $seconds, $wrong)
        # 20 times as many as fit in the queue of this add-in.
        $sheet.Range('B1:B1000').Formula2 = '=C.WAIT(ROW(),20)'
        $app.CalculateFull()
        $wrong = $sheet.Evaluate('SUMPRODUCT(--(B1:B1000<>ROW(B1:B1000)))')
        Check '1000 calls with a queue of 50' ($wrong -eq 0) "$wrong wrong"
        # On the main thread, where a full queue makes Excel itself wait.
        $app.MultiThreadedCalculation.Enabled = $false
        $app.CalculateFull()
        $wrong = $sheet.Evaluate('SUMPRODUCT(--(B1:B1000<>ROW(B1:B1000)))')
        $app.MultiThreadedCalculation.Enabled = $true
        Check 'the same with one calculation thread' ($wrong -eq 0) "$wrong wrong"
        $sheet.Range('A1:B1000').Clear() | Out-Null
        # Other formulas do not wait for a pending call, and dependent ones do.
        $sheet.Range('A1').Formula2 = '=C.WAIT(1,1500)'
        $sheet.Range('B1').Formula2 = '=C.CLOCK()'
        $sheet.Range('C1').Formula2 = '=C.CLOCK(A1)'
        $app.CalculateFull()
        $gap = $sheet.Range('C1').Value2 - $sheet.Range('B1').Value2
        Check 'another formula is calculated while a call is pending' ($gap -gt 1300) "$([int]$gap) ms earlier than the dependent one"
    }

    Section 'keyboard' {
        $hwnd = $app.Hwnd
        # How long Excel needs to stop after Esc. Reading CalculationState waits for that.
        # C.WAIT has a queue of 50, so that Excel has to wait for space in it.
        foreach ($case in @('C.BLOCK(ROW(),$Z$1)', 64, 1000, 10000), @('XF.SLOWADD(ROW(),1,$Z$1)', 1000, 60000, 500),
            @('C.WAIT(ROW(),$Z$1)', 1000, 60000, 3000)) {
            $formula, $count, $milliseconds, $limit = $case
            Start-Pending "=$formula" $count $milliseconds
            $ping = [XllForge.Desktop]::Ping($hwnd, 2000)
            $watch = [System.Diagnostics.Stopwatch]::StartNew()
            [XllForge.Desktop]::Escape($id)
            $state = $app.CalculationState
            $time = $watch.ElapsedMilliseconds
            Check "Esc during $count x $formula" ($state -eq 2 -and $time -lt $limit) "stops after $time ms, window answered in $ping ms"
        }
        Start-Sleep -Milliseconds 500

        $before = Get-Counts
        Start-Pending '=C.WAIT(ROW(),$Z$1)' 20 60000
        [XllForge.Desktop]::Escape($id)
        Start-Sleep -Milliseconds 300
        $after = Get-Counts
        # 8 threads: 8 calls were running, 12 waiting.
        Check 'running calls see the cancellation' ($after.Canceled - $before.Canceled -eq 8) "$($after.Canceled - $before.Canceled)"
        Check 'waiting calls never start' ($after.Started - $before.Started -eq 28) "$($after.Started - $before.Started), 20 of them before"
        Check 'canceled cells are pending' ($app.CalculationState -eq 2) $sheet.Range('A1').Text
        $sheet.Range('Z1').Value2 = 10
        $app.Calculate()
        $sum = $app.WorksheetFunction.Sum($sheet.Range('A1:A20'))
        Check 'the next calculation completes' ($sum -eq 210) "sum $sum"

        foreach ($round in 1..$Rounds) {
            Start-Pending '=XF.SLOWADD(ROW(),$Z$1*0,$Z$1)' 200 60000
            [XllForge.Desktop]::Type($id, "$round")
            [XllForge.Desktop]::Key($id, 13)
            Start-Sleep -Milliseconds 300
            $typed = $sheet.Range('D1').Value2
            $sheet.Range('Z1').Value2 = 1
            $app.Calculate()
            $sum = $app.WorksheetFunction.Sum($sheet.Range('A1:A200'))
            Check "round $($round): editing a cell while 200 calls are pending" ($typed -eq $round -and $sum -eq 20100) "typed $typed, sum $sum"
        }

        # Automatic calculation: Excel continues by itself after an interruption.
        $sheet.Range('A1:A200').Clear() | Out-Null
        $sheet.Range('Z1').Value2 = 1
        $app.Calculation = -4105
        $sheet.Range('A1:A20').Formula2 = '=C.WAIT(ROW()+$Z$1,1000)'
        $sheet.Range('Z1').Select() | Out-Null
        [XllForge.Desktop]::Activate($hwnd, $id)
        [XllForge.Desktop]::Type($id, '2')
        [XllForge.Desktop]::Key($id, 13)
        Start-Sleep -Milliseconds 300
        [XllForge.Desktop]::Key($id, 0x28)   # Down
        Start-Sleep -Milliseconds 6000
        $sum = $app.WorksheetFunction.Sum($sheet.Range('A1:A20'))
        Check 'automatic calculation after an interruption' ($sum -eq 250) "sum $sum"
    }

    Section 'close workbook' {
        $home1 = $sheet
        foreach ($round in 1..$Rounds) {
            foreach ($way in 'program', 'keyboard') {
                $script:sheet = $app.Workbooks.Add().Worksheets.Item(1)
                $milliseconds = if ($way -eq 'program') { 1000 } else { 60000 }
                Start-Pending '=XF.SLOWADD(ROW(),1,$Z$1)' 100 $milliseconds
                if ($way -eq 'program') {
                    # Waits for the results first.
                    $sheet.Parent.Close($false)
                }
                else {
                    [XllForge.Desktop]::Control($id, $VkF4)
                    Start-Sleep -Milliseconds 700
                    # "Do you want to save?", unless DisplayAlerts prevents it.
                    if ([XllForge.Desktop]::Find($id, 'NUIDialog') -ne [IntPtr]::Zero) {
                        [XllForge.Desktop]::Type($id, 'n')
                        Start-Sleep -Milliseconds 500
                    }
                }
                $script:sheet = $home1
                $left = $app.Workbooks.Count
                $answer = $app.Run('XF.SLOWADD', $round, 1, 1)
                Check "round $round, by $way" ($left -eq 1 -and $answer -eq $round + 1) "$left workbook left"
                while ($app.Workbooks.Count -gt 1) { $app.Workbooks.Item(2).Close($false) }
            }
        }
        # Functions that return after their workbook has gone.
        $script:sheet = $app.Workbooks.Add().Worksheets.Item(1)
        Start-Pending '=C.STUBBORN(ROW(),$Z$1)' 8 2500
        [XllForge.Desktop]::Escape($id)
        $sheet.Parent.Close($false)
        $script:sheet = $home1
        $closed = Get-Counts
        Start-Sleep -Milliseconds 3000
        $later = Get-Counts
        Check 'answers after the workbook was closed' ($app.Workbooks.Count -eq 1 -and $later.Finished - $closed.Finished -eq 8) "$($later.Finished - $closed.Finished) of 8"
        $home1 = $null
    }

    Section 'unload' {
        foreach ($round in 1..$Rounds) {
            # Waits for the pending results, then unloads.
            Start-Pending '=C.WAIT(ROW(),$Z$1)' 40 500
            $app.ExecuteExcel4Macro("UNREGISTER(""$check"")") | Out-Null
            Check "round $($round): with pending calls" (Test-Unloaded $check)
            Import-Xll $session $check

            # Unloads right after an interruption, while 8 functions are returning.
            Start-Pending '=C.WAIT(ROW(),$Z$1)' 40 60000
            [XllForge.Desktop]::Escape($id)
            $watch = [System.Diagnostics.Stopwatch]::StartNew()
            $app.ExecuteExcel4Macro("UNREGISTER(""$check"")") | Out-Null
            Check "round $($round): right after an interruption" ((Test-Unloaded $check) -and $watch.ElapsedMilliseconds -lt 2500) "$($watch.ElapsedMilliseconds) ms"
            $app.CalculateFull()
            Import-Xll $session $check
        }

        # Functions that go on for longer than xlAutoClose waits.
        Start-Pending '=C.STUBBORN(ROW(),$Z$1)' 4 6000
        [XllForge.Desktop]::Escape($id)
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        $app.ExecuteExcel4Macro("UNREGISTER(""$check"")") | Out-Null
        $time = $watch.ElapsedMilliseconds
        Check 'a stubborn function delays the unloading by 3 s only' ($time -gt 2500 -and $time -lt 5000) "$time ms"
        Check 'and its code stays in memory' (-not (Test-Unloaded $check))
        # Loaded again while the old functions are still running.
        Import-Xll $session $check
        $sheet.Range('Z1').Value2 = 10
        $app.CalculateFull()
        Check 'the add-in works again meanwhile' ($sheet.Range('A4').Value2 -eq 4)
        Start-Sleep -Milliseconds 4000
        Check 'and after they have returned' ($app.Run('C.WAIT', 7, 1) -eq 7)

        # Like the Add-ins dialog does it.
        $addIn = $app.AddIns.Add($hello, $false)
        $addIn.Installed = $true
        Start-Pending '=XF.SLOWADD(ROW(),1,$Z$1)' 40 60000
        [XllForge.Desktop]::Escape($id)
        $addIn.Installed = $false
        Check 'the Add-ins dialog' (Test-Unloaded $hello)
        $addIn = $null
    }

    Section 'exit' {
        foreach ($round in 1..$Rounds) {
            foreach ($function in 'C.WAIT', 'C.STUBBORN') {
                Start-Pending "=$function(ROW(),`$Z`$1)" 20 10000
                [XllForge.Desktop]::Escape($id)
                Close-Excel "round $round, after interrupting $($function):"
                Open-Excel
            }
            # The user closes Excel while results are pending.
            Start-Pending '=XF.SLOWADD(ROW(),1,$Z$1)' 100 60000
            $script:app = $null; $script:sheet = $null
            $process = $session.Process
            [XllForge.Desktop]::Alt($id, $VkF4)
            Start-Sleep -Milliseconds 1000
            if ([XllForge.Desktop]::Find($id, 'NUIDialog') -ne [IntPtr]::Zero) { [XllForge.Desktop]::Type($id, 'n') }
            $session.App = $null
            [GC]::Collect(); [GC]::WaitForPendingFinalizers(); [GC]::Collect()
            $gone = $process.WaitForExit(30000)
            Check "round $round, Alt+F4 while 100 calls are pending" ($gone -and $process.ExitCode -eq 0) $(if ($gone) { "exit code $($process.ExitCode)" } else { 'still running' })
            Stop-Process -Id $watchdog.Id -ErrorAction SilentlyContinue
            if (-not $gone) { $process.Kill() }
            Open-Excel
        }
    }

    Section 'memory' {
        $app.Calculation = -4135
        $app.ScreenUpdating = $false
        $sheet.Range('A1:A500').Formula2 = '=XF.SLOWADD(ROW(),1,0)'
        $sheet.Range('B1:B20').Formula2 = '=SUM(C.GRID(200,20))'
        $sheet.Range('C1:C20').Formula2 = '=XF.SLOWADD("a long text that is not a number",1,0)'
        $samples = New-Object System.Collections.ArrayList
        for ($i = 1; $i -le $MemoryCycles; $i++) {
            $app.CalculateFull()
            if ($i % 5 -eq 0) { [void]$samples.Add((Get-PrivateMB $session)) }
            if ($i % [Math]::Ceiling($MemoryCycles / 10) -eq 0) {
                Write-Host "  after $($i): $(Get-PrivateMB $session) MB private, $($session.Process.HandleCount) handles"
            }
        }
        $quarter = [int][Math]::Floor($samples.Count / 4)
        $early = Get-Median $samples.GetRange($quarter, $quarter)
        $late = Get-Median $samples.GetRange($samples.Count - $quarter, $quarter)
        Check "$MemoryCycles recalculations of 540 calls" ($late - $early -le 10) "median $early MB in the second quarter, $late MB in the last"

        $sheet.Range('B1:C20').Clear() | Out-Null
        $app.ScreenUpdating = $true
        $samples.Clear()
        foreach ($i in 1..40) {
            Start-Pending '=XF.SLOWADD(ROW(),1,$Z$1)' 500 60000
            [XllForge.Desktop]::Escape($id)
            [void]$app.CalculationState
            [void]$samples.Add((Get-PrivateMB $session))
        }
        $early = Get-Median $samples.GetRange(10, 10)
        $late = Get-Median $samples.GetRange(30, 10)
        Check '40 interrupted recalculations of 500 calls' ($late - $early -le 10) "median $early MB in the second quarter, $late MB in the last"
    }
}
finally {
    if ($session) { $script:sheet = $null; $script:app = $null; Stop-ExcelSession $session }
    if ($watchdog) { Stop-Process -Id $watchdog.Id -ErrorAction SilentlyContinue }
    Restore-ExcelRegistry $registry
    Remove-Item -LiteralPath $folder -Recurse -Force -ErrorAction SilentlyContinue
}
if ($failures) { Write-Host "ASYNC: FAIL ($failures)"; exit 1 }
Write-Host 'ASYNC: PASS'
exit 0
