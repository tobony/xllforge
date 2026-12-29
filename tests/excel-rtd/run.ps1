<#
.SYNOPSIS
    Real-time data in real Excel: updates, sharing, working meanwhile, high rates and memory,
    closing and unloading with live topics, saved workbooks, several Excels.
.DESCRIPTION
    Build the add-in first:
        cargo build --release -p xllforge --features rtd --example rtd_check --target x86_64-pc-windows-msvc
    The section "working" presses keys. Leave mouse and keyboard alone while it runs. It needs
    an unlocked desktop. Sets Excel's interval for real-time data and restores it.
    Exit code 0 only if every check passed.
.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File tests\excel-rtd\run.ps1
#>
[CmdletBinding()]
param(
    [string]$CheckDll = 'target\x86_64-pc-windows-msvc\release\examples\rtd_check.dll',
    [string[]]$Only,
    [int]$Rounds = 5,
    [int]$MemorySeconds = 120
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '..\excel-common.ps1')
. (Join-Path $PSScriptRoot '..\excel-startup.ps1')
. (Join-Path $PSScriptRoot '..\intellisense-e2e\desktop.ps1')
. (Join-Path $PSScriptRoot '..\excel-rtd-common.ps1')

$script:failures = 0
$script:session = $null; $script:app = $null; $script:sheet = $null; $script:id = 0; $script:watchdog = $null
$folder = Join-Path $env:TEMP "xllforge_rtd_$PID"
$check = Join-Path $folder 'rtd_check.xll'

function Check([string]$Name, [bool]$Ok, [string]$Details) {
    if (-not $Ok) { $script:failures++ }
    Write-Host ("  {0}  {1}{2}" -f $(if ($Ok) { 'PASS' } else { 'FAIL' }), $Name, $(if ($Details) { " ($Details)" }))
}

function Open-Excel([switch]$WithoutWorkbook) {
    $script:session = Start-ExcelSession -Visible
    $script:watchdog = Start-Watchdog $session 600
    $script:app = $session.App
    $script:id = $session.Process.Id
    $app.RTD.ThrottleInterval = 100
    if (-not $WithoutWorkbook) { $script:sheet = $app.Workbooks.Add().Worksheets.Item(1) }
    Import-Xll $session $check
}

function Close-Excel([string]$Name) {
    $process = $session.Process
    $script:sheet = $null; $script:app = $null
    Stop-ExcelSession $session
    Stop-Process -Id $watchdog.Id -ErrorAction SilentlyContinue
    $script:session = $null
    Check "$Name Excel exits normally" ($process.HasExited -and $process.ExitCode -eq 0) "exit code $($process.ExitCode)"
    $left = Get-RtdRegistration
    Check "$Name nothing left in the registry" (@($left).Count -eq 0) ($left -join ' ')
}

function Section([string]$Name, [scriptblock]$Block) {
    if ($Only -and $Only -notcontains $Name) { return }
    Write-Host "--- $Name"
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        Open-Excel
        & $Block
        Close-Excel "$($Name):"
    }
    catch {
        Check $Name $false "$($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)"
        $script:sheet = $null; $script:app = $null
        if ($session) { Stop-ExcelSession $session; $script:session = $null }
        if ($watchdog) { Stop-Process -Id $watchdog.Id -ErrorAction SilentlyContinue }
    }
    Write-Host "  $([int]$watch.Elapsed.TotalSeconds) s"
}

function Get-Stats {
    $n = @(foreach ($value in $app.Run('R.STATS')) { $value })
    return @{ Live = $n[0] - $n[1]; Connected = $n[0]; Disconnected = $n[1]; Threads = $n[2]; Published = $n[3] }
}
function Get-Value([string]$Cell) { return $sheet.Range($Cell).Value2 }
function Test-Rising([string]$Cell, [int]$Milliseconds = 500) {
    $first = Get-Value $Cell
    Start-Sleep -Milliseconds $Milliseconds
    $second = Get-Value $Cell
    return ($first -is [double] -and $second -is [double] -and $second -gt $first)
}
function Test-Loaded {
    $session.Process.Refresh()
    return [bool]@($session.Process.Modules | Where-Object { $_.FileName -eq $check }).Count
}
function Remove-Addin { [void]$app.ExecuteExcel4Macro("UNREGISTER(""$check"")") }
function Get-Median([double[]]$Values) {
    $sorted = @($Values | Sort-Object)
    return $sorted[[int][Math]::Floor($sorted.Count / 2)]
}

$throttle = Get-RtdThrottle
$registry = Get-ExcelRegistry
if (Get-RtdRegistration) { throw "entries of another process exist: $((Get-RtdRegistration) -join ' ')" }
New-Item -ItemType Directory -Path $folder | Out-Null
try {
    Copy-Item -LiteralPath $CheckDll -Destination $check

    Section 'updates' {
        $sheet.Range('A1').Formula2 = '=R.TICK("a",50)'
        $sheet.Range('B1').Formula2 = '=A1*2'
        $values = foreach ($i in 1..10) { Start-Sleep -Milliseconds 400; Get-Value 'A1' }
        $rising = $true
        foreach ($i in 1..9) { if ($values[$i] -le $values[$i - 1]) { $rising = $false } }
        Check 'ten readings rise without recalculation' $rising ($values -join ' ')
        $both = $sheet.Range('A1:B1').Value2
        Check 'dependent cells follow' ($both[1, 2] -eq 2 * $both[1, 1])
        $app.Calculation = -4135   # manual
        Start-Sleep -Milliseconds 300
        Check 'manual calculation stops the updates' (-not (Test-Rising 'A1' 800))
        $app.Calculate()
        $first = Get-Value 'A1'
        Start-Sleep -Milliseconds 500
        $app.Calculate()
        Check 'and F9 fetches the latest value' ((Get-Value 'A1') -gt $first)
        $app.Calculation = -4105
        Check 'automatic calculation continues' (Test-Rising 'A1')
        $app.RTD.ThrottleInterval = 1500
        $seen = @{}
        foreach ($i in 1..60) { $seen["$(Get-Value 'A1')"] = 1; Start-Sleep -Milliseconds 50 }
        Check 'the interval of Excel limits the updates' ($seen.Count -le 4) "$($seen.Count) values in 3 s"
        $app.RTD.ThrottleInterval = 100
        $sheet.Range('C1').Formula2 = '=R.SEVERAL(3,50)'
        foreach ($case in @(1, 255, '1 255'), @(37, 1, '37 37'), @(37, 255, '37 9435')) {
            $sheet.Range('H1').Formula2 = "=R.WIDE($($case[0]),$($case[1]))"
            Check "a topic of $($case[0]) texts of $($case[1]) characters" ($sheet.Range('H1').Text -eq $case[2]) $sheet.Range('H1').Text
        }
        $sheet.Range('I1').Formula2 = '=R.LASTERROR(H1)'
        foreach ($case in @(38, 1, 'more than 37 texts'), @(1, 256, 'longer than 255')) {
            $sheet.Range('H1').Formula2 = "=R.WIDE($($case[0]),$($case[1]))"
            Check "not $($case[0]) texts of $($case[1])" ($sheet.Range('I1').Text -match $case[2]) $sheet.Range('I1').Text
        }
        $sheet.Range('E1:F2').FormulaArray = '=R.TICK("array",50)'
        Start-Sleep -Milliseconds 700
        Check 'an array formula' (Test-Rising 'F2') $sheet.Range('F2').Text
        Check 'several topics in one formula' ((Test-Rising 'C3') -and (Get-Stats).Live -eq 5) "$($sheet.Range('C3').Text), $((Get-Stats).Live) topics"
    }

    Section 'sharing' {
        $sheet.Range('A1:A3').Formula2 = '=R.TICK("shared",50)'
        $sheet.Range('B1').Formula2 = '=R.TICK("other",50)'
        $other = $app.Workbooks.Add().Worksheets.Item(1)
        $other.Range('A1').Formula2 = '=R.TICK("shared",50)'
        Start-Sleep -Milliseconds 600
        $stats = Get-Stats
        Check 'five cells, two topics' ($stats.Connected -eq 2 -and $stats.Live -eq 2 -and $stats.Threads -eq 2) "$($stats.Connected) connected"
        $a = $sheet.Range('A1:B3').Value2
        Check 'cells of one topic agree' ($a[1, 1] -eq $a[2, 1] -and $a[1, 1] -eq $a[3, 1] -and $a[1, 1] -gt 0)
        $sheet.Range('A1:A3').ClearContents() | Out-Null
        Start-Sleep -Milliseconds 800
        Check 'a topic stays while one cell uses it' ((Get-Stats).Live -eq 2)
        $other.Range('A1').ClearContents() | Out-Null
        Check 'deleting the last formula disconnects it' (Wait-Until { (Get-Stats).Live -eq 1 }) "$((Get-Stats).Live) left"
        Check 'and its thread ends' (Wait-Until { (Get-Stats).Threads -eq 1 })
        $sheet.Range('B1').Formula2 = '=R.TICK("changed",50)'
        Check 'another argument replaces the topic' (Wait-Until { $s = Get-Stats; $s.Connected -eq 3 -and $s.Live -eq 1 })
        $sheet.Range('B1').ClearContents() | Out-Null
        Check 'nothing is left' (Wait-Until { $s = Get-Stats; $s.Live -eq 0 -and $s.Threads -eq 0 })
        $sheet.Range('B1').Formula2 = '=R.TICK("again",50)'
        Start-Sleep -Milliseconds 300
        Check 'the server starts again' (Test-Rising 'B1')
        $other = $null
    }

    # What asynchronous functions cannot do: here nobody waits for the missing values.
    Section 'working' {
        $sheet.Range('A1:A500').Formula2 = '=R.MANUAL("w"&ROW())'
        $sheet.Range('B1:B20').Formula2 = '=R.TICK("t"&ROW(),50)'
        Start-Sleep -Milliseconds 800
        $waiting = $app.WorksheetFunction.CountIf($sheet.Range('A1:A500'), '#N/A')
        Check '500 cells wait for their first value' ($waiting -eq 500 -and (Test-Rising 'B20')) "$waiting"
        Check 'the calculation is finished' ($app.CalculationState -eq 0 -and $app.Ready) "state $($app.CalculationState)"
        $retries = [XllForge.RetryFilter]::Retries
        $times = foreach ($i in 1..2000) {
            $watch = [System.Diagnostics.Stopwatch]::StartNew()
            $sheet.Range('D1').Value2 = $i
            $sheet.Range('D2').Formula2 = "=D1*$i"
            $result = $sheet.Range('D2').Value2
            $watch.Elapsed.TotalMilliseconds
            if ($result -ne $i * $i) { throw "D2 is $result instead of $($i * $i)" }
        }
        $max = ($times | Measure-Object -Maximum).Maximum
        Check 'other programs can write, calculate and read' ($max -lt 1000) ('2000 times, median {0:n1} ms, longest {1:n0} ms, {2} of 6000 calls had to be tried again' -f
            (Get-Median $times), $max, ([XllForge.RetryFilter]::Retries - $retries))
        $sheet.Range('D1:D9').ClearContents() | Out-Null
        $sheet.Range('D1').Select() | Out-Null
        [XllForge.Desktop]::Activate($app.Hwnd, $id)
        $before = Get-Value 'B1'
        foreach ($i in 1..8) { [XllForge.Desktop]::Type($id, "$($i)00"); [XllForge.Desktop]::Key($id, 13) }
        # Excel starts fetching values again up to half a second after an entry.
        Start-Sleep -Milliseconds 2000
        $sum = $app.WorksheetFunction.Sum($sheet.Range('D1:D8'))
        Check 'the user types into cells meanwhile' ($sum -eq 3600 -and (Get-Value 'B1') -gt $before) "sum $sum, B1 from $before to $(Get-Value 'B1')"
        # While a cell is being edited, Excel fetches nothing, and catches up afterwards.
        [XllForge.Desktop]::Type($id, '=1+')
        Start-Sleep -Milliseconds 2500
        [XllForge.Desktop]::Type($id, '2')
        [XllForge.Desktop]::Key($id, 13)
        Start-Sleep -Milliseconds 1000
        Check 'a long edit is not disturbed' ((Get-Value 'D9') -eq 3) "$(Get-Value 'D9')"
        Check 'updates continue after it' (Test-Rising 'B1')
        foreach ($i in 7, 250, 500) { [void]$app.Run('R.PUT', "w$i", $i * 1.5) }
        Check 'a value reaches its cell' (Wait-Until { (Get-Value 'A7') -eq 10.5 -and (Get-Value 'A250') -eq 375 -and (Get-Value 'A500') -eq 750 } 5)
        $waiting = $app.WorksheetFunction.CountIf($sheet.Range('A1:A500'), '#N/A')
        Check 'and no other cell' ($waiting -eq 497) "$waiting still wait"
    }

    Section 'high rate' {
        $sheet.Range('A1:A4').Formula2 = '=R.FAST("f"&ROW())'
        $sheet.Range('B1:B100').Formula2 = '=R.TICK("t"&ROW(),20)'
        Start-Sleep -Milliseconds 500
        $samples = New-Object System.Collections.ArrayList
        $last = @{}; $wrong = 0; $stuck = 0; $readings = 0
        $start = Get-Stats
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        $next = 0
        while ($watch.Elapsed.TotalSeconds -lt $MemorySeconds) {
            foreach ($row in 1..4) {
                $text = Get-Value "A$row"
                $readings++
                # "n|xxxn", with n modulo 50 letters.
                if ($text -notmatch '^(\d+)\|(x*)(\d+)$' -or $matches[1] -ne $matches[3] -or $matches[2].Length -ne [long]$matches[1] % 50) { $wrong++; continue }
                if ($last.ContainsKey($row) -and [long]$matches[1] -le $last[$row]) { $stuck++ }
                $last[$row] = [long]$matches[1]
            }
            [void]$samples.Add((Get-PrivateMB $session))
            if ($watch.Elapsed.TotalSeconds -ge $next) {
                Write-Host "  after $($next) s: $(Get-PrivateMB $session) MB private, $($session.Process.HandleCount) handles"
                $next += [Math]::Ceiling($MemorySeconds / 6)
            }
            Start-Sleep -Milliseconds 300
        }
        $rate = ((Get-Stats).Published - $start.Published) / $watch.Elapsed.TotalSeconds
        Check 'every value is whole' ($wrong -eq 0) "$readings readings, $wrong wrong"
        Check 'and newer than the one before' ($stuck -eq 0) "$stuck of $readings"
        Check 'published from 4 threads' ($rate -gt 10000) ('{0:n0} values per second, and 100 topics at 50 Hz' -f $rate)
        $quarter = [int][Math]::Floor($samples.Count / 4)
        $early = Get-Median $samples.GetRange($quarter, $quarter)
        $late = Get-Median $samples.GetRange($samples.Count - $quarter, $quarter)
        Check 'memory does not grow' ($late - $early -le 10) "median $early MB in the second quarter, $late MB in the last"
    }

    Section 'close workbook' {
        foreach ($round in 1..$Rounds) {
            $book = $app.Workbooks.Add()
            $book.Worksheets.Item(1).Range('A1:A50').Formula2 = '=R.TICK("c"&ROW(),20)'
            $book.Worksheets.Item(1).Range('B1:B2').Formula2 = '=R.FAST("c"&ROW())'
            Start-Sleep -Milliseconds 400
            $live = (Get-Stats).Live
            $book.Close($false)
            $ended = Wait-Until { $s = Get-Stats; $s.Live -eq 0 -and $s.Threads -eq 0 }
            Check "round $round" ($live -eq 52 -and $ended) "$live topics, $((Get-Stats).Live) left"
        }
        $book = $null
    }

    Section 'unload' {
        foreach ($round in 1..$Rounds) {
            $sheet.Range('A1:A20').Formula2 = '=R.TICK("u"&ROW(),20)'
            $sheet.Range('B1').Formula2 = '=R.FAST("u")'
            Start-Sleep -Milliseconds 500
            Remove-Addin
            Check "round $($round): the registry is clean at once" (@(Get-RtdRegistration).Count -eq 0)
            # Not a number that looks alive. Excel shows this for all functions that are gone.
            $shown = Wait-Until { '#VALUE!', '#NAME?' -contains $sheet.Range('A20').Text } 5
            Check "round $($round): the cells show that the function is gone" $shown $sheet.Range('A20').Text
            Import-Xll $session $check
            $app.CalculateFull()
            Start-Sleep -Milliseconds 400
            Check "round $($round): loaded again, updates continue" ((Test-Rising 'A20') -and (Get-Stats).Live -eq 21)
            # Loaded again before Excel has noticed anything.
            Remove-Addin
            Import-Xll $session $check
            $app.CalculateFull()
            Start-Sleep -Milliseconds 400
            Check "round $($round): the same at once" ((Test-Rising 'A20') -and (Get-Stats).Live -eq 21) "$((Get-Stats).Live) topics"
            $sheet.Range('A1:B20').ClearContents() | Out-Null
            [void](Wait-Until { (Get-Stats).Live -eq 0 })
            Remove-Addin
            Check "round $($round): unused, it leaves the memory" (-not (Test-Loaded))
            Import-Xll $session $check
        }
        $sheet.Range('A1').Formula2 = '=R.STUBBORN(6000)'
        Start-Sleep -Milliseconds 300
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        Remove-Addin
        $time = $watch.ElapsedMilliseconds
        Check 'a stubborn thread delays unloading by 3 s only' ($time -gt 2500 -and $time -lt 5000) "$time ms"
        Check 'and its code stays in memory' (Test-Loaded)
        Start-Sleep -Milliseconds 4000
        Check 'Excel is alive when it returns' ($app.Evaluate('1+1') -eq 2)
        $sheet.Range('A1').ClearContents() | Out-Null

        # Like the Add-ins dialog does it.
        $addIn = $app.AddIns.Add($check, $false)
        $addIn.Installed = $true
        $sheet.Range('A1:A20').Formula2 = '=R.TICK("d"&ROW(),20)'
        Start-Sleep -Milliseconds 500
        $rising = Test-Rising 'A1'
        $addIn.Installed = $false
        Start-Sleep -Milliseconds 1500
        Check 'the Add-ins dialog' ($rising -and $app.Evaluate('1+1') -eq 2) $sheet.Range('A1').Text
        $addIn = $null
    }

    Section 'exit' {
        foreach ($round in 1..$Rounds) {
            $sheet.Range('A1:A50').Formula2 = '=R.TICK("e"&ROW(),20)'
            $sheet.Range('B1:B2').Formula2 = '=R.FAST("e"&ROW())'
            Start-Sleep -Milliseconds 600
            # Quits with the workbook open, so that the topics are live until the end.
            $process = $session.Process
            $app.DisplayAlerts = $false
            $script:sheet = $null
            $app.Quit()
            [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
            $script:app = $null; $session.App = $null
            [GC]::Collect(); [GC]::WaitForPendingFinalizers(); [GC]::Collect()
            $gone = $process.WaitForExit(30000)
            Stop-Process -Id $watchdog.Id -ErrorAction SilentlyContinue
            Check "round $round" ($gone -and $process.ExitCode -eq 0 -and @(Get-RtdRegistration).Count -eq 0) $(if ($gone) { "exit code $($process.ExitCode)" } else { 'still running' })
            if (-not $gone) { $process.Kill() }
            Open-Excel
        }
    }

    Section 'saved workbook' {
        $file = Join-Path $folder 'saved.xlsx'
        $sheet.Range('A1').Formula2 = '=R.TICK("saved",50)'
        Start-Sleep -Milliseconds 800
        $saved = Get-Value 'A1'
        $sheet.Parent.SaveAs($file, 51)
        $sheet.Parent.Close($false)
        [void](Wait-Until { (Get-Stats).Live -eq 0 })
        $script:sheet = $app.Workbooks.Open($file).Worksheets.Item(1)
        Start-Sleep -Milliseconds 400
        Check 'opened again, it updates by itself' (Test-Rising 'A1') "saved with $saved, now $(Get-Value 'A1')"
        Close-Excel 'saved workbook:'
        Open-Excel -WithoutWorkbook
        $script:sheet = $app.Workbooks.Open($file).Worksheets.Item(1)
        Start-Sleep -Milliseconds 400
        Check 'also in another Excel' (Test-Rising 'A1') "$(Get-Value 'A1')"
    }

    Section 'crash' {
        $sheet.Range('A1:A20').Formula2 = '=R.TICK("k"&ROW(),20)'
        Start-Sleep -Milliseconds 500
        $script:sheet = $null; $script:app = $null
        $session.Process.Kill()   # our own Excel
        [void]$session.Process.WaitForExit(10000)
        $session.App = $null
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        Stop-Process -Id $watchdog.Id -ErrorAction SilentlyContinue
        Check 'the entries stay after a crash' (@(Get-RtdRegistration).Count -eq 2) ((Get-RtdRegistration) -join ' ')
        Open-Excel
        $sheet.Range('A1').Formula2 = '=R.TICK("k",20)'
        Start-Sleep -Milliseconds 400
        Check 'the next Excel works, and removes them' (Test-Rising 'A1')
    }

    Section 'two Excels' {
        $second = Start-ExcelSession
        try {
            $sheet2 = $second.App.Workbooks.Add().Worksheets.Item(1)
            Import-Xll $second $check
            $sheet.Range('A1').Formula2 = '=R.TICK("one",50)'
            $sheet2.Range('A1').Formula2 = '=R.TICK("two",50)'
            Start-Sleep -Milliseconds 2500
            Check 'both update' ((Test-Rising 'A1') -and $sheet2.Range('A1').Value2 -gt 0)
            $sheet.Range('A1').ClearContents() | Out-Null
        }
        finally { $sheet2 = $null; Stop-ExcelSession $second }
        Check 'the entry stays for the first' (@(Get-RtdRegistration).Count -eq 2) ((Get-RtdRegistration) -join ' ')
        $sheet.Range('A1').Formula2 = '=R.TICK("three",50)'
        Start-Sleep -Milliseconds 400
        Check 'which can start the server again' (Test-Rising 'A1')
    }
}
finally {
    if ($session) { $script:sheet = $null; $script:app = $null; Stop-ExcelSession $session }
    if ($watchdog) { Stop-Process -Id $watchdog.Id -ErrorAction SilentlyContinue }
    Restore-RtdThrottle $throttle
    Restore-ExcelRegistry $registry
    Remove-Item -LiteralPath $folder -Recurse -Force -ErrorAction SilentlyContinue
}
Check 'the interval is the one from before' ((Get-RtdThrottle) -eq $throttle)
Check 'no entries are left' (@(Get-RtdRegistration).Count -eq 0) ((Get-RtdRegistration) -join ' ')
if ($failures) { Write-Host "RTD: FAIL ($failures)"; exit 1 }
Write-Host 'RTD: PASS'
exit 0
