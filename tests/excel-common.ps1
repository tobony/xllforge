# Shared by the scripts that drive real Excel. Dot-source it.
# Every session is a new Excel process, and only that process is ever closed.

Add-Type -Namespace XllForge -Name Native -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("user32.dll")]
public static extern uint GetWindowThreadProcessId(System.IntPtr window, out uint processId);
'@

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

# Returns App, Process, Version and Bitness. Pass the result to Stop-ExcelSession.
function Start-ExcelSession([switch]$Visible) {
    $before = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
    # New-Object always creates an instance; it never attaches to a running one.
    $app = New-Object -ComObject Excel.Application
    [uint32]$excelPid = 0
    [void][XllForge.Native]::GetWindowThreadProcessId([IntPtr]$app.Hwnd, [ref]$excelPid)
    if ($excelPid -eq 0 -or $before -contains [int]$excelPid) {
        # Not ours, or not known to be: drop the reference without quitting.
        [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
        throw "cannot tell the new Excel process from a running one (pid $excelPid); close Excel and retry"
    }
    $process = Get-Process -Id $excelPid
    [void]$process.Handle   # opened now, so the id cannot be reused before cleanup
    $session = @{ App = $app; Process = $process; Version = $null; Bitness = 0 }
    try {
        $app.DisplayAlerts = $false
        $app.Visible = [bool]$Visible
        $session.Version = "$($app.Version).$($app.Build)"
        $session.Bitness = Get-PeBitness (Join-Path $app.Path 'EXCEL.EXE')
    }
    catch {
        Stop-ExcelSession $session
        throw
    }
    Write-Host "Excel $($session.Version), $($session.Bitness)-bit, pid $excelPid"
    return $session
}

function Import-Xll($Session, [string]$Xll) {
    $bitness = Get-PeBitness $Xll
    if ($bitness -ne $Session.Bitness) {
        throw "the XLL is $bitness-bit but Excel is $($Session.Bitness)-bit"
    }
    if (Get-Item -LiteralPath $Xll -Stream 'Zone.Identifier' -ErrorAction SilentlyContinue) {
        throw "the XLL carries the mark of the web, so Excel blocks it; run Unblock-File '$Xll'"
    }
    if (-not $Session.App.RegisterXLL($Xll)) {
        throw 'RegisterXLL returned false: Excel did not load the add-in (blocked by policy, missing runtime DLL, or xlAutoOpen failed)'
    }
}

# Closes all workbooks without saving. The caller's own references to Excel
# objects must be out of scope or null; the garbage collector releases them.
function Stop-ExcelSession($Session) {
    if ($null -eq $Session) { return }
    try { foreach ($book in @($Session.App.Workbooks)) { $book.Close($false) } } catch { }
    # A normally started Excel does not exit if references are left when it is told to quit.
    $book = $null
    [GC]::Collect(); [GC]::WaitForPendingFinalizers(); [GC]::Collect()
    try { $Session.App.Quit() } catch { }
    try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($Session.App) } catch { }
    $Session.App = $null
    [GC]::Collect(); [GC]::WaitForPendingFinalizers(); [GC]::Collect()
    # Usually 1 to 5 s, but a normally started Excel can take longer.
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    if ($Session.Process.WaitForExit(60000)) {
        if ($watch.Elapsed.TotalSeconds -gt 10) {
            Write-Host "Excel (pid $($Session.Process.Id)) took $([int]$watch.Elapsed.TotalSeconds) s to quit"
        }
    }
    else {
        Write-Host "Excel (pid $($Session.Process.Id)) did not quit within 60 s; killing it"
        try { $Session.Process.Kill() } catch { }
    }
}

# Kills the Excel of the session if it is still running after some time. A lost
# asynchronous result makes Excel, and with it every call through COM, wait forever.
function Start-Watchdog($Session, [int]$Seconds) {
    $id = $Session.Process.Id
    $started = $Session.Process.StartTime.Ticks
    $script = "Start-Sleep $Seconds; `$p = Get-Process -Id $id -ErrorAction SilentlyContinue; " +
        "if (`$p -and `$p.StartTime.Ticks -eq $started) { `$p.Kill() }"
    return Start-Process powershell.exe -WindowStyle Hidden -PassThru -ArgumentList "-NoProfile -Command $script"
}

function Get-PrivateMB($Session) {
    $Session.Process.Refresh()
    return [Math]::Round($Session.Process.PrivateMemorySize64 / 1MB, 1)
}

Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;

namespace XllForge {
    public static class Trend {
        // Theil-Sen: the median of the slopes between all pairs of samples.
        public static double Slope(double[] y) {
            var slopes = new List<double>();
            for (int i = 0; i < y.Length; i++)
                for (int j = i + 1; j < y.Length; j++)
                    slopes.Add((y[j] - y[i]) / (j - i));
            slopes.Sort();
            int half = slopes.Count / 2;
            return slopes.Count % 2 == 1 ? slopes[half] : (slopes[half - 1] + slopes[half]) / 2;
        }
    }
}
'@

# Whether memory keeps growing, from samples taken at equal distances. The first quarter is
# warm-up. The trend of the rest is robust against the blocks of 11 MB that Excel takes and
# gives back at any time, which two single readings, or medians of a few, are not.
#
# Choose the amount of work so that the smallest leak worth finding adds much more than the limit:
# one leaked allocation takes at least 32 bytes. docs/TESTING.md has the measured noise.
function Test-MemoryTrend([double[]]$Samples, [double]$LimitMB = 40) {
    if ($Samples.Count -lt 40) { throw "$($Samples.Count) samples are too few for a trend" }
    $settled = [double[]]$Samples[[int][Math]::Floor($Samples.Count / 4)..($Samples.Count - 1)]
    $growth = [XllForge.Trend]::Slope($settled) * ($settled.Count - 1)
    $every = [int][Math]::Ceiling($Samples.Count / 40)
    $shown = for ($i = 0; $i -lt $Samples.Count; $i += $every) { $Samples[$i] }
    Write-Host "      private MB: $($shown -join ' ')"
    return @{
        Ok      = $growth -le $LimitMB
        Growth  = $growth
        Details = '{0:+0.0;-0.0;0.0} MB in the last three quarters of the run, limit {1} MB' -f $growth, $LimitMB
    }
}
