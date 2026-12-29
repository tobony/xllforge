# Shared by the scripts that test real-time data. Dot-source it after excel-common.ps1.

# Excel rejects calls of other programs for some milliseconds while it fetches values. This is
# the usual answer of COM clients: wait and try again. It counts how often that happens.
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
namespace XllForge {
    [ComImport, Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface IOleMessageFilter {
        [PreserveSig] int HandleInComingCall(int type, IntPtr caller, int time, IntPtr info);
        [PreserveSig] int RetryRejectedCall(IntPtr callee, int time, int type);
        [PreserveSig] int MessagePending(IntPtr callee, int time, int type);
    }
    public class RetryFilter : IOleMessageFilter {
        public static int Retries;
        public static int Longest;
        static RetryFilter current;
        [DllImport("ole32.dll")] static extern int CoRegisterMessageFilter(IOleMessageFilter filter, out IOleMessageFilter old);
        public static void Register() {
            IOleMessageFilter old;
            current = new RetryFilter();
            Marshal.ThrowExceptionForHR(CoRegisterMessageFilter(current, out old));
        }
        int IOleMessageFilter.HandleInComingCall(int type, IntPtr caller, int time, IntPtr info) { return 0; }
        // The time is that since the call began. Gives up after 20 s; 0 to 99 means at once.
        int IOleMessageFilter.RetryRejectedCall(IntPtr callee, int time, int type) {
            Retries++;
            if (time > Longest) Longest = time;
            if (time > 20000) return -1;
            System.Threading.Thread.Sleep(5);
            return 0;
        }
        int IOleMessageFilter.MessagePending(IntPtr callee, int time, int type) { return 2; }
    }
}
'@
[XllForge.RetryFilter]::Register()

$RtdTrace = Join-Path $env:TEMP 'xllforge-rtd-trace.txt'
$RtdOptions = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Options'
$RtdValue = 'RTDThrottleInterval'

# Excel keeps the interval in the registry, so it must be put back.
function Get-RtdThrottle {
    $key = Get-Item -LiteralPath $RtdOptions
    if ($key.GetValueNames() -contains $RtdValue) { return $key.GetValue($RtdValue) }
    return $null
}

# Call when Excel is closed: it writes the value when it exits.
function Restore-RtdThrottle($Original) {
    if ($null -eq $Original) { Remove-ItemProperty -LiteralPath $RtdOptions -Name $RtdValue -ErrorAction SilentlyContinue }
    else { Set-ItemProperty -LiteralPath $RtdOptions -Name $RtdValue -Value $Original }
}

# Every entry that xllforge makes, in any process.
function Get-RtdRegistration {
    $found = @()
    foreach ($path in 'Software\Classes', 'Software\Classes\CLSID', 'Software\Classes\Wow6432Node\CLSID') {
        $parent = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($path)
        if ($null -eq $parent) { continue }
        foreach ($name in $parent.GetSubKeyNames() -match '^(xllforge\.|\{)') {
            $key = $parent.OpenSubKey($name)
            if ($null -ne $key -and $null -ne $key.GetValue('xllforge')) { $found += $name }
        }
    }
    return $found
}

function Start-RtdTrace { Set-Content -LiteralPath $RtdTrace -Value '' -Encoding ascii -NoNewline }
function Stop-RtdTrace { Remove-Item -LiteralPath $RtdTrace -ErrorAction SilentlyContinue }
function Get-RtdTrace {
    $stream = [System.IO.File]::Open($RtdTrace, 'Open', 'Read', 'ReadWrite, Delete')
    try { return (New-Object System.IO.StreamReader($stream)).ReadToEnd() -split "\r?\n" | Where-Object { $_ } }
    finally { $stream.Dispose() }
}

# Waits until the block returns true. Returns whether it did.
function Wait-Until([scriptblock]$Condition, [int]$Seconds = 15) {
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    while ($watch.Elapsed.TotalSeconds -lt $Seconds) {
        if (& $Condition) { return $true }
        Start-Sleep -Milliseconds 50
    }
    return $false
}
