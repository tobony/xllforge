# Shared by the scripts that test real-time data. Dot-source it after excel-common.ps1.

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
    $classes = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey('Software\Classes')
    return @($classes.GetSubKeyNames() | Where-Object { $_ -like 'xllforge.*' })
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
