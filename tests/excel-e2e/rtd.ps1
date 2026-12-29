<#
.SYNOPSIS
    Real-time data of the hello add-in in real Excel: XF.TICK counts up by itself.
.DESCRIPTION
    Never asks Excel to calculate. Sets Excel's interval for real-time data and restores it.
    tests\excel-rtd\run.ps1 has the thorough test. Exit code 0 only if every check passed.
.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File tests\excel-e2e\rtd.ps1 -XllPath dist\win-x64\xllforge-hello.xll
#>
[CmdletBinding()]
param([Parameter(Mandatory = $true)][string]$XllPath)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '..\excel-common.ps1')
. (Join-Path $PSScriptRoot '..\excel-rtd-common.ps1')

$script:failures = 0
function Check([string]$Name, [bool]$Ok, [string]$Details) {
    if (-not $Ok) { $script:failures++ }
    Write-Host ("{0}  {1}{2}" -f $(if ($Ok) { 'PASS' } else { 'FAIL' }), $Name, $(if ($Details) { " ($Details)" }))
}

$before = (Get-RtdRegistration) -join ' '
$throttle = Get-RtdThrottle
$session = $null; $sheet = $null; $watchdog = $null
try {
    $session = Start-ExcelSession
    $watchdog = Start-Watchdog $session 180
    $session.App.RTD.ThrottleInterval = 100
    $sheet = $session.App.Workbooks.Add().Worksheets.Item(1)
    Import-Xll $session (Resolve-Path -LiteralPath $XllPath).ProviderPath
    Check 'the server is registered for this user' ((Get-RtdRegistration) -contains 'xllforge.xllforgehello') ((Get-RtdRegistration) -join ' ')

    $sheet.Range('A1').Formula2 = '=XF.TICK(100)'
    $sheet.Range('A2').Formula2 = '=XF.TICK(100)'
    $sheet.Range('A3').Formula2 = '=XF.TICK(250)'
    $sheet.Range('A4').Formula2 = '=XF.TICK(5)'
    $sheet.Range('A5').Formula2 = '=XF.LASTERROR(A4)'
    $sheet.Range('B1').Formula2 = '=A1*2'
    $values = foreach ($i in 1..5) { Start-Sleep -Milliseconds 500; $sheet.Range('A1').Value2 }
    $rising = $true
    foreach ($i in 1..4) { if ($values[$i] -le $values[$i - 1]) { $rising = $false } }
    Check 'the value rises without recalculation' $rising ($values -join ' ')
    $row = $sheet.Range('A1:B3').Value2
    Check 'equal topics share one value' ($row[1, 1] -eq $row[2, 1]) "$($row[1, 1]) and $($row[2, 1])"
    Check 'another topic has its own' ($row[3, 1] -gt 0 -and $row[3, 1] -lt $row[1, 1]) "$($row[3, 1])"
    Check 'dependent cells follow' ($row[1, 2] -eq 2 * $row[1, 1]) "$($row[1, 2])"
    $text = $sheet.Range('A5').Text
    Check 'errors have a message' ($text -like 'XF.TICK, *!A4: cannot count every 5 ms*') $text
    # A new connection starts at 0, so this shows that the old one had ended.
    $sheet.Range('A1:A5').ClearContents() | Out-Null
    Start-Sleep -Milliseconds 500
    $sheet.Range('A1').Formula2 = '=XF.TICK(100)'
    $again = $sheet.Range('A1').Value2
    Check 'the topic had ended after its last cell' ($again -lt $values[4]) "starts again at $again"
}
catch { Check 'no exception' $false $_.Exception.Message }
finally {
    $sheet = $null
    Stop-ExcelSession $session
    if ($watchdog) { Stop-Process -Id $watchdog.Id -ErrorAction SilentlyContinue }
    if ($session) { Check 'Excel exits normally with a live topic' ($session.Process.ExitCode -eq 0) "exit code $($session.Process.ExitCode)" }
    Restore-RtdThrottle $throttle
}
Check 'nothing is left in the registry' (((Get-RtdRegistration) -join ' ') -eq $before -and (Get-RtdThrottle) -eq $throttle) ((Get-RtdRegistration) -join ' ')
if ($failures) { Write-Host "RTD: FAIL ($failures)"; exit 1 }
Write-Host 'RTD: PASS'
exit 0
