<#
.SYNOPSIS
    Measures how Excel stores and reads its list of add-ins, for docs/ABI-NOTES.md.
.DESCRIPTION
    Changes HKCU\Software\Microsoft\Office\16.0\Excel\Options and Add-in Manager and
    restores both at the end. Close Excel first.
.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File tests\excel-probe\startup.ps1 -XllPath dist\win-x64\xllforge-hello.xll
#>
[CmdletBinding()]
param([Parameter(Mandatory = $true)][string]$XllPath)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '..\excel-common.ps1')
. (Join-Path $PSScriptRoot '..\excel-startup.ps1')

if (Get-Process -Name EXCEL -ErrorAction SilentlyContinue) { throw 'close Excel first' }
$work = Join-Path $env:TEMP "xllforge probe $PID"   # with spaces on purpose
[void](New-Item -ItemType Directory -Path $work)
$one = Join-Path $work 'one.xll'
Copy-Item -LiteralPath $XllPath -Destination $one
$options = "HKCU:\$($ExcelKeys[0])"
$before = Get-ExcelRegistry

function Show([string]$Title) {
    Write-Host "--- $Title"
    Format-ExcelRegistry (Get-ExcelRegistry) -AddInsOnly | ForEach-Object { Write-Host "  $_" }
}

# Writes the entries, starts Excel normally and says whether the add-in was loaded.
function Test-Start([string]$Title, [hashtable]$Entries) {
    Restore-ExcelRegistry $before
    foreach ($name in $Entries.Keys) { Set-ItemProperty -LiteralPath $options -Name $name -Value $Entries[$name] }
    $session = $null
    try {
        $session = Start-ExcelNormally $work 40
        Write-Host "$Title => XF.ADD(2,3) = $(Get-FormulaValue $session '=XF.ADD(2,3)')"
        foreach ($addIn in $session.App.AddIns) {
            if ($addIn.FullName -like "$work*") { Write-Host "  listed: $($addIn.FullName), Installed = $($addIn.Installed)" }
        }
        $addIn = $null
    }
    catch { Write-Host "$Title => $($_.Exception.Message)" }
    finally { Stop-ExcelSession $session }
    Show "after exit"
}

try {
    Show 'before'
    # What the Add-ins dialog does.
    foreach ($installed in $true, $false) {
        $session = Start-ExcelSession
        try {
            [void]$session.App.Workbooks.Add()
            $addIn = $session.App.AddIns.Add($one, $false)
            $addIn.Installed = $installed
            $addIn = $null
            Show "Installed = $installed, Excel still running"
        }
        finally { $addIn = $null; Stop-ExcelSession $session }
        Show "Installed = $installed, after exit"
    }
    $quoted = "/R `"$one`""

    # Unticking an add-in that was loaded at startup.
    Restore-ExcelRegistry $before
    Set-ItemProperty -LiteralPath $options -Name OPEN -Value $quoted
    $session = Start-ExcelNormally $work
    try {
        foreach ($addIn in $session.App.AddIns) { if ($addIn.FullName -eq $one) { $addIn.Installed = $false } }
    }
    finally { $addIn = $null; Stop-ExcelSession $session }
    Show 'unticked in a normal session, after exit'

    # Changes made by another program while Excel runs.
    Restore-ExcelRegistry $before
    $session = Start-ExcelNormally $work
    try { Set-ItemProperty -LiteralPath $options -Name OPEN -Value $quoted }
    finally { Stop-ExcelSession $session }
    Show 'OPEN added while Excel was running, after exit'
    $session = Start-ExcelNormally $work
    try { Remove-ItemProperty -LiteralPath $options -Name OPEN }
    finally { Stop-ExcelSession $session }
    Show 'OPEN removed while Excel was running, after exit'

    Test-Start '/R and quotes' @{ OPEN = $quoted }
    Test-Start 'quotes only' @{ OPEN = "`"$one`"" }
    Test-Start 'gap: OPEN1 without OPEN' @{ OPEN1 = $quoted }
    Test-Start 'gap: OPEN2 without OPEN and OPEN1' @{ OPEN2 = $quoted }
    Test-Start 'same entry twice' @{ OPEN = $quoted; OPEN1 = $quoted }
    Test-Start 'missing file first' @{ OPEN = "/R `"$work\gone.xll`""; OPEN1 = $quoted }
}
finally {
    Restore-ExcelRegistry $before
    Remove-Item -LiteralPath $work -Recurse -Force
    Show 'restored'
}
