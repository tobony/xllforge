<#
.SYNOPSIS
    Shows how Excel treats an add-in with the mark of the web, for docs/INSTALL.md.
.DESCRIPTION
    At startup from the add-in list, and opened like a document. Restores the list.
.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File tests\excel-probe\blocked.ps1 -XllPath dist\win-x64\xllforge-hello.xll
#>
[CmdletBinding()]
param([Parameter(Mandatory = $true)][string]$XllPath)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '..\excel-common.ps1')
. (Join-Path $PSScriptRoot '..\excel-startup.ps1')

if (Get-Process -Name EXCEL -ErrorAction SilentlyContinue) { throw 'close Excel first' }
$work = Join-Path $env:TEMP "xllforge blocked $PID"
[void](New-Item -ItemType Directory -Path $work)
$xll = Join-Path $work 'marked.xll'
Copy-Item -LiteralPath $XllPath -Destination $xll
Set-Content -LiteralPath $xll -Stream 'Zone.Identifier' -Value '[ZoneTransfer]', 'ZoneId=3'
$before = Get-ExcelRegistry
$session = $null
$process = $null
try {
    Set-ItemProperty -LiteralPath "HKCU:\$($ExcelKeys[0])" -Name OPEN -Value "/R `"$xll`""
    $session = Start-ExcelNormally $work
    Start-Sleep -Seconds 5
    Write-Host "Startup: XF.ADD(2,3) = $(Get-FormulaValue $session '=XF.ADD(2,3)')"
    Write-Host "Messages before the workbook: $($session.Dialogs -join ' || ')"
    Write-Host "Windows: $([XllForge.Windows]::Describe($session.Process.Id) -join ' | ')"
    Write-Host "Message now: $(Close-ExcelDialog $session.Process.Id)"
    Stop-ExcelSession $session
    $session = $null
    Format-ExcelRegistry (Get-ExcelRegistry) -AddInsOnly | Write-Host
    Restore-ExcelRegistry $before

    $exe = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe').'(default)'
    $process = Start-Process -FilePath $exe -ArgumentList '/x', "`"$xll`"" -PassThru
    [void]$process.Handle
    for ($i = 0; $i -lt 20; $i++) {
        Start-Sleep -Seconds 1
        $text = Close-ExcelDialog $process.Id
        if ($text) { break }
    }
    Write-Host "Opened as a file: $text"
}
finally {
    Stop-ExcelSession $session
    if ($null -ne $process -and -not $process.HasExited) {
        Start-Sleep -Seconds 2
        [void]$process.CloseMainWindow()
        if (-not $process.WaitForExit(20000)) { $process.Kill(); [void]$process.WaitForExit(5000); Write-Host 'killed' }
    }
    Restore-ExcelRegistry $before
    Remove-Item -LiteralPath $work -Recurse -Force
}
