<#
.SYNOPSIS
    Tests the release zips of the hello add-in: install, start Excel normally, uninstall.
.DESCRIPTION
    Needs 64-bit Excel, which must be closed, and dist\*.zip from `cargo xtask package`.
    Excel's list of add-ins is recorded first and restored at the end, and the script
    fails if anything is different afterwards. Exit code 0 only if every check passed.
.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File tests\install-e2e\run.ps1
#>
[CmdletBinding()]
param([string]$Dist)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '..\excel-common.ps1')
. (Join-Path $PSScriptRoot '..\excel-startup.ps1')
. (Join-Path $PSScriptRoot '..\excel-rtd-common.ps1')

$repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
if (-not $Dist) { $Dist = Join-Path $repo 'dist' }
$NameError = -2146826259   # CVErr(2029), #NAME?
$product = 'xllforge-hello'
$folder = Join-Path $env:APPDATA $product
$installed = Join-Path $folder "$product.xll"
$own = "/R `"$installed`""
$options = "HKCU:\$($ExcelKeys[0])"
$inactive = "HKCU:\$($ExcelKeys[1])"
$work = Join-Path $env:TEMP "xllforge install e2e $PID"   # with spaces on purpose

if (Get-Process -Name EXCEL -ErrorAction SilentlyContinue) { throw 'close Excel first' }
if (Test-Path -LiteralPath $folder) { throw "$folder exists; uninstall $product first" }

$script:passed = 0
$script:failures = @()
function Check([string]$Name, [bool]$Ok, [string]$Detail = '') {
    Write-Host "$(if ($Ok) { 'PASS' } else { 'FAIL' })  $Name$(if ($Detail) { "  ($Detail)" })"
    if ($Ok) { $script:passed++ } else { $script:failures += $Name }
}

# Runs a script or cmd wrapper like a user would. Code and Text are the result.
function Invoke-Installer([string]$File, [string[]]$Arguments = @(), [string]$Directory = $env:TEMP) {
    Push-Location -LiteralPath $Directory
    try {
        $ErrorActionPreference = 'Continue'   # native stderr is not a failure
        if ($File -like '*.cmd') { $text = $null | & $File @Arguments 2>&1 | Out-String }
        else { $text = powershell.exe -NoProfile -ExecutionPolicy Bypass -File $File @Arguments 2>&1 | Out-String }
        $code = $LASTEXITCODE
    }
    finally { Pop-Location }
    $text.Trim() -split "`r?`n" | ForEach-Object { Write-Host "      | $_" }
    return [pscustomobject]@{ Code = $code; Text = $text }
}

# "OPEN=value" for each entry, in Excel's order.
function Get-Entries {
    $key = Get-Item -LiteralPath $options
    return @($key.GetValueNames() | Where-Object { $_ -match '^OPEN\d*$' } | Sort-Object { [int]"0$($_.Substring(4))" } |
        ForEach-Object { "$_=$($key.GetValue($_))" })
}
function Test-Entries([string[]]$Expected) { return ((Get-Entries) -join "`n") -ceq ($Expected -join "`n") }

# Starts Excel normally and returns the value of the formula and what Excel showed.
function Measure-Excel([string]$Formula, [string]$Workbook) {
    $session = Start-ExcelNormally $work
    try {
        $result = [pscustomobject]@{ Value = Get-FormulaValue $session $Formula; Dialogs = $session.Dialogs; WorkbookLoaded = $false }
        if ($Workbook) { try { $result.WorkbookLoaded = $null -ne $session.App.Workbooks.Item($Workbook) } catch { } }
        return $result
    }
    finally { Stop-ExcelSession $session }
}

$before = Get-ExcelRegistry
Write-Host 'Before:'
Format-ExcelRegistry $before | Write-Host
[void](New-Item -ItemType Directory -Path $work)
$session = $null
try {
    $x64 = Join-Path $work 'x64'
    $x86 = Join-Path $work 'x86'
    foreach ($arch in 'x64', 'x86') {
        $zip = @(Get-ChildItem -LiteralPath $Dist -Filter "$product-*-win-$arch.zip")
        if ($zip.Count -ne 1) { throw "expected one $arch zip in $Dist" }
        Expand-Archive -LiteralPath $zip[0].FullName -DestinationPath (Join-Path $work $arch)
    }
    $source = Join-Path $x64 "$product.xll"
    $hash = (Get-FileHash -LiteralPath $source).Hash

    Write-Host '== First installation'
    Check 'function unknown before the installation' ((Measure-Excel '=XF.ADD(2,3)').Value -eq $NameError)
    $run = Invoke-Installer "$x64\install.ps1"
    Check 'install.ps1 succeeds' ($run.Code -eq 0)
    $descriptions = "$product.intellisense.xml"
    Check 'descriptions installed next to the XLL' ((Get-FileHash -LiteralPath "$folder\$descriptions").Hash -eq (Get-FileHash -LiteralPath "$x64\$descriptions").Hash)
    Check 'one entry' (Test-Entries "OPEN=$own") ((Get-Entries) -join '; ')
    $excel = Measure-Excel '=XF.ADD(2,3)'
    Check 'Excel loads it at startup: =XF.ADD(2,3) is 5' ($excel.Value -eq 5) "$($excel.Value) $($excel.Dialogs)"
    Check 'entry unchanged after Excel closed' (Test-Entries "OPEN=$own")
    $excel = Measure-Excel '=XF.TICK(100)'
    Check 'real-time data works, and leaves nothing in the registry' ($excel.Value -ge 0 -and @(Get-RtdRegistration).Count -eq 0) "$($excel.Value)"
    $run = Invoke-Installer "$x64\install.ps1"
    Check 'second installation succeeds and leaves one entry' ($run.Code -eq 0 -and (Test-Entries "OPEN=$own"))

    Write-Host '== Uninstallation'
    $run = Invoke-Installer "$x64\uninstall.ps1"
    Check 'uninstall.ps1 succeeds' ($run.Code -eq 0)
    Check 'no entry left' (Test-Entries @())
    Check 'folder removed' (-not (Test-Path -LiteralPath $folder))
    $excel = Measure-Excel '=XF.ADD(2,3)'
    Check 'function gone: #NAME?, no message' ($excel.Value -eq $NameError -and $excel.Dialogs.Count -eq 0)

    Write-Host '== Wrong bitness'
    $state = (Format-ExcelRegistry (Get-ExcelRegistry)) -join "`n"
    $run = Invoke-Installer "$x86\install.ps1"
    Check 'x86 package refused with the reason' ($run.Code -eq 1 -and $run.Text -match '32-bit add-in, but Excel on this PC is 64-bit' -and $run.Text -match 'win-x64\.zip')
    Check 'nothing changed' (-not (Test-Path -LiteralPath $folder) -and ((Format-ExcelRegistry (Get-ExcelRegistry)) -join "`n") -ceq $state)

    Write-Host '== Excel running'
    $session = Start-ExcelNormally $work
    try {
        $run = Invoke-Installer "$x64\install.ps1"
        Check 'install refused, names the process' ($run.Code -eq 1 -and $run.Text -match "Excel is running \(process $($session.Process.Id)\)")
        Check 'nothing changed' (-not (Test-Path -LiteralPath $folder) -and (Test-Entries @()))
    }
    finally { Stop-ExcelSession $session; $session = $null }

    Write-Host '== Other add-ins, cmd wrappers'
    $others = @{}
    $session = Start-ExcelSession
    try {
        foreach ($name in 'other one', 'other two') {
            $others[$name] = Join-Path $work "$name.xlam"
            $session.App.Workbooks.Add().SaveAs($others[$name], 55)   # xlOpenXMLAddIn
        }
    }
    finally { Stop-ExcelSession $session; $session = $null }
    $one = "`"$($others['other one'])`""
    $two = "`"$($others['other two'])`""
    Set-ItemProperty -LiteralPath $options -Name OPEN -Value $one
    $run = Invoke-Installer "$x64\install.cmd"
    Check 'install.cmd succeeds' ($run.Code -eq 0)
    Check 'other entry kept, own entry added' (Test-Entries "OPEN=$one", "OPEN1=$own") ((Get-Entries) -join '; ')
    $excel = Measure-Excel '=XF.ADD(2,3)' 'other one.xlam'
    Check 'Excel loads both' ($excel.Value -eq 5 -and $excel.WorkbookLoaded)

    # An older version, unticked by the user, listed twice, between two other add-ins.
    [System.IO.File]::WriteAllText($installed, 'old version')
    Set-ItemProperty -LiteralPath $options -Name OPEN2 -Value $two
    Set-ItemProperty -LiteralPath $options -Name OPEN3 -Value "`"$installed`""
    if (-not (Test-Path -LiteralPath $inactive)) { [void](New-Item -Path $inactive) }
    [Microsoft.Win32.Registry]::SetValue("HKEY_CURRENT_USER\$($ExcelKeys[1])", $installed, '')
    $run = Invoke-Installer "$x64\install.cmd"
    Check 'upgrade succeeds' ($run.Code -eq 0)
    Check 'upgrade leaves one own entry in its place' (Test-Entries "OPEN=$one", "OPEN1=$own", "OPEN2=$two") ((Get-Entries) -join '; ')
    Check 'inactive entry removed' ((Get-Item -LiteralPath $inactive).GetValueNames() -notcontains $installed)
    Check 'file replaced' ((Get-FileHash -LiteralPath $installed).Hash -eq $hash)
    $excel = Measure-Excel '=XF.ADD(2,3)' 'other two.xlam'
    Check 'Excel loads all three' ($excel.Value -eq 5 -and $excel.WorkbookLoaded)

    $run = Invoke-Installer "$folder\uninstall.cmd" @() $folder
    Check 'installed uninstall.cmd succeeds without cmd errors' ($run.Code -eq 0 -and $run.Text -notmatch 'cannot be found') "code $($run.Code)"
    Check 'other entries renumbered without a gap' (Test-Entries "OPEN=$one", "OPEN1=$two") ((Get-Entries) -join '; ')
    if (Test-Path -LiteralPath $folder) {
        # This script was in the folder, so Windows could not delete it.
        Check 'folder is empty' (@(Get-ChildItem -LiteralPath $folder -Force).Count -eq 0)
        Remove-Item -LiteralPath $folder
    }
    $excel = Measure-Excel '=XF.ADD(2,3)' 'other two.xlam'
    Check 'function gone, the other add-in still loads' ($excel.Value -eq $NameError -and $excel.WorkbookLoaded)
    Restore-ExcelRegistry $before

    Write-Host '== Mark of the web'
    Set-Content -LiteralPath $source -Stream 'Zone.Identifier' -Value '[ZoneTransfer]', 'ZoneId=3'
    $run = Invoke-Installer "$x64\install.ps1"
    Check 'marked file refused, names -Unblock' ($run.Code -eq 1 -and $run.Text -match 'install\.cmd -Unblock')
    Check 'nothing changed' (-not (Test-Path -LiteralPath $folder) -and (Test-Entries @()))
    $run = Invoke-Installer "$x64\install.ps1" '-KeepMark'
    Check '-KeepMark keeps the mark' ($run.Code -eq 0 -and [bool](Get-Item -LiteralPath $installed -Stream 'Zone.Identifier' -ErrorAction SilentlyContinue))
    $excel = Measure-Excel '=XF.ADD(2,3)'
    # At startup Excel says nothing; see tests\excel-probe\blocked.ps1.
    Check 'Excel does not load the marked file' ($excel.Value -eq $NameError) "$($excel.Value)"
    Check '-KeepMark warns about that' ($run.Text -match 'without a message')
    $run = Invoke-Installer "$x64\install.cmd" '-Unblock'
    $marks = @($installed, $source | ForEach-Object { [bool](Get-Item -LiteralPath $_ -Stream 'Zone.Identifier' -ErrorAction SilentlyContinue) })
    Check '-Unblock clears the installed copy only' ($run.Code -eq 0 -and -not $marks[0] -and $marks[1])
    $excel = Measure-Excel '=XF.ADD(2,3)'
    Check 'Excel loads the unblocked file' ($excel.Value -eq 5) "$($excel.Value) $($excel.Dialogs)"
    $run = Invoke-Installer "$x64\uninstall.cmd"
    Check 'uninstall.cmd succeeds' ($run.Code -eq 0 -and -not (Test-Path -LiteralPath $folder) -and (Test-Entries @()))

    Write-Host '== Developer commands'
    # The tool must cope with the module path of PowerShell 7.
    $modulePath = $env:PSModulePath
    $env:PSModulePath = 'C:\nowhere'
    Push-Location -LiteralPath $repo
    try {
        $ErrorActionPreference = 'Continue'
        cargo xtask install 2>&1 | ForEach-Object { Write-Host "      | $_" }
        $code = $LASTEXITCODE
    }
    finally { $ErrorActionPreference = 'Stop'; $env:PSModulePath = $modulePath; Pop-Location }
    Check 'install of dist\win-x64' ($code -eq 0 -and (Test-Path -LiteralPath "$folder\$descriptions") -and (Test-Entries "OPEN=$own"))
    $excel = Measure-Excel '=XF.ADD(2,3)'
    Check 'Excel loads it' ($excel.Value -eq 5) "$($excel.Value)"
    Push-Location -LiteralPath $repo
    try {
        $ErrorActionPreference = 'Continue'
        cargo xtask uninstall 2>&1 | ForEach-Object { Write-Host "      | $_" }
        $code = $LASTEXITCODE
    }
    finally { $ErrorActionPreference = 'Stop'; Pop-Location }
    Check 'uninstall' ($code -eq 0 -and (Test-Entries @()) -and -not (Test-Path -LiteralPath $folder))
}
catch {
    Write-Host "ERROR: $($_.Exception.Message) $($_.ScriptStackTrace)"
    $script:failures += 'script error'
}
finally {
    Stop-ExcelSession $session
    if (Test-Path -LiteralPath $folder) { Remove-Item -LiteralPath $folder -Recurse -Force }
    Restore-ExcelRegistry $before
    Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
}

$after = Get-ExcelRegistry
Write-Host 'After:'
Format-ExcelRegistry $after | Write-Host
Check 'registry as before' (((Format-ExcelRegistry $after) -join "`n") -ceq ((Format-ExcelRegistry $before) -join "`n"))
Check 'no files and no Excel left' (-not (Test-Path -LiteralPath $folder) -and -not (Test-Path -LiteralPath $work) -and
    -not (Get-Process -Name EXCEL -ErrorAction SilentlyContinue))

Write-Host "$script:passed passed, $($script:failures.Count) failed"
if ($script:failures.Count -gt 0) { Write-Host "Failed: $($script:failures -join '; ')"; Write-Host 'RESULT: FAIL'; exit 1 }
Write-Host 'RESULT: PASS'
exit 0
