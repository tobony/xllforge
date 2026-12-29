<#
.SYNOPSIS
    Removes the Excel add-in {{PRODUCT}} for the current user.
.DESCRIPTION
    Undoes install.ps1: takes the add-in out of Excel's list and deletes the installed
    files. Other add-ins, and files that install.ps1 did not create, stay.
#>
[CmdletBinding()]
param()

{{COMMON}}
Assert-ExcelClosed

# Every Office version, in case Office was upgraded after the installation.
$office = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey('Software\Microsoft\Office')
if ($null -ne $office) {
    foreach ($name in $office.GetSubKeyNames() -match '^\d+\.\d+$') {
        $excelKey = "Software\Microsoft\Office\$name\Excel"
        $options = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey("$excelKey\Options", $true)
        if ($null -ne $options) {
            Set-OpenEntry $options $false
            $options.Dispose()
        }
        Remove-InactiveEntry $excelKey
    }
}

Remove-RealTimeEntry

if (-not (Test-Path -LiteralPath $InstallDir)) {
    Write-Host "$Product is not installed for this user."
    exit 0
}
foreach ($name in "$Product.xll", $DescriptionFile, 'uninstall.ps1', 'uninstall.cmd') {
    $file = Join-Path $InstallDir $name
    if (Test-Path -LiteralPath $file) { Remove-Item -LiteralPath $file -Force }
}
if (@(Get-ChildItem -LiteralPath $InstallDir -Force).Count -eq 0) {
    try { [System.IO.Directory]::Delete($InstallDir) }
    catch { Write-Host "The empty folder $InstallDir is in use and was left." }
}
else { Write-Host "$InstallDir contains other files and was left." }
Write-Host "Removed $Product."
exit 0
