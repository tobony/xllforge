<#
.SYNOPSIS
    Installs the Excel add-in {{PRODUCT}} {{VERSION}} for the current user.
.DESCRIPTION
    Copies the add-in to %APPDATA%\{{PRODUCT}} and adds it to the list of add-ins that Excel
    loads when it starts. Needs no administrator rights. Running it again repairs or
    upgrades the installation. uninstall.ps1 undoes it.
.PARAMETER Unblock
    Removes the mark that Windows puts on downloaded files, from the installed copy only.
    Excel blocks add-ins with this mark, because an add-in is a program with all your
    rights. Use this only if you trust the origin of the file.
.PARAMETER KeepMark
    Installs a marked file as it is. Excel loads it only if its publisher or folder is trusted.
.PARAMETER ExcelPath
    Full path of EXCEL.EXE, if it is not found or if there are several.
#>
[CmdletBinding()]
param(
    [switch]$Unblock,
    [switch]$KeepMark,
    [string]$ExcelPath
)

{{COMMON}}
# Order: the program Windows starts for "excel", Click-to-Run, Windows Installer.
function Find-Excel {
    $found = New-Object System.Collections.ArrayList
    foreach ($hive in 'CurrentUser', 'LocalMachine') {
        foreach ($view in 'Registry64', 'Registry32') {
            $root = [Microsoft.Win32.RegistryKey]::OpenBaseKey($hive, $view)
            $key = $root.OpenSubKey('SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe')
            if ($null -ne $key) { [void]$found.Add([string]$key.GetValue('')) }
        }
    }
    foreach ($view in 'Registry64', 'Registry32') {
        $root = [Microsoft.Win32.RegistryKey]::OpenBaseKey('LocalMachine', $view)
        $key = $root.OpenSubKey('SOFTWARE\Microsoft\Office\ClickToRun\Configuration')
        if ($null -ne $key) { [void]$found.Add("$($key.GetValue('InstallationPath'))\root\Office16\EXCEL.EXE") }
    }
    foreach ($office in '16.0', '15.0', '14.0') {
        foreach ($view in 'Registry64', 'Registry32') {
            $root = [Microsoft.Win32.RegistryKey]::OpenBaseKey('LocalMachine', $view)
            $key = $root.OpenSubKey("SOFTWARE\Microsoft\Office\$office\Excel\InstallRoot")
            if ($null -ne $key) { [void]$found.Add("$($key.GetValue('Path'))\EXCEL.EXE") }
        }
    }
    foreach ($path in $found) {
        $path = $path.Trim('"')
        if ($path -and (Test-Path -LiteralPath $path -PathType Leaf)) { return $path }
    }
    throw 'Excel was not found on this PC. If it is installed, add: -ExcelPath "<full path of EXCEL.EXE>"'
}

# 32 or 64, from the header of the program file.
function Get-Bitness([string]$Path) {
    $stream = [System.IO.File]::Open($Path, 'Open', 'Read', 'ReadWrite, Delete')
    try {
        $reader = New-Object System.IO.BinaryReader($stream)
        $stream.Position = 0x3c
        $stream.Position = $reader.ReadInt32() + 4
        if ($reader.ReadUInt16() -eq 0x14c) { return 32 } else { return 64 }
    }
    finally { $stream.Dispose() }
}

# True for the zones Internet (3) and Restricted sites (4).
function Test-InternetMark([string]$Path) {
    $mark = Get-Content -LiteralPath $Path -Stream 'Zone.Identifier' -ErrorAction SilentlyContinue
    return [bool](@($mark) -match '^\s*ZoneId\s*=\s*[34]\s*$')
}

if ($Unblock -and $KeepMark) { throw 'Use either -Unblock or -KeepMark.' }
if (-not $ExcelPath) { $ExcelPath = Find-Excel }
$excelBitness = Get-Bitness $ExcelPath
$arch = @{ 32 = 'win-x86'; 64 = 'win-x64' }

# Next to this script in a release; in one folder per bitness in a developer's dist folder.
$source = Join-Path $PSScriptRoot "$Product.xll"
if (-not (Test-Path -LiteralPath $source)) {
    $source = Join-Path $PSScriptRoot "$($arch[$excelBitness])\$Product.xll"
}
if (-not (Test-Path -LiteralPath $source)) {
    throw "$source is missing. Extract all files of the zip first."
}
$bitness = Get-Bitness $source
if ($bitness -ne $excelBitness) {
    throw ("This is the $bitness-bit add-in, but Excel on this PC is $excelBitness-bit. Nothing was changed.`r`n" +
        "Use $Product-$Version-$($arch[$excelBitness]).zip instead. (Excel: $ExcelPath)")
}
if ((Test-InternetMark $source) -and -not $Unblock -and -not $KeepMark) {
    throw ("Windows has marked this add-in as downloaded from the internet, and Excel does not load such add-ins.`r`n" +
        "Nothing was changed. An add-in is a program with all your rights, so check first that you trust its origin.`r`n" +
        "Then either`r`n" +
        "  - run in this folder:  .\install.cmd -Unblock`r`n" +
        "  - or right-click the zip, choose Properties, tick Unblock, and extract it again.`r`n" +
        'If the publisher or the folder is trusted in Excel, use -KeepMark instead.')
}
Assert-ExcelClosed

$previous = $null
if (Test-Path -LiteralPath $InstalledXll) {
    $previous = (Get-Item -LiteralPath $InstalledXll).VersionInfo.ProductVersion
}
[void](New-Item -ItemType Directory -Path $InstallDir -Force)
$files = @{ $source = $InstalledXll }
foreach ($name in 'uninstall.ps1', 'uninstall.cmd') {
    $files[(Join-Path $PSScriptRoot $name)] = Join-Path $InstallDir $name
}
$descriptions = Join-Path (Split-Path -Parent $source) $DescriptionFile
$installedDescriptions = Join-Path $InstallDir $DescriptionFile
if (Test-Path -LiteralPath $descriptions) { $files[$descriptions] = $installedDescriptions }
elseif (Test-Path -LiteralPath $installedDescriptions) {
    # They belong to the version that is being replaced.
    Remove-Item -LiteralPath $installedDescriptions -Force
}
foreach ($from in $files.Keys) {
    Copy-Item -LiteralPath $from -Destination $files[$from] -Force
    if ($Unblock) { Unblock-File -LiteralPath $files[$from] }
}

$excelKey = "Software\Microsoft\Office\$((Get-Item -LiteralPath $ExcelPath).VersionInfo.FileMajorPart).0\Excel"
$options = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey("$excelKey\Options")
Set-OpenEntry $options $true
Remove-InactiveEntry $excelKey

Write-Host "Installed $Product $Version for $excelBitness-bit Excel."
if ($previous) { Write-Host "It replaces the installed version $previous." }
Write-Host "Location: $InstalledXll"
Write-Host 'Excel loads it the next time it starts. To remove it, run uninstall.cmd in that folder.'
if (Test-InternetMark $InstalledXll) {
    Write-Host ('WARNING: The file is marked as downloaded from the internet. Unless its publisher or folder ' +
        'is trusted, Excel skips it without a message.') -ForegroundColor Yellow
}
foreach ($entry in Get-OpenEntry $options) {
    $path = Get-EntryPath $entry.Value
    if ($path -ne $InstalledXll -and (Split-Path -Leaf $path) -eq "$Product.xll") {
        Write-Host "WARNING: Excel also loads $path. If that is an older copy, untick it in the Add-ins dialog." -ForegroundColor Yellow
    }
}
$options.Dispose()
exit 0
