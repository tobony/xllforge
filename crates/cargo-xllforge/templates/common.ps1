Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$Product = '{{PRODUCT}}'
$Version = '{{VERSION}}'
$InstallDir = Join-Path $env:APPDATA $Product
$InstalledXll = Join-Path $InstallDir "$Product.xll"
# Descriptions for the add-in Excel-DNA IntelliSense, if the author ships them.
$DescriptionFile = "$Product.intellisense.xml"

# Expected problems end here: one readable message instead of a PowerShell error record.
trap {
    Write-Host ''
    Write-Host "ERROR: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}

# A loaded add-in cannot be replaced or deleted, and Excel writes its own list of
# add-ins when it closes. Other users' sessions on the same PC do not matter.
function Assert-ExcelClosed {
    $session = (Get-Process -Id $PID).SessionId
    $running = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | Where-Object { $_.SessionId -eq $session })
    if ($running.Count -gt 0) {
        throw ("Excel is running (process $(($running | ForEach-Object { $_.Id }) -join ', ')). Nothing was changed.`r`n" +
            'Save your work, close all Excel windows and run this again. If no window is open, end Excel in the Task Manager.')
    }
}

# The file in an entry such as: /R "C:\Folder\file.xll"
function Get-EntryPath([string]$Entry) {
    return ($Entry -replace '^\s*(/\w+\s+)*', '').Trim().Trim('"')
}

# The values OPEN, OPEN1, OPEN2, ... in the order in which Excel loads them.
function Get-OpenEntry($Options) {
    $Options.GetValueNames() | Where-Object { $_ -match '^OPEN([1-9]\d{0,5})?$' } |
        Sort-Object { [int]('0' + $_.Substring(4)) } | ForEach-Object {
            [pscustomobject]@{
                Name  = $_
                Value = $Options.GetValue($_, $null, 'DoNotExpandEnvironmentNames')
                Kind  = $Options.GetValueKind($_)
            }
        }
}

# Puts the add-in into the list once, or takes it out. The other entries keep their
# content and order. Their numbers can change, because Excel stops at the first gap.
function Set-OpenEntry($Options, [bool]$Present) {
    $old = @(Get-OpenEntry $Options)
    $own = @($old | Where-Object { (Get-EntryPath $_.Value) -eq $InstalledXll })
    if (-not $Present -and $own.Count -eq 0) { return }

    $wanted = [pscustomobject]@{ Name = ''; Value = "/R `"$InstalledXll`""; Kind = [Microsoft.Win32.RegistryValueKind]::String }
    $new = New-Object System.Collections.ArrayList
    $placed = -not $Present
    foreach ($entry in $old) {
        if ((Get-EntryPath $entry.Value) -ne $InstalledXll) { [void]$new.Add($entry) }
        elseif (-not $placed) { [void]$new.Add($wanted); $placed = $true }
    }
    if (-not $placed) { [void]$new.Add($wanted) }

    $names = @(for ($i = 0; $i -lt $new.Count; $i++) { if ($i -eq 0) { 'OPEN' } else { "OPEN$i" } })
    for ($i = 0; $i -lt $new.Count; $i++) { $Options.SetValue($names[$i], $new[$i].Value, $new[$i].Kind) }
    foreach ($entry in $old) { if ($names -notcontains $entry.Name) { $Options.DeleteValue($entry.Name) } }
}

# An add-in with real-time data has entries here while it is loaded, and removes them itself.
# They are left after a crash, until the user signs out.
function Remove-RealTimeEntry {
    foreach ($view in 'Registry64', 'Registry32') {
        $root = [Microsoft.Win32.RegistryKey]::OpenBaseKey('CurrentUser', $view)
        foreach ($path in 'Software\Classes', 'Software\Classes\CLSID') {
            $parent = $root.OpenSubKey($path, $true)
            if ($null -eq $parent) { continue }
            foreach ($name in @($parent.GetSubKeyNames() -match '^(xllforge\.|\{)')) {
                $key = $parent.OpenSubKey($name)
                if ($null -eq $key) { continue }
                $owner = $key.GetValue('xllforge')
                $key.Dispose()
                if ($owner -eq $InstalledXll) { $parent.DeleteSubKeyTree($name, $false) }
            }
            $parent.Dispose()
        }
    }
}

# Excel keeps add-ins that are listed in the dialog but not ticked in this key.
function Remove-InactiveEntry([string]$ExcelKey) {
    $key = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey("$ExcelKey\Add-in Manager", $true)
    if ($null -ne $key) {
        $key.DeleteValue($InstalledXll, $false)
        $key.Dispose()
    }
}
