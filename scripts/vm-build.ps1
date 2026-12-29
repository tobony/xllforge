<#
.SYNOPSIS
    Pulls, builds and tests xllforge on a Windows development VM.
.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File scripts\vm-build.ps1 -Excel
#>
[CmdletBinding()]
param(
    [string]$RepoDir,
    [switch]$Excel,
    [switch]$NoPull
)

Set-StrictMode -Version 2.0
# Native tools write progress to stderr, which must not count as a failure.
# Every step checks its exit code instead.
$ErrorActionPreference = 'Continue'

if (-not $RepoDir) { $RepoDir = Split-Path -Parent $PSScriptRoot }
$entryPoints = 'xlAutoOpen,xlAutoClose,xlAutoAdd,xlAutoRemove,xlAutoFree12,xlAddInManagerInfo12'
$steps = New-Object System.Collections.ArrayList
$script:failed = $false

# Runs a step unless an earlier one failed. The block must end with a native
# command, whose exit code decides, or throw.
function Invoke-Step([string]$Name, [scriptblock]$Block) {
    if ($script:failed) {
        [void]$steps.Add([pscustomobject]@{ Step = $Name; Result = 'SKIP'; Seconds = 0 })
        return
    }
    Write-Host "==> $Name"
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $global:LASTEXITCODE = 0
    $ok = $true
    try {
        & $Block | Out-Host
        $ok = $global:LASTEXITCODE -eq 0
    }
    catch {
        Write-Host "ERROR: $($_.Exception.Message)"
        $ok = $false
    }
    if (-not $ok) { $script:failed = $true }
    [void]$steps.Add([pscustomobject]@{
        Step    = $Name
        Result  = $(if ($ok) { 'PASS' } else { 'FAIL' })
        Seconds = [Math]::Round($watch.Elapsed.TotalSeconds, 1)
    })
}

function Get-ExcelPlatform {
    # Read the 64-bit view, so that a 32-bit PowerShell finds the key as well.
    $hklm = [Microsoft.Win32.RegistryKey]::OpenBaseKey('LocalMachine', 'Registry64')
    $key = $hklm.OpenSubKey('SOFTWARE\Microsoft\Office\ClickToRun\Configuration')
    if ($null -eq $key) { throw 'no Click-to-Run Office found; run tests\excel-e2e\run.ps1 by hand' }
    $platform = $key.GetValue('Platform')
    if (@('x64', 'x86') -notcontains $platform) { throw "unexpected Office platform '$platform'" }
    return $platform
}

$cargoBin = Join-Path $env:USERPROFILE '.cargo\bin'
if (($env:PATH -split ';') -notcontains $cargoBin) { $env:PATH = "$cargoBin;$env:PATH" }

Push-Location -LiteralPath $RepoDir -ErrorAction Stop
try {
    if (-not $NoPull) { Invoke-Step 'git pull' { git pull --ff-only } }
    Invoke-Step 'build' { cargo xtask build --target all }
    foreach ($arch in 'x64', 'x86') {
        Invoke-Step "exports $arch" {
            cargo xtask exports "dist/win-$arch/xllforge-hello.xll" --require $entryPoints --forbid-decorated
        }
    }
    Invoke-Step 'version info' {
        foreach ($arch in 'x64', 'x86') {
            $info = (Get-Item "dist\win-$arch\xllforge-hello.xll" -ErrorAction Stop).VersionInfo
            Write-Host "${arch}: $($info.ProductName) $($info.FileVersion), $($info.CompanyName), $($info.OriginalFilename)"
            if ($info.ProductName -ne 'xllforge hello' -or -not $info.FileVersion -or
                $info.OriginalFilename -ne 'xllforge-hello.xll') {
                throw "wrong version information in the $arch XLL"
            }
        }
    }
    Invoke-Step 'descriptions' {
        foreach ($arch in 'x64', 'x86') {
            $file = "$PWD\dist\win-$arch\xllforge-hello.intellisense.xml"
            $xml = New-Object System.Xml.XmlDocument
            $xml.Load($file)
            $count = $xml.GetElementsByTagName('Function', 'http://schemas.excel-dna.net/intellisense/1.0').Count
            Write-Host "${arch}: $count functions described"
            if ($count -ne 15) { throw "expected 15 functions in $file" }
        }
        cargo xtask describe --format markdown -o target\xllforge-hello.md
    }
    Invoke-Step 'mock-test' { cargo xtask mock-test --target all }
    if ($Excel) {
        Invoke-Step 'excel-e2e' {
            $platform = Get-ExcelPlatform
            Write-Host "Office platform: $platform"
            powershell.exe -NoProfile -ExecutionPolicy Bypass -File 'tests\excel-e2e\run.ps1' -XllPath "dist\win-$platform\xllforge-hello.xll"
        }
        Invoke-Step 'excel-e2e real-time data' {
            $platform = Get-ExcelPlatform
            powershell.exe -NoProfile -ExecutionPolicy Bypass -File 'tests\excel-e2e\rtd.ps1' -XllPath "dist\win-$platform\xllforge-hello.xll"
        }
    }
    $commit = git rev-parse --short HEAD
}
finally { Pop-Location }

Write-Host ''
Write-Host "Summary for $commit"
$steps | Format-Table -AutoSize | Out-String | Write-Host
if ($script:failed) { Write-Host 'RESULT: FAIL'; exit 1 }
Write-Host 'RESULT: PASS'
exit 0
