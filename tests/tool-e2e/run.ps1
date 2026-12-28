<#
.SYNOPSIS
    Tests `cargo xllforge` on Windows like a new user would use it.
.DESCRIPTION
    Installs the tool from this checkout into the user profile, creates an add-in
    outside the repository, builds and packages it, and checks the exports and the
    version information. Exit code 0 only if every check passed.
.PARAMETER WorkDir
    A directory that does not exist yet. It is removed at the end unless -Keep is given.
.PARAMETER Excel
    Also loads the 64-bit add-in in Excel, which must be 64-bit and closed, then
    installs and uninstalls it for the current user.
.PARAMETER IntelliSense
    Also runs tests\intellisense-e2e with the 64-bit add-in, which needs the internet.
.PARAMETER Thumbprint
    Also signs with this certificate, without verifying its chain.
.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File tests\tool-e2e\run.ps1 -Excel
#>
[CmdletBinding()]
param(
    [string]$WorkDir = (Join-Path $env:TEMP "xllforge-tool-e2e-$PID"),
    [string]$Thumbprint,
    [switch]$Excel,
    [switch]$IntelliSense,
    [switch]$Keep
)

Set-StrictMode -Version 2.0
# Native tools write progress to stderr; exit codes are checked instead.
$ErrorActionPreference = 'Continue'

$repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$xlls = 'dist\win-x64\demo.xll', 'dist\win-x86\demo.xll'

function Invoke-Native([string]$Name, [scriptblock]$Block) {
    Write-Host "==> $Name"
    & $Block | Out-Host
    if ($LASTEXITCODE -ne 0) { throw "$Name failed with exit code $LASTEXITCODE" }
}

function Assert-VersionInfo([string]$Company) {
    foreach ($xll in $xlls) {
        $info = (Get-Item $xll -ErrorAction Stop).VersionInfo
        Write-Host "==> version information of $xll"
        $info | Format-List ProductName, FileVersion, ProductVersion, CompanyName, FileDescription, OriginalFilename |
            Out-String | ForEach-Object { $_.Trim() } | Write-Host
        $actual = $info.ProductName, $info.FileVersion, $info.ProductVersion, "$($info.CompanyName)",
            $info.FileDescription, $info.OriginalFilename, $info.FileMinorPart, $info.IsPreRelease
        $wanted = 'demo', '0.1.0', '0.1.0', $Company, 'demo add-in for Excel', 'demo.xll', 1, $false
        if (($actual -join '|') -cne ($wanted -join '|')) {
            throw "wrong version information: $($actual -join '|')"
        }
    }
}

$cargoBin = Join-Path $env:USERPROFILE '.cargo\bin'
if (($env:PATH -split ';') -notcontains $cargoBin) { $env:PATH = "$cargoBin;$env:PATH" }

if (Test-Path -LiteralPath $WorkDir) { Write-Host "ERROR: $WorkDir exists"; exit 1 }
[void](New-Item -ItemType Directory -Path $WorkDir -ErrorAction Stop)
$ok = $false
Push-Location -LiteralPath $WorkDir
try {
    Invoke-Native 'cargo install' { cargo install --quiet --locked --path "$repo\crates\cargo-xllforge" --force }
    Invoke-Native 'new' { cargo xllforge new demo --xllforge-path $repo }
    Set-Location demo
    Invoke-Native 'build' { cargo xllforge build --release --target all }
    foreach ($xll in $xlls) {
        Invoke-Native "exports $xll" {
            cargo xllforge exports $xll --require 'xlAutoOpen,xlAutoFree12,xf_demo_add' --forbid-decorated
        }
    }
    Assert-VersionInfo ''

    Invoke-Native 'describe' { cargo xllforge describe --format markdown -o FUNCTIONS.md }
    if ([IO.File]::ReadAllText("$PWD\FUNCTIONS.md") -notmatch '=DEMO\.ADD\(a, b\)') { throw 'DEMO.ADD is not in FUNCTIONS.md' }
    foreach ($xll in $xlls) {
        $file = "$PWD\" + ($xll -replace '\.xll$', '.intellisense.xml')
        if ([IO.File]::ReadAllText($file) -notmatch 'Name="b" Description="Second number"') { throw "no description of b in $file" }
    }

    # Changed metadata must reach the file without a clean build.
    $manifest = [IO.File]::ReadAllText("$PWD\Cargo.toml")
    $manifest = $manifest.Replace('# authors = ["Your name or company"]', 'authors = ["Example Ltd <a@example.com>"]')
    [IO.File]::WriteAllText("$PWD\Cargo.toml", $manifest)
    Invoke-Native 'package' { cargo xllforge package }
    Assert-VersionInfo 'Example Ltd'

    if ($Thumbprint) {
        Invoke-Native 'sign' { cargo xllforge sign --thumbprint $Thumbprint --no-verify }
        foreach ($xll in $xlls) {
            $signature = Get-AuthenticodeSignature $xll
            Write-Host "$xll signed by $($signature.SignerCertificate.Subject), status $($signature.Status)"
            if ($null -eq $signature.SignerCertificate -or $signature.SignerCertificate.Thumbprint -ne $Thumbprint) {
                throw "$xll is not signed with $Thumbprint"
            }
        }
        Assert-VersionInfo 'Example Ltd'
        Invoke-Native 'package --no-build' { cargo xllforge package --no-build }
    }
    if ($IntelliSense) {
        Invoke-Native 'IntelliSense' {
            powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$repo\tests\intellisense-e2e\run.ps1" -XllPath $xlls[0]
        }
    }
    if ($Excel) {
        Invoke-Native 'Excel' {
            powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$repo\tests\excel-e2e\run.ps1" -XllPath $xlls[0] -Formula '=DEMO.ADD(2,3)' -Expected 5
        }
        # Loading at startup is tested by tests\install-e2e\run.ps1.
        $installed = "$env:APPDATA\demo\demo.xll"
        Invoke-Native 'install' { cargo xllforge install }
        if (-not (Test-Path -LiteralPath $installed)) { throw "$installed is missing" }
        Invoke-Native 'uninstall' { cargo xllforge uninstall }
        if (Test-Path -LiteralPath $installed) { throw "$installed was left" }
    }
    $ok = $true
}
catch { Write-Host "ERROR: $($_.Exception.Message)" }
finally {
    Pop-Location
    if (-not $Keep) { Remove-Item -LiteralPath $WorkDir -Recurse -Force }
}
if ($ok) { Write-Host 'RESULT: PASS'; exit 0 }
Write-Host 'RESULT: FAIL'
exit 1
