<#
.SYNOPSIS
    Tests the description file of an add-in with the real Excel-DNA IntelliSense in Excel.
.DESCRIPTION
    Downloads two files of the official release 1.9.0 to a temporary folder and checks their
    SHA-256: the parser (NuGet) and the add-in for 64-bit Excel (GitHub). Then it
    1. compares the .intellisense.xml, read by the official parser, with what the add-in
       registers in xll-mock-host and with "cargo xtask describe",
    2. starts Excel, loads both add-ins, types a formula and reads the tooltip from the
       screen with the text recognition of Windows,
    3. repeats that without the file, where no tooltip may appear.
    Nothing is registered for startup, and everything is deleted at the end. It types and
    takes screenshots, so leave mouse and keyboard alone. Needs 64-bit Excel, closed, an
    unlocked desktop and the English text recognition of Windows.
    Exit code 0 only if every check passed.
.PARAMETER XllPath
    A 64-bit add-in with its .intellisense.xml, which must contain a function with two
    described arguments.
.PARAMETER Screenshots
    Keeps the screenshots in this folder.
.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File tests\intellisense-e2e\run.ps1
#>
[CmdletBinding()]
param([string]$XllPath, [string]$Screenshots)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
. (Join-Path $PSScriptRoot '..\excel-common.ps1')
. (Join-Path $PSScriptRoot '..\excel-startup.ps1')
. (Join-Path $PSScriptRoot 'desktop.ps1')

$downloads = @{
    'intellisense.xll' = @('https://github.com/Excel-DNA/IntelliSense/releases/download/v1.9.0/ExcelDna.IntelliSense64.xll',
        '311E8A0520330EC0C5868EFA2D97E37DF3401AEDED3481014336DD8308A79A8A')
    'parser.zip'       = @('https://www.nuget.org/api/v2/package/ExcelDna.IntelliSense/1.9.0',
        '02A59FE7559F82C4200613539906F5BDBEDE2889B194B2F8F86FEFB7F4FC3E94')
}
$repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
if (-not $XllPath) { $XllPath = Join-Path $repo 'dist\win-x64\xllforge-hello.xll' }
$XllPath = (Resolve-Path -LiteralPath $XllPath).Path
$name = [System.IO.Path]::GetFileNameWithoutExtension($XllPath)
$xmlPath = Join-Path (Split-Path -Parent $XllPath) "$name.intellisense.xml"
$work = Join-Path $env:TEMP "xllforge-intellisense-$PID"
if (Get-Process -Name EXCEL -ErrorAction SilentlyContinue) { throw 'close Excel first' }

$script:passed = 0
$script:failures = @()
function Check([string]$Name, [bool]$Ok, [string]$Detail = '') {
    Write-Host "$(if ($Ok) { 'PASS' } else { 'FAIL' })  $Name$(if ($Detail) { "  ($Detail)" })"
    if ($Ok) { $script:passed++ } else { $script:failures += $Name }
}

function Read-Text([string]$Path) {
    # Excel keeps the log open.
    $stream = [System.IO.File]::Open($Path, 'Open', 'Read', 'ReadWrite')
    try { return (New-Object System.IO.StreamReader($stream)).ReadToEnd() } finally { $stream.Dispose() }
}

# One line per function: name|help|argument=help|...
function Format-Function([string]$Function, [string]$Help, [string[]]$Arguments) {
    return (@($Function, $Help) + $Arguments) -join '|'
}

# Compares only letters and digits: text recognition is unreliable with punctuation.
function Test-Shows([string]$Seen, [string[]]$Texts) {
    $plain = { param($s) ($s -replace '[^A-Za-z0-9]', '').ToLowerInvariant() }
    foreach ($text in $Texts) { if (-not (& $plain $Seen).Contains((& $plain $text))) { return $false } }
    return $true
}

# Types into Excel, waits for a tooltip of the IntelliSense add-in and returns its text.
function Read-ToolTip($Session, [string]$Typed, [string]$Picture, [string[]]$Texts, [int]$Seconds = 8) {
    [XllForge.Desktop]::Type($Session.Process.Id, $Typed)
    $seen = ''
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    while ($watch.Elapsed.TotalSeconds -lt $Seconds) {
        Start-Sleep -Milliseconds 400
        # Excel's own tooltips have the class XLToolTip.
        $window = [XllForge.Desktop]::Find($Session.Process.Id, 'WindowsForms10.')
        if ($window -eq [IntPtr]::Zero) { continue }
        $seen = Read-Window $window "$work\$Picture.png"
        if (Test-Shows $seen $Texts) { break }
    }
    return $seen
}

# Closes the window like a user. With the IntelliSense add-in loaded, Excel does not exit
# after a script has called Quit; closed like this it does, within seconds.
function Close-Excel($Session) {
    try {
        [XllForge.Desktop]::EscapeQuietly($Session.Process.Id)
        foreach ($book in @($Session.App.Workbooks)) { $book.Saved = $true }
        $book = $null
        [GC]::Collect(); [GC]::WaitForPendingFinalizers(); [GC]::Collect()
        [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($Session.App)
        [void]$Session.Process.CloseMainWindow()
    }
    catch { Write-Host "cannot close Excel normally: $($_.Exception.Message)" }
    if (-not $Session.Process.WaitForExit(30000)) { $Session.Process.Kill(); $Session.Process.WaitForExit(); return $false }
    return $true
}

# Loads the add-ins into a new Excel and types a formula with the sample function.
function Test-Excel([string]$Case, [switch]$WithFile, [switch]$IntelliSenseLast) {
    Write-Host "== $Case"
    $folder = Join-Path $work ($Case -replace '\W', '-')
    [void](New-Item -ItemType Directory -Path $folder)
    $xll = Join-Path $folder "$name.xll"
    Copy-Item -LiteralPath $XllPath -Destination $xll
    if ($WithFile) { Copy-Item -LiteralPath $xmlPath -Destination $folder }
    $log = Join-Path $folder 'intellisense.log'
    $settings = @{ SOURCE_LEVEL = 'Verbose'; FILE_LEVEL = 'Verbose'; FILE_NAME = $log }
    # Only for the Excel started here, which inherits them.
    foreach ($key in $settings.Keys) { Set-Item "env:EXCELDNA_INTELLISENSE_DIAGNOSTICS_$key" $settings[$key] }
    try { $session = Start-ExcelNormally $work }
    finally { foreach ($key in $settings.Keys) { Remove-Item "env:EXCELDNA_INTELLISENSE_DIAGNOSTICS_$key" } }
    try {
        $order = "$work\intellisense.xll", $xll
        if ($IntelliSenseLast) { $order = $xll, "$work\intellisense.xll" }
        foreach ($file in $order) { Import-Xll $session $file }

        $registered = $session.App.RegisteredFunctions()
        $found = @(for ($i = 1; $i -le $registered.GetLength(0); $i++) {
            if ($registered[$i, 1] -eq $xll) { "$($registered[$i, 2]) $($registered[$i, 3])" }
        })
        Check 'Excel registered the same procedures and types as the mock host' ((($found | Sort-Object) -join "`n") -ceq (($procedures | Sort-Object) -join "`n")) "$($found.Count)"

        # The add-in reads the files in the background.
        $wanted = @($functions | ForEach-Object { "`t$($_.function)($(@($_.arguments).Count)) - $($_.help) " })
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        do {
            Start-Sleep -Milliseconds 500
            $text = if (Test-Path -LiteralPath $log) { Read-Text $log } else { '' }
            $listed = @($wanted | Where-Object { $text.Contains($_) }).Count
        } while ($listed -lt $wanted.Count -and $watch.Elapsed.TotalSeconds -lt $(if ($WithFile) { 20 } else { 5 }))
        if ($WithFile) {
            Check 'IntelliSense log lists every function with its description' ($listed -eq $wanted.Count) "$listed of $($wanted.Count)"
        }
        else { Check 'IntelliSense log lists none of the functions' ($text.Length -gt 0 -and $listed -eq 0) }

        $session.App.ActiveSheet.Range('C5').Select() | Out-Null
        [XllForge.Desktop]::Activate($session.App.Hwnd, $session.Process.Id)
        $f = $sample.function
        $picture = $Case -replace '\W', '-'
        $first, $second = $sample.arguments[0], $sample.arguments[1]
        if ($WithFile) {
            $texts = $f, $sample.help, "$($first.name): $($first.help)"
            $seen = Read-ToolTip $session "=$f(" "$picture-1" $texts
            Check "typing =$f( shows the function and the first argument" (Test-Shows $seen $texts) $seen
            $texts = $f, $sample.help, "$($second.name): $($second.help)"
            $seen = Read-ToolTip $session '2,' "$picture-2" $texts
            Check 'after the comma the second argument' (Test-Shows $seen $texts) $seen
        }
        else {
            $seen = Read-ToolTip $session "=$f(" "$picture-1" 'never'
            Check "typing =$f( shows no tooltip of the add-in" ($seen -eq '') $seen
            # After "(", Ctrl+A opens Excel's own dialog, which shows what xlfRegister received.
            [XllForge.Desktop]::ControlA($session.Process.Id)
            Start-Sleep -Milliseconds 1500
            $window = [XllForge.Desktop]::Find($session.Process.Id, 'bosa_sdm')
            $seen = if ($window -ne [IntPtr]::Zero) { Read-Window $window "$work\$picture-dialog.png" } else { '' }
            Check "Excel's own Function Arguments dialog shows the same descriptions" (Test-Shows $seen $f, $sample.help, "$($first.name) $($first.help)") $seen
        }

        # The add-in also warns about the CSV file that this test opens, which is no concern of ours.
        $problems = @((Read-Text $log) -split "`r?`n" | Where-Object {
            $_ -match 'ExcelDna\.IntelliSense (Warning|Error|Critical)' -and $_ -notmatch '\\start-\w+\.csv failed' })
        Check 'no warnings in the IntelliSense log' ($problems.Count -eq 0) ($problems -join '; ')
    }
    finally {
        Check 'Excel closes normally' (Close-Excel $session)
        Get-ChildItem -LiteralPath $work -Filter "*.png" | ForEach-Object { if ($Screenshots) { Copy-Item -LiteralPath $_.FullName -Destination $Screenshots -Force } }
    }
}

if ($Screenshots) { [void](New-Item -ItemType Directory -Path $Screenshots -Force) }
$before = Get-ExcelRegistry
# The IntelliSense add-in always writes this log too.
$ownLog = Join-Path $env:TEMP 'ExcelDna.IntelliSense.log'
$hadLog = Test-Path -LiteralPath $ownLog
[void](New-Item -ItemType Directory -Path $work)
try {
    [Net.ServicePointManager]::SecurityProtocol = 'Tls12'
    foreach ($file in $downloads.Keys) {
        Invoke-WebRequest -UseBasicParsing -Uri $downloads[$file][0] -OutFile "$work\$file"
        $hash = (Get-FileHash -LiteralPath "$work\$file").Hash
        Write-Host "$($downloads[$file][0]) $hash"
        if ($hash -ne $downloads[$file][1]) { throw "$file has an unexpected SHA-256" }
    }

    Write-Host '== File'
    $ErrorActionPreference = 'Continue'   # cargo writes progress to stderr
    Push-Location -LiteralPath $repo
    cargo xtask describe $XllPath -o "$work\describe.json" 2>&1 | ForEach-Object { Write-Host "      | $_" }
    if ($LASTEXITCODE -ne 0) { throw 'describe failed' }
    cargo build --quiet -p xll-mock-host 2>&1 | ForEach-Object { Write-Host "      | $_" }
    if ($LASTEXITCODE -ne 0) { throw 'cannot build the mock host' }
    cmd /c "target\debug\xll-mock-host.exe `"$XllPath`" > `"$work\events.txt`""
    Pop-Location
    $ErrorActionPreference = 'Stop'

    $all = @([System.IO.File]::ReadAllLines("$work\events.txt") | ForEach-Object { $_ | ConvertFrom-Json })
    $events = @($all | Where-Object { $_.event -eq 'register' })
    # Excel lists the handlers of calculation events like functions without a result.
    $procedures = @($events | ForEach-Object { "$($_.procedure) $($_.type_text)" }) +
        @($all | Where-Object { $_.event -eq 'register_event' } | ForEach-Object { "$($_.procedure) >" })
    $functions = @(foreach ($e in $events) {
        $names = @(if ($e.args) { $e.args -split ',' })
        $arguments = @(for ($i = 0; $i -lt $names.Count; $i++) {
            $help = if ($i -lt $e.arg_help.Count) { $e.arg_help[$i].TrimEnd() } else { '' }
            [pscustomobject]@{ name = $names[$i]; help = $help }
        })
        [pscustomobject]@{ function = $e.function; help = $e.help; category = $e.category; arguments = $arguments }
    })
    $registered = @($functions | ForEach-Object { Format-Function $_.function $_.help @($_.arguments | ForEach-Object { "$($_.name)=$($_.help)" }) })

    # The parser of Excel-DNA itself. Loaded from memory, so that the file can be deleted.
    Expand-Archive -LiteralPath "$work\parser.zip" -DestinationPath "$work\parser"
    $assembly = [System.Reflection.Assembly]::Load([System.IO.File]::ReadAllBytes("$work\parser\lib\net462\ExcelDna.IntelliSense.dll"))
    $parser = $assembly.GetType('ExcelDna.IntelliSense.XmlIntelliSense')
    # Reads the file like the add-in does; an unreadable file gives an empty list.
    function Read-Descriptions([string]$Path) {
        $parsed = $parser.GetMethod('Parse').Invoke($null, [string[]]@([System.IO.File]::ReadAllText($Path), $Path))
        $parsed.XmlFunctionInfo.FunctionsList | ForEach-Object { Format-Function $_.Name $_.Description @($_.ArgumentList | ForEach-Object { "$($_.Name)=$($_.Description)" }) }
    }
    # A unit test checks that the tool writes exactly this file.
    $read = @(Read-Descriptions "$repo\crates\cargo-xllforge\tests\data\escaping.intellisense.xml")
    $korean = [string][char]0xD55C + [char]0xAE00
    $wanted = @(
        "A.ONE|a < b & `"c`"`r`n2nd | line|x=$korean 'x'|[y]=last", 'A.NOW|', 'A.TWO||x_1=',
        ("A.MANY|tab`t, control $([char]0xFFFD)|" + (@(1..40 | ForEach-Object { "a$_=help $_" }) -join '|')))
    Check 'official parser reads special characters, empty help and 40 arguments' (($read -join '~') -ceq ($wanted -join '~')) "$($read.Count) functions"
    $read = @(Read-Descriptions $xmlPath)
    Check 'official parser reads what the add-in registers' ($read.Count -gt 0 -and ($read -join "`n") -ceq ($registered -join "`n")) "$($read.Count) functions"

    $described = ([System.IO.File]::ReadAllText("$work\describe.json") | ConvertFrom-Json).functions
    $lines = @($described | ForEach-Object { (Format-Function $_.name $_.help @($_.arguments | ForEach-Object { "$($_.name)=$($_.help)" })) + "|$($_.category)" })
    $wanted = @(for ($i = 0; $i -lt $functions.Count; $i++) { "$($registered[$i])|$($functions[$i].category)" })
    Check 'describe prints the same, with the categories' (($lines -join "`n") -ceq ($wanted -join "`n"))

    $sample = $functions | Where-Object { @($_.arguments | Where-Object { $_.help }).Count -ge 2 } | Select-Object -First 1
    if ($null -eq $sample) { throw 'no function with two described arguments' }

    Test-Excel 'IntelliSense loaded first' -WithFile
    Test-Excel 'IntelliSense loaded last' -WithFile -IntelliSenseLast
    Test-Excel 'without the file'
}
catch {
    Write-Host "ERROR: $($_.Exception.Message) $($_.ScriptStackTrace)"
    $script:failures += 'script error'
}
finally {
    Restore-ExcelRegistry $before
    Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
    if (-not $hadLog) { Remove-Item -LiteralPath $ownLog -Force -ErrorAction SilentlyContinue }
}
Check 'registry as before' (((Format-ExcelRegistry (Get-ExcelRegistry)) -join "`n") -ceq ((Format-ExcelRegistry $before) -join "`n"))
Check 'no files and no Excel left' (-not (Test-Path -LiteralPath $work) -and (Test-Path -LiteralPath $ownLog) -eq $hadLog -and -not (Get-Process -Name EXCEL -ErrorAction SilentlyContinue))

Write-Host "$script:passed passed, $($script:failures.Count) failed"
if ($script:failures.Count -gt 0) { Write-Host "Failed: $($script:failures -join '; ')"; Write-Host 'RESULT: FAIL'; exit 1 }
Write-Host 'RESULT: PASS'
exit 0
