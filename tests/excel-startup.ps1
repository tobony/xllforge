# Helpers for add-ins that Excel loads by itself when it starts. Dot-source it after
# excel-common.ps1. Excel started through COM does not load such add-ins, so these
# scripts start excel.exe like a user does and then attach to exactly that process.

Add-Type -Namespace XllForge -Name Windows -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("user32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
static extern System.IntPtr FindWindowExW(System.IntPtr parent, System.IntPtr after, string windowClass, string title);
[System.Runtime.InteropServices.DllImport("user32.dll")]
static extern uint GetWindowThreadProcessId(System.IntPtr window, out uint processId);
[System.Runtime.InteropServices.DllImport("user32.dll")]
static extern bool IsWindowVisible(System.IntPtr window);
[System.Runtime.InteropServices.DllImport("user32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
static extern int GetWindowTextW(System.IntPtr window, System.Text.StringBuilder text, int size);
[System.Runtime.InteropServices.DllImport("user32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
static extern int GetClassNameW(System.IntPtr window, System.Text.StringBuilder text, int size);
[System.Runtime.InteropServices.DllImport("oleacc.dll")]
static extern int AccessibleObjectFromWindow(System.IntPtr window, uint id, ref System.Guid iid,
    [System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.IDispatch)] out object result);

static System.Collections.Generic.List<System.IntPtr> TopLevel(uint pid, string windowClass) {
    var found = new System.Collections.Generic.List<System.IntPtr>();
    var window = System.IntPtr.Zero;
    while ((window = FindWindowExW(System.IntPtr.Zero, window, windowClass, null)) != System.IntPtr.Zero) {
        uint owner;
        GetWindowThreadProcessId(window, out owner);
        if (owner == pid) found.Add(window);
    }
    return found;
}

// The Window object of the first workbook window of this process, or null.
public static object ExcelWindow(uint pid) {
    foreach (var main in TopLevel(pid, "XLMAIN")) {
        var desk = FindWindowExW(main, System.IntPtr.Zero, "XLDESK", null);
        var book = FindWindowExW(desk, System.IntPtr.Zero, "EXCEL7", null);
        if (desk == System.IntPtr.Zero || book == System.IntPtr.Zero) continue;
        var dispatch = new System.Guid("00020400-0000-0000-C000-000000000046");
        object result;
        if (AccessibleObjectFromWindow(book, 0xFFFFFFF0, ref dispatch, out result) == 0) return result;
    }
    return null;
}

// "class: title [text of the child windows]" for each visible window, to see dialogs.
public static string[] Describe(uint pid) {
    var lines = new System.Collections.Generic.List<string>();
    foreach (var window in TopLevel(pid, null)) {
        if (!IsWindowVisible(window)) continue;
        var text = new System.Text.StringBuilder(1024);
        GetClassNameW(window, text, 1024);
        var line = text + ": ";
        GetWindowTextW(window, text, 1024);
        line += text;
        var child = System.IntPtr.Zero;
        while ((child = FindWindowExW(window, child, null, null)) != System.IntPtr.Zero) {
            text.Length = 0;
            GetWindowTextW(child, text, 1024);
            if (text.Length > 0) line += " [" + text + "]";
        }
        lines.Add(line);
    }
    return lines.ToArray();
}
'@

Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes

# Reads the message box that Excel shows, if any, and presses its first button.
function Close-ExcelDialog([int]$ProcessId) {
    $automation = [System.Windows.Automation.AutomationElement]
    $isOurs = New-Object System.Windows.Automation.PropertyCondition($automation::ProcessIdProperty, $ProcessId)
    $isDialog = New-Object System.Windows.Automation.PropertyCondition($automation::ClassNameProperty, 'NUIDialog')
    $both = New-Object System.Windows.Automation.AndCondition($isOurs, $isDialog)
    $dialog = $automation::RootElement.FindFirst('Descendants', $both)
    if ($null -eq $dialog) { return }
    $all = @($dialog.FindAll('Descendants', [System.Windows.Automation.Condition]::TrueCondition))
    $text = @($all | ForEach-Object { "$($_.Current.ControlType.ProgrammaticName -replace '^ControlType\.', '')='$($_.Current.Name)'" }) -join '; '
    $button = $all | Where-Object { $_.Current.ControlType -eq [System.Windows.Automation.ControlType]::Button -and
        $_.Current.ClassName -eq 'NetUIButton' -and $_.Current.IsEnabled } | Select-Object -First 1
    if ($null -ne $button) { $button.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke() }
    return "$($dialog.Current.Name): $text"
}

# Starts excel.exe normally with an empty CSV file, so that a workbook window exists to
# attach to. The result works with Stop-ExcelSession. Dialogs has the text of the message
# boxes that Excel showed; they are answered with their first button.
function Start-ExcelNormally([string]$WorkDir, [int]$TimeoutSeconds = 60) {
    $exe = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe').'(default)'
    $csv = Join-Path $WorkDir "start-$([Guid]::NewGuid().ToString('N').Substring(0, 8)).csv"
    [System.IO.File]::WriteAllText($csv, "1`r`n")
    # /x: a separate process, even if another Excel is running.
    $process = Start-Process -FilePath $exe -ArgumentList '/x', "`"$csv`"" -PassThru
    [void]$process.Handle
    $session = @{ App = $null; Process = $process; Version = $null; Bitness = 0; Dialogs = @() }
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    while ($null -eq $session.App) {
        if ($process.HasExited) { throw "Excel (pid $($process.Id)) exited with code $($process.ExitCode)" }
        if ($watch.Elapsed.TotalSeconds -gt $TimeoutSeconds) {
            $windows = [XllForge.Windows]::Describe($process.Id) -join ' | '
            $process.Kill()
            throw "no workbook window within $TimeoutSeconds s; windows: $windows"
        }
        Start-Sleep -Milliseconds 500
        # Excel refuses calls while it is still starting.
        try { $session.App = [XllForge.Windows]::ExcelWindow($process.Id).Application } catch { }
        if ($null -eq $session.App) {
            $text = Close-ExcelDialog $process.Id
            if ($text) { $session.Dialogs += $text }
        }
    }
    while ($true) {
        try { if ($session.App.Ready) { break } } catch { }
        if ($watch.Elapsed.TotalSeconds -gt $TimeoutSeconds) { Stop-ExcelSession $session; throw 'Excel is not ready' }
        Start-Sleep -Milliseconds 300
    }
    $session.App.DisplayAlerts = $false
    $session.Version = "$($session.App.Version).$($session.App.Build)"
    $session.Bitness = Get-PeBitness $exe
    Write-Host "Excel $($session.Version), $($session.Bitness)-bit, started normally, pid $($process.Id)"
    return $session
}

# The value of a formula in a scratch cell; an Int32 is an error code.
function Get-FormulaValue($Session, [string]$Formula) {
    $cell = $Session.App.ActiveSheet.Range('C3')
    $cell.Formula2 = $Formula
    $value = $cell.Value2
    $cell = $null
    return $value
}

# The list of add-ins, and the start times that Excel records for each of them.
$ExcelKeys = 'Options', 'Add-in Manager', 'AddInLoadTimes' | ForEach-Object { "Software\Microsoft\Office\16.0\Excel\$_" }

# Every value of these keys.
function Get-ExcelRegistry {
    $state = @{}
    foreach ($path in $ExcelKeys) {
        $key = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($path)
        if ($null -eq $key) { $state[$path] = $null; continue }
        $values = @{}
        foreach ($name in $key.GetValueNames()) {
            $values[$name] = @($key.GetValueKind($name), $key.GetValue($name, $null, 'DoNotExpandEnvironmentNames'))
        }
        $key.Dispose()
        $state[$path] = $values
    }
    return $state
}

function Format-ExcelRegistry($State, [switch]$AddInsOnly) {
    foreach ($path in $ExcelKeys) {
        if ($null -eq $State[$path]) { "$path (no key)"; continue }
        "$path"
        foreach ($name in $State[$path].Keys | Sort-Object) {
            if ($AddInsOnly -and $path -like '*Options' -and $name -notmatch '^OPEN\d*$') { continue }
            "    $name = $($State[$path][$name][0]) $($State[$path][$name][1] -join ',')"
        }
    }
}

# Makes the keys exactly what they were, including the values Excel itself changed.
function Restore-ExcelRegistry($State) {
    $user = [Microsoft.Win32.Registry]::CurrentUser
    foreach ($path in $ExcelKeys) {
        if ($null -eq $State[$path]) { $user.DeleteSubKeyTree($path, $false); continue }
        $key = $user.CreateSubKey($path)
        foreach ($name in $key.GetValueNames()) {
            if (-not $State[$path].ContainsKey($name)) { $key.DeleteValue($name) }
        }
        foreach ($name in $State[$path].Keys) {
            $key.SetValue($name, $State[$path][$name][1], $State[$path][$name][0])
        }
        $key.Dispose()
    }
}
