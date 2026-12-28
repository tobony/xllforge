# Types into a window and reads text from the screen. Dot-source it.
# Keys are only sent while a window of the given process has the focus.

Add-Type -Namespace XllForge -Name Desktop -MemberDefinition @'
[System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)]
public struct Rect { public int Left, Top, Right, Bottom; }
[System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)]
struct Input { public System.IntPtr Type; public ushort Key; public ushort Scan; public uint Flags; public uint Time; public System.IntPtr Extra; public long Padding; }
[System.Runtime.InteropServices.DllImport("user32.dll")]
static extern uint SendInput(uint count, Input[] inputs, int size);
[System.Runtime.InteropServices.DllImport("user32.dll")]
static extern System.IntPtr GetForegroundWindow();
[System.Runtime.InteropServices.DllImport("user32.dll")]
static extern bool SetForegroundWindow(System.IntPtr window);
[System.Runtime.InteropServices.DllImport("user32.dll")]
static extern uint GetWindowThreadProcessId(System.IntPtr window, out uint processId);
[System.Runtime.InteropServices.DllImport("user32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
static extern System.IntPtr FindWindowExW(System.IntPtr parent, System.IntPtr after, string windowClass, string title);
[System.Runtime.InteropServices.DllImport("user32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
static extern int GetClassNameW(System.IntPtr window, System.Text.StringBuilder text, int size);
[System.Runtime.InteropServices.DllImport("user32.dll")]
static extern bool IsWindowVisible(System.IntPtr window);
[System.Runtime.InteropServices.DllImport("user32.dll")]
public static extern bool GetWindowRect(System.IntPtr window, out Rect rect);
[System.Runtime.InteropServices.DllImport("user32.dll")]
public static extern bool SetProcessDPIAware();

[System.Runtime.InteropServices.DllImport("user32.dll")]
static extern System.IntPtr SendMessageTimeoutW(System.IntPtr window, uint message, System.IntPtr w, System.IntPtr l, uint flags, uint timeout, out System.IntPtr result);

// Milliseconds until the thread of the window handles a message, or -1 after the timeout.
public static long Ping(int window, int timeout) {
    System.IntPtr result;
    var watch = System.Diagnostics.Stopwatch.StartNew();
    var ok = SendMessageTimeoutW((System.IntPtr)window, 0, System.IntPtr.Zero, System.IntPtr.Zero, 0, (uint)timeout, out result);
    return ok == System.IntPtr.Zero ? -1 : watch.ElapsedMilliseconds;
}

static bool HasFocus(int pid) {
    uint owner;
    GetWindowThreadProcessId(GetForegroundWindow(), out owner);
    return owner == pid;
}

static Input Event(int key, int scan, uint flags) {
    var e = new Input();
    e.Type = (System.IntPtr)1;
    e.Key = (ushort)key; e.Scan = (ushort)scan; e.Flags = flags;
    return e;
}

static void Send(int pid, params Input[] events) {
    if (!HasFocus(pid)) throw new System.InvalidOperationException("Excel does not have the keyboard focus");
    if (SendInput((uint)events.Length, events, System.Runtime.InteropServices.Marshal.SizeOf(typeof(Input))) != events.Length)
        throw new System.ComponentModel.Win32Exception();
}

public static void Activate(int window, int pid) {
    for (int i = 0; i < 20 && !HasFocus(pid); i++) {
        // Windows lets a process change the foreground window only after input.
        var alt = new Input[] { Event(0x12, 0, 0), Event(0x12, 0, 2) };
        SendInput(2, alt, System.Runtime.InteropServices.Marshal.SizeOf(typeof(Input)));
        SetForegroundWindow((System.IntPtr)window);
        System.Threading.Thread.Sleep(200);
    }
    if (!HasFocus(pid)) throw new System.InvalidOperationException("cannot bring Excel to the front; is the desktop locked?");
}

// Characters, independent of keyboard layout and input method.
public static void Type(int pid, string text) {
    foreach (char c in text) {
        Send(pid, Event(0, c, 4), Event(0, c, 6));
        System.Threading.Thread.Sleep(60);
    }
}

static void With(int pid, int modifier, int key) {
    Send(pid, Event(modifier, 0, 0), Event(key, 0, 0), Event(key, 0, 2), Event(modifier, 0, 2));
}

public static void Control(int pid, int key) { With(pid, 0x11, key); }

public static void Alt(int pid, int key) { With(pid, 0x12, key); }

public static void ControlA(int pid) { Control(pid, 0x41); }

public static void Escape(int pid) { Send(pid, Event(0x1b, 0, 0), Event(0x1b, 0, 2)); }

public static void Key(int pid, int key) { Send(pid, Event(key, 0, 0), Event(key, 0, 2)); }

public static void EscapeQuietly(int pid) {
    for (int i = 0; i < 3 && HasFocus(pid); i++) { Escape(pid); System.Threading.Thread.Sleep(200); }
}

// The first visible top-level window of the process whose class starts with the prefix.
public static System.IntPtr Find(int pid, string classPrefix) {
    var window = System.IntPtr.Zero;
    while ((window = FindWindowExW(System.IntPtr.Zero, window, null, null)) != System.IntPtr.Zero) {
        uint owner;
        GetWindowThreadProcessId(window, out owner);
        if (owner != pid || !IsWindowVisible(window)) continue;
        var name = new System.Text.StringBuilder(256);
        GetClassNameW(window, name, 256);
        if (name.ToString().StartsWith(classPrefix)) return window;
    }
    return System.IntPtr.Zero;
}
'@
[void][XllForge.Desktop]::SetProcessDPIAware()

Add-Type -AssemblyName System.Drawing, System.Runtime.WindowsRuntime
$script:asTask = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' }
function Wait-Operation($Operation, [Type]$Result) {
    $task = $script:asTask.MakeGenericMethod($Result).Invoke($null, @($Operation))
    [void]$task.Wait(10000)
    return $task.Result
}

# Saves a picture of the window, three times enlarged, and returns the text in it.
function Read-Window([IntPtr]$Window, [string]$Path) {
    $rect = New-Object XllForge.Desktop+Rect
    [void][XllForge.Desktop]::GetWindowRect($Window, [ref]$rect)
    $width, $height = ($rect.Right - $rect.Left), ($rect.Bottom - $rect.Top)
    if ($width -le 0 -or $height -le 0) { return '' }
    $screen = New-Object System.Drawing.Bitmap $width, $height
    $graphics = [System.Drawing.Graphics]::FromImage($screen)
    $graphics.CopyFromScreen($rect.Left, $rect.Top, 0, 0, $screen.Size)
    $graphics.Dispose()
    $large = New-Object System.Drawing.Bitmap $screen, (3 * $width), (3 * $height)
    $large.Save($Path, [System.Drawing.Imaging.ImageFormat]::Png)
    $large.Dispose(); $screen.Dispose()

    [void][Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
    [void][Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics, ContentType = WindowsRuntime]
    [void][Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]
    [void][Windows.Globalization.Language, Windows.Globalization, ContentType = WindowsRuntime]
    $file = Wait-Operation ([Windows.Storage.StorageFile]::GetFileFromPathAsync($Path)) ([Windows.Storage.StorageFile])
    $stream = Wait-Operation ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
    try {
        $decoder = Wait-Operation ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
        $bitmap = Wait-Operation ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
        $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage((New-Object Windows.Globalization.Language 'en-US'))
        if ($null -eq $engine) { throw 'Windows has no English text recognition' }
        return (Wait-Operation ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])).Text
    }
    finally { $stream.Dispose() }
}
