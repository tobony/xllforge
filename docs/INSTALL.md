# Installing an add-in

For the people who use an add-in, and for authors who ship one made with xllforge.

## For users

1. Download the zip for your Excel: `win-x64` for 64-bit, `win-x86` for 32-bit. Excel
   shows which one it is under File > Account > About Excel.
2. If you trust the origin, right-click the zip, choose **Properties**, tick
   **Unblock** and press OK. [Why?](#blocked-files)
3. Extract all files.
4. Close Excel and double-click `install.cmd`.

Excel now loads the add-in every time it starts. No administrator rights are needed, and
only your own account is changed. You can delete the zip and the extracted folder.

- **Upgrade:** do the same with the new version. It replaces the old one.
- **Uninstall:** close Excel and double-click `uninstall.cmd`, in the extracted folder or
  in `%APPDATA%\<add-in>`.

Windows may ask for confirmation before it runs a downloaded `install.cmd`.

To see the descriptions of the functions while you type, you need one more add-in; see
[argument help while typing](INTELLISENSE.md#for-users).

### Messages of the installer

| Message | What to do |
|---|---|
| Excel is running | Close all Excel windows. If none is open, end Excel in the Task Manager |
| This is the 32-bit add-in, but Excel is 64-bit (or the reverse) | Use the zip that the message names |
| Windows has marked this add-in as downloaded | See [blocked files](#blocked-files) |
| Excel was not found | Run `install.cmd -ExcelPath "C:\...\EXCEL.EXE"` |
| Excel also loads another copy | Untick the old copy under File > Options > Add-ins > Go |

After any message that starts with `ERROR`, nothing has been installed, except if Windows
itself refused to copy a file or write the registry. In that case run the installer again.

### Blocked files

Windows marks files from the internet and from mail, and Excel does not load XLL add-ins
that carry this mark. An add-in is a program with all your rights, so unblock only files
whose origin you trust.

If you open a blocked `.xll`, Excel shows **Microsoft Excel Security Notice**:

> Microsoft Office has identified a potential security concern.
> An add-in has been blocked because the source of the add-in is untrusted.

The only button is "Leave this add-in disabled". An add-in from the startup list is
skipped **without any message**: its functions just show `#NAME?` (measured with Excel
2021). So the installer refuses a marked file instead of installing something that
does not work.

Ways to unblock, from
[Microsoft's description](https://support.microsoft.com/en-us/topic/excel-is-blocking-untrusted-xll-add-ins-by-default-1e3752e2-1177-4444-a807-7b700266a6fb):

- **One file:** Properties > General > Unblock. Do this with the zip *before* you extract
  it, or the extracted files are marked too.
- **A publisher:** for signed add-ins, add the signer to the trusted publishers.
- **A folder:** add it under File > Options > Trust Center > Trust Center Settings >
  Trusted Locations. Every file in it is trusted then.

If the files are already extracted, open a command prompt in the folder and use one of:

```text
install.cmd -Unblock      remove the mark from the installed copy; the download keeps it
install.cmd -KeepMark     install it marked, for a trusted publisher or folder
```

The installer never removes the mark without `-Unblock`. In a company, policies may
override all of this; ask the administrators.

### The add-in does not load

- Functions show `#NAME?`: check File > Options > Add-ins > Go. The add-in must be listed
  and ticked. If it is, the file is probably blocked; install again with `-Unblock`.
- After a crash Excel may disable an add-in: File > Options > Add-ins > Manage:
  Disabled Items.
- Excel that another program started through automation does not load add-ins.
- If `install.cmd` cannot run PowerShell scripts, a policy of your organisation prevents
  it. Copy the `.xll` to a folder of your own and add it under File > Options > Add-ins >
  Excel Add-ins > Go > Browse.

## For authors

`cargo xllforge package` puts these files into each zip, next to the `.xll` and the
licences: `install.cmd`, `install.ps1`, `uninstall.cmd`, `uninstall.ps1`, `README.txt`, and
`<package>.intellisense.xml` for [argument help while typing](INTELLISENSE.md). The scripts contain the package name and version. There is nothing to configure.

While developing:

```text
cargo xllforge build --release
cargo xllforge install        the XLL in dist/ that matches Excel
cargo xllforge uninstall
```

These commands write the same scripts to `dist/` and run them there. An installed add-in
does not follow later builds: close Excel and install again.

Good to know:

- **The package name is the identity.** It names the folder and the file. After renaming
  the package, users must uninstall the old add-in themselves.
- Anything else in `%APPDATA%\<package>`, such as settings, survives an uninstall.
- `cargo xllforge sign` signs the `.xll` only, not the scripts.
- The scripts need Windows PowerShell 5.1, which is part of Windows 10 and 11. `install.cmd`
  passes `-ExecutionPolicy Bypass` for this one process; a group policy has priority.

- With [real-time data](RTD.md#registration), the add-in writes entries to the user's registry when it is
  loaded and removes them when it is closed. The installer has nothing to do for that.

## What the installer does

### Finding Excel

The first of these that names an existing file is used. `-ExcelPath` overrides them.

1. `App Paths\excel.exe` under `SOFTWARE\Microsoft\Windows\CurrentVersion`, in
   `HKCU` and then `HKLM`. This is the Excel that Windows starts.
2. Click-to-Run: `InstallationPath` in `HKLM\SOFTWARE\Microsoft\Office\ClickToRun\Configuration`.
3. Windows Installer: `HKLM\SOFTWARE\Microsoft\Office\<version>\Excel\InstallRoot` for 16.0,
   15.0 and 14.0.

All `HKLM` keys are read in the 64-bit and the 32-bit view. The bitness of Excel and of the
`.xll` comes from the headers of the two files, and the Office version (`16.0`) from the
version of `EXCEL.EXE`.

### Registration

Excel keeps the add-ins of the Add-ins dialog under
`HKCU\Software\Microsoft\Office\<version>\Excel`:

- `Options`: one value for each ticked add-in, named `OPEN`, `OPEN1`, `OPEN2` and so on.
- `Add-in Manager`: one value for each add-in that is listed but not ticked.

Microsoft documents both keys for
[automation add-ins](https://support.microsoft.com/en-us/excel/excel-com-add-ins-and-automation-add-ins).
The form for XLLs, `/R "<path>"`, is what Excel itself writes; the measurements are in the
[ABI notes](ABI-NOTES.md#add-ins-loaded-at-startup).

The installer keeps exactly one entry with its own path. An existing one is replaced
in its place, a new one goes to the end. Other entries keep their content and order, but
their numbers may change: Excel stops at the first missing number, so the list must have no
gap. An entry is recognised by its full path, so a copy of the same add-in in another folder
is reported and not touched.

The installer refuses to run while Excel is running in the same Windows session. Excel
locks a loaded `.xll` and writes its own list when it closes after a change.

### Uninstallation

Removes the entry from both keys, for every Office version, and entries for real-time data that a crash
of Excel has left. These are recognised by the full path of the add-in. Then it removes the `.xll`, its
`.intellisense.xml` and the uninstaller, and the folder if it is empty.
