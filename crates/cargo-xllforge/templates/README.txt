{{PRODUCT}} {{VERSION}}
Add-in for {{BITNESS}} Excel on Windows

INSTALL

1. If you downloaded the zip: right-click it, choose Properties and tick Unblock,
   but only if you trust where it comes from. Otherwise Excel blocks the add-in.
2. Extract all files of the zip to a folder.
3. Close Excel.
4. Double-click install.cmd. No administrator rights are needed.

Excel loads the add-in every time it starts. The extracted folder is no longer needed.
To upgrade, install the new version in the same way.

If the files are already extracted and blocked, open a command prompt in the folder
and run:  install.cmd -Unblock

If the installer says that Excel is {{OTHER_BITNESS}}, use the package for {{OTHER_BITNESS}} Excel.
Excel shows its own bitness under File > Account > About Excel.

UNINSTALL

Close Excel and double-click uninstall.cmd, here or in %APPDATA%\{{PRODUCT}}.

WHAT THE INSTALLER DOES

It copies the .xll file and the uninstaller to %APPDATA%\{{PRODUCT}} and adds the
.xll to Excel's own list of add-ins (values named OPEN, OPEN1, ... in the registry key
HKEY_CURRENT_USER\Software\Microsoft\Office\<version>\Excel\Options).
