@echo off
rem Double-click to install. Options are passed on, for example: install.cmd -Unblock
setlocal
rem PowerShell 7 leaves a module path that Windows PowerShell cannot use.
set "PSModulePath="
if not exist "%~dp0install.ps1" (
    echo Extract all files of the zip first. Then run install.cmd in the extracted folder.
    pause
    exit /b 1
)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0install.ps1" %*
set "code=%ERRORLEVEL%"
pause
exit /b %code%
