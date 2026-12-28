@echo off
rem Double-click to uninstall.
set "PSModulePath="
rem Leave this folder, so that it can be deleted. Without setlocal, because cmd would
rem return to the deleted folder at the end.
cd /d "%SystemRoot%"
rem One block, because this file may be gone after PowerShell has run. For the same reason
rem a success does not end with "exit /b", which reads the file again: "(goto)" without
rem a label leaves the script, and the rest of the line still runs.
(
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0uninstall.ps1"
    if errorlevel 1 (
        pause
        exit /b 1
    )
    pause
    (goto) 2>nul & cmd /c exit 0
)
