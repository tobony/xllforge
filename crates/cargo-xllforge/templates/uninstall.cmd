@echo off
rem Double-click to uninstall.
set "PSModulePath="
rem Leave this folder, so that it can be deleted. Without setlocal, because cmd would
rem return to the deleted folder at the end.
cd /d "%SystemRoot%"
rem One block, because cmd cannot read on after this file has been deleted.
(
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0uninstall.ps1"
    if errorlevel 1 (
        pause
        exit /b 1
    )
    pause
    exit /b 0
)
