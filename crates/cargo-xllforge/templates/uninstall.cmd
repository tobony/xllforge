@echo off
rem Double-click to uninstall.
setlocal
set "PSModulePath="
rem Leave this folder, so that it can be deleted.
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
