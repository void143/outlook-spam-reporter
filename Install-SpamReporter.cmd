@echo off
:: SpamReporter - Outlook installer launcher
:: Double-click this file to install

PowerShell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Install-SpamReporter.ps1"
if %ERRORLEVEL% NEQ 0 (
    echo.
    echo  Installation failed. See error above.
    pause
)
pause
