@echo off
where pwsh >nul 2>nul
if errorlevel 1 (
    echo PowerShell 7 not found. Install: winget install Microsoft.PowerShell
    pause
    exit /b 1
)
pwsh -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\office-test.ps1" unregister
if errorlevel 1 (
    echo.
    echo Stop FAILED. See the message above.
    pause
    exit /b 1
)
echo.
echo Stopped.
pause
