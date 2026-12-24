@echo off
where pwsh >nul 2>nul
if errorlevel 1 (
    echo PowerShell 7 not found. Install: winget install Microsoft.PowerShell
    pause
    exit /b 1
)
pwsh -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\office-test.ps1" register
if errorlevel 1 (
    echo.
    echo Start FAILED. See the message above.
    pause
    exit /b 1
)
start "" http://localhost:5080
echo.
echo Started: http://localhost:5080
echo Run stop.cmd when you are done.
pause
