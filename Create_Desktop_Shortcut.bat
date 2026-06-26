@echo off
setlocal

cd /d "%~dp0"

powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Create_Desktop_Shortcut.ps1"
if errorlevel 1 (
    echo.
    echo Failed to create desktop shortcut.
    pause
    exit /b 1
)

echo.
echo Desktop shortcut created successfully.
pause

endlocal
