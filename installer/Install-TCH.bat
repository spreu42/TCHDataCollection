@echo off
setlocal
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Install-TCH.ps1"
if errorlevel 1 (
    echo.
    echo Installation failed. Please check the error message above.
    pause
    exit /b 1
)
echo.
pause
