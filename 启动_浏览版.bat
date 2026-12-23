@echo off
chcp 65001 >nul
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "browse-miniapp.ps1"
echo.
echo [Finished] Press any key to close this window.
pause >nul
