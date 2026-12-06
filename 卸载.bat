@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo.
echo   PowerPoint “∫Ã¨≤£¡ß - –∂‘ÿ
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0install.ps1" -Uninstall
echo.
pause