@echo off
chcp 65001 >nul
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0plugin\install-cs.ps1" -Uninstall
pause
