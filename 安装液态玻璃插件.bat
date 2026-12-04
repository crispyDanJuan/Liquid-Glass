@echo off
chcp 65001 >nul
rem 安装 PowerPoint 液态玻璃加载项
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0plugin\install-cs.ps1"
pause
