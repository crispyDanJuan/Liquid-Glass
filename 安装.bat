@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo.
echo   PowerPoint 液态玻璃 - 安装
echo   不需要管理员权限，只写当前用户。
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0install.ps1"
echo.
pause