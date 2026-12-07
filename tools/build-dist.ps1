param(
    [string]$Version = "5.0",
    [string]$Prefix  = "LiquidGlassv"
)

# 打一个可直接发给别人 / 上传 GitHub Release 的发行包：
#   dist\LiquidGlassv5.0\        解压即用（双击 安装.bat）
#   dist\LiquidGlassv5.0.zip     直接发给别人或上传 GitHub
# 只带运行必需的文件：dll + 渲染页 + 渲染引擎 + 安装/卸载脚本 + 说明。

$ErrorActionPreference = "Stop"
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch { }

$root = Split-Path -Parent $PSScriptRoot
$name = "$Prefix$Version"
$stage = Join-Path $root "dist\$name"
$zip   = Join-Path $root "dist\$name.zip"

Write-Host "== 1 编译加载项 ==" -ForegroundColor Cyan
Push-Location (Join-Path $root "plugin\csaddin")
dotnet build -c Release -v q
Pop-Location

$dll = Join-Path $root "plugin\csaddin\bin\Release\LiquidGlassAddin.dll"
if (-not (Test-Path $dll)) { throw "编译失败，找不到 $dll" }

Write-Host "== 2 组装目录 ==" -ForegroundColor Cyan
if (Test-Path $stage) { Remove-Item $stage -Recurse -Force }
New-Item -ItemType Directory -Force -Path $stage | Out-Null

Copy-Item $dll (Join-Path $stage "LiquidGlassAddin.dll")
Copy-Item (Join-Path $root "plugin\install-cs.ps1") (Join-Path $stage "install.ps1")

# 渲染页 + 引擎（只要 engine.js，studio 里的工作台/素材不进包）
New-Item -ItemType Directory -Force -Path (Join-Path $stage "render")  | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $stage "studio")  | Out-Null
Copy-Item (Join-Path $root "render\index.html")      (Join-Path $stage "render\index.html")
Copy-Item (Join-Path $root "studio\engine.js")       (Join-Path $stage "studio\engine.js")

Copy-Item (Join-Path $root "使用说明.md") (Join-Path $stage "使用说明.md")
Copy-Item (Join-Path $root "LICENSE")     (Join-Path $stage "LICENSE.txt") -ErrorAction SilentlyContinue

$installBat = @"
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
"@
$uninstallBat = @"
@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo.
echo   PowerPoint 液态玻璃 - 卸载
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0install.ps1" -Uninstall
echo.
pause
"@
# 批处理必须是 GBK，否则中文在某些机器的控制台会乱码
$gbk = [Text.Encoding]::GetEncoding(936)
[IO.File]::WriteAllText((Join-Path $stage "安装.bat"),   $installBat,   $gbk)
[IO.File]::WriteAllText((Join-Path $stage "卸载.bat"),   $uninstallBat, $gbk)

Write-Host "== 3 打包 zip ==" -ForegroundColor Cyan
if (Test-Path $zip) { Remove-Item $zip -Force }
Compress-Archive -Path $stage -DestinationPath $zip -CompressionLevel Optimal

$size = [math]::Round((Get-Item $zip).Length / 1KB, 1)
Write-Host ""
Write-Host ("完成：" + $zip + "  (" + $size + " KB)") -ForegroundColor Green
Write-Host ("目录：" + $stage) -ForegroundColor DarkGray
