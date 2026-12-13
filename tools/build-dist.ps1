param(
    [string]$Version = "5.1",
    [string]$Prefix  = "",
    [switch]$StaticOnly
)

# 打一个可直接发给别人 / 上传 GitHub Release 的发行包：
#   完整版：dist\LiquidGlassv5.0.zip          （含静态玻璃 + 动画录制 + 页面切换）
#   纯静态版（-StaticOnly）：dist\LiquidGlassStaticv5.0.zip （仅静态液态玻璃，完全不含录制与视频编码模块）
# 只带运行必需的文件：dll + 渲染页 + 渲染引擎 + 安装/卸载脚本 + 说明。

$ErrorActionPreference = "Stop"
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch { }

if ([string]::IsNullOrEmpty($Prefix)) {
    $Prefix = if ($StaticOnly) { "LiquidGlassStaticv" } else { "LiquidGlassv" }
}

$root  = Split-Path -Parent $PSScriptRoot
$name  = "$Prefix$Version"
$stage = Join-Path $root "dist\$name"
$zip   = Join-Path $root "dist\$name.zip"

Write-Host ("== 1 编译加载项" + $(if ($StaticOnly) { "（纯静态版 / 无录制）" } else { "（完整版）" }) + " ==") -ForegroundColor Cyan
Push-Location (Join-Path $root "plugin\csaddin")
if ($StaticOnly) {
    dotnet build -c Release -p:StaticOnly=true -p:OutputPath=bin\Release-Static\ -v q
    $dll = Join-Path $root "plugin\csaddin\bin\Release-Static\LiquidGlassAddin.dll"
} else {
    dotnet build -c Release -v q
    $dll = Join-Path $root "plugin\csaddin\bin\Release\LiquidGlassAddin.dll"
}
Pop-Location
if ($LASTEXITCODE -ne 0) { throw "dotnet build 失败 (exit=$LASTEXITCODE)" }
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

if ($StaticOnly) {
    $staticReadme = @"
# Liquid Glass · PowerPoint 液态玻璃加载项（纯静态版 v$Version）

本版本为**纯静态液态玻璃精简版**：完全不含动画录制、页面切换录制与视频编解码模块，体积更小、界面更纯粹，专注于在 PowerPoint 中快速生成高清静态液态玻璃。

---

## 安装与卸载

1. 关闭 PowerPoint，双击 **`安装.bat`**（无需管理员权限，仅写入当前用户）。
2. 重新打开 PowerPoint，功能区最右侧会出现 **「液态玻璃」** 选项卡。
3. 卸载：关闭 PowerPoint 后双击 **`卸载.bat`**。

## 功能一览

| 按钮 | 作用 |
|---|---|
| 应用玻璃 | 按选中形状（矩形、平滑圆角矩形、圆形/椭圆、三角形、胶囊、文本框等）生成液态玻璃，文字留在玻璃上方照常可编辑 |
| 刷新背景 | 挪动或修改后面背景后，重新抓取背景并更新玻璃画面 |
| 移除玻璃 | 删掉玻璃效果，并恢复形状原本的填充和边框 |
| 样式预设 | 一键切换 9 套预设：标准玻璃 / 磨砂玻璃 / 水晶高透 / 烟熏深色 / 胶囊按钮 / 白雾面板 / 冰晶 / 液态金属 / 玻璃砖 |
| 参数面板 | 从右侧滑出原生「设置液态玻璃」窗格，支持滑块拖动、键盘直接输入数字、双击参数名恢复默认与大号玻璃选色板 |
| 上移一层 / 下移一层 | 将玻璃与对应文字形状作为一个整体同步调整图层顺序 |

## 日常使用提示

- **拖动与复制**：直接拖动玻璃可实时预览位置，松手后自动按新背景重算；同页或跨页按 `Ctrl+C / Ctrl+V` 复制玻璃会自动补齐目标并刷新新背景。
- **叠层折射**：支持多块玻璃叠放，上层玻璃会真实折射下层玻璃边缘与内容。
- **跨机放映**：生成的玻璃为原生高清图片，发给未安装插件的电脑、WPS、Mac 或手机均可正常查看与放映。
"@
    [IO.File]::WriteAllText((Join-Path $stage "使用说明.md"), $staticReadme, (New-Object System.Text.UTF8Encoding($false)))
} else {
    Copy-Item (Join-Path $root "使用说明.md") (Join-Path $stage "使用说明.md")
}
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
