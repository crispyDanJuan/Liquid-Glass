param([switch]$Uninstall)

$ErrorActionPreference = "Stop"
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch { }

function Say($msg, $color = "Gray") { Write-Host $msg -ForegroundColor $color }
function Ok($msg)  { Write-Host $msg -ForegroundColor Green }
function Bad($msg) { Write-Host $msg -ForegroundColor Red }

# ---------------------------------------------------------------- 布局自适应
# 两种跑法：
#   源码目录  plugin\install-cs.ps1        → dll 在 plugin\csaddin\bin\Release
#   发行包    解压目录\install.ps1         → dll 就在 install.ps1 旁边
$here = $PSScriptRoot
$repoMode = Test-Path (Join-Path $here "csaddin")
if ($repoMode) { $root = Split-Path -Parent $here } else { $root = $here }

$dst      = Join-Path $env:APPDATA "LiquidGlass"
$guid     = "{9A1B7C42-7F3E-4C2B-9D61-3E8B2A57C104}"
$progId   = "LiquidGlassAddin.Connect"
$base     = "HKCU:\Software\Microsoft\Office\PowerPoint\Addins"
$addinKey = Join-Path $base $progId
$clsidKey = "HKCU:\Software\Classes\CLSID\$guid"
$progKey  = "HKCU:\Software\Classes\$progId"

function Stop-PowerPoint {
    $p = Get-Process POWERPNT -ErrorAction SilentlyContinue
    if ($p) {
        Say "   PowerPoint 正在运行，先关掉（未保存的改动请自行确认）…" "Yellow"
        $p | Stop-Process -Force
        Start-Sleep -Seconds 3
    }
}

# ---------------------------------------------------------------- 卸载
if ($Uninstall) {
    Say "== 卸载液态玻璃 ==" Cyan
    Stop-PowerPoint

    foreach ($k in @($addinKey, $clsidKey, $progKey)) {
        if (Test-Path $k) { Remove-Item $k -Recurse -Force -ErrorAction SilentlyContinue }
    }
    # 早期 VBA 版本留下的东西
    $oldVba = "HKCU:\Software\Microsoft\Office\16.0\PowerPoint\AddIns\LiquidGlass"
    if (Test-Path $oldVba) { Remove-Item $oldVba -Recurse -Force -ErrorAction SilentlyContinue }
    $oldPpam = Join-Path $env:APPDATA "Microsoft\AddIns\LiquidGlass.ppam"
    if (Test-Path $oldPpam) { [IO.File]::Delete($oldPpam) }

    # 程序本体 + 浏览器缓存 + 临时渲染文件
    # 无头浏览器可能还挂着，先关掉占着这些目录的 Edge/Chrome 再删
    try {
        Get-CimInstance Win32_Process -Filter "Name='msedge.exe' OR Name='chrome.exe'" -ErrorAction SilentlyContinue |
            Where-Object { $_.CommandLine -like "*LiquidGlass*" } |
            ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
        Start-Sleep -Milliseconds 500
    } catch { }

    foreach ($d in @($dst,
                     (Join-Path $env:LOCALAPPDATA "LiquidGlass"),
                     (Join-Path $env:TEMP "LiquidGlassWork"))) {
        if (-not (Test-Path $d)) { continue }
        for ($i = 0; $i -lt 5; $i++) {
            try { Remove-Item $d -Recurse -Force -ErrorAction Stop; break }
            catch { Start-Sleep -Milliseconds 400 }
        }
        if (Test-Path $d) { Say ("   删不掉（可能被占用）：" + $d) "Yellow" }
    }
    $log = Join-Path $env:TEMP "lg_addin.log"
    if (Test-Path $log) { [IO.File]::Delete($log) }

    Ok "已卸载。重启 PowerPoint 后「液态玻璃」选项卡就不见了。"
    return
}

# ---------------------------------------------------------------- 安装前检查
Say "== 1 检查环境 ==" Cyan

# .NET Framework 4.8（加载项是托管 COM，必须有）
$ndp = "HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full"
$rel = 0
try { $rel = [int](Get-ItemProperty $ndp -Name Release -ErrorAction Stop).Release } catch { }
if ($rel -lt 528040) {
    Bad "   缺少 .NET Framework 4.8（当前 Release=$rel）。"
    Bad "   Win10 1903 以下 / Win8.1 需要先装：https://dotnet.microsoft.com/download/dotnet-framework/net48"
    throw "环境不满足"
}
Ok "   .NET Framework 4.8  OK"

# 渲染靠本机 Edge / Chrome 的无头模式，两个都没有就跑不起来
$cands = @(
    (Join-Path ${env:ProgramFiles(x86)} "Microsoft\Edge\Application\msedge.exe"),
    (Join-Path $env:ProgramFiles "Microsoft\Edge\Application\msedge.exe"),
    (Join-Path $env:LOCALAPPDATA "Microsoft\Edge\Application\msedge.exe"),
    (Join-Path $env:ProgramFiles "Google\Chrome\Application\chrome.exe"),
    (Join-Path ${env:ProgramFiles(x86)} "Google\Chrome\Application\chrome.exe")
)
$browser = $cands | Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1
if (-not $browser) {
    Bad "   没找到 Microsoft Edge 或 Google Chrome，玻璃渲染不了。"
    Bad "   Windows 10/11 自带 Edge，若被精简过请先装 Edge。"
    throw "环境不满足"
}
$browserName = if ((Split-Path $browser -Leaf) -like "*msedge*") { "Microsoft Edge" } else { "Google Chrome" }
Ok ("   渲染内核  " + $browserName + "  OK")

Stop-PowerPoint

# ---------------------------------------------------------------- 复制文件
Say "== 2 部署文件 ==" Cyan

if ($repoMode) {
    $dllSrc = Join-Path $root "plugin\csaddin\bin\Release\LiquidGlassAddin.dll"
    if (-not (Test-Path $dllSrc)) {
        Say "   未找到已编译的 dll，正在编译（需要 .NET SDK）…" Yellow
        Push-Location (Join-Path $root "plugin\csaddin")
        dotnet build -c Release -v q
        Pop-Location
    }
} else {
    $dllSrc = Join-Path $here "LiquidGlassAddin.dll"
}
if (-not (Test-Path $dllSrc)) { throw "找不到 LiquidGlassAddin.dll（$dllSrc）" }

if (-not (Test-Path $dst)) { New-Item -ItemType Directory -Force -Path $dst | Out-Null }
Copy-Item $dllSrc (Join-Path $dst "LiquidGlassAddin.dll") -Force

# 渲染页 + 渲染引擎：render\index.html 里 <script src="../studio/engine.js">
foreach ($sub in @("studio", "render")) {
    $from = Join-Path $root $sub
    if (-not (Test-Path $from)) { throw "缺少 $sub 目录（$from）" }
    $to = Join-Path $dst $sub
    if (Test-Path $to) { Remove-Item $to -Recurse -Force }
    Copy-Item $from $to -Recurse -Force
}
Get-ChildItem (Join-Path $dst "render") -Filter "_job_*.html" -ErrorAction SilentlyContinue | Remove-Item -Force
Ok ("   " + $dst)

# ---------------------------------------------------------------- 注册 COM
Say "== 3 注册组件 ==" Cyan

if (-not (Test-Path $progKey)) { New-Item -Path $progKey -Force | Out-Null }
Set-ItemProperty -Path $progKey -Name "(default)" -Value "PowerPoint 液态玻璃加载项"
if (-not (Test-Path (Join-Path $progKey "CLSID"))) { New-Item -Path (Join-Path $progKey "CLSID") -Force | Out-Null }
Set-ItemProperty -Path (Join-Path $progKey "CLSID") -Name "(default)" -Value $guid

if (-not (Test-Path $clsidKey)) { New-Item -Path $clsidKey -Force | Out-Null }
Set-ItemProperty -Path $clsidKey -Name "(default)" -Value "PowerPoint 液态玻璃加载项"

$inproc = Join-Path $clsidKey "InprocServer32"
if (-not (Test-Path $inproc)) { New-Item -Path $inproc -Force | Out-Null }
$dll = Join-Path $dst "LiquidGlassAddin.dll"
Set-ItemProperty -Path $inproc -Name "(default)" -Value (Join-Path $env:WINDIR "System32\mscoree.dll")
Set-ItemProperty -Path $inproc -Name "ThreadingModel" -Value "Both"
Set-ItemProperty -Path $inproc -Name "Class" -Value $progId
Set-ItemProperty -Path $inproc -Name "Assembly" -Value "LiquidGlassAddin, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null"
Set-ItemProperty -Path $inproc -Name "RuntimeVersion" -Value "v4.0.30319"
Set-ItemProperty -Path $inproc -Name "CodeBase" -Value ("file:///" + ($dll -replace '\\', '/'))

# ---------------------------------------------------------------- 挂到功能区
Say "== 4 注册到 PowerPoint ==" Cyan
if (-not (Test-Path $base)) { New-Item -Path $base -Force | Out-Null }
if (-not (Test-Path $addinKey)) { New-Item -Path $addinKey -Force | Out-Null }
Set-ItemProperty -Path $addinKey -Name "LoadBehavior" -Value 3 -Type DWord
Set-ItemProperty -Path $addinKey -Name "FriendlyName" -Value "液态玻璃" -Type String
Set-ItemProperty -Path $addinKey -Name "Description" -Value "在 PowerPoint 里一键生成液态玻璃效果" -Type String

# 早期 VBA 版本会和新加载项打架
$oldVba = "HKCU:\Software\Microsoft\Office\16.0\PowerPoint\AddIns\LiquidGlass"
if (Test-Path $oldVba) { Remove-Item $oldVba -Recurse -Force; Say "   已清理旧版注册" }
$oldPpam = Join-Path $env:APPDATA "Microsoft\AddIns\LiquidGlass.ppam"
if (Test-Path $oldPpam) { [IO.File]::Delete($oldPpam); Say "   已删除旧版 ppam" }

# ---------------------------------------------------------------- 收尾检查
Say "== 5 自检 ==" Cyan
$okAll = $true
if (-not (Test-Path $dll)) { Bad "   dll 不在位"; $okAll = $false }
if (-not (Test-Path (Join-Path $dst "render\index.html"))) { Bad "   render\index.html 不在位"; $okAll = $false }
if (-not (Test-Path (Join-Path $dst "studio\engine.js"))) { Bad "   studio\engine.js 不在位"; $okAll = $false }
if (-not (Test-Path $addinKey)) { Bad "   注册表项缺失"; $okAll = $false }

if ($okAll) {
    Ok ""
    Ok "安装完成。打开 PowerPoint，功能区最右边会多出一个「液态玻璃」选项卡。"
    Say "  第一次用：选中形状 → 点「应用玻璃」" DarkGray
    Say "  卸载：双击 卸载.bat，或运行 install.ps1 -Uninstall" DarkGray
} else {
    Bad "安装不完整，请把上面的红字发给我。"
    exit 1
}
