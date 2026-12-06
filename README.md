# 液态玻璃 · PowerPoint 加载项

本插件使用Gemini 4、DeepSeek V4.1 Flash 1017和Kimi K3.1 Pro制作

在 PowerPoint 里选中形状，点一下按钮，它就会变成 iOS 26 那样的**液态玻璃**面板。
玻璃按**原生分辨率**渲染成图片插回本页，文字仍是普通文本框，会跟随液态玻璃一起移动 —— 换台电脑、用 WPS、手机上打开都正常显示。

![效果](docs/images/hero.jpg)

- 真轮廓：矩形 / 圆角矩形（平滑圆角）/ 圆 / 三角 / 胶囊 / 文本框 / 图片
- 16 个连续参数 + 9 套预设材质，改完回车即时重渲染
- 玻璃只折射**它那一层往下**的图层，文字浮在玻璃上
- 拖动形状玻璃跟着移动，换安装了插件的机器也能重算

![功能区](docs/images/ribbon.png)

## 安装

1. 在 [Releases](../../releases) 下载 `液态玻璃-v3.5.zip`，解压到任意目录（**路径不得包含殊符号**，可包含中文）。
2. 关闭 PowerPoint，双击 **`安装.bat`**。
   - 不需要管理员权限，只写当前用户（`HKCU` + `%APPDATA%\LiquidGlass`）。
   - 安装脚本会先自检：.NET Framework 4.8、Edge/Chrome、PowerPoint 是否在运行。
3. 打开 PowerPoint，功能区最右边多出「液态玻璃」选项卡。

卸载：双击 **`卸载.bat`**（或 `install.ps1 -Uninstall`）。会把注册表项、程序目录、浏览器缓存、临时文件一起清掉。

**环境要求**：Windows 10 1803+ / Windows 11，.NET Framework 4.8，64 位 PowerPoint 2016 及以上，本机有 Microsoft Edge 或 Chrome（Win10/11 自带 Edge）。

## 用法

1. 选中形状 → 点「应用玻璃」。
2. 用「材质」菜单换预设，或直接改右侧 16 个参数框（回车生效），每个框右边的 `−` `+` 是微调（Ctrl 一次 10 档）。
3. 拖动形状玻璃跟着走；「更新」用于背景改动后重算；「移除」还原形状原来的填充。

细节见 [使用说明.md](使用说明.md)。

## 从源码构建

```powershell
git clone <repo> && cd WBD_LiquidGlass
dotnet build plugin\csaddin\LiquidGlassAddin.csproj -c Release
powershell -ExecutionPolicy Bypass -File plugin\install-cs.ps1
```

打包给他人（生成 `dist\液态玻璃-vX.Y.zip`）：

```powershell
powershell -ExecutionPolicy Bypass -File tools\build-dist.ps1 -Version 3.5
```

## 目录

```
plugin/csaddin/     C# COM 加载项（IDTExtensibility2 + IRibbonExtensibility）
  Connect.cs        功能区、形状识别、截图、渲染调度、贴图、层级
plugin/install-cs.ps1   安装/卸载（源码目录与发行包通用）
studio/engine.js    WebGL2 渲染引擎（单文件，零依赖）
studio/index.html   独立工作台：调参、导出 PNG/pptx
render/index.html   加载项用的离屏渲染页
tools/gen_ribbon.py 生成功能区 XML（改布局只改它）
tools/pptest/       端到端测试（真 PowerPoint + 真鼠标点击）
tools/build-dist.ps1 打包发行版
```

## 实现要点

- **渲染管线**：由于 PowerPoint 不能叠加实时图层，所以采用「隐藏玻璃与目标形状 → 截图 → 离屏渲染 → 插回图片」的思路，参数保存为形状 Tag 便于重新计算。此结构是 PowerPoint 的客观限制，详见 [NOTICE.md](NOTICE.md)。
- **渲染器**：无头 Edge（`--headless=new` + CDP）里跑 WebGL2，按形状实际像素尺寸输出图像，故边缘是原生锐度，不是放大的位图。
- **形状**：超椭圆 SDF，指数 4.5 得到平滑圆角；`r ≥ min(w,h)/2` 时退化为真半圆，在使用胶囊形状（流程图：终止）时，不论拉长拉高都不会变成近似矩形的样子。
- **层级与作用域**：玻璃插在目标形状的下一层，截图时只会隐藏「玻璃所在层及以上层」，故玻璃框住的范围里、它下面的所有图层都会被包括入计算范围。
- **背景过期检测**：每块玻璃都记录了截图时下面压着的形状数量，图层结构发生变动就会自动刷新状态。

## 目前限制

- 仅 Windows 版 PowerPoint 可编辑；输出是图片，WPS / Mac / 手机上只能查看不能改参数。
- 功能区输入框只支持键盘输入 + 回车（Office 拒绝把滚轮和上下键转发给功能区控件），微调请用 `−` `+`。
- 玻璃的背景是应用/更新时截取的；换背景图需要手动点「更新」。
- 投影只保留形状外约 7pt，更远的阴影会被裁切掉。

## 许可

代码 MIT，见 [LICENSE](LICENSE)。第三方组件与原创性声明见 [NOTICE.md](NOTICE.md)。
