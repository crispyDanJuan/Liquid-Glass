# 液态玻璃 · PowerPoint 加载项

在 PowerPoint 里选中形状，点一下按钮，它就成了 iOS 26 那种**液态玻璃**面板。
玻璃按**原生分辨率**渲染成图片插回本页，文字仍是普通文本框 —— 换台电脑、用 WPS、手机上打开都正常显示。

![效果](docs/images/hero.jpg)

- 真轮廓：矩形 / 圆角矩形 / 圆 / 三角 / 胶囊 / 文本框 / 图片
- 16 个连续参数 + 9 套预设材质，改完回车即时重渲染
- 玻璃只折射**它那一层往下**的图层，文字浮在玻璃上
- 拖动形状玻璃跟着走，层级不会掉；换机器也能重算
- 动画录制：把玻璃的一段运动逐帧重算折射，合成 MP4 贴回原位置（P1：直线平移 + 旋转 + 缓动）

![功能区](docs/images/ribbon.png)

## 安装（给别人用的方式）

1. 到 [Releases](../../releases) 下载 `液态玻璃-v3.5.zip`，解压到任意目录（**路径别带特殊符号**，中文可以）。
2. 关掉 PowerPoint，双击 **`安装.bat`**。
   - 不需要管理员权限，只写当前用户（`HKCU` + `%APPDATA%\LiquidGlass`）。
   - 安装脚本会先自检：.NET Framework 4.8、Edge/Chrome、PowerPoint 是否在运行。
3. 打开 PowerPoint，功能区最右边多出「液态玻璃」选项卡。

卸载：双击 **`卸载.bat`**（或 `install.ps1 -Uninstall`）。会把注册表项、程序目录、浏览器缓存、临时文件一起清掉。

**环境要求**：Windows 10 1803+ / Windows 11，.NET Framework 4.8（系统自带），64 位 PowerPoint 2016 及以上，本机有 Microsoft Edge 或 Chrome（Win10/11 自带 Edge）。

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

打包给别人（生成 `dist\液态玻璃-vX.Y.zip`）：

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

- **渲染管线**：PowerPoint 不能叠加实时图层，所以是「隐藏玻璃与目标形状 → 截图 → 离屏渲染 → 插回图片」，参数存形状 Tag 便于重算。这个结构是 PowerPoint 的客观限制，详见 [NOTICE.md](NOTICE.md)。
- **渲染器**：无头 Edge（`--headless=new` + CDP）里跑 WebGL2，按形状实际像素尺寸出图，所以边缘是原生锐度，不是放大的位图。
- **形状**：圆角矩形用正圆弧、半径直接取 `Adjustments(1)×短边`，和 PowerPoint 的轮廓严格重合；胶囊在 `r ≥ min(w,h)/2` 时退化为真半圆，拉长拉高都不会变方。
- **层级与作用域**：玻璃插在目标形状的下面一层，截图时只藏「玻璃那一层及以上」，于是玻璃框住的范围里、它下面的所有图层都会被折进去。
- **背景过期检测**：每块玻璃记着「截图时下面压着几个形状」，图层结构一变就自动重截。

- **动画录制**：`Browser.ShotSequence` 一次背景渲染 N 帧，`shared/MfWriter.cs` 用系统自带的 Media Foundation 直接写 H.264 MP4（不依赖 ffmpeg）。视频不透明，只能把背景一起烤进去，所以录制区域取玻璃扫过的范围。

## 已知限制

- 仅 Windows 版 PowerPoint 可编辑；输出是图片，WPS / Mac / 手机上只能看不能改参数。
- 功能区输入框只支持键盘输入 + 回车（Office 不把滚轮和上下键转发给功能区控件），微调请用 `−` `+`。
- 玻璃的背景是应用/更新那一刻截的；换背景图要手动点「更新」。
- 投影只保留形状外约 7pt，更远的阴影会被裁掉。

## 许可

代码 MIT，见 [LICENSE](LICENSE)。第三方组件与原创性声明见 [NOTICE.md](NOTICE.md)。
