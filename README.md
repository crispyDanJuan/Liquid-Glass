# 液态玻璃 · PowerPoint 加载项

本插件使用Gemini 4、DeepSeek V4.1 Flash 1017和Kimi K3.1 Pro制作

在 PowerPoint 里选中形状，点一下按钮，它就成了 iOS 26 那种**液态玻璃**面板。
玻璃按**原生分辨率**渲染成图片插回本页，文字仍是普通文本框 —— 换台电脑、用 WPS、手机上打开都正常显示。

![效果](docs/images/hero.jpg)

- 真轮廓：矩形 / 圆角矩形 / 圆 / 三角 / 胶囊 / 文本框 / 图片
- **Apple iOS 26 液态玻璃光学效果**：纯净透明中心（0 模糊 0 杂点）、Convex Squircle 凸面 + Snell 物理折光、360° 双峰菲涅尔亮边、物理滤色有色玻璃
- **零依赖原生多线程 C# 渲染引擎**：无需启动浏览器，单块实时调参约 110–300ms，60 帧 2 秒 H.264 动画视频约 1.4 秒出片
- **PowerPoint 原生右侧任务窗格**：像「动画窗格」「选择窗格」一样从右侧滑出，自动跟随 Office 浅色/深色主题与系统高 DPI，支持滑块拖动、键盘直接输入数字、大号玻璃选色板和 9 套精调预设样式
- 拖动实时预览移动位置，同页/跨页 `Ctrl+C / Ctrl+V` 自动生成完整液态玻璃，删掉视频自动恢复原玻璃
- 动画录制：逐帧重算折射合成 MP4 视频；修改参数后可一键「更新视频」自动替换旧视频

![功能区](docs/images/ribbon.png)

## 安装（给别人用的方式）

1. 到 [Releases](../../releases) 下载 `LiquidGlassv4.0.zip`，解压到任意目录（**路径别带特殊符号**，中文可以）。
2. 关掉 PowerPoint，双击 **`安装.bat`**。
   - 不需要管理员权限，只写当前用户（`HKCU` + `%APPDATA%\LiquidGlass`）。
   - 安装脚本会自动检查 .NET Framework 4.8 与 PowerPoint 运行状态并注册原生右侧任务窗格。
3. 打开 PowerPoint，功能区最右边多出「液态玻璃」选项卡。

卸载：双击 **`卸载.bat`**（或 `install.ps1 -Uninstall`）。会把注册表项、程序目录和临时文件一起清掉。

**环境要求**：Windows 10 1803+ / Windows 11，.NET Framework 4.8（系统自带），64 位 PowerPoint 2016 及以上。

## 用法

1. 选中形状 → 点「应用玻璃」。
2. 用「样式预设」菜单一键切换 9 种玻璃样式，或点「参数面板」打开右侧原生设置窗格，拖动滑块或直接输入数字，实时看到效果。
3. 拖动形状时可实时预览移动位置，松手后自动按新背景重算；直接 `Ctrl+C / Ctrl+V` 即可复制出完整液态玻璃；点「移除玻璃」还原原形状。

细节见 [使用说明.md](使用说明.md)。

## 从源码构建

```powershell
git clone <repo> && cd WBD_LiquidGlass
dotnet build plugin\csaddin\LiquidGlassAddin.csproj -c Release
powershell -ExecutionPolicy Bypass -File plugin\install-cs.ps1
```

打包发行版（生成 `dist\LiquidGlassv4.0.zip`）：

```powershell
powershell -ExecutionPolicy Bypass -File tools\build-dist.ps1 -Version 4.0
```

## 目录

```
plugin/csaddin/          C# COM 加载项（IDTExtensibility2 + IRibbonExtensibility + ICustomTaskPaneConsumer）
  Connect.cs             功能区、形状识别、截图、拖动预览、复制补全、层级管理
  NativeGlassEngine.cs   零依赖原生多线程液态玻璃渲染引擎（含动画零拷贝输出）
  ParamPaneUI.cs         PowerPoint 原生右侧任务窗格与 Fluent 控件
  Theme.cs               Office 浅色/深色主题与系统高 DPI 自动适配
  Anim.cs / AnimForm.cs  动画视频录制、一键更新替换与设置弹窗
plugin/install-cs.ps1    安装/卸载（源码目录与发行包通用）
studio/engine.js         WebGL2 渲染引擎（单文件，零依赖，与 C# 引擎算法同步）
studio/index.html        独立工作台：调参、导出 PNG/pptx
render/index.html        备用离屏渲染页
tools/gen_ribbon.py      生成功能区 XML（改布局只改它）
tools/pptest/            端到端回归测试（真 PowerPoint 10 项全链路验收）
tools/build-dist.ps1     打包发行版
```

## 实现要点

- **原生多线程引擎**：`NativeGlassEngine.cs` 采用 `Parallel.For` + `unsafe` 指针像素管线、O(1) 滑动盒式金字塔高斯模糊、平坦中心快路径与整页背景内存缓存，摆脱无头浏览器冷启动和进程通信开销。
- **物理光学模型**：采用 Apple Convex Squircle 表面高度剖面 + Snell 物理折射、Beer-Lambert 物理滤色有色玻璃与 360° 双峰菲涅尔亮边，并与 `studio/engine.js`（WebGL2）保持完全一致。
- **原生右侧任务窗格**：实现 `ICustomTaskPaneConsumer`，由 PowerPoint 原生托管 `ParamPaneHost`（UserControl ActiveX），与「动画窗格」「选择窗格」完全一致。
- **层级、复制与动画联动**：玻璃插在目标形状下面一层，支持同页/跨页复制自动补全玻璃、背景变化检测自动重捕；视频与原玻璃双向关联，更新视频自动清理旧视频，删除视频自动恢复原玻璃显示。

## 已知限制

- 仅 Windows 版 PowerPoint 可编辑；输出是图片/视频，WPS / Mac / 手机上可正常放映观看但不能调参。
- 动画当前处于初级阶段（支持平移、旋转与变速曲线）；直接读取 PowerPoint 原生动画效果自动录制将在后续版本推出。
- 投影只保留形状外约 7pt，更远的阴影会被裁掉。

## 许可

代码 MIT，见 [LICENSE](LICENSE)。第三方组件与原创性声明见 [NOTICE.md](NOTICE.md)。
