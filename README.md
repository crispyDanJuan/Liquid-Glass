# Liquid Glass · PowerPoint 液态玻璃加载项（v4.0）

在 PowerPoint 里选中任意形状，点一下「应用玻璃」，就能做出 Apple iOS 26 风格的**液态玻璃**效果。
玻璃按**原生高清分辨率**生成图片插回页面，文字仍然留在玻璃上方、照常编辑——发给没装插件的电脑、WPS、Mac 或手机都能正常打开放映。

![液态玻璃效果](docs/images/hero.jpg)

---

## 核心特性

- **贴近 iOS 26 的清透玻璃质感**：默认「标准玻璃」中心完全清澈透明（0 模糊、0 杂点），边缘带有平滑自然的液态折光、360° 极细双峰亮边与自然投影。
- **9 套名副其实的预设样式**：标准玻璃、磨砂玻璃、水晶高透、烟熏深色、胶囊按钮、白雾面板、冰晶、液态金属、玻璃砖，一键切换。
- **支持多种真实轮廓**：矩形、圆角矩形、圆形/椭圆、等腰三角形、胶囊、文本框、图片均可直接使用。
- **PowerPoint 原生右侧参数面板**：像「动画窗格」「选择窗格」一样从右侧滑出，自动跟随 Office 浅色/深色主题与系统高 DPI；全部 16 项参数支持滑块拖动、键盘直接输入数字、双击名称恢复默认，底部自带大号玻璃选色板。
- **极速本地计算，零外部依赖**：内置原生多线程 C# 渲染引擎，不联网、不装额外运行环境；单块实时调参约 **110–300ms**，录制 2 秒 60 帧动画视频约 **1.4 秒**出片。
- **所见即所得的日常操作**：
  - 拖动玻璃时可实时预览移动位置，松手后自动按新背景重算；
  - 同页或跨页按 `Ctrl+C / Ctrl+V` 复制玻璃，会自动补出完整的新液态玻璃；
  - 玻璃只折射自己那一层往下的图层，支持多块玻璃叠放与层级联动；
  - 动画录制支持平移、旋转与变速曲线；改完参数后点「更新视频」即可一键替换旧视频，删掉视频则自动恢复原玻璃。

### 9 套预设样式一览

![9 套预设样式](docs/images/presets.jpg)

### 原生右侧参数面板与动画设置

![右侧参数面板与录制弹窗](docs/images/panel.png)

---

## 安装与卸载

### 普通用户安装（推荐）

1. 到 [Releases](../../releases) 下载 **`LiquidGlassv4.0.zip`** 并解压到任意目录（路径不要包含特殊符号，中文路径没问题）。
2. 先关闭 PowerPoint，双击 **`安装.bat`**。
   - 不需要管理员权限，只写入当前用户（`HKCU` 注册表 + `%APPDATA%\LiquidGlass`）。
   - 安装脚本会自动检查系统环境并注册 PowerPoint 加载项与右侧任务窗格。
3. 重新打开 PowerPoint，功能区最右边会出现 **「液态玻璃」** 选项卡。

### 卸载

关闭 PowerPoint 后双击 **`卸载.bat`**（或运行 `install.ps1 -Uninstall`），会自动清理注册表项、程序目录和临时缓存文件。

### 系统要求

- Windows 10（1803 及以上）或 Windows 11
- .NET Framework 4.8（Windows 10/11 系统自带）
- 64 位 Microsoft PowerPoint 2016 / 2019 / 2021 / Microsoft 365

---

## 快速上手

1. **生成玻璃**：选中任意形状（或带文字的圆角矩形），点功能区 **「应用玻璃」**。
2. **换样式 / 调参数**：
   - 点 **「样式预设」** 一键切换 9 种预设；
   - 点 **「参数面板」** 打开右侧「设置液态玻璃」窗格，拖动滑块或点进数字框直接打字，效果实时刷新；双击参数名可恢复默认。
3. **移动与复制**：直接拖动即可预览新位置，松手自动刷新折射；直接 `Ctrl+C / Ctrl+V` 即可复制出新玻璃。
4. **制作动画**：选中玻璃点 **「录制动画」**，设好方向、距离、旋转角度和时长即可生成 MP4 视频；之后若调整参数，选中视频点右侧面板底部的 **「更新视频」** 即可自动替换旧视频。
5. **还原形状**：点 **「移除玻璃」** 删除玻璃效果并恢复原来的颜色和边框。

更多细节与参数说明见 [使用说明.md](使用说明.md)。

---

## 从源码构建与打包

需要 .NET SDK（如 .NET 6 / 8 SDK，用于编译 `.NET Framework 4.8` 目标）：

```powershell
git clone <repo>
cd WBD_LiquidGlass
dotnet build plugin\csaddin\LiquidGlassAddin.csproj -c Release
powershell -ExecutionPolicy Bypass -File plugin\install-cs.ps1
```

打包独立发行版（生成 `dist\LiquidGlassv4.0.zip`）：

```powershell
powershell -ExecutionPolicy Bypass -File tools\build-dist.ps1 -Version 4.0
```

---

## 项目结构

```text
plugin/csaddin/          PowerPoint C# COM 加载项
  Connect.cs             功能区回调、形状识别、拖动预览、复制补全与层级管理
  NativeGlassEngine.cs   零依赖原生多线程液态玻璃渲染引擎（静态图 + 动画零拷贝）
  ParamPaneUI.cs         PowerPoint 原生右侧任务窗格与 Fluent 风格控件
  Theme.cs               Office 浅色/深色主题与系统高 DPI 自动检测
  Anim.cs / AnimForm.cs  动画视频录制、一键更新替换与设置弹窗
plugin/install-cs.ps1    安装/卸载脚本（源码目录与发行包通用）
shared/MfWriter.cs       Windows Media Foundation H.264 MP4 编码封装
studio/engine.js         WebGL2 渲染引擎（单文件，零依赖，与 C# 引擎算法同步）
studio/index.html        浏览器独立工坊：调参、导出 PNG / PPTX
render/index.html        备用无头离屏渲染页
tools/gen_ribbon.py      功能区 XML 生成与校验脚本
tools/pptest/            端到端回归测试套件（真机 PowerPoint 10 项全链路测试）
tools/build-dist.ps1     发行包打包脚本
```

---

## 技术实现要点

- **原生多线程引擎**：`NativeGlassEngine.cs` 采用 `Parallel.For` + `unsafe` 像素管线、O(1) 滑动盒式金字塔高斯模糊、平坦中心快路径及整页背景内存缓存，避免无头浏览器冷启动与进程间拷贝开销。
- **光学渲染模型**：采用 Apple Convex Squircle 表面高度剖面 + Snell 物理折射、Beer-Lambert 物理滤色有色玻璃与 360° 双峰菲涅尔亮边，并与 `studio/engine.js`（WebGL2）保持算法同步。
- **原生右侧任务窗格**：实现 Office `ICustomTaskPaneConsumer` 接口，以 `ParamPaneHost`（UserControl ActiveX）托管参数面板，完整融入 PowerPoint 原生停靠体系。
- **视频编码**：直接调用 Windows 系统自带的 Media Foundation（`shared/MfWriter.cs`）将 BGRA 帧流式编码为 H.264 MP4，无需额外安装 FFmpeg。

---

## 已知限制与后续计划

- 仅支持 Windows 版 PowerPoint 编辑参数；导出的页面内容为高清图片/视频，WPS、Mac 和手机端可正常查看和放映。
- 玻璃外部投影保留形状外约 7pt 范围，避免选中框过大。
- **动画路线**：当前 v4.0 为**初级动画阶段**（支持平移、旋转与变速曲线）；后续版本将开发**高级动画**，支持直接读取用户在 PowerPoint 中设置的原生动画效果自动生成液态玻璃视频。

---

## 开源许可

代码采用 MIT 协议开源，详见 [LICENSE](LICENSE)。第三方组件与原创性声明见 [NOTICE.md](NOTICE.md)。
