# Liquid Glass · PowerPoint 液态玻璃加载项（v5.1）

本工具v4.0以后的版本使用Gemini 4制作，v3.5以前的版本使用DeepSeek V4.1 Flash、Kimi K3.1 Pro进行制作。

在 PowerPoint 里选中任意形状，点一下「应用玻璃」，就能做出 Apple iOS 26 风格的**液态玻璃**效果。
玻璃按**原生高清分辨率**生成图片插回页面，文字仍然留在玻璃上方、照常编辑——发给没装插件的电脑、WPS、Mac 或手机都能正常打开放映。

![液态玻璃效果](docs/images/hero.jpg)

---

## 核心特性

- **贴近 iOS 26 的清透玻璃质感**：默认「标准玻璃」中心完全清澈透明（0 模糊、0 杂点），边缘带有平滑自然的液态折光、360° 极细双峰亮边与自然投影；圆角矩形采用 iOS 风格平滑圆角（Squircle）曲率。
- **9 套名副其实的预设样式**：标准玻璃、磨砂玻璃、水晶高透、烟熏深色、胶囊按钮、白雾面板、冰晶、液态金属、玻璃砖，一键切换。
- **支持多种真实轮廓**：矩形、圆角矩形（平滑圆角）、圆形/椭圆、等腰三角形、胶囊、文本框、图片均可直接使用。
- **PowerPoint 原生右侧参数面板**：像「动画窗格」「选择窗格」一样从右侧滑出，自动跟随 Office 浅色/深色主题与系统高 DPI；全部 16 项参数支持滑块拖动、键盘直接输入数字、双击名称恢复默认，底部自带大号玻璃选色板。
- **高级单页动画引擎（v5.0 新增）**：直接读取 PowerPoint 原生编排的**进入 / 强调 / 退出 / 动作路径**动画，支持多块玻璃混排与「与上一动画同时」；对强调动画把动态效果直接作用在玻璃底图上再实时合成折射；支持弹跳等物理曲线、按动画阶段自动抓取纯净底图，以及播放完毕自动退出的瞬态衔接视频段。
- **跨页「页面切换」引擎（v5.0 新增）**：一键解决跨页「平滑（Morph）」及推进、擦除、淡出等原生切换时的玻璃重影与穿帮问题；支持 4 级跨页玻璃自动匹配（`!!` 强制命名匹配 / 复制源 ID 追踪 / 名称与文字匹配 / 几何就近匹配）、连续 SDF 形状变形（正圆 ↔ 圆角矩形 ↔ 胶囊）、原生背景切换流式合成，并提供「本页开场视频」与「自动过渡页」双模式，删掉产物即可自动还原。
- **极速本地计算，零外部依赖**：内置原生多线程 C# 渲染引擎，不联网、不装额外运行环境；单块实时调参约 **110–300ms**，录制 2 秒 60 帧动画视频约 **1.4 秒**出片。
- **所见即所得的日常操作**：
  - 拖动玻璃时可实时预览移动位置，松手后自动按新背景重算；
  - 同页或跨页按 `Ctrl+C / Ctrl+V` 复制玻璃（无论单独复制玻璃、单独复制透明目标形状还是成对复制），都会自动补全目标并按新位置刷新底图，且支持不等比拉伸不走形；
  - 背景改色、挪动背景图或调整下方图层层级时会自动检测并重截更新；
  - 动画与切换视频均支持选中后在右侧面板点「更新视频」一键重录替换，删掉视频则自动恢复原玻璃或原页面切换设置。

### 9 套预设样式一览

![9 套预设样式](docs/images/presets.jpg)

### 原生右侧参数面板与动画设置

![右侧参数面板与录制弹窗](docs/images/panel.png)

---

## 安装与卸载

### 普通用户安装（推荐）

1. 到 [Releases](../../releases) 下载 **`LiquidGlassv5.1.zip`**（或纯静态精简版 **`LiquidGlassStaticv5.1.zip`**）并解压到任意目录（路径不要包含特殊符号，中文路径没问题）。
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
3. **移动与复制**：直接拖动即可预览新位置，松手自动刷新折射；同页或跨页 `Ctrl+C / Ctrl+V` 均可复制出新玻璃并自动按新背景更新。
4. **制作动画**：选中玻璃点 **「录制动画」**，可直接读取你在 PowerPoint「动画」选项卡设好的进入、强调、退出和路径动画（支持多块玻璃与「与上一动画同时」），也支持快速设定方向、旋转和变速曲线生成 MP4 视频；之后若调整参数，选中视频点右侧面板底部的 **「更新视频」** 即可自动替换旧视频。
5. **页面切换**：在相邻两页设好「平滑」或推进、擦除等原生切换并放置玻璃后，停在目标页点 **「页面切换」**，即可生成无重影的跨页液态玻璃切换视频（支持本页开场与自动过渡页两种模式，删掉切换视频或过渡页即自动还原原切换设置）。
6. **还原形状**：点 **「移除玻璃」** 删除玻璃效果并恢复原来的颜色和边框。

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

打包独立发行版（生成 `dist\LiquidGlassv5.1.zip` 与纯静态版 `dist\LiquidGlassStaticv5.1.zip`）：

```powershell
powershell -ExecutionPolicy Bypass -File tools\build-dist.ps1 -Version 5.1
powershell -ExecutionPolicy Bypass -File tools\build-dist.ps1 -Version 5.1 -StaticOnly
```

---

## 项目结构

```text
plugin/csaddin/          PowerPoint C# COM 加载项
  Connect.cs             功能区回调、形状识别、拖动预览、复制补全与层级管理
  NativeGlassEngine.cs   零依赖原生多线程液态玻璃渲染引擎（静态图 + 动画零拷贝）
  ParamPaneUI.cs         PowerPoint 原生右侧任务窗格与 Fluent 风格控件
  Theme.cs               Office 浅色/深色主题与系统高 DPI 自动检测
  Anim.cs / AnimForm.cs        动画视频录制（原生时间轴解析/多玻璃/瞬态衔接）、一键更新与弹窗
  Transition.cs / TransitionForm.cs  跨页页面切换引擎（平滑/推进等原生底图流式合成与双模式交付）
plugin/install-cs.ps1          安装/卸载脚本（源码目录与发行包通用）
shared/MfWriter.cs             Windows Media Foundation H.264 MP4 编码封装
shared/MfReader.cs             Windows Media Foundation H.264 MP4 逐帧解码封装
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
- **视频编解码**：直接调用 Windows 系统自带的 Media Foundation（`shared/MfWriter.cs` 与 `shared/MfReader.cs`）完成 H.264 MP4 帧级解码与流式编码，无需额外安装 FFmpeg。
- **动态动画与跨页切换**：单页动画按 `TimeLine.MainSequence` 分点击段（WithPrevious/AfterPrevious）提取纯净底图，视频以「显现 → 播放 → 退出」瞬态段精确衔接；跨页切换通过隐藏窗口临时导出原生切换 MP4 并解码流式合成为连续变形的液态玻璃视频。

---

## 已知限制与后续计划

- 仅支持 Windows 版 PowerPoint 编辑参数；导出的页面内容为高清图片/视频，WPS、Mac 和手机端可正常查看和放映。
- 玻璃外部投影保留形状外约 7pt 范围，避免选中框过大。
- **跨页「平滑」与切换**：若多页存在名称不同的同类玻璃，可在形状名称前缀加上 `!!组名`（如 `!!card1`）强制指定跨页一一对应。

---

## 开源许可

代码采用 MIT 协议开源，详见 [LICENSE](LICENSE)。第三方组件与原创性声明见 [NOTICE.md](NOTICE.md)。
