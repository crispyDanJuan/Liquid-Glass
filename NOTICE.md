# 来源与独立性说明

本项目是**独立实现**，不是任何商业软件的逆向、反编译或代码复制。下面把「和 LiquidMorph 到底像到什么程度」逐层拆开讲清楚，方便任何人核对。

## 一、结论

| 层面 | 相似度 | 说明 |
|---|---|---|
| 产品形态（PowerPoint 加载项 + 生成玻璃图片） | 高 | 这是 PowerPoint 的客观限制决定的，见第二节 |
| 渲染管线（截图 → 离屏渲染 → 插回图片） | 高 | 同上。业界做 PPT 玻璃效果只有这一条路 |
| 参数模型（有哪些可调项） | 中 | 都是「玻璃」这一物理对象的旋钮，必然重合一部分；命名与取值全部不同 |
| 着色器代码 | 无可比性 | LiquidMorph 的着色器编译后压在其私有资源包 `assets.lmb` 里，无法读取；本项目着色器为本仓库原创，含中文注释 |
| 界面文案 / 预设名称 / 图标 / 资源 | 无 | 全部自拟，未使用对方任何字符串或图片 |

**没有一行代码、一张图、一个字符串来自 LiquidMorph。**

## 二、为什么「管线」会像

PowerPoint 的加载项**不能**在幻灯片上叠加实时图层：没有可编程的合成层，也不能接管绘制。想让玻璃真正「压在背景上、文字浮在玻璃上」，只有一条路：

1. 把当前页（隐藏玻璃与目标形状后）截成位图；
2. 用离屏渲染器算出玻璃像素；
3. 把结果作为图片插回页面，夹在背景与文字之间；
4. 参数存进形状的 Tag，下次改参数时用同一张背景重算。

LiquidMorph 用的是这条路（WebView2 宿主 + 私有渲染包），本项目也是这条路（无头 Edge/Chrome + WebGL2）。这是**问题本身的结构**，不是抄来的设计——换成任何一家来做，第 1～4 步都一样。

差别在于每一步的实现：本项目不需要额外装 WebView2 运行时（直接用系统自带 Edge 的 headless 模式）、不需要常驻宿主进程、参数存在形状 Tag 里因此换机器也能重算。

## 三、参数模型对照

LiquidMorph 的参数名可从其 `LiquidGlass.dll` 的字符串表读到（`EdgeAngle`、`EdgeType`、`RefractionStrength`、`DispersionStrength`、`DispersionDepth`、`PatternAngle`、`PatternScale`、`LightAngle`、`Bevel`、`CornerRatio` 等）。本项目的 16 个参数是重新设计的，名称刻意避开对方术语：

| 本项目 | LiquidMorph 中相近的项 | 差异 |
|---|---|---|
| 弧边宽度 `bezel` | `Bevel` | 我们的是「折射带宽度（像素）」，含上限夹紧逻辑 |
| 折射力度 `refract` | `RefractionStrength` | 无量纲倍率，与透镜厚度相乘 |
| 透镜厚度 `thickness` | — | 本项目独有：影响光程与中心缩放 |
| 内容缩放 `mag` | — | 本项目独有：整体放大/缩小折射内容 |
| 背景模糊 `blur` | — | 本项目为多遍可分离高斯 |
| 彩虹色散 / 色散范围 | `DispersionStrength` / `DispersionDepth` | 我们按「越靠边越强」的幂函数衰减 |
| 边缘坡度 `edgeAngle` | `EdgeAngle` | 同名概念，公式不同 |
| 颜色浓度 / 高光强度 / 高光宽度 | `Tint` / 相关 | 参数拆分方式不同 |
| 纹理强度 / 方向 / 粗细 | `PatternAngle` / `PatternScale` / `PatternDepth` | 我们叫「纹理」，且是表面颗粒噪声，非图案贴图 |
| 光源方向 / 投影浓度 | `LightAngle` / 相关 | 我们用双层高斯投影 + 有向边缘光 |
| — | `EdgeType`（离散边缘剖面选择） | **本项目没有**：不做剖面预设，用连续参数 |

## 四、着色器实现上的自有部分

`studio/engine.js` 里的玻璃片元着色器是本仓库原创，几个关键处理在公开资料里查不到同样写法：

- **形状轮廓**：超椭圆 SDF（指数可调），`r ≥ min(w,h)/2` 时指数退化为 2 得到真半圆（胶囊两端不会变方）；圆角矩形用指数 4.5 得到 iOS 那种曲率连续的平滑圆角；椭圆、三角形各有专用 SDF。
- **倒角带宽夹紧**：`bezelCap = min(halfW, halfH) * 0.55`，超出只增强折射、不改轮廓——这是为了解决「调大边缘扩散形状就变形」。
- **折射偏移夹紧**：`min(bendPx, min(half) * 0.6)`，防止采样出画面外产生条纹。
- **边缘透镜带**：倒角那一圈几乎不模糊、只被强烈弯折，用 `mix(blurTex, sharpTex, lensBand)` 实现玻璃厚度感。
- **双层投影**：`σ=6` 接触阴影 + `σ=14` 远场柔影叠加，并在贴图边界做 `smoothstep(0,24)` 淡出，避免图片边缘出现直线。
- **有向边缘光**：`N·L` 的两次幂（受光侧亮、背光侧压暗）+ 顶部内侧细亮线。

其中两个通用 SDF 公式（椭圆距离、三角形距离）参考了 **Inigo Quilez** 的公开实现（MIT），见下节。

## 五、第三方

| 组件 | 用途 | 许可 |
|---|---|---|
| Inigo Quilez 的 2D SDF 公式（`sdEllipse`、`sdTriangle`） | 形状距离场 | MIT |
| [jszip](https://stuk.github.io/jszip/) | 工作台导出 pptx | MIT / GPLv3 双许可 |
| [PptxGenJS](https://gitbrent.github.io/PptxGenJS/) | 工作台生成示例 pptx | MIT |
| Microsoft Edge / Chrome（系统自带，不随包分发） | 无头 WebGL 渲染 | 各自许可 |

`studio/vendor/` 下的两个文件是上述库的压缩发行版，保留原版权头。

## 六、如果你要基于本项目二次开发

- 保留 `LICENSE` 与 `NOTICE.md`；
- 不要把自己改的版本说成 LiquidMorph，也不要用它的图标、预设名、界面文案；
- 本项目与 LiquidMorph 的作者无任何关系，未获其授权、也未使用其代码。
