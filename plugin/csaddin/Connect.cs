using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Net;
using System.Net.WebSockets;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;

namespace LiquidGlassAddin
{
    [ComVisible(true)]
    [Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IDTExtensibility2
    {
        [DispId(1)] void OnConnection([MarshalAs(UnmanagedType.IDispatch)] object Application,
                                      ext_ConnectMode ConnectMode, [MarshalAs(UnmanagedType.IDispatch)] object AddInInst,
                                      [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)] void OnDisconnection(ext_DisconnectMode RemoveMode,
                                        [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)] void OnAddInsUpdate([MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)] void OnStartupComplete([MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)] void OnBeginShutdown([MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }

    public enum ext_ConnectMode { ext_cm_AfterStartup = 0, ext_cm_Startup = 1, ext_cm_External = 2, ext_cm_CommandLine = 3 }
    public enum ext_DisconnectMode { ext_dm_HostShutdown = 0, ext_dm_UserClosed = 1 }

    [ComVisible(true)]
    [Guid("000C0396-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonExtensibility
    {
        [DispId(1)] string GetCustomUI(string RibbonID);
    }

    [ComVisible(true)]
    [Guid("000C033B-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface _CustomTaskPane
    {
        [DispId(0)] string Title { [return: MarshalAs(UnmanagedType.BStr)] get; }
        [DispId(1)] object Application { [return: MarshalAs(UnmanagedType.IDispatch)] get; }
        [DispId(2)] object Window { [return: MarshalAs(UnmanagedType.IDispatch)] get; }
        [DispId(3)] bool Visible { get; set; }
        [DispId(4)] object ContentControl { [return: MarshalAs(UnmanagedType.IDispatch)] get; }
        [DispId(5)] int Height { get; set; }
        [DispId(6)] int Width { get; set; }
        [DispId(7)] int DockPosition { get; set; }
        [DispId(8)] int DockPositionRestrict { get; set; }
        [DispId(9)] void Delete();
    }

    [ComVisible(true)]
    [Guid("000C033D-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface ICTPFactory
    {
        [DispId(1)]
        [return: MarshalAs(UnmanagedType.Interface)]
        _CustomTaskPane CreateCTP(
            [In, MarshalAs(UnmanagedType.BStr)] string CTPAxID,
            [In, MarshalAs(UnmanagedType.BStr)] string CTPTitle,
            [In, Optional, MarshalAs(UnmanagedType.Struct)] object CTPParentWindow);
    }

    [ComVisible(true)]
    [Guid("000C033E-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface ICustomTaskPaneConsumer
    {
        [DispId(1)]
        void CTPFactoryAvailable([In, MarshalAs(UnmanagedType.Interface)] ICTPFactory CTPFactoryInst);
    }

    /* ---------------- 玻璃参数 ---------------- */
    [ComVisible(false)]
    public class GlassParams
    {
        public string Material = "标准玻璃";
        public double r = 36, corner = 4, bezel = 10, thickness = 44, ior = 1.52, blur = 0;
        public double edgeBend = .78, dispersion = .50, tint = .04, spec = 1.15;
        // 光学 / 表面 / 光影 三组可调参数
        public double edgeAngle = 1.15;   // 边缘角度（坡面指数）
        public double refract = 1.0;      // 折射强度
        public double mag = .013;         // 放大率（中心缩放）
        public double dispDepth = 0.0;    // 色散深度
        public double glowWidth = 3.2;    // 发光宽度（高光收边）
        public double grainAngle = 0.0;   // 图案角度（度）
        public double grainScale = 1.31;  // 图案缩放
        public double shadow = .50, shadowY = 16, inner = .55, grain = .55, opacity = 1;
        public double lightDeg = -55;
        public double[] tintColor = new double[] { 1, 1, 1 };

        public GlassParams Clone()
        {
            var c = (GlassParams)MemberwiseClone();
            c.tintColor = (double[])tintColor.Clone();
            return c;
        }

        public Dictionary<string, object> ToDict()
        {
            return new Dictionary<string, object> {
                {"material", Material},
                {"r", r}, {"corner", corner}, {"bezel", bezel}, {"thickness", thickness},
                {"ior", ior}, {"blur", blur}, {"edgeBend", edgeBend}, {"dispersion", dispersion},
                {"tint", tint}, {"spec", spec}, {"shadow", shadow}, {"shadowY", shadowY},
                {"inner", inner}, {"grain", grain}, {"opacity", opacity},
                {"edgeAngle", edgeAngle}, {"refract", refract}, {"mag", mag},
                {"dispDepth", dispDepth}, {"glowWidth", glowWidth},
                {"grainAngle", grainAngle}, {"grainScale", grainScale},
                {"lightDeg", lightDeg}, {"tintColor", tintColor}
            };
        }

        public static GlassParams FromDict(Dictionary<string, object> d)
        {
            var p = new GlassParams();
            if (d == null) return p;
            Func<string, double, double> N = (k, def) => d.ContainsKey(k) ? ToD(d[k], def) : def;
            if (d.ContainsKey("material")) p.Material = Convert.ToString(d["material"]);
            p.r = N("r", p.r); p.corner = N("corner", p.corner); p.bezel = N("bezel", p.bezel);
            p.thickness = N("thickness", p.thickness); p.ior = N("ior", p.ior); p.blur = N("blur", p.blur);
            p.edgeBend = N("edgeBend", p.edgeBend); p.dispersion = N("dispersion", p.dispersion);
            p.edgeAngle = N("edgeAngle", p.edgeAngle); p.refract = N("refract", p.refract);
            p.mag = N("mag", p.mag); p.dispDepth = N("dispDepth", p.dispDepth);
            p.glowWidth = N("glowWidth", p.glowWidth);
            p.grainAngle = N("grainAngle", p.grainAngle); p.grainScale = N("grainScale", p.grainScale);
            p.tint = N("tint", p.tint); p.spec = N("spec", p.spec);
            p.shadow = N("shadow", p.shadow); p.shadowY = N("shadowY", p.shadowY);
            p.inner = N("inner", p.inner); p.grain = N("grain", p.grain); p.opacity = N("opacity", p.opacity);
            p.lightDeg = N("lightDeg", p.lightDeg);
            try
            {
                object tcObj;
                if (d.TryGetValue("tintColor", out tcObj) && tcObj != null)
                {
                    var da = tcObj as double[];
                    if (da != null && da.Length >= 3)
                        p.tintColor = new double[] { da[0], da[1], da[2] };
                    else
                    {
                        var arr = tcObj as System.Collections.IList;
                        if (arr != null && arr.Count >= 3)
                            p.tintColor = new double[] { ToD(arr[0], 1), ToD(arr[1], 1), ToD(arr[2], 1) };
                    }
                }
            }
            catch { }
            return p;
        }

        internal static double ToD(object o, double def)
        {
            if (o == null) return def;
            try { return Convert.ToDouble(o, System.Globalization.CultureInfo.InvariantCulture); }
            catch { return def; }
        }
    }

    /* ---------------- 材质预设 ---------------- */
    internal static class Materials
    {
        public static readonly Dictionary<string, GlassParams> All = Build();

        private static Dictionary<string, GlassParams> Build()
        {
            var d = new Dictionary<string, GlassParams>(StringComparer.Ordinal);

            // 1. 标准玻璃：严格对标 Apple iOS 26 Liquid Glass（中间完全透明 0 模糊 0 杂点 + 顺滑凸面弧边折光 + 360° 双峰亮边）
            var std = Add(d, "标准玻璃", 36, 4, 22, 54, 1.52, 0, .82, .22, .04, 1.25, .36, 12, .10, 0, new double[] { 1, 1, 1 });
            std.edgeAngle = 1.25; std.refract = .95; std.mag = .025; std.dispDepth = .18; std.glowWidth = 3.4;

            // 2. 磨砂玻璃：柔和雾面磨砂、细腻微颗粒、柔边低折射
            var frost = Add(d, "磨砂玻璃", 28, 4, 16, 28, 1.38, 34, .45, .08, .20, .75, .34, 10, .25, .32, new double[] { 1, 1, 1 });
            frost.edgeAngle = 1.40; frost.refract = .38; frost.mag = .008; frost.dispDepth = .15; frost.glowWidth = 3.6;

            // 3. 水晶高透：0 模糊 0 着色、厚切面强折射 + 璀璨彩虹棱镜色散 + 耀眼水晶亮边
            var crys = Add(d, "水晶高透", 40, 5, 38, 88, 1.68, 0, 1.15, .95, 0, 1.55, .44, 16, .12, 0, new double[] { 1, 1, 1 });
            crys.edgeAngle = 1.05; crys.refract = 1.35; crys.mag = .055; crys.dispDepth = .52; crys.glowWidth = 2.4;

            // 4. 烟熏深色：深炭黑曜石玻璃，透光而不糊、锐利亮边
            var smoke = Add(d, "烟熏深色", 34, 4, 22, 52, 1.50, 12, .78, .20, .46, 1.15, .52, 14, .28, .08, new double[] { .07, .09, .14 });
            smoke.edgeAngle = 1.25; smoke.refract = .85; smoke.mag = .020; smoke.dispDepth = .20; smoke.glowWidth = 3.2;

            // 5. 胶囊按钮：灵动轻盈的 iOS 26 液态胶囊控件，精致窄弧边 + 明亮双峰高光
            var pill = Add(d, "胶囊按钮", 999, 2, 16, 42, 1.50, 2, .75, .18, .08, 1.35, .32, 8, .10, 0, new double[] { 1, 1, 1 });
            pill.edgeAngle = 1.30; pill.refract = .82; pill.mag = .020; pill.dispDepth = .16; pill.glowWidth = 3.0;

            // 6. 白雾面板：半透乳白雾面卡片，放文字极清晰
            var mist = Add(d, "白雾面板", 30, 4, 14, 22, 1.32, 28, .35, 0, .52, .65, .26, 10, .15, .14, new double[] { 1, 1, 1 });
            mist.edgeAngle = 1.50; mist.refract = .25; mist.mag = 0; mist.dispDepth = .10; mist.glowWidth = 3.8;

            // 7. 冰晶：清冽冰川蓝 + 强棱镜色散 + 细腻冰霜纹理
            var ice = Add(d, "冰晶", 42, 5.5, 32, 72, 1.60, 2, 1.00, .82, .24, 1.50, .42, 14, .16, .22, new double[] { .48, .82, 1.0 });
            ice.edgeAngle = 1.10; ice.refract = 1.15; ice.mag = .040; ice.dispDepth = .48; ice.glowWidth = 2.5; ice.grainScale = 2.2;

            // 8. 液态金属：水银镀铬感——强曲率大折射畸变 + 银灰高浓金属色 + 极强镜面高光
            var metal = Add(d, "液态金属", 32, 4.5, 34, 78, 1.65, 0, 1.15, .12, .54, 1.95, .52, 16, .38, .04, new double[] { .70, .75, .82 });
            metal.edgeAngle = 1.00; metal.refract = 1.40; metal.mag = .075; metal.dispDepth = .15; metal.glowWidth = 2.1;

            // 9. 玻璃砖：建筑玻璃砖厚重宽弧边 + 淡青玻璃本色 + 竖向波纹纹理
            var brick = Add(d, "玻璃砖", 24, 3.4, 52, 104, 1.58, 14, 1.15, .35, .12, 1.05, .56, 18, .68, .52, new double[] { .86, .96, .94 });
            brick.edgeAngle = .88; brick.refract = 1.18; brick.mag = .030; brick.dispDepth = .35; brick.glowWidth = 2.6;
            brick.grainAngle = 90; brick.grainScale = 2.8;
            return d;
        }

        private static GlassParams Add(Dictionary<string, GlassParams> d, string name,
            double r, double corner, double bezel, double thickness, double ior, double blur,
            double edgeBend, double dispersion, double tint, double spec,
            double shadow, double shadowY, double inner, double grain, double[] tintColor)
        {
            var p = new GlassParams
            {
                Material = name, r = r, corner = corner, bezel = bezel, thickness = thickness,
                ior = ior, blur = blur, edgeBend = edgeBend, dispersion = dispersion,
                tint = tint, spec = spec, shadow = shadow, shadowY = shadowY,
                inner = inner, grain = grain, opacity = 1, tintColor = tintColor
            };
            d[name] = p;
            return p;
        }

        public static GlassParams Get(string name)
        {
            GlassParams p;
            if (name != null && All.TryGetValue(name, out p)) return p.Clone();
            return All["标准玻璃"].Clone();
        }
    }

    [ComVisible(true)]
    [Guid("9A1B7C42-7F3E-4C2B-9D61-3E8B2A57C104")]
    [ProgId("LiquidGlassAddin.Connect")]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public partial class Connect : IDTExtensibility2, IRibbonExtensibility, ICustomTaskPaneConsumer
    {
        private static readonly string LogPath = Path.Combine(Path.GetTempPath(), "lg_addin.log");
        private static readonly object LogLock = new object();
        private static string _workDirCache;
        private static dynamic _app;
        private static GlassParams _last = Materials.Get("标准玻璃");

        internal static void Log(string msg)
        {
            try
            {
                lock (LogLock)
                {
                    try
                    {
                        var fi = new FileInfo(LogPath);
                        if (fi.Exists && fi.Length > 2 * 1024 * 1024)
                            File.WriteAllText(LogPath, "");
                    }
                    catch { }
                    File.AppendAllText(LogPath, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "  " + msg + "\r\n", Encoding.UTF8);
                }
            }
            catch { }
        }

        private static string RootDir
        {
            get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "LiquidGlass"); }
        }

        internal static string WorkDir
        {
            get
            {
                if (_workDirCache == null || !Directory.Exists(_workDirCache))
                {
                    string d = Path.Combine(Path.GetTempPath(), "LiquidGlassWork");
                    Directory.CreateDirectory(d);
                    _workDirCache = d;
                }
                return _workDirCache;
            }
        }

        /* ---------------- 功能区 ---------------- */
        public string GetCustomUI(string RibbonID)
        {
            Log("GetCustomUI " + RibbonID);
            string custom = Path.Combine(RootDir, "ribbon.xml");
            if (File.Exists(custom))
            {
                try
                {
                    string x = File.ReadAllText(custom, Encoding.UTF8);
                    if (x.TrimStart().StartsWith("<customUI"))
                    {
                        Log("customUI override len=" + x.Length);
                        return x;
                    }
                }
                catch (Exception ex) { Log("ribbon.xml " + ex.Message); }
            }
            var sb = new StringBuilder();
            sb.Append(@"<customUI xmlns=""http://schemas.microsoft.com/office/2006/01/customui"" onLoad=""OnRibbonLoad""><ribbon><tabs>
  <tab id=""LGTab"" label=""液态玻璃"">
    <group id=""LGGroupApply"" label=""玻璃"">
      <button id=""LGApply"" label=""应用玻璃"" size=""large"" imageMso=""PictureEffectsPresetGallery""
              onAction=""OnApply"" screentip=""把选中的形状变成液态玻璃""
              supertip=""按选中形状的样子做成一块液态玻璃，它会自动透出下面那一层的内容，形状里的文字照常能编辑。""/>
      <button id=""LGUpdate"" label=""刷新背景"" size=""large"" imageMso=""Refresh""
              onAction=""OnUpdate"" screentip=""按最新背景重新算一遍玻璃""
              supertip=""挪动位置或改过后面的背景后，点这里重新抓取背景并更新玻璃画面。""/>
      <button id=""LGRemove"" label=""移除玻璃"" size=""large"" imageMso=""Delete""
              onAction=""OnRemove"" screentip=""去掉液态玻璃，还原成普通形状""
              supertip=""删掉玻璃效果，并把形状原来的颜色和边框恢复回来。""/>
    </group>
    <group id=""LGGroupMat"" label=""预设样式"">
      <menu id=""LGMat"" label=""样式预设"" size=""large"" imageMso=""ShapeStylesGallery""
            screentip=""9 种常用玻璃效果，打勾的是当前正在用的样式"">
        <toggleButton id=""LGMat_0"" label=""标准玻璃"" getPressed=""GetMatPressed"" onAction=""OnMaterial""/>
        <toggleButton id=""LGMat_1"" label=""磨砂玻璃"" getPressed=""GetMatPressed"" onAction=""OnMaterial""/>
        <toggleButton id=""LGMat_2"" label=""水晶高透"" getPressed=""GetMatPressed"" onAction=""OnMaterial""/>
        <toggleButton id=""LGMat_3"" label=""烟熏深色"" getPressed=""GetMatPressed"" onAction=""OnMaterial""/>
        <toggleButton id=""LGMat_4"" label=""胶囊按钮"" getPressed=""GetMatPressed"" onAction=""OnMaterial""/>
        <toggleButton id=""LGMat_5"" label=""白雾面板"" getPressed=""GetMatPressed"" onAction=""OnMaterial""/>
        <toggleButton id=""LGMat_6"" label=""冰晶"" getPressed=""GetMatPressed"" onAction=""OnMaterial""/>
        <toggleButton id=""LGMat_7"" label=""液态金属"" getPressed=""GetMatPressed"" onAction=""OnMaterial""/>
        <toggleButton id=""LGMat_8"" label=""玻璃砖"" getPressed=""GetMatPressed"" onAction=""OnMaterial""/>
      </menu>
    </group>
    <group id=""LGGroupTune"" label=""参数与层级"">
      <toggleButton id=""LGPaneToggle"" label=""参数面板"" size=""large"" imageMso=""PropertySheet""
                    getPressed=""GetPanePressed"" onAction=""OnTogglePane""
                    screentip=""打开或关闭右侧「设置液态玻璃」面板""
                    supertip=""在 PowerPoint 右侧打开参数面板，拖动滑块或直接输入数字就能实时调整玻璃效果。""/>
      <button id=""LGZUp"" label=""上移一层"" imageMso=""ObjectBringForward"" onAction=""OnZUp""
              screentip=""把玻璃和文字一起往上挪一层""/>
      <button id=""LGZDown"" label=""下移一层"" imageMso=""ObjectSendBackward"" onAction=""OnZDown""
              screentip=""把玻璃和文字一起往下挪一层""/>
    </group>");
#if !STATIC_ONLY
            sb.Append(@"
    <group id=""LGGroupAnim"" label=""动画与切换"">
      <button id=""LGRecAnim"" label=""录制动画"" size=""large"" imageMso=""AnimationCustom""
              onAction=""OnRecordAnim"" screentip=""把单页玻璃动画录成视频（支持读取 PPT 动画）""
              supertip=""支持直接读取你在 PowerPoint 动画选项卡里设好的飞入、淡入、路径、旋转等动画，也支持快速直线/曲线设置，逐帧算好折射并合成视频。""/>
      <button id=""LGUpdAnim"" label=""更新视频"" size=""large"" imageMso=""Refresh""
              onAction=""OnUpdateAnim"" screentip=""按最新动画窗格重渲本页动画视频""
              supertip=""在动画窗格调整了顺序、删改了动画或改了玻璃参数后，点这里直接重新渲染并自动删掉无用的旧视频。""/>
      <button id=""LGRecTrans"" label=""页面切换"" size=""large"" imageMso=""AnimationTransitionGallery""
              onAction=""OnRecordTransition"" screentip=""处理跨页「平滑」或其他页面切换时的液态玻璃效果""
              supertip=""解决平滑切换时玻璃重影与穿帮问题，并支持底图同步做平滑、推进、擦除等任意原生切换；可选放本页开场或自动过渡页，删掉即自动还原。""/>
      <button id=""LGDelAnim"" label=""删除视频"" imageMso=""Delete""
              onAction=""OnDeleteAnim"" screentip=""删除本页全部动画视频并恢复原玻璃""
              supertip=""一键删掉本页所有已录制的动画视频与接棒图，同时恢复原液态玻璃显示，方便你继续调整玻璃位置或动画。""/>
      <button id=""LGAnimHelp"" label=""说明"" imageMso=""Help"" onAction=""OnAnimHelp""/>
    </group>");
#endif
            sb.Append(@"
    <group id=""LGGroupHelp"" label=""帮助"">
      <button id=""LGHelp"" label=""使用说明"" imageMso=""Help"" onAction=""OnHelp""/>
      <button id=""LGFolder"" label=""打开目录"" imageMso=""Folder"" onAction=""OnOpenFolder""/>
    </group>
  </tab>
</tabs></ribbon></customUI>");
            Log("customUI default len=" + sb.Length);
            return sb.ToString();
        }

        /* ---------------- 生命周期 ---------------- */
        public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
        {
            _app = Application;
            try { if (AddInInst != null) ((dynamic)AddInInst).Object = this; } catch { }
            Log("OnConnection " + ConnectMode);
            try { StartWatch(); } catch (Exception ex) { Log("watch start " + ex.Message); }
        }

        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
        {
            Log("OnDisconnection " + RemoveMode);
            StopWatch();
            ClosePane();
            try { NativeGlassEngine.InvalidateSlideBgCache(null); } catch { }
            try { Browser.Shutdown(); } catch { }
            _app = null;
        }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom)
        {
            Log("OnStartupComplete");
            try { StartWatch(); } catch (Exception ex) { Log("watch start " + ex.Message); }
        }
        public void OnBeginShutdown(ref Array custom)
        {
            Log("OnBeginShutdown");
            StopWatch();
            ClosePane();
            try { Browser.Shutdown(); } catch { }
        }

        /* ---------------- 跟随：形状/玻璃 双向同步 ---------------- */
        internal static volatile bool Busy;
        private static System.Windows.Forms.Timer _watch;
        private static bool _tickBusy;
        private static readonly Dictionary<string, DateTime> _dirty = new Dictionary<string, DateTime>();
        private static readonly Dictionary<string, int> _dirtyShape = new Dictionary<string, int>();
        private static readonly List<int> _repairRebuild = new List<int>();   // 复制粘贴后需要"重新应用一遍"的玻璃
        private static readonly HashSet<int> _dupDone = new HashSet<int>();   // 已经补过形状的玻璃（防止每拍都补一个，形状越补越多）
        private static int _ghostTick;
        private static int _sigTick;
        private static int _copyTick;
        private static System.Windows.Forms.Timer _fast;                 // 拖动时的"跟手"定时器
        private static DateTime _fastQuiet = DateTime.MinValue;           // 最近一次"还有偏差"的时刻
        private static DateTime _fastStart = DateTime.MinValue;           // 快档启动时刻（兜底：最多跑 8 秒）
        private static bool _dragLeadIsGlass;                              // 这次拖的是玻璃本身还是上面的形状
        private static int _fastMoves, _fastErrLog;
        private static bool _testHold;                                     // 测试用：假装鼠标一直按着
        private static System.Windows.Forms.Timer _mouseWatch;            // 20ms 只看鼠标键状态，按下就开快档
        private static bool _wasDown;
        private static bool _downArmed;                                    // 按下了、但还没判定成"拖动"
        private static Point _downPt;                                      // 按下时的屏幕坐标
        private static readonly List<FastPair> _fastPairs = new List<FastPair>();

        private class FastPair
        {
            public dynamic Pic, Target;
            public double L, T, R, B;      // 图片比卡片多出来的四边留白（点）
            public string CardPng;         // 卡片区域（去掉留白）的 PNG，拖动时当形状的临时填充
            public bool Previewing;        // 这次拖动是否已经把形状换成了图片填充
        }

        [DllImport("user32.dll")] private static extern short GetAsyncKeyState(int vKey);
        [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);

        private static bool LeftDown() { return (GetAsyncKeyState(0x01) & 0x8000) != 0; }

        private static bool IsCursorOnOurPane(Point screenPt)
        {
            try
            {
                if (_paneForm != null && !_paneForm.IsDisposed && _paneForm.Visible)
                {
                    var r = _paneForm.RectangleToScreen(_paneForm.ClientRectangle);
                    if (r.Contains(screenPt)) return true;
                }
                if (_ctpControl != null && !_ctpControl.IsDisposed && _ctpControl.Visible)
                {
                    var r = _ctpControl.RectangleToScreen(_ctpControl.ClientRectangle);
                    if (r.Contains(screenPt)) return true;
                }
            }
            catch { }
            return false;
        }

        private static bool IsPptForeground()
        {
            try
            {
                IntPtr fg = GetForegroundWindow();
                if (fg == IntPtr.Zero) return false;
                uint pid;
                GetWindowThreadProcessId(fg, out pid);
                return pid == (uint)Process.GetCurrentProcess().Id;
            }
            catch { return true; }
        }

        private static void StartWatch()
        {
            if (_watch != null) return;
            _watch = new System.Windows.Forms.Timer();
            _watch.Interval = 180;
            _watch.Tick += OnWatchTick;
            _watch.Start();

            // 拖动时另开一个快的：180ms 的跟手在拖动时就是"形状先走、玻璃一跳一跳追"，
            // 用户根本看不出玻璃被拖到哪了。这个只做位置同步，不读 Tag、不触发渲染。
            _fast = new System.Windows.Forms.Timer();
            _fast.Interval = 25;
            _fast.Tick += OnFastTick;

            // 180ms 的 tick 要等"发现"形状动了才开快档，拖动开头会甩出 30pt 的偏差。
            // 这个只读鼠标按键状态（不碰 COM），一按下就先把配对建好，拖起来就是贴着的。
            _mouseWatch = new System.Windows.Forms.Timer();
            _mouseWatch.Interval = 20;
            _mouseWatch.Tick += OnMouseWatch;
            _mouseWatch.Start();
            Log("watch started");
        }

        private static void StopWatch()
        {
            try { if (_watch != null) { _watch.Stop(); _watch.Dispose(); } } catch { }
            try { if (_fast != null) { _fast.Stop(); _fast.Dispose(); } } catch { }
            try { if (_mouseWatch != null) { _mouseWatch.Stop(); _mouseWatch.Dispose(); } } catch { }
            _watch = null; _fast = null; _mouseWatch = null;
            _fastPairs.Clear();
        }

        private static bool IsCursorInSlideCanvas(Point screenPt)
        {
            if (!IsPptForeground() || IsCursorOnOurPane(screenPt)) return false;
            try
            {
                IntPtr h = PaneForm.PptHwnd();
                if (h == IntPtr.Zero) return false;
                RECT wr;
                if (!GetWindowRect(h, out wr)) return false;
                if (screenPt.X < wr.L + 4 || screenPt.X > wr.R - 4) return false;
                int topBar = Math.Max(RibbonHeight(), 110);
                int botBar = Math.Max(StatusBarHeight(), 26);
                if (screenPt.Y < wr.T + topBar || screenPt.Y > wr.B - botBar) return false;
                // 若右侧停靠了原生任务窗格，排除最右侧窗格宽度
                if (_ctp != null)
                {
                    try { if (_ctp.Visible && screenPt.X > wr.R - _ctp.Width - 8) return false; } catch { }
                }
                return true;
            }
            catch { return false; }
        }

        private static void OnMouseWatch(object sender, EventArgs e)
        {
            if (Busy) return;
            bool down = LeftDown();
            if (down && !_wasDown)
            {
                _wasDown = true;
                Point pt = Cursor.Position;
                _downPt = pt;
                _downArmed = false;

                // 必须在左键按下瞬间（早于 PowerPoint 进入拖动模态循环快照幽灵图之前！）切好图片填充预览，
                // 拖动时才能真实看到液态玻璃移动到新位置；同时严格限定在幻灯片画布内，点功能区/面板绝不误触发。
                if (!_tickBusy && IsCursorInSlideCanvas(pt))
                {
                    try
                    {
                        dynamic slide = CurrentSlide();
                        if (slide != null)
                        {
                            if (_fastPairs.Count > 0) { EndDragPreview(); _fastPairs.Clear(); }
                            BuildFastPairs(slide);
                            if (_fastPairs.Count > 0)
                            {
                                BeginDragPreview();
                                if (_fast != null && !_fast.Enabled)
                                {
                                    _fastQuiet = DateTime.UtcNow; _fastStart = DateTime.UtcNow;
                                    _fast.Start();
                                    _fastMoves = 0; _fastErrLog = 0;
                                    Log("fast follow start pairs=" + _fastPairs.Count);
                                }
                            }
                            else
                            {
                                // 可能是第一次点击选中尚未处于选区的目标形状 → 武装起来，移动超过 4px 再补一次配对
                                _downArmed = true;
                            }
                        }
                    }
                    catch { }
                }
                return;
            }
            if (!down && _wasDown)
            {
                _wasDown = false;
                _downArmed = false;
                if (_fastPairs.Count > 0)
                {
                    EndDragPreview();
                    _fastPairs.Clear();
                }
                if (_fast != null && _fast.Enabled) { try { _fast.Stop(); } catch { } }
                return;
            }
            if (!down) return;

            if (!_downArmed || _tickBusy) return;
            Point p = Cursor.Position;
            if (Math.Abs(p.X - _downPt.X) < 4 && Math.Abs(p.Y - _downPt.Y) < 4) return;
            _downArmed = false;
            try
            {
                dynamic slide = CurrentSlide();
                if (slide == null) return;
                if (_fastPairs.Count > 0) { EndDragPreview(); _fastPairs.Clear(); }
                BuildFastPairs(slide);
                BeginDragPreview();
                if (_fastPairs.Count > 0 && _fast != null && !_fast.Enabled)
                {
                    _fastQuiet = DateTime.UtcNow; _fastStart = DateTime.UtcNow;
                    _fast.Start();
                    _fastMoves = 0; _fastErrLog = 0;
                    Log("fast follow start pairs=" + _fastPairs.Count);
                }
            }
            catch { }
        }

        /// <summary>拖动时的快速跟手：只把玻璃的位置钉在它形状上，别的一概不做。</summary>
        private static void OnFastTick(object sender, EventArgs e)
        {
            if (_fastPairs.Count == 0) { try { _fast.Stop(); } catch { } return; }
            if (!LeftDown() && !_testHold)
            {
                EndDragPreview();
                _fastPairs.Clear();
                try { _fast.Stop(); } catch { }
                return;
            }
            // 兜底：超过 8 秒强制收尾，先 EndDragPreview 恢复可见再清空
            if ((DateTime.UtcNow - _fastStart).TotalSeconds > 8)
            {
                EndDragPreview();
                _fastPairs.Clear();
                try { _fast.Stop(); } catch { }
                return;
            }
            bool moved = false;
            bool anyNonPreview = false;
            string err = null;
            foreach (var p in _fastPairs)
            {
                // 已启用图片填充预览的形状，PowerPoint 模态拖动中会自带跟随且阻塞 COM 写入，无需 40Hz 空轮询
                if (p.Previewing) continue;
                anyNonPreview = true;
                try
                {
                    double l = (double)p.Target.Left, t = (double)p.Target.Top;
                    double w = (double)p.Target.Width, h = (double)p.Target.Height;
                    double nl = l - p.L, nt = t - p.T, nw = w + p.L + p.R, nh = h + p.T + p.B;
                    if (Math.Abs((double)p.Pic.Left - nl) < 0.25 && Math.Abs((double)p.Pic.Top - nt) < 0.25 &&
                        Math.Abs((double)p.Pic.Width - nw) < 0.25 && Math.Abs((double)p.Pic.Height - nh) < 0.25) continue;
                    p.Pic.LockAspectRatio = 0;
                    p.Pic.Left = (float)nl; p.Pic.Top = (float)nt;
                    p.Pic.Width = (float)nw; p.Pic.Height = (float)nh;
                    moved = true;
                }
                catch (Exception ex) { err = ex.Message; }
            }
            if (moved) { _fastQuiet = DateTime.UtcNow; _fastMoves++; }
            if (err != null && _fastErrLog++ < 3) Log("fast tick err: " + err);
            else if (anyNonPreview && (DateTime.UtcNow - _fastQuiet).TotalMilliseconds > 600)
            {
                // 仅停掉高频轮询，绝不清空 _fastPairs，留给松手时由 EndDragPreview 完整收尾
                try { _fast.Stop(); } catch { }
                if (_fastMoves == 0) Log("fast follow: 0 moves（等待松手收尾）");
            }
        }

        /// <summary>鼠标按下时记下"正在被拖的形状 → 它的玻璃"，只跟这几对。</summary>
        private static void BuildFastPairs(dynamic slide)
        {
            _fastPairs.Clear();
            try
            {
                dynamic sel = _app.ActiveWindow.Selection;
                int type = (int)sel.Type;
                if (type != 2) return;
                var ids = new HashSet<int>();
                dynamic rng = sel.ShapeRange;
                bool anyGlass = false;
                for (int i = 1; i <= (int)rng.Count; i++)
                {
                    try
                    {
                        dynamic s0 = rng[i];
                        if (IsGlass(s0)) anyGlass = true;
                        ids.Add((int)s0.Id);
                    }
                    catch { }
                }
                if (ids.Count == 0) return;
                _dragLeadIsGlass = anyGlass;
                foreach (dynamic g in GlassShapes(slide, false))
                {
                    var info = ReadInfo(g);
                    if (info == null || info.TargetId == 0) continue;
                    if (!ids.Contains(info.TargetId)) continue;      // 拖的是玻璃本身就不用跟，PowerPoint 自己会动
                    dynamic t = FindShapeById(slide, info.TargetId);
                    if (t == null) continue;
                    _fastPairs.Add(new FastPair
                    {
                        Pic = g, Target = t,
                        L = info.PadL, T = info.PadT, R = info.PadR, B = info.PadB,
                        CardPng = anyGlass ? null : MakeCardPreview(info, g)
                    });
                }
            }
            catch { }
        }

        /// <summary>
        /// 把玻璃 PNG 裁成"卡片本身"（去掉投影留白），存成一张临时图。
        /// 拖动时用它当形状的图片填充 —— 见 BeginDragPreview 的说明。
        /// </summary>
        private static string MakeCardPreview(GlassInfo info, dynamic pic)
        {
            string tempExport = null;
            try
            {
                string src = info == null ? null : info.Png;
                if (string.IsNullOrEmpty(src) || !File.Exists(src))
                {
                    if (pic == null) return null;
                    tempExport = Path.Combine(WorkDir, "exp_" + Guid.NewGuid().ToString("N") + ".png");
                    pic.Export(tempExport, 2, 0, 0, 0);          // 2 = ppShapeFormatPNG
                    src = tempExport;
                }
                if (info == null || !File.Exists(src)) return null;
                using (var bmp = new Bitmap(src))
                {
                    double wPt = info.Width + info.PadL + info.PadR;
                    double hPt = info.Height + info.PadT + info.PadB;
                    if (wPt < 1 || hPt < 1) return null;
                    double kx = bmp.Width / wPt, ky = bmp.Height / hPt;
                    int x0 = (int)Math.Round(info.PadL * kx);
                    int y0 = (int)Math.Round(info.PadT * ky);
                    int w = (int)Math.Round(info.Width * kx);
                    int h = (int)Math.Round(info.Height * ky);
                    if (x0 < 0) { w += x0; x0 = 0; }
                    if (y0 < 0) { h += y0; y0 = 0; }
                    if (w < 4 || h < 4) return null;
                    if (x0 + w > bmp.Width) w = bmp.Width - x0;
                    if (y0 + h > bmp.Height) h = bmp.Height - y0;
                    string dst = Path.Combine(WorkDir, "drag_" + Guid.NewGuid().ToString("N") + ".png");
                    using (var crop = bmp.Clone(new Rectangle(x0, y0, w, h), PixelFormat.Format32bppArgb))
                        crop.Save(dst, ImageFormat.Png);
                    return dst;
                }
            }
            catch (Exception ex) { Log("card preview " + ex.Message); return null; }
            finally
            {
                if (tempExport != null) { try { File.Delete(tempExport); } catch { } }
            }
        }

        /// <summary>
        /// 拖动开始时：把形状换成"玻璃图片填充"，同时把真正的玻璃图片藏起来。
        ///
        /// 为什么非得这么绕：PowerPoint 拖动形状时走的是自己的模态循环，
        /// 这期间读 Shape.Left 拿到的是**拖动前**的值、改别的形状也不生效
        /// （实测日志里每拍都是 0 moves）。所以轮询根本追不上。
        /// 换成填充之后，玻璃就长在形状身上了 —— 拖形状 = 拖玻璃，天然跟手。
        /// 松手后再把填充还原、把玻璃图片摆到新位置并重渲染。
        /// </summary>
        private static void BeginDragPreview()
        {
            foreach (var p in _fastPairs)
            {
                if (p.CardPng == null || p.Previewing) continue;
                try
                {
                    p.Target.Fill.Visible = -1;
                    p.Target.Fill.UserPicture(p.CardPng);
                    p.Target.Fill.Transparency = 0;
                    p.Target.Line.Visible = 0;
                    p.Pic.Visible = 0;
                    // 打个标记：这张玻璃是"被拖动预览临时藏起来"的。
                    // 万一松手没被捕获，watch 靠它把玻璃自己恢复出来，
                    // 也能让"选中了却说没选中"不再发生（认玻璃时不看这个标记的可见性）。
                    try { p.Pic.Tags.Add("LG_Preview", "1"); } catch { }
                    p.Previewing = true;
                }
                catch (Exception ex) { Log("drag preview " + ex.Message); }
            }
        }

        /// <summary>把"因为拖动预览而藏起来"的玻璃全部恢复可见。每拍对账用，防止某次松手没收到就永久藏着。</summary>
        private static void UnhideStuckPreview(dynamic slide)
        {
            if (slide == null) return;
            try
            {
                dynamic shapes = slide.Shapes;
                int n = (int)shapes.Count;
                for (int i = 1; i <= n; i++)
                {
                    dynamic s = shapes[i];
                    if (!IsGlass(s)) continue;

                    string mark = "";
                    try { mark = Convert.ToString(s.Tags["LG_Preview"]); } catch { }
                    string animVid = "";
                    try { animVid = Convert.ToString(s.Tags["LG_AnimVideoId"]); } catch { }
                    bool hidden = false;
                    try { hidden = (int)s.Visible == 0; } catch { }
                    if (!hidden)
                    {
                        if (mark == "1") { try { s.Tags.Delete("LG_Preview"); } catch { } }
                        continue;
                    }
                    // 带有有效录制视频关联（含多段同组 LG_AnimGroupId）的隐藏原玻璃绝不被误判为"预览卡死"
                    if (!string.IsNullOrEmpty(animVid))
                    {
                        int vid;
                        if (int.TryParse(animVid, out vid) && FindShapeById(slide, vid) != null)
                            continue;
                    }
                    string animGrp = "";
                    try { animGrp = Convert.ToString(s.Tags["LG_AnimGroupId"]); } catch { }
                    if (!string.IsNullOrEmpty(animGrp) && HasLiveAnimGroup(slide, animGrp))
                        continue;

                    bool stuck = mark == "1";
                    dynamic target = null;
                    if (!stuck)
                    {
                        // 老版本留下的卡死状态：玻璃藏着，但它对应的形状还是"不透明填充"
                        // （拖动预览临时贴上去的那张卡片图）。真正录成视频的玻璃，
                        // 形状是"透明但点得到"，所以这个判据不会误伤录好的动画。
                        var inf = ReadInfo(s);
                        if (inf != null && inf.TargetId != 0)
                        {
                            target = FindShapeById(slide, inf.TargetId);
                            if (target != null)
                            {
                                try
                                {
                                    if ((int)target.Fill.Visible != 0 && (double)target.Fill.Transparency < 0.9)
                                        stuck = true;
                                }
                                catch { }
                            }
                        }
                    }
                    if (!stuck) continue;

                    try { s.Visible = -1; } catch { }
                    try { s.Tags.Delete("LG_Preview"); } catch { }
                    if (target == null)
                    {
                        var inf2 = ReadInfo(s);
                        if (inf2 != null && inf2.TargetId != 0) target = FindShapeById(slide, inf2.TargetId);
                    }
                    if (target != null) { try { ApplyTargetLook(target); } catch { } }
                    Log("恢复被预览藏住的玻璃 " + (int)s.Id);
                }
            }
            catch { }
        }

        private static void EndDragPreview()
        {
            dynamic slide = null;
            try { slide = CurrentSlide(); } catch { }

            foreach (var p in _fastPairs)
            {
                bool wasPreview = p.Previewing;
                p.Previewing = false;
                if (wasPreview) { try { ApplyTargetLook(p.Target); } catch { } }   // 还原成"透明但点得到"

                try
                {
                    // 先按形状的新位置摆好图片，**确认摆上了**再写 Tag
                    double l = (double)p.Target.Left, t = (double)p.Target.Top;
                    double w = (double)p.Target.Width, h = (double)p.Target.Height;
                    try { p.Pic.LockAspectRatio = 0; } catch { }
                    p.Pic.Left = (float)(l - p.L); p.Pic.Top = (float)(t - p.T);
                    p.Pic.Width = (float)(w + p.L + p.R); p.Pic.Height = (float)(h + p.T + p.B);

                    double nl = (double)p.Pic.Left, nt = (double)p.Pic.Top;
                    if (Math.Abs(nl - (l - p.L)) < 1.5 && Math.Abs(nt - (t - p.T)) < 1.5)
                    {
                        var inf = ReadInfo(p.Pic);
                        double nr = inf != null ? inf.RadiusPt : -1;
                        int nsc = inf != null ? inf.ShapeCode : 0;
                        bool hasGeom = TryGeometry(p.Target, w, h, out nr, out nsc);
                        bool changed = inf == null
                            || Moved(l, t, w, h, inf.Left, inf.Top, inf.Width, inf.Height)
                            || (hasGeom && (Math.Abs(nr - inf.RadiusPt) > 0.5 || nsc != inf.ShapeCode));
                        if (changed)
                        {
                            if (inf != null)
                            {
                                inf.Left = l; inf.Top = t; inf.Width = w; inf.Height = h;
                                if (hasGeom) { inf.RadiusPt = nr; inf.ShapeCode = nsc; }
                                WriteInfo(p.Pic, inf);
                            }
                            if (slide != null) MarkDirty(slide, p.Pic);
                        }
                    }
                    else Log("end drag: 图片没能挪到位，留给下一拍跟随");
                }
                catch { }

                // 不管 Previewing 有没有丢，只要带预览标记就恢复可见 —— 藏着的玻璃等于"不存在"
                try
                {
                    string mark = "";
                    try { mark = Convert.ToString(p.Pic.Tags["LG_Preview"]); } catch { }
                    if (wasPreview || mark == "1")
                    {
                        p.Pic.Visible = -1;
                        try { p.Pic.Tags.Delete("LG_Preview"); } catch { }
                    }
                }
                catch { }
                try { if (p.CardPng != null) File.Delete(p.CardPng); } catch { }
                p.CardPng = null;
            }
        }

        private static int _selTick;

        private static bool _lastPaneVis;

        private static void OnWatchTick(object sender, EventArgs e)
        {
            if (_tickBusy || Busy) return;

            // 功能区回调里改的勾选状态，等回调结束（这一拍）再刷一次
            if (_rbNeedInvalidate) { _rbNeedInvalidate = false; RefreshRibbon(); }

            // 选中对象或任务窗格开关状态变了 → 刷新功能区状态（每 ~5 拍查一次，别每拍都碰 COM）
            if (++_selTick >= 5)
            {
                _selTick = 0;
                try
                {
                    bool pvis = IsPaneCurrentlyVisible();
                    bool needRb = (pvis != _lastPaneVis);
                    _lastPaneVis = pvis;
                    dynamic g = FirstSelectedGlass();
                    int id = g == null ? 0 : (int)g.Id;
                    if (id != _rbId) { _rbId = id; needRb = true; }
                    if (needRb) RefreshRibbon();
                }
                catch { }
            }

            // 功能区改参数是异步渲染的：这里负责把渲染好的图贴回幻灯片
            // （以前是参数面板的定时器在做，面板取消后必须由 watch 接管，否则改完数值画面不动）
            try
            {
                string lm = PumpLive();
                if (lm != null) { Log(lm); }
            }
            catch (Exception ex) { Log("pump live " + ex.Message); }

            dynamic app = _app;
            if (app == null) return;
            _tickBusy = true;
            try
            {
                dynamic slide = null;
                try { slide = app.ActiveWindow.View.Slide; } catch { }
                if (slide == null) return;

                bool mouseDown = LeftDown();

                // 松手时收尾所有挂起的拖动预览（不在 OnWatchTick 中绕过 4px 阈值启动预览）
                try
                {
                    if (!mouseDown && !_testHold)
                    {
                        if (_fastPairs.Count > 0) { EndDragPreview(); _fastPairs.Clear(); }
                        if (_fast != null && _fast.Enabled) _fast.Stop();
                    }
                }
                catch { }

                if (!mouseDown && !_testHold) UnhideStuckPreview(slide);

                dynamic shapes = slide.Shapes;
                int n = (int)shapes.Count;

                var isGlassAt = new bool[n + 1];
                var isAnyGlassAt = new bool[n + 1];
                var idAt = new int[n + 1];
                var glassInfoAt = new GlassInfo[n + 1];
                var shapeById = new Dictionary<int, dynamic>(n);

                var hiddenAnimGlasses = new List<Tuple<dynamic, int, string>>();
                var aliveAnimGroups = new HashSet<string>(StringComparer.Ordinal);
                var animHoldsByGroup = new Dictionary<string, List<dynamic>>(StringComparer.Ordinal);
                for (int i = 1; i <= n; i++)                 // ① 单次扫描建索引，避免后续 O(G*N) 次 COM 查找
                {
                    dynamic sh0 = shapes[i];
                    try
                    {
                        int sid = (int)sh0.Id;
                        idAt[i] = sid;
                        if (sid != 0) shapeById[sid] = sh0;
                    }
                    catch { }
                    if (!IsGlass(sh0))
                    {
                        if (IsAnimArtifact(sh0))
                        {
                            // 动画视频与透明接棒层都不算"被折进去的底图图层"，防止触发其它静态玻璃重截串底！
                            isAnyGlassAt[i] = true;
                            try
                            {
                                string vg = Convert.ToString(sh0.Tags["LG_AnimGroupId"]);
                                if (!string.IsNullOrEmpty(vg))
                                {
                                    if (IsAnimVideo(sh0)) aliveAnimGroups.Add(vg);
                                    else
                                    {
                                        List<dynamic> hl;
                                        if (!animHoldsByGroup.TryGetValue(vg, out hl))
                                        {
                                            hl = new List<dynamic>();
                                            animHoldsByGroup[vg] = hl;
                                        }
                                        hl.Add(sh0);
                                    }
                                }
                            }
                            catch { }
                        }
                        continue;
                    }
                    isAnyGlassAt[i] = true;
                    bool hidden = false;
                    try { hidden = (int)sh0.Visible == 0; } catch { }
                    if (hidden)
                    {
                        // 记录带有 LG_AnimVideoId 的隐藏原玻璃，扫描完毕后检查对应视频（或整组多段视频）是否已被用户删掉
                        try
                        {
                            string vidStr = Convert.ToString(sh0.Tags["LG_AnimVideoId"]);
                            string grpStr = "";
                            try { grpStr = Convert.ToString(sh0.Tags["LG_AnimGroupId"]); } catch { }
                            int vid;
                            if (!string.IsNullOrEmpty(vidStr) && int.TryParse(vidStr, out vid) && vid > 0)
                                hiddenAnimGlasses.Add(Tuple.Create<dynamic, int, string>(sh0, vid, grpStr ?? ""));
                        }
                        catch { }
                        continue;
                    }
                    isGlassAt[i] = true;
                    var inf = ReadInfo(sh0);
                    if (inf != null) glassInfoAt[i] = inf;
                }

                // 若用户删除了已录制的动画视频（多段视频时删完同组全部视频）→ 连带清理同组透明接棒图，并自动把隐藏原玻璃恢复可见！
                if (!mouseDown && (hiddenAnimGlasses.Count > 0 || animHoldsByGroup.Count > 0))
                {
                    // 先清理已经没有任何存活视频的孤儿 anim_hold 透明接棒图
                    foreach (var kv in animHoldsByGroup)
                    {
                        if (aliveAnimGroups.Contains(kv.Key)) continue;
                        foreach (var hsh in kv.Value)
                        {
                            try
                            {
                                string hpng = "";
                                try { hpng = Convert.ToString(hsh.Tags["LG_HoldPng"]); } catch { }
                                hsh.Delete();
                                CleanupOldWorkFile(hpng);
                            }
                            catch { }
                        }
                    }

                    foreach (var item in hiddenAnimGlasses)
                    {
                        bool gone = !string.IsNullOrEmpty(item.Item3)
                            ? !aliveAnimGroups.Contains(item.Item3)
                            : !shapeById.ContainsKey(item.Item2);
                        if (gone)
                        {
                            try
                            {
                                item.Item1.Visible = -1;
                                try { item.Item1.Tags.Delete("LG_AnimVideoId"); } catch { }
                                try { item.Item1.Tags.Delete("LG_AnimGroupId"); } catch { }
                                Log("anim video " + item.Item2 + " deleted -> restored original glass " + (int)item.Item1.Id);
                            }
                            catch { }
                        }
                    }
                }

                // ② 复制/粘贴配对修复（传入 isAnyGlassAt，连隐藏玻璃与动画/过渡产物一并排除出候选目标）
                RepairPairings(slide, shapes, n, isAnyGlassAt, idAt, glassInfoAt);

                int curSlideId = 0;
                try { curSlideId = (int)slide.SlideID; } catch { }

                // 先收集当前页已被其它玻璃合法认领的目标，防止 FindShapeByRect 抢走别家形状
                var claimedTargets = new HashSet<int>();
                for (int i = 1; i <= n; i++)
                {
                    var inf0 = glassInfoAt[i];
                    if (inf0 == null || inf0.TargetId == 0 || inf0.TargetId == idAt[i]) continue;
                    dynamic t0;
                    if (!shapeById.TryGetValue(inf0.TargetId, out t0)) continue;
                    try
                    {
                        double gL0 = (double)shapes[i].Left, gT0 = (double)shapes[i].Top;
                        double gW0 = (double)shapes[i].Width, gH0 = (double)shapes[i].Height;
                        double cL0 = gL0 + inf0.PadL, cT0 = gT0 + inf0.PadT;
                        double cW0 = Math.Max(4.0, gW0 - inf0.PadL - inf0.PadR);
                        double cH0 = Math.Max(4.0, gH0 - inf0.PadT - inf0.PadB);
                        if (IsValidGlassTarget(t0, idAt[i], curSlideId, inf0, cL0, cT0, cW0, cH0))
                            claimedTargets.Add(inf0.TargetId);
                    }
                    catch { }
                }

                for (int i = 1; i <= n; i++)                 // ③ 跟随：形状动玻璃动，玻璃动形状动
                {
                    dynamic sh = shapes[i];
                    var info = glassInfoAt[i];
                    if (info == null || info.TargetId == 0) continue;
                    int oldSlideId = info.SlideId;

                    double gL, gT, gW, gH;
                    try { gL = (double)sh.Left; gT = (double)sh.Top; gW = (double)sh.Width; gH = (double)sh.Height; }
                    catch { continue; }
                    double pl = info.PadL, pt = info.PadT, pr = info.PadR, pb = info.PadB;
                    double cL = gL + pl, cT = gT + pt;
                    double cW = Math.Max(4.0, gW - pl - pr), cH = Math.Max(4.0, gH - pt - pb);

                    dynamic target;
                    if (!shapeById.TryGetValue(info.TargetId, out target))
                        target = FindShapeById(slide, info.TargetId);

                    // 严格校验目标合法性（禁止认自己、禁止认其它玻璃/动画产物、跨页防撞号绑到背景）
                    if (!IsValidGlassTarget(target, idAt[i], curSlideId, info, cL, cT, cW, cH))
                        target = null;

                    if (target == null)
                    {
                        dynamic alt = FindShapeByRect(slide, cL, cT, cW, cH, claimedTargets);
                        if (alt != null && IsValidGlassTarget(alt, idAt[i], curSlideId, null, cL, cT, cW, cH))
                        {
                            info.TargetId = (int)alt.Id;
                            info.SlideId = curSlideId;
                            double nrAlt; int nscAlt;
                            if (TryGeometry(alt, cW, cH, out nrAlt, out nscAlt)) { info.RadiusPt = nrAlt; info.ShapeCode = nscAlt; }
                            try { if (curSlideId != 0) alt.Tags.Add("LG_OwnerKey", curSlideId + ":" + info.TargetId); } catch { }
                            WriteInfo(sh, info);
                            claimedTargets.Add(info.TargetId);
                            if (oldSlideId != 0 && curSlideId != 0 && oldSlideId != curSlideId && !_repairRebuild.Contains(idAt[i]))
                                _repairRebuild.Add(idAt[i]);
                            Log("re-adopt glass " + idAt[i] + " -> " + info.TargetId);
                            target = alt;
                        }
                        else if (oldSlideId != 0 && curSlideId != 0 && oldSlideId != curSlideId &&
                                 !_dupDone.Contains(idAt[i]))
                        {
                            // 跨页只复制了玻璃图片：在新页自动补出透明目标形状并立即排队重截新背景
                            dynamic synth = SynthesizeTargetForCrossSlideGlass(slide, sh, info, curSlideId, cL, cT, cW, cH);
                            if (synth != null)
                            {
                                _dupDone.Add(idAt[i]);
                                claimedTargets.Add(info.TargetId);
                                if (!_repairRebuild.Contains(idAt[i])) _repairRebuild.Add(idAt[i]);
                                target = synth;
                            }
                            else
                            {
                                info.TargetId = 0; info.SlideId = curSlideId; info.BgN = -1; info.BgSig = 0;
                                WriteInfo(sh, info);
                                Log("orphan glass " + idAt[i] + " -> 静态图");
                                continue;
                            }
                        }
                        else
                        {
                            info.TargetId = 0; info.SlideId = curSlideId; info.BgN = -1; info.BgSig = 0;
                            WriteInfo(sh, info);
                            Log("orphan glass " + idAt[i] + " -> 静态图");
                            continue;
                        }
                    }
                    else if (curSlideId != 0 && info.SlideId != curSlideId)
                    {
                        info.SlideId = curSlideId;
                        try { target.Tags.Add("LG_OwnerKey", curSlideId + ":" + info.TargetId); } catch { }
                        WriteInfo(sh, info);
                        if (oldSlideId != 0)
                        {
                            bool tMoved = false;
                            try
                            {
                                tMoved = Moved((double)target.Left, (double)target.Top, (double)target.Width, (double)target.Height,
                                               info.Left, info.Top, info.Width, info.Height);
                            }
                            catch { }
                            if (!tMoved && !_repairRebuild.Contains(idAt[i]))
                                _repairRebuild.Add(idAt[i]);
                        }
                    }

                    double tL, tT, tW, tH;
                    try
                    {
                        tL = (double)target.Left; tT = (double)target.Top;
                        tW = (double)target.Width; tH = (double)target.Height;
                    }
                    catch { continue; }

                    bool targetMoved = Moved(tL, tT, tW, tH, info.Left, info.Top, info.Width, info.Height);
                    bool glassMoved = Moved(cL, cT, cW, cH, info.Left, info.Top, info.Width, info.Height);

                    if (targetMoved)
                    {
                        try
                        {
                            try { sh.LockAspectRatio = 0; } catch { }
                            sh.Left = (float)(tL - pl); sh.Top = (float)(tT - pt);
                            sh.Width = (float)(tW + pl + pr); sh.Height = (float)(tH + pt + pb);
                        }
                        catch { continue; }
                        info.Left = tL; info.Top = tT; info.Width = tW; info.Height = tH;
                        double nr; int nsc;
                        if (TryGeometry(target, tW, tH, out nr, out nsc))
                        {
                            info.RadiusPt = nr; info.ShapeCode = nsc;
                        }
                        WriteInfo(sh, info);
                        MarkDirty(slide, sh);
                    }
                    else if (glassMoved && !(mouseDown && !_dragLeadIsGlass))
                    {
                        try
                        {
                            target.Left = (float)cL; target.Top = (float)cT;
                            target.Width = (float)cW; target.Height = (float)cH;
                        }
                        catch { continue; }
                        info.Left = cL; info.Top = cT; info.Width = cW; info.Height = cH;
                        double nr; int nsc;
                        if (TryGeometry(target, cW, cH, out nr, out nsc))
                        {
                            info.RadiusPt = nr; info.ShapeCode = nsc;
                        }
                        WriteInfo(sh, info);
                        MarkDirty(slide, sh);
                    }
                }

                bool editingText = IsTextEditing();

                // 图层结构变了（使用 isAnyGlassAt 确保与 CountBelow 口径一致，杜绝隐藏玻璃触发死循环）
                // 正在鼠标按下（拖动预览临时改填充）或正在打字编辑时，不触发背景签名检查与重截，避免误判与打断选区
                if (!editingText)
                    CheckBackdropStack(slide, shapes, n, isAnyGlassAt, idAt, glassInfoAt, mouseDown);

                // 背景有没有被挪过（挪背景图、挪装饰形状）——每 4 拍查一次，变了就排队重截
                if (!mouseDown && !editingText && _fastPairs.Count == 0 && ++_sigTick >= 4)
                {
                    _sigTick = 0;
                    CheckBackdropSig(slide, n, isGlassAt, idAt, glassInfoAt);
                }

                double slideW = 0, slideH = 0;
                try
                {
                    dynamic pres = app.ActivePresentation;
                    slideW = (double)pres.PageSetup.SlideWidth;
                    slideH = (double)pres.PageSetup.SlideHeight;
                }
                catch { return; }

#if !STATIC_ONLY
                // 若用户删除了页面切换视频或过渡页，自动还原该页原本的平滑/切换设置与动画延迟
                if (!mouseDown) CheckDeletedTransitionArtifacts(slide);
#endif

                // 复制粘贴检测：用户点选液态玻璃时实际点中的是上层透明形状，Ctrl+C/V 会只复制该形状。
                // 通过比对 LG_OwnerKey (SlideID:ShapeID) 精准识别复制出来的副本，立刻按原玻璃参数为其补全液态玻璃！
                if (!mouseDown && ++_copyTick >= 2)
                {
                    _copyTick = 0;
                    if (ApplyCopiedTargets(slide, shapes, n, isAnyGlassAt, idAt, slideW, slideH))
                        return;
                }

                // 玻璃被直接删掉后，形状会剩一层 100% 透明的填充（看不见但点得到）→ 恢复原样。
                // 每 8 拍查一次，别每拍都去读一堆 Tag。
                if (++_ghostTick >= 8) { _ghostTick = 0; RestoreGhostShapes(slide, shapes, n, isGlassAt, idAt, glassInfoAt); }

                // 自动重渲染：位移停止 600ms 后，用缓存的背景在后台线程重渲染，回主线程贴图

                if (!mouseDown && !editingText)
                {
                    if (_autoDone != null) ApplyAuto(slide, slideW, slideH);
                    if (!_autoBusy && _dirty.Count > 0 && OldestDirtyMs() > 600) StartAuto(slide, slideW, slideH);
                }

                // 复制粘贴修好配对之后，重新截一次背景、按原参数重做玻璃：
                // 复制出来的图片里烤的是"原来那块底"，不重做的话底永远不变
                if (!mouseDown && !editingText && _repairRebuild.Count > 0)
                {
                    var list = new List<dynamic>();
                    foreach (int id in _repairRebuild)
                    {
                        dynamic g = FindShapeById(slide, id);
                        if (g != null && IsGlass(g)) list.Add(g);
                    }
                    _repairRebuild.Clear();
                    if (list.Count > 0)
                    {
                        try { Rebuild(slide, list, null, false); }
                        catch (Exception ex) { Log("repair rebuild " + ex.Message); }
                    }
                }
            }
            catch (Exception ex) { Log("watch " + ex.Message); }
            finally { _tickBusy = false; }
        }

        /* ---- 复制粘贴的配对修复 ----
           玻璃图片的 Tag 里存着目标形状的 id。复制粘贴时 PowerPoint 把 Tag 一起复制，
           于是新玻璃仍然指着"原件"：两张玻璃抢同一个形状，一张把形状拖走、另一张跟着形状跑，
           最后全叠在一处，看起来像"复制出一堆对象但只渲染了一张"。
           修法：同一目标被多张玻璃认领时，位置和它一致的留下；其余的去找
           "正好压在它下面、尺寸一致"的那份形状（复制时连形状一起复制的那张）；
           实在找不到就断开（tid=0），宁可让它变静态图，也不能把别的形状拖走。 */
        private static void RepairPairings(dynamic slide, dynamic shapes, int n,
            bool[] isGlassAt, int[] idAt, GlassInfo[] infoAt)
        {
            // 非玻璃形状的矩形：用来找"和玻璃位置对得上的那个形状"
            var rect = new Dictionary<int, double[]>();
            for (int i = 1; i <= n; i++)
            {
                if (isGlassAt[i]) continue;
                try
                {
                    dynamic s = shapes[i];
                    rect[idAt[i]] = new double[] { (double)s.Left, (double)s.Top, (double)s.Width, (double)s.Height };
                }
                catch { }
            }

            // 每张玻璃的"卡片矩形"（图片去掉四边留白）
            var inner = new Dictionary<int, double[]>();
            for (int i = 1; i <= n; i++)
            {
                var inf = infoAt[i];
                if (inf == null || !isGlassAt[i]) continue;
                try
                {
                    dynamic s = shapes[i];
                    double gl = (double)s.Left, gt = (double)s.Top, gw = (double)s.Width, gh = (double)s.Height;
                    inner[i] = new double[] { gl + inf.PadL, gt + inf.PadT,
                                              gw - inf.PadL - inf.PadR, gh - inf.PadT - inf.PadB };
                }
                catch { }
            }

            // ① 谁认领了谁：tid → 玻璃下标
            var claims = new Dictionary<int, List<int>>();
            for (int i = 1; i <= n; i++)
            {
                var inf = infoAt[i];
                if (inf == null || inf.TargetId == 0 || !inner.ContainsKey(i)) continue;
                if (!claims.ContainsKey(inf.TargetId)) claims[inf.TargetId] = new List<int>();
                claims[inf.TargetId].Add(i);
            }

            var taken = new HashSet<int>();          // 已经被某张玻璃独占的目标
            var owner = new Dictionary<int, int>();  // tid → 真正的主人
            foreach (var kv in claims)
            {
                int pick = kv.Value[0];
                double[] tr;
                if (rect.TryGetValue(kv.Key, out tr))
                    foreach (int i in kv.Value) if (NearRect(tr, inner[i])) { pick = i; break; }
                owner[kv.Key] = pick;
                taken.Add(kv.Key);
            }

            // ② 只有"同一个目标被多张玻璃认领"才动（单张的不去猜，免得误伤组合里的形状）
            foreach (var kv in claims)
            {
                if (kv.Value.Count <= 1) continue;
                int ownerIdx = owner[kv.Key];
                foreach (int i in kv.Value)
                {
                    if (i == ownerIdx) continue;
                    var info = infoAt[i];
                    double[] box = inner[i];

                    int best = 0;
                    double[] bestRect = null;
                    bool bestApplied = false;
                    foreach (var r in rect)
                    {
                        if (r.Key == kv.Key) continue;        // 不去抢原件
                        if (taken.Contains(r.Key)) continue;  // 已经被别的玻璃认领
                        if (!NearRect(r.Value, box)) continue;
                        bool isApplied = false;
                        try
                        {
                            dynamic cand = FindShapeById(slide, r.Key);
                            if (cand != null) isApplied = Convert.ToString(cand.Tags["LG_Applied"]) == "1";
                        }
                        catch { }
                        if (best == 0 || (isApplied && !bestApplied))
                        {
                            best = r.Key; bestRect = r.Value; bestApplied = isApplied;
                            if (bestApplied) break;
                        }
                    }

                    int rpSlideId = 0;
                    try { rpSlideId = (int)slide.SlideID; } catch { }

                    dynamic sh = shapes[i];
                    dynamic newTarget = null;
                    if (best != 0)
                    {
                        // 复制时形状跟着一起被复制了 → 直接换绑到那份上
                        newTarget = FindShapeById(slide, best);
                        if (newTarget != null)
                        {
                            info.Left = bestRect[0]; info.Top = bestRect[1];
                            info.Width = bestRect[2]; info.Height = bestRect[3];
                            try { if (rpSlideId != 0) newTarget.Tags.Add("LG_OwnerKey", rpSlideId + ":" + best); } catch { }
                        }
                    }
                    if (newTarget == null)
                    {
                        // 只复制了玻璃图片：把对应的普通形状也复制一份出来，
                        // 位置尺寸对齐玻璃，再把玻璃重新应用一遍 —— 这样"底"是新的，
                        // 文字也还在形状里（玻璃本身只是个图片，加不了字）
                        dynamic orig = FindShapeById(slide, kv.Key);
                        if (orig != null && _dupDone.Contains(idAt[i])) orig = null;   // 补过一次就够了
                        if (orig != null)
                        {
                            _dupDone.Add(idAt[i]);
                            try
                            {
                                dynamic dup = orig.Duplicate();
                                dup.Left = (float)box[0]; dup.Top = (float)box[1];
                                dup.Width = (float)box[2]; dup.Height = (float)box[3];
                                try
                                {
                                    int sid = (int)slide.SlideID;
                                    dup.Tags.Add("LG_OwnerKey", sid + ":" + (int)dup.Id);
                                }
                                catch { }
                                newTarget = dup;
                                info.Left = box[0]; info.Top = box[1];
                                info.Width = box[2]; info.Height = box[3];
                            }
                            catch (Exception ex) { Log("dup target " + ex.Message); }
                        }
                    }

                    if (newTarget != null)
                    {
                        info.TargetId = (int)newTarget.Id;
                        if (rpSlideId != 0) info.SlideId = rpSlideId;
                        double nrRp; int nscRp;
                        if (TryGeometry(newTarget, info.Width, info.Height, out nrRp, out nscRp))
                        {
                            info.RadiusPt = nrRp; info.ShapeCode = nscRp;
                        }
                        taken.Add(info.TargetId);
                        WriteInfo(sh, info);
                        _repairRebuild.Add(idAt[i]);      // 稍后重新截背景 + 重新渲染
                        Log("re-apply glass " + idAt[i] + " on target " + info.TargetId);
                    }
                    else
                    {
                        // 只有玻璃被复制、形状没跟过来：断开，别再拖别人的形状
                        info.TargetId = 0;
                        info.BgN = -1;
                        WriteInfo(sh, info);
                        Log("unpair glass " + idAt[i] + " (target " + kv.Key + " 不在这个位置)");
                    }
                }
            }
        }

        private static bool NearRect(double[] r, double[] box)
        {
            return NearRect(r, box[0], box[1], box[2], box[3]);
        }

        private static bool NearRect(double[] r, double l, double t, double w, double h)
        {
            const double tol = 1.6;   // 点；粘贴是精确平移，1.6pt 足够容差
            return Math.Abs(r[0] - l) <= tol && Math.Abs(r[1] - t) <= tol
                && Math.Abs(r[2] - w) <= tol && Math.Abs(r[3] - h) <= tol;
        }

        /* ---- 背景过期检测：玻璃下面那一摞图层变了，就重截一次 ---- */
        private static DateTime _recapAt;
        private static readonly List<int> _recapIds = new List<int>();
        private static readonly List<int> _recapForce = new List<int>();   // 必须重截的玻璃 id（层级被挪过、下面的玻璃变了）

        /// <summary>
        /// 玻璃是"烤"进图片的：应用之后又在它下面插了形状/删了形状/改了层级，
        /// 图片里还是旧背景，看着就像玻璃直接透到底、忽略了中间那层。
        /// 这里数一下每个玻璃下面压着几个非玻璃、非目标的形状，跟截图时记的 BgN 对不上就排一次重截。
        /// </summary>
        /// <summary>背景被挪动/缩放过 → 这张玻璃的底已经不对了，排队重截。</summary>
        private static void CheckBackdropSig(dynamic slide, int n, bool[] isGlassAt, int[] idAt, GlassInfo[] infoAt)
        {
            for (int i = 1; i <= n; i++)
            {
                if (!isGlassAt[i]) continue;
                var info = infoAt[i];
                if (info == null || info.BgSig == 0 || info.TargetId == 0) continue;
                try
                {
                    long sig = BackdropSig(slide, i, info.TargetId);
                    if (sig != info.BgSig && !_recapForce.Contains(idAt[i])) _recapForce.Add(idAt[i]);
                }
                catch { }
            }
        }

        private static void CheckBackdropStack(dynamic slide, dynamic shapes, int n,
            bool[] isAnyGlassAt, int[] idAt, GlassInfo[] infoAt, bool mouseDown)
        {
            if (slide == null || n <= 0) return;

            var targetIdx = new Dictionary<int, int>();
            for (int i = 1; i <= n; i++)
                if (idAt[i] != 0) targetIdx[idAt[i]] = i;

            var below = new int[n + 2];      // below[z] = z 及以下有几个非玻璃形状（含隐藏玻璃均不计入）
            for (int i = 1; i <= n; i++)
                below[i] = below[i - 1] + (isAnyGlassAt[i] ? 0 : 1);

            bool need = false;
            _recapIds.Clear();
            for (int i = 1; i <= n; i++)
            {
                var info = infoAt[i];
                if (info == null || info.TargetId == 0) continue;   // 无目标静态玻璃不触发自动重截死循环
                if (_recapForce.Contains(idAt[i])) { need = true; _recapIds.Add(idAt[i]); continue; }
                if (info.BgN < 0) continue;
                int c = below[i - 1];
                if (targetIdx.ContainsKey(info.TargetId) && targetIdx[info.TargetId] < i) c--;
                if (c != info.BgN) { need = true; _recapIds.Add(idAt[i]); }
            }

            if (!need) { _recapIds.Clear(); _recapAt = DateTime.MinValue; return; }
            if (mouseDown) { _recapAt = DateTime.UtcNow; return; }   // 还在拖/画，等松手

            if (_recapAt == DateTime.MinValue) { _recapAt = DateTime.UtcNow; return; }
            if ((DateTime.UtcNow - _recapAt).TotalMilliseconds < 900) return;

            // 稳住了 0.9 秒还没再变 → 重截重渲染
            _recapAt = DateTime.MinValue;
            _recapForce.Clear();
            var glasses = new List<dynamic>();
            foreach (int gid in _recapIds)
            {
                dynamic g = FindShapeById(slide, gid);
                if (g != null && IsGlass(g)) glasses.Add(g);
            }
            _recapIds.Clear();
            if (glasses.Count == 0) return;
            Log("backdrop changed -> recapture x" + glasses.Count);
            try { Rebuild(slide, glasses, null, false); }
            catch (Exception ex) { Log("recap " + ex.Message); }
        }

        private static double OldestDirtyMs()
        {
            double best = double.MaxValue;
            var now = DateTime.UtcNow;
            foreach (var kv in _dirty)
            {
                double ms = (now - kv.Value).TotalMilliseconds;
                if (ms < best) best = ms;
            }
            return best == double.MaxValue ? 0 : best;
        }

        private static string BgCachePath(dynamic slide)
        {
            int sid = 0;
            try { sid = (int)slide.SlideID; } catch { }
            string name = "pres";
            try { name = Convert.ToString(_app.ActivePresentation.Name); } catch { }
            foreach (char c in Path.GetInvalidFileNameChars()) name = name.Replace(c, '_');
            // v2 纯净底图缓存：仅允许 100% 无可见液态玻璃的纯底图写入，彻底杜绝移动前旧玻璃残影污染
            return Path.Combine(WorkDir, "bgcache_v2_" + name + "_" + sid + ".jpg");
        }

        private class AutoJob
        {
            public int SlideId, OldGlassId, TargetId;
            public Card Card;
            public GlassParams P;
            public Dictionary<string, object> Fill;
            public double MarginPt, MarginPx, PxPerPt;
            public int Bn = -1, ZOff = -1, ZGlass, ZTarget;
            public long BgSig;
            public double LeftPt, TopPt, WPt, HPt;
            public string PngPath;
        }

        private static readonly object AutoLock = new object();
        private static volatile bool _autoBusy;
        private static List<AutoJob> _autoDone;

        /// <summary>用缓存背景在后台线程重渲染（不碰 COM，内存直裁零磁盘中间文件）。</summary>
        private static void StartAuto(dynamic slide, double sw, double sh)
        {
            var ids = new List<int>(_dirtyShape.Values);
            _dirty.Clear(); _dirtyShape.Clear();
            if (ids.Count == 0) return;

            int slideId = 0;
            try { slideId = (int)slide.SlideID; } catch { }

            // 叠放防残影检查：若移动的玻璃下方还有其它可见玻璃（需要折射下层玻璃），
            // 或上方还有其它可见玻璃（底层移走后上层玻璃折射的底图已变），则走精准分层重截，
            // 避免共享无玻璃缓存漏掉叠层或上层残留底层移动前的旧玻璃！
            try
            {
                var movedSet = new HashSet<int>(ids);
                var allVisGlasses = new List<Tuple<int, int>>(); // (id, zOrder)
                dynamic shapes0 = slide.Shapes;
                int sc0 = (int)shapes0.Count;
                for (int i = 1; i <= sc0; i++)
                {
                    dynamic shItem = shapes0[i];
                    if (!IsGlass(shItem)) continue;
                    bool vis = true;
                    try { vis = (int)shItem.Visible != 0; } catch { }
                    if (!vis) continue;
                    int gid = 0, gz = 0;
                    try { gid = (int)shItem.Id; } catch { }
                    try { gz = (int)shItem.ZOrderPosition; } catch { }
                    if (gid != 0) allVisGlasses.Add(Tuple.Create(gid, gz));
                }
                if (allVisGlasses.Count > 1)
                {
                    int minMovedZ = int.MaxValue, maxMovedZ = 0;
                    foreach (var gv in allVisGlasses)
                    {
                        if (!movedSet.Contains(gv.Item1)) continue;
                        if (gv.Item2 < minMovedZ) minMovedZ = gv.Item2;
                        if (gv.Item2 > maxMovedZ) maxMovedZ = gv.Item2;
                    }
                    bool hasGlassBelowMoved = false;
                    var upperGlassIds = new List<int>();
                    foreach (var gv in allVisGlasses)
                    {
                        if (movedSet.Contains(gv.Item1)) continue;
                        if (gv.Item2 < maxMovedZ) hasGlassBelowMoved = true;
                        if (gv.Item2 > minMovedZ) upperGlassIds.Add(gv.Item1);
                    }
                    if (hasGlassBelowMoved || upperGlassIds.Count > 0)
                    {
                        var recap = new List<int>(ids);
                        foreach (int uid in upperGlassIds)
                            if (!recap.Contains(uid)) recap.Add(uid);
                        NeedRecapture(recap, "多玻璃分层同步刷新");
                        return;
                    }
                }
            }
            catch { }

            string cache = BgCachePath(slide);
            if (!File.Exists(cache))
            {
                NeedRecapture(ids, "无背景缓存");
                return;
            }

            int pxW, pxH;
            double pxPerPt = PixelScale(sw, sh, out pxW, out pxH);
            NativeGlassEngine.BgraSurface bgSurf;
            try
            {
                bgSurf = NativeGlassEngine.GetOrLoadSlideBg(cache);
                if (bgSurf == null || bgSurf.Width != pxW || bgSurf.Height != pxH)
                {
                    NeedRecapture(ids, "缓存尺寸不符");
                    return;
                }
            }
            catch { NeedRecapture(ids, "缓存读不出来"); return; }

            var jobs = new List<AutoJob>();
            foreach (var id in ids)
            {
                dynamic g = FindShapeById(slide, id);
                if (g == null || !IsGlass(g)) continue;
                var info = ReadInfo(g);
                if (info == null) continue;

                dynamic target = FindShapeById(slide, info.TargetId);
                double l = info.Left, t = info.Top, w = info.Width, h = info.Height;
                if (target != null)
                {
                    try
                    {
                        l = (double)target.Left; t = (double)target.Top;
                        w = (double)target.Width; h = (double)target.Height;
                    }
                    catch { }
                }
                jobs.Add(new AutoJob
                {
                    SlideId = slideId,
                    OldGlassId = id,
                    TargetId = info.TargetId,
                    Card = new Card
                    {
                        Shape = null, // 后台线程绝不持有 COM RCW
                        Left = l, Top = t, Width = w, Height = h, P = info.Params.Clone(),
                        RadiusPt = info.RadiusPt, ShapeCode = info.ShapeCode
                    },
                    P = info.Params.Clone(),
                    Fill = info.Fill,
                    MarginPt = info.Margin,
                    PxPerPt = pxPerPt,
                    Bn = info.BgN,
                    BgSig = info.BgSig,
                    ZOff = info.ZOff,
                    ZGlass = info.ZGlass,
                    ZTarget = info.ZTarget
                });
            }
            if (jobs.Count == 0) return;

            _autoBusy = true;
            int W = pxW, H = pxH;
            System.Threading.Tasks.Task.Run(() =>
            {
                try
                {
                    foreach (var j in jobs)
                    {
                        try { j.PngPath = RenderCard(bgSurf, j, W, H); }
                        catch (Exception ex) { Log("auto render " + ex.Message); }
                    }
                }
                finally
                {
                    lock (AutoLock) { _autoDone = jobs; }
                    _autoBusy = false;
                }
            });
        }

        /// <summary>快速检测渲染产物是否异常纯白（LockBits 指针扫描，比 GetPixel 快 50×+）。</summary>
        private static unsafe bool LooksBlank(byte[] png, out string why)
        {
            why = null;
            try
            {
                using (var ms = new MemoryStream(png))
                using (var b = new Bitmap(ms))
                {
                    int w = b.Width, h = b.Height;
                    if (w < 8 || h < 8) { why = "尺寸异常 " + w + "x" + h; return true; }
                    var data = b.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
                    try
                    {
                        byte* scan = (byte*)data.Scan0;
                        int stride = data.Stride;
                        long sum = 0, sum2 = 0, n = 0;
                        for (int y = 0; y < h; y += 2)
                        {
                            byte* row = scan + (long)y * stride;
                            for (int x = 0; x < w; x += 2)
                            {
                                int off = x * 4;
                                int a = row[off + 3];
                                if (a < 16) continue;
                                int lum = (row[off + 2] * 299 + row[off + 1] * 587 + row[off] * 114) / 1000;
                                sum += lum; sum2 += lum * lum; n++;
                            }
                        }
                        if (n == 0) { why = "全透明空图"; return true; }
                        double mean = (double)sum / n;
                        double var = (double)sum2 / n - mean * mean;
                        double sd = var <= 0 ? 0 : Math.Sqrt(var);
                        if (mean > 246 && sd < 2.0)
                        {
                            why = string.Format("接近纯白 mean={0:F0} sd={1:F1}", mean, sd);
                            return true;
                        }
                    }
                    finally { b.UnlockBits(data); }
                }
            }
            catch (Exception ex) { why = "解码失败 " + ex.Message; return true; }
            return false;
        }

        private static void NeedRecapture(List<int> ids, string why)
        {
            foreach (int id in ids)
                if (id != 0 && !_recapForce.Contains(id)) _recapForce.Add(id);
            if (ids.Count > 0) Log("auto: " + why + " → 排队重截 x" + ids.Count);
        }

        /// <summary>内存裁剪 + 原生引擎渲染，返回 PNG 路径（纯后台，不碰 COM、无中间 JPG）。</summary>
        private static string RenderCard(NativeGlassEngine.BgraSurface bgSurf, AutoJob j, int pxW, int pxH)
        {
            var c = j.Card;
            var p = j.P;
            double pxPerPt = j.PxPerPt;
            double k = pxPerPt / 2.0;
            double m = MarginPx(p, k);
            j.MarginPx = m;

            int x0 = (int)Math.Round(c.Left * pxPerPt - m);
            int y0 = (int)Math.Round(c.Top * pxPerPt - m);
            int x1 = (int)Math.Round((c.Left + c.Width) * pxPerPt + m);
            int y1 = (int)Math.Round((c.Top + c.Height) * pxPerPt + m);
            x0 = Math.Max(0, x0); y0 = Math.Max(0, y0);
            x1 = Math.Min(pxW, x1); y1 = Math.Min(pxH, y1);
            int cw = x1 - x0, ch = y1 - y0;
            if (cw < 8 || ch < 8) return null;

            double cardW = c.Width * pxPerPt, cardH = c.Height * pxPerPt;
            double cx = (c.Left + c.Width / 2) * pxPerPt - x0;
            double cy = (c.Top + c.Height / 2) * pxPerPt - y0;

            var card = BuildCardDict(p, k, cx, cy, cardW, cardH,
                c.RadiusPt < 0 ? -1 : c.RadiusPt * pxPerPt, c.ShapeCode);

            var bytes = NativeGlassEngine.RenderCroppedPng(bgSurf, x0, y0, cw, ch, card);
            if (bytes == null || bytes.Length == 0) return null;
            string why;
            if (LooksBlank(bytes, out why)) { Log("auto render blank: " + why); return null; }

            string outPng = Path.Combine(WorkDir, "auto_" + Guid.NewGuid().ToString("N") + ".png");
            File.WriteAllBytes(outPng, bytes);

            j.LeftPt = (double)x0 / pxPerPt;
            j.TopPt = (double)y0 / pxPerPt;
            j.WPt = (double)cw / pxPerPt;
            j.HPt = (double)ch / pxPerPt;
            return outPng;
        }

        /// <summary>把后台渲染好的图贴回幻灯片（主线程，校验 SlideID 防跨页误贴，保留完整 Tag 与 Png）。</summary>
        private static void ApplyAuto(dynamic slide, double sw, double sh)
        {
            List<AutoJob> jobs;
            lock (AutoLock) { jobs = _autoDone; _autoDone = null; }
            if (jobs == null || jobs.Count == 0) return;

            int curSlideId = 0;
            try { curSlideId = (int)slide.SlideID; } catch { }
            var origSel = CaptureSelectedShapeIds();
            var replacedMap = new Dictionary<int, int>();

            foreach (var j in jobs)
            {
                if (j.PngPath == null || !File.Exists(j.PngPath)) continue;

                // 切页了：丢弃结果并清理临时文件，防止误删新页同 ID 玻璃
                if (j.SlideId != 0 && curSlideId != 0 && j.SlideId != curSlideId)
                {
                    try { File.Delete(j.PngPath); } catch { }
                    continue;
                }

                dynamic target = FindShapeById(slide, j.TargetId);
                if (target != null)
                {
                    try
                    {
                        if (Moved((double)target.Left, (double)target.Top, (double)target.Width, (double)target.Height,
                                  j.Card.Left, j.Card.Top, j.Card.Width, j.Card.Height))
                        {
                            try { File.Delete(j.PngPath); } catch { }
                            continue;
                        }
                    }
                    catch
                    {
                        try { File.Delete(j.PngPath); } catch { }
                        continue;
                    }
                }

                dynamic old = FindShapeById(slide, j.OldGlassId);
                if (old == null || !IsGlass(old))
                {
                    try { File.Delete(j.PngPath); } catch { }
                    continue;
                }

                int oldZ = ZOf(old);
                string oldPng = null, oldOriginId = null;
                try { var oi = ReadInfo(old); if (oi != null) oldPng = oi.Png; } catch { }
                try { oldOriginId = Convert.ToString(old.Tags["LG_OriginId"]); } catch { }

                bool keptNewPng = false;
                try
                {
                    dynamic pic = slide.Shapes.AddPicture(j.PngPath, 0, -1, j.LeftPt, j.TopPt, j.WPt, j.HPt);
                    try { pic.LockAspectRatio = 0; } catch { }
                    pic.Name = "LiquidGlass";
                    try { old.Delete(); } catch { }
                    SendBehindText(slide, pic, sw, sh);
                    SetZ(pic, oldZ);

                    int newZ = ZOf(pic);
                    int zt = target != null ? ZOf(target) : j.ZTarget;
                    var info = new Dictionary<string, object>
                    {
                        {"m", j.P.Material},
                        {"p", j.P.ToDict()},
                        {"tid", j.TargetId},
                        {"sid", curSlideId},
                        {"rect", new double[] { j.Card.Left, j.Card.Top, j.Card.Width, j.Card.Height }},
                        {"mg", j.MarginPx / j.PxPerPt},
                        {"pad", new double[] {
                            j.Card.Left - j.LeftPt, j.Card.Top - j.TopPt,
                            (j.LeftPt + j.WPt) - (j.Card.Left + j.Card.Width),
                            (j.TopPt + j.HPt) - (j.Card.Top + j.Card.Height) }},
                        {"rr", j.Card.RadiusPt},
                        {"sh", j.Card.ShapeCode},
                        {"bn", j.Bn},
                        {"zo", zt > 0 ? newZ - zt : j.ZOff},
                        {"zg", newZ},
                        {"zt", zt},
                        {"png", j.PngPath},
                        {"bs", j.BgSig},
                        {"fill", j.Fill}
                    };
                    pic.Tags.Add("LG_Kind", "glass");
                    pic.Tags.Add("LG_Data", Json.Write(info));
                    if (!string.IsNullOrEmpty(oldOriginId)) { try { pic.Tags.Add("LG_OriginId", oldOriginId); } catch { } }
                    keptNewPng = true;

                    try { int newPid = (int)pic.Id; if (newPid != 0) replacedMap[j.OldGlassId] = newPid; } catch { }
                    CleanupOldWorkFile(oldPng);
                }
                catch (Exception ex) { Log("auto apply " + ex.Message); }
                finally
                {
                    if (!keptNewPng) { try { File.Delete(j.PngPath); } catch { } }
                }
            }

            RestoreSelectionMapped(slide, origSel, replacedMap);
        }

        private static void CleanupOldWorkFile(string path)
        {
            if (string.IsNullOrEmpty(path)) return;
            try
            {
                if (path.StartsWith(WorkDir, StringComparison.OrdinalIgnoreCase) && File.Exists(path))
                    File.Delete(path);
            }
            catch { }
        }

        private static bool IsTextEditing()
        {
            try { return _app != null && (int)_app.ActiveWindow.Selection.Type == 3; }
            catch { return false; }
        }

        private static List<int> CaptureSelectedShapeIds()
        {
            var ids = new List<int>();
            try
            {
                if (_app == null) return ids;
                dynamic sel = _app.ActiveWindow.Selection;
                if ((int)sel.Type != 2) return ids;
                dynamic rng = sel.ShapeRange;
                for (int i = 1; i <= (int)rng.Count; i++)
                {
                    try
                    {
                        int id = (int)rng[i].Id;
                        if (id != 0 && !ids.Contains(id)) ids.Add(id);
                    }
                    catch { }
                }
            }
            catch { }
            return ids;
        }

        private static void RestoreSelectionMapped(dynamic slide, List<int> origIds, Dictionary<int, int> replacedMap)
        {
            if (slide == null || origIds == null || origIds.Count == 0) return;
            try
            {
                var want = new List<int>(origIds.Count);
                foreach (int id in origIds)
                {
                    int mapped = (replacedMap != null && replacedMap.TryGetValue(id, out mapped)) ? mapped : id;
                    if (mapped != 0 && !want.Contains(mapped)) want.Add(mapped);
                }
                if (want.Count == 0) return;

                var cur = CaptureSelectedShapeIds();
                if (cur.Count == want.Count)
                {
                    bool same = true;
                    for (int i = 0; i < cur.Count; i++)
                    {
                        if (!want.Contains(cur[i])) { same = false; break; }
                    }
                    if (same) return;
                }

                var idx = new List<int>();
                dynamic shapes = slide.Shapes;
                int count = (int)shapes.Count;
                for (int i = 1; i <= count; i++)
                {
                    try
                    {
                        int sid = (int)shapes[i].Id;
                        if (want.Contains(sid)) idx.Add(i);
                    }
                    catch { }
                }
                if (idx.Count > 0) slide.Shapes.Range(idx.ToArray()).Select();
            }
            catch (Exception ex) { Log("restore selection: " + ex.Message); }
        }

        /// <summary>某个 id 的形状此刻是不是在选区里。</summary>
        private static bool IsShapeSelected(int id)
        {
            try
            {
                dynamic sel = _app.ActiveWindow.Selection;
                int t = (int)sel.Type;
                if (t != 2 && t != 3) return false;
                dynamic rng = sel.ShapeRange;
                for (int i = 1; i <= (int)rng.Count; i++)
                    if ((int)rng[i].Id == id) return true;
            }
            catch { }
            return false;
        }

        private static bool Moved(double l, double t, double w, double h, double L, double T, double W, double H)
        {
            return Math.Abs(l - L) > 1.0 || Math.Abs(t - T) > 1.0 ||
                   Math.Abs(w - W) > 1.0 || Math.Abs(h - H) > 1.0;
        }

        private static string DirtyKey(dynamic slide, dynamic sh)
        {
            int sid = 0;
            try { sid = (int)slide.SlideID; } catch { }
            return sid + ":" + (int)sh.Id;
        }

        private static void MarkDirty(dynamic slide, dynamic sh)
        {
            string k = DirtyKey(slide, sh);
            _dirty[k] = DateTime.UtcNow;
            _dirtyShape[k] = (int)sh.Id;

            // 这块玻璃被折进了上面那几块玻璃的背景里：它一变，上面的图就过期了。
            try
            {
                int gz = ZOf(sh);
                var mine = ReadInfo(sh);
                if (mine == null) return;
                double mL = mine.Left, mT = mine.Top, mR = mine.Left + mine.Width, mB = mine.Top + mine.Height;
                foreach (dynamic g in GlassShapes(slide, false))
                {
                    int id = 0; try { id = (int)g.Id; } catch { }
                    if (id == 0 || id == (int)sh.Id) continue;
                    if (ZOf(g) <= gz) continue;                     // 只看压在它上面的
                    var gi = ReadInfo(g);
                    if (gi == null) continue;
                    if (gi.Left >= mR || gi.Left + gi.Width <= mL ||
                        gi.Top >= mB || gi.Top + gi.Height <= mT) continue;   // 不相交
                    if (!_recapForce.Contains(id)) _recapForce.Add(id);
                }
            }
            catch { }
        }

        /* ---------------- 主流程：应用 ---------------- */
        private class Card
        {
            public dynamic Shape;        // 目标形状（可能为 null）
            public double Left, Top, Width, Height;   // 点
            public GlassParams P;
            public double MarginPx;
            public double RadiusPt = -1; // 形状真实圆角半径（点）；<0 表示用材质默认值
            public int ShapeCode;        // 0=超椭圆(直角矩形) 1=椭圆 2=三角形 3=胶囊 4=平滑圆角矩形
            public int ZCut;             // 玻璃要待的层级（0=自动：贴着目标形状下面一层）
        }

        /// <summary>渲染用的裁切块：背景一小块 + 卡片几何。</summary>
        private class Piece
        {
            public Card C;
            public int X, Y, W, H;
        }

        /// <summary>读取形状真实几何：椭圆 / 圆角半径（点）。radiusPt&lt;0 表示交给材质默认值。</summary>
        private static void ReadGeometry(dynamic shape, double w, double h, out double radiusPt, out int shapeCode)
        {
            radiusPt = -1; shapeCode = 0;
            if (shape == null) return;
            int t = -2;
            try { t = (int)shape.AutoShapeType; } catch { return; }
            double shortSide = Math.Min(w, h);
            if (t == 9) { shapeCode = 1; radiusPt = shortSide / 2; return; }               // 椭圆 / 圆
            if (t == 7) { shapeCode = 2; radiusPt = 0; return; }                           // 等腰三角形
            if (t == 69) { shapeCode = 3; radiusPt = -1; return; }                          // 流程图·终止（胶囊）：半径按尺寸现算
            if (t == 5)                                                                    // 圆角矩形
            {
                // 严格按 PowerPoint 的圆角半径来（Adjustments[1] × 短边）。
                // 以前为了"平滑圆角"把半径抬到短边的 20%、再用超椭圆指数 4.5，
                // 结果玻璃的角比形状的角大一圈、还在角上鼓出来 —— 看着就是"对不上"。
                try { radiusPt = (double)shape.Adjustments[1] * shortSide; }
                catch { radiusPt = shortSide * 0.12; }
                radiusPt = Math.Max(0, Math.Min(radiusPt, shortSide / 2));
                shapeCode = 4;
                return;
            }
            if (t == 1) { radiusPt = 0; return; }                                          // 直角矩形
        }

        /// <summary>裁切留边（canvas 像素）：只给投影留一点点，图片框才能贴着玻璃轮廓。</summary>
        private static double MarginPx(GlassParams p, double k)
        {
            double v = 6.0 + Math.Min(Math.Abs(p.shadowY) * 0.5, 18.0);
            return Math.Max(3.0, v * k);
        }

        /// <summary>形状几何是否读得到（图片 / 组合形状读不到，保持原值）。</summary>
        private static bool TryGeometry(dynamic shape, double w, double h, out double radiusPt, out int shapeCode)
        {
            radiusPt = -1; shapeCode = 0;
            if (shape == null) return false;
            try { int t = (int)shape.AutoShapeType; if (t == -2) return false; } catch { return false; }
            ReadGeometry(shape, w, h, out radiusPt, out shapeCode);
            return true;
        }

        /// <summary>拼一张卡片的渲染参数（canvas 像素）。radiusPx&lt;0 时用材质圆角。</summary>
        internal static Dictionary<string, object> BuildCardDict(GlassParams p, double k,
            double cx, double cy, double cardW, double cardH, double radiusPx, int shapeCode)
        {
            double rr = radiusPx < 0 ? p.r * k : radiusPx;
            double lim = Math.Min(cardW, cardH) / 2;
            if (shapeCode == 1 || shapeCode == 3) rr = lim;   // 椭圆 / 胶囊：半径跟着当前短边走
            int engineShape = shapeCode == 1 ? 1 : (shapeCode == 2 ? 2 : 0);
            // 圆角矩形改用 iOS 连续平滑圆角（Squircle 超椭圆，G2 曲率连续，无直边到圆弧的生硬折痕）：
            // 按 Apple Continuous Corners 比例延展有效过渡半径 1.28x 保持同等圆润观感；
            // 当圆角拖到接近半圆胶囊（>78% 短边半宽）时平滑过渡回正圆弧 n=2，保证胶囊两端为正半圆。
            double cornerExp = p.corner;
            if (shapeCode == 4)
            {
                if (rr <= 0.5 || lim <= 1.0)
                {
                    cornerExp = 2.0;
                }
                else
                {
                    double ratio = rr / lim;
                    double targetExp = p.corner > 2.1 ? p.corner : 4.0;
                    if (ratio >= 0.96)
                    {
                        cornerExp = 2.0;
                    }
                    else if (ratio > 0.78)
                    {
                        double t = (ratio - 0.78) / (0.96 - 0.78);
                        cornerExp = targetExp + (2.0 - targetExp) * t;
                        double rBoost = 1.28 + (1.0 - 1.28) * t;
                        rr = Math.Min(lim, rr * rBoost);
                    }
                    else
                    {
                        cornerExp = targetExp;
                        rr = Math.Min(lim * 0.94, rr * 1.28);
                    }
                }
            }
            return new Dictionary<string, object>
            {
                {"x", cx}, {"y", cy}, {"w", cardW}, {"h", cardH},
                {"r", Math.Max(0, Math.Min(rr, lim))},
                {"shape", engineShape},
                {"corner", cornerExp},
                {"bezel", p.bezel * k},
                {"thickness", p.thickness * k},
                {"ior", p.ior},
                {"blur", p.blur * k},
                {"edgeBend", p.edgeBend},
                {"edgeAngle", p.edgeAngle},
                {"refract", p.refract},
                {"mag", p.mag},
                {"dispersion", p.dispersion},
                {"dispDepth", p.dispDepth},
                {"glowWidth", p.glowWidth},
                {"grainAngle", p.grainAngle * Math.PI / 180.0},
                {"grainScale", p.grainScale},
                {"tint", p.tint},
                {"spec", p.spec},
                {"shadow", p.shadow},
                // 投影只留一小圈（贴图边框就这么大），否则会被硬切
                {"shadowY", Math.Min(p.shadowY * k, MarginPx(p, k) * 0.22)},
                {"inner", p.inner},
                {"grain", p.grain},
                {"opacity", p.opacity},
                {"tintColor", p.tintColor},
                {"light", LightVector(p.lightDeg)}
            };
        }

        /// <summary>JPEG 存盘（背景块用 JPEG，体积只有 PNG 的 1/10，传给浏览器快得多）。</summary>
        private static void SaveJpeg(Image img, string path, long quality)
        {
            var codec = ImageCodecInfo.GetImageEncoders().FirstOrDefault(x => x.FormatID == ImageFormat.Jpeg.Guid);
            if (codec == null) { img.Save(path, ImageFormat.Jpeg); return; }
            using (var ep = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, quality))
            using (var ps = new EncoderParameters(1))
            {
                ps.Param[0] = ep;
                img.Save(path, codec, ps);
            }
        }

        public void OnHelp(object control)
        {
#if STATIC_ONLY
            MessageBox.Show(
                "1. 做一块玻璃：选中任意形状（矩形、圆角矩形、圆形、文本框都行），点「应用玻璃」。\r\n" +
                "   文字会保留在玻璃上面，照常可以双击修改。\r\n\r\n" +
                "2. 拖动与复制：直接拖动玻璃就能看移动预览，松手后会自动按新背景重新算好；\r\n" +
                "   直接按 Ctrl+C / Ctrl+V 复制玻璃（同页或跨页），也会自动贴出新的一块液态玻璃。\r\n\r\n" +
                "3. 换样式和细调：点「样式预设」可一键切换 9 种常用玻璃；\r\n" +
                "   点「参数面板」会从右侧滑出设置栏，拉动滑块或点进数字框直接打字，效果立刻生效。\r\n" +
                "   双击参数名字可以恢复默认数值。\r\n\r\n" +
                "4. 还原：点「移除玻璃」会把玻璃删掉，恢复成原来的普通形状。\r\n\r\n" +
                "说明：当前为纯静态精简版，全部画面都在本机直接算出来，不用联网，也不需要安装额外软件。",
                "液态玻璃 · 使用说明");
#else
            MessageBox.Show(
                "1. 做一块玻璃：选中任意形状（矩形、圆角矩形、圆形、文本框都行），点「应用玻璃」。\r\n" +
                "   文字会保留在玻璃上面，照常可以双击修改。\r\n\r\n" +
                "2. 拖动与复制：直接拖动玻璃就能看移动预览，松手后会自动按新背景重新算好；\r\n" +
                "   直接按 Ctrl+C / Ctrl+V 复制玻璃，也会自动贴出新的一块液态玻璃。\r\n\r\n" +
                "3. 换样式和细调：点「样式预设」可一键切换 9 种常用玻璃；\r\n" +
                "   点「参数面板」会从右侧滑出设置栏，拉动滑块或点进数字框直接打字，效果立刻生效。\r\n" +
                "   双击参数名字可以恢复默认数值。\r\n\r\n" +
                "4. 做动画：可以直接在 PowerPoint「动画」选项卡给玻璃加飞入、淡入、动作路径、旋转、弹跳等效果，再点「录制动画」自动按 PPT 动画逐帧生成视频；\r\n" +
                "   也可以在弹窗里切到「快速设置」直接选直线、弧线、S 曲线或画圆绕圈。\r\n" +
                "   改了参数或 PPT 动画后，选中视频点右侧面板底部的「更新视频」就能一键替换旧视频。\r\n\r\n" +
                "5. 还原：点「移除玻璃」会把玻璃删掉，恢复成原来的普通形状。\r\n\r\n" +
                "说明：全部画面都在本机直接算出来，不用联网，也不需要安装额外软件。",
                "液态玻璃 · 使用说明");
#endif
        }

        public void OnOpenFolder(object control)
        {
            try
            {
                Directory.CreateDirectory(RootDir);
                Process.Start("explorer.exe", RootDir);
            }
            catch { }
        }

        public void OnApply(object control) { SafeRun("应用玻璃", ApplyToSelection); }
        public void OnUpdate(object control) { SafeRun("更新玻璃", UpdateGlass); }

        /// <summary>诊断用：把当前选区、玻璃识别结果吐成纯文本（也写一份到日志）。</summary>
        public string Diag()
        {
            var sb = new System.Text.StringBuilder();
            try
            {
                dynamic app = _app;
                sb.AppendLine("app=" + (app != null));
                if (app == null) return sb.ToString();

                dynamic slide = CurrentSlide();
                sb.AppendLine("slide=" + (slide != null));

                dynamic sel = app.ActiveWindow.Selection;
                int st = (int)sel.Type;
                sb.AppendLine("sel.Type=" + st);
                if (st == 2 || st == 3)
                {
                    dynamic rng = sel.ShapeRange;
                    int cnt = (int)rng.Count;
                    sb.AppendLine("sel.Count=" + cnt);
                    for (int i = 1; i <= cnt; i++)
                    {
                        dynamic s = rng[i];
                        sb.AppendLine("  sel[" + i + "] id=" + (int)s.Id +
                                      " name=" + Convert.ToString(s.Name) +
                                      " type=" + (int)s.Type +
                                      " isGlass=" + IsGlass(s) +
                                      " kind=[" + TagOf(s, "LG_Kind") + "]");
                    }
                }

                if (slide != null)
                {
                    dynamic shapes = slide.Shapes;
                    int n = (int)shapes.Count;
                    sb.AppendLine("shapes=" + n);
                    for (int i = 1; i <= n; i++)
                    {
                        dynamic s = shapes[i];
                        if (!IsGlass(s)) continue;
                        var info = ReadInfo(s);
                        sb.AppendLine("  glass id=" + (int)s.Id +
                                      " target=" + (info == null ? -1 : info.TargetId) +
                                      " visible=" + (int)s.Visible);
                    }
                }
            }
            catch (Exception ex) { sb.AppendLine("ERR " + ex.Message); }
            try { Log("DIAG\r\n" + sb); } catch { }
            return sb.ToString();
        }

        private static string TagOf(dynamic shape, string key)
        {
            try { return Convert.ToString(shape.Tags[key]); } catch { return "<err>"; }
        }
        public void OnZUp(object control) { SafeRun("上移一层", delegate { MovePairLayer(+1); }); }
        public void OnZDown(object control) { SafeRun("下移一层", delegate { MovePairLayer(-1); }); }

        /// <summary>
        /// 玻璃和它的形状作为一对，上移/下移一层。
        /// 为什么不靠监听形状的层级变化自动跟随：重建时整页层级会重排，
        /// 分不清"用户挪的"还是"自己挪的"，很容易变成来回弹。
        /// 这里是一次确定的操作：先挪形状再挪玻璃（或反过来），
        /// 相对顺序永远保持"玻璃紧贴形状下面一层"。
        /// </summary>
        private static void MovePairLayer(int dir)
        {
            dynamic slide = CurrentSlide();
            if (slide == null) return;
            var glasses = TargetGlasses();
            if (glasses.Count == 0) { Msg("先点一下玻璃（或它下面的形状）。"); return; }

            double sw = 960, sh = 540;
            try
            {
                dynamic pres = _app.ActivePresentation;
                sw = (double)pres.PageSetup.SlideWidth;
                sh = (double)pres.PageSetup.SlideHeight;
            }
            catch { }

            int moved = 0;
            foreach (var g in glasses)
            {
                var info = ReadInfo(g);
                if (info == null || info.TargetId == 0) continue;
                dynamic t = FindShapeById(slide, info.TargetId);
                if (t == null) continue;
                try
                {
                    if (dir > 0)
                    {
                        // 上移：先抬形状，再把玻璃钉回"形状下面一层"
                        t.ZOrder(2);
                        int gz = ZOf(t) - 1;
                        if (gz >= 1 && ZOf(g) != gz) SetZ(g, gz);
                    }
                    else
                    {
                        // 下移：先沉玻璃，再把形状钉回"玻璃上面一层"
                        int bgIdx = 0;
                        try
                        {
                            dynamic shapes = slide.Shapes;
                            for (int i = 1; i <= (int)shapes.Count; i++)
                            {
                                dynamic s2 = shapes[i];
                                if (IsGlass(s2)) continue;
                                if ((double)s2.Width >= sw * 0.92 && (double)s2.Height >= sh * 0.92) { bgIdx = i; break; }
                            }
                        }
                        catch { }
                        if (bgIdx > 0 && ZOf(g) <= bgIdx + 1) { Log("zorder pair: 已经贴着背景，不再下移"); continue; }
                        g.ZOrder(3);
                        int tz = ZOf(g) + 1;
                        if (ZOf(t) != tz) SetZ(t, tz);
                    }
                    int gid = 0; try { gid = (int)g.Id; } catch { }
                    if (gid != 0 && !_recapForce.Contains(gid)) _recapForce.Add(gid);
                    moved++;
                }
                catch (Exception ex) { Log("zorder pair " + ex.Message); }
            }
            if (moved == 0) Msg("选中的玻璃没有对应的形状，挪不了层级。");
        }

        public void OnRemove(object control) { SafeRun("移除玻璃", RemoveGlass); }

        /* ---------------- 功能区里的数值参数（editBox） ---------------- */
        private class PDef
        {
            public string Id, Key, Label;
            public double Scale, Min, Max;
            public double Step = 1;      // − / + 按钮一档走多少（显示单位）
        }

        private static readonly PDef[] PDefs = new PDef[]
        {
            new PDef { Id="LGE_bezel",      Key="bezel",      Label="弧边宽度", Scale=1,    Min=0,    Max=120, Step=1 },
            new PDef { Id="LGE_refract",    Key="refract",    Label="折射力度", Scale=.01, Min=0,    Max=2.5, Step=5 },
            new PDef { Id="LGE_thickness",  Key="thickness",  Label="透镜厚度", Scale=1,    Min=0,    Max=160, Step=2 },
            new PDef { Id="LGE_mag",        Key="mag",        Label="内容缩放", Scale=.001, Min=-.06, Max=.08, Step=1 },
            new PDef { Id="LGE_blur",       Key="blur",       Label="背景模糊", Scale=1,    Min=0,    Max=60,  Step=1 },
            new PDef { Id="LGE_dispersion", Key="dispersion", Label="彩虹色散", Scale=.01, Min=0,    Max=1.5, Step=5 },
            new PDef { Id="LGE_dispDepth",  Key="dispDepth",  Label="色散范围", Scale=.01, Min=0,    Max=1,   Step=5 },
            new PDef { Id="LGE_edgeAngle",  Key="edgeAngle",  Label="边缘坡度", Scale=.01, Min=.5,   Max=3,   Step=5 },
            new PDef { Id="LGE_tint",       Key="tint",       Label="颜色浓度", Scale=.01, Min=0,    Max=1,   Step=5 },
            new PDef { Id="LGE_spec",       Key="spec",       Label="高光强度", Scale=.01, Min=0,    Max=2,   Step=5 },
            new PDef { Id="LGE_glowWidth",  Key="glowWidth",  Label="高光宽度", Scale=.1,  Min=1,    Max=6,   Step=1 },
            new PDef { Id="LGE_grain",      Key="grain",      Label="纹理强度", Scale=.01, Min=0,    Max=1,   Step=5 },
            new PDef { Id="LGE_grainAngle", Key="grainAngle", Label="纹理方向", Scale=1,    Min=-180, Max=180, Step=15 },
            new PDef { Id="LGE_grainScale", Key="grainScale", Label="纹理粗细", Scale=.01, Min=.5,   Max=6,   Step=5 },
            new PDef { Id="LGE_lightDeg",   Key="lightDeg",   Label="光源方向", Scale=1,    Min=-180, Max=180, Step=15 },
            new PDef { Id="LGE_shadow",     Key="shadow",     Label="投影浓度", Scale=.01, Min=0,    Max=1,   Step=5 },
        };

        private static PDef DefOf(string id)
        {
            foreach (var d in PDefs) if (d.Id == id) return d;
            return null;
        }

        /* ---- 参数缓存：一次 invalidate 里 17 个控件只读一次 COM ---- */
        private static GlassParams _rbParams;
        private static int _rbTick, _rbId;
        private static string _lastParamId = "LGE_bezel";   // − / + 作用在哪个参数上
        private static volatile bool _rbNeedInvalidate;     // 回调之后再刷一次功能区（菜单勾选靠它纠正）

        private static GlassParams RibbonParams()
        {
            int now = Environment.TickCount;
            if (_rbParams != null && (uint)(now - _rbTick) < 400u) return _rbParams;
            int id = 0;
            var p = null as GlassParams;
            try { p = LoadPaneParams(out id); } catch { }
            if (p == null) p = _last.Clone();
            _rbParams = p;
            _rbTick = now;
            if (id != 0) _rbId = id;
            return p;
        }

        private static void RefreshRibbon()
        {
            _rbParams = null;
            _rbTick = 0;
            try { if (_ribbon != null) _ribbon.Invalidate(); } catch { }
        }

        private static double ParamGet(GlassParams p, string key)
        {
            switch (key)
            {
                case "bezel": return p.bezel;
                case "refract": return p.refract;
                case "thickness": return p.thickness;
                case "mag": return p.mag;
                case "blur": return p.blur;
                case "dispersion": return p.dispersion;
                case "dispDepth": return p.dispDepth;
                case "edgeAngle": return p.edgeAngle;
                case "tint": return p.tint;
                case "spec": return p.spec;
                case "glowWidth": return p.glowWidth;
                case "grain": return p.grain;
                case "grainAngle": return p.grainAngle;
                case "grainScale": return p.grainScale;
                case "lightDeg": return p.lightDeg;
                case "shadow": return p.shadow;
            }
            return 0;
        }

        private static void ParamSet(GlassParams p, string key, double v)
        {
            switch (key)
            {
                case "bezel": p.bezel = v; break;
                case "refract": p.refract = v; break;
                case "thickness": p.thickness = v; break;
                case "mag": p.mag = v; break;
                case "blur": p.blur = v; break;
                case "dispersion": p.dispersion = v; break;
                case "dispDepth": p.dispDepth = v; break;
                case "edgeAngle": p.edgeAngle = v; break;
                case "tint": p.tint = v; break;
                case "spec": p.spec = v; break;
                case "glowWidth": p.glowWidth = v; break;
                case "grain": p.grain = v; break;
                case "grainAngle": p.grainAngle = v; break;
                case "grainScale": p.grainScale = v; break;
                case "lightDeg": p.lightDeg = v; break;
                case "shadow": p.shadow = v; break;
            }
        }

        /// <summary>editBox 取值：把当前玻璃（没选中就取本页第一块）的该参数显示出来。</summary>
        public string GetParamText(object control)
        {
            try
            {
                string id = Convert.ToString(((dynamic)control).Id);
                var d = DefOf(id);
                if (d == null) return "";
                var p = RibbonParams();
                return Math.Round(ParamGet(p, d.Key) / d.Scale).ToString(System.Globalization.CultureInfo.InvariantCulture);
            }
            catch { return ""; }
        }

        /// <summary>editBox 改值：回车/失焦即生效，直接改幻灯片上的那块玻璃（不新增形状）。</summary>
        public void OnParamChange(object control, string text)
        {
            SafeRun("参数", delegate
            {
                string id = Convert.ToString(((dynamic)control).Id);
                var d = DefOf(id);
                if (d == null) return;
                _lastParamId = d.Id;

                string txt = Convert.ToString(text).Trim();
                double shown;
                if (!double.TryParse(txt, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out shown))
                {
                    RefreshRibbon();      // 非法输入：把框里的字恢复成真实值
                    return;
                }

                int gid = 0;
                var p = LoadPaneParams(out gid);
                if (p == null) p = _last.Clone();

                double v = Math.Max(d.Min, Math.Min(d.Max, shown * d.Scale));
                ParamSet(p, d.Key, v);
                p.Material = "";          // 手动改过参数 → 不再是某个预设（下拉会显示"自定义"）
                LiveApply(p);             // 原地重渲染
                _rbId = gid;
                RefreshRibbon();
            });
        }

        /// <summary>每个数值框右边那一对 − / +：id 里带参数名，点哪对就调哪个参数。</summary>
        public void OnParamStep(object control)
        {
            SafeRun("微调", delegate
            {
                string cid = "";
                try { cid = Convert.ToString(((dynamic)control).Id); } catch { }
                int dir;
                string key;
                if (cid.StartsWith("LGMinus_", StringComparison.Ordinal)) { dir = -1; key = cid.Substring(8); }
                else if (cid.StartsWith("LGPlus_", StringComparison.Ordinal)) { dir = 1; key = cid.Substring(7); }
                else return;
                StepCore(key, dir, (Control.ModifierKeys & Keys.Control) != 0);
            });
        }

        private static string StepCore(string key, int dir, bool big)
        {
            PDef d = null;
            foreach (var x in PDefs) if (x.Key == key) { d = x; break; }
            if (d == null) return "没有这项参数";
            if (big) dir *= 10;

            int gid = 0;
            var p = LoadPaneParams(out gid);
            if (p == null) p = _last.Clone();

            double shown = Math.Round(ParamGet(p, d.Key) / d.Scale);
            double lo = Math.Round(d.Min / d.Scale), hi = Math.Round(d.Max / d.Scale);
            shown = Math.Max(lo, Math.Min(hi, shown + dir * d.Step));
            ParamSet(p, d.Key, shown * d.Scale);
            p.Material = "";
            LiveApply(p);
            _rbId = gid;
            _lastParamId = d.Id;
            RefreshRibbon();
            return d.Label + " = " + shown;
        }

        /// <summary>给自动化测试用：等价于点某个参数右边的 − / +。</summary>
        public string StepWithApp(object app, string key, int dir)
        {
            _app = app;
            return StepCore(key, dir, false);
        }

        /// <summary>旧测试接口：按最后动过的那个参数微调。</summary>
        public string NudgeWithApp(object app, string controlId)
        {
            _app = app;
            var d = DefOf(_lastParamId) ?? PDefs[0];
            int dir = (controlId != null && controlId.EndsWith("Minus", StringComparison.Ordinal)) ? -1 : 1;
            return StepCore(d.Key, dir, false);
        }

        /* ---------------- 预设材质下拉（带勾选） ---------------- */
        internal static readonly string[] MatNames = { "标准玻璃", "磨砂玻璃", "水晶高透", "烟熏深色", "胶囊按钮", "白雾面板", "冰晶", "液态金属", "玻璃砖" };
        private const string MatCustom = "自定义";

        /// <summary>菜单里打勾：当前这块玻璃用的就是这个预设。</summary>
        public bool GetMatPressed(object control)
        {
            try
            {
                string name = MaterialNameFromControl(control);
                if (name == null) return false;
                var p = RibbonParams();
                return string.Equals(name, p.Material, StringComparison.Ordinal);
            }
            catch { return false; }
        }

        /// <summary>给自动化测试用：等价于点功能区里的某个预设。</summary>
        public string ApplyPresetWithApp(object app, string name)
        {
            _app = app;
            ApplyPreset(name);
            int n = 0;
            try { n = (int)CurrentSlide().Shapes.Count; } catch { }
            return "shapes=" + n + " last=" + _last.Material;
        }

        /// <summary>给自动化测试用：等价于在功能区某个输入框里回车。</summary>
        public string SetParamWithApp(object app, string id, string text)
        {
            _app = app;
            var d = DefOf(id);
            if (d == null) return "no def";
            double shown;
            if (!double.TryParse(Convert.ToString(text).Trim(), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out shown)) return "bad number";
            int gid = 0;
            var p = LoadPaneParams(out gid);
            if (p == null) p = _last.Clone();
            ParamSet(p, d.Key, Math.Max(d.Min, Math.Min(d.Max, shown * d.Scale)));
            p.Material = "";
            string msg = LiveApply(p);
            RefreshRibbon();
            return msg;
        }

        /// <summary>给自动化测试用：读某个参数的显示值。</summary>
        public string GetParamWithApp(object app, string id)
        {
            _app = app;
            var d = DefOf(id);
            if (d == null) return "";
            int gid = 0;
            var p = LoadPaneParams(out gid);
            if (p == null) p = _last;
            return Math.Round(ParamGet(p, d.Key) / d.Scale).ToString(System.Globalization.CultureInfo.InvariantCulture);
        }

        public void OnMatPick(object control)
        {
            SafeRun("预设材质", delegate
            {
                int i = -1;
                try { i = (int)((dynamic)control).SelectedItemIndex; } catch { }
                if (i < 0 || i >= MatNames.Length) { RefreshRibbon(); return; }   // 选到"自定义"：不改参数
                ApplyPreset(MatNames[i]);
            });
        }

        /// <summary>把预设落到"选中的东西"上：选中玻璃就换材质，选中普通形状就给它加玻璃，什么都没选就只记住。</summary>
        private static void ApplyPreset(string name)
        {
            _last = Materials.Get(name);

            dynamic slide = CurrentSlide();
            if (slide == null) { RefreshRibbon(); return; }

            var glasses = SelectedGlassShapes();
            if (glasses.Count > 0)
            {
                Rebuild(slide, glasses, _last);
                _rbId = 0;
                RefreshRibbon();
                return;
            }

            if (HasSelection())
            {
                // 选中的是普通形状：按这个材质给它加一层玻璃（不再"凭空"生成一张卡片）
                try { ApplyToSelection(); } catch (Exception ex) { Log("preset apply " + ex.Message); }
            }
            _rbId = 0;
            RefreshRibbon();
        }

        /// <summary>只认真正选中的玻璃（不退回整页）。</summary>
        internal static List<dynamic> SelectedGlassShapes()
        {
            var list = new List<dynamic>();
            try
            {
                dynamic sel = _app.ActiveWindow.Selection;
                int type = (int)sel.Type;
                if (type != 2 && type != 3) return list;
                dynamic rng = sel.ShapeRange;
                for (int i = 1; i <= (int)rng.Count; i++)
                {
                    dynamic s = rng[i];
                    if (IsGlass(s)) list.Add(s);
                }
                if (list.Count == 0)
                {
                    // 选中的是普通形状 → 换成它对应的玻璃（应用玻璃后形状在上面、点得到）
                    dynamic slide = null;
                    try { slide = _app.ActiveWindow.View.Slide; } catch { }
                    for (int i = 1; slide != null && i <= (int)rng.Count; i++)
                    {
                        dynamic s = rng[i];
                        if (IsGlass(s)) continue;
                        int sid = 0; try { sid = (int)s.Id; } catch { }
                        if (sid == 0) continue;
                        dynamic g = TopGlassOfTarget(slide, sid);
                        if (g != null) list.Add(g);
                    }
                }
            }
            catch { }
            return list;
        }

        internal static bool HasSelection()
        {
            try
            {
                dynamic sel = _app.ActiveWindow.Selection;
                int type = (int)sel.Type;
                if (type != 2 && type != 3) return false;
                return (int)sel.ShapeRange.Count > 0;
            }
            catch { return false; }
        }


        /// <summary>toggleButton 的 onAction 必须带第二个参数（新的按下状态），否则 Office 绑不上、根本不会调用。</summary>
        public void OnMaterial(object control, bool pressed)
        {
            SafeRun("材质", delegate
            {
                string name = MaterialNameFromControl(control);
                Log("OnMaterial id=" + SafeId(control) + " name=" + (name ?? "(null)"));
                if (name == null) { RefreshRibbon(); return; }
                // 统一走 ApplyPreset：选中玻璃→原地换材质；选中普通形状→直接给它加玻璃；没选→只记住
                ApplyPreset(name);
                // 菜单里的勾由 getPressed 决定，必须等回调结束再刷一次，
                // 否则 PowerPoint 会把"刚点的那一项"按它自己的开关状态画上勾，看起来能多选/能取消。
                _rbNeedInvalidate = true;
            });
        }

        /// <summary>功能区和状态栏的真实高度（像素），用来把侧栏贴在编辑区上下沿。</summary>
        internal static int RibbonHeight()
        {
            try { dynamic cb = _app.CommandBars["Ribbon"]; return (int)cb.Height; } catch { }
            return 0;
        }

        internal static int StatusBarHeight()
        {
            try { dynamic cb = _app.CommandBars["Status Bar"]; return (int)cb.Height; } catch { }
            return 0;
        }

        /* ---------------- 参数面板：优先 PowerPoint 原生 CustomTaskPane，无工厂时降级 PaneForm ---------------- */
        private static dynamic _ribbon;
        private static ICTPFactory _ctpFactory;
        private static _CustomTaskPane _ctp;
        private static ParamPane _ctpControl;
        private static PaneForm _paneForm;
        private static Form _paneHolder;
        private static bool _paneOwned;

        public void CTPFactoryAvailable(ICTPFactory CTPFactoryInst)
        {
            _ctpFactory = CTPFactoryInst;
            Log("CTPFactoryAvailable ready");
        }

        public void OnRibbonLoad(object ribbon)
        {
            _ribbon = ribbon;
            Log("ribbon loaded");
        }

        public bool GetPanePressed(object control)
        {
            return IsPaneCurrentlyVisible();
        }

        public void OnTogglePane(object control, bool pressed)
        {
            SafeRun("参数面板", delegate
            {
                if (pressed) ShowPane();
                else HidePane();
                RefreshRibbon();
            });
        }

        public void OnShowPane(object control)
        {
            SafeRun("参数面板", delegate
            {
                ShowPane();
                RefreshRibbon();
            });
        }

        internal static bool IsPaneCurrentlyVisible()
        {
            try { if (_ctp != null) return (bool)_ctp.Visible; } catch { }
            try { if (_paneForm != null && !_paneForm.IsDisposed) return _paneForm.PaneVisible; } catch { }
            return false;
        }

        internal static void NotifyPaneReload()
        {
            try
            {
                if (_ctp != null && _ctpControl != null && !_ctpControl.IsDisposed && IsPaneCurrentlyVisible())
                {
                    if (_ctpControl.IsHandleCreated)
                        _ctpControl.BeginInvoke(new Action(() => { try { if (!_ctpControl.IsDisposed) _ctpControl.Reload(); } catch { } }));
                    else
                        _ctpControl.Reload();
                }
            }
            catch { }
            try
            {
                if (_paneForm != null && !_paneForm.IsDisposed && _paneForm.PaneVisible)
                {
                    if (_paneForm.IsHandleCreated)
                        _paneForm.BeginInvoke(new Action(() => { try { if (!_paneForm.IsDisposed && _paneForm.PaneVisible) _paneForm.Reload(); } catch { } }));
                    else
                        _paneForm.Reload();
                }
            }
            catch { }
        }

        internal static void TogglePane()
        {
            if (IsPaneCurrentlyVisible()) HidePane();
            else ShowPane();
        }

        /* ---- 窗口枚举（找 PowerPoint 的右侧停靠条） ---- */
        [DllImport("user32.dll")]
        private static extern bool EnumChildWindows(IntPtr parent, EnumProc cb, IntPtr l);
        private delegate bool EnumProc(IntPtr h, IntPtr l);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetClassName(IntPtr h, StringBuilder s, int n);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
        [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr h);
        [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr h, out RECT r);
        [DllImport("user32.dll")] private static extern bool GetClientRect(IntPtr h, out RECT r);

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT { public int L, T, R, B; }

        private static string ClsName(IntPtr h)
        {
            var sb = new StringBuilder(128);
            GetClassName(h, sb, 128);
            return sb.ToString();
        }

        private static string WndText(IntPtr h)
        {
            var sb = new StringBuilder(128);
            GetWindowText(h, sb, 128);
            return sb.ToString();
        }

        /// <summary>PowerPoint 右侧停靠条里那个 MsoCommandBar（任务窗格的本体）。</summary>
        internal static IntPtr FindDockBar()
        {
            IntPtr root = PaneForm.PptHwnd();
            if (root == IntPtr.Zero) return IntPtr.Zero;

            RECT wr;
            if (!GetWindowRect(root, out wr)) wr = new RECT();

            // 右侧停靠区里可能同时堆着好几条 MsoCommandBar（选择窗格、动画窗格…），
            // 优先挑"看得见且够宽"的那条；都不合格时退回第一条，总比找不到强。
            IntPtr found = IntPtr.Zero, first = IntPtr.Zero;
            EnumChildWindows(root, delegate(IntPtr h, IntPtr l)
            {
                if (!IsWindowVisible(h) || ClsName(h) != "MsoCommandBarDock") return true;

                RECT dr;
                bool ok = GetWindowRect(h, out dr);
                bool right = ok && (dr.R - dr.L) < (wr.R - wr.L) / 2 && (dr.B - dr.T) > 200 &&
                             dr.R >= wr.R - 8;
                if (WndText(h) != "MsoDockRight" && !right) return true;

                EnumChildWindows(h, delegate(IntPtr c, IntPtr l2)
                {
                    if (!IsWindowVisible(c) || ClsName(c) != "MsoCommandBar") return true;
                    if (first == IntPtr.Zero) first = c;
                    RECT cr;
                    if (!GetClientRect(c, out cr)) return true;
                    if (cr.R - cr.L >= 40 && cr.B - cr.T >= 100) { found = c; return false; }   // 够宽，就是它
                    return true;
                }, IntPtr.Zero);
                return found == IntPtr.Zero;
            }, IntPtr.Zero);
            return found != IntPtr.Zero ? found : first;
        }

        /// <summary>显示参数栏：优先使用 PowerPoint 原生 CustomTaskPane，不可用时自动降级到停靠/浮动 PaneForm。</summary>
        internal static void ShowPane()
        {
            dynamic app = _app;
            if (app == null) return;
            try
            {
                if (app.Presentations.Count == 0)
                {
                    Msg("请先打开一份演示文稿。");
                    return;
                }
            }
            catch { }

            // 1. 首选：PowerPoint 原生右侧任务窗格（与「动画窗格」「选择窗格」完全同款从右侧伸出）
            if (_ctpFactory != null)
            {
                try
                {
                    if (_ctp == null)
                    {
                        object parentWin = Type.Missing;
                        try { if (app.ActiveWindow != null) parentWin = (object)app.ActiveWindow; } catch { }
                        try
                        {
                            _ctp = _ctpFactory.CreateCTP("LiquidGlassAddin.ParamPaneHost", "设置液态玻璃", parentWin);
                        }
                        catch
                        {
                            _ctp = _ctpFactory.CreateCTP("LiquidGlassAddin.ParamPaneHost", "设置液态玻璃", Type.Missing);
                        }
                        try { _ctp.DockPosition = 2; } catch { }  // msoCTPDockPositionRight = 2
                        try { _ctp.Width = (int)Math.Round(350 * OfficeTheme.GetDpiScale()); } catch { }
                        try
                        {
                            var host = _ctp.ContentControl as ParamPaneHost;
                            _ctpControl = host != null ? host.Inner : (_ctp.ContentControl as ParamPane);
                        }
                        catch { }
                        Log("native CustomTaskPane created ctrl=" + (_ctpControl != null));
                    }
                    _ctp.Visible = true;
                    if (_ctpControl != null && !_ctpControl.IsDisposed) _ctpControl.Reload(true);
                    return;
                }
                catch (Exception ex)
                {
                    Log("native CTP failed, fallback PaneForm: " + ex);
                    try { if (_ctp != null) _ctp.Delete(); } catch { }
                    _ctp = null;
                    _ctpControl = null;
                }
            }

            // 2. 降级模式（如 pptest 独立测试或旧 COM 注册）：使用美化后的 PaneForm
            IntPtr bar = EnsureDockBar(app);

            bool dead = false;
            try { dead = _paneForm == null || _paneForm.IsDisposed || !_paneForm.Alive; } catch { dead = true; }
            if (dead)
            {
                try { if (_paneForm != null) _paneForm.Dispose(); } catch { }
                if (_paneHolder == null || _paneHolder.IsDisposed)
                {
                    _paneHolder = new Form
                    {
                        FormBorderStyle = FormBorderStyle.None,
                        ShowInTaskbar = false,
                        StartPosition = FormStartPosition.Manual,
                        Location = new Point(-32000, -32000),
                        Size = new Size(1, 1),
                        Opacity = 0,
                        Text = "LiquidGlassPaneHolder"
                    };
                    _paneHolder.Show();
                }
                _paneForm = new PaneForm { TopLevel = false, Parent = _paneHolder };
                _paneForm.Show();
            }

            bool ok = false;
            if (bar != IntPtr.Zero)
            {
                try { ok = _paneForm.Attach(bar); } catch (Exception ex) { Log("attach " + ex.Message); ok = false; }
            }
            if (!ok)
            {
                Log("dock attach failed, fallback to floating pane");
                CloseDockBar();
                _paneForm.FloatAt();
            }
            _paneWanted = true;
            _paneRetry = 0;
            _paneForm.Reload();
        }

        internal static void HidePane()
        {
            _paneWanted = false;
            _paneRetry = 0;
            try { if (_paneRetryTimer != null) { _paneRetryTimer.Stop(); _paneRetryTimer.Dispose(); } } catch { }
            _paneRetryTimer = null;
            try { if (_ctp != null) _ctp.Visible = false; } catch { }
            try { if (_paneForm != null && !_paneForm.IsDisposed) _paneForm.Detach(_paneHolder != null && !_paneHolder.IsDisposed ? _paneHolder.Handle : IntPtr.Zero); }
            catch { }
            CloseDockBar();
        }

        internal static void ClosePane()
        {
            _paneWanted = false;
            HidePane();
            try { if (_ctpControl != null) _ctpControl.StopAll(); } catch { }
            try { if (_ctp != null) _ctp.Delete(); } catch { }
            _ctp = null;
            _ctpControl = null;
            _ctpFactory = null;
            try { if (_paneForm != null) _paneForm.Dispose(); } catch { }
            _paneForm = null;
            try { if (_paneHolder != null) _paneHolder.Dispose(); } catch { }
            _paneHolder = null;
        }

        /// <summary>面板的窗口被 PowerPoint 连带销毁（停靠区被关掉）时回调。</summary>
        internal static void PaneLost(PaneForm f)
        {
            if (!ReferenceEquals(f, _paneForm)) return;
            _paneForm = null;
            _paneOwned = false;
            // 注意：千万不要在这里再调 ExecuteMso —— PowerPoint 正在拆窗格，
            // 重入会把主线程卡死（实测"应用玻璃死机"就是这么来的）。
            try { f.Shutdown(); } catch { }
            try { f.Dispose(); } catch { }

            // 窗格还在（右侧停靠区没被关），只是我们的窗口被 PowerPoint 顶掉/重建了 → 稍后自动装回去，
            // 否则用户点完「参数面板」看到的就是空荡荡的「选择窗格」。
            try
            {
                if (_paneWanted && _paneRetry < 3 && FindDockBar() != IntPtr.Zero)
                {
                    _paneRetry++;
                    Log("pane lost, re-attach #" + _paneRetry);
                    SchedulePaneRetry();
                }
                else Log("pane lost");
            }
            catch { }
        }

        private static bool _paneWanted;      // 用户点开了面板（× 关掉时置 false）
        private static int _paneRetry;        // 重建尝试次数（防死循环）
        private static System.Windows.Forms.Timer _paneRetryTimer;

        /// <summary>面板窗口被 PowerPoint 连带销毁后，隔一会儿自己装回去（只在自己那条定时器里跑，不重入 COM）。</summary>
        private static void SchedulePaneRetry()
        {
            if (_paneRetryTimer != null) return;
            _paneRetryTimer = new System.Windows.Forms.Timer { Interval = 800 };
            _paneRetryTimer.Tick += delegate
            {
                try { _paneRetryTimer.Stop(); _paneRetryTimer.Dispose(); } catch { }
                _paneRetryTimer = null;
                if (!_paneWanted || _paneForm != null) return;
                try { ShowPane(); Log("pane re-attached"); }
                catch (Exception ex) { Log("pane retry " + ex.Message); }
            };
            _paneRetryTimer.Start();
        }

        private static IntPtr EnsureDockBar(dynamic app)
        {
            IntPtr h = FindDockBar();
            if (h != IntPtr.Zero) { _paneOwned = false; return h; }

            _paneOwned = true;
            try { app.CommandBars.ExecuteMso("SelectionPane"); }
            catch (Exception ex) { Log("SelectionPane " + ex.Message); _paneOwned = false; return IntPtr.Zero; }

            // 不要 DoEvents：从功能区回调里泵消息会重入 PowerPoint 的命令处理，可能卡死
            for (int i = 0; i < 20 && h == IntPtr.Zero; i++)
            {
                System.Threading.Thread.Sleep(60);
                h = FindDockBar();
            }
            return h;
        }

        private static void CloseDockBar()
        {
            if (!_paneOwned) return;
            _paneOwned = false;
            try
            {
                dynamic app = _app;
                if (app != null) app.CommandBars.ExecuteMso("SelectionPane");
            }
            catch (Exception ex) { Log("close dock " + ex.Message); }
        }

        /* ---------------- 参数实时落到幻灯片 ---------------- */
        private class LiveJob
        {
            public int SlideId, GlassId, Seq;
            public GlassInfo Info;
            public string Png;
        }

        private static readonly object LiveLock = new object();
        private static List<LiveJob> _liveDone;
        private static int _liveSeq;
        private static volatile bool _liveBusy;
        private static int _liveAppliedSeq;

        internal static bool LiveBusy { get { return _liveBusy; } }
        internal static event Action<string> LiveApplied;

        private static void RaiseLiveApplied(string msg)
        {
            if (string.IsNullOrEmpty(msg)) return;
            var h = LiveApplied;
            if (h != null) { try { h(msg); } catch { } }
        }

        /// <summary>面板用：读当前选中玻璃的参数（没有选中就取本页第一块）。</summary>
        internal static GlassParams LoadPaneParams(out int id)
        {
            id = 0;
            try
            {
                var glasses = TargetGlasses();
                if (glasses.Count == 0)
                {
                    // 选中的是"还没加玻璃的普通形状"，或者什么都没选。
                    // 这时显示"下次应用会用的参数"，而不是页面上第一块玻璃的 ——
                    // 否则数值框里是别人的值，一改就改到了前一块玻璃上。
                    return _last == null ? null : _last.Clone();
                }
                dynamic g = glasses[0];
                var info = ReadInfo(g);
                if (info == null) return null;
                id = (int)g.Id;
                return info.Params;
            }
            catch { return null; }
        }

        /// <summary>判断形状是否是本插件生成的动画视频（anim）或透明接棒图（anim_hold）。</summary>
        internal static bool IsAnimVideo(dynamic shape)
        {
            try { return Convert.ToString(shape.Tags["LG_Kind"]) == "anim"; }
            catch { return false; }
        }

        internal static bool IsAnimHold(dynamic shape)
        {
            try { return Convert.ToString(shape.Tags["LG_Kind"]) == "anim_hold"; }
            catch { return false; }
        }

        internal static bool IsTransVideo(dynamic shape)
        {
            try { return Convert.ToString(shape.Tags["LG_Kind"]) == "trans"; }
            catch { return false; }
        }

        internal static bool IsAnimArtifact(dynamic shape)
        {
            try
            {
                string k = Convert.ToString(shape.Tags["LG_Kind"]);
                return k == "anim" || k == "anim_hold" || k == "trans";
            }
            catch { return false; }
        }

        private static bool HasLiveAnimGroup(dynamic slide, string groupId)
        {
            if (slide == null || string.IsNullOrEmpty(groupId)) return false;
            try
            {
                dynamic shapes = slide.Shapes;
                for (int i = 1; i <= (int)shapes.Count; i++)
                {
                    dynamic s = shapes[i];
                    if (!IsAnimVideo(s)) continue;
                    if (Convert.ToString(s.Tags["LG_AnimGroupId"]) == groupId) return true;
                }
            }
            catch { }
            return false;
        }

        internal static dynamic GlassOfAnimVideo(dynamic slide, dynamic video)
        {
            if (slide == null || video == null) return null;
            try
            {
                string gidStr = Convert.ToString(video.Tags["LG_AnimGlassId"]);
                int gid;
                if (!string.IsNullOrEmpty(gidStr) && int.TryParse(gidStr, out gid) && gid > 0)
                {
                    dynamic g = FindShapeById(slide, gid);
                    if (g != null && IsGlass(g)) return g;
                }
                string csv = "";
                try { csv = Convert.ToString(video.Tags["LG_AnimGlassIds"]); } catch { }
                if (!string.IsNullOrEmpty(csv))
                {
                    foreach (var part in csv.Split(','))
                    {
                        int id2;
                        if (int.TryParse(part.Trim(), out id2) && id2 > 0)
                        {
                            dynamic g2 = FindShapeById(slide, id2);
                            if (g2 != null && IsGlass(g2)) return g2;
                        }
                    }
                }
                string tidStr = Convert.ToString(video.Tags["LG_AnimTargetId"]);
                int tid;
                if (!string.IsNullOrEmpty(tidStr) && int.TryParse(tidStr, out tid) && tid > 0)
                {
                    dynamic shapes = slide.Shapes;
                    for (int i = 1; i <= (int)shapes.Count; i++)
                    {
                        dynamic s = shapes[i];
                        if (!IsGlass(s)) continue;
                        var inf = ReadInfo(s);
                        if (inf != null && inf.TargetId == tid) return s;
                    }
                }
            }
            catch { }
            return null;
        }

        /// <summary>只认真正被选中的玻璃（支持选中玻璃、选中目标形状、或选中已录制的动画视频）。</summary>
        internal static dynamic FirstSelectedGlass()
        {
            try
            {
                dynamic sel = _app.ActiveWindow.Selection;
                int type = (int)sel.Type;
                if (type != 2 && type != 3) return null;
                dynamic slide = null;
                try { slide = _app.ActiveWindow.View.Slide; } catch { }
                dynamic rng = sel.ShapeRange;
                for (int i = 1; i <= (int)rng.Count; i++)
                {
                    dynamic s = rng[i];
                    if (IsGlass(s)) return s;
                    if (IsAnimVideo(s) && slide != null)
                    {
                        dynamic ag = GlassOfAnimVideo(slide, s);
                        if (ag != null) return ag;
                    }
                }
                if (slide == null) return null;
                for (int i = 1; i <= (int)rng.Count; i++)
                {
                    dynamic s = rng[i];
                    if (IsGlass(s) || IsAnimVideo(s)) continue;
                    int sid = 0; try { sid = (int)s.Id; } catch { }
                    if (sid == 0) continue;
                    dynamic g = TopGlassOfTarget(slide, sid);
                    if (g != null) return g;
                }
            }
            catch { }
            return null;
        }

        /// <summary>重新截背景并整页重做（面板上的「重截背景」）。</summary>
        internal static void UpdateCurrent()
        {
            if (Busy) return;
            Busy = true;
            try
            {
                dynamic slide = CurrentSlide();
                if (slide == null) return;
                var glasses = GlassShapes(slide, true);
                if (glasses.Count == 0) glasses = GlassShapes(slide, false);
                if (glasses.Count == 0) return;
                Rebuild(slide, glasses, null);
                RefreshRibbon();
            }
            finally { Busy = false; }
        }

        /// <summary>把参数写进 Tag，并在后台用内存缓存背景高速重渲染；主线程原地换图且保持选区。</summary>
        internal static string LiveApply(GlassParams p)
        {
            _last = p.Clone();

            dynamic slide = CurrentSlide();
            if (slide == null) return "没有打开的幻灯片";

            var glasses = TargetGlasses();
            if (glasses.Count == 0)
            {
                var all = GlassShapes(slide, false);
                if (all.Count == 0) return "本页还没有玻璃，应用时生效";
                if (HasSelection()) return "选中对象还没有玻璃，点「应用玻璃」生效";
                if (all.Count > 1) return "未选中玻璃（本页有 " + all.Count + " 块）";
                glasses = all;
            }

            dynamic pres = null;
            try { pres = _app != null ? _app.ActivePresentation : null; } catch { }
            if (pres == null) return "没有打开的演示文稿";
            double sw = (double)pres.PageSetup.SlideWidth;
            double sh = (double)pres.PageSetup.SlideHeight;
            int pxW, pxH;
            double pxPerPt = PixelScale(sw, sh, out pxW, out pxH);

            int slideId = 0;
            try { slideId = (int)slide.SlideID; } catch { }

            string cache = BgCachePath(slide);
            if (!File.Exists(cache)) return "无背景缓存，请先点「更新」";

            NativeGlassEngine.BgraSurface bgSurf = null;
            try { bgSurf = NativeGlassEngine.GetOrLoadSlideBg(cache); } catch { }
            if (bgSurf == null || bgSurf.Width != pxW || bgSurf.Height != pxH)
                return "背景缓存已过期，请点「更新」";

            int seq = ++_liveSeq;
            var jobs = new List<LiveJob>();
            foreach (var g in glasses)
            {
                var info = ReadInfo(g);
                if (info == null) continue;
                try
                {
                    dynamic tgt = FindShapeById(slide, info.TargetId);
                    if (tgt != null)
                    {
                        double nr; int nsc;
                        if (TryGeometry(tgt, (double)tgt.Width, (double)tgt.Height, out nr, out nsc))
                        { info.RadiusPt = nr; info.ShapeCode = nsc; }
                    }
                }
                catch { }
                var q = p.Clone();
                q.Material = p.Material;
                info.Params = q;
                WriteInfo(g, info);
                jobs.Add(new LiveJob { SlideId = slideId, GlassId = (int)g.Id, Seq = seq, Info = info });
            }
            if (jobs.Count == 0) return "没有可更新的玻璃";

            _liveBusy = true;
            System.Threading.Tasks.Task.Run(() =>
            {
                try
                {
                    foreach (var j in jobs)
                    {
                        try { j.Png = RenderLive(bgSurf, j, pxPerPt, pxW, pxH); }
                        catch (Exception ex) { Log("live render " + ex.Message); }
                    }
                }
                finally
                {
                    List<LiveJob> dropped = null;
                    lock (LiveLock)
                    {
                        dropped = _liveDone;
                        _liveDone = jobs;
                    }
                    if (dropped != null)
                    {
                        foreach (var dj in dropped) { try { if (dj.Png != null) File.Delete(dj.Png); } catch { } }
                    }
                    _liveBusy = false;
                }
            });
            return "渲染中…";
        }

        /// <summary>主线程调用：用新渲染的图替换原图片（同位置、同 Z 序、保持选区）。</summary>
        internal static string PumpLive()
        {
            List<LiveJob> jobs;
            lock (LiveLock) { jobs = _liveDone; _liveDone = null; }
            if (jobs == null || jobs.Count == 0) return null;
            if (jobs[0].Seq < _liveAppliedSeq)
            {
                foreach (var j in jobs) { try { if (j.Png != null) File.Delete(j.Png); } catch { } }
                return null;
            }
            _liveAppliedSeq = jobs[0].Seq;

            dynamic slide = CurrentSlide();
            if (slide == null)
            {
                foreach (var j in jobs) { try { if (j.Png != null) File.Delete(j.Png); } catch { } }
                return null;
            }

            int curSlideId = 0;
            try { curSlideId = (int)slide.SlideID; } catch { }
            var origSel = CaptureSelectedShapeIds();
            var replacedMap = new Dictionary<int, int>();

            int n = 0;
            foreach (var j in jobs)
            {
                if (j.Png == null || !File.Exists(j.Png)) continue;

                if (j.SlideId != 0 && curSlideId != 0 && j.SlideId != curSlideId)
                {
                    try { File.Delete(j.Png); } catch { }
                    continue;
                }

                dynamic g = FindShapeById(slide, j.GlassId);
                if (g == null || !IsGlass(g)) { try { File.Delete(j.Png); } catch { } continue; }

                bool keptPng = false;
                try
                {
                    int oldZ = 1;
                    try { oldZ = (int)g.ZOrderPosition; } catch { }
                    bool wasHiddenAnim = false;
                    string animVidId = "", animSpec = "", animGrp = "";
                    try
                    {
                        animVidId = Convert.ToString(g.Tags["LG_AnimVideoId"]);
                        animSpec = Convert.ToString(g.Tags["LG_AnimSpec"]);
                        animGrp = Convert.ToString(g.Tags["LG_AnimGroupId"]);
                        wasHiddenAnim = ((int)g.Visible == 0) && !string.IsNullOrEmpty(animVidId);
                    }
                    catch { }
                    string oldPng = null;
                    try { var oi = ReadInfo(g); if (oi != null) oldPng = oi.Png; } catch { }

                    var fi = j.Info;
                    double l = fi.Left - fi.PadL, t = fi.Top - fi.PadT;
                    double w = fi.Width + fi.PadL + fi.PadR, h = fi.Height + fi.PadT + fi.PadB;
                    if (w < 1 || h < 1) { l = (double)g.Left; t = (double)g.Top; w = (double)g.Width; h = (double)g.Height; }

                    string oldOriginId = null;
                    try { oldOriginId = Convert.ToString(g.Tags["LG_OriginId"]); } catch { }

                    dynamic pic = slide.Shapes.AddPicture(j.Png, 0, -1, l, t, w, h);
                    try { pic.LockAspectRatio = 0; } catch { }
                    pic.Name = "LiquidGlass";
                    j.Info.Png = j.Png;
                    try { WriteInfo(pic, j.Info); } catch (Exception ex) { Log("live tag " + ex.Message); }
                    if (!string.IsNullOrEmpty(oldOriginId)) { try { pic.Tags.Add("LG_OriginId", oldOriginId); } catch { } }
                    // 同步最新参数到目标形状 Tag，确保复制粘贴后沿用最新效果
                    if (j.Info != null && j.Info.TargetId != 0 && j.Info.Params != null)
                    {
                        try
                        {
                            dynamic tsh = FindShapeById(slide, j.Info.TargetId);
                            if (tsh != null) tsh.Tags.Add("LG_Params", Json.Write(j.Info.Params.ToDict()));
                        }
                        catch { }
                    }
                    if (wasHiddenAnim)
                    {
                        try
                        {
                            int newPid = (int)pic.Id;
                            string oldPidStr = j.GlassId.ToString();
                            string newPidStr = newPid.ToString();
                            pic.Visible = 0;
                            pic.Tags.Add("LG_AnimVideoId", animVidId);
                            if (!string.IsNullOrEmpty(animGrp)) pic.Tags.Add("LG_AnimGroupId", animGrp);
                            if (!string.IsNullOrEmpty(animSpec)) pic.Tags.Add("LG_AnimSpec", animSpec);
                            // 同步回写同组所有视频和透明接棒图的 LG_AnimGlassId 与 LG_AnimGlassIds，杜绝多段调参后断链！
                            dynamic allSh = slide.Shapes;
                            for (int si = 1; si <= (int)allSh.Count; si++)
                            {
                                dynamic vsh = allSh[si];
                                if (!IsAnimArtifact(vsh)) continue;
                                bool match = (!string.IsNullOrEmpty(animGrp) && Convert.ToString(vsh.Tags["LG_AnimGroupId"]) == animGrp);
                                if (!match)
                                {
                                    int vid0;
                                    if (int.TryParse(animVidId, out vid0) && (int)vsh.Id == vid0) match = true;
                                }
                                if (!match) continue;
                                if (Convert.ToString(vsh.Tags["LG_AnimGlassId"]) == oldPidStr)
                                    vsh.Tags.Add("LG_AnimGlassId", newPidStr);
                                string csv = "";
                                try { csv = Convert.ToString(vsh.Tags["LG_AnimGlassIds"]); } catch { }
                                if (!string.IsNullOrEmpty(csv))
                                {
                                    var parts = csv.Split(',');
                                    for (int pi = 0; pi < parts.Length; pi++)
                                        if (parts[pi].Trim() == oldPidStr) parts[pi] = newPidStr;
                                    vsh.Tags.Add("LG_AnimGlassIds", string.Join(",", parts));
                                }
                            }
                        }
                        catch { }
                    }
                    keptPng = true;

                    SetZ(pic, oldZ);

                    try { int newPid = (int)pic.Id; if (newPid != 0 && !wasHiddenAnim) replacedMap[j.GlassId] = newPid; } catch { }
                    try { g.Delete(); } catch { }
                    CleanupOldWorkFile(oldPng);
                    n++;
                }
                catch (Exception ex) { Log("live swap " + ex.Message); }
                finally
                {
                    if (!keptPng) { try { File.Delete(j.Png); } catch { } }
                }
            }
            RestoreSelectionMapped(slide, origSel, replacedMap);
            string msg = n > 0 ? ("已更新 " + n + " 块玻璃") : null;
            if (msg != null)
            {
                RefreshRibbon();
                RaiseLiveApplied(msg);
            }
            return msg;
        }

        /// <summary>快速检测渲染产物是否包含非透明像素（LockBits 指针扫描，50× 加速）。</summary>
        private static unsafe bool HasInk(byte[] png)
        {
            try
            {
                using (var ms = new MemoryStream(png))
                using (var bmp = new Bitmap(ms))
                {
                    int w = bmp.Width, h = bmp.Height;
                    int step = Math.Max(1, Math.Min(w, h) / 64);
                    var data = bmp.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
                    try
                    {
                        byte* scan = (byte*)data.Scan0;
                        int stride = data.Stride;
                        for (int y = 0; y < h; y += step)
                        {
                            byte* row = scan + (long)y * stride;
                            for (int x = 0; x < w; x += step)
                                if (row[x * 4 + 3] > 8) return true;
                        }
                    }
                    finally { bmp.UnlockBits(data); }
                }
            }
            catch { return true; }
            return false;
        }

        /// <summary>按玻璃当前占的形状矩形从内存背景直接重渲染（纯后台、零磁盘 JPG）。</summary>
        private static string RenderLive(NativeGlassEngine.BgraSurface bgSurf, LiveJob j, double pxPerPt, int pxW, int pxH)
        {
            var info = j.Info;
            var p = info.Params;
            double k = pxPerPt / 2.0;

            double mPt = MarginPx(p, k) / pxPerPt;
            int x0 = (int)Math.Round((info.Left - mPt) * pxPerPt);
            int y0 = (int)Math.Round((info.Top - mPt) * pxPerPt);
            int x1 = (int)Math.Round((info.Left + info.Width + mPt) * pxPerPt);
            int y1 = (int)Math.Round((info.Top + info.Height + mPt) * pxPerPt);
            x0 = Math.Max(0, x0); y0 = Math.Max(0, y0);
            x1 = Math.Min(pxW, x1); y1 = Math.Min(pxH, y1);
            int cw = x1 - x0, ch = y1 - y0;
            if (cw < 8 || ch < 8) return null;

            double cardW = info.Width * pxPerPt;
            double cardH = info.Height * pxPerPt;
            double cx = (info.Left + info.Width / 2.0) * pxPerPt - x0;
            double cy = (info.Top + info.Height / 2.0) * pxPerPt - y0;

            var card = BuildCardDict(p, k, cx, cy, cardW, cardH,
                info.RadiusPt < 0 ? -1 : info.RadiusPt * pxPerPt, info.ShapeCode);

            var bytes = NativeGlassEngine.RenderCroppedPng(bgSurf, x0, y0, cw, ch, card);
            if (bytes == null || bytes.Length == 0) return null;
            if (!HasInk(bytes)) { Log("live render empty " + cw + "x" + ch); return null; }
            string why;
            if (LooksBlank(bytes, out why)) { Log("live render blank: " + why); return null; }

            info.PadL = info.Left - (double)x0 / pxPerPt;
            info.PadT = info.Top - (double)y0 / pxPerPt;
            info.PadR = (double)x1 / pxPerPt - (info.Left + info.Width);
            info.PadB = (double)y1 / pxPerPt - (info.Top + info.Height);

            string outPng = Path.Combine(WorkDir, "live_" + Guid.NewGuid().ToString("N") + ".png");
            File.WriteAllBytes(outPng, bytes);
            return outPng;
        }

        private static string SafeId(object control)
        {
            try { return Convert.ToString(((dynamic)control).Id); } catch (Exception ex) { return "EX:" + ex.Message; }
        }

        private static string MaterialNameFromControl(object control)
        {
            try
            {
                dynamic c = control;
                string id = Convert.ToString(c.Id);
                if (id != null && id.StartsWith("LGMat_"))
                {
                    int i;
                    if (int.TryParse(id.Substring(6), out i) && i >= 0 && i < MatNames.Length)
                        return MatNames[i];
                }
                string label = Convert.ToString(c.Label);
                if (Materials.All.ContainsKey(label)) return label;
            }
            catch { }
            return null;
        }

        private static void ApplyToSelection()
        {
            dynamic app = _app;
            if (app == null || app.Presentations.Count == 0)
            {
                Msg("请先打开一份演示文稿。");
                return;
            }

            dynamic slide = CurrentSlide();
            if (slide == null)
            {
                Msg("请切到普通视图，并停在要加玻璃的那一页。");
                return;
            }

            dynamic pres = app.ActivePresentation;
            double sw = (double)pres.PageSetup.SlideWidth;
            double sh = (double)pres.PageSetup.SlideHeight;

            var targets = SelectedShapes(app);
            if (targets.Count == 0)
            {
                // 选中的是玻璃本身（或玻璃上面那个形状解析出来的玻璃）→ 重做它对应的形状，
                // 不要因为"没有普通形状被选中"就凭空插一张默认卡片。
                foreach (var g in TargetGlasses())
                {
                    var gi = ReadInfo(g);
                    if (gi == null || gi.TargetId == 0) continue;
                    dynamic t = FindShapeById(slide, gi.TargetId);
                    if (t != null) targets.Add(t);
                }
            }
            var cards = new List<Card>();

            if (targets.Count == 0)
            {
                // 没选中：插入一张默认卡片
                double w = sw * 0.46, h = sh * 0.30;
                cards.Add(new Card
                {
                    Shape = null,
                    Left = (sw - w) / 2, Top = (sh - h) / 2, Width = w, Height = h,
                    P = _last.Clone(), RadiusPt = -1
                });
            }
            else
            {
                foreach (var t in targets)
                {
                    double l = 0, tp = 0, w = 0, h = 0;
                    try
                    {
                        l = (double)t.Left; tp = (double)t.Top;
                        w = (double)t.Width; h = (double)t.Height;
                    }
                    catch { continue; }
                    if (w < 2 || h < 2) continue;
                    double rr; int sc;
                    ReadGeometry(t, w, h, out rr, out sc);
                    cards.Add(new Card
                    {
                        Shape = t, Left = l, Top = tp, Width = w, Height = h, P = _last.Clone(),
                        RadiusPt = rr, ShapeCode = sc
                    });
                }
            }

            if (cards.Count == 0)
            {
                Msg("选中的对象没有可用的尺寸。");
                return;
            }

            Cursor prev = Cursor.Current;
            Cursor.Current = Cursors.WaitCursor;
            try
            {
                // 同一个形状重复应用时，先清掉旧玻璃（并保住最早的填充状态）
                var carry = new Dictionary<int, object>();
                foreach (var c in cards)
                {
                    if (c.Shape == null) continue;
                    int id = (int)c.Shape.Id;
                    foreach (var g in GlassShapesOfTarget(slide, id))
                    {
                        var old = ReadInfo(g);
                        if (old != null && old.Fill != null && !carry.ContainsKey(id)) carry[id] = old.Fill;
                        try { g.Delete(); } catch { }
                    }
                }
                BuildGlass(slide, cards, sw, sh, false, carry);
            }
            finally { Cursor.Current = prev; }

            // 截图时必须把目标形状 Visible=0，选区就丢了；这里把刚做好的玻璃选中。
            // 不选的话面板只能退回"页面上第一块玻璃"，也就是用户说的"一直默认选中前一块"。
            // 再点一次「应用玻璃」也不会多插卡片：上面已经把"选中玻璃"解析成它对应的形状。
            SelectBuilt(slide);
            RefreshRibbon();
            NotifyPaneReload();
        }

        /// <summary>渲染并插入玻璃。existing=true 时替换已有的玻璃图片。</summary>
        private static void BuildGlass(dynamic slide, List<Card> cards, double sw, double sh, bool existing)
        {
            BuildGlass(slide, cards, sw, sh, existing, null, null, null);
        }

        private static void BuildGlass(dynamic slide, List<Card> cards, double sw, double sh, bool existing, Dictionary<int, object> carryFill)
        {
            BuildGlass(slide, cards, sw, sh, existing, carryFill, null, null);
        }

        /// <summary>bgOverride 非空时用缓存的背景图；oldsToDelete 非空时仅在新图验明有效后才删除对应旧玻璃。</summary>
        private static readonly List<int> _builtIds = new List<int>();
        private static readonly Dictionary<int, int> _lastReplacedIds = new Dictionary<int, int>();
        private static int _captureBelowN;
        private static int _captureKeptGlass;

        private static void BuildGlass(dynamic slide, List<Card> cards, double sw, double sh, bool existing,
                                       Dictionary<int, object> carryFill, string bgOverride, List<dynamic> oldsToDelete)
        {
            _builtIds.Clear();
            _lastReplacedIds.Clear();
            var placed = new List<Placed>();
            var builtPics = new List<dynamic>();
            int pxW, pxH;
            double pxPerPt = PixelScale(sw, sh, out pxW, out pxH);
            var __sw = Stopwatch.StartNew();

            string bgPng;
            bool tempBgFile = false;
            if (bgOverride != null && File.Exists(bgOverride))
            {
                bgPng = bgOverride;
            }
            else
            {
                var targetIds = new HashSet<int>();
                int minZ = int.MaxValue;
                foreach (var c in cards)
                {
                    if (c.Shape == null) continue;
                    targetIds.Add((int)c.Shape.Id);
                    int cut = c.ZCut > 0 ? c.ZCut : ZOf(c.Shape);
                    if (cut > 0) minZ = Math.Min(minZ, cut);
                }
                // 把本次待替换的全部旧玻璃强制加入隐藏名单（无论其当前 Z 序是否跑偏，绝不把移动前的旧玻璃拍进新底图！）
                if (oldsToDelete != null)
                {
                    foreach (var og in oldsToDelete)
                    {
                        if (og == null) continue;
                        try
                        {
                            int ogid = (int)og.Id;
                            if (ogid != 0) targetIds.Add(ogid);
                            int ogz = ZOf(og);
                            if (ogz > 0) minZ = Math.Min(minZ, ogz);
                        }
                        catch { }
                    }
                }

                var snapshot = HideForCapture(slide, targetIds, minZ, sw, sh);
                bgPng = Path.Combine(WorkDir, "bg_" + Guid.NewGuid().ToString("N") + ".jpg");
                tempBgFile = true;
                try
                {
                    slide.Export(bgPng, "JPG", pxW, pxH);
                }
                catch (Exception ex)
                {
                    RestoreVisibility(slide, snapshot);
                    try { if (File.Exists(bgPng)) File.Delete(bgPng); } catch { }
                    throw new Exception("导出幻灯片背景失败：" + ex.Message, ex);
                }
                RestoreVisibility(slide, snapshot);
                Log("  [t] export " + __sw.ElapsedMilliseconds + "ms " + pxW + "x" + pxH);
                // 仅当本次截得的底图 100% 不含任何可见液态玻璃（_captureKeptGlass == 0）时，才写入共享缓存！
                // 避免上层叠放玻璃把下层玻璃的旧位置永久烧死在共享缓存里！
                if (_captureKeptGlass == 0)
                {
                    try
                    {
                        string cachePath = BgCachePath(slide);
                        string tmpCopy = cachePath + ".tmp";
                        File.Copy(bgPng, tmpCopy, true);
                        if (File.Exists(cachePath)) File.Delete(cachePath);
                        File.Move(tmpCopy, cachePath);
                        NativeGlassEngine.InvalidateSlideBgCache(cachePath);
                    }
                    catch { }
                }
            }

            // 背景仅解码一次到内存，随后全内存切片渲染（零临时磁盘 bg_*.jpg 读写！）
            NativeGlassEngine.BgraSurface slideBg;
            try
            {
                slideBg = NativeGlassEngine.BgraSurface.FromFile(bgPng);
            }
            finally
            {
                if (tempBgFile) { try { File.Delete(bgPng); } catch { } }
            }

            int realW = slideBg.Width, realH = slideBg.Height;
            double k = pxPerPt / 2.0;
            var pieces = new List<Piece>();
            var pieceCardIdx = new List<int>();
            for (int ci = 0; ci < cards.Count; ci++)
            {
                var c = cards[ci];
                var p = c.P;
                double m = MarginPx(p, k);
                c.MarginPx = m;

                int x0 = (int)Math.Round(c.Left * pxPerPt - m);
                int y0 = (int)Math.Round(c.Top * pxPerPt - m);
                int x1 = (int)Math.Round((c.Left + c.Width) * pxPerPt + m);
                int y1 = (int)Math.Round((c.Top + c.Height) * pxPerPt + m);
                x0 = Math.Max(0, x0); y0 = Math.Max(0, y0);
                x1 = Math.Min(realW, x1); y1 = Math.Min(realH, y1);
                int cw = x1 - x0, ch = y1 - y0;
                if (cw < 8 || ch < 8) continue;
                pieces.Add(new Piece { C = c, X = x0, Y = y0, W = cw, H = ch });
                pieceCardIdx.Add(ci);
            }
            if (pieces.Count == 0) return;

            var jobs = new List<Browser.Job>(pieces.Count);
            foreach (var it in pieces)
            {
                var c = it.C;
                double cardW = c.Width * pxPerPt, cardH = c.Height * pxPerPt;
                double cx = (c.Left + c.Width / 2) * pxPerPt - it.X;
                double cy = (c.Top + c.Height / 2) * pxPerPt - it.Y;
                double radiusPx = c.RadiusPt < 0 ? -1 : c.RadiusPt * pxPerPt;
                jobs.Add(new Browser.Job
                {
                    W = it.W, H = it.H,
                    BgSurface = slideBg.Crop(it.X, it.Y, it.W, it.H),
                    Card = BuildCardDict(c.P, k, cx, cy, cardW, cardH, radiusPx, c.ShapeCode)
                });
            }
            Log("  [t] crop " + __sw.ElapsedMilliseconds + "ms");

            var shots = Renderer.RenderMany(jobs);
            Log("  [t] render " + __sw.ElapsedMilliseconds + "ms x" + shots.Count);

            for (int i = 0; i < pieces.Count; i++)
            {
                var it = pieces[i];
                var c = it.C;
                if (i >= shots.Count || shots[i] == null) continue;

                string why;
                if (LooksBlank(shots[i], out why))
                {
                    Log("render 输出异常（" + why + "），跳过这张，保留旧玻璃 id=" +
                        (c.Shape != null ? (int)c.Shape.Id : 0));
                    continue;
                }

                string piece = Path.Combine(WorkDir, "glass_" + Guid.NewGuid().ToString("N") + ".png");
                File.WriteAllBytes(piece, shots[i]);

                double leftPt = (double)it.X / pxPerPt;
                double topPt = (double)it.Y / pxPerPt;
                double wPt = (double)it.W / pxPerPt;
                double hPt = (double)it.H / pxPerPt;

                dynamic pic;
                try
                {
                    pic = slide.Shapes.AddPicture(piece, 0, -1, leftPt, topPt, wPt, hPt);
                    try { pic.LockAspectRatio = 0; } catch { }
                }
                catch (Exception ex)
                {
                    Log("AddPicture 失败，保留旧玻璃：" + ex.Message);
                    try { File.Delete(piece); } catch { }
                    continue;
                }

                // 在删旧玻璃前先缓存目标 Id 与初始填充状态，防止 c.Shape 意外撞号或被删导致读 Id 报错
                int cardTid = 0;
                if (c.Shape != null)
                {
                    try { cardTid = (int)c.Shape.Id; } catch { cardTid = 0; }
                }
                int curSlideIdBg = 0;
                try { curSlideIdBg = (int)slide.SlideID; } catch { }
                object fillState = null;
                if (cardTid != 0 && carryFill != null && carryFill.ContainsKey(cardTid))
                    fillState = carryFill[cardTid];
                if (fillState == null && cardTid != 0)
                    fillState = FillState(c.Shape);

                // 新图插入成功后，才安全删除对应旧玻璃并清理旧临时文件
                int origIdx = pieceCardIdx[i];
                int oldGId = 0;
                if (oldsToDelete != null && origIdx < oldsToDelete.Count && oldsToDelete[origIdx] != null)
                {
                    dynamic oldG = oldsToDelete[origIdx];
                    try { oldGId = (int)oldG.Id; } catch { }
                    if (oldGId == 0 || oldGId != cardTid)
                    {
                        string oldPng = null;
                        try { var oi = ReadInfo(oldG); if (oi != null) oldPng = oi.Png; } catch { }
                        try { oldG.Delete(); } catch { }
                        CleanupOldWorkFile(oldPng);
                    }
                }

                pic.Name = "LiquidGlass";
                builtPics.Add(pic);
                int newPicId = 0;
                try { newPicId = (int)pic.Id; if (newPicId != 0) _builtIds.Add(newPicId); } catch { }
                if (oldGId != 0 && newPicId != 0 && oldGId != cardTid)
                    _lastReplacedIds[oldGId] = newPicId;
                if (cardTid != 0)
                {
                    placed.Add(new Placed { Pic = pic, Target = c.Shape, Cut = c.ZCut > 0 ? c.ZCut : ZOf(c.Shape) });
                }
                else SendBehindText(slide, pic, sw, sh);

                var info = new Dictionary<string, object>
                {
                    {"m", c.P.Material},
                    {"p", c.P.ToDict()},
                    {"tid", cardTid},
                    {"sid", curSlideIdBg},
                    {"rect", new double[] { c.Left, c.Top, c.Width, c.Height }},
                    {"mg", c.MarginPx / pxPerPt},
                    {"rr", c.RadiusPt},
                    {"sh", c.ShapeCode},
                    {"bn", bgOverride == null ? _captureBelowN : -1},
                    {"pad", new double[] {
                        c.Left - leftPt, c.Top - topPt,
                        (leftPt + wPt) - (c.Left + c.Width), (topPt + hPt) - (c.Top + c.Height) }},
                    {"png", piece},
                    {"fill", fillState}
                };
                pic.Tags.Add("LG_Kind", "glass");
                pic.Tags.Add("LG_Data", Json.Write(info));

                if (cardTid != 0)
                {
                    if (!existing) ApplyTargetLook(c.Shape);
                    try
                    {
                        c.Shape.Tags.Add("LG_Applied", "1");
                        c.Shape.Tags.Add("LG_OwnerKey", curSlideIdBg + ":" + cardTid);
                        c.Shape.Tags.Add("LG_Params", Json.Write(c.P.ToDict()));
                        if (!existing) c.Shape.Tags.Add("LG_Fill", Json.Write(fillState));
                        try
                        {
                            string oid = Convert.ToString(c.Shape.Tags["LG_OriginId"]);
                            if (string.IsNullOrEmpty(oid))
                            {
                                oid = Guid.NewGuid().ToString("N");
                                c.Shape.Tags.Add("LG_OriginId", oid);
                            }
                            pic.Tags.Add("LG_OriginId", oid);
                        }
                        catch { }
                    }
                    catch { }
                }
            }

            placed.Sort((a, b) => a.Cut.CompareTo(b.Cut));
            foreach (var pl in placed)
            {
                SetZ(pl.Pic, pl.Cut);
            }

            if (bgOverride == null)
            {
                try
                {
                    foreach (var pic in builtPics)
                    {
                        var inf = ReadInfo(pic);
                        if (inf == null) continue;
                        inf.BgN = CountBelow(slide, ZOf(pic), inf.TargetId);
                        inf.BgSig = BackdropSig(slide, ZOf(pic), inf.TargetId);
                        inf.ZGlass = ZOf(pic);
                        dynamic tgt = inf.TargetId != 0 ? FindShapeById(slide, inf.TargetId) : null;
                        inf.ZTarget = tgt != null ? ZOf(tgt) : 0;
                        inf.ZOff = inf.ZTarget > 0 ? inf.ZGlass - inf.ZTarget : -1;
                        WriteInfo(pic, inf);
                    }
                }
                catch (Exception ex) { Log("bn recompute " + ex.Message); }
            }

            Log("  [t] insert " + __sw.ElapsedMilliseconds + "ms");
        }

        /// <summary>
        /// 背景签名：玻璃下面那些形状的 id + 位置尺寸的哈希。
        /// 只数个数是不够的 —— 挪动/缩放背景图、挪动装饰形状时个数不变，
        /// 但折进去的画面已经完全变了，必须重截（用户："移动背景时玻璃的底不变"）。
        /// </summary>
        private static long BackdropSig(dynamic slide, int glassZ, int ownTargetId)
        {
            // 始终限制在 50 位正整数（< 2^53），彻底杜绝 JSON/double 序列化丢低位精度导致的无限循环重截！
            const long MASK = 0x0003FFFFFFFFFFFFL;
            long h = 17;
            try
            {
                try
                {
                    int fmb = 0; try { fmb = (int)slide.FollowMasterBackground; } catch { }
                    int bft = 0; try { bft = (int)slide.Background.Fill.Type; } catch { }
                    int bfc = 0; try { bfc = (int)slide.Background.Fill.ForeColor.RGB; } catch { }
                    h = unchecked((h * 31 + fmb) & MASK);
                    h = unchecked((h * 31 + bft) & MASK);
                    h = unchecked((h * 31 + bfc) & MASK);
                }
                catch { }
                dynamic shapes = slide.Shapes;
                int z = Math.Min(glassZ - 1, (int)shapes.Count);
                for (int i = 1; i <= z; i++)
                {
                    dynamic s = shapes[i];
                    if (IsGlass(s) || IsAnimArtifact(s)) continue;
                    int id = 0; try { id = (int)s.Id; } catch { }
                    if (ownTargetId != 0 && id == ownTargetId) continue;
                    int fv = 0, ft = 0, fc = 0;
                    try { fv = (int)s.Fill.Visible; } catch { }
                    try { ft = (int)s.Fill.Type; } catch { }
                    try { fc = (int)s.Fill.ForeColor.RGB; } catch { }
                    h = unchecked((h * 31 + id) & MASK);
                    h = unchecked((h * 31 + (long)Math.Round((double)s.Left * 4)) & MASK);
                    h = unchecked((h * 31 + (long)Math.Round((double)s.Top * 4)) & MASK);
                    h = unchecked((h * 31 + (long)Math.Round((double)s.Width * 4)) & MASK);
                    h = unchecked((h * 31 + (long)Math.Round((double)s.Height * 4)) & MASK);
                    h = unchecked((h * 31 + fv) & MASK);
                    h = unchecked((h * 31 + ft) & MASK);
                    h = unchecked((h * 31 + fc) & MASK);
                }
            }
            catch { }
            return h == 0 ? 1 : h;
        }

        /// <summary>
        /// 玻璃下面压着几个"会被折进去"的形状。
        /// 口径：层级比它低的非玻璃形状，减去"压在它下面、截图时被藏起来的那个目标形状"。
        /// 目标形状一般在玻璃上面（文字浮在玻璃上），所以通常一个都不用减；
        /// 但用户把玻璃挪到自己形状上面时，那个形状会被藏起来，就不能算进去。
        /// 必须和 CheckBackdropStack 用同一个规则，否则两张玻璃会互相把对方的形状算进来 → 每秒重截一次。
        /// </summary>
        private static int CountBelow(dynamic slide, int glassZ, int ownTargetId)
        {
            int c = 0;
            try
            {
                dynamic shapes = slide.Shapes;
                int z = Math.Min(glassZ - 1, (int)shapes.Count);
                for (int i = 1; i <= z; i++)
                {
                    dynamic s = shapes[i];
                    if (IsGlass(s) || IsAnimArtifact(s)) continue;
                    int id = 0; try { id = (int)s.Id; } catch { }
                    if (ownTargetId != 0 && id == ownTargetId) continue;
                    c++;
                }
            }
            catch { }
            return c;
        }

        /// <summary>把图片塞到"满版背景图"上面一层（没有目标形状时用）。</summary>
        private static void SendBehindText(dynamic slide, dynamic pic, double sw, double sh)
        {
            try { pic.ZOrder(1); } catch { }
            int bgIdx = 0;
            try
            {
                dynamic shapes = slide.Shapes;
                for (int i = 1; i <= (int)shapes.Count; i++)
                {
                    dynamic s = shapes[i];
                    if (IsGlass(s)) continue;
                    try
                    {
                        if ((double)s.Width >= sw * 0.92 && (double)s.Height >= sh * 0.92) { bgIdx = i; break; }
                    }
                    catch { }
                }
            }
            catch { }
            for (int k = 1; k < bgIdx; k++)
            {
                try { pic.ZOrder(2); } catch { break; }
            }
        }

        private static int ZOf(dynamic sh)
        {
            try { return (int)sh.ZOrderPosition; } catch { return 0; }
        }

        /// <summary>把图片挪到绝对层级 target（1 = 最底），比较离底/离当前步数走最短路径。</summary>
        private static void SetZ(dynamic pic, int target)
        {
            if (target < 1 || pic == null) return;
            try
            {
                int cur = (int)pic.ZOrderPosition;
                if (cur == target) return;
                // 若当前层级很高而 target 很靠底，直接 SendToBack 再前进几步比逐层后退快得多
                if (cur - target > target + 2)
                {
                    pic.ZOrder(1); // msoSendToBack
                    cur = (int)pic.ZOrderPosition;
                }
                int guard = 0;
                while (cur > target && guard++ < 600)
                {
                    pic.ZOrder(3);   // msoSendBackward
                    int next = (int)pic.ZOrderPosition;
                    if (next == cur) break;
                    cur = next;
                }
                while (cur < target && guard++ < 600)
                {
                    pic.ZOrder(2);   // msoBringForward
                    int next = (int)pic.ZOrderPosition;
                    if (next == cur) break;
                    cur = next;
                }
            }
            catch { }
        }

        private class Placed
        {
            public dynamic Pic, Target;
            public int Cut;
        }

        private static object FillState(dynamic shape)
        {
            var st = new Dictionary<string, object> { { "fillV", 1 }, { "fillRgb", 0 }, { "fillTr", 0.0 }, { "lineV", 1 }, { "lineRgb", 0 }, { "vis", -1 } };
            if (shape == null) return st;
            try { st["fillV"] = (int)shape.Fill.Visible; } catch { }
            try { st["fillRgb"] = (int)shape.Fill.ForeColor.RGB; } catch { }
            try { st["fillTr"] = (double)shape.Fill.Transparency; } catch { }
            try { st["lineV"] = (int)shape.Line.Visible; } catch { }
            try { st["lineRgb"] = (int)shape.Line.ForeColor.RGB; } catch { }
            try { st["vis"] = (int)shape.Visible; } catch { }
            return st;
        }

        private static void RestoreTargetLook(dynamic shape, Dictionary<string, object> st)
        {
            if (shape == null || st == null) return;
            try { shape.Visible = (int)GlassParams.ToD(st.ContainsKey("vis") ? st["vis"] : null, -1); } catch { }
            try
            {
                shape.Fill.Visible = (int)GlassParams.ToD(st["fillV"], 1);
                if ((int)GlassParams.ToD(st["fillV"], 1) != 0)
                {
                    shape.Fill.ForeColor.RGB = (int)GlassParams.ToD(st["fillRgb"], 0);
                    shape.Fill.Transparency = GlassParams.ToD(st["fillTr"], 0);
                }
            }
            catch { }
            try
            {
                shape.Line.Visible = (int)GlassParams.ToD(st["lineV"], 1);
                if ((int)GlassParams.ToD(st["lineV"], 1) != 0)
                    shape.Line.ForeColor.RGB = (int)GlassParams.ToD(st["lineRgb"], 0);
            }
            catch { }
        }

        private static void ApplyTargetLook(dynamic shape)
        {
            bool hasText = false;
            try { hasText = (int)shape.HasTextFrame != 0 && (int)shape.TextFrame.HasText != 0; } catch { }
            if (hasText)
            {
                // 先把填充类型改回纯色（拖动预览会临时换成图片填充，不清掉的话
                // 那张图会一直嵌在文件里，pptx 越存越大）
                try { shape.Fill.Solid(); shape.Fill.ForeColor.RGB = 0xFFFFFF; shape.Fill.Transparency = 1; } catch { }
                try { shape.Fill.Visible = 0; } catch { }
                try { shape.Line.Visible = 0; } catch { }
                return;
            }
            // 没文字：不要整块隐藏 —— 藏起来的形状点不进去，用户就没法"先应用玻璃、再写字"。
            // 改成实心但 100% 透明的填充：视觉上看不见，却点得到、双击能进文字编辑。
            try
            {
                shape.Fill.Visible = -1;
                shape.Fill.Solid();
                shape.Fill.ForeColor.RGB = 0xFFFFFF;
                shape.Fill.Transparency = 1;
                shape.Line.Visible = 0;
            }
            catch
            {
                try { shape.Visible = 0; } catch { }   // 图片之类没有 Fill 的，只能藏
            }
            // 兜底校验：某些填充（图片填充、主题渐变）设完 Solid 之后透明度吃不进去，
            // 结果就是一块**不透明白矩形**盖在玻璃上 —— 圆角和投影全看不见了。
            // 宁可把填充藏起来（还能点得到文字），也不能留一块白板。
            try
            {
                if ((int)shape.Fill.Visible != 0 && (double)shape.Fill.Transparency < 0.95)
                {
                    Log("target fill 透明度没生效（tr=" + shape.Fill.Transparency + "），改成隐藏填充 id=" + (int)shape.Id);
                    shape.Fill.Visible = 0;
                }
            }
            catch { }
        }

        private static bool CropCard(string src, Card c, double pxPerPt, int W, int H, string dst, out Rectangle rect)
        {
            rect = Rectangle.Empty;
            using (var bmp = new Bitmap(src))
            {
                double m = c.MarginPx;
                int x0 = (int)Math.Round(c.Left * pxPerPt - m);
                int y0 = (int)Math.Round(c.Top * pxPerPt - m);
                int x1 = (int)Math.Round((c.Left + c.Width) * pxPerPt + m);
                int y1 = (int)Math.Round((c.Top + c.Height) * pxPerPt + m);
                x0 = Math.Max(0, x0); y0 = Math.Max(0, y0);
                x1 = Math.Min(W, x1); y1 = Math.Min(H, y1);
                if (x1 - x0 < 4 || y1 - y0 < 4) return false;
                rect = new Rectangle(x0, y0, x1 - x0, y1 - y0);
                using (var crop = bmp.Clone(rect, PixelFormat.Format32bppArgb))
                {
                    crop.Save(dst, ImageFormat.Png);
                }
            }
            return true;
        }

        /* ---------------- 更新 ---------------- */
        private void UpdateGlass()
        {
            string r = UpdateGlassCore();
            if (r != null) Msg(r);
        }

        /// <summary>测试用入口：不弹框，直接把结果当字符串返回。</summary>
        public string UpdateForTest()
        {
            try { return UpdateGlassCore() ?? "OK"; }
            catch (Exception ex) { return "ERR " + ex.Message; }
        }

        /// <summary>
        /// 「更新」= 重截背景 + 按原参数重渲染。
        /// 选区里有玻璃就只做它们；没有就做整页 —— 因为自动重渲染是"删旧图插新图"，
        /// 换图那一瞬间选区会跟着没掉，用户紧接着点「更新」就会被判成"没选中"。
        /// </summary>
        private string UpdateGlassCore()
        {
            dynamic slide = CurrentSlide();
            if (slide == null) return "先打开一页幻灯片。";

            var glasses = GlassShapes(slide, true);
            if (glasses.Count == 0)
            {
                var all = GlassShapes(slide, false);
                if (all.Count == 0) return "本页还没有玻璃。先选中形状，点「应用玻璃」。";
                Log("update: 选区里没有玻璃 → 整页重做 x" + all.Count);
                glasses = all;
            }
            Rebuild(slide, glasses, null);
            return null;
        }

        private static void Rebuild(dynamic slide, List<dynamic> glasses, GlassParams overrideParams)
        {
            Rebuild(slide, glasses, overrideParams, true);
        }

        /// <summary>按已存参数重渲染一批玻璃（先验新图再删旧图；后台自动重截时不强抢用户选区）。</summary>
        private static void Rebuild(dynamic slide, List<dynamic> glasses, GlassParams overrideParams, bool selectAllBuilt)
        {
            dynamic pres = null;
            try { pres = _app != null ? _app.ActivePresentation : null; } catch { }
            if (pres == null) return;
            double sw = (double)pres.PageSetup.SlideWidth;
            double sh = (double)pres.PageSetup.SlideHeight;

            var cards = new List<Card>();
            var olds = new List<dynamic>();
            var carry = new Dictionary<int, object>();

            foreach (var g in glasses)
            {
                var info = ReadInfo(g);
                if (info == null) continue;
                GlassParams p = overrideParams != null ? overrideParams.Clone() : info.Params.Clone();
                p.Material = overrideParams != null ? overrideParams.Material : info.Params.Material;

                int gid = 0; try { gid = (int)g.Id; } catch { }
                dynamic target = FindShapeById(slide, info.TargetId);
                int tidNow = 0;
                try { if (target != null) tidNow = (int)target.Id; } catch { }
                if (target == null || tidNow == 0 || tidNow == gid || IsGlass(target) || IsAnimArtifact(target))
                {
                    Log("skip rebuild glass " + gid + " (目标不存在或非法 tid=" + info.TargetId + ")");
                    info.TargetId = 0; info.BgN = -1; info.BgSig = 0;
                    try { WriteInfo(g, info); } catch { }
                    continue;
                }
                double l, t, w, h;
                try
                {
                    l = (double)target.Left; t = (double)target.Top;
                    w = (double)target.Width; h = (double)target.Height;
                }
                catch { l = info.Left; t = info.Top; w = info.Width; h = info.Height; }

                double rr2 = info.RadiusPt; int sc2 = info.ShapeCode;
                double nr2; int nsc2;
                if (TryGeometry(target, w, h, out nr2, out nsc2)) { rr2 = nr2; sc2 = nsc2; }
                cards.Add(new Card
                {
                    Shape = target, Left = l, Top = t, Width = w, Height = h, P = p,
                    RadiusPt = rr2, ShapeCode = sc2,
                    ZCut = Math.Max(1, ZOf(g))
                });
                olds.Add(g);
                if (info.Fill != null && !carry.ContainsKey(info.TargetId))
                    carry[info.TargetId] = info.Fill;
            }

            if (cards.Count == 0) return;

            var origSelIds = CaptureSelectedShapeIds();
            var replacedMap = new Dictionary<int, int>();

            bool prevBusy = Busy;
            Busy = true;
            Cursor prev = Cursor.Current;
            Cursor.Current = Cursors.WaitCursor;
            var built = new List<int>();
            try
            {
                if (Overlaps(cards))
                {
                    var order = new List<int>();
                    for (int i = 0; i < cards.Count; i++) order.Add(i);
                    order.Sort((a, b) => cards[a].ZCut.CompareTo(cards[b].ZCut));
                    foreach (int i in order)
                    {
                        BuildGlass(slide, new List<Card> { cards[i] }, sw, sh, true, carry, null, new List<dynamic> { olds[i] });
                        built.AddRange(_builtIds);
                        foreach (var kv in _lastReplacedIds) replacedMap[kv.Key] = kv.Value;
                    }
                }
                else
                {
                    BuildGlass(slide, cards, sw, sh, true, carry, null, olds);
                    built.AddRange(_builtIds);
                    foreach (var kv in _lastReplacedIds) replacedMap[kv.Key] = kv.Value;
                }
            }
            finally
            {
                Cursor.Current = prev;
                Busy = prevBusy;
            }

            if (selectAllBuilt)
            {
                _builtIds.Clear();
                _builtIds.AddRange(built);
                if (_builtIds.Count > 0) SelectBuilt(slide);
            }
            else
            {
                RestoreSelectionMapped(slide, origSelIds, replacedMap);
                _builtIds.Clear();
                _builtIds.AddRange(built);
            }
            NotifyPaneReload();
        }

        /// <summary>这批卡片里有没有互相压着的（有就得从下往上一块一块渲染）。</summary>
        private static bool Overlaps(List<Card> cards)
        {
            for (int i = 0; i < cards.Count; i++)
                for (int j = i + 1; j < cards.Count; j++)
                {
                    var a = cards[i]; var b = cards[j];
                    if (a.Left < b.Left + b.Width && b.Left < a.Left + a.Width &&
                        a.Top < b.Top + b.Height && b.Top < a.Top + a.Height) return true;
                }
            return false;
        }

        /// <summary>重建之后把新玻璃重新选中——否则下一次点预设时"什么都没选中"，看起来像没反应。</summary>
        private static void SelectBuilt(dynamic slide)
        {
            if (slide == null || _builtIds.Count == 0) return;
            try
            {
                var idx = new List<int>();
                dynamic shapes = slide.Shapes;
                for (int i = 1; i <= (int)shapes.Count; i++)
                {
                    dynamic s = shapes[i];
                    try { if (_builtIds.Contains((int)s.Id)) idx.Add(i); } catch { }
                }
                if (idx.Count == 0) return;
                slide.Shapes.Range(idx.ToArray()).Select();
            }
            catch (Exception ex) { Log("select built " + ex.Message); }
        }


        /* ---------------- 移除 ---------------- */
        private void RemoveGlass()
        {
            dynamic slide = CurrentSlide();
            if (slide == null) return;
            var glasses = TargetGlasses();
            if (glasses.Count == 0)
            {
                // 以前这里会退回"整页所有玻璃"，什么都没选点一下就全删了。太危险。
                Msg("没选中玻璃。先点一下玻璃（或它下面的形状），再点「移除玻璃」。");
                return;
            }
#if !STATIC_ONLY
            // 联动清理关联动画视频与透明接棒图，杜绝孤儿视频残留
            try
            {
                var oldArtifacts = FindAnimVideosOfGlasses(slide, glasses);
                foreach (var art in oldArtifacts)
                {
                    try
                    {
                        string hpng = "";
                        try { hpng = Convert.ToString(art.Tags["LG_HoldPng"]); } catch { }
                        art.Delete();
                        CleanupOldWorkFile(hpng);
                    }
                    catch { }
                }
            }
            catch { }
#endif
            foreach (var g in glasses)
            {
                var info = ReadInfo(g);
                if (info != null)
                {
                    dynamic target = FindShapeById(slide, info.TargetId);
                    if (target != null) RestoreTargetLook(target, info.Fill);
                }
                string oldPng = info != null ? info.Png : null;
                try { g.Delete(); } catch { }
                CleanupOldWorkFile(oldPng);
            }
            RefreshRibbon();
            NotifyPaneReload();
        }

        /* ---------------- 数据 ---------------- */
        internal class GlassInfo
        {
            public GlassParams Params;
            public int TargetId;
            public int SlideId;
            public double Left, Top, Width, Height;
            public double Margin;
            public double PadL, PadT, PadR, PadB;   // 图片比卡片多出来的边（点），左右上下可能不等（贴边裁切时）
            public double RadiusPt = -1;            // 形状真实圆角半径（点）；<0 用材质默认
            public int BgN = -1;                    // 截背景时"玻璃下面压着几个形状"（用来发现后来新插/删掉的图层）
            public int ShapeCode;                   // 0/1/2
            public int ZOff = -1;                   // 玻璃相对目标形状的层级差（-1 = 紧贴形状下面一层）
            public int ZGlass;                      // 上次记录时玻璃自己的层级
            public int ZTarget;                     // 上次记录时目标形状的层级
            public string Png;                      // 这张玻璃的 PNG（含四边留白），拖动时用来做"跟着手走"的预览
            public long BgSig;                      // 背景签名（下面那些形状的 id+位置尺寸），变了就重截
            public Dictionary<string, object> Fill;
        }

        internal static GlassInfo ReadInfo(dynamic shape)
        {
            try
            {
                string raw = (string)shape.Tags["LG_Data"];
                if (string.IsNullOrEmpty(raw)) return null;
                var d = Json.Read(raw) as Dictionary<string, object>;
                if (d == null) return null;
                var info = new GlassInfo();
                info.Params = GlassParams.FromDict(d.ContainsKey("p") ? d["p"] as Dictionary<string, object> : null);
                if (d.ContainsKey("m")) info.Params.Material = Convert.ToString(d["m"]);
                info.TargetId = (int)GlassParams.ToD(d.ContainsKey("tid") ? d["tid"] : null, 0);
                if (d.ContainsKey("sid")) info.SlideId = (int)GlassParams.ToD(d["sid"], 0);
                var r = d.ContainsKey("rect") ? d["rect"] as object[] : null;
                if (r != null && r.Length >= 4)
                {
                    info.Left = GlassParams.ToD(r[0], 0); info.Top = GlassParams.ToD(r[1], 0);
                    info.Width = GlassParams.ToD(r[2], 0); info.Height = GlassParams.ToD(r[3], 0);
                    if (r.Length >= 5) info.Margin = GlassParams.ToD(r[4], 0);
                }
                if (d.ContainsKey("mg")) info.Margin = GlassParams.ToD(d["mg"], 0);
                if (d.ContainsKey("rr")) info.RadiusPt = GlassParams.ToD(d["rr"], -1);
                if (d.ContainsKey("sh")) info.ShapeCode = (int)GlassParams.ToD(d["sh"], 0);
                if (d.ContainsKey("bn")) info.BgN = (int)GlassParams.ToD(d["bn"], -1);
                if (d.ContainsKey("zo")) info.ZOff = (int)GlassParams.ToD(d["zo"], -1);
                if (d.ContainsKey("zg")) info.ZGlass = (int)GlassParams.ToD(d["zg"], 0);
                if (d.ContainsKey("zt")) info.ZTarget = (int)GlassParams.ToD(d["zt"], 0);
                if (d.ContainsKey("png")) info.Png = Convert.ToString(d["png"]);
                if (d.ContainsKey("bs") && d["bs"] != null)
                {
                    try { info.BgSig = Convert.ToInt64(d["bs"], System.Globalization.CultureInfo.InvariantCulture); }
                    catch { info.BgSig = (long)GlassParams.ToD(d["bs"], 0); }
                }
                var pad = d.ContainsKey("pad") ? d["pad"] as object[] : null;
                if (pad != null && pad.Length >= 4)
                {
                    info.PadL = GlassParams.ToD(pad[0], 0); info.PadT = GlassParams.ToD(pad[1], 0);
                    info.PadR = GlassParams.ToD(pad[2], 0); info.PadB = GlassParams.ToD(pad[3], 0);
                }
                else
                {
                    info.PadL = info.PadT = info.PadR = info.PadB = info.Margin;
                }
                info.Fill = d.ContainsKey("fill") ? d["fill"] as Dictionary<string, object> : null;
                return info;
            }
            catch (Exception ex) { Log("ReadInfo " + ex.Message); return null; }
        }

        internal static void WriteInfo(dynamic shape, GlassInfo info)
        {
            var d = new Dictionary<string, object>
            {
                {"m", info.Params.Material},
                {"p", info.Params.ToDict()},
                {"tid", info.TargetId},
                {"sid", info.SlideId},
                {"rect", new double[] { info.Left, info.Top, info.Width, info.Height }},
                {"mg", info.Margin},
                {"pad", new double[] { info.PadL, info.PadT, info.PadR, info.PadB }},
                {"rr", info.RadiusPt},
                {"sh", info.ShapeCode},
                {"bn", info.BgN},
                {"zo", info.ZOff},
                {"zg", info.ZGlass},
                {"zt", info.ZTarget},
                {"png", info.Png ?? ""},
                {"bs", info.BgSig},
                {"fill", info.Fill}
            };
            shape.Tags.Add("LG_Kind", "glass");
            shape.Tags.Add("LG_Data", Json.Write(d));
        }

        internal static bool IsGlass(dynamic shape)
        {
            try { return Convert.ToString(shape.Tags["LG_Kind"]) == "glass"; }
            catch { return false; }
        }

        internal static dynamic FindShapeById(dynamic slide, int id)
        {
            if (id == 0) return null;
            try
            {
                dynamic shapes = slide.Shapes;
                for (int i = 1; i <= (int)shapes.Count; i++)
                {
                    dynamic s = shapes[i];
                    try { if ((int)s.Id == id) return s; } catch { }
                }
            }
            catch { }
            return null;
        }

        /// <summary>校验玻璃绑定目标的合法性：严禁认自己、认其它玻璃/动画产物，并阻止跨页撞号误绑到背景图。</summary>
        private static bool IsValidGlassTarget(dynamic target, int glassId, int curSlideId, GlassInfo info,
            double gCardL, double gCardT, double gCardW, double gCardH)
        {
            if (target == null) return false;
            int tid = 0;
            try { tid = (int)target.Id; } catch { return false; }
            if (tid == 0 || tid == glassId) return false;
            if (IsGlass(target) || IsAnimArtifact(target)) return false;

            bool hasApplied = false;
            try { hasApplied = Convert.ToString(target.Tags["LG_Applied"]) == "1"; } catch { }

            if (info != null && info.SlideId != 0 && curSlideId != 0 && info.SlideId != curSlideId)
            {
                if (!hasApplied) return false;
                try
                {
                    string ownerKey = "";
                    try { ownerKey = Convert.ToString(target.Tags["LG_OwnerKey"]); } catch { }
                    if (string.Equals(ownerKey, info.SlideId + ":" + info.TargetId, StringComparison.Ordinal))
                        return true;
                    double[] tr = { (double)target.Left, (double)target.Top, (double)target.Width, (double)target.Height };
                    double[] gc = { gCardL, gCardT, gCardW, gCardH };
                    return NearRect(tr, gc);
                }
                catch { return false; }
            }

            if (info != null && info.SlideId == 0 && !hasApplied)
            {
                try
                {
                    double tw = (double)target.Width, th = (double)target.Height;
                    double tl = (double)target.Left, tt = (double)target.Top;
                    if (gCardW > 1 && gCardH > 1)
                    {
                        if (Math.Abs(tw - gCardW) > gCardW * 0.40 || Math.Abs(th - gCardH) > gCardH * 0.40) return false;
                        double dcx = Math.Abs((tl + tw * 0.5) - (gCardL + gCardW * 0.5));
                        double dcy = Math.Abs((tt + th * 0.5) - (gCardT + gCardH * 0.5));
                        if (dcx > Math.Max(40.0, gCardW * 0.5) || dcy > Math.Max(40.0, gCardH * 0.5)) return false;
                    }
                }
                catch { return false; }
            }
            return true;
        }

        /// <summary>按矩形找形状（排除玻璃及动画产物，优先匹配已带 LG_Applied 的目标）：复制整页 / 撤销重做之后，用位置把玻璃重新认回它的形状。</summary>
        internal static dynamic FindShapeByRect(dynamic slide, double l, double t, double w, double h)
        {
            return FindShapeByRect(slide, l, t, w, h, null);
        }

        internal static dynamic FindShapeByRect(dynamic slide, double l, double t, double w, double h, HashSet<int> excludeIds)
        {
            if (slide == null || w <= 0 || h <= 0) return null;
            dynamic fallback = null;
            try
            {
                dynamic shapes = slide.Shapes;
                for (int i = 1; i <= (int)shapes.Count; i++)
                {
                    dynamic s = shapes[i];
                    if (IsGlass(s) || IsAnimArtifact(s)) continue;
                    int sid = 0; try { sid = (int)s.Id; } catch { }
                    if (excludeIds != null && sid != 0 && excludeIds.Contains(sid)) continue;
                    try
                    {
                        double sl = (double)s.Left, st = (double)s.Top, sw = (double)s.Width, sh = (double)s.Height;
                        bool ap = false;
                        try { ap = Convert.ToString(s.Tags["LG_Applied"]) == "1"; } catch { }
                        if (ap)
                        {
                            if (Math.Abs(sl - l) <= 4.0 && Math.Abs(st - t) <= 4.0 &&
                                Math.Abs(sw - w) <= 4.0 && Math.Abs(sh - h) <= 4.0)
                                return s;
                        }
                        else if (NearRect(new double[] { sl, st, sw, sh }, l, t, w, h))
                        {
                            if (fallback == null) fallback = s;
                        }
                    }
                    catch { }
                }
            }
            catch { }
            return fallback;
        }

        /// <summary>跨页只复制玻璃图片时，在新页自动补出一份透明可点击的目标形状（零剪贴板操作）。</summary>
        private static dynamic SynthesizeTargetForCrossSlideGlass(dynamic slide, dynamic glassPic, GlassInfo info,
            int curSlideId, double cL, double cT, double cW, double cH)
        {
            if (slide == null || glassPic == null || info == null || cW < 2 || cH < 2) return null;
            try
            {
                dynamic origTarget = null;
                if (info.SlideId != 0 && info.TargetId != 0 && _app != null)
                {
                    try
                    {
                        dynamic srcSlide = _app.ActivePresentation.Slides.FindBySlideID(info.SlideId);
                        if (srcSlide != null) origTarget = FindShapeById(srcSlide, info.TargetId);
                    }
                    catch { }
                }

                int autoType = 1;
                if (info.ShapeCode == 1) autoType = 9;        // msoShapeOval
                else if (info.ShapeCode == 2) autoType = 7;   // msoShapeIsoscelesTriangle
                else if (info.ShapeCode == 3 || info.ShapeCode == 4) autoType = 5; // msoShapeRoundedRectangle

                int origType = 0;
                if (origTarget != null)
                {
                    try
                    {
                        origType = (int)origTarget.AutoShapeType;
                        if (origType > 0 && origType != -2) autoType = origType;
                    }
                    catch { }
                }

                dynamic nt = slide.Shapes.AddShape(autoType, (float)cL, (float)cT, (float)cW, (float)cH);
                try
                {
                    if (origTarget != null && autoType == origType)
                        nt.Adjustments[1] = (float)origTarget.Adjustments[1];
                    else if (info.ShapeCode == 3)
                        nt.Adjustments[1] = 0.5f;
                    else if (info.ShapeCode == 4 && info.RadiusPt >= 0)
                        nt.Adjustments[1] = (float)Math.Max(0.0, Math.Min(0.5, info.RadiusPt / Math.Max(1.0, Math.Min(cW, cH))));
                }
                catch { }

                if (origTarget != null)
                {
                    try
                    {
                        if ((int)origTarget.HasTextFrame != 0 && (int)origTarget.TextFrame.HasText != 0)
                        {
                            nt.TextFrame.TextRange.Text = (string)origTarget.TextFrame.TextRange.Text;
                            try { nt.TextFrame.TextRange.Font.Name = origTarget.TextFrame.TextRange.Font.Name; } catch { }
                            try { nt.TextFrame.TextRange.Font.Size = origTarget.TextFrame.TextRange.Font.Size; } catch { }
                            try { nt.TextFrame.TextRange.Font.Bold = origTarget.TextFrame.TextRange.Font.Bold; } catch { }
                            try { nt.TextFrame.TextRange.Font.Italic = origTarget.TextFrame.TextRange.Font.Italic; } catch { }
                            try { nt.TextFrame.TextRange.Font.Color.RGB = origTarget.TextFrame.TextRange.Font.Color.RGB; } catch { }
                            try { nt.TextFrame.TextRange.ParagraphFormat.Alignment = origTarget.TextFrame.TextRange.ParagraphFormat.Alignment; } catch { }
                        }
                    }
                    catch { }
                }

                ApplyTargetLook(nt);
                int ntId = (int)nt.Id;
                try { nt.Tags.Add("LG_Applied", "1"); } catch { }
                try { nt.Tags.Add("LG_OwnerKey", curSlideId + ":" + ntId); } catch { }
                try { if (info.Params != null) nt.Tags.Add("LG_Params", Json.Write(info.Params.ToDict())); } catch { }
                try { if (info.Fill != null) nt.Tags.Add("LG_Fill", Json.Write(info.Fill)); } catch { }

                string oid = "";
                try { oid = Convert.ToString(glassPic.Tags["LG_OriginId"]); } catch { }
                if (string.IsNullOrEmpty(oid) && origTarget != null)
                {
                    try { oid = Convert.ToString(origTarget.Tags["LG_OriginId"]); } catch { }
                }
                if (string.IsNullOrEmpty(oid)) oid = Guid.NewGuid().ToString("N");
                try { nt.Tags.Add("LG_OriginId", oid); } catch { }
                try { glassPic.Tags.Add("LG_OriginId", oid); } catch { }

                int gz = ZOf(glassPic);
                if (gz > 0) SetZ(nt, gz + 1);

                info.TargetId = ntId;
                info.SlideId = curSlideId;
                info.Left = cL; info.Top = cT; info.Width = cW; info.Height = cH;
                double nrS; int nscS;
                if (TryGeometry(nt, cW, cH, out nrS, out nscS)) { info.RadiusPt = nrS; info.ShapeCode = nscS; }
                WriteInfo(glassPic, info);

                Log("cross-slide synthesize target " + ntId + " for glass " + (int)glassPic.Id);
                return nt;
            }
            catch (Exception ex)
            {
                Log("cross-slide synthesize target err: " + ex.Message);
                return null;
            }
        }

        /// <summary>
        /// 玻璃被用户直接删掉（Del）时，被应用的形状还留着一层 100% 透明填充 ——
        /// 看不见、点得到，像块玻璃一样的"幽灵"。这里把它恢复成应用之前的样子。
        /// </summary>
        /// <summary>
        /// 识别通过 Ctrl+C/V 或 Ctrl+D 复制出来的透明目标形状（LG_OwnerKey 与当前 SlideID:ShapeID 不一致），
        /// 自动按原玻璃参数为其套上全新的液态玻璃，防止复制玻璃时变成原实色形状。
        /// </summary>
        private static bool ApplyCopiedTargets(dynamic slide, dynamic shapes, int n,
            bool[] isAnyGlassAt, int[] idAt, double sw, double sh)
        {
            int curSlideId = 0;
            try { curSlideId = (int)slide.SlideID; } catch { }
            if (curSlideId == 0) return false;

            var claimed = new HashSet<int>();
            for (int i = 1; i <= n; i++)
            {
                if (!isAnyGlassAt[i]) continue;
                try
                {
                    string raw = Convert.ToString(shapes[i].Tags["LG_Data"]);
                    if (!string.IsNullOrEmpty(raw))
                    {
                        var d = Json.Read(raw) as Dictionary<string, object>;
                        if (d != null && d.ContainsKey("tid"))
                        {
                            int tid = (int)GlassParams.ToD(d["tid"], 0);
                            if (tid != 0) claimed.Add(tid);
                        }
                    }
                }
                catch { }
            }

            var cards = new List<Card>();
            var carryFill = new Dictionary<int, object>();
            var copiedShapes = new List<dynamic>();

            for (int i = 1; i <= n; i++)
            {
                if (isAnyGlassAt[i] || claimed.Contains(idAt[i])) continue;
                dynamic s = shapes[i];
                string ap = "", ownerKey = "";
                try
                {
                    ap = Convert.ToString(s.Tags["LG_Applied"]);
                    ownerKey = Convert.ToString(s.Tags["LG_OwnerKey"]);
                }
                catch { }
                if (ap != "1" || string.IsNullOrEmpty(ownerKey)) continue;

                string curKey = curSlideId + ":" + idAt[i];
                if (string.Equals(ownerKey, curKey, StringComparison.Ordinal)) continue;

                // 确认是复制粘贴出来的目标形状副本！立刻更新 OwnerKey 防止重复处理
                try { s.Tags.Add("LG_OwnerKey", curKey); } catch { }

                double l = 0, t = 0, w = 0, h = 0;
                try { l = (double)s.Left; t = (double)s.Top; w = (double)s.Width; h = (double)s.Height; }
                catch { continue; }
                if (w < 2 || h < 2) continue;

                GlassParams p = null;
                try
                {
                    string rawP = Convert.ToString(s.Tags["LG_Params"]);
                    if (!string.IsNullOrEmpty(rawP))
                        p = GlassParams.FromDict(Json.Read(rawP) as Dictionary<string, object>);
                }
                catch { }
                if (p == null) p = _last.Clone();

                try
                {
                    string rawF = Convert.ToString(s.Tags["LG_Fill"]);
                    if (!string.IsNullOrEmpty(rawF))
                    {
                        object fs = Json.Read(rawF);
                        if (fs != null) carryFill[idAt[i]] = fs;
                    }
                }
                catch { }

                double rr; int sc;
                ReadGeometry(s, w, h, out rr, out sc);
                cards.Add(new Card
                {
                    Shape = s, Left = l, Top = t, Width = w, Height = h,
                    P = p, RadiusPt = rr, ShapeCode = sc
                });
                copiedShapes.Add(s);
            }

            if (cards.Count == 0) return false;

            Busy = true;
            try
            {
                Log("copied target detected x" + cards.Count + " -> auto apply glass");
                BuildGlass(slide, cards, sw, sh, false, carryFill, null, null);
                // 保持新粘贴的形状处于选中状态，方便用户直接拖动
                try
                {
                    for (int k = 0; k < copiedShapes.Count; k++)
                        copiedShapes[k].Select(k == 0 ? -1 : 0);
                }
                catch { }
                RefreshRibbon();
                NotifyPaneReload();
            }
            catch (Exception ex) { Log("apply copied target " + ex.Message); }
            finally { Busy = false; }
            return true;
        }

        private static void RestoreGhostShapes(dynamic slide, dynamic shapes, int n,
            bool[] isGlassAt, int[] idAt, GlassInfo[] infoAt)
        {
            // 关键：isGlassAt / infoAt 只统计"可见"的玻璃。而拖动预览期间玻璃会被临时
            // Visible=0，录成视频之后原件也是隐藏的。这两种时候它的目标形状**依然有玻璃**，
            // 绝不能当成"玻璃被删了"去还原填充 —— 还原出来就是原来的白底/纯色，
            // 看起来正是"玻璃变成一块不透明白矩形"。所以这里不看 Visible，全量扫一遍。
            int curSlideId = 0;
            try { curSlideId = (int)slide.SlideID; } catch { }
            var targets = new HashSet<int>();
            for (int i = 1; i <= n; i++)
            {
                dynamic s = shapes[i];
                if (!IsGlass(s)) continue;
                int tid = 0;
                try
                {
                    string raw = Convert.ToString(s.Tags["LG_Data"]);
                    if (!string.IsNullOrEmpty(raw))
                    {
                        var d = Json.Read(raw) as Dictionary<string, object>;
                        if (d != null && d.ContainsKey("tid")) tid = (int)GlassParams.ToD(d["tid"], 0);
                    }
                }
                catch { }
                if (tid != 0) targets.Add(tid);
            }

            for (int i = 1; i <= n; i++)
            {
                if (isGlassAt[i] || targets.Contains(idAt[i])) continue;
                dynamic s = shapes[i];
                string ap = "", ownerKey = "";
                try
                {
                    ap = Convert.ToString(s.Tags["LG_Applied"]);
                    ownerKey = Convert.ToString(s.Tags["LG_OwnerKey"]);
                }
                catch { }
                if (ap != "1") continue;
                // 若是刚复制粘贴出来的副本（OwnerKey != 当前 SlideID:ShapeID），留给 ApplyCopiedTargets 补全玻璃，绝不还原成实色形状
                if (curSlideId != 0 && !string.IsNullOrEmpty(ownerKey) &&
                    !string.Equals(ownerKey, curSlideId + ":" + idAt[i], StringComparison.Ordinal))
                    continue;

                Dictionary<string, object> st = null;
                try
                {
                    string raw = Convert.ToString(s.Tags["LG_Fill"]);
                    if (!string.IsNullOrEmpty(raw)) st = Json.Read(raw) as Dictionary<string, object>;
                }
                catch { }
                if (st != null) RestoreTargetLook(s, st);
                try { s.Tags.Delete("LG_Applied"); } catch { }
                try { s.Tags.Delete("LG_Fill"); } catch { }
                try { s.Tags.Delete("LG_OwnerKey"); } catch { }
                try { s.Tags.Delete("LG_Params"); } catch { }
                Log("ghost shape restored " + idAt[i]);
            }
        }

        internal static List<dynamic> GlassShapes(dynamic slide, bool selectionOnly)
        {
            var list = new List<dynamic>();
            if (slide == null) return list;
            try
            {
                if (selectionOnly)
                {
                    dynamic sel = _app.ActiveWindow.Selection;
                    int type = (int)sel.Type;
                    if (type == 2 || type == 3)
                    {
                        dynamic rng = sel.ShapeRange;
                        for (int i = 1; i <= (int)rng.Count; i++)
                        {
                            dynamic s = rng[i];
                            if (IsGlass(s)) list.Add(s);
                        }
                    }
                    if (list.Count == 0 && (type == 2 || type == 3))
                    {
                        // 选中的是"被应用了玻璃的普通形状"（形状在上面、点得到）→ 认它对应的玻璃
                        dynamic rng2 = sel.ShapeRange;
                        for (int i = 1; i <= (int)rng2.Count; i++)
                        {
                            dynamic s = rng2[i];
                            if (IsGlass(s)) continue;
                            int sid = 0; try { sid = (int)s.Id; } catch { }
                            if (sid == 0) continue;
                            dynamic g = TopGlassOfTarget(slide, sid);
                            if (g != null) list.Add(g);
                        }
                    }
                    if (list.Count > 0) return list;
                }
                dynamic shapes = slide.Shapes;
                for (int i = 1; i <= (int)shapes.Count; i++)
                {
                    dynamic s = shapes[i];
                    if (!IsGlass(s)) continue;
                    // 被隐藏的玻璃（比如已经录成视频的那块）不再参与整页重做，
                    // 否则 watch 会把它重新渲染成一张可见的图，"隐藏"就白做了。
                    // 但"被拖动预览临时藏起来"的要算 —— 那不是用户想隐藏，是没收尾。
                    try
                    {
                        if ((int)s.Visible == 0 && Convert.ToString(s.Tags["LG_Preview"]) != "1") continue;
                    }
                    catch { }
                    list.Add(s);
                }
            }
            catch { }
            return list;
        }

        /// <summary>
        /// 这次操作到底该作用在哪几块玻璃上。
        /// 选中玻璃 → 就是它们；选中普通形状 → 它对应的那块玻璃；
        /// 什么都没选 → 空（调用方自己决定要不要退回整页）。
        /// 这里绝不"退回到页面上第一块玻璃"——那正是"改参数总改到前一块"的根源。
        /// </summary>
        internal static List<dynamic> TargetGlasses()
        {
            var list = new List<dynamic>();
            try
            {
                dynamic sel = _app.ActiveWindow.Selection;
                int type = (int)sel.Type;
                if (type != 2 && type != 3) return list;
                dynamic slide = null;
                try { slide = _app.ActiveWindow.View.Slide; } catch { }
                dynamic rng = sel.ShapeRange;
                for (int i = 1; i <= (int)rng.Count; i++)
                {
                    dynamic s = rng[i];
                    if (IsGlass(s)) { list.Add(s); continue; }
                    if (IsAnimVideo(s) && slide != null)
                    {
                        dynamic ag = GlassOfAnimVideo(slide, s);
                        if (ag != null) list.Add(ag);
                        continue;
                    }
                    int sid = 0; try { sid = (int)s.Id; } catch { }
                    if (sid == 0 || slide == null) continue;
                    dynamic g = TopGlassOfTarget(slide, sid);
                    if (g != null) list.Add(g);
                }
            }
            catch { }
            return list;
        }

        /// <summary>同一个形状可能被好几块玻璃指着（复制残留）：优先取可见且最上面那块；若均隐藏（如已录成视频）则取关联视频的那块。</summary>
        internal static dynamic TopGlassOfTarget(dynamic slide, int targetId)
        {
            dynamic best = null;
            int bestZ = -1;
            bool bestVis = false;
            foreach (var g in GlassShapesOfTarget(slide, targetId))
            {
                bool vis = true;
                try { vis = (int)g.Visible != 0; } catch { }
                int z = ZOf(g);
                if (best == null || (vis && !bestVis) || (vis == bestVis && z > bestZ))
                {
                    best = g; bestZ = z; bestVis = vis;
                }
            }
            return best;
        }

        internal static List<dynamic> GlassShapesOfTarget(dynamic slide, int targetId)
        {
            var list = new List<dynamic>();
            if (slide == null || targetId == 0) return list;
            try
            {
                dynamic shapes = slide.Shapes;
                for (int i = 1; i <= (int)shapes.Count; i++)
                {
                    dynamic s = shapes[i];
                    if (!IsGlass(s)) continue;
                    // 被拖动预览临时藏起来、或因已录成动画视频而藏起来的玻璃也要认，
                    // 否则用户点选上层文字形状改动画/调参数/重录视频时会找不到对应玻璃
                    try
                    {
                        if ((int)s.Visible == 0 &&
                            Convert.ToString(s.Tags["LG_Preview"]) != "1" &&
                            string.IsNullOrEmpty(Convert.ToString(s.Tags["LG_AnimVideoId"])))
                            continue;
                    }
                    catch { }
                    var info = ReadInfo(s);
                    if (info != null && info.TargetId == targetId) list.Add(s);
                }
            }
            catch { }
            return list;
        }

        internal static List<dynamic> SelectedShapes(dynamic app)
        {
            var list = new List<dynamic>();
            try
            {
                dynamic sel = app.ActiveWindow.Selection;
                int type = (int)sel.Type;
                if (type != 2 && type != 3) return list;
                dynamic rng = sel.ShapeRange;
                for (int i = 1; i <= (int)rng.Count; i++)
                {
                    dynamic s = rng[i];
                    if (IsGlass(s)) continue;
                    list.Add(s);
                }
            }
            catch { }
            return list;
        }

        internal static dynamic CurrentSlide()
        {
            try
            {
                dynamic app = _app;
                dynamic slide = app.ActiveWindow.View.Slide;
                if (slide != null) return slide;
            }
            catch { }
            try
            {
                dynamic app = _app;
                dynamic pres = app.ActivePresentation;
                if ((int)pres.Slides.Count > 0) return pres.Slides[1];
            }
            catch { }
            return null;
        }

        /// <summary>截图前隐藏：所有玻璃、目标形状、以及 Z 序在目标之前的形状。返回可见性快照。</summary>
        private static Dictionary<int, int> HideForCapture(dynamic slide, HashSet<int> targetIds, int minZ, double sw, double sh)
        {
            var snapshot = new Dictionary<int, int>();
            _captureBelowN = 0;
            _captureKeptGlass = 0;
            int keptGlass = 0, hiddenGlass = 0;
            dynamic shapes = slide.Shapes;
            int count = (int)shapes.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic s = shapes[i];
                int sid = 0, sz = 0;
                try { sid = (int)s.Id; } catch { }
                try { sz = (int)s.ZOrderPosition; } catch { }
                bool glass = IsGlass(s);
                bool animArt = !glass && IsAnimArtifact(s);
                bool hide;
                if (glass)
                {
                    // 显式在 targetIds 中的玻璃一律强制隐藏（绝不把自己或待替换旧玻璃拍进底图！）；
                    // 其余玻璃按 Z 序只藏这一层及以上，压在下面的玻璃留在画面里供上层叠放折射。
                    hide = targetIds.Contains(sid) || (minZ == int.MaxValue) || sz >= minZ;
                }
                else if (animArt)
                {
                    // 页面上任意动画视频和透明接棒层都绝不拍进静底
                    hide = true;
                }
                else
                {
                    hide = targetIds.Contains(sid);
                    if (!hide && minZ != int.MaxValue) hide = sz > minZ;
                    if (!hide && minZ == int.MaxValue)
                    {
                        // 没有目标：把非满版形状全藏掉，只要干净的背景
                        try { if ((double)s.Width < sw * 0.92 || (double)s.Height < sh * 0.92) hide = true; }
                        catch { }
                    }
                }
                // 计数口径要和 CheckBackdropStack 一致：玻璃与动画产物不算"被折进去的图层"
                bool wasVis = true;
                try { wasVis = (int)s.Visible != 0; } catch { }
                if (glass)
                {
                    if (hide) hiddenGlass++;
                    else if (wasVis) keptGlass++;
                }
                if (!hide) { if (!glass && !animArt && wasVis) _captureBelowN++; continue; }
                try
                {
                    snapshot[(int)s.Id] = (int)s.Visible;
                    s.Visible = 0;
                }
                catch { }
            }
            _captureKeptGlass = keptGlass;
            Log("  capture: 留下玻璃 " + keptGlass + " 块 / 藏起 " + hiddenGlass + " 块, belowN=" + _captureBelowN);
            return snapshot;
        }

        private static void RestoreVisibility(dynamic slide, Dictionary<int, int> snapshot)
        {
            foreach (var kv in snapshot)
            {
                dynamic s = FindShapeById(slide, kv.Key);
                if (s == null) continue;
                try { s.Visible = kv.Value; } catch { }
            }
        }

        private static double[] LightVector(double deg)
        {
            double a = deg * Math.PI / 180.0;
            return new double[] { Math.Cos(a), Math.Sin(a) };
        }

        private static double PixelScale(double sw, double sh, out int pxW, out int pxH)
        {
            double maxSide = 2880.0;
            double pxPerPt = maxSide / Math.Max(sw, sh);
            pxW = (int)Math.Round(sw * pxPerPt);
            pxH = (int)Math.Round(sh * pxPerPt);
            // 像素预算：约 830 万
            double budget = 8300000.0;
            double area = (double)pxW * pxH;
            if (area > budget)
            {
                double f = Math.Sqrt(budget / area);
                pxPerPt *= f;
                pxW = (int)Math.Round(sw * pxPerPt);
                pxH = (int)Math.Round(sh * pxPerPt);
            }
            return pxPerPt;
        }

        /// <summary>提示框统一挂到 PowerPoint 主窗口上：不指定 owner 时 MessageBox 可能跑到 PowerPoint 后面，
        /// 用户看到的就是"点了没反应 / 死机"（其实是模态框挡住了 UI 线程）。</summary>
        internal static void Msg(string text, bool error = false)
        {
            try
            {
                IntPtr h = PaneForm.PptHwnd();
                if (h != IntPtr.Zero)
                {
                    MessageBox.Show(new WinWrap(h), text, "液态玻璃", MessageBoxButtons.OK,
                        error ? MessageBoxIcon.Error : MessageBoxIcon.Information);
                    return;
                }
            }
            catch { }
            try { MessageBox.Show(text, "液态玻璃", MessageBoxButtons.OK, error ? MessageBoxIcon.Error : MessageBoxIcon.Information); } catch { }
        }

        private class WinWrap : IWin32Window
        {
            private readonly IntPtr _h;
            public WinWrap(IntPtr h) { _h = h; }
            public IntPtr Handle { get { return _h; } }
        }

        private static void SafeRun(string what, Action act)
        {
            Busy = true;
            try { act(); }
            catch (Exception ex)
            {
                Log("ERR " + what + " " + ex);
                Msg("出错（" + what + "）：" + ex.Message, true);
            }
            finally { Busy = false; }
        }

        /* ---------------- 自动化测试入口 ---------------- */
        public void InsertWithApp(object app)
        {
            _app = app;
            ApplyToSelection();
            // 正常安装时 watch 由 OnConnection 起过，这里是幂等的兜底；
            // pptest 直接 new 出来的实例没有 OnConnection，不起 watch 就测不到跟随/自动重渲染。
            if (_watch == null) StartWatch();
        }

        /// <summary>
        /// 测试用：正常安装时 watch 由 OnConnection 启动；pptest 里直接 new 出来的实例没有 OnConnection，
        /// 不显式启动的话"跟随/自动重渲染"根本不会跑，测出来全是假阴性。
        /// </summary>
        public void WatchWithApp(object app)
        {
            _app = app;
            StartWatch();
        }

        /// <summary>测试用：录制动画此刻能不能认出玻璃（等价于 RecordAnimation 的解析逻辑，不弹框）。</summary>
        public bool RecordGlassForTest()
        {
            try
            {
                dynamic slide = CurrentSlide();
                if (slide == null) return false;
                if (FirstSelectedGlass() != null) return true;
                return GlassShapes(slide, false).Count >= 1;
            }
            catch { return false; }
        }

        public void StopWatchForTest() { StopWatch(); }

        public void UpdateWithApp(object app)
        {
            _app = app;
            UpdateGlass();
        }

        public void RemoveWithApp(object app)
        {
            _app = app;
            RemoveGlass();
        }

        /// <summary>测试用：等价于"鼠标按下"时开快档（合成鼠标事件 PowerPoint 不认，用它验证跟随本身）。</summary>
        public string StartFastWithApp(object app)
        {
            _app = app;
            dynamic slide = CurrentSlide();
            if (slide == null) return "没有幻灯片";
            _testHold = true;
            BuildFastPairs(slide);
            if (_fastPairs.Count == 0) { _testHold = false; return "没有可跟随的玻璃"; }
            BeginDragPreview();
            if (_fast != null && !_fast.Enabled) { _fastQuiet = DateTime.UtcNow; _fastStart = DateTime.UtcNow; _fast.Start(); }
            return "快档已开，配对数=" + _fastPairs.Count + " 预览=" + (_fastPairs[0].Previewing ? "是" : "否");
        }

        /// <summary>测试用：等价于松开鼠标。</summary>
        public void StopFastWithApp(object app)
        {
            _app = app;
            _testHold = false;
            EndDragPreview();
            try { if (_fast != null) _fast.Stop(); } catch { }
            _fastPairs.Clear();
        }

        /// <summary>测试用：等价于点功能区的「上移一层 / 下移一层」。</summary>
        public void ZWithApp(object app, int dir) { _app = app; MovePairLayer(dir); }

        /// <summary>测试用：改一次参数，走的是和点功能区数值框完全相同的链路。</summary>
        public string SetParamWithApp(object app, string key, double shown)
        {
            _app = app;
            PDef d = null;
            foreach (var x in PDefs) if (x.Key == key) { d = x; break; }
            if (d == null) return "没有参数 " + key;
            int gid = 0;
            var p = LoadPaneParams(out gid);
            if (p == null) p = _last.Clone();
            double v = Math.Max(d.Min, Math.Min(d.Max, shown * d.Scale));
            ParamSet(p, d.Key, v);
            p.Material = "";
            string msg = LiveApply(p);
            _rbId = gid;
            return msg + " | 作用对象=" + gid;
        }

        /// <summary>测试用：报告当前选区被解析成了什么（选到错玻璃时一眼能看出来）。</summary>
        public string ProbeWithApp(object app)
        {
            _app = app;
            var sb = new StringBuilder();
            try
            {
                dynamic sel = _app.ActiveWindow.Selection;
                int type = (int)sel.Type;
                sb.Append("selType=" + type);
                if (type == 2 || type == 3)
                {
                    dynamic rng = sel.ShapeRange;
                    sb.Append(" count=" + (int)rng.Count + " ids=");
                    for (int i = 1; i <= (int)rng.Count; i++)
                    {
                        dynamic s = rng[i];
                        sb.Append((int)s.Id + (IsGlass(s) ? "G" : "S") + ",");
                    }
                }
            }
            catch { }
            dynamic fg = FirstSelectedGlass();
            sb.Append(" firstGlass=" + (fg == null ? 0 : (int)fg.Id));
            int pid = 0;
            var pp = LoadPaneParams(out pid);
            sb.Append(" paneId=" + pid + " paneBezel=" + (pp == null ? -1 : Math.Round(pp.bezel, 2)));
            sb.Append(" targets=");
            foreach (var g in TargetGlasses()) sb.Append((int)g.Id + ",");
            return sb.ToString();
        }

        public void SetMaterialWithApp(object app, string name)
        {
            _app = app;
            _last = Materials.Get(name);
            var glasses = GlassShapes(CurrentSlide(), true);
            if (glasses.Count > 0) Rebuild(CurrentSlide(), glasses, _last);
        }

        public void ShowPaneWithApp(object app)
        {
            _app = app;
            ShowPane();
        }

        public void HidePaneWithApp(object app)
        {
            _app = app;
            HidePane();
        }

        public void LiveWithApp(object app, string key, double value)
        {
            _app = app;
            var p = _last.Clone();
            switch (key)
            {
                case "blur": p.blur = value; break;
                case "refract": p.refract = value; break;
                case "thickness": p.thickness = value; break;
                case "bezel": p.bezel = value; break;
                case "dispersion": p.dispersion = value; break;
                case "tint": p.tint = value; break;
                case "spec": p.spec = value; break;
                case "lightDeg": p.lightDeg = value; break;
                case "shadow": p.shadow = value; break;
            }
            LiveApply(p);
        }

        public string PumpLiveWithApp()
        {
            return PumpLive();
        }
    }

    /* ---------------- JSON ---------------- */
    internal static class Json
    {
        private static readonly JavaScriptSerializer Ser = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };

        public static string Write(object o) { return Ser.Serialize(o); }

        public static object Read(string s) { return Ser.DeserializeObject(s); }
    }

    /* ---------------- 渲染器：默认原生多线程引擎（零进程零冷启动），CDP 无头浏览器兜底 ---------------- */
    internal static class Renderer
    {
        private static string _engine;
        private static string _page;

        private static string AppDir
        {
            get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "LiquidGlass"); }
        }

        private static string EngineSource()
        {
            if (_engine != null) return _engine;
            string p = Path.Combine(AppDir, "studio", "engine.js");
            if (!File.Exists(p)) throw new Exception("找不到渲染引擎：" + p);
            _engine = File.ReadAllText(p, Encoding.UTF8);
            return _engine;
        }

        internal static string DataUrl(string path)
        {
            string mime = "image/png";
            if (path.EndsWith(".jpg", StringComparison.OrdinalIgnoreCase) ||
                path.EndsWith(".jpeg", StringComparison.OrdinalIgnoreCase)) mime = "image/jpeg";
            else if (path.EndsWith(".webp", StringComparison.OrdinalIgnoreCase)) mime = "image/webp";
            return "data:" + mime + ";base64," + Convert.ToBase64String(File.ReadAllBytes(path));
        }

        /// <summary>常驻页面：引擎 + async 渲染函数（awaitPromise 一步完成，免 4ms 轮询）。</summary>
        internal static string PageHtml()
        {
            if (_page != null) return _page;
            var sb = new StringBuilder(EngineSource().Length + 4096);
            sb.Append("<!doctype html><html><head><meta charset=\"utf-8\"><style>");
            sb.Append("html,body{margin:0;padding:0;width:100%;height:100%;background:transparent;overflow:hidden}");
            sb.Append("canvas{display:block;position:absolute;left:0;top:0}</style></head><body>");
            sb.Append("<canvas id=\"gl\"></canvas><script>").Append(EngineSource()).Append("</script>");
            sb.Append(@"<script>
window.__LG_SEQ_NO__=0;
function __lgEnsure(w,h){
  var c=document.getElementById('gl');
  var lg=window.__lg;
  if(!lg||lg.contextLost||(lg.gl&&lg.gl.isContextLost())){
    if(lg&&lg.dispose){try{lg.dispose();}catch(_){}}
    lg=window.__lg=new LiquidGlass(c);
  }
  lg.configure(w,h);
  return lg;
}
function __lgLoadImg(url){
  return new Promise(function(res,rej){
    var img=new Image();
    img.onload=function(){res(img);};
    img.onerror=function(){rej(new Error('背景解码失败'));};
    img.src=url;
  });
}
window.__lgRender=function(job){
  var seq=++window.__LG_SEQ_NO__;
  var W=Math.max(2,Math.round(job.w)),H=Math.max(2,Math.round(job.h));
  return __lgLoadImg(job.bg).then(function(img){
    if(seq!==window.__LG_SEQ_NO__) return '';
    var lg=__lgEnsure(W,H);
    lg.setBackground({type:'image',el:img});
    lg.setCards([job.card]);
    lg.render(0,{present:false});
    lg.present({alpha:true});
    return lg.canvas.toDataURL('image/png');
  });
};
window.__lgSeq=function(bgUrl,w,h){
  var seq=++window.__LG_SEQ_NO__;
  var W=Math.max(2,Math.round(w)),H=Math.max(2,Math.round(h));
  return __lgLoadImg(bgUrl).then(function(img){
    if(seq!==window.__LG_SEQ_NO__) return 'stale';
    var lg=__lgEnsure(W,H);
    lg.setBackground({type:'image',el:img});
    return 'ok';
  });
};
window.__lgFrame=function(card){
  var lg=window.__lg;
  if(!lg) throw new Error('引擎未初始化');
  lg.setCards([card]);
  lg.render(0,{cacheBlur:true});
  var q=(window.__LG_Q__!=null)?window.__LG_Q__:0.92;
  return lg.canvas.toDataURL('image/jpeg',q);
};
</script></body></html>");
            _page = sb.ToString();
            return _page;
        }

        /// <summary>批量渲染：优先走原生多线程引擎（毫秒级、零进程），单项失败时仅对该项回退 CDP。</summary>
        public static List<byte[]> RenderMany(List<Browser.Job> jobs)
        {
            var result = new List<byte[]>();
            if (jobs == null || jobs.Count == 0) return result;

            var fallbackIdx = new List<int>();
            var fallbackJobs = new List<Browser.Job>();
            for (int i = 0; i < jobs.Count; i++)
            {
                var j = jobs[i];
                try
                {
                    byte[] png = null;
                    if (j.BgSurface != null)
                        png = NativeGlassEngine.RenderPng(j.BgSurface, j.Card);
                    else if (!string.IsNullOrEmpty(j.BgPath))
                        png = NativeGlassEngine.RenderPngFromFile(j.BgPath, j.Card);
                    if (png != null && png.Length > 0)
                    {
                        result.Add(png);
                        continue;
                    }
                }
                catch (Exception ex)
                {
                    Connect.Log("native render fallback #" + i + ": " + ex.Message);
                }
                result.Add(null);
                if (!string.IsNullOrEmpty(j.BgPath))
                {
                    fallbackIdx.Add(i);
                    fallbackJobs.Add(j);
                }
            }

            if (fallbackJobs.Count == 0) return result;

            try
            {
                var shots = Browser.ShotMany(fallbackJobs);
                if (shots != null)
                {
                    for (int k = 0; k < shots.Count && k < fallbackIdx.Count; k++)
                    {
                        if (shots[k] != null) result[fallbackIdx[k]] = shots[k];
                    }
                }
            }
            catch (Exception ex)
            {
                Connect.Log("CDP 渲染失败，逐项回退一次性截图：" + ex.Message);
            }

            for (int k = 0; k < fallbackIdx.Count; k++)
            {
                int idx = fallbackIdx[k];
                if (result[idx] != null) continue;
                var j = fallbackJobs[k];
                try { result[idx] = LegacyShot(BuildHtml(j.BgPath, j.W, j.H, new List<Dictionary<string, object>> { j.Card }), j.W, j.H); }
                catch (Exception ex) { Connect.Log("兜底渲染失败：" + ex.Message); }
            }
            return result;
        }

        public static byte[] RenderOne(string bgPath, int w, int h, Dictionary<string, object> card)
        {
            var jobs = new List<Browser.Job> { new Browser.Job { W = w, H = h, BgPath = bgPath, Card = card } };
            var r = RenderMany(jobs);
            return r.Count > 0 ? r[0] : null;
        }

        private static string BuildHtml(string bgPath, int w, int h, List<Dictionary<string, object>> cards)
        {
            string url = DataUrl(bgPath);
            var job = new Dictionary<string, object>
            {
                {"w", w}, {"h", h}, {"alpha", true}, {"cards", cards}
            };

            var sb = new StringBuilder(EngineSource().Length + url.Length + 4096);
            sb.Append("<!doctype html><html><head><meta charset=\"utf-8\"><title>LG_RENDER</title>");
            sb.Append("<style>html,body{margin:0;padding:0;width:100%;height:100%;background:transparent;overflow:hidden}");
            sb.Append("canvas{display:block;position:absolute;left:0;top:0}#lg-bg{display:none}");
            sb.Append("#err{position:absolute;left:0;top:0;padding:8px;font:12px monospace;color:#b00;background:#fff;white-space:pre-wrap}</style></head><body>");
            sb.Append("<img id=\"lg-bg\" src=\"").Append(url).Append("\">");
            sb.Append("<canvas id=\"gl\"></canvas><script>").Append(EngineSource()).Append("</script>");
            sb.Append("<script>window.__LG_JOB__=").Append(Json.Write(job)).Append(";</script>");
            sb.Append(@"<script>
(function(){
  function fail(e){var msg=String((e&&(e.stack||e.message))||e);var d=document.createElement('div');d.id='err';d.textContent='ERR '+msg;document.body.appendChild(d);window.__LG_ERR__=msg;}
  function run(){
    try{
      var j=window.__LG_JOB__, W=Math.max(2,Math.round(j.w)), H=Math.max(2,Math.round(j.h));
      var img=document.getElementById('lg-bg');
      if(!img.naturalWidth) throw new Error('background not decoded');
      var c=document.getElementById('gl');
      var lg=new LiquidGlass(c); lg.configure(W,H);
      lg.setBackground({type:'image',el:img}); lg.setCards(j.cards||[]); lg.render(0,{present:false});
      lg.present({alpha:j.alpha!==false});
      window.__LG_DONE__=true; document.title='LG_READY';
    }catch(e){ fail(e); }
  }
  if(document.readyState==='complete') run(); else window.addEventListener('load', run);
})();
</script></body></html>");
            return sb.ToString();
        }

        /* 兜底：一次性无头截图（仅在原生与 CDP 均不可用时触发） */
        private static byte[] LegacyShot(string html, int w, int h)
        {
            string dir = Path.Combine(AppDir, "render");
            Directory.CreateDirectory(dir);
            string tmpHtml = Path.Combine(dir, "_job_" + Guid.NewGuid().ToString("N") + ".html");
            File.WriteAllText(tmpHtml, html, new UTF8Encoding(false));

            string outPng = Path.Combine(Path.GetTempPath(), "LiquidGlassWork", "legacy_" + Guid.NewGuid().ToString("N") + ".png");
            Directory.CreateDirectory(Path.GetDirectoryName(outPng));

            string exe = FindBrowser();
            if (exe == null) throw new Exception("找不到 Microsoft Edge 或 Chrome，无法渲染。");

            string profile = Path.Combine(Path.GetTempPath(), "LiquidGlassWork", "legprof_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(profile);

            var args = new StringBuilder();
            args.Append("--headless=new --disable-extensions --disable-sync --no-first-run --no-default-browser-check ");
            args.Append("--hide-scrollbars --force-device-scale-factor=1 --default-background-color=00000000 ");
            args.Append("--window-size=").Append(w).Append(",").Append(h).Append(" ");
            args.Append("--screenshot=\"").Append(outPng).Append("\" ");
            args.Append("--virtual-time-budget=20000 ");
            args.Append("--user-data-dir=\"").Append(profile).Append("\" ");
            args.Append("\"").Append(new Uri(tmpHtml).AbsoluteUri).Append("\"");

            string err = "";
            try
            {
                using (var p = Process.Start(new ProcessStartInfo
                {
                    FileName = exe, Arguments = args.ToString(), UseShellExecute = false,
                    CreateNoWindow = true, RedirectStandardError = true, RedirectStandardOutput = true
                }))
                {
                    var sw = Stopwatch.StartNew();
                    var outTask = p.StandardOutput.ReadToEndAsync();
                    var errTask = p.StandardError.ReadToEndAsync();
                    while (!p.HasExited && sw.ElapsedMilliseconds < 120000)
                    {
                        Thread.Sleep(60);
                        if (File.Exists(outPng)) { try { p.WaitForExit(4000); } catch { } break; }
                    }
                    if (!p.HasExited) { try { p.Kill(); p.WaitForExit(2000); } catch { } }
                    try { err = errTask.Result; } catch { }
                    try { var _ = outTask.Result; } catch { }
                }

                if (!File.Exists(outPng))
                    throw new Exception("渲染没有产出图片。\r\n" + Tail(err, 400));

                return File.ReadAllBytes(outPng);
            }
            finally
            {
                try { File.Delete(tmpHtml); } catch { }
                try { if (File.Exists(outPng)) File.Delete(outPng); } catch { }
                try { if (Directory.Exists(profile)) Directory.Delete(profile, true); } catch { }
            }
        }

        internal static string Tail(string s, int n)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return s.Length <= n ? s : s.Substring(s.Length - n);
        }

        internal static string FindBrowser()
        {
            var cands = new List<string>();
            string pf = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
            string pf86 = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86);
            string local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            cands.Add(Path.Combine(pf86, @"Microsoft\Edge\Application\msedge.exe"));
            cands.Add(Path.Combine(pf, @"Microsoft\Edge\Application\msedge.exe"));
            cands.Add(Path.Combine(local, @"Microsoft\Edge\Application\msedge.exe"));
            cands.Add(Path.Combine(pf, @"Google\Chrome\Application\chrome.exe"));
            cands.Add(Path.Combine(pf86, @"Google\Chrome\Application\chrome.exe"));
            cands.Add(Path.Combine(local, @"Google\Chrome\Application\chrome.exe"));
            foreach (var c in cands) if (File.Exists(c)) return c;
            return null;
        }
    }

    /* ---------------- 常驻浏览器（备选通道）：修全 CDP/超时/LOH/孤儿进程 Bug ---------------- */
    internal static partial class Browser
    {
        internal class Job
        {
            public int W, H;
            public string BgPath;
            public NativeGlassEngine.BgraSurface BgSurface;
            public Dictionary<string, object> Card;
        }

        private static readonly object Gate = new object();
        private static readonly object ProfileCleanLock = new object();
        private static readonly JavaScriptSerializer Ser = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };
        private static readonly byte[] RecvBuf = new byte[256 * 1024]; // 复用接收缓冲区，消除 LOH 频繁分配
        private static Process _proc;
        private static int _port;
        private static string _profile;
        private static ClientWebSocket _ws;
        private static string _targetId;
        private static int _msgId;

        static Browser()
        {
            try { System.Net.ServicePointManager.DefaultConnectionLimit = 64; } catch { }
            try { System.Net.ServicePointManager.Expect100Continue = false; } catch { }
        }

        public static List<byte[]> ShotMany(List<Job> jobs)
        {
            lock (Gate)
            {
                Exception last = null;
                for (int attempt = 0; attempt < 2; attempt++)
                {
                    try
                    {
                        Ensure();
                        EnsurePage();
                        return Run(jobs);
                    }
                    catch (Exception ex)
                    {
                        last = ex;
                        Connect.Log("ShotMany #" + attempt + " " + ex.Message);
                        Reset();
                    }
                }
                throw last ?? new Exception("渲染失败");
            }
        }

        private static List<byte[]> Run(List<Job> jobs)
        {
            var list = new List<byte[]>(jobs.Count);
            foreach (var j in jobs)
            {
                var job = new Dictionary<string, object>
                {
                    {"w", j.W}, {"h", j.H}, {"bg", Renderer.DataUrl(j.BgPath)}, {"card", j.Card}
                };
                // awaitPromise 一步渲染并直接返回 canvas.toDataURL('image/png')，零轮询零视口重建
                string raw = SendRaw("Runtime.evaluate", P(
                    "expression", "window.__lgRender(" + Json.Write(job) + ")",
                    "awaitPromise", true,
                    "returnByValue", true));
                if (raw.IndexOf("\"exceptionDetails\"", StringComparison.Ordinal) >= 0)
                    throw new Exception("渲染 JS 异常：" + Renderer.Tail(raw, 240));
                int k = raw.IndexOf("base64,", StringComparison.Ordinal);
                if (k < 0) throw new Exception("渲染返回异常：" + Renderer.Tail(raw, 200));
                k += 7;
                int e = raw.IndexOf('"', k);
                if (e <= k) throw new Exception("渲染数据截断");
                list.Add(Convert.FromBase64String(raw.Substring(k, e - k)));
            }
            return list;
        }

        private static void CheckEval(Dictionary<string, object> msg, string ctx)
        {
            if (msg == null) throw new Exception(ctx + "（空响应）");
            if (msg.ContainsKey("error") && msg["error"] != null)
                throw new Exception(ctx + "：" + Json.Write(msg["error"]));
            var res = msg.ContainsKey("result") ? msg["result"] as Dictionary<string, object> : null;
            if (res != null && res.ContainsKey("exceptionDetails") && res["exceptionDetails"] != null)
                throw new Exception(ctx + "：" + Json.Write(res["exceptionDetails"]));
        }

        private static object Value(Dictionary<string, object> msg)
        {
            try
            {
                var result = msg["result"] as Dictionary<string, object>;
                var inner = result["result"] as Dictionary<string, object>;
                return inner["value"];
            }
            catch { return null; }
        }

        private static string FrameId(Dictionary<string, object> tree)
        {
            try
            {
                var result = tree["result"] as Dictionary<string, object>;
                var ft = result["frameTree"] as Dictionary<string, object>;
                var frame = ft["frame"] as Dictionary<string, object>;
                return Convert.ToString(frame["id"]);
            }
            catch { return null; }
        }

        private static Dictionary<string, object> P(params object[] kv)
        {
            var d = new Dictionary<string, object>();
            for (int i = 0; i + 1 < kv.Length; i += 2) d[Convert.ToString(kv[i])] = kv[i + 1];
            return d;
        }

        private static void EnsurePage()
        {
            if (_ws != null && _ws.State == WebSocketState.Open && _targetId != null)
            {
                try
                {
                    var ping = Send("Runtime.evaluate", P("expression", "typeof window.__lgRender", "returnByValue", true));
                    if (Convert.ToString(Value(ping)) == "function") return;
                }
                catch { }
            }
            ResetPage();

            string created = HttpPut("http://127.0.0.1:" + _port + "/json/new?about:blank");
            var t = Ser.DeserializeObject(created) as Dictionary<string, object>;
            if (t == null) throw new Exception("新建标签页失败");
            _targetId = Convert.ToString(t["id"]);
            string wsUrl = Convert.ToString(t["webSocketDebuggerUrl"]);

            _ws = new ClientWebSocket();
            try { _ws.Options.KeepAliveInterval = TimeSpan.FromSeconds(20); } catch { }
            using (var cts = new CancellationTokenSource(8000))
            {
                try { _ws.ConnectAsync(new Uri(wsUrl), cts.Token).GetAwaiter().GetResult(); }
                catch (OperationCanceledException) { throw new TimeoutException("连接调试端口超时"); }
            }

            Send("Page.enable", null);
            Send("Emulation.setDefaultBackgroundColorOverride", P("color", P("r", 0, "g", 0, "b", 0, "a", 0)));

            var tree = Send("Page.getFrameTree", null);
            string frameId = FrameId(tree);
            if (frameId == null) throw new Exception("取不到 frameId");
            Send("Page.setDocumentContent", P("frameId", frameId, "html", Renderer.PageHtml()));

            bool ready = false;
            for (int i = 0; i < 200; i++)
            {
                var r = Send("Runtime.evaluate", P("expression", "typeof window.__lgRender", "returnByValue", true));
                if (Convert.ToString(Value(r)) == "function") { ready = true; break; }
                Thread.Sleep(5);
            }
            if (!ready) throw new Exception("渲染页面脚本未就绪");
        }

        private static void Ensure()
        {
            if (_port > 0 && _proc != null)
            {
                bool exited = true;
                try { exited = _proc.HasExited; } catch { }
                if (!exited)
                {
                    try
                    {
                        string v = HttpGet("http://127.0.0.1:" + _port + "/json/version");
                        if (!string.IsNullOrEmpty(v)) return;
                    }
                    catch { }
                }
            }
            Reset();

            string exe = Renderer.FindBrowser();
            if (exe == null) throw new Exception("找不到 Microsoft Edge 或 Chrome。");

            _port = FreePort();
            string root = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "LiquidGlass");
            string profile = Path.Combine(root, "browser_" + Process.GetCurrentProcess().Id);
            Directory.CreateDirectory(profile);
            _profile = profile;

            string keep = profile;
            ThreadPool.QueueUserWorkItem(delegate
            {
                lock (ProfileCleanLock) { KillOrphanBrowsers(); CleanupProfiles(root, keep); }
            });

            var args = "--headless=new --remote-debugging-port=" + _port +
                       " --user-data-dir=\"" + profile + "\" --no-first-run --no-default-browser-check" +
                       " --disable-extensions --disable-sync --hide-scrollbars" +
                       " --disk-cache-size=8388608 --media-cache-size=1048576" +
                       " --disable-application-cache" +
                       " --disable-features=Translate,OptimizationHints,MediaRouter" +
                       " --force-device-scale-factor=1 --default-background-color=00000000 about:blank";

            _proc = Process.Start(new ProcessStartInfo
            {
                FileName = exe, Arguments = args, UseShellExecute = false, CreateNoWindow = true
            });

            string lastErr = "";
            bool up = false;
            for (int i = 0; i < 60; i++)
            {
                try { if (_proc.HasExited) { lastErr = "进程提前退出 code=" + _proc.ExitCode; break; } } catch { }
                try
                {
                    string ver = HttpGet("http://127.0.0.1:" + _port + "/json/version");
                    if (!string.IsNullOrEmpty(ver)) { up = true; break; }
                }
                catch (Exception ex) { lastErr = ex.GetType().Name + ":" + ex.Message; }
                Thread.Sleep(100);
            }
            if (!up)
            {
                Reset();
                throw new Exception("无头浏览器启动失败 port=" + _port + " err=" + lastErr);
            }
        }

        private static void KillOrphanBrowsers()
        {
            try
            {
                string hostName = Process.GetCurrentProcess().ProcessName;
                string rootPrefix = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "LiquidGlass", "browser_");
                using (var q = new System.Management.ManagementObjectSearcher(
                    "SELECT ProcessId, CommandLine FROM Win32_Process WHERE Name='msedge.exe' OR Name='chrome.exe'"))
                using (var col = q.Get())
                {
                    foreach (System.Management.ManagementBaseObject mo in col)
                    {
                        using (mo)
                        {
                            string cmd = Convert.ToString(mo["CommandLine"]);
                            if (string.IsNullOrEmpty(cmd)) continue;
                            int k = cmd.IndexOf(rootPrefix, StringComparison.OrdinalIgnoreCase);
                            if (k < 0) continue;
                            int p = k + rootPrefix.Length, owner = 0;
                            while (p < cmd.Length && char.IsDigit(cmd[p])) { owner = owner * 10 + (cmd[p] - '0'); p++; }
                            if (owner <= 0) continue;
                            bool alive = false;
                            try
                            {
                                using (var pr = Process.GetProcessById(owner))
                                {
                                    alive = string.Equals(pr.ProcessName, "POWERPNT", StringComparison.OrdinalIgnoreCase) ||
                                            string.Equals(pr.ProcessName, hostName, StringComparison.OrdinalIgnoreCase);
                                }
                            }
                            catch { }
                            if (alive) continue;
                            try
                            {
                                int self = Convert.ToInt32(mo["ProcessId"]);
                                using (var bp = Process.GetProcessById(self)) bp.Kill();
                                Connect.Log("kill orphan browser " + self + " (owner " + owner + " 已退出)");
                            }
                            catch { }
                        }
                    }
                }
            }
            catch (Exception ex) { Connect.Log("kill orphan browsers " + ex.Message); }
        }

        private static void KillBrowsersUsingProfile(string profileDir)
        {
            if (string.IsNullOrEmpty(profileDir)) return;
            try
            {
                using (var q = new System.Management.ManagementObjectSearcher(
                    "SELECT ProcessId, CommandLine FROM Win32_Process WHERE Name='msedge.exe' OR Name='chrome.exe'"))
                using (var col = q.Get())
                {
                    foreach (System.Management.ManagementBaseObject mo in col)
                    {
                        using (mo)
                        {
                            string cmd = Convert.ToString(mo["CommandLine"]);
                            if (string.IsNullOrEmpty(cmd)) continue;
                            if (cmd.IndexOf(profileDir, StringComparison.OrdinalIgnoreCase) < 0) continue;
                            try
                            {
                                int self = Convert.ToInt32(mo["ProcessId"]);
                                using (var bp = Process.GetProcessById(self)) bp.Kill();
                            }
                            catch { }
                        }
                    }
                }
            }
            catch { }
        }

        private static void CleanupProfiles(string root, string keep)
        {
            try
            {
                if (!Directory.Exists(root)) return;
                string hostName = Process.GetCurrentProcess().ProcessName;
                int selfPid = Process.GetCurrentProcess().Id;
                var left = new List<string>();
                foreach (var d in Directory.GetDirectories(root, "browser_*"))
                {
                    if (!string.IsNullOrEmpty(keep) && string.Equals(d, keep, StringComparison.OrdinalIgnoreCase)) continue;
                    try
                    {
                        bool stale = true;
                        int pid;
                        if (int.TryParse(Path.GetFileName(d).Substring("browser_".Length), out pid))
                        {
                            if (pid == selfPid && !string.IsNullOrEmpty(keep)) { left.Add(d); continue; }
                            try
                            {
                                using (var pr = Process.GetProcessById(pid))
                                {
                                    stale = !string.Equals(pr.ProcessName, "POWERPNT", StringComparison.OrdinalIgnoreCase) &&
                                            !string.Equals(pr.ProcessName, hostName, StringComparison.OrdinalIgnoreCase);
                                }
                            }
                            catch { stale = true; }
                        }
                        if (stale) { Directory.Delete(d, true); Connect.Log("clean profile " + Path.GetFileName(d)); }
                        else left.Add(d);
                    }
                    catch { left.Add(d); }
                }

                long total = 0;
                var info = new List<KeyValuePair<DateTime, string>>();
                foreach (var d in left)
                {
                    try
                    {
                        foreach (var f in Directory.GetFiles(d, "*", SearchOption.AllDirectories))
                        { try { total += new FileInfo(f).Length; } catch { } }
                        info.Add(new KeyValuePair<DateTime, string>(Directory.GetLastWriteTimeUtc(d), d));
                    }
                    catch { }
                }
                if (total > 1200L * 1024 * 1024 && info.Count > 2)
                {
                    info.Sort((a, b) => b.Key.CompareTo(a.Key));
                    for (int i = 2; i < info.Count; i++)
                    {
                        try { Directory.Delete(info[i].Value, true); Connect.Log("clean profile (over quota) " + Path.GetFileName(info[i].Value)); }
                        catch { }
                    }
                }
            }
            catch { }

            SweepWorkDir();
        }

        internal static void SweepWorkDir()
        {
            try
            {
                var di = new DirectoryInfo(Connect.WorkDir);
                if (!di.Exists) return;
                var now = DateTime.UtcNow;
                foreach (var f in di.GetFiles())
                {
                    try { if ((now - f.LastWriteTimeUtc).TotalMinutes > 30) f.Delete(); }
                    catch { }
                }
            }
            catch { }
        }

        private static void ResetPage()
        {
            try { if (_ws != null) { _ws.Abort(); _ws.Dispose(); } } catch { }
            _ws = null;
            if (_targetId != null && _port > 0)
            {
                try { HttpGet("http://127.0.0.1:" + _port + "/json/close/" + _targetId); } catch { }
            }
            _targetId = null;
        }

        private static void Reset()
        {
            ResetPage();
            try
            {
                if (_proc != null)
                {
                    if (!_proc.HasExited) { _proc.Kill(); _proc.WaitForExit(2000); }
                    _proc.Dispose();
                }
            }
            catch { }
            _proc = null;
            _port = 0;
            KillProfile();
        }

        private static void KillProfile()
        {
            string dir = _profile;
            _profile = null;
            if (!string.IsNullOrEmpty(dir))
            {
                KillBrowsersUsingProfile(dir);
                for (int i = 0; i < 20; i++)
                {
                    try { if (!Directory.Exists(dir)) break; Directory.Delete(dir, true); break; }
                    catch { Thread.Sleep(100); }
                }
            }
            try
            {
                string root = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "LiquidGlass");
                if (Directory.Exists(root))
                {
                    lock (ProfileCleanLock) { CleanupProfiles(root, null); }
                }
            }
            catch { }
        }

        public static void Shutdown()
        {
            try { Reset(); } catch { }
            try { SweepWorkDir(); } catch { }
        }

        private static int FreePort()
        {
            var l = new System.Net.Sockets.TcpListener(System.Net.IPAddress.Loopback, 0);
            l.Start();
            int port = ((System.Net.IPEndPoint)l.LocalEndpoint).Port;
            l.Stop();
            return port;
        }

        private static string HttpGet(string url)
        {
            var req = (System.Net.HttpWebRequest)System.Net.WebRequest.Create(url);
            req.Timeout = 2000;
            req.Proxy = null;
            req.KeepAlive = false;
            using (var resp = (System.Net.HttpWebResponse)req.GetResponse())
            using (var sr = new StreamReader(resp.GetResponseStream(), Encoding.UTF8))
                return sr.ReadToEnd();
        }

        private static string HttpPut(string url)
        {
            var req = (System.Net.HttpWebRequest)System.Net.WebRequest.Create(url);
            req.Method = "PUT";
            req.Timeout = 4000;
            req.Proxy = null;
            req.KeepAlive = false;
            req.ContentLength = 0;
            using (var resp = (System.Net.HttpWebResponse)req.GetResponse())
            using (var sr = new StreamReader(resp.GetResponseStream(), Encoding.UTF8))
                return sr.ReadToEnd();
        }

        private static Dictionary<string, object> Send(string method, Dictionary<string, object> pars)
        {
            string text = SendRaw(method, pars);
            var obj = Ser.DeserializeObject(text) as Dictionary<string, object>;
            if (obj != null && obj.ContainsKey("error") && obj["error"] != null)
                throw new Exception("CDP " + method + " 失败：" + Json.Write(obj["error"]));
            return obj;
        }

        private static bool IsResponseForId(string json, int id)
        {
            // 仅匹配顶层 {"id":<id>, 或 {"id":<id>}，防止 "id":1 误匹配 "id":10 或载荷内字符串
            if (string.IsNullOrEmpty(json) || json.Length < 8) return false;
            string prefix = "{\"id\":" + id;
            if (!json.StartsWith(prefix, StringComparison.Ordinal)) return false;
            if (json.Length == prefix.Length) return false;
            char next = json[prefix.Length];
            return next == ',' || next == '}' || next == ' ';
        }

        private static string SendRaw(string method, Dictionary<string, object> pars)
        {
            if (_ws == null) throw new Exception("调试连接未建立");
            int id = ++_msgId;
            var msg = new Dictionary<string, object> { { "id", id }, { "method", method } };
            if (pars != null) msg["params"] = pars;

            byte[] data = Encoding.UTF8.GetBytes(Ser.Serialize(msg));
            using (var cts = new CancellationTokenSource(15000))
            {
                try
                {
                    _ws.SendAsync(new ArraySegment<byte>(data), WebSocketMessageType.Text, true, cts.Token)
                        .GetAwaiter().GetResult();
                }
                catch (OperationCanceledException)
                {
                    try { _ws.Abort(); } catch { }
                    throw new TimeoutException("发送超时 " + method);
                }
            }

            var deadline = DateTime.UtcNow.AddSeconds(30);
            while (DateTime.UtcNow < deadline)
            {
                string text = Receive(deadline);
                if (text == null) continue;
                if (IsResponseForId(text, id))
                {
                    if (text.Length < 4096 && text.IndexOf("\"error\":{", StringComparison.Ordinal) >= 0)
                        throw new Exception("CDP " + method + " 错误：" + text);
                    return text;
                }
            }
            throw new TimeoutException("等待响应超时 " + method);
        }

        private static string Receive(DateTime deadline)
        {
            using (var ms = new MemoryStream(65536))
            {
                while (true)
                {
                    int remain = (int)(deadline - DateTime.UtcNow).TotalMilliseconds;
                    if (remain <= 0) { try { _ws.Abort(); } catch { } throw new TimeoutException("读取超时"); }
                    using (var cts = new CancellationTokenSource(remain))
                    {
                        WebSocketReceiveResult r;
                        try
                        {
                            r = _ws.ReceiveAsync(new ArraySegment<byte>(RecvBuf), cts.Token).GetAwaiter().GetResult();
                        }
                        catch (OperationCanceledException)
                        {
                            try { _ws.Abort(); } catch { }
                            throw new TimeoutException("读取超时");
                        }
                        if (r.MessageType == WebSocketMessageType.Close) throw new Exception("调试连接已关闭");
                        ms.Write(RecvBuf, 0, r.Count);
                        if (r.EndOfMessage) break;
                    }
                }
                return Encoding.UTF8.GetString(ms.GetBuffer(), 0, (int)ms.Length);
            }
        }
    }
}
