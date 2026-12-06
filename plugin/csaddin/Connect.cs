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
                var arr = d["tintColor"] as object[];
                if (arr != null && arr.Length >= 3)
                    p.tintColor = new double[] { ToD(arr[0], 1), ToD(arr[1], 1), ToD(arr[2], 1) };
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

            Add(d, "标准玻璃", 36, 4, 22, 54, 1.52, 0, .55, .20, .04, 1.15, .50, 16, .55, .12, new double[] { 1, 1, 1 });
            Add(d, "磨砂玻璃", 28, 4, 14, 20, 1.35, 40, .40, .14, .26, .45, .34, 10, .72, .62, new double[] { 1, 1, 1 });
            Add(d, "水晶高透", 40, 5, 40, 82, 1.62, 4, 1.05, .90, .02, 1.35, .56, 18, .25, .10, new double[] { 1, 1, 1 });
            Add(d, "烟熏深色", 34, 4, 28, 46, 1.45, 22, .70, .28, .50, .75, .60, 16, .60, .38, new double[] { .10, .12, .18 });
            Add(d, "胶囊按钮", 999, 2, 15, 26, 1.42, 20, .58, .30, .10, 1.20, .40, 8, .35, .18, new double[] { 1, 1, 1 });
            Add(d, "白雾面板", 30, 4, 18, 30, 1.30, 34, .45, .18, .60, .60, .28, 12, .45, .55, new double[] { 1, 1, 1 });
            Add(d, "冰晶", 42, 5.5, 34, 60, 1.58, 8, .90, 1.30, .06, 1.35, .50, 14, .35, .30, new double[] { .86, .94, 1.0 });
            Add(d, "液态金属", 32, 4.5, 36, 62, 1.48, 6, 1.05, .25, .55, 1.50, .55, 16, .50, .12, new double[] { .60, .65, .72 });
            Add(d, "玻璃砖", 24, 3.4, 56, 92, 1.55, 16, 1.30, .60, .05, .95, .62, 20, .65, .42, new double[] { 1, 1, 1 });

            // 色散范围（0 = 只贴边一条细线，1 = 伸到卡片里面一大片）。
            // 以前全部留 0，等于每个预设都只有 2px 的彩边，"范围"这个参数形同虚设。
            d["标准玻璃"].dispDepth = .15;
            // 边缘放大拉到接近 iOS：弧边更宽、透镜更厚、整体略放大（原来 .013 几乎看不出）
            d["标准玻璃"].mag = .04;
            d["磨砂玻璃"].dispDepth = .30;
            d["水晶高透"].dispDepth = .55;
            d["烟熏深色"].dispDepth = .35;
            d["胶囊按钮"].dispDepth = .20;
            d["白雾面板"].dispDepth = .25;
            d["冰晶"].dispDepth = .70;
            d["液态金属"].dispDepth = .60;
            d["玻璃砖"].dispDepth = .50;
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
    public partial class Connect : IDTExtensibility2, IRibbonExtensibility
    {
        private static readonly string LogPath = Path.Combine(Path.GetTempPath(), "lg_addin.log");
        private static dynamic _app;
        private static GlassParams _last = Materials.Get("标准玻璃");

        internal static void Log(string msg)
        {
            try { File.AppendAllText(LogPath, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "  " + msg + "\r\n"); }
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
                string d = Path.Combine(Path.GetTempPath(), "LiquidGlassWork");
                Directory.CreateDirectory(d);
                return d;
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
      <button id=""LGApply"" label=""应用玻璃"" size=""large"" imageMso=""PictureInsertFromFile""
              onAction=""OnApply"" screentip=""把选中的形状变成液态玻璃""
              supertip=""按选中形状的真实轮廓渲染玻璃。玻璃只折射它自己那一层之下的内容，文字留在玻璃上面。""/>
      <button id=""LGUpdate"" label=""更新"" size=""large"" imageMso=""Refresh""
              onAction=""OnUpdate"" screentip=""按当前状态重新渲染""
              supertip=""形状挪动、背景改过或改过参数后，重新截背景、重新渲染，玻璃会跟着走。""/>
      <button id=""LGRemove"" label=""移除"" size=""large"" imageMso=""Delete""
              onAction=""OnRemove"" screentip=""移除玻璃""
              supertip=""删掉玻璃并恢复形状原来的填充与线条。""/>
    </group>
    <group id=""LGGroupMat"" label=""预设材质"">
      <menu id=""LGMat"" label=""材质"" size=""large"" imageMso=""ShapeStylesGallery""
            screentip=""九种现成玻璃，打勾的是当前这块玻璃用的材质"">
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
    <group id=""LGGroupShape"" label=""形状与折射"">
      <box id=""LGX_bezel"" boxStyle=""horizontal"">
        <editBox id=""LGE_bezel"" label=""弧边宽度"" sizeString=""000"" getText=""GetParamText"" onChange=""OnParamChange""
                 supertip=""0 - 120：边上那圈折射带有多宽，越大越「厚边」。""/>
        <button id=""LGMinus_bezel"" label=""−"" onAction=""OnParamStep"" screentip=""弧边宽度 减一档（Ctrl 一次 10 档）""/>
        <button id=""LGPlus_bezel"" label=""+"" onAction=""OnParamStep"" screentip=""弧边宽度 加一档（Ctrl 一次 10 档）""/>
      </box>
      <box id=""LGX_refract"" boxStyle=""horizontal"">
        <editBox id=""LGE_refract"" label=""折射力度"" sizeString=""000"" getText=""GetParamText"" onChange=""OnParamChange""
                 supertip=""0 - 250：边缘弯折的强弱，越大越像凸透镜。""/>
        <button id=""LGMinus_refract"" label=""−"" onAction=""OnParamStep"" screentip=""折射力度 减一档（Ctrl 一次 10 档）""/>
        <button id=""LGPlus_refract"" label=""+"" onAction=""OnParamStep"" screentip=""折射力度 加一档（Ctrl 一次 10 档）""/>
      </box>
      <box id=""LGX_thickness"" boxStyle=""horizontal"">
        <editBox id=""LGE_thickness"" label=""透镜厚度"" sizeString=""000"" getText=""GetParamText"" onChange=""OnParamChange""
                 supertip=""0 - 160：光程长短，影响整体扭曲与中心缩放。""/>
        <button id=""LGMinus_thickness"" label=""−"" onAction=""OnParamStep"" screentip=""透镜厚度 减一档（Ctrl 一次 10 档）""/>
        <button id=""LGPlus_thickness"" label=""+"" onAction=""OnParamStep"" screentip=""透镜厚度 加一档（Ctrl 一次 10 档）""/>
      </box>
      <labelControl id=""LGGap1"" label="" ""/>
      <labelControl id=""LGGap2"" label="" ""/>
      <labelControl id=""LGGap3"" label="" ""/>
      <box id=""LGX_mag"" boxStyle=""horizontal"">
        <editBox id=""LGE_mag"" label=""内容缩放"" sizeString=""000"" getText=""GetParamText"" onChange=""OnParamChange""
                 supertip=""-60 - 80：玻璃里看到的背景相对放大或缩小。""/>
        <button id=""LGMinus_mag"" label=""−"" onAction=""OnParamStep"" screentip=""内容缩放 减一档（Ctrl 一次 10 档）""/>
        <button id=""LGPlus_mag"" label=""+"" onAction=""OnParamStep"" screentip=""内容缩放 加一档（Ctrl 一次 10 档）""/>
      </box>
      <box id=""LGX_blur"" boxStyle=""horizontal"">
        <editBox id=""LGE_blur"" label=""背景模糊"" sizeString=""000"" getText=""GetParamText"" onChange=""OnParamChange""
                 supertip=""0 - 60：高斯模糊的强度，0 表示背景完全清楚。""/>
        <button id=""LGMinus_blur"" label=""−"" onAction=""OnParamStep"" screentip=""背景模糊 减一档（Ctrl 一次 10 档）""/>
        <button id=""LGPlus_blur"" label=""+"" onAction=""OnParamStep"" screentip=""背景模糊 加一档（Ctrl 一次 10 档）""/>
      </box>
      <box id=""LGX_dispersion"" boxStyle=""horizontal"">
        <editBox id=""LGE_dispersion"" label=""彩虹色散"" sizeString=""000"" getText=""GetParamText"" onChange=""OnParamChange""
                 supertip=""0 - 150：边缘彩虹边的浓度。""/>
        <button id=""LGMinus_dispersion"" label=""−"" onAction=""OnParamStep"" screentip=""彩虹色散 减一档（Ctrl 一次 10 档）""/>
        <button id=""LGPlus_dispersion"" label=""+"" onAction=""OnParamStep"" screentip=""彩虹色散 加一档（Ctrl 一次 10 档）""/>
      </box>
      <labelControl id=""LGGap4"" label="" ""/>
      <labelControl id=""LGGap5"" label="" ""/>
      <labelControl id=""LGGap6"" label="" ""/>
      <box id=""LGX_dispDepth"" boxStyle=""horizontal"">
        <editBox id=""LGE_dispDepth"" label=""色散范围"" sizeString=""000"" getText=""GetParamText"" onChange=""OnParamChange""
                 supertip=""0 - 100：彩虹边往内延伸多深，0 表示只在最边上。""/>
        <button id=""LGMinus_dispDepth"" label=""−"" onAction=""OnParamStep"" screentip=""色散范围 减一档（Ctrl 一次 10 档）""/>
        <button id=""LGPlus_dispDepth"" label=""+"" onAction=""OnParamStep"" screentip=""色散范围 加一档（Ctrl 一次 10 档）""/>
      </box>
    </group>
    <group id=""LGGroupSkin"" label=""表面质感"">
      <box id=""LGX_edgeAngle"" boxStyle=""horizontal"">
        <editBox id=""LGE_edgeAngle"" label=""边缘坡度"" sizeString=""000"" getText=""GetParamText"" onChange=""OnParamChange""
                 supertip=""50 - 300：倒角的陡缓，越陡折射带越窄、越「立」。""/>
        <button id=""LGMinus_edgeAngle"" label=""−"" onAction=""OnParamStep"" screentip=""边缘坡度 减一档（Ctrl 一次 10 档）""/>
        <button id=""LGPlus_edgeAngle"" label=""+"" onAction=""OnParamStep"" screentip=""边缘坡度 加一档（Ctrl 一次 10 档）""/>
      </box>
      <box id=""LGX_tint"" boxStyle=""horizontal"">
        <editBox id=""LGE_tint"" label=""颜色浓度"" sizeString=""000"" getText=""GetParamText"" onChange=""OnParamChange""
                 supertip=""0 - 100：玻璃里掺多少颜色。""/>
        <button id=""LGMinus_tint"" label=""−"" onAction=""OnParamStep"" screentip=""颜色浓度 减一档（Ctrl 一次 10 档）""/>
        <button id=""LGPlus_tint"" label=""+"" onAction=""OnParamStep"" screentip=""颜色浓度 加一档（Ctrl 一次 10 档）""/>
      </box>
      <box id=""LGX_spec"" boxStyle=""horizontal"">
        <editBox id=""LGE_spec"" label=""高光强度"" sizeString=""000"" getText=""GetParamText"" onChange=""OnParamChange""
                 supertip=""0 - 200：边缘亮边的强度。""/>
        <button id=""LGMinus_spec"" label=""−"" onAction=""OnParamStep"" screentip=""高光强度 减一档（Ctrl 一次 10 档）""/>
        <button id=""LGPlus_spec"" label=""+"" onAction=""OnParamStep"" screentip=""高光强度 加一档（Ctrl 一次 10 档）""/>
      </box>
      <labelControl id=""LGGap7"" label="" ""/>
      <labelControl id=""LGGap8"" label="" ""/>
      <labelControl id=""LGGap9"" label="" ""/>
      <box id=""LGX_glowWidth"" boxStyle=""horizontal"">
        <editBox id=""LGE_glowWidth"" label=""高光宽度"" sizeString=""000"" getText=""GetParamText"" onChange=""OnParamChange""
                 supertip=""10 - 60：亮边收口的宽窄。""/>
        <button id=""LGMinus_glowWidth"" label=""−"" onAction=""OnParamStep"" screentip=""高光宽度 减一档（Ctrl 一次 10 档）""/>
        <button id=""LGPlus_glowWidth"" label=""+"" onAction=""OnParamStep"" screentip=""高光宽度 加一档（Ctrl 一次 10 档）""/>
      </box>
      <box id=""LGX_grain"" boxStyle=""horizontal"">
        <editBox id=""LGE_grain"" label=""纹理强度"" sizeString=""000"" getText=""GetParamText"" onChange=""OnParamChange""
                 supertip=""0 - 100：表面细颗粒的多少。""/>
        <button id=""LGMinus_grain"" label=""−"" onAction=""OnParamStep"" screentip=""纹理强度 减一档（Ctrl 一次 10 档）""/>
        <button id=""LGPlus_grain"" label=""+"" onAction=""OnParamStep"" screentip=""纹理强度 加一档（Ctrl 一次 10 档）""/>
      </box>
      <box id=""LGX_grainAngle"" boxStyle=""horizontal"">
        <editBox id=""LGE_grainAngle"" label=""纹理方向"" sizeString=""000"" getText=""GetParamText"" onChange=""OnParamChange""
                 supertip=""-180 - 180：颗粒的方向（度）。""/>
        <button id=""LGMinus_grainAngle"" label=""−"" onAction=""OnParamStep"" screentip=""纹理方向 减一档（Ctrl 一次 10 档）""/>
        <button id=""LGPlus_grainAngle"" label=""+"" onAction=""OnParamStep"" screentip=""纹理方向 加一档（Ctrl 一次 10 档）""/>
      </box>
      <labelControl id=""LGGap10"" label="" ""/>
      <labelControl id=""LGGap11"" label="" ""/>
      <labelControl id=""LGGap12"" label="" ""/>
      <box id=""LGX_grainScale"" boxStyle=""horizontal"">
        <editBox id=""LGE_grainScale"" label=""纹理粗细"" sizeString=""000"" getText=""GetParamText"" onChange=""OnParamChange""
                 supertip=""50 - 600：颗粒的大小。""/>
        <button id=""LGMinus_grainScale"" label=""−"" onAction=""OnParamStep"" screentip=""纹理粗细 减一档（Ctrl 一次 10 档）""/>
        <button id=""LGPlus_grainScale"" label=""+"" onAction=""OnParamStep"" screentip=""纹理粗细 加一档（Ctrl 一次 10 档）""/>
      </box>
    </group>
    <group id=""LGGroupLight"" label=""光影"">
      <box id=""LGX_lightDeg"" boxStyle=""horizontal"">
        <editBox id=""LGE_lightDeg"" label=""光源方向"" sizeString=""000"" getText=""GetParamText"" onChange=""OnParamChange""
                 supertip=""-180 - 180：亮边从哪边来（度）。""/>
        <button id=""LGMinus_lightDeg"" label=""−"" onAction=""OnParamStep"" screentip=""光源方向 减一档（Ctrl 一次 10 档）""/>
        <button id=""LGPlus_lightDeg"" label=""+"" onAction=""OnParamStep"" screentip=""光源方向 加一档（Ctrl 一次 10 档）""/>
      </box>
      <box id=""LGX_shadow"" boxStyle=""horizontal"">
        <editBox id=""LGE_shadow"" label=""投影浓度"" sizeString=""000"" getText=""GetParamText"" onChange=""OnParamChange""
                 supertip=""0 - 100：玻璃外投影的深浅。""/>
        <button id=""LGMinus_shadow"" label=""−"" onAction=""OnParamStep"" screentip=""投影浓度 减一档（Ctrl 一次 10 档）""/>
        <button id=""LGPlus_shadow"" label=""+"" onAction=""OnParamStep"" screentip=""投影浓度 加一档（Ctrl 一次 10 档）""/>
      </box>
    </group>
    <group id=""LGGroupAnim"" label=""动画"">
      <button id=""LGRecAnim"" label=""录制动画"" size=""large"" imageMso=""AnimationCustom""
              onAction=""OnRecordAnim"" screentip=""把这块玻璃的运动录成视频""
              supertip=""逐帧重算折射再合成视频，贴在玻璃原来的位置。PowerPoint 自带动画只能挪一张静态图，折射会僵在原地，所以这里走视频。""/>
      <button id=""LGAnimHelp"" label=""说明"" imageMso=""Help"" onAction=""OnAnimHelp""/>
    </group>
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
            Log("OnConnection " + ConnectMode);
            try { StartWatch(); } catch (Exception ex) { Log("watch start " + ex.Message); }
        }

        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
        {
            Log("OnDisconnection");
            StopWatch();
            try { Browser.Shutdown(); } catch { }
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

        /// <summary>
        /// 左键是不是按着。必须用 GetAsyncKeyState（全局物理状态），
        /// Control.MouseButtons 走的是 GetKeyState，只反映"本线程处理过的消息"，
        /// 在 PowerPoint 的 UI 线程里经常是滞后甚至一直是松开的 —— 拖动时判不出来。
        /// </summary>
        private static bool LeftDown() { return (GetAsyncKeyState(0x01) & 0x8000) != 0; }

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

        private static void OnMouseWatch(object sender, EventArgs e)
        {
            bool down = LeftDown();
            if (down && !_wasDown)
            {
                // 只记位置，先不做任何事。
                // 点功能区按钮、点参数面板、点一下形状 —— 都会让左键"按下"，
                // 以前这里立刻建配对 + BeginDragPreview，等于每次点击都把玻璃藏起来一次。
                // 万一某次松手没被这一拍捕获，玻璃就永久停在隐藏状态：
                // 页面上"没有玻璃"，而用户看到的是形状上那张图 —— 正是"选中了却说没选中"。
                // 所以现在必须"按下 + 移动超过阈值"才算拖动。
                _wasDown = true;
                _downArmed = true;
                _downPt = Cursor.Position;
                return;
            }
            if (!down && _wasDown)
            {
                // 松手：把玻璃图片摆到形状的新位置、写回 Tag、标记重渲染。
                // 注意顺序：**先挪图片再写 Tag**。以前只写 Tag 不挪图，
                // 下一拍就会判成"玻璃自己跑了"，反过来把形状拽回原位 —— 就是"松手框跳回去"。
                _wasDown = false;
                _downArmed = false;
                EndDragPreview();
                return;
            }
            if (!down) return;

            // 按着不放：真的移动了才当成拖动
            if (!_downArmed) return;
            Point p = Cursor.Position;
            if (Math.Abs(p.X - _downPt.X) < 4 && Math.Abs(p.Y - _downPt.Y) < 4) return;
            _downArmed = false;
            try
            {
                dynamic slide = CurrentSlide();
                if (slide == null) return;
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
                try { _fast.Stop(); } catch { }
                return;
            }
            // 兜底：万一某个配对一直"追不上"（图片被锁、跨页…），别让 25ms 的循环一直占着 UI 线程
            if ((DateTime.UtcNow - _fastStart).TotalSeconds > 8)
            {
                // 必须先收尾再清空：拖动预览把玻璃 Visible 设成 0 了，
                // 直接 Clear 会让它一直藏着 —— 用户看到的就是"玻璃变成一块白块"。
                EndDragPreview();
                try { _fast.Stop(); } catch { }
                _fastPairs.Clear();
                return;
            }
            bool moved = false;
            string err = null;
            foreach (var p in _fastPairs)
            {
                try
                {
                    double l = (double)p.Target.Left, t = (double)p.Target.Top;
                    double w = (double)p.Target.Width, h = (double)p.Target.Height;
                    double nl = l - p.L, nt = t - p.T, nw = w + p.L + p.R, nh = h + p.T + p.B;
                    if (Math.Abs((double)p.Pic.Left - nl) < 0.25 && Math.Abs((double)p.Pic.Top - nt) < 0.25 &&
                        Math.Abs((double)p.Pic.Width - nw) < 0.25 && Math.Abs((double)p.Pic.Height - nh) < 0.25) continue;
                    p.Pic.Left = (float)nl; p.Pic.Top = (float)nt;
                    p.Pic.Width = (float)nw; p.Pic.Height = (float)nh;
                    moved = true;
                }
                catch (Exception ex) { err = ex.Message; }
            }
            if (moved) { _fastQuiet = DateTime.UtcNow; _fastMoves++; }
            if (err != null && _fastErrLog++ < 3) Log("fast tick err: " + err);
            else if ((DateTime.UtcNow - _fastQuiet).TotalMilliseconds > 600)
            {
                try { _fast.Stop(); } catch { }
                if (_fastMoves == 0) Log("fast follow: 0 moves（图片位置改不动，可能被 PowerPoint 挡住）");
                _fastPairs.Clear();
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
                if (type != 2 && type != 3) return;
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
            try
            {
                string src = info == null ? null : info.Png;
                if (string.IsNullOrEmpty(src) || !File.Exists(src))
                {
                    // 老版本做的玻璃 Tag 里没有 png 路径：现场把图片导出来用
                    if (pic == null) return null;
                    src = Path.Combine(WorkDir, "exp_" + Guid.NewGuid().ToString("N") + ".png");
                    pic.Export(src, 2, 0, 0, 0);          // 2 = ppShapeFormatPNG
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
                    bool hidden = false;
                    try { hidden = (int)s.Visible == 0; } catch { }
                    if (!hidden)
                    {
                        if (mark == "1") { try { s.Tags.Delete("LG_Preview"); } catch { } }
                        continue;
                    }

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
                    p.Pic.Left = (float)(l - p.L); p.Pic.Top = (float)(t - p.T);
                    p.Pic.Width = (float)(w + p.L + p.R); p.Pic.Height = (float)(h + p.T + p.B);

                    double nl = (double)p.Pic.Left, nt = (double)p.Pic.Top;
                    if (Math.Abs(nl - (l - p.L)) < 1.5 && Math.Abs(nt - (t - p.T)) < 1.5)
                    {
                        var inf = ReadInfo(p.Pic);
                        if (inf != null)
                        {
                            inf.Left = l; inf.Top = t; inf.Width = w; inf.Height = h;
                            WriteInfo(p.Pic, inf);
                        }
                        if (slide != null) MarkDirty(slide, p.Pic);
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

        private static void OnWatchTick(object sender, EventArgs e)
        {
            // 功能区回调里改的勾选状态，等回调结束（这一拍）再刷一次
            if (_rbNeedInvalidate) { _rbNeedInvalidate = false; RefreshRibbon(); }

            // 选中对象变了 → 刷新功能区里的数值（每 ~5 拍查一次，别每拍都碰 COM）
            if (++_selTick >= 5)
            {
                _selTick = 0;
                try
                {
                    dynamic g = FirstSelectedGlass();
                    int id = g == null ? 0 : (int)g.Id;
                    if (id != _rbId) { _rbId = id; RefreshRibbon(); }
                }
                catch { }
            }

            if (_tickBusy || Busy) return;

            // 功能区改参数是异步渲染的：这里负责把渲染好的图贴回幻灯片
            // （以前是参数面板的定时器在做，面板取消后必须由 watch 接管，否则改完数值画面不动）
            try
            {
                string lm = PumpLive();
                if (lm != null) Log(lm);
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

                // 鼠标按下 → 开快速跟手；松开 → 关掉（松手后交给正常重渲染）
                try
                {
                    if (mouseDown)
                    {
                        if (_fast != null && !_fast.Enabled) { BuildFastPairs(slide); if (_fastPairs.Count > 0) _fast.Start(); }
                    }
                    else
                    {
                        // 松手了：任何还挂着的配对都要收尾（把玻璃摆回去、恢复可见），
                        // 然后才清空。以前只在 _fast 还在跑时才收尾，没起过快档的那些配对
                        // 就一直留着 Previewing=true —— 玻璃永远藏着，页面上等于没有玻璃。
                        if (_fastPairs.Count > 0) { EndDragPreview(); _fastPairs.Clear(); }
                        if (_fast != null && _fast.Enabled) _fast.Stop();
                    }
                }
                catch { }

                // 兜底对账：任何"因为预览而藏起来"的玻璃都恢复可见。
                // 少了这一步，一次漏掉的松手就会让这块玻璃从"玻璃列表"里消失，
                // 用户点「更新」「录制」就被提示"请选择一块液态玻璃"。
                if (!mouseDown) UnhideStuckPreview(slide);

                dynamic shapes = slide.Shapes;
                int n = (int)shapes.Count;

                var isGlassAt = new bool[n + 1];
                var idAt = new int[n + 1];
                var glassInfoAt = new GlassInfo[n + 1];

                for (int i = 1; i <= n; i++)                 // ① 收集：哪些是玻璃、各自的 Tag
                {
                    dynamic sh0 = shapes[i];
                    try { idAt[i] = (int)sh0.Id; } catch { }
                    if (!IsGlass(sh0)) continue;
                    // 隐藏的玻璃（录成视频后留下的原件）不参与跟随/重截：
                    // 视频形状插进来会让"下面有几个形状"对不上，不排除它就会每拍重截一次，没完没了。
                    try { if ((int)sh0.Visible == 0) continue; } catch { }
                    isGlassAt[i] = true;
                    var inf = ReadInfo(sh0);
                    if (inf != null) glassInfoAt[i] = inf;
                }

                // ② 复制/粘贴会把 Tag 一起复制，tid 还指着"原件" —— 先把配对修好，再谈跟随
                RepairPairings(slide, shapes, n, isGlassAt, idAt, glassInfoAt);

                for (int i = 1; i <= n; i++)                 // ③ 跟随：形状动玻璃动，玻璃动形状动
                {
                    dynamic sh = shapes[i];
                    var info = glassInfoAt[i];
                    if (info == null || info.TargetId == 0) continue;
                    dynamic target = FindShapeById(slide, info.TargetId);
                    if (target == null)
                    {
                        // 目标形状不在了。两种常见来路：①用户删了形状 ②复制整页/撤销重做让 id 变了。
                        // 先看有没有"位置尺寸完全一样"的形状，有就认回来（复制整页靠这条自愈）。
                        dynamic alt = FindShapeByRect(slide, info.Left, info.Top, info.Width, info.Height);
                        if (alt != null)
                        {
                            info.TargetId = (int)alt.Id;
                            WriteInfo(sh, info);
                            Log("re-adopt glass " + idAt[i] + " -> " + info.TargetId);
                            target = alt;
                        }
                        else
                        {
                            // 真的没了：转成静态图，别再每拍去找（也免得「更新」把它弄没）
                            info.TargetId = 0; info.BgN = -1;
                            WriteInfo(sh, info);
                            Log("orphan glass " + idAt[i] + " -> 静态图");
                            continue;
                        }
                    }

                    double tL, tT, tW, tH, gL, gT, gW, gH;
                    try
                    {
                        tL = (double)target.Left; tT = (double)target.Top;
                        tW = (double)target.Width; tH = (double)target.Height;
                        gL = (double)sh.Left; gT = (double)sh.Top;
                        gW = (double)sh.Width; gH = (double)sh.Height;
                    }
                    catch { continue; }

                    double pl = info.PadL, pt = info.PadT, pr = info.PadR, pb = info.PadB;
                    double cL = gL + pl, cT = gT + pt, cW = gW - pl - pr, cH = gH - pt - pb;

                    bool targetMoved = Moved(tL, tT, tW, tH, info.Left, info.Top, info.Width, info.Height);
                    bool glassMoved = Moved(cL, cT, cW, cH, info.Left, info.Top, info.Width, info.Height);

                    if (targetMoved)
                    {
                        // 形状动了 → 玻璃跟过去（立刻位移，稍后再重渲染）
                        try
                        {
                            sh.Left = (float)(tL - pl); sh.Top = (float)(tT - pt);
                            sh.Width = (float)(tW + pl + pr); sh.Height = (float)(tH + pt + pb);
                        }
                        catch { continue; }
                        info.Left = tL; info.Top = tT; info.Width = tW; info.Height = tH;
                        // 尺寸变了：圆角 / 胶囊半径要按新尺寸重算，否则拉高之后胶囊两端不再是半圆
                        double nr; int nsc;
                        if (TryGeometry(target, tW, tH, out nr, out nsc))
                        {
                            info.RadiusPt = nr; info.ShapeCode = nsc;
                        }
                        WriteInfo(sh, info);
                        MarkDirty(slide, sh);
                        // 形状已经在动了：开快档让玻璃贴上去（拖动时这条最先触发）
                        if (_fast != null && !_fast.Enabled && !mouseDown) { BuildFastPairs(slide); if (_fastPairs.Count > 0) { _fastQuiet = DateTime.UtcNow; _fastStart = DateTime.UtcNow; _fast.Start(); } }
                    }
                    else if (glassMoved && !(mouseDown && !_dragLeadIsGlass))
                    {
                        // 用户拖的是玻璃 → 形状跟着走。
                        // 正在拖形状时不能走这条：快档刚把玻璃贴过去，Tag 还没更新，
                        // 这里会以为"玻璃动了"，反过来把形状拽回玻璃那边 —— 就是拖不动的感觉。
                        try
                        {
                            target.Left = (float)cL; target.Top = (float)cT;
                            target.Width = (float)cW; target.Height = (float)cH;
                        }
                        catch { continue; }
                        info.Left = cL; info.Top = cT; info.Width = cW; info.Height = cH;
                        WriteInfo(sh, info);
                        MarkDirty(slide, sh);
                    }
                }

                // 图层结构变了（在玻璃下面新插/删掉/调了层级）→ 缓存的背景已经不对了，得重截
                CheckBackdropStack(slide, shapes, n, isGlassAt, idAt, glassInfoAt, mouseDown);

                // 背景有没有被挪过（挪背景图、挪装饰形状）——每 4 拍查一次，变了就排队重截
                if (++_sigTick >= 4) { _sigTick = 0; CheckBackdropSig(slide, n, isGlassAt, idAt, glassInfoAt); }

                // 玻璃被直接删掉后，形状会剩一层 100% 透明的填充（看不见但点得到）→ 恢复原样。
                // 每 8 拍查一次，别每拍都去读一堆 Tag。
                if (++_ghostTick >= 8) { _ghostTick = 0; RestoreGhostShapes(slide, shapes, n, isGlassAt, idAt, glassInfoAt); }

                // 自动重渲染：位移停止 600ms 后，用缓存的背景在后台线程重渲染，回主线程贴图
                double slideW = 0, slideH = 0;
                try
                {
                    dynamic pres = app.ActivePresentation;
                    slideW = (double)pres.PageSetup.SlideWidth;
                    slideH = (double)pres.PageSetup.SlideHeight;
                }
                catch { return; }

                if (!mouseDown)
                {
                    if (_autoDone != null) ApplyAuto(slide, slideW, slideH);
                    if (!_autoBusy && _dirty.Count > 0 && OldestDirtyMs() > 600) StartAuto(slide, slideW, slideH);
                }

                // 复制粘贴修好配对之后，重新截一次背景、按原参数重做玻璃：
                // 复制出来的图片里烤的是"原来那块底"，不重做的话底永远不变
                if (_repairRebuild.Count > 0)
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
                        try { Rebuild(slide, list, null); }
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
                    foreach (var r in rect)
                    {
                        if (r.Key == kv.Key) continue;        // 不去抢原件
                        if (taken.Contains(r.Key)) continue;  // 已经被别的玻璃认领
                        if (!NearRect(r.Value, box)) continue;
                        best = r.Key; bestRect = r.Value; break;
                    }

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
                if (info == null || info.BgSig == 0) continue;
                try
                {
                    long sig = BackdropSig(slide, i, info.TargetId);
                    if (sig != info.BgSig && !_recapForce.Contains(idAt[i])) _recapForce.Add(idAt[i]);
                }
                catch { }
            }
        }

        private static void CheckBackdropStack(dynamic slide, dynamic shapes, int n,
            bool[] isGlassAt, int[] idAt, GlassInfo[] infoAt, bool mouseDown)
        {
            if (slide == null || n <= 0) return;

            var targetIdx = new Dictionary<int, int>();
            for (int i = 1; i <= n; i++)
                if (idAt[i] != 0) targetIdx[idAt[i]] = i;

            var below = new int[n + 2];      // below[z] = z 及以下有几个非玻璃形状
            for (int i = 1; i <= n; i++)
                below[i] = below[i - 1] + (isGlassAt[i] ? 0 : 1);

            bool need = false;
            _recapIds.Clear();
            for (int i = 1; i <= n; i++)
            {
                var info = infoAt[i];
                if (info == null) continue;
                if (_recapForce.Contains(idAt[i])) { need = true; _recapIds.Add(idAt[i]); continue; }
                if (info.BgN < 0) continue;                     // 老玻璃没有这个记录，不去猜
                int c = below[i - 1];
                // 自己那个目标形状压在玻璃下面时，截图时是藏起来的，不能算进去
                if (info.TargetId != 0 && targetIdx.ContainsKey(info.TargetId) && targetIdx[info.TargetId] < i) c--;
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
            try { Rebuild(slide, glasses, null); }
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
            return Path.Combine(WorkDir, "bgcache_" + name + "_" + sid + ".jpg");
        }

        private class AutoJob
        {
            public int OldGlassId, TargetId;
            public Card Card;
            public GlassParams P;
            public Dictionary<string, object> Fill;
            public double MarginPt, MarginPx, PxPerPt;
            public int Bn = -1;
            public double LeftPt, TopPt, WPt, HPt;
            public string PngPath;
        }

        private static volatile bool _autoBusy;
        private static List<AutoJob> _autoDone;

        /// <summary>用缓存背景在后台线程重渲染（不碰 COM，不卡 PowerPoint）。</summary>
        private static void StartAuto(dynamic slide, double sw, double sh)
        {
            var ids = new List<int>(_dirtyShape.Values);
            _dirty.Clear(); _dirtyShape.Clear();
            if (ids.Count == 0) return;

            string cache = BgCachePath(slide);
            if (!File.Exists(cache))
            {
                // 没有背景缓存就不能"原地重渲染"。以前这里直接 return，
                // 但 _dirty 已经清空了 —— 于是这一下改动永远丢了，玻璃就一直显示旧底。
                // 现在改成排一次"重截背景 + 重做"，让 Rebuild 把缓存补上。
                NeedRecapture(ids, "无背景缓存");
                return;
            }

            int pxW, pxH;
            double pxPerPt = PixelScale(sw, sh, out pxW, out pxH);
            try
            {
                using (var chk = new Bitmap(cache))
                    if (chk.Width != pxW || chk.Height != pxH) { NeedRecapture(ids, "缓存尺寸不符"); return; }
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
                    OldGlassId = id,
                    TargetId = info.TargetId,
                    Card = new Card
                    {
                        Shape = target, Left = l, Top = t, Width = w, Height = h, P = info.Params,
                        RadiusPt = info.RadiusPt, ShapeCode = info.ShapeCode
                    },
                    P = info.Params,
                    Fill = info.Fill,
                    MarginPt = info.Margin,
                    PxPerPt = pxPerPt,
                    Bn = info.BgN
                });
            }
            if (jobs.Count == 0) return;

            _autoBusy = true;
            string bgCache = cache;
            int W = pxW, H = pxH;
            System.Threading.Tasks.Task.Run(() =>
            {
                try
                {
                    foreach (var j in jobs)
                    {
                        try { j.PngPath = RenderCard(bgCache, j, W, H); }
                        catch (Exception ex) { Log("auto render " + ex.Message); }
                    }
                }
                finally
                {
                    _autoDone = jobs;
                    _autoBusy = false;
                }
            });
        }

        /// <summary>这批玻璃没法"原地重渲染"时，排进重截队列，交给 CheckBackdropStack 走完整的 Rebuild。</summary>
        /// <summary>
        /// 渲染结果是不是"一张空图"：整张接近纯色、几乎没有起伏。
        /// 正常的玻璃一定有圆角/高光/投影，明暗标准差不会这么低。
        /// 只认"又白又平"这一种，白底页面上的正常玻璃（有投影和弧边）不会被误判。
        /// </summary>
        private static bool LooksBlank(byte[] png, out string why)
        {
            why = null;
            try
            {
                using (var ms = new MemoryStream(png))
                using (var b = new Bitmap(ms))
                {
                    if (b.Width < 8 || b.Height < 8) { why = "尺寸异常 " + b.Width + "x" + b.Height; return true; }
                    long sum = 0, sum2 = 0, n = 0;
                    for (int y = 0; y < b.Height; y += 2)
                        for (int x = 0; x < b.Width; x += 2)
                        {
                            var px = b.GetPixel(x, y);
                            int lum = (px.R * 299 + px.G * 587 + px.B * 114) / 1000;
                            sum += lum; sum2 += lum * lum; n++;
                        }
                    if (n == 0) return false;
                    double mean = (double)sum / n;
                    double var = (double)sum2 / n - mean * mean;
                    double sd = var <= 0 ? 0 : Math.Sqrt(var);
                    if (mean > 235 && sd < 3.0)
                    {
                        why = string.Format("接近纯白 mean={0:F0} sd={1:F1}", mean, sd);
                        return true;
                    }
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

        /// <summary>裁背景 + 渲染，返回 PNG 路径（纯后台，不碰 COM）。</summary>
        private static string RenderCard(string bgCache, AutoJob j, int pxW, int pxH)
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

            string bgCrop = Path.Combine(WorkDir, "auto_bg_" + Guid.NewGuid().ToString("N") + ".jpg");
            using (var bmp = new Bitmap(bgCache))
            using (var crop = bmp.Clone(new Rectangle(x0, y0, cw, ch), PixelFormat.Format32bppArgb))
                SaveJpeg(crop, bgCrop, 95);

            double cardW = c.Width * pxPerPt, cardH = c.Height * pxPerPt;
            double cx = (c.Left + c.Width / 2) * pxPerPt - x0;
            double cy = (c.Top + c.Height / 2) * pxPerPt - y0;

            var card = BuildCardDict(p, k, cx, cy, cardW, cardH,
                c.RadiusPt < 0 ? -1 : c.RadiusPt * pxPerPt, c.ShapeCode);

            var bytes = Renderer.RenderOne(bgCrop, cw, ch, card);
            try { File.Delete(bgCrop); } catch { }

            string outPng = Path.Combine(WorkDir, "auto_" + Guid.NewGuid().ToString("N") + ".png");
            File.WriteAllBytes(outPng, bytes);

            j.LeftPt = (double)x0 / pxPerPt;
            j.TopPt = (double)y0 / pxPerPt;
            j.WPt = (double)cw / pxPerPt;
            j.HPt = (double)ch / pxPerPt;
            return outPng;
        }

        /// <summary>把后台渲染好的图贴回幻灯片（主线程，只做轻量 COM）。</summary>
        private static void ApplyAuto(dynamic slide, double sw, double sh)
        {
            var jobs = _autoDone;
            if (jobs == null) return;
            _autoDone = null;

            foreach (var j in jobs)
            {
                if (j.PngPath == null || !File.Exists(j.PngPath)) continue;

                dynamic target = FindShapeById(slide, j.TargetId);
                if (target != null)
                {
                    try
                    {
                        if (Moved((double)target.Left, (double)target.Top, (double)target.Width, (double)target.Height,
                                  j.Card.Left, j.Card.Top, j.Card.Width, j.Card.Height))
                            continue;   // 期间又动了，丢弃这次结果
                    }
                    catch { continue; }
                }

                dynamic old = FindShapeById(slide, j.OldGlassId);
                if (old == null || !IsGlass(old))
                {
                    // 渲染期间玻璃被删了：不能再 AddPicture，否则它自己"复活"。
                    try { File.Delete(j.PngPath); } catch { }
                    continue;
                }
                // 换图 = 删旧图 + 插新图，选区会跟着旧图一起消失。
                // 用户刚选中玻璃就去点「更新」/「录制」，正好撞上这一下，就会被判成"没选中"。
                // 所以换完把新图重新选上，保持"选中状态"看起来没变。
                bool wasSelected = IsShapeSelected(j.OldGlassId);
                int oldZ = ZOf(old);                        // 记住用户摆好的层级，换图后要还回去
                try { old.Delete(); } catch { }

                try
                {
                    dynamic pic = slide.Shapes.AddPicture(j.PngPath, 0, -1, j.LeftPt, j.TopPt, j.WPt, j.HPt);
                    pic.Name = "LiquidGlass";
                    SendBehindText(slide, pic, sw, sh);
                    SetZ(pic, oldZ);

                    var info = new Dictionary<string, object>
                    {
                        {"m", j.P.Material},
                        {"p", j.P.ToDict()},
                        {"tid", j.TargetId},
                        {"rect", new double[] { j.Card.Left, j.Card.Top, j.Card.Width, j.Card.Height }},
                        {"mg", j.MarginPx / j.PxPerPt},
                        {"pad", new double[] {
                            j.Card.Left - j.LeftPt, j.Card.Top - j.TopPt,
                            (j.LeftPt + j.WPt) - (j.Card.Left + j.Card.Width),
                            (j.TopPt + j.HPt) - (j.Card.Top + j.Card.Height) }},
                        {"rr", j.Card.RadiusPt},
                        {"sh", j.Card.ShapeCode},
                        {"bn", j.Bn},
                        {"fill", j.Fill}
                    };
                    pic.Tags.Add("LG_Kind", "glass");
                    pic.Tags.Add("LG_Data", Json.Write(info));

                    // 旧图原来是选中的 → 把新图选上，选区别凭空消失
                    if (wasSelected) { try { pic.Select(); } catch { } }
                }
                catch (Exception ex) { Log("auto apply " + ex.Message); }
                finally { try { File.Delete(j.PngPath); } catch { } }
            }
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
            public string BgPath;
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
            // 圆角矩形用正圆弧（指数 2），和 PowerPoint 的形状轮廓严格重合；
            // 超椭圆会把角鼓出去，玻璃和形状就对不上了
            double cornerExp = shapeCode == 4 ? 2.0 : p.corner;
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
            using (var ps = new EncoderParameters(1))
            {
                ps.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, quality);
                img.Save(path, codec, ps);
            }
        }

        public void OnHelp(object control)
        {
            MessageBox.Show(
                "1) 选中形状（矩形 / 圆角矩形 / 圆形椭圆 / 文本框 / 图片都行），点「应用玻璃」。\r\n" +
                "   玻璃按形状的真实轮廓走：圆形是正圆，圆角矩形做成 iOS 那种平滑圆角（曲率连续）。\r\n" +
                "2) 玻璃按形状的位置和大小渲染，插在背景之上、文字之下，文字照常可编辑。\r\n" +
                "3) 拖动形状，玻璃会跟着走；拖动玻璃，形状也会跟着走。松手后自动重渲染，层级不会变。\r\n" +
                "4) 「移除」会删掉玻璃，并把形状原来的填充/线条还原。\r\n\r\n" +
                "材质：9 种，选中玻璃（或普通形状）直接点，勾会打在当前用的那个预设上。\r\n" +
                "参数：16 个输入框（弧边宽度、折射力度、透镜厚度、背景模糊、彩虹色散、边缘坡度、高光、纹理、光影……）。\r\n" +
                "   改完按回车实时重渲染；想微调用「微调」组的 − / +（改的是你最后动过的那个框，按住 Ctrl 一次走 10 档）。\r\n" +
                "   改过参数后预设的勾会消失，表示这块玻璃已经是自定义了。\r\n" +
                "渲染是本机无头浏览器做的，不联网、不装别的软件。",
                "液态玻璃 · 使用说明");
        }

        public void OnOpenFolder(object control)
        {
            try { Process.Start("explorer.exe", RootDir); } catch { }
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
            if (_rbParams != null && now - _rbTick < 400) return _rbParams;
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
                if (!double.TryParse(txt, out shown))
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
            if (!double.TryParse(Convert.ToString(text).Trim(), out shown)) return "bad number";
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

        /* ---------------- 参数面板：塞进 PowerPoint 自己的右侧停靠区 ---------------- */
        private static dynamic _ribbon;
        private static PaneForm _paneForm;
        private static Form _paneHolder;
        private static bool _paneOwned;       // 停靠区是我们打开的（收面板时要还回去）

        public void OnRibbonLoad(object ribbon)
        {
            _ribbon = ribbon;
            Log("ribbon loaded");
        }

        public void OnShowPane(object control)
        {
            // 不做"再点一次就收起"：那个切换很容易让人以为"点了没反应/只看到选择窗格"。
            // 收起请点面板右上角的 ×。
            SafeRun("参数面板", delegate { ShowPane(); });
        }

        internal static void TogglePane()
        {
            ShowPane();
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

        /// <summary>显示参数栏：先让 PowerPoint 在右边留出一块停靠区（借"选择窗格"占位），再把面板塞进去。</summary>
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
                        Location = new Point(-4000, -4000),
                        Size = new Size(1, 1),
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
                // 停靠区拿不到 / 塞不进去：先把占位的「选择窗格」关掉（否则用户只看到它），再退回浮窗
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
            try { if (_paneForm != null && !_paneForm.IsDisposed) _paneForm.Detach(_paneHolder != null && !_paneHolder.IsDisposed ? _paneHolder.Handle : IntPtr.Zero); }
            catch { }
            CloseDockBar();
        }

        internal static void ClosePane()
        {
            _paneWanted = false;
            HidePane();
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
            public int GlassId, Seq;
            public GlassInfo Info;
            public string Png;
        }

        private static readonly object LiveLock = new object();
        private static List<LiveJob> _liveDone;
        private static int _liveSeq;
        private static volatile bool _liveBusy;
        private static int _liveAppliedSeq;

        internal static bool LiveBusy { get { return _liveBusy; } }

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

        /// <summary>只认真正被选中的玻璃（不做"退回到全页"的兜底）。</summary>
        internal static dynamic FirstSelectedGlass()
        {
            try
            {
                dynamic sel = _app.ActiveWindow.Selection;
                int type = (int)sel.Type;
                if (type != 2 && type != 3) return null;
                dynamic rng = sel.ShapeRange;
                for (int i = 1; i <= (int)rng.Count; i++)
                {
                    dynamic s = rng[i];
                    if (IsGlass(s)) return s;
                }
                // 选中的是普通形状 → 认它对应的玻璃（应用玻璃后形状在上面，点得到）
                dynamic slide = _app.ActiveWindow.View.Slide;
                for (int i = 1; i <= (int)rng.Count; i++)
                {
                    dynamic s = rng[i];
                    if (IsGlass(s)) continue;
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
            dynamic slide = CurrentSlide();
            if (slide == null) return;
            var glasses = GlassShapes(slide, true);
            if (glasses.Count == 0) glasses = GlassShapes(slide, false);
            if (glasses.Count == 0) return;
            Rebuild(slide, glasses, null);
        }

        /// <summary>把参数写进 Tag，并在后台用缓存背景重渲染；主线程只换图片内容，不删不插。</summary>
        internal static string LiveApply(GlassParams p)
        {
            _last = p.Clone();

            dynamic slide = CurrentSlide();
            if (slide == null) return "没有打开的幻灯片";

            var glasses = TargetGlasses();
            if (glasses.Count == 0)
            {
                var all = GlassShapes(slide, false);
                if (all.Count == 0) return "本页还没有玻璃 · 参数已记住，下次应用生效";
                // 有选区但选中的是还没加玻璃的普通形状 → 一律不动别的玻璃。
                // 只有"什么都没选、整页又只有一块玻璃"才认它（不会认错，也不会一次改一片）。
                if (HasSelection()) return "选中对象还没有玻璃 · 参数已记住，点「应用玻璃」生效";
                if (all.Count > 1) return "未选中玻璃 · 参数已记住（本页有 " + all.Count + " 块，先选中一块）";
                glasses = all;
            }

            dynamic pres = _app.ActivePresentation;
            double sw = (double)pres.PageSetup.SlideWidth;
            double sh = (double)pres.PageSetup.SlideHeight;
            int pxW, pxH;
            double pxPerPt = PixelScale(sw, sh, out pxW, out pxH);

            string cache = BgCachePath(slide);
            if (!File.Exists(cache)) return "没有背景缓存 · 点「更新」重做一次";

            int seq = ++_liveSeq;
            var jobs = new List<LiveJob>();
            foreach (var g in glasses)
            {
                var info = ReadInfo(g);
                if (info == null) continue;
                // 贴图之前先按形状当前尺寸刷新圆角，避免用旧半径渲染
                try
                {
                    dynamic tgt = FindShapeById(CurrentSlide(), info.TargetId);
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
                WriteInfo(g, info);          // 参数立刻落盘，渲染失败也能用「更新」找回
                jobs.Add(new LiveJob { GlassId = (int)g.Id, Seq = seq, Info = info });
            }
            if (jobs.Count == 0) return "没有可更新的玻璃";

            _liveBusy = true;
            System.Threading.Tasks.Task.Run(() =>
            {
                try
                {
                    foreach (var j in jobs)
                    {
                        try { j.Png = RenderLive(cache, j, pxPerPt, pxW, pxH); }
                        catch (Exception ex) { Log("live render " + ex.Message); }
                    }
                }
                finally
                {
                    lock (LiveLock) { _liveDone = jobs; }
                    _liveBusy = false;
                }
            });
            return "渲染中…";
        }

        /// <summary>主线程调用：用新渲染的图替换原图片（同位置、同 z 序）。</summary>
        internal static string PumpLive()
        {
            List<LiveJob> jobs;
            lock (LiveLock) { jobs = _liveDone; _liveDone = null; }
            if (jobs == null || jobs.Count == 0) return null;
            if (jobs[0].Seq < _liveAppliedSeq) return null;      // 已经贴过更新的批次
            _liveAppliedSeq = jobs[0].Seq;

            dynamic slide = CurrentSlide();
            if (slide == null) return null;

            double sw = 0, sh = 0;
            try
            {
                dynamic pres = _app.ActivePresentation;
                sw = (double)pres.PageSetup.SlideWidth;
                sh = (double)pres.PageSetup.SlideHeight;
            }
            catch { }

            int n = 0;
            foreach (var j in jobs)
            {
                if (j.Png == null || !File.Exists(j.Png)) continue;

                dynamic g = FindShapeById(slide, j.GlassId);
                if (g == null || !IsGlass(g)) { try { File.Delete(j.Png); } catch { } continue; }

                try
                {
                    // 坑1：Fill.UserPicture 只换"图片背后的填充"，图片本身不动（实测整页零变化）。
                    // 坑2：Shape.ZOrderPosition 是只读的，赋值会抛异常/静默失败 —— 只能靠 ZOrder 一步步挪，
                    //      绝不能用 SendBehindText 兜底（那会把玻璃塞到背景图后面，看起来就"消失"了）。
                    int oldZ = 1;
                    try { oldZ = (int)g.ZOrderPosition; } catch { }
                    var fi = j.Info;
                    double l = fi.Left - fi.PadL, t = fi.Top - fi.PadT;
                    double w = fi.Width + fi.PadL + fi.PadR, h = fi.Height + fi.PadT + fi.PadB;
                    if (w < 1 || h < 1) { l = (double)g.Left; t = (double)g.Top; w = (double)g.Width; h = (double)g.Height; }

                    dynamic pic = slide.Shapes.AddPicture(j.Png, 0, -1, l, t, w, h);
                    pic.Name = "LiquidGlass";
                    j.Info.Png = j.Png;
                    try { WriteInfo(pic, j.Info); } catch (Exception ex) { Log("live tag " + ex.Message); }

                    try
                    {
                        int guard = 0;
                        while ((int)pic.ZOrderPosition > oldZ && guard++ < 400) pic.ZOrder(3);  // msoSendBackward
                        while ((int)pic.ZOrderPosition < oldZ && guard++ < 400) pic.ZOrder(2);  // msoBringForward
                    }
                    catch (Exception ex) { Log("live zorder " + ex.Message); }

                    try { g.Delete(); } catch { }
                    n++;
                }
                catch (Exception ex) { Log("live swap " + ex.Message); }
            }
            return n > 0 ? ("已更新 " + n + " 块玻璃") : null;
        }

        /// <summary>渲染结果是不是"空的"（全透明）—— 空的就别贴上去，否则玻璃会凭空消失。</summary>
        private static bool HasInk(byte[] png)
        {
            try
            {
                using (var ms = new MemoryStream(png))
                using (var bmp = new Bitmap(ms))
                {
                    int step = Math.Max(1, Math.Min(bmp.Width, bmp.Height) / 64);
                    for (int y = 0; y < bmp.Height; y += step)
                        for (int x = 0; x < bmp.Width; x += step)
                            if (bmp.GetPixel(x, y).A > 8) return true;
                }
            }
            catch { return true; }
            return false;
        }

        /// <summary>按玻璃当前占的形状矩形重渲染（后台线程，不碰 COM）。</summary>
        private static string RenderLive(string bgCache, LiveJob j, double pxPerPt, int pxW, int pxH)
        {
            var info = j.Info;
            var p = info.Params;
            double k = pxPerPt / 2.0;

            // 形状矩形不动，外面那圈留边按当前参数现算（框才贴得住玻璃）
            double mPt = MarginPx(p, k) / pxPerPt;
            int x0 = (int)Math.Round((info.Left - mPt) * pxPerPt);
            int y0 = (int)Math.Round((info.Top - mPt) * pxPerPt);
            int x1 = (int)Math.Round((info.Left + info.Width + mPt) * pxPerPt);
            int y1 = (int)Math.Round((info.Top + info.Height + mPt) * pxPerPt);
            x0 = Math.Max(0, x0); y0 = Math.Max(0, y0);
            x1 = Math.Min(pxW, x1); y1 = Math.Min(pxH, y1);
            int cw = x1 - x0, ch = y1 - y0;
            if (cw < 8 || ch < 8) return null;

            string bgCrop = Path.Combine(WorkDir, "live_bg_" + Guid.NewGuid().ToString("N") + ".jpg");
            using (var bmp = new Bitmap(bgCache))
            using (var crop = bmp.Clone(new Rectangle(x0, y0, cw, ch), PixelFormat.Format32bppArgb))
                SaveJpeg(crop, bgCrop, 95);

            double cardW = info.Width * pxPerPt;
            double cardH = info.Height * pxPerPt;
            double cx = (info.Left + info.Width / 2.0) * pxPerPt - x0;
            double cy = (info.Top + info.Height / 2.0) * pxPerPt - y0;

            var card = BuildCardDict(p, k, cx, cy, cardW, cardH,
                info.RadiusPt < 0 ? -1 : info.RadiusPt * pxPerPt, info.ShapeCode);

            var bytes = Renderer.RenderOne(bgCrop, cw, ch, card);
            try { File.Delete(bgCrop); } catch { }
            if (bytes == null || bytes.Length == 0) return null;
            if (!HasInk(bytes)) { Log("live render empty " + cw + "x" + ch); return null; }

            // 记下新图相对形状矩形的偏移，主线程按它换图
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
                    if (int.TryParse(id.Substring(6), out i))
                    {
                        string[] names = { "标准玻璃", "磨砂玻璃", "水晶高透", "烟熏深色", "胶囊按钮", "白雾面板", "冰晶", "液态金属", "玻璃砖" };
                        if (i >= 0 && i < names.Length) return names[i];
                    }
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
        }

        /// <summary>渲染并插入玻璃。existing=true 时替换已有的玻璃图片。</summary>
        private static void BuildGlass(dynamic slide, List<Card> cards, double sw, double sh, bool existing)
        {
            BuildGlass(slide, cards, sw, sh, existing, null);
        }

        private static void BuildGlass(dynamic slide, List<Card> cards, double sw, double sh, bool existing, Dictionary<int, object> carryFill)
        {
            BuildGlass(slide, cards, sw, sh, existing, carryFill, null);
        }

        /// <summary>bgOverride 非空时用缓存的背景图（不重新导出，供跟随重渲染用）。</summary>
        private static readonly List<int> _builtIds = new List<int>();   // 本次插进去的玻璃 id（用来重建后重新选中）
        private static int _captureBelowN;                               // 这次截图留下了几个形状（= 玻璃下面那一摞的个数）

        private static void BuildGlass(dynamic slide, List<Card> cards, double sw, double sh, bool existing, Dictionary<int, object> carryFill, string bgOverride)
        {
            _builtIds.Clear();
            var placed = new List<Placed>();
            var builtPics = new List<dynamic>();
            int pxW, pxH;
            double pxPerPt = PixelScale(sw, sh, out pxW, out pxH);
            var __sw = Stopwatch.StartNew();

            string bgPng;
            if (bgOverride != null && File.Exists(bgOverride))
            {
                bgPng = bgOverride;
            }
            else
            {
                // 1. 截图前把该藏的都藏起来
                var targetIds = new HashSet<int>();
                int minZ = int.MaxValue;
                foreach (var c in cards)
                {
                    if (c.Shape == null) continue;
                    targetIds.Add((int)c.Shape.Id);
                    // 作用域 = 玻璃框住的范围里、它自己那一层**往下**的所有图层。
                    // 所以 cut 用玻璃将要待的层级，而不是目标形状的层级。
                    int cut = c.ZCut > 0 ? c.ZCut : ZOf(c.Shape);
                    if (cut > 0) minZ = Math.Min(minZ, cut);
                }

                var snapshot = HideForCapture(slide, targetIds, minZ, sw, sh);
                bgPng = Path.Combine(WorkDir, "bg.jpg");
                try
                {
                    if (File.Exists(bgPng)) File.Delete(bgPng);
                    slide.Export(bgPng, "JPG", pxW, pxH);
                }
                catch (Exception ex)
                {
                    RestoreVisibility(slide, snapshot);
                    throw new Exception("导出幻灯片背景失败：" + ex.Message, ex);
                }
                RestoreVisibility(slide, snapshot);
                Log("  [t] export " + __sw.ElapsedMilliseconds + "ms " + pxW + "x" + pxH);
                try { File.Copy(bgPng, BgCachePath(slide), true); } catch { }
            }

            // 2. 先算好每张卡的裁切区域（含投影/模糊留边）
            double k = pxPerPt / 2.0;   // 引擎参数以 1920×1080 为基准，按比例放大
            var pieces = new List<Piece>();
            foreach (var c in cards)
            {
                var p = c.P;
                double m = MarginPx(p, k);
                c.MarginPx = m;

                int x0 = (int)Math.Round(c.Left * pxPerPt - m);
                int y0 = (int)Math.Round(c.Top * pxPerPt - m);
                int x1 = (int)Math.Round((c.Left + c.Width) * pxPerPt + m);
                int y1 = (int)Math.Round((c.Top + c.Height) * pxPerPt + m);
                x0 = Math.Max(0, x0); y0 = Math.Max(0, y0);
                x1 = Math.Min(pxW, x1); y1 = Math.Min(pxH, y1);
                int cw = x1 - x0, ch = y1 - y0;
                if (cw < 8 || ch < 8) continue;
                pieces.Add(new Piece { C = c, X = x0, Y = y0, W = cw, H = ch });
            }
            if (pieces.Count == 0) return;

            // 3. 背景只解码一次，逐卡裁成 JPEG（体积只有 PNG 的 1/10，传给浏览器快得多）
            using (var bmp = new Bitmap(bgPng))
            {
                foreach (var it in pieces)
                {
                    string jpg = Path.Combine(WorkDir, "bg_" + Guid.NewGuid().ToString("N") + ".jpg");
                    using (var crop = bmp.Clone(new Rectangle(it.X, it.Y, it.W, it.H), PixelFormat.Format32bppArgb))
                        SaveJpeg(crop, jpg, 95);
                    it.BgPath = jpg;
                }
            }
            Log("  [t] crop " + __sw.ElapsedMilliseconds + "ms");

            // 4. 一次调用渲染全部卡片（常驻页面，逐张 evaluate + 截图）
            var jobs = new List<Browser.Job>();
            foreach (var it in pieces)
            {
                var c = it.C;
                double cardW = c.Width * pxPerPt, cardH = c.Height * pxPerPt;
                double cx = (c.Left + c.Width / 2) * pxPerPt - it.X;
                double cy = (c.Top + c.Height / 2) * pxPerPt - it.Y;
                double radiusPx = c.RadiusPt < 0 ? -1 : c.RadiusPt * pxPerPt;
                jobs.Add(new Browser.Job
                {
                    W = it.W, H = it.H, BgPath = it.BgPath,
                    Card = BuildCardDict(c.P, k, cx, cy, cardW, cardH, radiusPx, c.ShapeCode)
                });
            }
            var shots = Renderer.RenderMany(jobs);
            Log("  [t] render " + __sw.ElapsedMilliseconds + "ms x" + shots.Count);

            // 5. 逐张插回
            for (int i = 0; i < pieces.Count; i++)
            {
                var it = pieces[i];
                var c = it.C;
                if (i >= shots.Count || shots[i] == null) continue;

                // 渲染偶尔会吐出一张纯白/纯色的空图（浏览器那边偶尔掉上下文），
                // 直接贴上去就是"整块不透明白矩形"。宁可保留旧玻璃，也不要贴一张白图。
                if (LooksBlank(shots[i], out string why))
                {
                    Log("render 输出异常（" + why + "），跳过这张，保留旧玻璃 id=" +
                        (c.Shape != null ? (int)c.Shape.Id : 0));
                    try { File.Delete(it.BgPath); } catch { }
                    continue;
                }

                string piece = Path.Combine(WorkDir, "glass_" + Guid.NewGuid().ToString("N") + ".png");
                File.WriteAllBytes(piece, shots[i]);
                try { File.Delete(it.BgPath); } catch { }

                double leftPt = (double)it.X / pxPerPt;
                double topPt = (double)it.Y / pxPerPt;
                double wPt = (double)it.W / pxPerPt;
                double hPt = (double)it.H / pxPerPt;

                dynamic pic = slide.Shapes.AddPicture(piece, 0, -1, leftPt, topPt, wPt, hPt);
                pic.Name = "LiquidGlass";
                builtPics.Add(pic);
                try { _builtIds.Add((int)pic.Id); } catch { }
                if (c.Shape != null)
                {
                    // 关键：玻璃要插在"目标形状下面一层"，这样它和形状之间的其它图形
                    // 才会落在玻璃下面、被折进玻璃里；否则那些图形浮在玻璃上，看着像透视。
                    placed.Add(new Placed { Pic = pic, Target = c.Shape, Cut = c.ZCut > 0 ? c.ZCut : ZOf(c.Shape) });
                }
                else SendBehindText(slide, pic, sw, sh);

                object fillState = null;
                if (c.Shape != null)
                {
                    int tid = (int)c.Shape.Id;
                    if (carryFill != null && carryFill.ContainsKey(tid)) fillState = carryFill[tid];
                }
                if (fillState == null) fillState = FillState(c.Shape);

                var info = new Dictionary<string, object>
                {
                    {"m", c.P.Material},
                    {"p", c.P.ToDict()},
                    {"tid", c.Shape != null ? (object)(int)c.Shape.Id : 0},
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

                if (c.Shape != null && !existing)
                {
                    ApplyTargetLook(c.Shape);
                    // 把"原来的样子"存在形状自己身上：用户直接按 Del 删掉玻璃时，
                    // 形状会留下一层 100% 透明的填充（看不见但点得到），要靠它恢复。
                    try
                    {
                        c.Shape.Tags.Add("LG_Applied", "1");
                        c.Shape.Tags.Add("LG_Fill", Json.Write(fillState));
                    }
                    catch { }
                }
            }
            // 统一摆层级：按 cut 从小到大挪（先摆的会顶开后面的，正好还原原来的相对顺序）
            placed.Sort(delegate (Placed a, Placed b) { return a.Cut.CompareTo(b.Cut); });
            foreach (var pl in placed)
            {
                SetZ(pl.Pic, pl.Cut);
            }

            // 层级摆好之后，按最终 z 序重算"玻璃下面压着几个形状"。
            // 必须和 CheckBackdropStack 用同一套口径（排除所有玻璃、以及所有玻璃的目标形状），
            // 否则两张玻璃会把对方的形状算进来，检测永远对不上 → 每秒重截一次，停不下来。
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
            long h = 17;
            try
            {
                dynamic shapes = slide.Shapes;
                int z = Math.Min(glassZ - 1, (int)shapes.Count);
                for (int i = 1; i <= z; i++)
                {
                    dynamic s = shapes[i];
                    if (IsGlass(s)) continue;
                    int id = 0; try { id = (int)s.Id; } catch { }
                    if (ownTargetId != 0 && id == ownTargetId) continue;
                    h = h * 31 + id;
                    h = h * 31 + (long)Math.Round((double)s.Left * 4);
                    h = h * 31 + (long)Math.Round((double)s.Top * 4);
                    h = h * 31 + (long)Math.Round((double)s.Width * 4);
                    h = h * 31 + (long)Math.Round((double)s.Height * 4);
                }
            }
            catch { }
            return h;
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
                    if (IsGlass(s)) continue;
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

        /// <summary>把图片挪到绝对层级 target（1 = 最底）。ZOrderPosition 只读，只能靠 ZOrder 一步步挪。</summary>
        private static void SetZ(dynamic pic, int target)
        {
            if (target < 1 || pic == null) return;
            try
            {
                int guard = 0;
                while ((int)pic.ZOrderPosition > target && guard++ < 600) pic.ZOrder(3);   // msoSendBackward
                while ((int)pic.ZOrderPosition < target && guard++ < 600) pic.ZOrder(2);   // msoBringForward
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

        /// <summary>按已存参数重渲染一批玻璃（overrideParams 为 null 时用各自的参数）。</summary>
        private static void Rebuild(dynamic slide, List<dynamic> glasses, GlassParams overrideParams)
        {
            dynamic pres = _app.ActivePresentation;
            double sw = (double)pres.PageSetup.SlideWidth;
            double sh = (double)pres.PageSetup.SlideHeight;

            var cards = new List<Card>();
            var olds = new List<dynamic>();              // 和 cards 一一对应
            var carry = new Dictionary<int, object>();   // 保住第一次应用时的原始填充，别被"已清空"的状态覆盖

            foreach (var g in glasses)
            {
                var info = ReadInfo(g);
                if (info == null) continue;
                GlassParams p = overrideParams != null ? overrideParams.Clone() : info.Params.Clone();
                p.Material = overrideParams != null ? overrideParams.Material : info.Params.Material;

                dynamic target = FindShapeById(slide, info.TargetId);
                if (target == null)
                {
                    // 目标形状被删了（或者这张玻璃本来就没有目标）。不重建：
                    // 重建会走 SendBehindText，把玻璃塞到背景图后面，看起来就是"消失了"。
                    Log("skip rebuild glass " + (int)g.Id + " (目标不存在)");
                    continue;
                }
                double l, t, w, h;
                if (target != null)
                {
                    try
                    {
                        l = (double)target.Left; t = (double)target.Top;
                        w = (double)target.Width; h = (double)target.Height;
                    }
                    catch { l = info.Left; t = info.Top; w = info.Width; h = info.Height; }
                }
                else { l = info.Left; t = info.Top; w = info.Width; h = info.Height; }

                double rr2 = info.RadiusPt; int sc2 = info.ShapeCode;
                if (target != null)
                {
                    double wr = w, hr = h;
                    ReadGeometry(target, wr, hr, out rr2, out sc2);
                }
                cards.Add(new Card
                {
                    Shape = target, Left = l, Top = t, Width = w, Height = h, P = p,
                    RadiusPt = rr2, ShapeCode = sc2
                });
                olds.Add(g);
                if (target != null && info.Fill != null && !carry.ContainsKey(info.TargetId))
                    carry[info.TargetId] = info.Fill;
            }

            if (cards.Count == 0) return;

            // 换算层级：旧玻璃马上要删掉，坐标要减掉"排在它下面的旧玻璃"数量
            var oldZ = new List<int>();
            foreach (var g in olds) oldZ.Add(ZOf(g));
            for (int i = 0; i < cards.Count; i++)
            {
                int z = oldZ[i];
                if (z <= 0) continue;
                int below = 0;
                for (int j = 0; j < oldZ.Count; j++) if (oldZ[j] > 0 && oldZ[j] < z) below++;
                cards[i].ZCut = Math.Max(1, z - below);
            }

            Cursor prev = Cursor.Current;
            Cursor.Current = Cursors.WaitCursor;
            var built = new List<int>();
            try
            {
                if (Overlaps(cards))
                {
                    // 玻璃之间有叠放：必须从下往上一块一块做。
                    // 一次截一张背景的话，所有玻璃都会被藏起来 —— 上面那块只能看穿到背景，
                    // 折不到下面那块玻璃（这就是"上面的玻璃不会把下面的玻璃折进去"）。
                    var order = new List<int>();
                    for (int i = 0; i < cards.Count; i++) order.Add(i);
                    order.Sort(delegate (int a, int b) { return cards[a].ZCut.CompareTo(cards[b].ZCut); });
                    foreach (int i in order)
                    {
                        try { olds[i].Delete(); } catch { }
                        BuildGlass(slide, new List<Card> { cards[i] }, sw, sh, true, carry);
                        built.AddRange(_builtIds);
                    }
                }
                else
                {
                    foreach (var g in olds) { try { g.Delete(); } catch { } }
                    BuildGlass(slide, cards, sw, sh, true, carry);
                    built.AddRange(_builtIds);
                }
            }
            finally { Cursor.Current = prev; }

            _builtIds.Clear();
            _builtIds.AddRange(built);
            SelectBuilt(slide);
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
            foreach (var g in glasses)
            {
                var info = ReadInfo(g);
                if (info != null)
                {
                    dynamic target = FindShapeById(slide, info.TargetId);
                    if (target != null) RestoreTargetLook(target, info.Fill);
                }
                try { g.Delete(); } catch { }
            }
        }

        /* ---------------- 数据 ---------------- */
        internal class GlassInfo
        {
            public GlassParams Params;
            public int TargetId;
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
                if (d.ContainsKey("bs")) info.BgSig = (long)GlassParams.ToD(d["bs"], 0);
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

        /// <summary>按矩形找形状（排除玻璃）：复制整页 / 撤销重做之后，用位置把玻璃重新认回它的形状。</summary>
        internal static dynamic FindShapeByRect(dynamic slide, double l, double t, double w, double h)
        {
            if (slide == null || w <= 0 || h <= 0) return null;
            try
            {
                dynamic shapes = slide.Shapes;
                for (int i = 1; i <= (int)shapes.Count; i++)
                {
                    dynamic s = shapes[i];
                    if (IsGlass(s)) continue;
                    try
                    {
                        if (!Moved((double)s.Left, (double)s.Top, (double)s.Width, (double)s.Height, l, t, w, h))
                            return s;
                    }
                    catch { }
                }
            }
            catch { }
            return null;
        }

        /// <summary>
        /// 玻璃被用户直接删掉（Del）时，被应用的形状还留着一层 100% 透明填充 ——
        /// 看不见、点得到，像块玻璃一样的"幽灵"。这里把它恢复成应用之前的样子。
        /// </summary>
        private static void RestoreGhostShapes(dynamic slide, dynamic shapes, int n,
            bool[] isGlassAt, int[] idAt, GlassInfo[] infoAt)
        {
            // 关键：isGlassAt / infoAt 只统计"可见"的玻璃。而拖动预览期间玻璃会被临时
            // Visible=0，录成视频之后原件也是隐藏的。这两种时候它的目标形状**依然有玻璃**，
            // 绝不能当成"玻璃被删了"去还原填充 —— 还原出来就是原来的白底/纯色，
            // 看起来正是"玻璃变成一块不透明白矩形"。所以这里不看 Visible，全量扫一遍。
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
                string ap = "";
                try { ap = Convert.ToString(s.Tags["LG_Applied"]); } catch { }
                if (ap != "1") continue;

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
                    int sid = 0; try { sid = (int)s.Id; } catch { }
                    if (sid == 0 || slide == null) continue;
                    dynamic g = TopGlassOfTarget(slide, sid);
                    if (g != null) list.Add(g);
                }
            }
            catch { }
            return list;
        }

        /// <summary>同一个形状可能被好几块玻璃指着（复制残留）：取最上面那块，别拿到压在最底下的旧图。</summary>
        internal static dynamic TopGlassOfTarget(dynamic slide, int targetId)
        {
            dynamic best = null;
            int bestZ = -1;
            foreach (var g in GlassShapesOfTarget(slide, targetId))
            {
                int z = ZOf(g);
                if (z > bestZ) { bestZ = z; best = g; }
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
                    // 被预览临时藏起来的玻璃也要认，否则"选中形状 → 认它对应的玻璃"会认不到
                    try
                    {
                        if ((int)s.Visible == 0 && Convert.ToString(s.Tags["LG_Preview"]) != "1") continue;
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
                bool hide;
                if (glass)
                {
                    // 只藏"这一层及以上"的玻璃：压在下面的玻璃要留在画面里，
                    // 上面那块才能把它折进去（否则叠放时上面那块就是"透视眼"，直接看穿）。
                    hide = (minZ == int.MaxValue) || sz >= minZ;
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
                // 计数口径要和 CheckBackdropStack 一致：玻璃不算"被折进去的图层"
                if (glass) { if (hide) hiddenGlass++; else keptGlass++; }
                if (!hide) { if (!glass) _captureBelowN++; continue; }
                try
                {
                    snapshot[(int)s.Id] = (int)s.Visible;
                    s.Visible = 0;
                }
                catch { }
            }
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

    /* ---------------- 渲染器：常驻无头 Edge + CDP 常驻页面 ---------------- */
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
            string mime = path.EndsWith(".jpg", StringComparison.OrdinalIgnoreCase) ? "image/jpeg" : "image/png";
            return "data:" + mime + ";base64," + Convert.ToBase64String(File.ReadAllBytes(path));
        }

        /// <summary>常驻页面：引擎 + 渲染函数。只加载一次，之后每张卡只喂参数。</summary>
        internal static string PageHtml()
        {
            if (_page != null) return _page;
            var sb = new StringBuilder(EngineSource().Length + 4096);
            sb.Append("<!doctype html><html><head><meta charset=\"utf-8\"><style>");
            sb.Append("html,body{margin:0;padding:0;width:100%;height:100%;background:transparent;overflow:hidden}");
            sb.Append("canvas{display:block;position:absolute;left:0;top:0}</style></head><body>");
            sb.Append("<canvas id=\"gl\"></canvas><script>").Append(EngineSource()).Append("</script>");
            sb.Append(@"<script>
window.__LG_DONE__=false;window.__LG_ERR__='';
window.__lgRender=function(job){
  window.__LG_DONE__=false;window.__LG_ERR__='';
  var W=Math.max(2,Math.round(job.w)),H=Math.max(2,Math.round(job.h));
  var img=new Image();
  img.onload=function(){
    try{
      var c=document.getElementById('gl');
      var lg=window.__lg;
      if(!lg){lg=window.__lg=new LiquidGlass(c);}
      lg.configure(W,H);
      lg.setBackground({type:'image',el:img});
      lg.setCards([job.card]);
      lg.render(0);
      lg.present({alpha:true});
      window.__LG_DONE__=true;
    }catch(e){window.__LG_ERR__=String((e&&(e.stack||e.message))||e);}
  };
  img.onerror=function(){window.__LG_ERR__='背景解码失败';};
  img.src=job.bg;
};
/* ---- 动画录制：背景只设一次，之后每帧只换卡片参数，直接吐 JPEG ---- */
window.__LG_SEQ_READY__=false;window.__LG_SEQ_ERR__='';
window.__lgSeq=function(bgUrl,w,h){
  window.__LG_SEQ_READY__=false;window.__LG_SEQ_ERR__='';
  var img=new Image();
  img.onload=function(){
    try{
      var c=document.getElementById('gl');
      var lg=window.__lg;
      if(!lg){lg=window.__lg=new LiquidGlass(c);}
      lg.configure(w,h);
      lg.setBackground({type:'image',el:img});
      window.__LG_SEQ_READY__=true;
    }catch(e){window.__LG_SEQ_ERR__=String((e&&(e.stack||e.message))||e);}
  };
  img.onerror=function(){window.__LG_SEQ_ERR__='背景解码失败';};
  img.src=bgUrl;
};
window.__lgFrame=function(card){
  var lg=window.__lg;
  lg.setCards([card]);lg.render(0);
  return lg.canvas.toDataURL('image/jpeg',window.__LG_Q__||0.92);
};
</script></body></html>");
            _page = sb.ToString();
            return _page;
        }

        /// <summary>批量渲染，返回与 jobs 等长的 PNG 字节（失败项为 null）。</summary>
        public static List<byte[]> RenderMany(List<Browser.Job> jobs)
        {
            var result = new List<byte[]>();
            if (jobs == null || jobs.Count == 0) return result;
            try
            {
                var shots = Browser.ShotMany(jobs);
                if (shots != null && shots.Count == jobs.Count) return shots;
            }
            catch (Exception ex)
            {
                Connect.Log("CDP 渲染失败，回退一次性截图：" + ex.Message);
            }

            foreach (var j in jobs)
            {
                try { result.Add(LegacyShot(BuildHtml(j.BgPath, j.W, j.H, new List<Dictionary<string, object>> { j.Card }), j.W, j.H)); }
                catch (Exception ex) { Connect.Log("兜底渲染失败：" + ex.Message); result.Add(null); }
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
  function fail(e){var d=document.createElement('div');d.id='err';d.textContent='ERR '+((e&&(e.stack||e.message))||e);document.body.appendChild(d);window.__LG_ERR=String(e&&(e.stack||e.message)||e);}
  function run(){
    try{
      var j=window.__LG_JOB__, W=Math.max(2,Math.round(j.w)), H=Math.max(2,Math.round(j.h));
      var img=document.getElementById('lg-bg');
      if(!img.naturalWidth) throw new Error('background not decoded');
      var c=document.getElementById('gl'); c.width=W; c.height=H;
      var lg=new LiquidGlass(c); lg.configure(W,H);
      lg.setBackground({type:'image',el:img}); lg.setCards(j.cards||[]); lg.render(0);
      var out=lg.capture({alpha:j.alpha!==false,scale:1}); out.id='out';
      document.body.removeChild(c); document.body.appendChild(out);
      window.__LG_DONE__=true; document.title='LG_READY';
    }catch(e){ fail(e); }
  }
  if(document.readyState==='complete') run(); else window.addEventListener('load', run);
})();
</script></body></html>");
            return sb.ToString();
        }

        /* 兜底：一次性无头截图（CDP 不可用时） */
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

            string profile = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "LiquidGlass", "browser");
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
                    var errTask = p.StandardError.ReadToEndAsync();
                    while (!p.HasExited && sw.ElapsedMilliseconds < 120000)
                    {
                        Thread.Sleep(60);
                        if (File.Exists(outPng)) { try { p.WaitForExit(4000); } catch { } break; }
                    }
                    if (!p.HasExited) { try { p.Kill(); } catch { } }
                    try { err = errTask.Result; } catch { }
                }
            }
            finally { try { File.Delete(tmpHtml); } catch { } }

            if (!File.Exists(outPng))
                throw new Exception("渲染没有产出图片。\r\n" + Tail(err, 400));

            byte[] bytes = File.ReadAllBytes(outPng);
            try { File.Delete(outPng); } catch { }
            return bytes;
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

    /* ---------------- 常驻浏览器：一个页面反复渲染 ---------------- */
    internal static partial class Browser
    {
        internal class Job
        {
            public int W, H;
            public string BgPath;
            public Dictionary<string, object> Card;
        }

        private static readonly object Gate = new object();
        private static readonly JavaScriptSerializer Ser = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };
        private static Process _proc;
        private static int _port;
        private static string _profile;      // 本进程专用的浏览器 profile，退出时要删掉
        private static ClientWebSocket _ws;
        private static string _targetId;
        private static int _w, _h;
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
                if (j.W != _w || j.H != _h)
                {
                    Send("Emulation.setDeviceMetricsOverride", P("width", j.W, "height", j.H, "deviceScaleFactor", 1, "mobile", false));
                    _w = j.W; _h = j.H;
                }

                var job = new Dictionary<string, object>
                {
                    {"w", j.W}, {"h", j.H}, {"bg", Renderer.DataUrl(j.BgPath)}, {"card", j.Card}
                };
                Send("Runtime.evaluate", P("expression", "window.__lgRender(" + Json.Write(job) + ")", "returnByValue", true));

                string state = "";
                var deadline = DateTime.UtcNow.AddSeconds(12);
                while (DateTime.UtcNow < deadline)
                {
                    var r = Send("Runtime.evaluate", P("expression", "window.__LG_DONE__?'ok':(window.__LG_ERR__||'')", "returnByValue", true));
                    state = Convert.ToString(Value(r));
                    if (!string.IsNullOrEmpty(state)) break;
                    Thread.Sleep(4);
                }
                if (state != "ok") throw new Exception("渲染失败：" + Renderer.Tail(state, 300));

                // 截图响应是 1–2MB 的 base64 JSON：直接切字符串，别走反序列化
                var shot = SendRaw("Page.captureScreenshot", P("format", "png", "fromSurface", true, "optimizeForSpeed", true));
                list.Add(ExtractBase64(shot));
            }
            return list;
        }

        private static byte[] ExtractBase64(string json)
        {
            const string key = "\"data\":\"";
            int k = json.IndexOf(key, StringComparison.Ordinal);
            if (k < 0) throw new Exception("截图失败：" + Renderer.Tail(json, 200));
            k += key.Length;
            int e = json.IndexOf('"', k);
            if (e <= k) throw new Exception("截图数据异常");
            return Convert.FromBase64String(json.Substring(k, e - k));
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
            if (_ws != null && _ws.State == WebSocketState.Open && _targetId != null) return;
            ResetPage();

            string created = HttpPut("http://127.0.0.1:" + _port + "/json/new?about:blank");
            var t = Ser.DeserializeObject(created) as Dictionary<string, object>;
            if (t == null) throw new Exception("新建标签页失败");
            _targetId = Convert.ToString(t["id"]);
            string wsUrl = Convert.ToString(t["webSocketDebuggerUrl"]);

            _ws = new ClientWebSocket();
            try { _ws.Options.KeepAliveInterval = TimeSpan.FromSeconds(20); } catch { }
            if (!_ws.ConnectAsync(new Uri(wsUrl), CancellationToken.None).Wait(8000))
                throw new TimeoutException("连接调试端口超时");

            Send("Page.enable", null);
            Send("Emulation.setDefaultBackgroundColorOverride", P("color", P("r", 0, "g", 0, "b", 0, "a", 0)));

            var tree = Send("Page.getFrameTree", null);
            string frameId = FrameId(tree);
            if (frameId == null) throw new Exception("取不到 frameId");
            Send("Page.setDocumentContent", P("frameId", frameId, "html", Renderer.PageHtml()));

            for (int i = 0; i < 200; i++)
            {
                var r = Send("Runtime.evaluate", P("expression", "typeof window.__lgRender", "returnByValue", true));
                if (Convert.ToString(Value(r)) == "function") break;
                Thread.Sleep(5);
            }
            _w = _h = 0;
        }

        private static void Ensure()
        {
            if (_port > 0)
            {
                try
                {
                    string v = HttpGet("http://127.0.0.1:" + _port + "/json/version");
                    if (!string.IsNullOrEmpty(v)) return;
                }
                catch { }
            }
            Reset();

            string exe = Renderer.FindBrowser();
            if (exe == null) throw new Exception("找不到 Microsoft Edge 或 Chrome。");

            _port = FreePort();
            // 每个进程用独立 profile：上一次会话残留的 Edge 会锁住同名 profile，
            // 新浏览器起不来 → 端口等不到 → PowerPoint 看起来像"死机"
            string root = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "LiquidGlass");
            string profile = Path.Combine(root, "browser_" + Process.GetCurrentProcess().Id);
            Directory.CreateDirectory(profile);
            _profile = profile;
            // 清理放到后台：老版本泄漏的 profile 可能有好几 GB，同步删会让 PowerPoint 卡住
            string keep = profile;
            ThreadPool.QueueUserWorkItem(delegate { KillOrphanBrowsers(); CleanupProfiles(root, keep); });

            var args = "--headless=new --remote-debugging-port=" + _port +
                       " --user-data-dir=\"" + profile + "\" --no-first-run --no-default-browser-check" +
                       " --disable-extensions --disable-sync --hide-scrollbars" +
                       // 缓存全部关掉/压到最小：一个默认 profile 有 270MB，其中九成是磁盘缓存和着色器缓存。
                       // 万一进程被强杀没删掉，一个 20MB 的残留也不至于把 C 盘塞爆。
                       " --disk-cache-size=8388608 --media-cache-size=1048576" +
                       " --disable-application-cache --disable-gpu-shader-disk-cache" +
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
            try { HttpPut("http://127.0.0.1:" + _port + "/json/new?about:blank"); } catch { }
        }

        /// <summary>顺手清掉别的进程留下的浏览器 profile（一天以上没动过的），别越积越多。</summary>
        /// <summary>
        /// 杀掉"profile 的主人已经不在"的无头 Edge。
        /// PowerPoint 被强杀或崩溃时它不会跟着退出，一个占几十 MB；实测攒到 135 个时，
        /// 连 PowerPoint 启动都要好几分钟（整台机器都在被这些进程拖）。
        /// 只认命令行里带 LiquidGlass\browser_&lt;PID&gt; 的进程，主人还活着的一律不动。
        /// </summary>
        private static void KillOrphanBrowsers()
        {
            try
            {
                var q = new System.Management.ManagementObjectSearcher(
                    "SELECT ProcessId, CommandLine FROM Win32_Process WHERE Name='msedge.exe'");
                foreach (System.Management.ManagementBaseObject mo in q.Get())
                {
                    string cmd = Convert.ToString(mo["CommandLine"]);
                    if (string.IsNullOrEmpty(cmd)) continue;
                    if (cmd.IndexOf("LiquidGlass", StringComparison.OrdinalIgnoreCase) < 0) continue;
                    int k = cmd.IndexOf("browser_", StringComparison.OrdinalIgnoreCase);
                    if (k < 0) continue;
                    int p = k + 8, owner = 0;
                    while (p < cmd.Length && char.IsDigit(cmd[p])) { owner = owner * 10 + (cmd[p] - '0'); p++; }
                    if (owner <= 0) continue;
                    bool alive = false;
                    try { Process.GetProcessById(owner); alive = true; } catch { }
                    if (alive) continue;                       // 主人还在（就是现在这个 PowerPoint）
                    try
                    {
                        int self = Convert.ToInt32(mo["ProcessId"]);
                        Process.GetProcessById(self).Kill();
                        Connect.Log("kill orphan browser " + self + " (owner " + owner + " 已退出)");
                    }
                    catch { }
                }
            }
            catch (Exception ex) { Connect.Log("kill orphan browsers " + ex.Message); }
        }

        private static void CleanupProfiles(string root, string keep)
        {
            try
            {
                var left = new List<string>();
                foreach (var d in Directory.GetDirectories(root, "browser_*"))
                {
                    if (string.Equals(d, keep, StringComparison.OrdinalIgnoreCase)) continue;
                    try
                    {
                        // 2 分钟内刚写过的，可能是另一个正在启动的 PowerPoint 实例，别碰
                        if ((DateTime.UtcNow - Directory.GetLastWriteTimeUtc(d)).TotalMinutes < 2) { left.Add(d); continue; }

                        bool stale = true;
                        int pid;
                        if (int.TryParse(Path.GetFileName(d).Substring("browser_".Length), out pid))
                        {
                            try
                            {
                                // 目录名带的是 PowerPoint 的 PID：那个进程还活着就不是残留（PID 可能被复用，所以要认进程名）
                                var pr = Process.GetProcessById(pid);
                                stale = !string.Equals(pr.ProcessName, "POWERPNT", StringComparison.OrdinalIgnoreCase);
                            }
                            catch { stale = true; }
                        }
                        if (stale) { Directory.Delete(d, true); Connect.Log("clean profile " + Path.GetFileName(d)); }
                        else left.Add(d);
                    }
                    catch { left.Add(d); }
                }

                // 兜底：剩下的加起来还超过 1.2GB，就只留最新的两份（一个 profile 几十 MB，正常不会有这么多）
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
                    info.Sort(delegate (KeyValuePair<DateTime, string> a, KeyValuePair<DateTime, string> b) { return b.Key.CompareTo(a.Key); });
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

        /// <summary>
        /// 渲染临时目录：每渲染一次会留几张 jpg/png（一张 1~3MB），攒起来很可观。
        /// 超过 30 分钟的一律删掉 —— 这些都是用完即弃的中间文件。
        /// </summary>
        private static void SweepWorkDir()
        {
            try
            {
                var di = new DirectoryInfo(Connect.WorkDir);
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
            try { if (_ws != null) _ws.Dispose(); } catch { }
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
            try { if (_proc != null && !_proc.HasExited) _proc.Kill(); } catch { }
            _proc = null;
            _port = 0;
            KillProfile();
        }

        /// <summary>删掉本进程的浏览器 profile —— 一个 profile 几十 MB，不删就一堆残留。</summary>
        private static void KillProfile()
        {
            string dir = _profile;
            _profile = null;
            // 先等浏览器进程真的退出：它没退干净时目录里的文件是锁着的，删不掉就留成垃圾
            try
            {
                if (_proc != null && !_proc.HasExited)
                {
                    _proc.Kill();
                    _proc.WaitForExit(3000);
                }
            }
            catch { }
            if (!string.IsNullOrEmpty(dir))
            {
                for (int i = 0; i < 20; i++)
                {
                    try { if (!Directory.Exists(dir)) break; Directory.Delete(dir, true); break; }
                    catch { Thread.Sleep(100); }
                }
            }
            // 顺便把这次会话里其它已经退出的实例留下的也清掉（一次测试会开好几个 PowerPoint）
            try
            {
                string root = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "LiquidGlass");
                if (Directory.Exists(root)) CleanupProfiles(root, null);
            }
            catch { }
        }

        /// <summary>PowerPoint 退出时调用：不留无头浏览器和它的缓存目录。</summary>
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
            return Ser.DeserializeObject(text) as Dictionary<string, object>;
        }

        /// <summary>发一条 CDP 命令，返回原始 JSON 文本（大响应不走反序列化）。</summary>
        private static string SendRaw(string method, Dictionary<string, object> pars)
        {
            if (_ws == null) throw new Exception("调试连接未建立");
            int id = ++_msgId;
            var msg = new Dictionary<string, object> { { "id", id }, { "method", method } };
            if (pars != null) msg["params"] = pars;

            byte[] data = Encoding.UTF8.GetBytes(Ser.Serialize(msg));
            if (!_ws.SendAsync(new ArraySegment<byte>(data), WebSocketMessageType.Text, true, CancellationToken.None).Wait(15000))
                throw new TimeoutException("发送超时 " + method);

            string needle = "\"id\":" + id;
            var deadline = DateTime.UtcNow.AddSeconds(30);
            while (DateTime.UtcNow < deadline)
            {
                string text = Receive(deadline);
                if (text == null) continue;
                if (text.IndexOf(needle, StringComparison.Ordinal) >= 0) return text;
            }
            throw new TimeoutException("等待响应超时 " + method);
        }

        private static string Receive(DateTime deadline)
        {
            var buf = new byte[256 * 1024];
            using (var ms = new MemoryStream())
            {
                while (true)
                {
                    int remain = (int)(deadline - DateTime.UtcNow).TotalMilliseconds;
                    if (remain <= 0) throw new TimeoutException("读取超时");
                    var seg = new ArraySegment<byte>(buf);
                    var task = _ws.ReceiveAsync(seg, CancellationToken.None);
                    if (!task.Wait(remain)) throw new TimeoutException("读取超时");
                    var r = task.Result;
                    if (r.MessageType == WebSocketMessageType.Close) throw new Exception("调试连接已关闭");
                    ms.Write(buf, 0, r.Count);
                    if (r.EndOfMessage) break;
                }
                return Encoding.UTF8.GetString(ms.ToArray());
            }
        }
    }

    /* ---------------- 自绘控件：Office 风格滑杆 ---------------- */
    [ComVisible(false)]
    public class GlassSlider : Control
    {
        private int _min, _max = 100, _val;
        private bool _drag, _hover;

        public string Caption = "";
        public event EventHandler ValueChanged;

        internal static readonly Color Surface = Color.FromArgb(243, 242, 241);
        internal static readonly Color Accent = Color.FromArgb(15, 108, 189);
        internal static readonly Color AccentDim = Color.FromArgb(40, 15, 108, 189);
        internal static readonly Color TextPri = Color.FromArgb(32, 31, 30);
        internal static readonly Color TextSec = Color.FromArgb(96, 94, 92);
        internal static readonly Color TrackC = Color.FromArgb(209, 207, 206);
        internal static readonly Color LineC = Color.FromArgb(225, 223, 221);
        internal static readonly Color BoxLine = Color.FromArgb(197, 195, 194);

        public GlassSlider()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer |
                     ControlStyles.UserPaint | ControlStyles.ResizeRedraw | ControlStyles.Selectable, true);
            TabStop = true;
            Cursor = Cursors.Hand;
            BackColor = Surface;
        }

        public int Min { get { return _min; } set { _min = value; Invalidate(); } }
        public int Max { get { return _max; } set { _max = value; Invalidate(); } }
        public bool Dragging { get { return _drag; } }

        public int Value
        {
            get { return _val; }
            set
            {
                int v = Math.Max(_min, Math.Min(_max, value));
                if (v == _val) return;
                _val = v;
                Invalidate();
                var h = ValueChanged;
                if (h != null) h(this, EventArgs.Empty);
            }
        }

        private float Sc { get { try { return DeviceDpi / 96f; } catch { return 1f; } } }

        private Rectangle TrackRect
        {
            get
            {
                float sc = Sc;
                int h = Math.Max(3, (int)Math.Round(4 * sc));
                int pad = (int)Math.Round(8 * sc);     // 至少容下圆钮半径，否则值为 0 时圆钮会被裁掉一半
                return new Rectangle(pad, Height - (int)Math.Round(15 * sc), Math.Max(1, Width - pad * 2), h);
            }
        }

        private int KnobX
        {
            get
            {
                var t = TrackRect;
                double f = _max > _min ? (double)(_val - _min) / (_max - _min) : 0;
                return (int)Math.Round(t.Left + t.Width * f);
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;
            g.Clear(BackColor);
            float sc = Sc;

            bool hot = _hover || Focused;

            using (var fCap = new Font("Microsoft YaHei UI", 9f))
            using (var fVal = new Font("Microsoft YaHei UI", 9f))
            {
                /* 右上角数值框（像 Office 的数字输入框） */
                int bw = (int)Math.Round(54 * sc), bh = (int)Math.Round(24 * sc);
                var box = new Rectangle(Width - bw, 0, bw, bh);
                using (var path = Round(new RectangleF(box.X + .5f, box.Y + .5f, box.Width - 1, box.Height - 1), 3 * sc))
                {
                    using (var b = new SolidBrush(Color.White))
                        g.FillPath(b, path);
                    using (var p = new Pen(hot ? Color.FromArgb(120, 120, 120) : BoxLine, 1f))
                        g.DrawPath(p, path);
                }
                // 用 GDI（TextRenderer）而不是 GDI+ DrawString：4K 下文字才够锐
                TextRenderer.DrawText(g, _val.ToString(), fVal, box, TextPri,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);

                /* 左侧名称 */
                var capRect = new Rectangle(0, 0, Width - bw - (int)(8 * sc), bh);
                TextRenderer.DrawText(g, Caption, fCap, capRect, hot ? Accent : TextPri,
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding |
                    TextFormatFlags.EndEllipsis | TextFormatFlags.SingleLine);
            }

            /* 轨道 */
            var t = TrackRect;
            using (var path = Round(new RectangleF(t.Left, t.Top, t.Width, t.Height), t.Height / 2f))
            using (var bTrack = new SolidBrush(TrackC))
                g.FillPath(bTrack, path);

            int kx = KnobX;
            int fw = Math.Max(0, kx - t.Left);
            if (fw > 0)
            {
                using (var path = Round(new RectangleF(t.Left, t.Top, Math.Max(fw, t.Height), t.Height), t.Height / 2f))
                using (var bFill = new SolidBrush(Accent))
                    g.FillPath(bFill, path);
            }

            /* 圆钮：阴影 + 白面 + 蓝环 */
            float kr = 7f * sc;
            float cy = t.Top + t.Height / 2f;
            using (var sh = new SolidBrush(Color.FromArgb(20, 0, 0, 0)))
                g.FillEllipse(sh, kx - kr - 1.5f, cy - kr + 1.5f, kr * 2 + 3, kr * 2 + 3);
            using (var bK = new SolidBrush(Color.White))
            using (var pK = new Pen(hot ? Accent : Color.FromArgb(140, 160, 180), 1.6f * sc))
            {
                var r = new RectangleF(kx - kr, cy - kr, kr * 2, kr * 2);
                g.FillEllipse(bK, r);
                g.DrawEllipse(pK, r);
            }
        }

        internal static System.Drawing.Drawing2D.GraphicsPath Round(RectangleF r, float rad)
        {
            var p = new System.Drawing.Drawing2D.GraphicsPath();
            float d = rad * 2;
            if (d <= 0) { p.AddRectangle(r); return p; }
            p.AddArc(r.X, r.Y, d, d, 180, 90);
            p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            p.CloseFigure();
            return p;
        }

        private void SetFromX(int x)
        {
            var t = TrackRect;
            double f = (double)(x - t.Left) / Math.Max(1, t.Width);
            f = Math.Max(0, Math.Min(1, f));
            Value = (int)Math.Round(_min + (_max - _min) * f);
        }

        protected override void OnMouseEnter(EventArgs e) { base.OnMouseEnter(e); _hover = true; Invalidate(); }
        protected override void OnMouseLeave(EventArgs e) { base.OnMouseLeave(e); _hover = false; Invalidate(); }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            Focus();
            _drag = true;
            SetFromX(e.X);
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (_drag) SetFromX(e.X);
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            _drag = false;
        }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            base.OnMouseWheel(e);
            Value = _val + Math.Sign(e.Delta) * Math.Max(1, (_max - _min) / 40);
        }

        protected override bool IsInputKey(Keys keyData)
        {
            if (keyData == Keys.Left || keyData == Keys.Right || keyData == Keys.Up || keyData == Keys.Down)
                return true;
            return base.IsInputKey(keyData);
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            if (e.KeyCode == Keys.Left || e.KeyCode == Keys.Down) { Value = _val - 1; e.Handled = true; }
            else if (e.KeyCode == Keys.Right || e.KeyCode == Keys.Up) { Value = _val + 1; e.Handled = true; }
        }

        protected override void OnGotFocus(EventArgs e) { base.OnGotFocus(e); Invalidate(); }
        protected override void OnLostFocus(EventArgs e) { base.OnLostFocus(e); Invalidate(); }
    }

    /// <summary>参数栏本体：塞进 PowerPoint 右侧停靠区（MsoCommandBar）里当子窗口，跟着停靠区一起缩放。</summary>
    [ComVisible(false)]
    public class PaneForm : Form
    {
        [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr h, out RECT r);
        [DllImport("user32.dll")] private static extern bool GetClientRect(IntPtr h, out RECT r);
        [DllImport("user32.dll")] private static extern bool IsWindow(IntPtr h);
        [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr h);
        [DllImport("user32.dll")] private static extern bool IsIconic(IntPtr h);
        [DllImport("user32.dll")] private static extern IntPtr SetParent(IntPtr c, IntPtr p);
        [DllImport("user32.dll")] private static extern IntPtr GetParent(IntPtr h);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr FindWindow(string cls, string title);
        [DllImport("user32.dll")]
        private static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint flags);

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT { public int L, T, R, B; }

        private const uint SWP_NOSIZE = 0x0001, SWP_NOMOVE = 0x0002, SWP_NOZORDER = 0x0004,
                           SWP_NOACTIVATE = 0x0010, SWP_SHOWWINDOW = 0x0040;

        private readonly System.Windows.Forms.Timer _fit;
        private readonly ParamPane _host;
        private IntPtr _bar;
        private int _w, _h;

        public ParamPane Host { get { return _host; } }
        public bool PaneVisible { get { try { return Visible; } catch { return false; } } }
        public bool Alive { get { try { return IsWindow(Handle); } catch { return false; } } }

        internal static IntPtr PptHwnd()
        {
            IntPtr h = Process.GetCurrentProcess().MainWindowHandle;
            if (UsableWindow(h)) return h;

            foreach (var cls in new[] { "Framework::CFrame", "PPTFrameClass" })
            {
                try
                {
                    h = FindWindow(cls, null);
                    if (UsableWindow(h)) return h;
                }
                catch { }
            }
            try
            {
                foreach (var p in Process.GetProcessesByName("POWERPNT"))
                    if (UsableWindow(p.MainWindowHandle)) return p.MainWindowHandle;
            }
            catch { }
            return IntPtr.Zero;
        }

        private static bool UsableWindow(IntPtr h)
        {
            if (h == IntPtr.Zero) return false;
            try
            {
                if (!IsWindow(h) || IsIconic(h)) return false;
                RECT r;
                if (!GetWindowRect(h, out r)) return false;
                return (r.R - r.L) > 300 && (r.B - r.T) > 200;
            }
            catch { return false; }
        }

        internal static IWin32Window PptOwner()
        {
            IntPtr h = PptHwnd();
            return h == IntPtr.Zero ? null : new WinWrap(h);
        }

        private class WinWrap : IWin32Window
        {
            private readonly IntPtr _h;
            public WinWrap(IntPtr h) { _h = h; }
            public IntPtr Handle { get { return _h; } }
        }

        public PaneForm()
        {
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            BackColor = GlassSlider.Surface;
            AutoScaleMode = AutoScaleMode.None;
            Font = new Font("Microsoft YaHei UI", 9f);
            KeyPreview = true;
            DoubleBuffered = true;
            Width = S(326);
            Height = S(720);

            /* ---- 标题栏（像 PowerPoint 任务窗格：标题 + 关闭） ---- */
            var head = new Panel { Dock = DockStyle.Top, Height = S(46), BackColor = GlassSlider.Surface };
            head.Paint += (s, e) =>
            {
                using (var p = new Pen(GlassSlider.LineC))
                    e.Graphics.DrawLine(p, 0, head.Height - 1, head.Width, head.Height - 1);
            };

            var close = new Label
            {
                Text = "✕",
                Dock = DockStyle.Right,
                Width = S(42),
                ForeColor = Color.FromArgb(50, 49, 48),
                Font = new Font("Segoe UI", 10f),
                TextAlign = ContentAlignment.MiddleCenter,
                Cursor = Cursors.Hand,
                BackColor = Color.Transparent
            };
            close.MouseEnter += (s, e) => { close.BackColor = Color.FromArgb(232, 230, 228); };
            close.MouseLeave += (s, e) => { close.BackColor = Color.Transparent; };
            close.Click += (s, e) => Connect.HidePane();

            var title = new Label
            {
                Text = "液态玻璃",
                Dock = DockStyle.Fill,
                Font = new Font("Microsoft YaHei UI", 11f, FontStyle.Bold),
                ForeColor = Color.FromArgb(32, 31, 30),
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(S(18), 0, 0, 0),
                BackColor = Color.Transparent
            };

            head.Controls.Add(title);
            head.Controls.Add(close);

            _host = new ParamPane { Dock = DockStyle.Fill };
            Controls.Add(_host);
            Controls.Add(head);

            _fit = new System.Windows.Forms.Timer { Interval = 250 };
            _fit.Tick += OnFit;
        }

        private int S(double v)
        {
            float sc = 1f;
            try { sc = DeviceDpi / 96f; } catch { }
            if (sc < 0.5f) sc = 1f;
            return (int)Math.Round(v * sc);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            using (var p = new Pen(Color.FromArgb(214, 212, 210)))
                e.Graphics.DrawLine(p, 0, 0, 0, Height);       // 左侧分隔线，和幻灯片分开
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            if (_bar != IntPtr.Zero) { SetParent(Handle, _bar); _w = _h = 0; Fit(); }
        }

        /// <summary>挂到停靠条上（跨进程也没关系：都在 POWERPNT.EXE 里）。</summary>
        /// <summary>塞进 PowerPoint 的停靠条。返回是否真的塞进去了（跨进程 SetParent 会因 DPI 上下文失败）。</summary>
        internal bool Attach(IntPtr bar)
        {
            if (!IsWindow(Handle)) return false;

            // PowerPoint 重排窗格时会销毁并重建 MsoCommandBar，刚拿到的句柄可能已经失效，
            // 所以"重新找 → 再试"几轮，不能一次失败就放弃。
            for (int i = 0; i < 4; i++)
            {
                if (bar == IntPtr.Zero || !IsWindow(bar)) bar = Connect.FindDockBar();
                if (bar != IntPtr.Zero && IsWindow(bar))
                {
                    if (GetParent(Handle) != bar) SetParent(Handle, bar);
                    if (GetParent(Handle) == bar)
                    {
                        _bar = bar;
                        Visible = true;
                        _w = _h = 0;
                        Fit();
                        EnsureTop();
                        if (!_fit.Enabled) _fit.Start();
                        return true;
                    }
                }
                System.Threading.Thread.Sleep(120);
            }
            Connect.Log("attach failed, parent=" + GetParent(Handle) + " bar=" + bar);
            return false;
        }

        /// <summary>拿不到停靠区时的退路：无边框浮窗贴在编辑区右缘。</summary>
        internal void FloatAt()
        {
            _fit.Stop();
            _bar = IntPtr.Zero;
            // 之前是塞在隐藏 holder 里的子窗口，必须先脱离父窗口，否则 SetWindowPos 只是在 holder 内部挪位置
            try { if (GetParent(Handle) != IntPtr.Zero) SetParent(Handle, IntPtr.Zero); } catch { }

            IntPtr owner = PptHwnd();
            RECT r;
            if (owner == IntPtr.Zero || !GetWindowRect(owner, out r)) return;
            int rib = Connect.RibbonHeight();
            if (rib <= 0) rib = S(148);
            int sb = Connect.StatusBarHeight();
            if (sb <= 0) sb = S(24);
            int top = r.T + rib + S(2);
            int h = Math.Max(S(320), (r.B - sb - S(2)) - top);
            int w = S(326);
            TopMost = true;
            SetWindowPos(Handle, new IntPtr(-1), r.R - w, top, w, h, SWP_SHOWWINDOW);   // HWND_TOPMOST
            Visible = true;
        }

        internal void Detach(IntPtr holder)
        {
            _fit.Stop();
            try
            {
                if (IsWindow(Handle) && holder != IntPtr.Zero) SetParent(Handle, holder);
            }
            catch { }
            _bar = IntPtr.Zero;
            try { Visible = false; } catch { }
        }

        public void Reload()
        {
            if (_host != null) _host.Reload();
        }

        public void Shutdown()
        {
            try { _fit.Stop(); _fit.Dispose(); } catch { }
            try { if (_host != null) _host.StopAll(); } catch { }
        }

        private void Fit()
        {
            RECT r;
            if (_bar == IntPtr.Zero || !IsWindow(_bar) || !GetClientRect(_bar, out r)) return;
            int w = Math.Max(80, r.R - r.L), h = Math.Max(160, r.B - r.T);
            if (w == _w && h == _h) return;
            _w = w; _h = h;
            SetWindowPos(Handle, IntPtr.Zero, 0, 0, w, h, SWP_NOZORDER | SWP_NOACTIVATE | SWP_SHOWWINDOW);
        }

        private void OnFit(object sender, EventArgs e)
        {
            if (_bar == IntPtr.Zero) return;
            bool ok;
            try { ok = IsWindow(Handle) && IsWindow(_bar); }
            catch { ok = false; }
            if (!ok)
            {
                _fit.Stop();
                try { Connect.PaneLost(this); } catch { }
                return;
            }
            try
            {
                if (GetParent(Handle) != _bar) SetParent(Handle, _bar);
                Fit();
                EnsureTop();

                // 停靠条被 PowerPoint 换掉 / 藏起来（切窗格、改布局）→ 重新找当前那条
                RECT cr;
                bool tiny = GetClientRect(_bar, out cr) && (cr.R - cr.L) < 60;
                if (!IsWindowVisible(_bar) || tiny)
                {
                    IntPtr nb = Connect.FindDockBar();
                    if (nb != IntPtr.Zero && nb != _bar) { Attach(nb); return; }
                }
            }
            catch { }
        }

        /// <summary>PowerPoint 的窗格内容（MsoWorkPane）随时可能被抬到我们上面，
        /// 于是用户看到的就是「选择窗格」。每拍把面板顶回最上层（不抢焦点）。</summary>
        private void EnsureTop()
        {
            if (!IsWindow(Handle)) return;
            if (!Visible)
            {
                try { Visible = true; } catch { }
            }
            SetWindowPos(Handle, IntPtr.Zero, 0, 0, 0, 0,
                SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);      // 不传 NOZORDER = 提到最上层
        }
    }

    /// <summary>参数侧栏内容：预设材质 + 16 个滑杆，拖动即改幻灯片。</summary>
    [ComVisible(false)]
    public class ParamPane : UserControl
    {
        private class Def
        {
            public string Key, Label;
            public int Min, Max;
            public double Scale = 1;
        }

        private readonly Dictionary<string, GlassSlider> _bars = new Dictionary<string, GlassSlider>();
        private readonly Dictionary<string, Def> _defs = new Dictionary<string, Def>();
        private readonly List<Control> _order = new List<Control>();
        private readonly Panel _body;
        private readonly TableLayoutPanel _stack;
        private readonly ComboBox _mat;
        private readonly Label _status;
        private readonly System.Windows.Forms.Timer _debounce, _pump, _sync;
        private const string CustomName = "自定义";
        private GlassParams _seed = Materials.Get("标准玻璃");
        private string _curMaterial = "标准玻璃";
        private bool _custom;
        private readonly Font _fMat = new Font("Microsoft YaHei UI", 9f);
        private readonly Font _fMark = new Font("Segoe UI", 10f, FontStyle.Bold);
        private bool _suspend;
        private bool _dirty;
        private int _loadedId = -1;
        private float _sc = 1f;

        public ParamPane()
        {
            try { _sc = DeviceDpi / 96f; } catch { _sc = 1f; }
            if (_sc < 0.5f) _sc = 1f;
            BackColor = GlassSlider.Surface;
            Font = new Font("Microsoft YaHei UI", 9f);
            DoubleBuffered = true;

            /* ---- 预设材质 ---- */
            var top = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 2,
                BackColor = GlassSlider.Surface,
                Padding = new Padding(S(18), S(8), S(18), S(10))
            };
            top.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            top.RowStyles.Add(new RowStyle(SizeType.Absolute, S(22)));
            top.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            top.Paint += (s, e) =>
            {
                using (var p = new Pen(GlassSlider.LineC))
                    e.Graphics.DrawLine(p, 0, top.Height - 1, top.Width, top.Height - 1);
            };

            var cap = new Label
            {
                Text = "预设材质",
                Dock = DockStyle.Fill,
                Font = new Font("Microsoft YaHei UI", 9f, FontStyle.Bold),
                ForeColor = GlassSlider.TextSec,
                TextAlign = ContentAlignment.MiddleLeft,
                Margin = new Padding(0),
                BackColor = Color.Transparent
            };
            var reset = new LinkLabel
            {
                Text = "恢复默认",
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleRight,
                LinkColor = GlassSlider.TextSec,
                ActiveLinkColor = GlassSlider.TextPri,
                VisitedLinkColor = GlassSlider.TextSec,
                LinkBehavior = LinkBehavior.AlwaysUnderline,
                Font = new Font("Microsoft YaHei UI", 9f),
                UseCompatibleTextRendering = false,
                Margin = new Padding(0),
                BackColor = Color.Transparent
            };
            reset.LinkClicked += (s, e) =>
            {
                string name = _custom ? _curMaterial : Convert.ToString(_mat.SelectedItem);
                SyncFrom(Materials.Get(name));
                Restart();
            };

            _mat = new ComboBox
            {
                Dock = DockStyle.Fill,
                DropDownStyle = ComboBoxStyle.DropDownList,
                FlatStyle = FlatStyle.Standard,
                DrawMode = DrawMode.OwnerDrawFixed,
                ItemHeight = S(22),
                Font = new Font("Microsoft YaHei UI", 9f),
                Margin = new Padding(0, S(4), 0, S(2)),
                BackColor = Color.White
            };
            foreach (var k in Materials.All.Keys) _mat.Items.Add(k);
            _mat.Items.Add(CustomName);
            _mat.DrawItem += DrawMaterialItem;
            _mat.SelectedIndexChanged += (s, e) => { if (!_suspend) ApplyMaterial(); };

            top.Controls.Add(cap, 0, 0);
            top.Controls.Add(reset, 1, 0);
            top.Controls.Add(_mat, 0, 1);
            top.SetColumnSpan(_mat, 2);

            /* ---- 底部状态 ---- */
            var foot = new Panel { Dock = DockStyle.Fill, BackColor = GlassSlider.Surface };
            foot.Paint += (s, e) =>
            {
                using (var p = new Pen(GlassSlider.LineC))
                    e.Graphics.DrawLine(p, 0, 0, foot.Width, 0);
            };
            _status = new Label
            {
                Text = "",
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(S(18), 0, S(110), 0),
                ForeColor = GlassSlider.TextSec,
                Font = new Font("Microsoft YaHei UI", 8.5f)
            };
            var upd = new LinkLabel
            {
                Text = "重截背景",
                AutoSize = false,
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleRight,
                LinkColor = GlassSlider.TextSec,
                ActiveLinkColor = GlassSlider.TextPri,
                VisitedLinkColor = GlassSlider.TextSec,
                LinkBehavior = LinkBehavior.AlwaysUnderline,
                Font = new Font("Microsoft YaHei UI", 9f),
                UseCompatibleTextRendering = false,
                BackColor = Color.Transparent
            };
            upd.LinkClicked += (s, e) =>
            {
                try { _status.Text = "重新截背景…"; Connect.UpdateCurrent(); _status.Text = "已按当前背景重做"; }
                catch (Exception ex) { _status.Text = "失败：" + ex.Message; }
            };
            var footRight = new Panel
            {
                Dock = DockStyle.Right,
                Width = S(104),
                BackColor = GlassSlider.Surface,
                Padding = new Padding(0, 0, S(16), 0)   // 留出右边距，别让文字贴到窗边被裁
            };
            footRight.Controls.Add(upd);
            foot.Controls.Add(_status);
            foot.Controls.Add(footRight);
            footRight.BringToFront();

            /* ---- 滑杆列表 ---- */
            _body = new Panel { Dock = DockStyle.Fill, AutoScroll = true, BackColor = GlassSlider.Surface };
            _stack = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                BackColor = GlassSlider.Surface
            };
            _stack.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            _body.Controls.Add(_stack);

            var root = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 3,
                BackColor = GlassSlider.Surface
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, S(76)));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, S(46)));
            root.Controls.Add(top, 0, 0);
            root.Controls.Add(_body, 0, 1);
            root.Controls.Add(foot, 0, 2);
            Controls.Add(root);

            BuildRows();

            _debounce = new System.Windows.Forms.Timer { Interval = 170 };
            _debounce.Tick += (s, e) => { _debounce.Stop(); Fire(); };

            _pump = new System.Windows.Forms.Timer { Interval = 60 };
            _pump.Tick += (s, e) =>
            {
                string m = Connect.PumpLive();
                if (m != null) _status.Text = m + " · " + DateTime.Now.ToString("HH:mm:ss");
                if (_dirty && !_debounce.Enabled) _debounce.Start();
            };

            _sync = new System.Windows.Forms.Timer { Interval = 700 };
            _sync.Tick += (s, e) => SyncSelection();

            _pump.Start();
            _sync.Start();
        }

        /// <summary>下拉项：左边一个勾（当前材质），右边名称。空白只留一个勾位，不再有大段缩进。</summary>
        private void DrawMaterialItem(object sender, DrawItemEventArgs e)
        {
            if (e.Index < 0) return;
            bool sel = (e.State & DrawItemState.Selected) != 0;
            using (var b = new SolidBrush(sel ? Color.FromArgb(232, 242, 252) : Color.White))
                e.Graphics.FillRectangle(b, e.Bounds);

            string txt = Convert.ToString(_mat.Items[e.Index]);
            bool mark = !_custom && string.Equals(txt, _curMaterial, StringComparison.Ordinal);

            // 收起状态：ComboBox 给的 e.Bounds 自带 ~22px 左边距（留给图标位），要拉回控件坐标，否则前面一大片空白
            var rf = e.Bounds;
            if ((e.State & DrawItemState.ComboBoxEdit) != 0)
                rf = new Rectangle(1, e.Bounds.Y, Math.Max(1, Width - 1), e.Bounds.Height);
            int cw = S(20);
            if (mark)
            {
                TextRenderer.DrawText(e.Graphics, "\u2713", _fMark,
                    new Rectangle(rf.X + S(1), rf.Y, cw, rf.Height), GlassSlider.Accent,
                    TextFormatFlags.VerticalCenter | TextFormatFlags.HorizontalCenter | TextFormatFlags.NoPadding);
            }
            int tx = rf.X + S(2) + cw;
            var tr = new Rectangle(tx, rf.Y, Math.Max(1, rf.Right - tx - S(4)), rf.Height);
            TextRenderer.DrawText(e.Graphics, txt, _fMat, tr,
                string.Equals(txt, CustomName, StringComparison.Ordinal) ? GlassSlider.TextSec : GlassSlider.TextPri,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding);
        }

        private int S(double v) { return (int)Math.Round(v * _sc); }

        private static Def D(string key, string label, int min, int max, double scale = 1)
        {
            return new Def { Key = key, Label = label, Min = min, Max = max, Scale = scale };
        }

        private void BuildRows()
        {
            Section("玻璃形状",
                D("bezel", "弧边宽度", 0, 120),
                D("refract", "折射力度", 0, 250, 0.01),
                D("thickness", "透镜厚度", 0, 160),
                D("mag", "内容缩放", -60, 80, 0.001),
                D("blur", "背景模糊", 0, 60),
                D("dispersion", "彩虹色散", 0, 150, 0.01),
                D("dispDepth", "色散范围", 0, 100, 0.01));
            Section("表面质感",
                D("edgeAngle", "边缘坡度", 50, 300, 0.01),
                D("tint", "颜色浓度", 0, 100, 0.01),
                D("spec", "高光强度", 0, 200, 0.01),
                D("glowWidth", "高光宽度", 10, 60, 0.1),
                D("grain", "纹理强度", 0, 100, 0.01),
                D("grainAngle", "纹理方向", -180, 180),
                D("grainScale", "纹理粗细", 50, 600, 0.01));
            Section("光影",
                D("lightDeg", "光源方向", -180, 180),
                D("shadow", "投影浓度", 0, 100, 0.01));

            foreach (var c in _order)
            {
                int row = _stack.RowCount++;
                _stack.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                c.Dock = DockStyle.Fill;
                _stack.Controls.Add(c, 0, row);
            }
            SyncFrom(LoadSeed());
        }

        private void Section(string title, params Def[] defs)
        {
            var band = new Label
            {
                Text = title,
                AutoSize = false,
                Height = S(30),
                BackColor = GlassSlider.Surface,
                ForeColor = GlassSlider.TextPri,
                Font = new Font("Microsoft YaHei UI", 10f, FontStyle.Bold),
                TextAlign = ContentAlignment.BottomLeft,
                Padding = new Padding(0, 0, 0, S(6)),
                Margin = new Padding(0, S(14), 0, S(2))
            };
            _order.Add(band);

            foreach (var d in defs)
            {
                var bar = new GlassSlider
                {
                    Caption = d.Label,
                    Min = d.Min,
                    Max = d.Max,
                    Height = S(46),
                    Margin = new Padding(0, 0, 0, S(26)),
                    BackColor = GlassSlider.Surface
                };
                bar.ValueChanged += (s, e) => { if (!_suspend) { MarkCustom(); Restart(); } };
                _bars[d.Key] = bar;
                _defs[d.Key] = d;
                _order.Add(bar);
            }
        }

        /// <summary>节流：拖动时每 ~170ms 出一帧，别把渲染堆起来。</summary>
        private void Restart()
        {
            _dirty = true;
            if (!_debounce.Enabled) _debounce.Start();
        }

        private void Fire()
        {
            if (Connect.LiveBusy) return;          // 上一帧还在渲染，等它回来再补
            if (!_dirty) { _debounce.Stop(); return; }
            _dirty = false;
            string msg = Connect.LiveApply(CurrentParams());
            _status.Text = msg + " · " + DateTime.Now.ToString("HH:mm:ss");
        }

        private void ApplyMaterial()
        {
            string name = Convert.ToString(_mat.SelectedItem);
            if (string.Equals(name, CustomName, StringComparison.Ordinal))
            {
                // 手动选"自定义"只是回到自定义状态，不改动当前参数
                _custom = true;
                _mat.Invalidate();
                return;
            }
            _curMaterial = name;
            _custom = false;
            SyncFrom(Materials.Get(name));
            Restart();
        }

        /// <summary>用户动了滑杆 → 预设下拉自动变成"自定义"。</summary>
        private void MarkCustom()
        {
            if (_custom) return;
            _custom = true;
            _suspend = true;
            try { _mat.SelectedIndex = _mat.Items.Count - 1; } catch { }
            finally { _suspend = false; }
            _mat.Invalidate();
        }

        private GlassParams LoadSeed()
        {
            try
            {
                int id;
                var p = Connect.LoadPaneParams(out id);
                if (p != null) { _loadedId = id; return p; }
            }
            catch { }
            return Materials.Get(_curMaterial);
        }

        /// <summary>面板显示时调用：把当前选中玻璃的参数装进滑杆。</summary>
        public void Reload()
        {
            var p = LoadSeed();
            SyncFrom(p);
            _status.Text = "";
        }

        /// <summary>窗口要没了：把内部定时器全停掉，别再去碰死句柄。</summary>
        public void StopAll()
        {
            try { _pump.Stop(); } catch { }
            try { _sync.Stop(); } catch { }
            try { _debounce.Stop(); } catch { }
        }

        private void SyncSelection()
        {
            if (_suspend) return;
            foreach (var b in _bars.Values) if (b.Dragging) return;
            try
            {
                int id;
                var p = Connect.LoadPaneParams(out id);
                if (p == null || id == 0 || id == _loadedId) return;
                _loadedId = id;
                SyncFrom(p);
                _status.Text = "已载入所选玻璃的参数";
            }
            catch { }
        }

        private void SyncFrom(GlassParams p)
        {
            if (p == null) return;
            _seed = p.Clone();
            _suspend = true;
            try
            {
                Func<string, int> V = k => (int)Math.Round(Get(p, k) / _defs[k].Scale);
                foreach (var kv in _bars) kv.Value.Value = V(kv.Key);

                bool isCustom = string.IsNullOrEmpty(p.Material)
                    || string.Equals(p.Material, CustomName, StringComparison.Ordinal)
                    || !Materials.All.ContainsKey(p.Material);
                if (isCustom)
                {
                    _custom = true;
                    _mat.SelectedIndex = _mat.Items.Count - 1;
                }
                else
                {
                    _custom = false;
                    _curMaterial = p.Material;
                    int i = _mat.Items.IndexOf(p.Material);
                    if (i >= 0) _mat.SelectedIndex = i;
                }
                _mat.Invalidate();
            }
            finally { _suspend = false; }
        }

        private static double Get(GlassParams p, string k)
        {
            switch (k)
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

        private GlassParams CurrentParams()
        {
            var r = _seed.Clone();
            Func<string, double> V = k => _bars[k].Value * _defs[k].Scale;
            r.bezel = V("bezel");
            r.refract = V("refract");
            r.thickness = V("thickness");
            r.mag = V("mag");
            r.blur = V("blur");
            r.dispersion = V("dispersion");
            r.dispDepth = V("dispDepth");
            r.edgeAngle = V("edgeAngle");
            r.tint = V("tint");
            r.spec = V("spec");
            r.glowWidth = V("glowWidth");
            r.grain = V("grain");
            r.grainAngle = V("grainAngle");
            r.grainScale = V("grainScale");
            r.lightDeg = V("lightDeg");
            r.shadow = V("shadow");
            r.Material = Convert.ToString(_mat.SelectedItem);
            return r;
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                try { _debounce.Stop(); _debounce.Dispose(); } catch { }
                try { _pump.Stop(); _pump.Dispose(); } catch { }
                try { _sync.Stop(); _sync.Dispose(); } catch { }
            }
            base.Dispose(disposing);
        }
    }
}
