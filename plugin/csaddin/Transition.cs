using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using LiquidGlass.Media;

namespace LiquidGlassAddin
{
    /// <summary>一次跨页液态玻璃切换录制的配置参数。</summary>
    internal sealed class TransitionSpec
    {
        public string DeliveryMode = "inplace"; // "inplace" (B页开场临时视频) | "bridge" (A、B之间自动过渡页)
        public double Duration = 1.2;           // 切换时长（秒）
        public int Fps = 30;                    // 帧率（30 / 60）
        public int TargetHeight = 1080;         // 视频目标垂直分辨率（1080 / 720）
        public int OrigEntryEffect = 3954;      // 原生切换枚举（默认 3954 = ppEffectMorphByObject）
        public bool ForceNativeBg = false;      // 强制走 PPT 原生底图导出（默认自动判定）

        public Dictionary<string, object> ToDict()
        {
            return new Dictionary<string, object>
            {
                {"mode", DeliveryMode},
                {"dur", Duration},
                {"fps", Fps},
                {"h", TargetHeight},
                {"eff", OrigEntryEffect},
                {"fnb", ForceNativeBg ? 1 : 0}
            };
        }

        public static TransitionSpec FromJson(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return null;
            try
            {
                var d = Json.Read(raw) as Dictionary<string, object>;
                if (d == null) return null;
                return new TransitionSpec
                {
                    DeliveryMode = d.ContainsKey("mode") ? Convert.ToString(d["mode"]) : "inplace",
                    Duration = d.ContainsKey("dur") ? GlassParams.ToD(d["dur"], 1.2) : 1.2,
                    Fps = d.ContainsKey("fps") ? (int)GlassParams.ToD(d["fps"], 30) : 30,
                    TargetHeight = d.ContainsKey("h") ? (int)GlassParams.ToD(d["h"], 1080) : 1080,
                    OrigEntryEffect = d.ContainsKey("eff") ? (int)GlassParams.ToD(d["eff"], 3954) : 3954,
                    ForceNativeBg = d.ContainsKey("fnb") && GlassParams.ToD(d["fnb"], 0) > 0.5
                };
            }
            catch { return null; }
        }
    }

    /// <summary>某一页中单块液态玻璃在切换端点（A页终态 / B页初态）的完整几何与光学快照。</summary>
    internal sealed class TransGlassEnd
    {
        public int GlassId;
        public int TargetId;
        public int ZOrder;
        public string Name;
        public string BangKey;          // 若以 !! 开头，保存标准化键（小写）
        public string OriginKey;        // 同源血缘键（LG_OriginId 或 LG_OwnerKey）
        public string TextContent;      // 目标形状文本内容（用于辅助匹配）
        public double Cx, Cy, W, H;     // 幻灯片坐标（pt）
        public double RotDeg;
        public double RadiusPt;
        public int ShapeCode;
        public GlassParams Params;
        public double Opacity = 1.0;    // A页终态或B页初态可见度
        public double BgDarken, BgLighten, Desaturate;
        public bool HasTextOverlay;
        public NativeGlassEngine.BgraSurface TextSprite; // 预捕获的透明文字贴图（紧贴文字范围）
        public double TextAnchorX, TextAnchorY;          // 文字精灵左上角相对形状中心 (Cx,Cy) 的像素偏移
    }

    /// <summary>跨页配对结果：可以是 A→B 平滑变形对、仅 A 淡出、或仅 B 淡入。</summary>
    internal sealed class TransGlassPair
    {
        public TransGlassEnd A;         // null 表示 B 页新增玻璃（淡入）
        public TransGlassEnd B;         // null 表示 A 页消失玻璃（淡出）
        public string MatchReason;      // "!!" | "origin" | "name" | "auto" | "fadeout" | "fadein"
        public int SortZ;               // 排序 Z 序（优先取 B，次取 A）
    }

    /// <summary>给 TransitionForm 展示用的只读预检信息。</summary>
    internal sealed class TransitionPreviewInfo
    {
        public int SlideIndexA;
        public int SlideIndexB;
        public int OrigEntryEffect;
        public double OrigDuration;
        public string EffectDisplayName;
        public bool IsMorph;
        public bool HasExistingTransition;
        public string ExistingMode;
        public bool ExistingHidden;
        public int GlassCountA;
        public int GlassCountB;
        public int MatchedCount;
        public int FadeOutCount;
        public int FadeInCount;
        public bool LikelyDynamicBg;
        public string SummaryLines;
    }

    /// <summary>一次完整跨页切换渲染计划（纯托管数据，不含渲染期 COM 对象）。</summary>
    internal sealed class TransitionPlan
    {
        public int SlideIndexA;
        public int SlideIndexB;
        public double SlideW, SlideH;
        public int VideoW, VideoH;
        public int Fps;
        public double Duration;
        public int ContentFrames;
        public int TailPadFrames = 2;
        public bool UseMorphEase;
        public bool HasDynamicBgVideo;
        public string NativeBgMp4;
        public int NativeActiveStart;
        public int NativeActiveEnd;
        public NativeGlassEngine.BgraSurface BgSurfaceA;
        public NativeGlassEngine.BgraSurface BgSurfaceB;
        public string OutputMp4;
        public List<TransGlassPair> Pairs = new List<TransGlassPair>();
        public readonly List<string> TempFiles = new List<string>();
        public TransitionSpec Spec;
    }

    public partial class Connect
    {
        private static string TransDir
        {
            get
            {
                string d = Path.Combine(RootDir, "trans");
                try
                {
                    Directory.CreateDirectory(d);
                    var old = DateTime.UtcNow.AddDays(-7);
                    foreach (var f in Directory.GetFiles(d, "*.mp4"))
                    {
                        try { if (File.GetLastWriteTimeUtc(f) < old) File.Delete(f); } catch { }
                    }
                }
                catch { }
                return d;
            }
        }

        /* ---------------- 功能区入口 ---------------- */

        public void OnRecordTransition(object control)
        {
            SafeRun("页面切换", RecordTransitionInteractive);
        }

        /* ---------------- 切换类型识别与工具 ---------------- */

        internal static bool IsMorphEffect(int eff)
        {
            // ppEffectMorphByObject = 3954, ppEffectMorphByWord = 3955, ppEffectMorphByChar = 3956
            return eff == 3954 || eff == 3955 || eff == 3956;
        }

        internal static string TransitionEffectName(int eff)
        {
            if (eff == 0) return "无切换（将按平滑处理）";
            if (eff == 3954) return "平滑（按对象）";
            if (eff == 3955) return "平滑（按字词）";
            if (eff == 3956) return "平滑（按字符）";
            if (eff == 3844 || eff == 1793 || eff == 3849) return "淡出 / 切换";
            if (eff >= 3852 && eff <= 3855) return "推进";
            if (eff >= 2817 && eff <= 2820) return "擦除";
            if (eff >= 3585 && eff <= 3588) return "劈裂";
            if (eff >= 3860 && eff <= 3863) return "揭示 / 切出";
            if (eff >= 3870 && eff <= 3953) return "立体 / 动态切换";
            return "原生切换 (#" + eff + ")";
        }

        private static bool IsBridgeSlide(dynamic slide)
        {
            if (slide == null) return false;
            try { return Convert.ToString(slide.Tags["LG_TransBridge"]) == "1"; }
            catch { return false; }
        }

        private static dynamic FindTransVideoOnSlide(dynamic slide)
        {
            if (slide == null) return null;
            try
            {
                dynamic shapes = slide.Shapes;
                for (int i = 1; i <= (int)shapes.Count; i++)
                {
                    dynamic s = shapes[i];
                    if (IsTransVideo(s)) return s;
                }
            }
            catch { }
            return null;
        }

        /// <summary>获取目标页 B 对应的“真正上一页 A”（自动跳过插件插入的过渡页）。</summary>
        private static dynamic ResolveSourceSlideA(dynamic pres, dynamic slideB, out dynamic existingBridge)
        {
            existingBridge = null;
            if (pres == null || slideB == null) return null;
            try
            {
                int idxB = (int)slideB.SlideIndex;
                if (idxB <= 1) return null;
                dynamic prev = pres.Slides[idxB - 1];
                if (IsBridgeSlide(prev))
                {
                    existingBridge = prev;
                    if (idxB - 2 >= 1) return pres.Slides[idxB - 2];
                    return null;
                }
                return prev;
            }
            catch { return null; }
        }

        /// <summary>如果当前选中页本身是插件生成的过渡页，自动跳转到它服务的目标页 B。</summary>
        private static dynamic ResolveTargetSlideB(dynamic pres, dynamic curSlide)
        {
            if (pres == null || curSlide == null) return curSlide;
            if (!IsBridgeSlide(curSlide)) return curSlide;
            try
            {
                int idx = (int)curSlide.SlideIndex;
                if (idx + 1 <= (int)pres.Slides.Count) return pres.Slides[idx + 1];
            }
            catch { }
            return curSlide;
        }

        private static void ReadEffectiveTransition(dynamic slideB, out int eff, out double dur, out bool hasBackup, out string existingMode)
        {
            eff = 0;
            dur = 1.2;
            hasBackup = false;
            existingMode = "";
            if (slideB == null) return;
            try
            {
                string savedEff = Convert.ToString(slideB.Tags["LG_TransOrigEffect"]);
                string savedDur = Convert.ToString(slideB.Tags["LG_TransOrigDur"]);
                existingMode = Convert.ToString(slideB.Tags["LG_TransMode"]);
                int e;
                if (!string.IsNullOrEmpty(savedEff) && int.TryParse(savedEff, out e))
                {
                    eff = e;
                    hasBackup = true;
                    double d;
                    if (!string.IsNullOrEmpty(savedDur) &&
                        double.TryParse(savedDur, NumberStyles.Float, CultureInfo.InvariantCulture, out d) && d > 0.05)
                        dur = d;
                    else
                        dur = 1.2;
                    return;
                }
            }
            catch { }

            try
            {
                eff = (int)slideB.SlideShowTransition.EntryEffect;
                double d = Convert.ToDouble(slideB.SlideShowTransition.Duration, CultureInfo.InvariantCulture);
                if (d > 0.05 && d <= 30.0) dur = d;
                else dur = IsMorphEffect(eff) ? 2.0 : 1.0;
            }
            catch { }
        }

        /* ---------------- 预检与交互流程 ---------------- */

        internal static TransitionPreviewInfo InspectTransition(dynamic pres, dynamic slideB)
        {
            dynamic existingBridge;
            dynamic slideA = ResolveSourceSlideA(pres, slideB, out existingBridge);
            if (slideA == null) return null;

            int eff; double dur; bool hasBackup; string existingMode;
            ReadEffectiveTransition(slideB, out eff, out dur, out hasBackup, out existingMode);

            dynamic existingVid = FindTransVideoOnSlide(slideB);
            bool hidden = false;
            if (existingVid != null)
            {
                try { hidden = (int)existingVid.Visible == 0; } catch { }
            }
            bool hasExisting = hasBackup || existingVid != null || existingBridge != null;
            if (string.IsNullOrEmpty(existingMode))
                existingMode = existingBridge != null ? "bridge" : (existingVid != null ? "inplace" : "");

            var endsA = CollectSlideGlassEnds(slideA, true, false, 0, 0);
            var endsB = CollectSlideGlassEnds(slideB, false, false, 0, 0);
            var pairs = MatchGlassEnds(endsA, endsB, SlideDiagPt(pres));

            int matched = 0, fadeOut = 0, fadeIn = 0;
            var lines = new List<string>();
            for (int i = 0; i < pairs.Count; i++)
            {
                var p = pairs[i];
                if (p.A != null && p.B != null)
                {
                    matched++;
                    string why = p.MatchReason == "!!" ? "（!! 强制配对）"
                               : p.MatchReason == "origin" ? "（同源自动配对）"
                               : p.MatchReason == "name" ? "（同名配对）" : "（自动配对）";
                    lines.Add("• " + SafeLabel(p.A) + "  →  " + SafeLabel(p.B) + "  " + why);
                }
                else if (p.A != null)
                {
                    fadeOut++;
                    lines.Add("• " + SafeLabel(p.A) + "  →  淡出消失");
                }
                else if (p.B != null)
                {
                    fadeIn++;
                    lines.Add("• 新出现  →  " + SafeLabel(p.B) + "（平滑淡入）");
                }
            }
            if (lines.Count == 0)
                lines.Add("（这两页上没有检测到液态玻璃）");

            bool likelyDyn = !IsMorphEffect(eff) && eff != 0;
            if (!likelyDyn)
                likelyDyn = QuickSlideNonGlassDiffers(slideA, slideB);

            return new TransitionPreviewInfo
            {
                SlideIndexA = (int)slideA.SlideIndex,
                SlideIndexB = (int)slideB.SlideIndex,
                OrigEntryEffect = eff,
                OrigDuration = dur,
                EffectDisplayName = TransitionEffectName(eff),
                IsMorph = IsMorphEffect(eff) || eff == 0,
                HasExistingTransition = hasExisting,
                ExistingMode = existingMode,
                ExistingHidden = hidden,
                GlassCountA = endsA.Count,
                GlassCountB = endsB.Count,
                MatchedCount = matched,
                FadeOutCount = fadeOut,
                FadeInCount = fadeIn,
                LikelyDynamicBg = likelyDyn,
                SummaryLines = string.Join("\r\n", lines.ToArray())
            };
        }

        private static string SafeLabel(TransGlassEnd e)
        {
            if (e == null) return "玻璃";
            string n = string.IsNullOrEmpty(e.Name) ? ("玻璃#" + e.GlassId) : e.Name;
            if (!string.IsNullOrEmpty(e.TextContent))
            {
                string t = e.TextContent.Replace("\r", " ").Replace("\n", " ").Trim();
                if (t.Length > 10) t = t.Substring(0, 10) + "…";
                if (t.Length > 0) n += "「" + t + "」";
            }
            return n;
        }

        private static double SlideDiagPt(dynamic pres)
        {
            try
            {
                double w = Convert.ToDouble(pres.PageSetup.SlideWidth, CultureInfo.InvariantCulture);
                double h = Convert.ToDouble(pres.PageSetup.SlideHeight, CultureInfo.InvariantCulture);
                return Math.Sqrt(w * w + h * h);
            }
            catch { return 1100.0; }
        }

        /// <summary>轻量预判两页非玻璃底图元素是否有变动（用于弹窗提示，最终仍以像素级对比为准）。</summary>
        private static bool QuickSlideNonGlassDiffers(dynamic slideA, dynamic slideB)
        {
            try
            {
                var sigA = NonGlassShapeSig(slideA);
                var sigB = NonGlassShapeSig(slideB);
                return sigA != sigB;
            }
            catch { return true; }
        }

        private static string NonGlassShapeSig(dynamic slide)
        {
            var items = new List<string>();
            try
            {
                var targetIds = new HashSet<int>();
                dynamic shapes = slide.Shapes;
                for (int i = 1; i <= (int)shapes.Count; i++)
                {
                    dynamic s = shapes[i];
                    if (IsGlass(s))
                    {
                        var inf = ReadInfo(s);
                        if (inf != null && inf.TargetId > 0) targetIds.Add(inf.TargetId);
                    }
                }
                for (int i = 1; i <= (int)shapes.Count; i++)
                {
                    dynamic s = shapes[i];
                    if (IsGlass(s) || IsAnimArtifact(s)) continue;
                    int id = 0; try { id = (int)s.Id; } catch { }
                    if (targetIds.Contains(id)) continue;
                    try { if ((int)s.Visible == 0) continue; } catch { }
                    string nm = ""; try { nm = Convert.ToString(s.Name); } catch { }
                    double l = 0, t = 0, w = 0, h = 0, r = 0;
                    try { l = Math.Round((double)s.Left, 1); t = Math.Round((double)s.Top, 1); w = Math.Round((double)s.Width, 1); h = Math.Round((double)s.Height, 1); r = Math.Round((double)s.Rotation, 1); } catch { }
                    items.Add(nm + "|" + l + "," + t + "," + w + "," + h + "," + r);
                }
            }
            catch { }
            items.Sort(StringComparer.Ordinal);
            return string.Join(";", items.ToArray());
        }

        private static void RecordTransitionInteractive()
        {
            dynamic pres = null, curSlide = null;
            try
            {
                pres = _app.ActivePresentation;
                curSlide = _app.ActiveWindow.View.Slide;
            }
            catch { }
            if (pres == null || curSlide == null)
            {
                Msg("请先打开演示文稿并停留在要处理切换的那一页（目标页）。");
                return;
            }

            dynamic slideB = ResolveTargetSlideB(pres, curSlide);
            var preview = InspectTransition(pres, slideB);
            if (preview == null)
            {
                Msg("第 1 页没有上一页可以衔接。\r\n请先切到需要「从上一页过渡进来」的第 2 页或之后的幻灯片，再点「页面切换」。");
                return;
            }
            if (preview.GlassCountA == 0 && preview.GlassCountB == 0)
            {
                Msg("第 " + preview.SlideIndexA + " 页和第 " + preview.SlideIndexB + " 页上都没有检测到液态玻璃。\r\n请先选中形状点击「应用玻璃」，再录制跨页切换。");
                return;
            }

            // 读取上次保存的配置作为默认值
            TransitionSpec initial = null;
            try
            {
                string raw = Convert.ToString(slideB.Tags["LG_TransSpec"]);
                initial = TransitionSpec.FromJson(raw);
            }
            catch { }
            if (initial == null)
            {
                initial = new TransitionSpec
                {
                    DeliveryMode = "inplace",
                    Duration = preview.OrigDuration,
                    Fps = 30,
                    TargetHeight = 1080,
                    OrigEntryEffect = preview.OrigEntryEffect
                };
            }
            else
            {
                initial.OrigEntryEffect = preview.OrigEntryEffect;
                if (initial.Duration <= 0.05) initial.Duration = preview.OrigDuration;
            }

            string action;
            TransitionSpec chosen = TransitionForm.Ask(preview, initial, out action);
            if (action == "restore")
            {
                RestoreTransitionOnSlide(pres, slideB, true);
                Msg("已删除过渡视频，并把第 " + (int)slideB.SlideIndex + " 页还原成原来的切换设置。");
                return;
            }
            if (action == "toggle_vis")
            {
                bool nowVisible;
                if (ToggleTransitionVisibility(slideB, out nowVisible))
                {
                    Msg(nowVisible
                        ? "已恢复显示过渡视频，现在可以直接按 F5 放映。"
                        : "已暂时隐藏过渡视频，方便你编辑本页内容。\r\n编辑完成后记得再点一次「页面切换」→「恢复显示」或重新生成，放映才会生效。");
                }
                return;
            }
            if (action != "ok" || chosen == null) return;

            ExecuteTransitionRecord(pres, slideB, chosen, true);
        }

        /// <summary>供右侧面板「更新视频」调用：当选中的是跨页过渡视频时直接按原参数重录。</summary>
        internal static void ReRecordSelectedTransitionVideo()
        {
            dynamic pres = null, curSlide = null;
            try
            {
                pres = _app.ActivePresentation;
                curSlide = _app.ActiveWindow.View.Slide;
            }
            catch { }
            if (pres == null || curSlide == null) return;

            dynamic slideB = ResolveTargetSlideB(pres, curSlide);
            TransitionSpec spec = null;
            try
            {
                string raw = Convert.ToString(slideB.Tags["LG_TransSpec"]);
                spec = TransitionSpec.FromJson(raw);
            }
            catch { }
            if (spec == null)
            {
                RecordTransitionInteractive();
                return;
            }
            int eff; double dur; bool hasBackup; string mode;
            ReadEffectiveTransition(slideB, out eff, out dur, out hasBackup, out mode);
            spec.OrigEntryEffect = eff;
            ExecuteTransitionRecord(pres, slideB, spec, true);
        }

        internal static bool HasSelectedTransVideo()
        {
            try
            {
                dynamic sel = _app.ActiveWindow.Selection;
                if (sel == null || (int)sel.Type != 2) return false;
                dynamic sr = sel.ShapeRange;
                if ((int)sr.Count < 1) return false;
                for (int i = 1; i <= (int)sr.Count; i++)
                {
                    if (IsTransVideo(sr[i])) return true;
                }
            }
            catch { }
            return false;
        }

        private static void ExecuteTransitionRecord(dynamic pres, dynamic slideB, TransitionSpec spec, bool showUi)
        {
            bool wasWatching = _watch != null && _watch.Enabled;
            if (wasWatching) { try { _watch.Stop(); } catch { } }
            TransitionPlan plan = null;
            try
            {
                Log("trans start mode=" + spec.DeliveryMode + " dur=" + spec.Duration + " fps=" + spec.Fps + " h=" + spec.TargetHeight);
                plan = BuildTransitionPlan(pres, slideB, spec);
                if (plan == null)
                {
                    if (showUi) Msg("生成切换计划失败，请确认上一页与当前页均有效。");
                    return;
                }

                bool ok;
                if (showUi)
                {
                    ok = RunTransitionWithProgress(plan, (ct, report) => RenderTransitionPlan(plan, ct, report));
                }
                else
                {
                    RenderTransitionPlan(plan, CancellationToken.None, null);
                    ok = true;
                }
                if (!ok)
                {
                    Log("trans cancelled");
                    return;
                }

                ApplyTransitionPlan(pres, slideB, plan);
                Log("trans done mp4=" + plan.OutputMp4);
                try { if (_paneForm != null && !_paneForm.IsDisposed) _paneForm.Reload(); } catch { }
            }
            finally
            {
                if (plan != null)
                {
                    foreach (var f in plan.TempFiles)
                    {
                        try { if (!string.IsNullOrEmpty(f) && File.Exists(f)) File.Delete(f); } catch { }
                    }
                }
                if (wasWatching) { try { _watch.Start(); } catch { } }
            }
        }

        /* ---------------- 阶段 1：提取跨页端点、智能配对与混合底图捕获 ---------------- */

        private static List<TransGlassEnd> CollectSlideGlassEnds(dynamic slide, bool isEndOfA,
            bool captureTextSprites, int targetW, int targetH)
        {
            var result = new List<TransGlassEnd>();
            if (slide == null) return result;

            var glasses = AllGlassesIncludingAnimHidden(slide);
            if (glasses.Count == 0) return result;

            double sw = 960, sh = 540;
            try
            {
                sw = Convert.ToDouble(slide.Parent.PageSetup.SlideWidth, CultureInfo.InvariantCulture);
                sh = Convert.ToDouble(slide.Parent.PageSetup.SlideHeight, CultureInfo.InvariantCulture);
            }
            catch { }

            // 读取本页已有的 PPT 动画编排，确保：
            // - Slide A 取“所有页内动画播完之后的最终姿态”（若退出则跳过）；
            // - Slide B 取“进页前初始姿态”（若隐藏进入则跳过，避免提前剧透）。
            SlideChoreography choreo = null;
            try { choreo = PptAnimReader.ReadChoreography(slide, glasses, sw, sh); }
            catch (Exception ex) { Log("trans choreo read err: " + ex.Message); }

            var trackIdxByGlassId = new Dictionary<int, int>();
            if (choreo != null && choreo.Tracks != null)
            {
                for (int ti = 0; ti < choreo.Tracks.Count; ti++)
                    trackIdxByGlassId[choreo.Tracks[ti].GlassId] = ti;
            }

            for (int i = 0; i < glasses.Count; i++)
            {
                dynamic g = glasses[i];
                var inf = ReadInfo(g);
                if (inf == null) continue;
                int gid = 0; try { gid = (int)g.Id; } catch { }
                dynamic target = inf.TargetId > 0 ? FindShapeById(slide, inf.TargetId) : null;

                double cx = inf.Left + inf.Width * 0.5;
                double cy = inf.Top + inf.Height * 0.5;
                double w = inf.Width;
                double h = inf.Height;
                double rot = 0;
                try { rot = Convert.ToDouble(target != null ? target.Rotation : g.Rotation, CultureInfo.InvariantCulture); } catch { }
                double opacity = 1.0;
                double bgDarken = 0, bgLighten = 0, desat = 0;
                GlassParams p = inf.Params != null ? inf.Params.Clone() : new GlassParams();

                int tIdx;
                if (trackIdxByGlassId.TryGetValue(gid, out tIdx) && choreo != null && choreo.HasAnimations && choreo.Segments.Count > 0)
                {
                    if (isEndOfA)
                    {
                        var endPoses = choreo.Segments[choreo.Segments.Count - 1].EndPoses;
                        if (endPoses != null && tIdx < endPoses.Length)
                        {
                            var pose = endPoses[tIdx];
                            if (pose.Opacity <= 0.02 || pose.W < 1.0 || pose.H < 1.0) continue; // A 页末尾已退出
                            cx = pose.Cx; cy = pose.Cy; w = pose.W; h = pose.H; rot = pose.RotDeg;
                            opacity = pose.Opacity;
                            bgDarken = pose.BgDarken; bgLighten = pose.BgLighten; desat = pose.Desaturate;
                            if (pose.HasTintOverride)
                            {
                                p.tintColor = new double[] { pose.TintR, pose.TintG, pose.TintB };
                                p.tint = Math.Min(1.0, p.tint + pose.TintBoost);
                            }
                        }
                    }
                    else
                    {
                        var initPoses = choreo.Segments[0].InitialPoses;
                        if (initPoses != null && tIdx < initPoses.Length)
                        {
                            var pose = initPoses[tIdx];
                            if (pose.Opacity <= 0.02 || pose.W < 1.0 || pose.H < 1.0) continue; // B 页进页时未进入，不剧透
                        }
                    }
                }

                string tName = "";
                try { if (target != null) tName = Convert.ToString(target.Name); } catch { }
                string gName = "";
                try { gName = Convert.ToString(g.Name); } catch { }
                string bestName = !string.IsNullOrEmpty(tName) ? tName : gName;

                string bangKey = null;
                if (!string.IsNullOrEmpty(tName) && tName.StartsWith("!!")) bangKey = tName.Trim().ToLowerInvariant();
                else if (!string.IsNullOrEmpty(gName) && gName.StartsWith("!!")) bangKey = gName.Trim().ToLowerInvariant();

                string originKey = "";
                try
                {
                    if (target != null)
                    {
                        originKey = Convert.ToString(target.Tags["LG_OriginId"]);
                        if (string.IsNullOrEmpty(originKey)) originKey = Convert.ToString(target.Tags["LG_OwnerKey"]);
                    }
                    if (string.IsNullOrEmpty(originKey)) originKey = Convert.ToString(g.Tags["LG_OriginId"]);
                }
                catch { }

                string textContent = "";
                bool hasText = false;
                try
                {
                    if (target != null && (int)target.HasTextFrame != 0 && (int)target.TextFrame.HasText != 0)
                    {
                        textContent = Convert.ToString(target.TextFrame.TextRange.Text) ?? "";
                        hasText = textContent.Trim().Length > 0;
                    }
                }
                catch { }

                int z = 0;
                try { z = (int)(target != null ? target.ZOrderPosition : g.ZOrderPosition); } catch { }

                var end = new TransGlassEnd
                {
                    GlassId = gid,
                    TargetId = inf.TargetId,
                    ZOrder = z,
                    Name = bestName,
                    BangKey = bangKey,
                    OriginKey = originKey,
                    TextContent = textContent,
                    Cx = cx,
                    Cy = cy,
                    W = Math.Max(2.0, w),
                    H = Math.Max(2.0, h),
                    RotDeg = rot,
                    RadiusPt = inf.RadiusPt,
                    ShapeCode = inf.ShapeCode,
                    Params = p,
                    Opacity = opacity,
                    BgDarken = bgDarken,
                    BgLighten = bgLighten,
                    Desaturate = desat,
                    HasTextOverlay = hasText
                };

                if (captureTextSprites && hasText && target != null && targetW > 0 && targetH > 0)
                {
                    CaptureGlassTextOverlay(slide, target, end, sw, sh, targetW, targetH);
                }

                result.Add(end);
            }

            result.Sort((a, b) => a.ZOrder.CompareTo(b.ZOrder));
            return result;
        }

        /// <summary>零误差导出玻璃上层透明文字贴图，渲染时叠加在玻璃正上方，保证文字清晰锐利不被折射扭曲。</summary>
        private static void CaptureGlassTextOverlay(dynamic slide, dynamic targetShape, TransGlassEnd end,
            double sw, double sh, int videoW, int videoH)
        {
            dynamic refRect = null;
            string tmpPng = Path.Combine(TransDir, "txt_" + Guid.NewGuid().ToString("N") + ".png");
            int savedVis = -1;
            double savedRot = 0;
            bool rotated = false;
            try
            {
                savedVis = (int)targetShape.Visible;
                if (savedVis == 0) targetShape.Visible = -1;
                savedRot = Convert.ToDouble(targetShape.Rotation, CultureInfo.InvariantCulture);
                // 先摆正导出零旋转文字精灵，渲染时再按插值角度精确旋转
                if (Math.Abs(savedRot) > 0.05)
                {
                    targetShape.Rotation = 0f;
                    rotated = true;
                }

                refRect = slide.Shapes.AddShape(1, 0f, 0f, (float)sw, (float)sh);
                refRect.Fill.Visible = 0;
                refRect.Line.Visible = 0;

                int idxRef = -1, idxTarget = -1;
                dynamic shapes = slide.Shapes;
                int refId = (int)refRect.Id;
                int tid = (int)targetShape.Id;
                for (int i = 1; i <= (int)shapes.Count; i++)
                {
                    int sid = (int)shapes[i].Id;
                    if (sid == refId) idxRef = i;
                    else if (sid == tid) idxTarget = i;
                }
                if (idxRef <= 0 || idxTarget <= 0) return;

                dynamic range = shapes.Range(new object[] { idxRef, idxTarget });
                range.Export(tmpPng, 2, videoW, videoH, 4); // ppShapeFormatPNG = 2, ppScaleXY = 4
                if (!File.Exists(tmpPng)) return;

                var fullSurf = NativeGlassEngine.BgraSurface.FromFile(tmpPng);
                if (fullSurf.Width != videoW || fullSurf.Height != videoH)
                    fullSurf = fullSurf.ResizeBilinear(videoW, videoH);

                int tx, ty;
                var trimmed = fullSurf.TrimTransparent(out tx, out ty);
                if (trimmed != null && trimmed.Width > 0 && trimmed.Height > 0)
                {
                    double baseCxPx = (Convert.ToDouble(targetShape.Left, CultureInfo.InvariantCulture)
                                     + Convert.ToDouble(targetShape.Width, CultureInfo.InvariantCulture) * 0.5) * (videoW / sw);
                    double baseCyPx = (Convert.ToDouble(targetShape.Top, CultureInfo.InvariantCulture)
                                     + Convert.ToDouble(targetShape.Height, CultureInfo.InvariantCulture) * 0.5) * (videoH / sh);
                    end.TextSprite = trimmed;
                    end.TextAnchorX = tx - baseCxPx;
                    end.TextAnchorY = ty - baseCyPx;
                }
            }
            catch (Exception ex) { Log("trans text overlay capture err: " + ex.Message); }
            finally
            {
                if (rotated) { try { targetShape.Rotation = (float)savedRot; } catch { } }
                if (savedVis == 0) { try { targetShape.Visible = 0; } catch { } }
                if (refRect != null) { try { refRect.Delete(); } catch { } }
                try { if (File.Exists(tmpPng)) File.Delete(tmpPng); } catch { }
            }
        }

        /// <summary>4 级跨页智能配对：1) !! 官方命名 → 2) 同源血缘 → 3) 同名/同文字 → 4) 单玻璃或同形最近距离。</summary>
        private static List<TransGlassPair> MatchGlassEnds(List<TransGlassEnd> aList, List<TransGlassEnd> bList, double slideDiag)
        {
            var pairs = new List<TransGlassPair>();
            var usedA = new bool[aList.Count];
            var usedB = new bool[bList.Count];

            // 优先级 1：PPT 官方 !! 命名强制配对
            for (int i = 0; i < aList.Count; i++)
            {
                if (usedA[i] || string.IsNullOrEmpty(aList[i].BangKey)) continue;
                for (int j = 0; j < bList.Count; j++)
                {
                    if (usedB[j] || string.IsNullOrEmpty(bList[j].BangKey)) continue;
                    if (aList[i].BangKey == bList[j].BangKey)
                    {
                        usedA[i] = usedB[j] = true;
                        pairs.Add(new TransGlassPair { A = aList[i], B = bList[j], MatchReason = "!!", SortZ = bList[j].ZOrder });
                        break;
                    }
                }
            }

            // 优先级 2：同源血缘键（复制幻灯片或复制玻璃自动保留的 LG_OriginId / LG_OwnerKey）
            for (int i = 0; i < aList.Count; i++)
            {
                if (usedA[i] || string.IsNullOrEmpty(aList[i].OriginKey)) continue;
                for (int j = 0; j < bList.Count; j++)
                {
                    if (usedB[j] || string.IsNullOrEmpty(bList[j].OriginKey)) continue;
                    if (aList[i].OriginKey == bList[j].OriginKey)
                    {
                        usedA[i] = usedB[j] = true;
                        pairs.Add(new TransGlassPair { A = aList[i], B = bList[j], MatchReason = "origin", SortZ = bList[j].ZOrder });
                        break;
                    }
                }
            }

            // 优先级 3：相同非空文字或同自定义名称
            for (int i = 0; i < aList.Count; i++)
            {
                if (usedA[i]) continue;
                string txtA = (aList[i].TextContent ?? "").Trim();
                for (int j = 0; j < bList.Count; j++)
                {
                    if (usedB[j]) continue;
                    string txtB = (bList[j].TextContent ?? "").Trim();
                    bool sameText = txtA.Length > 0 && txtA == txtB;
                    bool sameName = !string.IsNullOrEmpty(aList[i].Name) && aList[i].Name == bList[j].Name && !IsGenericShapeName(aList[i].Name);
                    if (sameText || sameName)
                    {
                        usedA[i] = usedB[j] = true;
                        pairs.Add(new TransGlassPair { A = aList[i], B = bList[j], MatchReason = "name", SortZ = bList[j].ZOrder });
                        break;
                    }
                }
            }

            // 优先级 4：剩余项贪心匹配（若两端恰好各剩 1 块直接配对；否则同形状优先 + 距离最近）
            var remA = new List<int>();
            var remB = new List<int>();
            for (int i = 0; i < aList.Count; i++) if (!usedA[i]) remA.Add(i);
            for (int j = 0; j < bList.Count; j++) if (!usedB[j]) remB.Add(j);

            if (remA.Count == 1 && remB.Count == 1)
            {
                int ia = remA[0], ib = remB[0];
                usedA[ia] = usedB[ib] = true;
                pairs.Add(new TransGlassPair { A = aList[ia], B = bList[ib], MatchReason = "auto", SortZ = bList[ib].ZOrder });
            }
            else if (remA.Count > 0 && remB.Count > 0)
            {
                var cands = new List<Tuple<double, int, int>>();
                double maxDist = Math.Max(300.0, slideDiag * 0.90);
                foreach (int ia in remA)
                {
                    foreach (int ib in remB)
                    {
                        double dx = aList[ia].Cx - bList[ib].Cx;
                        double dy = aList[ia].Cy - bList[ib].Cy;
                        double dist = Math.Sqrt(dx * dx + dy * dy);
                        if (dist > maxDist) continue;
                        double shapePenalty = aList[ia].ShapeCode == bList[ib].ShapeCode ? 0 : slideDiag * 0.25;
                        cands.Add(Tuple.Create(dist + shapePenalty, ia, ib));
                    }
                }
                cands.Sort((x, y) => x.Item1.CompareTo(y.Item1));
                foreach (var c in cands)
                {
                    if (usedA[c.Item2] || usedB[c.Item3]) continue;
                    usedA[c.Item2] = usedB[c.Item3] = true;
                    pairs.Add(new TransGlassPair { A = aList[c.Item2], B = bList[c.Item3], MatchReason = "auto", SortZ = bList[c.Item3].ZOrder });
                }
            }

            // 未配对项：A 独有淡出，B 独有淡入
            for (int i = 0; i < aList.Count; i++)
                if (!usedA[i]) pairs.Add(new TransGlassPair { A = aList[i], B = null, MatchReason = "fadeout", SortZ = aList[i].ZOrder });
            for (int j = 0; j < bList.Count; j++)
                if (!usedB[j]) pairs.Add(new TransGlassPair { A = null, B = bList[j], MatchReason = "fadein", SortZ = bList[j].ZOrder });

            pairs.Sort((x, y) => x.SortZ.CompareTo(y.SortZ));
            return pairs;
        }

        private static bool IsGenericShapeName(string name)
        {
            if (string.IsNullOrEmpty(name)) return true;
            return name.StartsWith("LiquidGlass", StringComparison.OrdinalIgnoreCase)
                || name.StartsWith("Picture ", StringComparison.OrdinalIgnoreCase)
                || name.StartsWith("图片 ", StringComparison.OrdinalIgnoreCase);
        }

        private static TransitionPlan BuildTransitionPlan(dynamic pres, dynamic slideB, TransitionSpec spec)
        {
            dynamic existingBridge;
            dynamic slideA = ResolveSourceSlideA(pres, slideB, out existingBridge);
            if (slideA == null) return null;

            double sw = Convert.ToDouble(pres.PageSetup.SlideWidth, CultureInfo.InvariantCulture);
            double sh = Convert.ToDouble(pres.PageSetup.SlideHeight, CultureInfo.InvariantCulture);
            int targetH = Math.Max(480, Math.Min(2160, spec.TargetHeight));
            targetH = (targetH / 2) * 2;
            int targetW = (int)Math.Round(targetH * (sw / Math.Max(1.0, sh)));
            targetW = Math.Max(2, (targetW / 2) * 2);

            int fps = spec.Fps == 60 ? 60 : 30;
            double dur = Math.Max(0.2, Math.Min(15.0, spec.Duration));
            int contentFrames = Math.Max(6, (int)Math.Round(dur * fps));

            var plan = new TransitionPlan
            {
                SlideIndexA = (int)slideA.SlideIndex,
                SlideIndexB = (int)slideB.SlideIndex,
                SlideW = sw,
                SlideH = sh,
                VideoW = targetW,
                VideoH = targetH,
                Fps = fps,
                Duration = dur,
                ContentFrames = contentFrames,
                UseMorphEase = IsMorphEffect(spec.OrigEntryEffect) || spec.OrigEntryEffect == 0,
                OutputMp4 = Path.Combine(TransDir, "lg_trans_" + DateTime.Now.ToString("yyyyMMdd_HHmmss_") + Guid.NewGuid().ToString("N").Substring(0, 6) + ".mp4"),
                Spec = spec
            };

            // 1. 收集两端玻璃几何、光学参数与上层清晰文字精灵
            var endsA = CollectSlideGlassEnds(slideA, true, true, targetW, targetH);
            var endsB = CollectSlideGlassEnds(slideB, false, true, targetW, targetH);
            plan.Pairs = MatchGlassEnds(endsA, endsB, SlideDiagPt(pres));

            // 2. 分别导出无玻璃的 A 页终态底图与 B 页初态底图（用于精准判定动静分流 + 首尾帧像素对齐）
            var hideA = CollectNonGlassHideIds(slideA, true);
            var hideB = CollectNonGlassHideIds(slideB, false);
            plan.BgSurfaceA = ExportCleanBackdropSurface(slideA, hideA, sw, sh, targetW, targetH, plan.TempFiles);
            plan.BgSurfaceB = ExportCleanBackdropSurface(slideB, hideB, sw, sh, targetW, targetH, plan.TempFiles);

            bool bgIdentical = !spec.ForceNativeBg
                && (IsMorphEffect(spec.OrigEntryEffect) || spec.OrigEntryEffect == 0)
                && SurfacesVirtuallyIdentical(plan.BgSurfaceA, plan.BgSurfaceB);

            Log("trans bgIdentical=" + bgIdentical + " eff=" + spec.OrigEntryEffect + " pairs=" + plan.Pairs.Count);

            // 3. 混合分流：底图相同且为平滑 → 极速静态底图；否则调用 PPT 隐藏迷你副本原生导出无玻璃切换底图 MP4
            if (!bgIdentical)
            {
                string nativeMp4 = ExportNativeTransitionBackdropMp4(pres, plan.SlideIndexA, plan.SlideIndexB,
                    spec.OrigEntryEffect == 0 ? 3954 : spec.OrigEntryEffect, dur, targetH, fps, hideA, hideB, plan.TempFiles);
                if (!string.IsNullOrEmpty(nativeMp4) && File.Exists(nativeMp4))
                {
                    int nw, nh, totalF, actStart, actEnd;
                    List<long> tsList;
                    Mp4Reader.ProbeActiveRange(nativeMp4, out nw, out nh, out totalF, out actStart, out actEnd, out tsList);
                    if (totalF >= 2)
                    {
                        int actS = Math.Max(0, Math.Min(actStart, 3));
                        int actE = Math.Max(actS + 1, Math.Min(totalF - 1, actS + (int)Math.Round(dur * fps)));
                        plan.HasDynamicBgVideo = true;
                        plan.NativeBgMp4 = nativeMp4;
                        plan.NativeActiveStart = actS;
                        plan.NativeActiveEnd = actE;
                        Log("trans native bg probed: " + nw + "x" + nh + " total=" + totalF + " active=[" + actS + ".." + actE + "]");
                    }
                }
            }

            return plan;
        }

        /// <summary>收集某页需要隐藏的形状：全部玻璃、玻璃目标、动画/过渡产物，以及 A 页已退出或 B 页未进入的底图形状。</summary>
        private static HashSet<int> CollectNonGlassHideIds(dynamic slide, bool isEndOfA)
        {
            var hide = new HashSet<int>();
            if (slide == null) return hide;
            try
            {
                dynamic shapes = slide.Shapes;
                for (int i = 1; i <= (int)shapes.Count; i++)
                {
                    dynamic s = shapes[i];
                    int id = 0; try { id = (int)s.Id; } catch { }
                    if (id <= 0) continue;
                    if (IsGlass(s))
                    {
                        hide.Add(id);
                        var inf = ReadInfo(s);
                        if (inf != null && inf.TargetId > 0) hide.Add(inf.TargetId);
                    }
                    else if (IsAnimArtifact(s))
                    {
                        hide.Add(id);
                    }
                }

                // 扫描本页 MainSequence：A 页取终态（隐藏纯退出后消失的底图元素），B 页取初态（隐藏待进入的底图元素）
                dynamic seq = slide.TimeLine.MainSequence;
                int cnt = (int)seq.Count;
                var firstKind = new Dictionary<int, int>(); // 1=enter, -1=exit, 0=other
                var lastKind = new Dictionary<int, int>();
                for (int i = 1; i <= cnt; i++)
                {
                    dynamic ef = seq[i];
                    dynamic sh = null;
                    try { sh = ef.Shape; } catch { }
                    if (sh == null || IsGlass(sh) || IsAnimArtifact(sh)) continue;
                    int sid = 0; try { sid = (int)sh.Id; } catch { }
                    if (sid <= 0 || hide.Contains(sid)) continue;
                    int efType = 0; try { efType = (int)ef.EffectType; } catch { }
                    if (efType == 83 || efType == 84 || efType == 85) continue; // media
                    bool isExit = false; try { isExit = (int)ef.Exit != 0; } catch { }
                    int kind = isExit ? -1 : (IsPptEntranceOrExit(efType) ? 1 : 0);
                    if (!firstKind.ContainsKey(sid)) firstKind[sid] = kind;
                    if (kind != 0) lastKind[sid] = kind;
                }
                if (isEndOfA)
                {
                    foreach (var kv in lastKind) if (kv.Value == -1) hide.Add(kv.Key);
                }
                else
                {
                    foreach (var kv in firstKind) if (kv.Value == 1) hide.Add(kv.Key);
                }
            }
            catch (Exception ex) { Log("CollectNonGlassHideIds err: " + ex.Message); }
            return hide;
        }

        private static bool IsPptEntranceOrExit(int efType)
        {
            // PPT 进入/退出效果编号通常在 1..54（排除强调 55..82、路径 86..150 与媒体 83..85）
            return efType >= 1 && efType <= 54;
        }

        /// <summary>只精准隐藏指定的 hideIds、所有液态玻璃及动画/过渡产物，绝不误藏任何非满版底图元素（文字、色条、图标等）。</summary>
        private static Dictionary<int, int> HideExactForTransition(dynamic slide, HashSet<int> hideIds)
        {
            var snapshot = new Dictionary<int, int>();
            try
            {
                dynamic shapes = slide.Shapes;
                int count = (int)shapes.Count;
                for (int i = 1; i <= count; i++)
                {
                    dynamic s = shapes[i];
                    int sid = 0; try { sid = (int)s.Id; } catch { }
                    bool hide = (sid > 0 && hideIds != null && hideIds.Contains(sid))
                             || IsGlass(s)
                             || IsAnimArtifact(s);
                    if (!hide) continue;
                    try
                    {
                        int vis = (int)s.Visible;
                        if (vis != 0)
                        {
                            snapshot[sid] = vis;
                            s.Visible = 0;
                        }
                    }
                    catch { }
                }
            }
            catch (Exception ex) { Log("HideExactForTransition err: " + ex.Message); }
            return snapshot;
        }

        private static NativeGlassEngine.BgraSurface ExportCleanBackdropSurface(dynamic slide, HashSet<int> hideIds,
            double sw, double sh, int targetW, int targetH, List<string> tempFiles)
        {
            string tmpPng = Path.Combine(TransDir, "bg_" + Guid.NewGuid().ToString("N") + ".png");
            tempFiles.Add(tmpPng);
            var saved = HideExactForTransition(slide, hideIds);
            try
            {
                slide.Export(tmpPng, "PNG", targetW, targetH);
            }
            finally
            {
                RestoreVisibility(slide, saved);
            }
            var surf = NativeGlassEngine.BgraSurface.FromFile(tmpPng);
            if (surf.Width != targetW || surf.Height != targetH)
                surf = surf.ResizeBilinear(targetW, targetH);
            return surf;
        }

        private static bool SurfacesVirtuallyIdentical(NativeGlassEngine.BgraSurface a, NativeGlassEngine.BgraSurface b)
        {
            if (a == null || b == null || a.Width != b.Width || a.Height != b.Height) return false;
            int step = Math.Max(1, (a.Width * a.Height) / 4096);
            int maxDiff = 0;
            long sumDiff = 0;
            int samples = 0;
            for (int p = 0; p < a.Width * a.Height; p += step)
            {
                int off = p * 4;
                int d = Math.Abs(a.Pixels[off] - b.Pixels[off])
                      + Math.Abs(a.Pixels[off + 1] - b.Pixels[off + 1])
                      + Math.Abs(a.Pixels[off + 2] - b.Pixels[off + 2]);
                if (d > maxDiff) maxDiff = d;
                sumDiff += d;
                samples++;
            }
            double avg = (double)sumDiff / Math.Max(1, samples * 3);
            return maxDiff <= 6 && avg < 0.5;
        }

        /// <summary>
        /// 借用隐藏迷你 2 页副本调用 PowerPoint 原生 CreateVideo，100% 像素级捕获任意原生切换（含按字/按词平滑、3D、推进、擦除等）的无玻璃底图。
        /// </summary>
        private static string ExportNativeTransitionBackdropMp4(dynamic srcPres, int idxA, int idxB,
            int entryEffect, double duration, int vertRes, int fps,
            HashSet<int> hideA, HashSet<int> hideB, List<string> tempFiles)
        {
            string tmpCopy = Path.Combine(TransDir, "mini_" + Guid.NewGuid().ToString("N") + ".pptx");
            string outMp4 = Path.Combine(TransDir, "nativebg_" + Guid.NewGuid().ToString("N") + ".mp4");
            tempFiles.Add(tmpCopy);
            tempFiles.Add(outMp4);

            dynamic mini = null;
            try
            {
                srcPres.SaveCopyAs(tmpCopy);
                // WithWindow = 0 (msoFalse)：后台无窗口打开，绝不闪屏、不抢焦点
                mini = _app.Presentations.Open(tmpCopy, 0, 0, 0);

                // 只保留 idxA 和 idxB 两页（从后往前删确保索引不偏移）
                int total = (int)mini.Slides.Count;
                for (int i = total; i >= 1; i--)
                {
                    if (i != idxA && i != idxB)
                    {
                        try { mini.Slides[i].Delete(); } catch { }
                    }
                }
                if ((int)mini.Slides.Count < 2) return null;

                dynamic mA = mini.Slides[1];
                dynamic mB = mini.Slides[2];

                // 删除两页上的液态玻璃、目标、动画产物及对应端不可见底图形状，并清空页内时间轴
                StripShapesAndAnimationsForBackdrop(mA, hideA);
                StripShapesAndAnimationsForBackdrop(mB, hideB);

                // 配置 2 页纯净切换时序：A 页停留 0s 立刻切入 B 页
                mA.SlideShowTransition.EntryEffect = 0;
                mA.SlideShowTransition.AdvanceOnTime = -1;
                mA.SlideShowTransition.AdvanceTime = 0f;

                mB.SlideShowTransition.EntryEffect = entryEffect;
                mB.SlideShowTransition.Duration = (float)duration;
                mB.SlideShowTransition.AdvanceOnTime = -1;
                mB.SlideShowTransition.AdvanceTime = 0f;

                mini.CreateVideo(outMp4, true, 0, vertRes, fps, 95);

                var swTimer = System.Diagnostics.Stopwatch.StartNew();
                while (true)
                {
                    int st = 0;
                    try { st = (int)mini.CreateVideoStatus; } catch { break; }
                    // 1 = InProgress, 2 = Queued
                    if (st != 1 && st != 2)
                    {
                        Log("trans CreateVideo finished status=" + st + " ms=" + swTimer.ElapsedMilliseconds);
                        break;
                    }
                    if (swTimer.ElapsedMilliseconds > 60000)
                    {
                        Log("trans CreateVideo timeout");
                        break;
                    }
                    try { System.Windows.Forms.Application.DoEvents(); } catch { }
                    Thread.Sleep(60);
                }

                if (File.Exists(outMp4) && new FileInfo(outMp4).Length > 1024)
                    return outMp4;
                return null;
            }
            catch (Exception ex)
            {
                Log("ExportNativeTransitionBackdropMp4 err: " + ex.Message);
                return null;
            }
            finally
            {
                if (mini != null)
                {
                    try { mini.Saved = -1; } catch { }
                    try { mini.Close(); } catch { }
                }
                try { if (File.Exists(tmpCopy)) File.Delete(tmpCopy); } catch { }
            }
        }

        private static void StripShapesAndAnimationsForBackdrop(dynamic slide, HashSet<int> hideIds)
        {
            if (slide == null) return;
            try
            {
                dynamic seq = slide.TimeLine.MainSequence;
                while ((int)seq.Count > 0) seq[1].Delete();
            }
            catch { }
            try
            {
                dynamic shapes = slide.Shapes;
                for (int i = (int)shapes.Count; i >= 1; i--)
                {
                    dynamic s = shapes[i];
                    int id = 0; try { id = (int)s.Id; } catch { }
                    bool del = (id > 0 && hideIds != null && hideIds.Contains(id)) || IsGlass(s) || IsAnimArtifact(s);
                    if (del)
                    {
                        try { s.Delete(); } catch { }
                    }
                }
            }
            catch { }
        }

        /* ---------------- 阶段 2：逐帧动态底图 + 真实 Morph 曲线实时折射渲染 ---------------- */

        /// <summary>
        /// PowerPoint 原生「平滑（Morph）」实测拟合缓动曲线：cubic-bezier(0.22, 0.02, 0.35, 1.0)，
        /// 与原生底图 Morph 物体运动轨迹的均方根误差 < 0.25%。
        /// </summary>
        internal static double MorphEase(double u)
        {
            if (u <= 0.0) return 0.0;
            if (u >= 1.0) return 1.0;
            const double x1 = 0.22, y1 = 0.02, x2 = 0.35, y2 = 1.0;
            double lo = 0.0, hi = 1.0;
            for (int i = 0; i < 20; i++)
            {
                double mid = 0.5 * (lo + hi);
                double inv = 1.0 - mid;
                double bx = 3.0 * inv * inv * mid * x1 + 3.0 * inv * mid * mid * x2 + mid * mid * mid;
                if (bx < u) lo = mid; else hi = mid;
            }
            double t = 0.5 * (lo + hi);
            double invT = 1.0 - t;
            return 3.0 * invT * invT * t * y1 + 3.0 * invT * t * t * y2 + t * t * t;
        }

        private static double SmoothEase(double u)
        {
            if (u <= 0.0) return 0.0;
            if (u >= 1.0) return 1.0;
            return u * u * (3.0 - 2.0 * u);
        }

        private static double Lerp(double a, double b, double t) { return a + (b - a) * t; }

        private static double LerpAngleShortest(double aDeg, double bDeg, double t)
        {
            double diff = ((bDeg - aDeg) % 360.0 + 540.0) % 360.0 - 180.0;
            return aDeg + diff * t;
        }

        private static GlassParams LerpGlassParams(GlassParams a, GlassParams b, double t)
        {
            if (a == null) return b != null ? b.Clone() : new GlassParams();
            if (b == null) return a.Clone();
            var r = a.Clone();
            r.r = Lerp(a.r, b.r, t);
            r.corner = Lerp(a.corner, b.corner, t);
            r.bezel = Lerp(a.bezel, b.bezel, t);
            r.thickness = Lerp(a.thickness, b.thickness, t);
            r.ior = Lerp(a.ior, b.ior, t);
            r.blur = Lerp(a.blur, b.blur, t);
            r.edgeBend = Lerp(a.edgeBend, b.edgeBend, t);
            r.dispersion = Lerp(a.dispersion, b.dispersion, t);
            r.tint = Lerp(a.tint, b.tint, t);
            r.spec = Lerp(a.spec, b.spec, t);
            r.edgeAngle = Lerp(a.edgeAngle, b.edgeAngle, t);
            r.refract = Lerp(a.refract, b.refract, t);
            r.mag = Lerp(a.mag, b.mag, t);
            r.dispDepth = Lerp(a.dispDepth, b.dispDepth, t);
            r.glowWidth = Lerp(a.glowWidth, b.glowWidth, t);
            r.grainAngle = Lerp(a.grainAngle, b.grainAngle, t);
            r.grainScale = Lerp(a.grainScale, b.grainScale, t);
            r.shadow = Lerp(a.shadow, b.shadow, t);
            r.shadowY = Lerp(a.shadowY, b.shadowY, t);
            r.inner = Lerp(a.inner, b.inner, t);
            r.grain = Lerp(a.grain, b.grain, t);
            r.opacity = Lerp(a.opacity, b.opacity, t);
            r.lightDeg = LerpAngleShortest(a.lightDeg, b.lightDeg, t);
            r.tintColor = new double[]
            {
                Lerp(a.tintColor[0], b.tintColor[0], t),
                Lerp(a.tintColor[1], b.tintColor[1], t),
                Lerp(a.tintColor[2], b.tintColor[2], t)
            };
            return r;
        }

        private static void RenderTransitionPlan(TransitionPlan plan, CancellationToken ct, Action<int, int> onProgress)
        {
            int w = plan.VideoW, h = plan.VideoH;
            double kx = w / Math.Max(1.0, plan.SlideW);
            double ky = h / Math.Max(1.0, plan.SlideH);
            double effPxPerPt = (kx + ky) * 0.5;
            double baseK = effPxPerPt * 0.5; // 与 Connect / Anim 统一：BuildCardDict 的 k 以 2px/pt（1920px 基准）标定
            int totalFrames = plan.ContentFrames;
            int totalWithPad = totalFrames + plan.TailPadFrames;
            int bitrate = Math.Max(8000000, Math.Min(28000000, w * h * plan.Fps / 4));

            // 若有原生底图视频，逐帧按需读取（或顺序映射到 activeStart..activeEnd）
            Mp4Reader bgReader = null;
            int readerCurIdx = -1;
            byte[] readerBuf = null;
            NativeGlassEngine.BgraSurface readerSurf = null;
            NativeGlassEngine.BgraSurface crossFadeSurf = null;

            try
            {
                if (plan.HasDynamicBgVideo && !string.IsNullOrEmpty(plan.NativeBgMp4))
                {
                    bgReader = new Mp4Reader(plan.NativeBgMp4);
                    readerBuf = new byte[bgReader.Width * bgReader.Height * 4];
                }
                else if (plan.BgSurfaceA != null && plan.BgSurfaceB != null && !SurfacesVirtuallyIdentical(plan.BgSurfaceA, plan.BgSurfaceB))
                {
                    crossFadeSurf = new NativeGlassEngine.BgraSurface(w, h, new byte[w * h * 4]);
                }

                var session = new NativeGlassEngine.Session(plan.BgSurfaceA ?? plan.BgSurfaceB);
                using (var writer = new Mp4Writer(plan.OutputMp4, w, h, plan.Fps, bitrate))
                {
                    byte[] lastFrameBytes = null;
                    for (int f = 0; f < totalFrames; f++)
                    {
                        if (ct.IsCancellationRequested) throw new OperationCanceledException(ct);
                        double u = totalFrames <= 1 ? 1.0 : (double)f / (totalFrames - 1);
                        double ease = plan.UseMorphEase ? MorphEase(u) : SmoothEase(u);

                        // 选出当前帧底图
                        if (f == 0 && plan.BgSurfaceA != null)
                        {
                            // 首帧强制对齐 A 页原生 PNG 终态，消除 H.264 首帧色偏
                            session.SetBackground(plan.BgSurfaceA);
                        }
                        else if (f == totalFrames - 1 && plan.BgSurfaceB != null)
                        {
                            // 尾帧强制对齐 B 页原生 PNG 初态，确保视频退场瞬间 0 跳变
                            session.SetBackground(plan.BgSurfaceB);
                        }
                        else if (bgReader != null)
                        {
                            int wantIdx = plan.NativeActiveStart
                                + (int)Math.Round(u * Math.Max(0, plan.NativeActiveEnd - plan.NativeActiveStart));
                            while (readerCurIdx < wantIdx)
                            {
                                int needBuf = Math.Max(4, bgReader.Width * bgReader.Height * 4);
                                if (readerBuf == null || readerBuf.Length < needBuf)
                                    readerBuf = new byte[needBuf];
                                long ts;
                                if (!bgReader.ReadNextFrame(readerBuf, out ts)) break;
                                readerCurIdx++;
                                if (readerCurIdx >= wantIdx)
                                {
                                    var rawSurf = new NativeGlassEngine.BgraSurface(bgReader.Width, bgReader.Height, readerBuf);
                                    readerSurf = (rawSurf.Width == w && rawSurf.Height == h)
                                        ? rawSurf
                                        : rawSurf.ResizeBilinear(w, h);
                                }
                            }
                            if (readerSurf != null) session.SetBackground(readerSurf);
                        }
                        else if (crossFadeSurf != null)
                        {
                            BlendSurfaces(plan.BgSurfaceA, plan.BgSurfaceB, ease, crossFadeSurf);
                            session.SetBackground(crossFadeSurf);
                        }
                        // 否则静态快路径：保留同一个 session.Bg，零重复模糊计算！

                        var layers = BuildTransitionFrameLayers(plan.Pairs, ease, u, kx, ky, effPxPerPt, baseK);
                        byte[] frameBgra = session.RenderCompositeOpaqueFrame(layers);

                        var gch = GCHandle.Alloc(frameBgra, GCHandleType.Pinned);
                        try { writer.WriteFrame(gch.AddrOfPinnedObject(), w * 4); }
                        finally { gch.Free(); }

                        if (f == totalFrames - 1)
                        {
                            lastFrameBytes = new byte[frameBgra.Length];
                            Buffer.BlockCopy(frameBgra, 0, lastFrameBytes, 0, frameBgra.Length);
                        }
                        if (onProgress != null) onProgress(f + 1, totalWithPad);
                    }

                    // 末尾补 2 帧静止终态防抖帧（吸收播放端首尾微抖）
                    if (lastFrameBytes != null && plan.TailPadFrames > 0)
                    {
                        var gch = GCHandle.Alloc(lastFrameBytes, GCHandleType.Pinned);
                        try
                        {
                            IntPtr ptr = gch.AddrOfPinnedObject();
                            for (int p = 0; p < plan.TailPadFrames; p++)
                            {
                                writer.WriteFrame(ptr, w * 4);
                                if (onProgress != null) onProgress(totalFrames + p + 1, totalWithPad);
                            }
                        }
                        finally { gch.Free(); }
                    }
                    writer.Finish();
                }
            }
            finally
            {
                if (bgReader != null) { try { bgReader.Dispose(); } catch { } }
            }
        }

        private static unsafe void BlendSurfaces(NativeGlassEngine.BgraSurface a, NativeGlassEngine.BgraSurface b,
            double t, NativeGlassEngine.BgraSurface dst)
        {
            int len = dst.Pixels.Length;
            int it = (int)Math.Round(Math.Max(0.0, Math.Min(1.0, t)) * 256.0);
            int inv = 256 - it;
            fixed (byte* pa = a.Pixels)
            fixed (byte* pb = b.Pixels)
            fixed (byte* pd = dst.Pixels)
            {
                for (int i = 0; i < len; i += 4)
                {
                    pd[i] = (byte)((pa[i] * inv + pb[i] * it + 128) >> 8);
                    pd[i + 1] = (byte)((pa[i + 1] * inv + pb[i + 1] * it + 128) >> 8);
                    pd[i + 2] = (byte)((pa[i + 2] * inv + pb[i + 2] * it + 128) >> 8);
                    pd[i + 3] = 255;
                }
            }
        }

        private static List<NativeGlassEngine.CompositeLayer> BuildTransitionFrameLayers(
            List<TransGlassPair> pairs, double ease, double linearU, double kx, double ky, double effPxPerPt, double baseK)
        {
            var layers = new List<NativeGlassEngine.CompositeLayer>(pairs.Count * 2);

            for (int i = 0; i < pairs.Count; i++)
            {
                var pair = pairs[i];
                if (pair.A != null && pair.B != null)
                {
                    var a = pair.A;
                    var b = pair.B;
                    double cx = Lerp(a.Cx, b.Cx, ease) * kx;
                    double cy = Lerp(a.Cy, b.Cy, ease) * ky;
                    double cw = Math.Max(2.0, Lerp(a.W, b.W, ease) * kx);
                    double ch = Math.Max(2.0, Lerp(a.H, b.H, ease) * ky);
                    double rot = LerpAngleShortest(a.RotDeg, b.RotDeg, ease);
                    double op = Lerp(a.Opacity, b.Opacity, ease);
                    var p = LerpGlassParams(a.Params, b.Params, ease);
                    double bgDarken = Lerp(a.BgDarken, b.BgDarken, ease);
                    double bgLighten = Lerp(a.BgLighten, b.BgLighten, ease);
                    double desat = Lerp(a.Desaturate, b.Desaturate, ease);

                    bool triMismatch = (a.ShapeCode == 2) != (b.ShapeCode == 2);
                    if (!triMismatch)
                    {
                        var card = BuildMorphedCardDict(a, b, p, ease, effPxPerPt, baseK, cx, cy, cw, ch, rot, op, bgDarken, bgLighten, desat);
                        layers.Add(new NativeGlassEngine.CompositeLayer { IsSprite = false, Card = card });
                    }
                    else
                    {
                        // 异形（三角形 ↔ 矩形/圆）使用同位置同尺寸交叉平滑过渡
                        double opA = op * (1.0 - ease);
                        double opB = op * ease;
                        if (opA > 0.005)
                        {
                            var ca = BuildSingleEndCard(a, p, effPxPerPt, baseK, cx, cy, cw, ch, rot, opA, bgDarken, bgLighten, desat);
                            layers.Add(new NativeGlassEngine.CompositeLayer { IsSprite = false, Card = ca });
                        }
                        if (opB > 0.005)
                        {
                            var cb = BuildSingleEndCard(b, p, effPxPerPt, baseK, cx, cy, cw, ch, rot, opB, bgDarken, bgLighten, desat);
                            layers.Add(new NativeGlassEngine.CompositeLayer { IsSprite = false, Card = cb });
                        }
                    }

                    // 玻璃上层清晰文字：紧贴在玻璃之后叠加，绝不被玻璃折射扭曲
                    AppendMorphedTextOverlays(layers, a, b, ease, cx, cy, cw / kx, ch / ky, rot, op);
                }
                else if (pair.A != null)
                {
                    var a = pair.A;
                    double op = a.Opacity * (1.0 - ease);
                    if (op <= 0.005) continue;
                    double cx = a.Cx * kx, cy = a.Cy * ky, cw = a.W * kx, ch = a.H * ky;
                    var ca = BuildSingleEndCard(a, a.Params, effPxPerPt, baseK, cx, cy, cw, ch, a.RotDeg, op, a.BgDarken, a.BgLighten, a.Desaturate);
                    layers.Add(new NativeGlassEngine.CompositeLayer { IsSprite = false, Card = ca });
                    if (a.TextSprite != null)
                    {
                        layers.Add(new NativeGlassEngine.CompositeLayer
                        {
                            IsSprite = true,
                            Sprite = new NativeGlassEngine.BgSpriteDraw
                            {
                                Sprite = a.TextSprite, AnchorX = a.TextAnchorX, AnchorY = a.TextAnchorY,
                                Cx = cx, Cy = cy, ScaleX = 1.0, ScaleY = 1.0, DeltaRotDeg = a.RotDeg, Opacity = op
                            }
                        });
                    }
                }
                else if (pair.B != null)
                {
                    var b = pair.B;
                    double op = b.Opacity * ease;
                    if (op <= 0.005) continue;
                    double cx = b.Cx * kx, cy = b.Cy * ky, cw = b.W * kx, ch = b.H * ky;
                    var cb = BuildSingleEndCard(b, b.Params, effPxPerPt, baseK, cx, cy, cw, ch, b.RotDeg, op, b.BgDarken, b.BgLighten, b.Desaturate);
                    layers.Add(new NativeGlassEngine.CompositeLayer { IsSprite = false, Card = cb });
                    if (b.TextSprite != null)
                    {
                        layers.Add(new NativeGlassEngine.CompositeLayer
                        {
                            IsSprite = true,
                            Sprite = new NativeGlassEngine.BgSpriteDraw
                            {
                                Sprite = b.TextSprite, AnchorX = b.TextAnchorX, AnchorY = b.TextAnchorY,
                                Cx = cx, Cy = cy, ScaleX = 1.0, ScaleY = 1.0, DeltaRotDeg = b.RotDeg, Opacity = op
                            }
                        });
                    }
                }
            }

            return layers;
        }

        /// <summary>支持圆 ↔ 圆角矩形 ↔ 矩形 ↔ 胶囊 100% 连续 SDF 形变（零跳变）。</summary>
        private static Dictionary<string, object> BuildMorphedCardDict(
            TransGlassEnd a, TransGlassEnd b, GlassParams p, double ease, double effPxPerPt, double baseK,
            double cx, double cy, double cw, double ch, double rot, double op,
            double bgDarken, double bgLighten, double desat)
        {
            if (a.ShapeCode == b.ShapeCode)
            {
                double rrPx;
                if (a.RadiusPt < 0 && b.RadiusPt < 0)
                {
                    rrPx = -1.0;
                }
                else
                {
                    double rA = a.RadiusPt < 0 ? (a.Params != null ? a.Params.r : p.r) * baseK : a.RadiusPt * effPxPerPt;
                    double rB = b.RadiusPt < 0 ? (b.Params != null ? b.Params.r : p.r) * baseK : b.RadiusPt * effPxPerPt;
                    rrPx = Lerp(rA, rB, ease);
                }
                var card = BuildCardDict(p, baseK, cx, cy, cw, ch, rrPx, a.ShapeCode);
                ApplyCardExtras(card, rot, op, bgDarken, bgLighten, desat);
                return card;
            }

            // 跨圆角/圆/矩形/胶囊连续形变：统一映射到 engineShape=0（超椭圆圆角矩形），插值有效圆角与曲率指数
            double limA = Math.Min(a.W, a.H) * 0.5 * effPxPerPt;
            double limB = Math.Min(b.W, b.H) * 0.5 * effPxPerPt;
            double radA = EffectiveRadiusPx(a, effPxPerPt, baseK, limA);
            double radB = EffectiveRadiusPx(b, effPxPerPt, baseK, limB);
            double cA = EffectiveCornerExp(a);
            double cB = EffectiveCornerExp(b);

            double limNow = Math.Min(cw, ch) * 0.5;
            double rrNow = Math.Max(0.0, Math.Min(limNow, Lerp(radA, radB, ease)));
            double cornerNow = Math.Max(2.0, Lerp(cA, cB, ease));

            var d = BuildCardDict(p, baseK, cx, cy, cw, ch, rrNow, 0);
            d["shape"] = 0;
            d["r"] = rrNow;
            d["corner"] = cornerNow;
            ApplyCardExtras(d, rot, op, bgDarken, bgLighten, desat);
            return d;
        }

        private static double EffectiveRadiusPx(TransGlassEnd e, double effPxPerPt, double baseK, double limPx)
        {
            if (e.ShapeCode == 1 || e.ShapeCode == 3) return limPx;
            double r = e.RadiusPt < 0 ? (e.Params != null ? e.Params.r : 0) * baseK : e.RadiusPt * effPxPerPt;
            if (e.ShapeCode == 4 && r > 0.5) r = Math.Min(limPx * 0.94, r * 1.28);
            return Math.Max(0.0, Math.Min(limPx, r));
        }

        private static double EffectiveCornerExp(TransGlassEnd e)
        {
            if (e.ShapeCode == 1 || e.ShapeCode == 3) return 2.0;
            if (e.ShapeCode == 4) return (e.Params != null && e.Params.corner > 2.1) ? e.Params.corner : 4.0;
            return 2.0;
        }

        private static Dictionary<string, object> BuildSingleEndCard(
            TransGlassEnd e, GlassParams p, double effPxPerPt, double baseK,
            double cx, double cy, double cw, double ch, double rot, double op,
            double bgDarken, double bgLighten, double desat)
        {
            double rrPx = e.RadiusPt < 0 ? -1.0 : e.RadiusPt * effPxPerPt;
            var card = BuildCardDict(p, baseK, cx, cy, cw, ch, rrPx, e.ShapeCode);
            ApplyCardExtras(card, rot, op, bgDarken, bgLighten, desat);
            return card;
        }

        private static void ApplyCardExtras(Dictionary<string, object> card, double rot, double op,
            double bgDarken, double bgLighten, double desat)
        {
            card["rot"] = rot * Math.PI / 180.0;
            card["opacity"] = Math.Max(0.0, Math.Min(1.0, op * GlassParams.ToD(card["opacity"], 1.0)));
            if (bgDarken > 0.001) card["bgDarken"] = bgDarken;
            if (bgLighten > 0.001) card["bgLighten"] = bgLighten;
            if (desat > 0.001) card["desaturate"] = desat;
        }

        private static void AppendMorphedTextOverlays(List<NativeGlassEngine.CompositeLayer> layers,
            TransGlassEnd a, TransGlassEnd b, double ease,
            double cxPx, double cyPx, double curWPt, double curHPt, double rotDeg, double baseOp)
        {
            if (a.TextSprite == null && b.TextSprite == null) return;
            // 若两端文字完全一致，优先只用缩放插值单层或等比例平滑交叉，避免双影发虚
            double sxA = Math.Max(0.05, curWPt / Math.Max(1.0, a.W));
            double syA = Math.Max(0.05, curHPt / Math.Max(1.0, a.H));
            double sxB = Math.Max(0.05, curWPt / Math.Max(1.0, b.W));
            double syB = Math.Max(0.05, curHPt / Math.Max(1.0, b.H));

            if (a.TextSprite != null && b.TextSprite != null)
            {
                double opA = baseOp * (1.0 - ease);
                double opB = baseOp * ease;
                if (opA > 0.01)
                {
                    layers.Add(new NativeGlassEngine.CompositeLayer
                    {
                        IsSprite = true,
                        Sprite = new NativeGlassEngine.BgSpriteDraw
                        {
                            Sprite = a.TextSprite, AnchorX = a.TextAnchorX, AnchorY = a.TextAnchorY,
                            Cx = cxPx, Cy = cyPx, ScaleX = sxA, ScaleY = syA, DeltaRotDeg = rotDeg, Opacity = opA
                        }
                    });
                }
                if (opB > 0.01)
                {
                    layers.Add(new NativeGlassEngine.CompositeLayer
                    {
                        IsSprite = true,
                        Sprite = new NativeGlassEngine.BgSpriteDraw
                        {
                            Sprite = b.TextSprite, AnchorX = b.TextAnchorX, AnchorY = b.TextAnchorY,
                            Cx = cxPx, Cy = cyPx, ScaleX = sxB, ScaleY = syB, DeltaRotDeg = rotDeg, Opacity = opB
                        }
                    });
                }
            }
            else if (a.TextSprite != null)
            {
                double opA = baseOp * (1.0 - ease);
                if (opA > 0.01)
                {
                    layers.Add(new NativeGlassEngine.CompositeLayer
                    {
                        IsSprite = true,
                        Sprite = new NativeGlassEngine.BgSpriteDraw
                        {
                            Sprite = a.TextSprite, AnchorX = a.TextAnchorX, AnchorY = a.TextAnchorY,
                            Cx = cxPx, Cy = cyPx, ScaleX = sxA, ScaleY = syA, DeltaRotDeg = rotDeg, Opacity = opA
                        }
                    });
                }
            }
            else if (b.TextSprite != null)
            {
                double opB = baseOp * ease;
                if (opB > 0.01)
                {
                    layers.Add(new NativeGlassEngine.CompositeLayer
                    {
                        IsSprite = true,
                        Sprite = new NativeGlassEngine.BgSpriteDraw
                        {
                            Sprite = b.TextSprite, AnchorX = b.TextAnchorX, AnchorY = b.TextAnchorY,
                            Cx = cxPx, Cy = cyPx, ScaleX = sxB, ScaleY = syB, DeltaRotDeg = rotDeg, Opacity = opB
                        }
                    });
                }
            }
        }

        /* ---------------- 阶段 3：双模式交付（B 页开场临时视频 / 自动过渡页）与还原 ---------------- */

        private static void ApplyTransitionPlan(dynamic pres, dynamic slideB, TransitionPlan plan)
        {
            string specJson = Json.Write(plan.Spec.ToDict());
            string transId = Guid.NewGuid().ToString("N");

            // 1. 先恢复旧的延迟顺延并清理可能切换模式留下的旧产物（保留原切换备份！）
            bool removeOldBridge = plan.Spec.DeliveryMode != "bridge";
            CleanupTransitionArtifactsOnly(pres, slideB, keepBackupTags: true, removeBridge: removeOldBridge);

            // 2. 首次备份原切换设置到 Slide B Tags（绝不覆盖已备份的原切换）
            try
            {
                if (string.IsNullOrEmpty(Convert.ToString(slideB.Tags["LG_TransOrigEffect"])))
                {
                    int origEff = (int)slideB.SlideShowTransition.EntryEffect;
                    double origDur = Convert.ToDouble(slideB.SlideShowTransition.Duration, CultureInfo.InvariantCulture);
                    slideB.Tags.Add("LG_TransOrigEffect", origEff.ToString());
                    slideB.Tags.Add("LG_TransOrigDur", origDur.ToString("G9", CultureInfo.InvariantCulture));
                }
            }
            catch { }

            slideB.Tags.Add("LG_TransMode", plan.Spec.DeliveryMode);
            slideB.Tags.Add("LG_TransSpec", specJson);
            slideB.Tags.Add("LG_TransId", transId);

            // 把 B 页自身原生切换暂时设为“无”，由高清过渡视频无缝接管
            try { slideB.SlideShowTransition.EntryEffect = 0; } catch { }

            if (plan.Spec.DeliveryMode == "bridge")
            {
                ApplyBridgeSlideMode(pres, slideB, plan, transId, specJson);
            }
            else
            {
                ApplyInPlaceOpeningMode(slideB, plan, transId, specJson);
            }
        }

        /// <summary>模式 A（默认）：在 B 页最顶层放置全屏开场临时视频，进页自动播完立刻退场，不增加幻灯片页数。</summary>
        private static void ApplyInPlaceOpeningMode(dynamic slideB, TransitionPlan plan, string transId, string specJson)
        {
            dynamic vid = slideB.Shapes.AddMediaObject2(plan.OutputMp4, false, true,
                0f, 0f, (float)plan.SlideW, (float)plan.SlideH);
            try { vid.Name = "LiquidGlassTransition"; } catch { }
            try { vid.ZOrder(0); } catch { } // msoBringToFront = 0
            try
            {
                vid.Tags.Add("LG_Kind", "trans");
                vid.Tags.Add("LG_TransId", transId);
                vid.Tags.Add("LG_TransMode", "inplace");
                vid.Tags.Add("LG_TransSpec", specJson);
            }
            catch { }

            // 纯现代 MainSequence 时间轴编排（严格不碰 AnimationSettings / PlaySettings！）
            dynamic seq = slideB.TimeLine.MainSequence;

            // 先顺延 B 页原本在第 1 批（进页自动播、位于首个 OnClick 之前）的动作
            double shiftSec = plan.Duration;
            int origCount = (int)seq.Count;
            var shiftedIds = new List<string>();
            for (int i = 1; i <= origCount; i++)
            {
                dynamic ef = seq[i];
                int trig = 1; try { trig = (int)ef.Timing.TriggerType; } catch { }
                // 只顺延开头「与上一动画同时」的动作：
                // 「上一动画之后」会自动排在视频播放之后，再加延迟就会被推迟两次；遇到单击则交给用户控制
                if (trig != 2) break;
                try
                {
                    dynamic sh = ef.Shape;
                    if (sh != null && IsTransVideo(sh)) continue;
                }
                catch { }
                try
                {
                    float curDelay = Convert.ToSingle(ef.Timing.TriggerDelayTime, CultureInfo.InvariantCulture);
                    ef.Timing.TriggerDelayTime = curDelay + (float)shiftSec;
                    shiftedIds.Add(i.ToString());
                }
                catch { }
            }
            try
            {
                if (shiftedIds.Count > 0)
                {
                    slideB.Tags.Add("LG_TransDelayShift", shiftSec.ToString("G9", CultureInfo.InvariantCulture));
                    slideB.Tags.Add("LG_TransShiftedCount", shiftedIds.Count.ToString());
                }
                else
                {
                    slideB.Tags.Delete("LG_TransDelayShift");
                    slideB.Tags.Delete("LG_TransShiftedCount");
                }
            }
            catch { }

            // 1. 进页立刻显示（Appear, WithPrevious, delay=0）→ 移到第 1 位
            dynamic efAppear = seq.AddEffect(vid, 1, 0, 2);
            try { efAppear.Exit = 0; efAppear.Timing.TriggerType = 2; efAppear.Timing.TriggerDelayTime = 0f; efAppear.MoveTo(1); } catch { }

            // 2. 进页立刻播放（MediaPlay=83, WithPrevious, delay=0）→ 移到第 2 位
            int vidId = (int)vid.Id;
            dynamic efPlay = FindMediaPlayEffectByShapeId(seq, vidId);
            if (efPlay == null) efPlay = seq.AddEffect(vid, 83, 0, 2);
            try { efPlay.Timing.TriggerType = 2; efPlay.Timing.TriggerDelayTime = 0f; efPlay.MoveTo(2); } catch { }

            // 3. 播完瞬间立刻退场（Exit Appear, WithPrevious, delay = dur + 0.03s）→ 移到第 3 位
            dynamic efExit = seq.AddEffect(vid, 1, 0, 2);
            try
            {
                efExit.Exit = -1;
                efExit.Timing.TriggerType = 2;
                efExit.Timing.TriggerDelayTime = (float)(plan.Duration + 0.03);
                efExit.MoveTo(3);
            }
            catch { }

            try { vid.Select(); } catch { }
        }

        /// <summary>模式 B（可选）：在 A、B 之间插入自动换片过渡页，A/B 原页零遮挡、零干扰。</summary>
        private static void ApplyBridgeSlideMode(dynamic pres, dynamic slideB, TransitionPlan plan, string transId, string specJson)
        {
            int idxB = (int)slideB.SlideIndex;
            dynamic bridge = null;
            if (idxB > 1)
            {
                dynamic prev = pres.Slides[idxB - 1];
                if (IsBridgeSlide(prev)) bridge = prev;
            }
            if (bridge == null)
            {
                bridge = pres.Slides.Add(idxB, 12); // ppLayoutBlank = 12，插在 slideB 之前
            }
            else
            {
                // 清空旧过渡页内容
                try
                {
                    dynamic shapes = bridge.Shapes;
                    for (int i = (int)shapes.Count; i >= 1; i--) shapes[i].Delete();
                }
                catch { }
            }

            try
            {
                bridge.FollowMasterBackground = 0;
                bridge.Background.Fill.Solid();
                bridge.Background.Fill.ForeColor.RGB = 0;
            }
            catch { }
            try { bridge.HeadersFooters.SlideNumber.Visible = 0; } catch { }
            try { bridge.HeadersFooters.Footer.Visible = 0; } catch { }
            try { bridge.HeadersFooters.DateAndTime.Visible = 0; } catch { }

            // 过渡页自身无切入特效，视频播完自动无缝切进 B 页
            try
            {
                bridge.SlideShowTransition.EntryEffect = 0;
                bridge.SlideShowTransition.AdvanceOnClick = -1;
                bridge.SlideShowTransition.AdvanceOnTime = -1;
                bridge.SlideShowTransition.AdvanceTime = (float)plan.Duration;
            }
            catch { }

            try
            {
                bridge.Tags.Add("LG_TransBridge", "1");
                bridge.Tags.Add("LG_TransId", transId);
                bridge.Tags.Add("LG_TransTargetSlideId", ((int)slideB.SlideID).ToString());
                bridge.Tags.Add("LG_TransSpec", specJson);
            }
            catch { }

            dynamic vid = bridge.Shapes.AddMediaObject2(plan.OutputMp4, false, true,
                0f, 0f, (float)plan.SlideW, (float)plan.SlideH);
            try { vid.Name = "LiquidGlassTransition"; } catch { }
            try
            {
                vid.Tags.Add("LG_Kind", "trans");
                vid.Tags.Add("LG_TransId", transId);
                vid.Tags.Add("LG_TransMode", "bridge");
                vid.Tags.Add("LG_TransSpec", specJson);
            }
            catch { }

            // 过渡页上视频一直显示（首帧就是上一页的样子），进页立刻播放，不加「出现」动作免得闪一下黑底
            dynamic seq = bridge.TimeLine.MainSequence;
            int vidId = (int)vid.Id;
            dynamic efPlay = FindMediaPlayEffectByShapeId(seq, vidId);
            if (efPlay == null) efPlay = seq.AddEffect(vid, 83, 0, 2);
            try { efPlay.Timing.TriggerType = 2; efPlay.Timing.TriggerDelayTime = 0f; efPlay.MoveTo(1); } catch { }

            // 停留在 B 页以便用户继续编辑
            try { slideB.Select(); } catch { }
        }

        /* ---------------- 还原、暂隐/恢复 与 WatchTick 自动监控 ---------------- */

        /// <summary>只清理过渡产物并撤销 B 页开场延迟顺延；若 removeBridge=true 则一并删掉紧邻 B 页之前的过渡页。</summary>
        private static void CleanupTransitionArtifactsOnly(dynamic pres, dynamic slideB, bool keepBackupTags, bool removeBridge)
        {
            if (slideB == null) return;

            // 1. 删除 B 页上的所有过渡视频（同时清掉关联的 MainSequence 动作）
            try
            {
                dynamic shapes = slideB.Shapes;
                for (int i = (int)shapes.Count; i >= 1; i--)
                {
                    dynamic s = shapes[i];
                    if (IsTransVideo(s))
                    {
                        try { s.Delete(); } catch { }
                    }
                }
            }
            catch { }

            // 2. 撤销此前对 B 页进页自动动画做的延迟顺延
            try
            {
                string shiftStr = Convert.ToString(slideB.Tags["LG_TransDelayShift"]);
                string cntStr = Convert.ToString(slideB.Tags["LG_TransShiftedCount"]);
                double shift;
                int shiftedCnt;
                if (!string.IsNullOrEmpty(shiftStr) && double.TryParse(shiftStr, NumberStyles.Float, CultureInfo.InvariantCulture, out shift) && shift > 0.001
                    && !string.IsNullOrEmpty(cntStr) && int.TryParse(cntStr, out shiftedCnt) && shiftedCnt > 0)
                {
                    dynamic seq = slideB.TimeLine.MainSequence;
                    int restored = 0;
                    for (int i = 1; i <= (int)seq.Count && restored < shiftedCnt; i++)
                    {
                        dynamic ef = seq[i];
                        int trig = 1; try { trig = (int)ef.Timing.TriggerType; } catch { }
                        if (trig != 2) break;
                        try
                        {
                            float cur = Convert.ToSingle(ef.Timing.TriggerDelayTime, CultureInfo.InvariantCulture);
                            ef.Timing.TriggerDelayTime = Math.Max(0f, cur - (float)shift);
                            restored++;
                        }
                        catch { }
                    }
                }
                slideB.Tags.Delete("LG_TransDelayShift");
                slideB.Tags.Delete("LG_TransShiftedCount");
            }
            catch { }

            // 3. 若需要移除桥接页（彻底还原，或从桥接页切回 B 页开场模式），清掉紧邻 B 页之前的过渡页
            if (removeBridge)
            {
                try
                {
                    int idxB = (int)slideB.SlideIndex;
                    if (pres != null && idxB > 1)
                    {
                        dynamic prev = pres.Slides[idxB - 1];
                        if (IsBridgeSlide(prev))
                            prev.Delete();
                    }
                }
                catch { }
            }
        }

        internal static void RestoreTransitionOnSlide(dynamic pres, dynamic slideB, bool deleteBridge)
        {
            if (slideB == null) return;
            CleanupTransitionArtifactsOnly(pres, slideB, keepBackupTags: false, removeBridge: deleteBridge);

            try
            {
                string savedEff = Convert.ToString(slideB.Tags["LG_TransOrigEffect"]);
                string savedDur = Convert.ToString(slideB.Tags["LG_TransOrigDur"]);
                int eff;
                if (!string.IsNullOrEmpty(savedEff) && int.TryParse(savedEff, out eff))
                {
                    slideB.SlideShowTransition.EntryEffect = eff;
                    double dur;
                    if (!string.IsNullOrEmpty(savedDur) && double.TryParse(savedDur, NumberStyles.Float, CultureInfo.InvariantCulture, out dur) && dur > 0.05)
                        slideB.SlideShowTransition.Duration = (float)dur;
                }
            }
            catch (Exception ex) { Log("RestoreTransitionOnSlide err: " + ex.Message); }

            try { slideB.Tags.Delete("LG_TransOrigEffect"); } catch { }
            try { slideB.Tags.Delete("LG_TransOrigDur"); } catch { }
            try { slideB.Tags.Delete("LG_TransMode"); } catch { }
            try { slideB.Tags.Delete("LG_TransId"); } catch { }
        }

        /// <summary>切换 B 页开场过渡视频的可见性，便于用户临时编辑 B 页内容后一键恢复。</summary>
        internal static bool ToggleTransitionVisibility(dynamic slideB, out bool nowVisible)
        {
            nowVisible = true;
            dynamic vid = FindTransVideoOnSlide(slideB);
            if (vid == null) return false;
            try
            {
                bool cur = (int)vid.Visible != 0;
                vid.Visible = cur ? 0 : -1;
                nowVisible = !cur;
                return true;
            }
            catch { return false; }
        }

        /// <summary>
        /// WatchTick 自动监控：如果用户手动 Delete 删掉了 B 页上的过渡视频，或手动删掉了过渡页，
        /// 自动把 B 页的原切换效果、原时长与动画延迟无损还原！
        /// </summary>
        private static void CheckDeletedTransitionArtifacts(dynamic slide)
        {
            if (slide == null) return;
            try
            {
                string savedEff = Convert.ToString(slide.Tags["LG_TransOrigEffect"]);
                if (string.IsNullOrEmpty(savedEff)) return;
                string mode = Convert.ToString(slide.Tags["LG_TransMode"]);
                if (mode == "bridge")
                {
                    dynamic pres = slide.Parent;
                    int idx = (int)slide.SlideIndex;
                    bool hasBridge = idx > 1 && IsBridgeSlide(pres.Slides[idx - 1]);
                    if (!hasBridge)
                    {
                        Log("trans bridge deleted by user -> restoring slide " + idx);
                        RestoreTransitionOnSlide(pres, slide, false);
                    }
                }
                else
                {
                    if (FindTransVideoOnSlide(slide) == null)
                    {
                        Log("trans inplace video deleted by user -> restoring slide " + (int)slide.SlideIndex);
                        RestoreTransitionOnSlide(slide.Parent, slide, false);
                    }
                }
            }
            catch { }
        }

        private static bool RunTransitionWithProgress(TransitionPlan plan, Action<CancellationToken, Action<int, int>> work)
        {
            using (var cts = new CancellationTokenSource())
            using (var dlg = new AnimProgress(plan.ContentFrames + plan.TailPadFrames, plan.VideoW, plan.VideoH, () => { try { cts.Cancel(); } catch { } }))
            {
                Exception workerErr = null;
                bool done = false;
                dlg.Text = "正在生成页面切换视频";
                dlg.Shown += delegate
                {
                    ThreadPool.QueueUserWorkItem(delegate
                    {
                        try
                        {
                            work(cts.Token, (cur, total) =>
                            {
                                try
                                {
                                    if (!dlg.IsDisposed && dlg.IsHandleCreated)
                                        dlg.BeginInvoke((Action)(() => dlg.UpdateProgress(cur, total)));
                                }
                                catch { }
                            });
                            done = !cts.IsCancellationRequested;
                        }
                        catch (OperationCanceledException) { done = false; }
                        catch (Exception ex) { workerErr = ex; done = false; }
                        finally
                        {
                            try
                            {
                                if (!dlg.IsDisposed && dlg.IsHandleCreated)
                                    dlg.BeginInvoke((Action)(() => dlg.Close()));
                            }
                            catch { }
                        }
                    });
                };

                IntPtr owner = PaneForm.PptHwnd();
                if (owner != IntPtr.Zero) dlg.ShowDialog(new OwnerHandleSimple(owner));
                else dlg.ShowDialog();

                if (workerErr != null) throw workerErr;
                return done;
            }
        }

        private sealed class OwnerHandleSimple : System.Windows.Forms.IWin32Window
        {
            private readonly IntPtr _h;
            public OwnerHandleSimple(IntPtr h) { _h = h; }
            public IntPtr Handle { get { return _h; } }
        }

        /* ---------------- 自动化 COM 测试入口 ---------------- */

        /// <summary>测试用：把视频里指定的几帧存成 PNG（负数表示从结尾倒数），返回 总帧数|宽x高。</summary>
        public string DumpVideoFrames(string mp4, string outDir, int[] frameIdx)
        {
            try
            {
                Directory.CreateDirectory(outDir);
                int w, h, total, a0, a1;
                List<long> ts;
                Mp4Reader.ProbeActiveRange(mp4, out w, out h, out total, out a0, out a1, out ts);
                var want = new Dictionary<int, int>();
                for (int i = 0; i < frameIdx.Length; i++)
                {
                    int f = frameIdx[i] < 0 ? total + frameIdx[i] : frameIdx[i];
                    want[Math.Max(0, Math.Min(total - 1, f))] = frameIdx[i];
                }
                using (var r = new Mp4Reader(mp4))
                {
                    byte[] buf = new byte[r.Width * r.Height * 4];
                    long t; int idx = 0;
                    while (r.ReadNextFrame(buf, out t))
                    {
                        int tag;
                        if (want.TryGetValue(idx, out tag))
                        {
                            var s = new NativeGlassEngine.BgraSurface(r.Width, r.Height, (byte[])buf.Clone());
                            File.WriteAllBytes(Path.Combine(outDir, "f" + idx.ToString("D3") + ".png"), s.ToPngBytes());
                        }
                        idx++;
                    }
                }
                return total + "|" + w + "x" + h;
            }
            catch (Exception ex) { return "ERR: " + ex.Message; }
        }

        public string RecordTransitionWithApp(object appObj, string deliveryMode, double duration, int fps, int targetHeight, bool forceNativeBg)
        {
            try
            {
                if (appObj != null) _app = appObj;
                dynamic pres = _app.ActivePresentation;
                dynamic curSlide = _app.ActiveWindow.View.Slide;
                dynamic slideB = ResolveTargetSlideB(pres, curSlide);

                int eff; double origDur; bool hasBackup; string mode;
                ReadEffectiveTransition(slideB, out eff, out origDur, out hasBackup, out mode);

                var spec = new TransitionSpec
                {
                    DeliveryMode = string.IsNullOrEmpty(deliveryMode) ? "inplace" : deliveryMode,
                    Duration = duration > 0.05 ? duration : origDur,
                    Fps = fps == 60 ? 60 : 30,
                    TargetHeight = targetHeight > 0 ? targetHeight : 1080,
                    OrigEntryEffect = eff,
                    ForceNativeBg = forceNativeBg
                };
                ExecuteTransitionRecord(pres, slideB, spec, false);

                dynamic vid = spec.DeliveryMode == "bridge"
                    ? FindTransVideoOnSlide(pres.Slides[(int)slideB.SlideIndex - 1])
                    : FindTransVideoOnSlide(slideB);
                return "OK mode=" + spec.DeliveryMode + " eff=" + eff + " dur=" + spec.Duration.ToString("F2", CultureInfo.InvariantCulture)
                     + " vidId=" + (vid != null ? ((int)vid.Id).ToString() : "0")
                     + " slideCount=" + (int)pres.Slides.Count;
            }
            catch (Exception ex)
            {
                Log("RecordTransitionWithApp err: " + ex);
                return "ERR: " + ex.Message;
            }
        }
    }
}
