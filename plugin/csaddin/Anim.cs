using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using LiquidGlass.Media;

namespace LiquidGlassAddin
{
    /// <summary>一次录制的运动描述（支持高级「读取 PPT 动画（单块 / 多块编排 + 多段点击接力）」与初级「直线 / 曲线 / 旋转」）。</summary>
    internal class AnimSpec
    {
        public string Mode = "quick";   // "ppt" | "quick"
        public bool ScopeAll;           // true = 按动画窗格全局顺序录制本页全部带动画玻璃
        public string Move = "right";   // right / left / up / down / arc_up / arc_down / s_curve / circle / spin
        public double DistPct = 55;
        public double RotDeg = 0;
        public double Dur = 3.0;
        public int Fps = 30;
        public string Ease = "inout";
        public double EaseStrength = 1.0;
        public bool KeepOriginal = true;

        /// <summary>运行时携带的全局编排（不序列化，更新视频时实时重读最新 PPT 动画）。</summary>
        public SlideChoreography Choreography;

        public Dictionary<string, object> ToDict()
        {
            return new Dictionary<string, object>
            {
                {"mode", Mode}, {"all", ScopeAll ? 1 : 0}, {"move", Move}, {"dist", DistPct},
                {"rot", RotDeg}, {"dur", Dur}, {"fps", Fps}, {"ease", Ease}, {"str", EaseStrength},
                {"keep", KeepOriginal ? 1 : 0}
            };
        }

        public static AnimSpec FromJson(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return null;
            try
            {
                var d = Json.Read(raw) as Dictionary<string, object>;
                if (d == null) return null;
                return new AnimSpec
                {
                    Mode = d.ContainsKey("mode") ? Convert.ToString(d["mode"]) : "quick",
                    ScopeAll = d.ContainsKey("all") && GlassParams.ToD(d["all"], 0) > 0.5,
                    Move = d.ContainsKey("move") ? Convert.ToString(d["move"]) : "right",
                    DistPct = d.ContainsKey("dist") ? GlassParams.ToD(d["dist"], 55) : 55,
                    RotDeg = d.ContainsKey("rot") ? GlassParams.ToD(d["rot"], 0) : 0,
                    Dur = d.ContainsKey("dur") ? GlassParams.ToD(d["dur"], 3.0) : 3.0,
                    Fps = d.ContainsKey("fps") ? (int)GlassParams.ToD(d["fps"], 30) : 30,
                    Ease = d.ContainsKey("ease") ? Convert.ToString(d["ease"]) : "inout",
                    EaseStrength = d.ContainsKey("str") ? GlassParams.ToD(d["str"], 1.0) : 1.0,
                    KeepOriginal = !d.ContainsKey("keep") || GlassParams.ToD(d["keep"], 1) > 0.5
                };
            }
            catch { return null; }
        }
    }

    /// <summary>单块玻璃的透明底 PNG 静态接棒层计划（视频播完退场后紧贴玻璃轮廓接棒，绝不遮挡外围底图）。</summary>
    internal sealed class AnimHoldSpec
    {
        public int TrackIndex;
        public int ZOrder;
        public string PngPath;
        public double LeftPt, TopPt, WidthPt, HeightPt;
        public int CropX0, CropY0, CropW, CropH;       // 相对视频裁切框 (x0, y0) 的局部裁切坐标
        public Dictionary<string, object> CardDict;
    }

    /// <summary>单个触发段落的录制计划（含本段专属前序终态底图、临时视频帧及播完透明接棒图）。</summary>
    internal class AnimSegmentPlan
    {
        public NativeGlassEngine.BgraSurface BgCropSurface;
        public string Mp4;
        public double Vx, Vy, Vw, Vh;
        public int Cw, Ch, Fps, Frames;
        public int TailPadFrames;                                        // 末尾多编 2 帧静止终态帧防解码冷启动闪烁
        public double ActualContentDuration;                             // 真实动画内容时长（供接棒与视频退场精确同步）
        public List<List<NativeGlassEngine.CompositeLayer>> FrameLayers; // [frameIdx][layerIdx 按 Z 序]
        public List<AnimHoldSpec> EndHolds = new List<AnimHoldSpec>();   // 本段结束时仍可见的玻璃透明接棒图（退出段为空）
        public ChoreoSegment SourceSegment;                              // PPT 模式对应的触发段（用于精确同步 MainSequence）
    }

    /// <summary>一次完整录制的全部数据（1 段或多段临时衔接视频 + 透明接棒图，不含渲染期 COM 对象）。</summary>
    internal class AnimPlan
    {
        public string BgFull;
        public readonly List<string> ExtraTempBgFiles = new List<string>();
        public int TotalFrames;
        public int MaxW, MaxH;
        public int BgTrackCount;
        public bool IsPptTransient;
        public bool FirstSegmentNeedsAppear;
        public readonly List<AnimHoldSpec> InitialHolds = new List<AnimHoldSpec>(); // 开场本就可见的玻璃的初态透明接棒图
        public readonly List<AnimSegmentPlan> Segments = new List<AnimSegmentPlan>();
        public List<GlassTrack> Tracks;
    }

    public partial class Connect
    {
        private static string AnimDir
        {
            get
            {
                string d = Path.Combine(RootDir, "anim");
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

        public void OnRecordAnim(object control)
        {
            SafeRun("录制动画", RecordAnimation);
        }

        public void OnUpdateAnim(object control)
        {
            SafeRun("更新视频", UpdateSlideAnimVideos);
        }

        public void OnDeleteAnim(object control)
        {
            SafeRun("删除视频", DeleteSlideAnimVideos);
        }

        public void OnAnimHelp(object control)
        {
            SafeRun("动画说明", delegate
            {
                Msg("「录制动画」支持两种玩法：\r\n\r\n"
                    + "【玩法一：直接用 PowerPoint 动画窗格（推荐）】\r\n"
                    + "1. 先在 PowerPoint 顶部「动画」选项卡给一块或多块液态玻璃添加进入、强调、退出或动作路径（含手绘曲线），并在动画窗格排好点击顺序与同时/接续。\r\n"
                    + "2. 点「录制动画」→ 确认清单 → 点「开始录制」。\r\n"
                    + "   • 多块玻璃同时或交错运动时，会在同一画布按层级联合渲染，互相不遮挡；\r\n"
                    + "   • 跨多次点击编排时，会自动生成精准接力的多段视频，放映时按你排好的点击顺序一步步演进；\r\n"
                    + "   • 玻璃底下的图片、文字或色块如果有进场、退场或移动动画，会按时间顺序逐帧合成真实动态底图，不剧透也不残留；\r\n"
                    + "   • 颜色脉冲、加深、变淡、去色、透明等「强调」动画会自动作用在玻璃底色与光学质感上，效果清晰可见。\r\n\r\n"
                    + "【玩法二：快速设置】\r\n"
                    + "切到「快速设置」，直接选直线、弧线、S 曲线、画圆绕圈或原地旋转即可。\r\n\r\n"
                    + "【玩法三：跨页页面切换（平滑 / 推进 / 擦除等）】\r\n"
                    + "1. 先给下一页设好 PowerPoint「切换」（比如平滑），切到目标页后点功能区「页面切换」。\r\n"
                    + "2. 插件会自动配对两页玻璃（支持 !! 强制配对、复制同源自动配对），底图不变时极速直出，底图有平滑或其它切换时自动借用 PPT 原生底图再逐帧叠上实时折射玻璃。\r\n"
                    + "3. 可选放在本页开场播完退场（不加页数）或自动插入过渡页（编辑零遮挡），删除视频或点「还原原切换」即可无损恢复。\r\n\r\n"
                    + "小提示：在动画窗格调整了顺序或改了参数后，直接点功能区「更新视频」即可重新渲染并自动清掉无用旧视频；想临时挪动玻璃位置时，点功能区「删除视频」即可删掉本页视频并恢复原玻璃显示。");
            });
        }

        /* ---------------- 关联与查找 ---------------- */

        /// <summary>收集当前页所有液态玻璃（含因已录动画而隐藏的原玻璃），供多玻璃编排扫描。</summary>
        private static List<dynamic> AllGlassesIncludingAnimHidden(dynamic slide)
        {
            var list = new List<dynamic>();
            if (slide == null) return list;
            try
            {
                dynamic shapes = slide.Shapes;
                for (int i = 1; i <= (int)shapes.Count; i++)
                {
                    dynamic s = shapes[i];
                    if (!IsGlass(s)) continue;
                    try
                    {
                        if ((int)s.Visible == 0 &&
                            Convert.ToString(s.Tags["LG_Preview"]) != "1" &&
                            string.IsNullOrEmpty(Convert.ToString(s.Tags["LG_AnimVideoId"])))
                            continue;
                    }
                    catch { }
                    list.Add(s);
                }
            }
            catch { }
            return list;
        }

        /// <summary>查找这批玻璃对应的全部已有录制视频（支持单块关联与多块/多段同组 LG_AnimGroupId 关联）。</summary>
        private static List<dynamic> FindAnimVideosOfGlasses(dynamic slide, List<dynamic> glasses)
        {
            var list = new List<dynamic>();
            if (slide == null || glasses == null || glasses.Count == 0) return list;

            var glassIds = new HashSet<int>();
            var targetIds = new HashSet<int>();
            var linkedVids = new HashSet<int>();
            var groupIds = new HashSet<string>(StringComparer.Ordinal);

            foreach (var g in glasses)
            {
                if (g == null) continue;
                try { int gid = (int)g.Id; if (gid > 0) glassIds.Add(gid); } catch { }
                var inf = ReadInfo(g);
                if (inf != null && inf.TargetId > 0) targetIds.Add(inf.TargetId);
                try
                {
                    int lv;
                    if (int.TryParse(Convert.ToString(g.Tags["LG_AnimVideoId"]), out lv) && lv > 0) linkedVids.Add(lv);
                }
                catch { }
                try
                {
                    string grp = Convert.ToString(g.Tags["LG_AnimGroupId"]);
                    if (!string.IsNullOrEmpty(grp)) groupIds.Add(grp);
                }
                catch { }
            }

            try
            {
                dynamic shapes = slide.Shapes;
                for (int i = 1; i <= (int)shapes.Count; i++)
                {
                    dynamic sh = shapes[i];
                    int sid = 0; try { sid = (int)sh.Id; } catch { }
                    if (sid == 0) continue;
                    if (linkedVids.Contains(sid)) { list.Add(sh); continue; }
                    if (!IsAnimArtifact(sh)) continue;

                    string vgrp = "";
                    try { vgrp = Convert.ToString(sh.Tags["LG_AnimGroupId"]); } catch { }
                    if (!string.IsNullOrEmpty(vgrp) && groupIds.Contains(vgrp)) { list.Add(sh); continue; }

                    int agid = 0, atid = 0;
                    try { int.TryParse(Convert.ToString(sh.Tags["LG_AnimGlassId"]), out agid); } catch { }
                    try { int.TryParse(Convert.ToString(sh.Tags["LG_AnimTargetId"]), out atid); } catch { }
                    if ((agid > 0 && glassIds.Contains(agid)) || (atid > 0 && targetIds.Contains(atid)))
                    {
                        list.Add(sh); continue;
                    }

                    string gidsStr = "";
                    try { gidsStr = Convert.ToString(sh.Tags["LG_AnimGlassIds"]); } catch { }
                    if (!string.IsNullOrEmpty(gidsStr))
                    {
                        foreach (var part in gidsStr.Split(','))
                        {
                            int pg;
                            if (int.TryParse(part.Trim(), out pg) && glassIds.Contains(pg)) { list.Add(sh); break; }
                        }
                    }
                }
            }
            catch { }
            return list;
        }

        private static List<dynamic> FindAnimVideosOfGlass(dynamic slide, dynamic glass, GlassInfo info)
        {
            return FindAnimVideosOfGlasses(slide, new List<dynamic> { glass });
        }

        private static AnimSpec ReadSavedAnimSpec(dynamic glass, List<dynamic> oldVideos)
        {
            try
            {
                var sp = AnimSpec.FromJson(Convert.ToString(glass.Tags["LG_AnimSpec"]));
                if (sp != null) return sp;
            }
            catch { }
            if (oldVideos != null)
            {
                foreach (var v in oldVideos)
                {
                    try
                    {
                        var sp = AnimSpec.FromJson(Convert.ToString(v.Tags["LG_AnimSpec"]));
                        if (sp != null) return sp;
                    }
                    catch { }
                }
            }
            return null;
        }

        internal static bool HasSelectedAnimVideo()
        {
            try
            {
                if (HasSelectedTransVideo()) return true;
                dynamic slide = CurrentSlide();
                if (slide == null) return false;
                dynamic glass = FirstSelectedGlass();
                if (glass == null) return false;
                return FindAnimVideosOfGlasses(slide, new List<dynamic> { glass }).Count > 0;
            }
            catch { return false; }
        }

        /// <summary>按上次模式一键重新生成并替换旧视频（PPT 模式会重读最新 PPT 动画及全局编排；选中跨页切换视频时重录切换）。</summary>
        internal static void ReRecordSelectedVideo()
        {
            SafeRun("更新视频", delegate
            {
                if (HasSelectedTransVideo())
                {
                    ReRecordSelectedTransitionVideo();
                    return;
                }
                dynamic slide = CurrentSlide();
                if (slide == null) throw new Exception("没有打开的幻灯片");
                dynamic glass = FirstSelectedGlass();
                if (glass == null) throw new Exception("请先选中视频或对应玻璃");

                dynamic pres = _app.ActivePresentation;
                double sw = (double)pres.PageSetup.SlideWidth;
                double sh = (double)pres.PageSetup.SlideHeight;

                var oldVideos = FindAnimVideosOfGlasses(slide, new List<dynamic> { glass });
                var spec = ReadSavedAnimSpec(glass, oldVideos);

                var singleCh = PptAnimReader.ReadChoreography(slide, new List<dynamic> { glass }, sw, sh);
                var allGlasses = AllGlassesIncludingAnimHidden(slide);
                var allCh = allGlasses.Count > 1 ? PptAnimReader.ReadChoreography(slide, allGlasses, sw, sh) : null;

                if (spec == null)
                {
                    spec = AnimForm.Ask(null, singleCh, allCh);
                    if (spec == null) return;
                }
                else if (string.Equals(spec.Mode, "ppt", StringComparison.OrdinalIgnoreCase))
                {
                    var chosen = (spec.ScopeAll && allCh != null && allCh.HasAnimations) ? allCh : singleCh;
                    if (chosen != null && chosen.HasAnimations)
                    {
                        spec.Choreography = chosen;
                        spec.Dur = Math.Max(0.1, chosen.TotalDuration);
                    }
                    else
                    {
                        spec = AnimForm.Ask(spec, singleCh, allCh);
                        if (spec == null) return;
                    }
                }

                ExecuteRecordPlan(slide, glass, spec, sw, sh, silent: true);
            });
        }

        private static void RecordAnimation()
        {
            dynamic slide = CurrentSlide();
            if (slide == null) { Msg("先打开一页幻灯片。"); return; }

            dynamic pres = _app.ActivePresentation;
            double sw = (double)pres.PageSetup.SlideWidth;
            double sh = (double)pres.PageSetup.SlideHeight;

            var selectedGlasses = TargetGlasses();
            var allGlasses = AllGlassesIncludingAnimHidden(slide);

            dynamic primaryGlass = selectedGlasses.Count > 0 ? selectedGlasses[0] : null;
            if (primaryGlass == null)
            {
                if (allGlasses.Count == 1) primaryGlass = allGlasses[0];
                else if (allGlasses.Count > 1) primaryGlass = allGlasses[0];
                else { Msg("先选中一块液态玻璃（或它上面的形状），再点「录制动画」。"); return; }
            }

            var singleList = selectedGlasses.Count > 1 ? selectedGlasses : new List<dynamic> { primaryGlass };
            var singleCh = PptAnimReader.ReadChoreography(slide, singleList, sw, sh);
            var allCh = allGlasses.Count > 1 ? PptAnimReader.ReadChoreography(slide, allGlasses, sw, sh) : null;

            var oldVideos = FindAnimVideosOfGlasses(slide, singleList);
            var prevSpec = ReadSavedAnimSpec(primaryGlass, oldVideos);
            var spec = AnimForm.Ask(prevSpec, singleCh, allCh);
            if (spec == null) return;

            ExecuteRecordPlan(slide, primaryGlass, spec, sw, sh, silent: false);
        }

        /// <summary>收集当前页全部单页动画产物（anim 视频与 anim_hold 透明接棒图，不包含跨页切换视频 trans）。</summary>
        private static List<dynamic> FindAllSlideAnimArtifacts(dynamic slide)
        {
            var list = new List<dynamic>();
            if (slide == null) return list;
            try
            {
                dynamic shapes = slide.Shapes;
                for (int i = 1; i <= (int)shapes.Count; i++)
                {
                    dynamic sh = shapes[i];
                    if (IsAnimVideo(sh) || IsAnimHold(sh)) list.Add(sh);
                }
            }
            catch { }
            return list;
        }

        private static void DeleteSlideAnimVideos()
        {
            dynamic slide = CurrentSlide();
            if (slide == null) { Msg("先打开一页幻灯片。"); return; }
            int deleted, restored;
            DeleteSlideAnimVideosCore(slide, out deleted, out restored);
            if (deleted == 0 && restored == 0)
            {
                Msg("本页没有已录制的动画视频。");
                return;
            }
            Log("delete slide anim videos deleted=" + deleted + " restored=" + restored);
            Msg("已删除本页 " + deleted + " 个动画视频/接棒图" + (restored > 0 ? ("，并恢复了 " + restored + " 块原玻璃显示") : "") + "。");
        }

        private static void DeleteSlideAnimVideosCore(dynamic slide, out int deletedCount, out int restoredCount)
        {
            deletedCount = 0;
            restoredCount = 0;
            if (slide == null) return;

            var arts = FindAllSlideAnimArtifacts(slide);
            foreach (var sh in arts)
            {
                try
                {
                    string hpng = "";
                    try { hpng = Convert.ToString(sh.Tags["LG_HoldPng"]); } catch { }
                    sh.Delete();
                    CleanupOldWorkFile(hpng);
                    deletedCount++;
                }
                catch { }
            }

            try
            {
                dynamic shapes = slide.Shapes;
                for (int i = 1; i <= (int)shapes.Count; i++)
                {
                    dynamic s = shapes[i];
                    if (!IsGlass(s)) continue;
                    string av = "", ag = "";
                    try { av = Convert.ToString(s.Tags["LG_AnimVideoId"]); } catch { }
                    try { ag = Convert.ToString(s.Tags["LG_AnimGroupId"]); } catch { }
                    if (string.IsNullOrEmpty(av) && string.IsNullOrEmpty(ag)) continue;
                    try
                    {
                        if ((int)s.Visible == 0 && Convert.ToString(s.Tags["LG_Preview"]) != "1")
                        {
                            s.Visible = -1;
                            restoredCount++;
                        }
                    }
                    catch { }
                    try { s.Tags.Delete("LG_AnimVideoId"); } catch { }
                    try { s.Tags.Delete("LG_AnimGroupId"); } catch { }
                }
            }
            catch { }

            RefreshRibbon();
            NotifyPaneReload();
        }

        private static void UpdateSlideAnimVideos()
        {
            dynamic slide = CurrentSlide();
            if (slide == null) { Msg("先打开一页幻灯片。"); return; }
            dynamic pres = _app.ActivePresentation;
            double sw = (double)pres.PageSetup.SlideWidth;
            double sh = (double)pres.PageSetup.SlideHeight;
            UpdateSlideAnimVideosCore(slide, sw, sh, silent: false);
        }

        private static string UpdateSlideAnimVideosCore(dynamic slide, double sw, double sh, bool silent)
        {
            var oldAll = FindAllSlideAnimArtifacts(slide);
            if (oldAll.Count == 0)
            {
                if (!silent) Msg("本页还没有已录制的动画视频。\r\n请先点「录制动画」生成视频。");
                return "NO_VIDEOS";
            }

            var allGlasses = AllGlassesIncludingAnimHidden(slide);
            AnimSpec saved = null;
            foreach (var g in allGlasses)
            {
                saved = ReadSavedAnimSpec(g, oldAll);
                if (saved != null) break;
            }
            if (saved == null) saved = ReadSavedAnimSpec(null, oldAll);

            var allCh = allGlasses.Count > 0 ? PptAnimReader.ReadChoreography(slide, allGlasses, sw, sh) : null;
            if (allCh == null || !allCh.HasAnimations)
            {
                int del, res;
                DeleteSlideAnimVideosCore(slide, out del, out res);
                if (!silent)
                    Msg("动画窗格中已无可用玻璃动画，已清理本页旧视频（" + del + " 个）" + (res > 0 ? ("并恢复 " + res + " 块原玻璃显示") : "") + "。");
                return "CLEANED del=" + del + " res=" + res;
            }

            var spec = new AnimSpec
            {
                Mode = "ppt",
                ScopeAll = true,
                Fps = (saved != null && saved.Fps > 0) ? saved.Fps : 30,
                KeepOriginal = (saved == null) || saved.KeepOriginal,
                Dur = Math.Max(0.1, allCh.TotalDuration),
                Choreography = allCh
            };

            ExecuteRecordPlanWithOldVideos(slide, allCh.Tracks[0].GlassShape, spec, sw, sh, oldAll, silent);
            return "OK segs=" + allCh.Segments.Count + " tracks=" + allCh.Tracks.Count + " oldRemoved=" + oldAll.Count;
        }

        private static void ExecuteRecordPlan(dynamic slide, dynamic primaryGlass, AnimSpec spec, double sw, double sh, bool silent)
        {
            List<dynamic> involvedGlasses;
            if (string.Equals(spec.Mode, "ppt", StringComparison.OrdinalIgnoreCase) &&
                spec.Choreography != null && spec.Choreography.Tracks.Count > 0)
            {
                involvedGlasses = new List<dynamic>();
                foreach (var tr in spec.Choreography.Tracks) involvedGlasses.Add(tr.GlassShape);
            }
            else
            {
                involvedGlasses = new List<dynamic> { primaryGlass };
            }

            var oldVideos = FindAnimVideosOfGlasses(slide, involvedGlasses);
            ExecuteRecordPlanWithOldVideos(slide, primaryGlass, spec, sw, sh, oldVideos, silent);
        }

        private static void ExecuteRecordPlanWithOldVideos(dynamic slide, dynamic primaryGlass, AnimSpec spec,
            double sw, double sh, List<dynamic> oldVideos, bool silent)
        {
            AnimPlan plan = null;
            bool completed = false;
            try
            {
                plan = BuildPlan(slide, primaryGlass, spec, sw, sh, oldVideos);
                bool ok = RunWithProgress(plan, (ct, onFrame) => RenderPlan(plan, ct, onFrame));
                if (!ok) { Log("record cancelled"); return; }
                ApplyPlan(slide, plan, spec, silent, oldVideos);
                completed = true;
            }
            finally
            {
                CleanupPlanFiles(plan, deleteMp4: !completed);
            }
        }

        private static void CleanupPlanFiles(AnimPlan plan, bool deleteMp4)
        {
            if (plan == null) return;
            try { if (!string.IsNullOrEmpty(plan.BgFull) && File.Exists(plan.BgFull)) File.Delete(plan.BgFull); } catch { }
            foreach (var f in plan.ExtraTempBgFiles)
            {
                try { if (!string.IsNullOrEmpty(f) && File.Exists(f)) File.Delete(f); } catch { }
            }
            if (deleteMp4)
            {
                foreach (var h in plan.InitialHolds)
                {
                    try { if (!string.IsNullOrEmpty(h.PngPath) && File.Exists(h.PngPath)) File.Delete(h.PngPath); } catch { }
                }
                if (plan.Segments != null)
                {
                    foreach (var seg in plan.Segments)
                    {
                        try { if (!string.IsNullOrEmpty(seg.Mp4) && File.Exists(seg.Mp4)) File.Delete(seg.Mp4); } catch { }
                        foreach (var h in seg.EndHolds)
                        {
                            try { if (!string.IsNullOrEmpty(h.PngPath) && File.Exists(h.PngPath)) File.Delete(h.PngPath); } catch { }
                        }
                    }
                }
            }
        }

        /* ---------------- 统一构造卡片参数（含缩放跟随 + 强调光学动态通道） ---------------- */

        private static Dictionary<string, object> BuildAnimFrameCard(
            GlassTrack tr, AnimFramePose ps, double baseK, double effPxPerPt,
            double realPxPerPtX, double realPxPerPtY, int x0, int y0)
        {
            double cx = ps.Cx * realPxPerPtX - x0;
            double cy = ps.Cy * realPxPerPtY - y0;
            double cwPx = Math.Max(0.0, ps.W * realPxPerPtX);
            double chPx = Math.Max(0.0, ps.H * realPxPerPtY);

            double scaleRatio = Math.Min(ps.W / Math.Max(1.0, tr.BaseW), ps.H / Math.Max(1.0, tr.BaseH));
            double frameK = baseK * Math.Max(0.15, Math.Min(3.0, scaleRatio));
            double radiusPx = tr.Info.RadiusPt < 0 ? -1 : tr.Info.RadiusPt * effPxPerPt * Math.Max(0.1, scaleRatio);

            var p = tr.Info.Params;
            var card = BuildCardDict(p, frameK, cx, cy, cwPx, chPx, radiusPx, tr.Info.ShapeCode);
            card["rot"] = ps.RotDeg * Math.PI / 180.0;
            card["opacity"] = Math.Max(0.0, Math.Min(1.0, ps.Opacity));

            // 注入「强调」动画底层光学通道（加深/变淡/去饱和/流光染色/脉冲亮边）
            if (ps.BgDarken > 0.001) card["bgDarken"] = ps.BgDarken;
            if (ps.BgLighten > 0.001) card["bgLighten"] = ps.BgLighten;
            if (ps.Desaturate > 0.001) card["desaturate"] = ps.Desaturate;
            if (ps.SpecMul > 0.01 && Math.Abs(ps.SpecMul - 1.0) > 0.001)
                card["spec"] = p.spec * ps.SpecMul;
            if (ps.HasTintOverride && ps.TintBoost > 0.001)
            {
                double mix = Math.Max(0.0, Math.Min(1.0, ps.TintBoost * 1.8));
                double[] baseTc = p.tintColor ?? new double[] { 1, 1, 1 };
                card["tintColor"] = new double[]
                {
                    baseTc[0] + (ps.TintR - baseTc[0]) * mix,
                    baseTc[1] + (ps.TintG - baseTc[1]) * mix,
                    baseTc[2] + (ps.TintB - baseTc[2]) * mix
                };
                card["tint"] = Math.Min(0.85, Math.Max(p.tint, ps.TintBoost));
            }
            return card;
        }

        private static AnimFramePose[] SampleQuickPoses(AnimSpec spec, int frames, GlassTrack tr, double sw, double sh)
        {
            var poses = new AnimFramePose[frames];
            double dx = 0, dy = 0;
            switch (spec.Move)
            {
                case "right": case "arc_up": case "arc_down": case "s_curve":
                    dx = sw * spec.DistPct / 100.0; break;
                case "left": dx = -sw * spec.DistPct / 100.0; break;
                case "down": dy = sh * spec.DistPct / 100.0; break;
                case "up": dy = -sh * spec.DistPct / 100.0; break;
            }
            double circleR = Math.Min(sw, sh) * (spec.DistPct / 100.0) * 0.5;
            double arcHeight = sh * Math.Min(0.28, Math.Max(0.10, spec.DistPct / 100.0 * 0.42));

            for (int i = 0; i < frames; i++)
            {
                double t = frames > 1 ? (double)i / (frames - 1) : 1.0;
                double e = EaseAt(t, spec.Ease, spec.EaseStrength);
                double cx = tr.BaseCx, cy = tr.BaseCy;
                switch (spec.Move)
                {
                    case "arc_up": cx = tr.BaseCx + dx * e; cy = tr.BaseCy - Math.Sin(Math.PI * e) * arcHeight; break;
                    case "arc_down": cx = tr.BaseCx + dx * e; cy = tr.BaseCy + Math.Sin(Math.PI * e) * arcHeight; break;
                    case "s_curve": cx = tr.BaseCx + dx * e; cy = tr.BaseCy - Math.Sin(Math.PI * 2.0 * e) * (arcHeight * 0.65); break;
                    case "circle":
                        double th = Math.PI * 2.0 * e;
                        cx = tr.BaseCx + circleR * Math.Sin(th);
                        cy = tr.BaseCy + circleR * (1.0 - Math.Cos(th));
                        break;
                    default: cx = tr.BaseCx + dx * e; cy = tr.BaseCy + dy * e; break;
                }
                poses[i] = AnimFramePose.CreateBase(cx, cy, tr.BaseW, tr.BaseH, tr.BaseRotDeg + spec.RotDeg * e, 1.0);
            }
            return poses;
        }

        /* ---------------- 规划与背景导出（支持单卡 / 多卡同画布 / 多段点击接力） ---------------- */

        private static AnimPlan BuildPlan(dynamic slide, dynamic primaryGlass, AnimSpec spec,
                                          double sw, double sh, List<dynamic> oldVideos)
        {
            var plan = new AnimPlan();
            int fps = Math.Max(5, Math.Min(60, spec.Fps));

            int pxW, pxH;
            double pxPerPt = PixelScale(sw, sh, out pxW, out pxH);
            double cap = Math.Min(1920.0 / sw, 1080.0 / sh);
            if (pxPerPt > cap)
            {
                pxPerPt = cap;
                pxW = (int)Math.Round(sw * pxPerPt);
                pxH = (int)Math.Round(sh * pxPerPt);
            }

            // 1. 整理玻璃轨道 + 同段并发简单底层动态背景轨道
            bool isPpt = string.Equals(spec.Mode, "ppt", StringComparison.OrdinalIgnoreCase)
                      && spec.Choreography != null && spec.Choreography.HasAnimations;
            List<GlassTrack> tracks;
            List<BgAnimTrack> bgTracks;
            if (isPpt)
            {
                tracks = spec.Choreography.Tracks;
                bgTracks = spec.Choreography.BgTracks;
                plan.IsPptTransient = true;
                plan.FirstSegmentNeedsAppear = true;
            }
            else
            {
                var singleCh = PptAnimReader.ReadChoreography(slide, new List<dynamic> { primaryGlass }, sw, sh);
                if (singleCh.Tracks.Count == 0) throw new Exception("玻璃数据不完整，先点「刷新背景」重做一次。");
                tracks = singleCh.Tracks;
                bgTracks = new List<BgAnimTrack>();
                plan.IsPptTransient = false;
            }
            plan.Tracks = tracks;
            plan.BgTrackCount = bgTracks.Count;

            // 2. 构建基础隐藏集（参与玻璃、目标形状、同段并发简单底层元素、旧动画产物），
            //    用 maxGlassZ 作为截断界，避免多玻璃录制时误藏夹在两块玻璃之间的静态背景形状！
            var baseHideIds = new HashSet<int>();
            int maxGlassZ = 0;
            foreach (var tr in tracks)
            {
                if (tr.GlassId > 0) baseHideIds.Add(tr.GlassId);
                if (tr.TargetId > 0) baseHideIds.Add(tr.TargetId);
                if (tr.ZOrder > maxGlassZ) maxGlassZ = tr.ZOrder;
            }
            foreach (var btr in bgTracks)
            {
                if (btr.ShapeId > 0) baseHideIds.Add(btr.ShapeId);
            }
            if (oldVideos != null)
            {
                foreach (var ov in oldVideos) { try { baseHideIds.Add((int)ov.Id); } catch { } }
            }
            int captureCutZ = maxGlassZ > 0 ? maxGlassZ : int.MaxValue;

            // 3. 按每段采样姿态（单段快速模式 vs 多段 PPT 点击编排）
            var segPoseLists = new List<AnimFramePose[][]>();    // [segIdx][frameIdx][glassTrackIdx]
            var segBgPoseLists = new List<AnimFramePose[][]>();  // [segIdx][frameIdx][bgTrackIdx]
            var segSources = new List<ChoreoSegment>();

            if (isPpt)
            {
                var ch = spec.Choreography;
                for (int s = 0; s < ch.Segments.Count; s++)
                {
                    var seg = ch.Segments[s];
                    double dur = Math.Max(0.08, seg.Duration);
                    int frames = Math.Max(2, Math.Min(1800, (int)Math.Round(dur * fps)));
                    var framePoses = new AnimFramePose[frames][];
                    var bgFramePoses = new AnimFramePose[frames][];
                    for (int f = 0; f < frames; f++)
                    {
                        double tSec = frames > 1 ? dur * f / (frames - 1) : dur;
                        framePoses[f] = ch.EvaluateSegment(s, tSec, sw, sh);
                        bgFramePoses[f] = ch.EvaluateBgSegment(s, tSec, sw, sh);
                    }
                    segPoseLists.Add(framePoses);
                    segBgPoseLists.Add(bgFramePoses);
                    segSources.Add(seg);
                }
            }
            else
            {
                int frames = Math.Max(2, Math.Min(1800, (int)Math.Round(Math.Max(0.1, spec.Dur) * fps)));
                var poses = SampleQuickPoses(spec, frames, tracks[0], sw, sh);
                var framePoses = new AnimFramePose[frames][];
                var bgFramePoses = new AnimFramePose[frames][];
                for (int f = 0; f < frames; f++)
                {
                    framePoses[f] = new AnimFramePose[] { poses[f] };
                    bgFramePoses[f] = new AnimFramePose[0];
                }
                segPoseLists.Add(framePoses);
                segBgPoseLists.Add(bgFramePoses);
                segSources.Add(null);
            }

            // 4. 按每段的前序完结态（PreHiddenShapeIds）原生导出专属底图（相同状态自动去重复用，绝不强行模拟复杂前序底图动画！）
            var segFullSurfs = new List<NativeGlassEngine.BgraSurface>(segSources.Count);
            var fullSurfBySig = new Dictionary<string, NativeGlassEngine.BgraSurface>(StringComparer.Ordinal);
            for (int s = 0; s < segSources.Count; s++)
            {
                var segHide = new HashSet<int>(baseHideIds);
                var src = segSources[s];
                if (src != null)
                {
                    foreach (int hid in src.PreHiddenShapeIds) segHide.Add(hid);
                }
                var sorted = new List<int>(segHide);
                sorted.Sort();
                string sig = string.Join(",", sorted.ConvertAll(x => x.ToString()).ToArray());

                NativeGlassEngine.BgraSurface surf;
                if (!fullSurfBySig.TryGetValue(sig, out surf))
                {
                    string tmpBg = Path.Combine(WorkDir, "anim_bg_" + Guid.NewGuid().ToString("N") + ".jpg");
                    if (string.IsNullOrEmpty(plan.BgFull)) plan.BgFull = tmpBg;
                    else plan.ExtraTempBgFiles.Add(tmpBg);

                    var snapshot = HideForCapture(slide, segHide, captureCutZ, sw, sh);
                    try { slide.Export(tmpBg, "JPG", pxW, pxH); }
                    finally { RestoreVisibility(slide, snapshot); }

                    surf = NativeGlassEngine.BgraSurface.FromFile(tmpBg);
                    fullSurfBySig[sig] = surf;
                }
                segFullSurfs.Add(surf);
            }

            var firstSurf = segFullSurfs[0];
            int realW = firstSurf.Width, realH = firstSurf.Height;
            double realPxPerPtX = (double)realW / sw;
            double realPxPerPtY = (double)realH / sh;
            double effPxPerPt = (realPxPerPtX + realPxPerPtY) * 0.5;
            double baseK = effPxPerPt / 2.0;

            // 4.5 若存在同点击段并发的简单底层动态元素：逐个提取 0.0px 精度透明底精灵
            var bgSprites = bgTracks.Count > 0
                ? CaptureBgSprites(slide, bgTracks, sw, sh, realPxPerPtX, realPxPerPtY)
                : new List<CapturedBgSprite>();

            // 5. 计算全局联合包围盒（覆盖所有段姿态及初态/终态）
            double minX = double.MaxValue, maxX = double.MinValue;
            double minY = double.MaxValue, maxY = double.MinValue;
            bool anyVisible = false;

            for (int s = 0; s < segPoseLists.Count; s++)
            {
                var fp = segPoseLists[s];
                for (int f = 0; f < fp.Length; f++)
                {
                    for (int t = 0; t < tracks.Count; t++)
                    {
                        var ps = fp[f][t];
                        if (ps.Opacity <= 0.002 || ps.W < 1.0 || ps.H < 1.0) continue;
                        double mPt = MarginPx(tracks[t].Info.Params, baseK) / effPxPerPt;
                        double ang = ps.RotDeg * Math.PI / 180.0;
                        double ca = Math.Abs(Math.Cos(ang)), sa = Math.Abs(Math.Sin(ang));
                        double hx = ps.W * 0.5 * ca + ps.H * 0.5 * sa;
                        double hy = ps.W * 0.5 * sa + ps.H * 0.5 * ca;
                        double bx0 = ps.Cx - hx - mPt, bx1 = ps.Cx + hx + mPt;
                        double by0 = ps.Cy - hy - mPt, by1 = ps.Cy + hy + mPt;
                        if (bx1 <= 0 || bx0 >= sw || by1 <= 0 || by0 >= sh) continue;

                        anyVisible = true;
                        if (bx0 < minX) minX = bx0; if (bx1 > maxX) maxX = bx1;
                        if (by0 < minY) minY = by0; if (by1 > maxY) maxY = by1;
                    }
                }
            }
            if (!anyVisible)
            {
                foreach (var tr in tracks)
                {
                    double mPt = MarginPx(tr.Info.Params, baseK) / effPxPerPt;
                    minX = Math.Min(minX, tr.BaseCx - tr.BaseW * 0.5 - mPt);
                    maxX = Math.Max(maxX, tr.BaseCx + tr.BaseW * 0.5 + mPt);
                    minY = Math.Min(minY, tr.BaseCy - tr.BaseH * 0.5 - mPt);
                    maxY = Math.Max(maxY, tr.BaseCy + tr.BaseH * 0.5 + mPt);
                }
            }

            int x0 = Math.Max(0, Math.Min(realW - 16, (int)Math.Floor(minX * realPxPerPtX)));
            int y0 = Math.Max(0, Math.Min(realH - 16, (int)Math.Floor(minY * realPxPerPtY)));
            int x1 = Math.Min(realW, (int)Math.Ceiling(maxX * realPxPerPtX));
            int y1 = Math.Min(realH, (int)Math.Ceiling(maxY * realPxPerPtY));
            int cw = (x1 - x0) & ~1, chPx = (y1 - y0) & ~1;
            if (cw < 16 || chPx < 16) throw new Exception("录制区域太小，先把玻璃挪进页面内。");

            double vx = (double)x0 / realPxPerPtX, vy = (double)y0 / realPxPerPtY;
            double vw = (double)cw / realPxPerPtX, vh = (double)chPx / realPxPerPtY;

            string stamp = DateTime.Now.ToString("yyyyMMdd_HHmmss_fff");
            plan.MaxW = cw; plan.MaxH = chPx;

            // 5.5 PPT 临时视频衔接模式：为开场本就静态可见的玻璃规划初态透明 PNG 接棒层（绝不留大矩形视频框占屏幕！）
            if (isPpt && segSources.Count > 0 && segSources[0] != null)
            {
                var initPoses = segSources[0].InitialPoses;
                for (int t = 0; t < tracks.Count; t++)
                {
                    var ps = initPoses[t];
                    if (ps.Opacity <= 0.002 || ps.W < 1.0 || ps.H < 1.0) continue;
                    var hs = CreateHoldSpec(tracks[t], t, ps, baseK, effPxPerPt, realPxPerPtX, realPxPerPtY, x0, y0, cw, chPx);
                    if (hs != null) plan.InitialHolds.Add(hs);
                }
            }

            for (int s = 0; s < segPoseLists.Count; s++)
            {
                var fp = segPoseLists[s];
                var bfp = segBgPoseLists[s];
                var segBgCrop = segFullSurfs[s].Crop(x0, y0, cw, chPx);
                var segPlan = new AnimSegmentPlan
                {
                    BgCropSurface = segBgCrop,
                    Vx = vx, Vy = vy, Vw = vw, Vh = vh,
                    Cw = cw, Ch = chPx, Fps = fps, Frames = fp.Length,
                    // PPT 临时视频末尾补 0.25s 静止终态帧，吸收 H.264 解码冷启动抖动并防止播到流尾回卷闪出首帧
                    TailPadFrames = isPpt ? Math.Max(6, (int)Math.Round(fps * 0.25)) : 0,
                    ActualContentDuration = (double)fp.Length / fps,
                    SourceSegment = segSources[s],
                    FrameLayers = new List<List<NativeGlassEngine.CompositeLayer>>(fp.Length),
                    Mp4 = Path.Combine(AnimDir, "anim_" + stamp + (segPoseLists.Count > 1 ? ("_s" + (s + 1)) : "") + ".mp4")
                };

                for (int f = 0; f < fp.Length; f++)
                {
                    var layers = new List<NativeGlassEngine.CompositeLayer>(tracks.Count + bgTracks.Count);
                    for (int b = 0; b < bgTracks.Count && b < bgSprites.Count; b++)
                    {
                        var bgCap = bgSprites[b];
                        if (bgCap == null || bgCap.Sprite == null) continue;
                        var bps = bfp[f][b];
                        if (bps.Opacity <= 0.002 || bps.W < 0.5 || bps.H < 0.5) continue;
                        var btr = bgTracks[b];
                        layers.Add(new NativeGlassEngine.CompositeLayer
                        {
                            ZOrder = btr.ZOrder,
                            IsSprite = true,
                            Sprite = new NativeGlassEngine.BgSpriteDraw
                            {
                                Sprite = bgCap.Sprite,
                                AnchorX = bgCap.AnchorX,
                                AnchorY = bgCap.AnchorY,
                                Cx = bps.Cx * realPxPerPtX - x0,
                                Cy = bps.Cy * realPxPerPtY - y0,
                                ScaleX = btr.BaseW > 0.5 ? bps.W / btr.BaseW : 1.0,
                                ScaleY = btr.BaseH > 0.5 ? bps.H / btr.BaseH : 1.0,
                                DeltaRotDeg = bps.RotDeg - btr.BaseRotDeg,
                                Opacity = bps.Opacity,
                                BgDarken = bps.BgDarken,
                                BgLighten = bps.BgLighten,
                                Desaturate = bps.Desaturate,
                                TintBoost = bps.TintBoost,
                                HasTintOverride = bps.HasTintOverride,
                                TintR = bps.TintR,
                                TintG = bps.TintG,
                                TintB = bps.TintB
                            }
                        });
                    }
                    for (int t = 0; t < tracks.Count; t++)
                    {
                        layers.Add(new NativeGlassEngine.CompositeLayer
                        {
                            ZOrder = tracks[t].ZOrder,
                            IsSprite = false,
                            Card = BuildAnimFrameCard(tracks[t], fp[f][t], baseK, effPxPerPt, realPxPerPtX, realPxPerPtY, x0, y0)
                        });
                    }
                    layers.Sort((a, b) =>
                    {
                        int c = a.ZOrder.CompareTo(b.ZOrder);
                        if (c != 0) return c;
                        if (a.IsSprite != b.IsSprite) return a.IsSprite ? -1 : 1;
                        return 0;
                    });
                    segPlan.FrameLayers.Add(layers);
                }

                // PPT 临时视频衔接模式：为本段结束时依然可见的玻璃规划紧贴终态的透明 PNG 接棒图（纯退出段无接棒图！）
                if (isPpt && segSources[s] != null)
                {
                    var endPoses = fp[fp.Length - 1];
                    for (int t = 0; t < tracks.Count; t++)
                    {
                        var ps = endPoses[t];
                        if (ps.Opacity <= 0.002 || ps.W < 1.0 || ps.H < 1.0) continue;
                        var hs = CreateHoldSpec(tracks[t], t, ps, baseK, effPxPerPt, realPxPerPtX, realPxPerPtY, x0, y0, cw, chPx);
                        if (hs != null) segPlan.EndHolds.Add(hs);
                    }
                }

                plan.Segments.Add(segPlan);
                plan.TotalFrames += segPlan.Frames;
            }
            return plan;
        }

        private static AnimHoldSpec CreateHoldSpec(GlassTrack tr, int trackIdx, AnimFramePose ps,
            double baseK, double effPxPerPt, double realPxPerPtX, double realPxPerPtY,
            int vidX0, int vidY0, int vidCw, int vidCh)
        {
            double mPx = MarginPx(tr.Info.Params, baseK);
            double ang = ps.RotDeg * Math.PI / 180.0;
            double ca = Math.Abs(Math.Cos(ang)), sa = Math.Abs(Math.Sin(ang));
            double hxPx = (ps.W * 0.5 * ca + ps.H * 0.5 * sa) * realPxPerPtX + mPx;
            double hyPx = (ps.W * 0.5 * sa + ps.H * 0.5 * ca) * realPxPerPtY + mPx;
            double cxLocal = ps.Cx * realPxPerPtX - vidX0;
            double cyLocal = ps.Cy * realPxPerPtY - vidY0;

            int rx0 = Math.Max(0, (int)Math.Floor(cxLocal - hxPx));
            int ry0 = Math.Max(0, (int)Math.Floor(cyLocal - hyPx));
            int rx1 = Math.Min(vidCw, (int)Math.Ceiling(cxLocal + hxPx));
            int ry1 = Math.Min(vidCh, (int)Math.Ceiling(cyLocal + hyPx));
            int rw = rx1 - rx0, rh = ry1 - ry0;
            if (rw < 8 || rh < 8) return null;

            var card = BuildAnimFrameCard(tr, ps, baseK, effPxPerPt, realPxPerPtX, realPxPerPtY, vidX0 + rx0, vidY0 + ry0);
            return new AnimHoldSpec
            {
                TrackIndex = trackIdx,
                ZOrder = tr.ZOrder,
                PngPath = Path.Combine(WorkDir, "anim_hold_" + Guid.NewGuid().ToString("N") + ".png"),
                LeftPt = (vidX0 + rx0) / realPxPerPtX,
                TopPt = (vidY0 + ry0) / realPxPerPtY,
                WidthPt = rw / realPxPerPtX,
                HeightPt = rh / realPxPerPtY,
                CropX0 = rx0,
                CropY0 = ry0,
                CropW = rw,
                CropH = rh,
                CardDict = card
            };
        }

        private sealed class CapturedBgSprite
        {
            public NativeGlassEngine.BgraSurface Sprite;
            public double AnchorX, AnchorY;
        }

        /// <summary>
        /// 通过「透明参考框 + 形状」联合导出透明 PNG，实现 0.0px 精度（含阴影/边框/旋转/文字溢出与任意 Windows DPI 校准）提取底层动态背景精灵。
        /// </summary>
        private static List<CapturedBgSprite> CaptureBgSprites(
            dynamic slide, List<BgAnimTrack> bgTracks, double sw, double sh,
            double realPxPerPtX, double realPxPerPtY)
        {
            var result = new List<CapturedBgSprite>(bgTracks.Count);
            if (slide == null || bgTracks.Count == 0) return result;

            for (int i = 0; i < bgTracks.Count; i++)
            {
                var btr = bgTracks[i];
                CapturedBgSprite cap = null;
                dynamic refRect = null;
                string tmpPng = Path.Combine(WorkDir, "anim_bgsprite_" + Guid.NewGuid().ToString("N") + ".png");
                try
                {
                    // 构造包住当前形状（含旋转与阴影/描边 56pt 安全边距）及幻灯片区域的透明参考框
                    double ang = btr.BaseRotDeg * Math.PI / 180.0;
                    double ca = Math.Abs(Math.Cos(ang)), sa = Math.Abs(Math.Sin(ang));
                    double hx = btr.BaseW * 0.5 * ca + btr.BaseH * 0.5 * sa + 56.0;
                    double hy = btr.BaseW * 0.5 * sa + btr.BaseH * 0.5 * ca + 56.0;
                    double refL = Math.Min(0.0, btr.BaseCx - hx);
                    double refT = Math.Min(0.0, btr.BaseCy - hy);
                    double refR = Math.Max(sw, btr.BaseCx + hx);
                    double refB = Math.Max(sh, btr.BaseCy + hy);
                    double refW = Math.Max(16.0, refR - refL);
                    double refH = Math.Max(16.0, refB - refT);

                    refRect = slide.Shapes.AddShape(1, (float)refL, (float)refT, (float)refW, (float)refH);
                    try { refRect.Fill.Visible = -1; refRect.Fill.Transparency = 1.0f; } catch { }
                    try { refRect.Line.Visible = 0; } catch { }
                    try { refRect.Shadow.Visible = 0; } catch { }

                    int idxRef = FindShapeIndexById(slide, (int)refRect.Id);
                    int idxShape = FindShapeIndexById(slide, btr.ShapeId);

                    int scaleW = Math.Max(16, (int)Math.Round(refW * realPxPerPtX * 72.0 / 96.0));
                    int scaleH = Math.Max(16, (int)Math.Round(refH * realPxPerPtY * 72.0 / 96.0));
                    if (idxRef > 0 && idxShape > 0)
                    {
                        dynamic rng = slide.Shapes.Range(new int[] { idxRef, idxShape });
                        rng.Export(tmpPng, 2, scaleW, scaleH, 4);
                    }
                    else
                    {
                        dynamic rng = slide.Shapes.Range(new object[] { (string)refRect.Name, (string)btr.Shape.Name });
                        rng.Export(tmpPng, 2, scaleW, scaleH, 4);
                    }

                    if (File.Exists(tmpPng))
                    {
                        var fullSprite = NativeGlassEngine.BgraSurface.FromFile(tmpPng);
                        int expW = Math.Max(1, (int)Math.Round(refW * realPxPerPtX));
                        int expH = Math.Max(1, (int)Math.Round(refH * realPxPerPtY));
                        // 跨 Windows DPI 缩放（125%/150%/200%）自动校准到与 slide.Export 100% 一致的像素密度
                        if (Math.Abs(fullSprite.Width - expW) > 1 || Math.Abs(fullSprite.Height - expH) > 1)
                            fullSprite = fullSprite.ResizeBilinear(expW, expH);

                        int bx0, by0;
                        var trimmed = fullSprite.TrimTransparent(out bx0, out by0);
                        if (trimmed != null)
                        {
                            double spriteSlideX0 = refL * realPxPerPtX + bx0;
                            double spriteSlideY0 = refT * realPxPerPtY + by0;
                            cap = new CapturedBgSprite
                            {
                                Sprite = trimmed,
                                AnchorX = spriteSlideX0 - btr.BaseCx * realPxPerPtX,
                                AnchorY = spriteSlideY0 - btr.BaseCy * realPxPerPtY
                            };
                        }
                    }
                }
                catch (Exception ex)
                {
                    Log("capture bg sprite " + btr.ShapeId + ": " + ex.Message);
                }
                finally
                {
                    if (refRect != null) { try { refRect.Delete(); } catch { } }
                    try { if (File.Exists(tmpPng)) File.Delete(tmpPng); } catch { }
                }
                result.Add(cap);
            }
            return result;
        }

        private static int FindShapeIndexById(dynamic slide, int shapeId)
        {
            if (slide == null || shapeId == 0) return 0;
            try
            {
                dynamic shapes = slide.Shapes;
                int n = (int)shapes.Count;
                for (int i = n; i >= 1; i--)
                {
                    if ((int)shapes[i].Id == shapeId) return i;
                }
            }
            catch { }
            return 0;
        }

        private static double EaseAt(double t, string kind, double s)
        {
            if (s <= 0.001) return t;
            switch (kind)
            {
                case "in": return Math.Pow(t, 1 + 2 * s);
                case "out": return 1 - Math.Pow(1 - t, 1 + 2 * s);
                case "inout": return (1 - s) * t + s * (t * t * (3 - 2 * t));
                default: return t;
            }
        }

        /// <summary>逐段逐帧原生多卡联合渲染 + 零拷贝流式写 H.264（含末尾防抖缓冲帧 + 透明 PNG 接棒层渲染）。</summary>
        private static void RenderPlan(AnimPlan plan, CancellationToken ct, Action<int, int> onProgress)
        {
            int done = 0;
            int grandTotal = Math.Max(1, plan.TotalFrames);

            // 若有开场静态可见玻璃：先用第 0 段专属底图生成初态透明 PNG 接棒层
            if (plan.InitialHolds.Count > 0 && plan.Segments.Count > 0)
            {
                var bg0 = plan.Segments[0].BgCropSurface;
                foreach (var h in plan.InitialHolds)
                {
                    ct.ThrowIfCancellationRequested();
                    var crop = bg0.Crop(h.CropX0, h.CropY0, h.CropW, h.CropH);
                    if (crop != null)
                    {
                        byte[] png = NativeGlassEngine.RenderPng(crop, h.CardDict);
                        File.WriteAllBytes(h.PngPath, png);
                    }
                }
            }

            for (int s = 0; s < plan.Segments.Count; s++)
            {
                var seg = plan.Segments[s];
                var session = new NativeGlassEngine.Session(seg.BgCropSurface);
                int stride = seg.Cw * 4;
                int bitrate = Math.Max(2400000, seg.Cw * seg.Ch * 6);
                byte[] lastFrameBgra = null;

                using (var w = new Mp4Writer(seg.Mp4, seg.Cw, seg.Ch, seg.Fps, bitrate))
                {
                    for (int i = 0; i < seg.Frames; i++)
                    {
                        ct.ThrowIfCancellationRequested();
                        byte[] bgra = session.RenderCompositeOpaqueFrame(seg.FrameLayers[i]);
                        var pin = GCHandle.Alloc(bgra, GCHandleType.Pinned);
                        try { w.WriteFrame(pin.AddrOfPinnedObject(), stride); }
                        finally { pin.Free(); }
                        if (i == seg.Frames - 1 && seg.TailPadFrames > 0)
                        {
                            lastFrameBgra = (byte[])bgra.Clone();
                        }
                        done++;
                        if (onProgress != null) onProgress(done, grandTotal);
                    }
                    // 末尾多写 2 帧静止终态帧，吸收解码器启动抖动，确保透明 PNG 接棒与视频退场 0 闪烁
                    if (lastFrameBgra != null && seg.TailPadFrames > 0)
                    {
                        var pinPad = GCHandle.Alloc(lastFrameBgra, GCHandleType.Pinned);
                        try
                        {
                            for (int p = 0; p < seg.TailPadFrames; p++)
                                w.WriteFrame(pinPad.AddrOfPinnedObject(), stride);
                        }
                        finally { pinPad.Free(); }
                    }
                    w.Finish();
                }
                if (!File.Exists(seg.Mp4)) throw new Exception("视频没有生成：" + seg.Mp4);

                // 为本段结束时仍可见的玻璃生成紧贴终态的透明 PNG 接棒图（含本段并发底层精灵终态！）
                if (seg.EndHolds.Count > 0)
                {
                    NativeGlassEngine.BgraSurface endBgSurf = seg.BgCropSurface;
                    var lastLayers = seg.FrameLayers[seg.Frames - 1];
                    var onlySprites = new List<NativeGlassEngine.CompositeLayer>();
                    for (int li = 0; li < lastLayers.Count; li++)
                        if (lastLayers[li].IsSprite) onlySprites.Add(lastLayers[li]);
                    if (onlySprites.Count > 0)
                    {
                        byte[] spBg = session.RenderCompositeOpaqueFrame(onlySprites);
                        endBgSurf = new NativeGlassEngine.BgraSurface(seg.Cw, seg.Ch, (byte[])spBg.Clone());
                    }

                    foreach (var h in seg.EndHolds)
                    {
                        ct.ThrowIfCancellationRequested();
                        var crop = endBgSurf.Crop(h.CropX0, h.CropY0, h.CropW, h.CropH);
                        if (crop != null)
                        {
                            byte[] png = NativeGlassEngine.RenderPng(crop, h.CardDict);
                            File.WriteAllBytes(h.PngPath, png);
                        }
                    }
                }
            }
        }

        /// <summary>把临时视频与透明 PNG 接棒层贴回幻灯片，并精确同步到 MainSequence。</summary>
        private static void ApplyPlan(dynamic slide, AnimPlan plan, AnimSpec spec, bool silent, List<dynamic> oldVideos)
        {
            int maxGlassZ = 0, minZ = int.MaxValue;
            var involvedGlassIds = new HashSet<int>();
            foreach (var tr in plan.Tracks)
            {
                if (tr.GlassId > 0) involvedGlassIds.Add(tr.GlassId);
                if (tr.ZOrder > 0 && tr.ZOrder < minZ) minZ = tr.ZOrder;
                if (tr.ZOrder > maxGlassZ) maxGlassZ = tr.ZOrder;
            }
            if (oldVideos != null && oldVideos.Count > 0)
            {
                // 拆组保护：若旧组绑着其它本次未参与录制的玻璃，先把那些玻璃恢复可见并清空旧组 Tag
                var oldGroups = new HashSet<string>(StringComparer.Ordinal);
                foreach (var ov in oldVideos)
                {
                    try
                    {
                        string og = Convert.ToString(ov.Tags["LG_AnimGroupId"]);
                        if (!string.IsNullOrEmpty(og)) oldGroups.Add(og);
                    }
                    catch { }
                }
                if (oldGroups.Count > 0)
                {
                    try
                    {
                        dynamic shapes = slide.Shapes;
                        for (int i = 1; i <= (int)shapes.Count; i++)
                        {
                            dynamic s0 = shapes[i];
                            if (!IsGlass(s0)) continue;
                            int sid0 = 0; try { sid0 = (int)s0.Id; } catch { }
                            if (involvedGlassIds.Contains(sid0)) continue;
                            string sg = ""; try { sg = Convert.ToString(s0.Tags["LG_AnimGroupId"]); } catch { }
                            if (!string.IsNullOrEmpty(sg) && oldGroups.Contains(sg))
                            {
                                try { s0.Visible = -1; s0.Tags.Delete("LG_AnimVideoId"); s0.Tags.Delete("LG_AnimGroupId"); } catch { }
                            }
                        }
                    }
                    catch { }
                }
                try { int vz = ZOf(oldVideos[0]); if (vz > 0 && vz < minZ) minZ = vz; } catch { }
                foreach (var ov in oldVideos)
                {
                    try
                    {
                        string hpng = "";
                        try { hpng = Convert.ToString(ov.Tags["LG_HoldPng"]); } catch { }
                        ov.Delete();
                        CleanupOldWorkFile(hpng);
                    }
                    catch { }
                }
            }
            if (minZ == int.MaxValue) minZ = 0;
            int videoBaseZ = maxGlassZ > 0 ? maxGlassZ : minZ;

            string groupId = Guid.NewGuid().ToString("N").Substring(0, 10);
            var gidList = new List<string>();
            foreach (var tr in plan.Tracks) gidList.Add(tr.GlassId.ToString());
            string glassIdsCsv = string.Join(",", gidList.ToArray());
            string specJson = Json.Write(spec.ToDict());

            // 1. 插入初态透明 PNG 接棒层（开场本就静态可见的玻璃，位于原玻璃位置即视频正下方，绝不遮挡底图！）
            var initHoldShapes = new List<dynamic>();
            var allHoldShapes = new List<dynamic>();
            if (plan.IsPptTransient)
            {
                foreach (var h in plan.InitialHolds)
                {
                    if (!File.Exists(h.PngPath)) continue;
                    int hz = (h.TrackIndex >= 0 && h.TrackIndex < plan.Tracks.Count) ? ZOf(plan.Tracks[h.TrackIndex].GlassShape) : 0;
                    if (hz <= 0) hz = h.ZOrder > 0 ? h.ZOrder : minZ;
                    dynamic hp = InsertHoldPicture(slide, h, "LiquidGlassHold_0", groupId, plan.Tracks[0].GlassId, plan.Tracks[0].TargetId, glassIdsCsv, specJson, hz);
                    if (hp != null) { initHoldShapes.Add(hp); allHoldShapes.Add(hp); }
                }
            }

            // 2. 插入各段终态透明 PNG 接棒层（Z 序严格在视频正下方，交接期完全被不透明视频遮住，杜绝双层叠影闪一下！）
            var segEndHoldShapes = new List<List<dynamic>>(plan.Segments.Count);
            if (plan.IsPptTransient)
            {
                for (int s = 0; s < plan.Segments.Count; s++)
                {
                    var hsList = new List<dynamic>();
                    foreach (var h in plan.Segments[s].EndHolds)
                    {
                        if (!File.Exists(h.PngPath)) continue;
                        int hz = (h.TrackIndex >= 0 && h.TrackIndex < plan.Tracks.Count) ? ZOf(plan.Tracks[h.TrackIndex].GlassShape) : 0;
                        if (hz <= 0) hz = h.ZOrder > 0 ? h.ZOrder : minZ;
                        dynamic hp = InsertHoldPicture(slide, h, "LiquidGlassHold_" + (s + 1), groupId, plan.Tracks[0].GlassId, plan.Tracks[0].TargetId, glassIdsCsv, specJson, hz);
                        if (hp != null) { hsList.Add(hp); allHoldShapes.Add(hp); }
                    }
                    segEndHoldShapes.Add(hsList);
                }
            }

            // 实时计算所有接棒层的最高 Z 序，确保临时视频严格落在「全部接棒层之上、原玻璃与目标文字层之下」！
            int maxHoldZ = 0;
            foreach (var hp in allHoldShapes)
            {
                int hz = ZOf(hp);
                if (hz > maxHoldZ) maxHoldZ = hz;
            }
            if (maxHoldZ > 0) videoBaseZ = maxHoldZ + 1;
            else
            {
                int curMaxG = 0;
                foreach (var tr in plan.Tracks) { int gz = ZOf(tr.GlassShape); if (gz > curMaxG) curMaxG = gz; }
                if (curMaxG > 0) videoBaseZ = curMaxG;
            }

            // 3. 插入 1 段或多段临时视频（Z 序严格高于所有接棒层、但低于目标文字层！）
            var insertedVideos = new List<dynamic>();
            int firstVideoId = 0;
            for (int s = 0; s < plan.Segments.Count; s++)
            {
                var seg = plan.Segments[s];
                dynamic video = slide.Shapes.AddMediaObject2(seg.Mp4, 0, -1, seg.Vx, seg.Vy, seg.Vw, seg.Vh);
                try { video.Name = plan.Segments.Count > 1 ? ("LiquidGlassAnim_" + (s + 1)) : "LiquidGlassAnim"; } catch { }
                // 切勿触碰旧 API video.AnimationSettings.PlaySettings.PlayOnEntry 或 EffectInformation.PlaySettings.HideWhileNotPlaying！
                // 它们都会触发 PowerPoint 将现代 TimeLine.MainSequence 降级清空。
                try { if (videoBaseZ > 0) SetZ(video, videoBaseZ + s); } catch { }

                int vid = 0; try { vid = (int)video.Id; } catch { }
                if (s == 0) firstVideoId = vid;

                try
                {
                    video.Tags.Add("LG_Kind", "anim");
                    video.Tags.Add("LG_AnimGroupId", groupId);
                    video.Tags.Add("LG_AnimGlassId", plan.Tracks[0].GlassId.ToString());
                    video.Tags.Add("LG_AnimTargetId", plan.Tracks[0].TargetId.ToString());
                    video.Tags.Add("LG_AnimGlassIds", glassIdsCsv);
                    video.Tags.Add("LG_AnimSpec", specJson);
                }
                catch { }

                insertedVideos.Add(video);
            }

            // 4. 同步到 PowerPoint 原生 MainSequence：
            //    - PPT 模式：临时视频到点现身播放 -> 播完立刻透明 PNG 接棒 + 临时视频退场！
            //    - 快速模式：复用原生 MediaPlay(83) 设为 WithPrevious 自动播放（绝不多出一次点击）！
            if (plan.IsPptTransient)
            {
                SyncTransientTimeline(slide, insertedVideos, initHoldShapes, segEndHoldShapes, plan, spec.KeepOriginal);
            }
            else if (insertedVideos.Count > 0)
            {
                try
                {
                    dynamic seq = slide.TimeLine.MainSequence;
                    int vid0 = (int)insertedVideos[0].Id;
                    dynamic playEf = FindMediaPlayEffectByShapeId(seq, vid0);
                    if (playEf == null) playEf = seq.AddEffect(insertedVideos[0], 83, 0, 2);
                    try { playEf.Timing.TriggerType = 2; } catch { }
                }
                catch { }
            }

            // 5. 隐藏或清理参与录制的全部原玻璃
            foreach (var tr in plan.Tracks)
            {
                if (spec.KeepOriginal)
                {
                    try
                    {
                        tr.GlassShape.Visible = 0;
                        tr.GlassShape.Tags.Add("LG_AnimVideoId", firstVideoId.ToString());
                        tr.GlassShape.Tags.Add("LG_AnimGroupId", groupId);
                        tr.GlassShape.Tags.Add("LG_AnimSpec", specJson);
                    }
                    catch { }
                }
                else
                {
                    if (tr.TargetShape != null)
                    {
                        try { tr.TargetShape.Tags.Delete("LG_Applied"); } catch { }
                        try { tr.TargetShape.Tags.Delete("LG_Fill"); } catch { }
                        try { tr.TargetShape.Tags.Delete("LG_OwnerKey"); } catch { }
                        try { tr.TargetShape.Tags.Delete("LG_Params"); } catch { }
                    }
                    try { tr.GlassShape.Delete(); } catch { }
                }
            }

            if (insertedVideos.Count > 0) { try { insertedVideos[0].Select(); } catch { } }
            NotifyPaneReload();

            Log("record ok mode=" + spec.Mode + " segs=" + plan.Segments.Count + " tracks=" + plan.Tracks.Count
                + " holds=" + (initHoldShapes.Count + CountNested(segEndHoldShapes))
                + " frames=" + plan.TotalFrames + " size=" + plan.MaxW + "x" + plan.MaxH);
            if (silent) return;

            string extra = plan.Segments.Count > 1
                ? ("已按动画窗格拆成 " + plan.Segments.Count + " 段临时衔接视频，每段到点现身播放、播完立刻退场（保留玻璃的段自动由透明静态玻璃接棒），绝不遮挡其他底图动画。")
                : (plan.IsPptTransient ? "已采用「临时衔接视频 + 透明终态接棒」模式：动画播放完视频自动退场，不留矩形遮挡。" : "");
            if (plan.BgTrackCount > 0)
            {
                string bgNote = "同点击并发的 " + plan.BgTrackCount + " 个底层动态元素已逐帧合成进玻璃折射。";
                extra = string.IsNullOrEmpty(extra) ? bgNote : (extra + "\r\n" + bgNote);
            }
            Msg("动画视频已做好（共 " + plan.TotalFrames + " 帧）。" + (string.IsNullOrEmpty(extra) ? "" : "\r\n" + extra) + "\r\n\r\n"
                + (spec.KeepOriginal ? "原来的玻璃已自动藏起来；如果删掉视频，原玻璃会自动恢复显示并清理接棒图。" : "原来的玻璃已删掉。")
                + "\r\n改了参数或 PPT 动画后，选中视频点右侧面板底部「更新视频」即可一键替换。");
        }

        private static dynamic InsertHoldPicture(dynamic slide, AnimHoldSpec h, string name,
            string groupId, int glassId, int targetId, string glassIdsCsv, string specJson, int targetZ)
        {
            try
            {
                dynamic pic = slide.Shapes.AddPicture(h.PngPath, 0, -1, (float)h.LeftPt, (float)h.TopPt, (float)h.WidthPt, (float)h.HeightPt);
                try { pic.Name = name; } catch { }
                try { if (targetZ > 0) SetZ(pic, targetZ); } catch { }
                try
                {
                    pic.Tags.Add("LG_Kind", "anim_hold");
                    pic.Tags.Add("LG_AnimGroupId", groupId);
                    pic.Tags.Add("LG_AnimGlassId", glassId.ToString());
                    pic.Tags.Add("LG_AnimTargetId", targetId.ToString());
                    pic.Tags.Add("LG_AnimGlassIds", glassIdsCsv);
                    pic.Tags.Add("LG_AnimSpec", specJson);
                    pic.Tags.Add("LG_HoldPng", h.PngPath);
                }
                catch { }
                return pic;
            }
            catch (Exception ex)
            {
                Log("insert anim hold: " + ex.Message);
                return null;
            }
        }

        private static int CountNested(List<List<dynamic>> lists)
        {
            int c = 0;
            foreach (var l in lists) if (l != null) c += l.Count;
            return c;
        }

        /// <summary>
        /// 临时衔接视频 + 透明 PNG 无缝接棒时间线编排（100% 纯现代 MainSequence，零 PlaySettings 破坏，全 WithPrevious 绝不劫持兄弟动画）：
        /// - 启动瞬间（tStart）：临时视频 Appear + MediaPlay，20ms 后藏掉上一轮静态透明接棒图；
        /// - 播完瞬间（tEnd）：在视频正下方先让终态透明 PNG 接棒图 Appear（若退出则无），30ms 后临时视频立刻 Exit Appear 退场！
        /// </summary>
        private static void SyncTransientTimeline(dynamic slide, List<dynamic> videos,
            List<dynamic> initHolds, List<List<dynamic>> segEndHolds, AnimPlan plan, bool keepOriginal)
        {
            if (slide == null || videos == null || videos.Count == 0) return;
            try
            {
                dynamic seq = slide.TimeLine.MainSequence;
                var activeHolds = new List<dynamic>(initHolds);

                for (int s = 0; s < videos.Count; s++)
                {
                    dynamic vid = videos[s];
                    int vidId = (int)vid.Id;
                    var segPlan = plan.Segments[s];
                    var srcSeg = segPlan.SourceSegment;
                    if (srcSeg == null) continue;

                    dynamic playEf = FindMediaPlayEffectByShapeId(seq, vidId);
                    if (playEf == null)
                    {
                        try { playEf = seq.AddEffect(vid, 83, 0, 2); } catch { }
                    }
                    if (playEf == null) continue;

                    int anchorIdx = FindSequenceIndex(seq, srcSeg.FirstComEffect);
                    // 原玻璃在录制后无论是否保留（keepOriginal=true 时会被 Visible=0 隐藏，false 时被 Delete），
                    // PowerPoint 动画窗格与放映视图都会跳过隐藏/已删形状的动画；
                    // 若锚点挂在原玻璃或已隐藏形状上，视频首节点必须继承原段 TriggerType（单击/同时/之后），
                    // 否则所有多段视频都会退化为 WithPrevious 并挤在最前面一起播放。
                    bool anchorInactive = srcSeg.AnchorBelongsToDeletedGlass || IsEffectShapeHidden(srcSeg.FirstComEffect);
                    int firstTrig = (anchorIdx <= 0 || anchorInactive) ? srcSeg.TriggerType : 2;
                    float tStart = (float)Math.Max(0.0, srcSeg.VideoDelay);
                    float tEnd = (float)Math.Max(0.04, tStart + segPlan.ActualContentDuration);
                    // 视频末尾含 0.25s 静止终态帧缓冲：在 tEnd+0.04s 先让位于视频正下方的透明接棒图就位（完全被不透明视频遮住），
                    // 再在 tEnd+0.12s 退场视频（既留足解码冷启动余量，又远早于视频流尾 0.25s，绝不回卷闪首帧也绝不双层叠影！）
                    float tHoldShow = tEnd + 0.04f;
                    float tVidExit = tEnd + 0.12f;

                    // 收集本段要紧跟在锚点后面依次插入的全部现代 Effect（先建好并设对 TriggerType/Delay，再按序 MoveTo！）
                    var chain = new List<dynamic>();

                    // 1. 临时视频到点现身 (Appear)
                    dynamic appearVid = seq.AddEffect(vid, 1, 0, firstTrig);
                    SetTriggerAndDelay(appearVid, firstTrig, tStart);
                    chain.Add(appearVid);

                    // 2. 临时视频立刻开播 (MediaPlay)
                    SetTriggerAndDelay(playEf, 2, tStart);
                    chain.Add(playEf);

                    // 3. 晚 30ms 隐藏上一轮仍在场上的透明静态接棒图（视频在其正上方，零闪黑交接）
                    foreach (var oldHold in activeHolds)
                    {
                        dynamic hideHold = seq.AddEffect(oldHold, 1, 0, 2);
                        try { hideHold.Exit = -1; } catch { }
                        SetTriggerAndDelay(hideHold, 2, tStart + 0.03f);
                        chain.Add(hideHold);
                    }

                    // 4. 播完缓冲窗口内：若本段结束时仍有可见玻璃，在视频正下方先让终态透明 PNG 接棒图 Appear 就位
                    var nextHolds = (s < segEndHolds.Count && segEndHolds[s] != null) ? segEndHolds[s] : new List<dynamic>();
                    foreach (var newHold in nextHolds)
                    {
                        dynamic showHold = seq.AddEffect(newHold, 1, 0, 2);
                        SetTriggerAndDelay(showHold, 2, tHoldShow);
                        chain.Add(showHold);
                    }

                    // 5. 接棒图稳妥就位后临时视频 Exit Appear 退场（大矩形不透明视频撤离页面，绝不遮挡后续底层动画！）
                    dynamic exitVid = seq.AddEffect(vid, 1, 0, 2);
                    try { exitVid.Exit = -1; } catch { }
                    SetTriggerAndDelay(exitVid, 2, tVidExit);
                    chain.Add(exitVid);

                    // 若存在锚点，依次精准 MoveTo 到锚点后面（实时查 .Index，免疫前移/后移偏差）
                    if (anchorIdx > 0)
                    {
                        int curPos = anchorIdx;
                        for (int k = 0; k < chain.Count; k++)
                        {
                            dynamic efNode = chain[k];
                            int targetPos = Math.Min((int)seq.Count, curPos + 1);
                            try { efNode.MoveTo(targetPos); } catch (Exception ex) { Log("moveTo err: " + ex.Message); }
                            // MoveTo 后再次固化 TriggerType 与 Delay（防止跨组移动被 PPT 自动改写触发类型）
                            SetTriggerAndDelay(efNode, k == 0 ? firstTrig : 2,
                                k <= 1 ? tStart : (k < 2 + activeHolds.Count ? (tStart + 0.03f) : (k < chain.Count - 1 ? tHoldShow : tVidExit)));
                            int nowIdx = FindSequenceIndex(seq, efNode);
                            if (nowIdx > 0) curPos = nowIdx;
                        }
                    }

                    activeHolds = nextHolds;
                }
            }
            catch (Exception ex) { Log("sync transient timeline: " + ex.Message); }
        }

        private static bool IsEffectShapeHidden(dynamic ef)
        {
            if (ef == null) return false;
            try { return (int)ef.Shape.Visible == 0; }
            catch { return false; }
        }

        private static void SetTriggerAndDelay(dynamic ef, int triggerType, float delaySec)
        {
            try { ef.Timing.TriggerType = triggerType; } catch { }
            try { ef.Timing.TriggerDelayTime = delaySec; } catch { }
        }

        private static dynamic FindMediaPlayEffectByShapeId(dynamic seq, int shapeId)
        {
            try
            {
                for (int i = (int)seq.Count; i >= 1; i--)
                {
                    dynamic ef = seq.Item(i);
                    if ((int)ef.Shape.Id != shapeId) continue;
                    int et = 0; try { et = (int)ef.EffectType; } catch { }
                    if (et == 83) return ef;
                }
            }
            catch { }
            return null;
        }

        private static int FindSequenceIndex(dynamic seq, dynamic targetEffect)
        {
            if (seq == null || targetEffect == null) return 0;
            try
            {
                int idx = (int)targetEffect.Index;
                if (idx >= 1 && idx <= (int)seq.Count) return idx;
            }
            catch { }
            return 0;
        }

        /* ---------------- 进度窗口 + 后台线程 ---------------- */

        private class OwnerWindow : System.Windows.Forms.IWin32Window
        {
            public IntPtr Handle { get; set; }
        }

        private static bool RunWithProgress(AnimPlan plan, Action<CancellationToken, Action<int, int>> work)
        {
            Exception err = null;
            bool cancelled = false;
            using (var cts = new CancellationTokenSource())
            using (var f = new AnimProgress(plan.TotalFrames, plan.MaxW, plan.MaxH, () => { try { cts.Cancel(); } catch { } }))
            {
                f.Shown += delegate
                {
                    var th = new Thread(delegate ()
                    {
                        try
                        {
                            work(cts.Token, (cur, tot) =>
                            {
                                try
                                {
                                    if (!f.IsDisposed && f.IsHandleCreated)
                                        f.BeginInvoke(new Action(() => f.UpdateProgress(cur, tot)));
                                }
                                catch { }
                            });
                        }
                        catch (OperationCanceledException) { cancelled = true; }
                        catch (Exception ex) { err = ex; Log("record " + ex); }
                        finally
                        {
                            try { if (!f.IsDisposed && f.IsHandleCreated) f.BeginInvoke(new Action(f.Close)); } catch { }
                        }
                    });
                    th.IsBackground = true;
                    th.Start();
                };
                var owner = new OwnerWindow { Handle = PaneForm.PptHwnd() };
                if (owner.Handle != IntPtr.Zero) f.ShowDialog(owner);
                else f.ShowDialog();
            }
            if (cancelled) return false;
            if (err != null) throw new Exception(err.Message, err);
            return true;
        }

        /* ---------------- 诊断 & 测试入口（无对话框、无提示框） ---------------- */

        public string MfDiag()
        {
            try
            {
                int hr1 = LiquidGlass.Media.Mf.MFStartup(LiquidGlass.Media.Mf.MF_VERSION, 0);
                string tmp = Path.Combine(Path.GetTempPath(), "mfdiag_" + Guid.NewGuid().ToString("N") + ".mp4");
                LiquidGlass.Media.IMFSinkWriter w;
                int hr2 = LiquidGlass.Media.Mf.MFCreateSinkWriterFromURL(tmp, IntPtr.Zero, IntPtr.Zero, out w);
                try { if (w != null) Marshal.ReleaseComObject(w); } catch { }
                try { File.Delete(tmp); } catch { }
                return "startup=0x" + hr1.ToString("X8") + " sink=0x" + hr2.ToString("X8");
            }
            catch (Exception ex) { return "EX " + ex.Message; }
        }

        public string RecordAnimWithApp(object app, string move, double distPct, double rotDeg,
                                        double dur, string ease, double easeStrength, bool keep)
        {
            _app = app;
            Busy = true;
            AnimPlan plan = null;
            bool ok = false;
            try
            {
                dynamic slide = CurrentSlide();
                if (slide == null) return "ERR 没有幻灯片";
                dynamic glass = FirstSelectedGlass();
                if (glass == null) return "ERR 没有选中玻璃";
                dynamic pres = _app.ActivePresentation;
                double sw = (double)pres.PageSetup.SlideWidth;
                double sh = (double)pres.PageSetup.SlideHeight;

                var spec = new AnimSpec
                {
                    Mode = "quick",
                    Move = string.IsNullOrEmpty(move) ? "right" : move,
                    DistPct = distPct, RotDeg = rotDeg, Dur = dur,
                    Ease = string.IsNullOrEmpty(ease) ? "linear" : ease,
                    EaseStrength = easeStrength, KeepOriginal = keep
                };
                var oldVideos = FindAnimVideosOfGlasses(slide, new List<dynamic> { glass });
                plan = BuildPlan(slide, glass, spec, sw, sh, oldVideos);
                RenderPlan(plan, CancellationToken.None, null);
                ApplyPlan(slide, plan, spec, true, oldVideos);
                ok = true;
                var s0 = plan.Segments[0];
                return "ok frames=" + s0.Frames + " px=" + s0.Cw + "x" + s0.Ch
                       + " pt=" + s0.Vw.ToString("0.0") + "x" + s0.Vh.ToString("0.0")
                       + " file=" + s0.Mp4;
            }
            catch (Exception ex)
            {
                Log("record test " + ex);
                return "ERR " + ex.Message;
            }
            finally
            {
                CleanupPlanFiles(plan, deleteMp4: !ok);
                Busy = false;
            }
        }

        /// <summary>测试入口：按当前页最新动画窗格更新并清理无用旧视频。</summary>
        public string UpdateSlideAnimWithApp(object app)
        {
            _app = app;
            Busy = true;
            try
            {
                dynamic slide = CurrentSlide();
                if (slide == null) return "ERR 没有幻灯片";
                dynamic pres = _app.ActivePresentation;
                double sw = (double)pres.PageSetup.SlideWidth;
                double sh = (double)pres.PageSetup.SlideHeight;
                var oldAll = FindAllSlideAnimArtifacts(slide);
                if (oldAll.Count == 0) return "NO_VIDEOS";
                var allGlasses = AllGlassesIncludingAnimHidden(slide);
                var allCh = allGlasses.Count > 0 ? PptAnimReader.ReadChoreography(slide, allGlasses, sw, sh) : null;
                if (allCh == null || !allCh.HasAnimations)
                {
                    int del, res;
                    DeleteSlideAnimVideosCore(slide, out del, out res);
                    return "CLEANED del=" + del + " res=" + res;
                }
                var spec = new AnimSpec
                {
                    Mode = "ppt",
                    ScopeAll = true,
                    Fps = 20,
                    Dur = Math.Max(0.1, allCh.TotalDuration),
                    KeepOriginal = true,
                    Choreography = allCh
                };
                AnimPlan plan = null;
                bool ok = false;
                try
                {
                    plan = BuildPlan(slide, allCh.Tracks[0].GlassShape, spec, sw, sh, oldAll);
                    RenderPlan(plan, CancellationToken.None, null);
                    ApplyPlan(slide, plan, spec, true, oldAll);
                    ok = true;
                }
                finally { CleanupPlanFiles(plan, deleteMp4: !ok); }
                return "OK segs=" + allCh.Segments.Count + " tracks=" + allCh.Tracks.Count + " oldRemoved=" + oldAll.Count;
            }
            catch (Exception ex) { return "ERR " + ex.Message; }
            finally { Busy = false; }
        }

        /// <summary>测试入口：删除当前页全部动画视频并恢复原玻璃显示。</summary>
        public string DeleteSlideAnimWithApp(object app)
        {
            _app = app;
            Busy = true;
            try
            {
                dynamic slide = CurrentSlide();
                if (slide == null) return "ERR 没有幻灯片";
                int del, res;
                DeleteSlideAnimVideosCore(slide, out del, out res);
                return "OK del=" + del + " res=" + res;
            }
            catch (Exception ex) { return "ERR " + ex.Message; }
            finally { Busy = false; }
        }

        /// <summary>高级动画测试入口：scopeAll=true 按本页动画窗格全局顺序录制全部带动画玻璃；false 只录当前选中玻璃。</summary>
        public string RecordPptAnimWithApp(object app, int fps, bool keep, bool scopeAll = false)
        {
            _app = app;
            Busy = true;
            AnimPlan plan = null;
            bool ok = false;
            try
            {
                dynamic slide = CurrentSlide();
                if (slide == null) return "ERR 没有幻灯片";
                dynamic pres = _app.ActivePresentation;
                double sw = (double)pres.PageSetup.SlideWidth;
                double sh = (double)pres.PageSetup.SlideHeight;

                List<dynamic> glasses = scopeAll ? AllGlassesIncludingAnimHidden(slide) : TargetGlasses();
                if (glasses.Count == 0)
                {
                    dynamic g = FirstSelectedGlass();
                    if (g != null) glasses.Add(g);
                }
                if (glasses.Count == 0) return "ERR 没有选中玻璃";

                var ch = PptAnimReader.ReadChoreography(slide, glasses, sw, sh);
                if (!ch.HasAnimations) return "ERR 未检测到 PowerPoint 动画";

                var spec = new AnimSpec
                {
                    Mode = "ppt",
                    ScopeAll = scopeAll,
                    Fps = fps > 0 ? fps : 30,
                    Dur = Math.Max(0.1, ch.TotalDuration),
                    KeepOriginal = keep,
                    Choreography = ch
                };
                var oldVideos = FindAnimVideosOfGlasses(slide, glasses);
                plan = BuildPlan(slide, glasses[0], spec, sw, sh, oldVideos);
                RenderPlan(plan, CancellationToken.None, null);
                ApplyPlan(slide, plan, spec, true, oldVideos);
                ok = true;
                var s0 = plan.Segments[0];
                return "ok tracks=" + ch.Tracks.Count + " bgTracks=" + ch.BgTracks.Count + " segs=" + ch.Segments.Count
                       + " effects=" + ch.TotalEffects + " bgEffects=" + ch.TotalBgEffects
                       + " firstAppear=" + (ch.FirstSegmentNeedsAppear ? "1" : "0")
                       + " dur=" + ch.TotalDuration.ToString("0.00") + " frames=" + plan.TotalFrames
                       + " px=" + s0.Cw + "x" + s0.Ch + " pt=" + s0.Vw.ToString("0.0") + "x" + s0.Vh.ToString("0.0")
                       + " file=" + s0.Mp4;
            }
            catch (Exception ex)
            {
                Log("record ppt test " + ex);
                return "ERR " + ex.Message;
            }
            finally
            {
                CleanupPlanFiles(plan, deleteMp4: !ok);
                Busy = false;
            }
        }
    }
}
