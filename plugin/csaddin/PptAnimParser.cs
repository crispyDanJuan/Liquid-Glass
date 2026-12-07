using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace LiquidGlassAddin
{
    /// <summary>动画某一帧单块玻璃的完整姿态与光学强调状态。</summary>
    internal struct AnimFramePose
    {
        public double Cx, Cy;
        public double W, H;
        public double RotDeg;
        public double Opacity;

        // 强调动画专用底层光学调制（默认全 0 / SpecMul=1，零静态开销）
        public double BgDarken;        // 0..1 压暗玻璃底（加深）
        public double BgLighten;       // 0..1 提亮玻璃底（变淡 / 脉冲）
        public double Desaturate;      // 0..1 玻璃底去色成黑白（去饱和）
        public double TintBoost;       // 0..0.75 额外叠加玻璃底色浓度（颜色脉冲/变色/补色）
        public bool HasTintOverride;
        public double TintR, TintG, TintB;
        public double SpecMul;         // 边缘亮光倍率（脉冲/闪烁时增强）

        public static AnimFramePose CreateBase(double cx, double cy, double w, double h, double rotDeg, double opacity = 1.0)
        {
            return new AnimFramePose
            {
                Cx = cx, Cy = cy, W = w, H = h, RotDeg = rotDeg, Opacity = opacity,
                SpecMul = 1.0
            };
        }
    }

    /// <summary>参与全局动画编排的一块液态玻璃轨道（纯数据 + UI 线程短暂持有的 COM 引用）。</summary>
    internal sealed class GlassTrack
    {
        public dynamic GlassShape;
        public dynamic TargetShape;
        public Connect.GlassInfo Info;
        public int GlassId;
        public int TargetId;
        public int ZOrder;
        public string DisplayName;
        public bool TargetHasText;
        public double BaseCx, BaseCy, BaseW, BaseH, BaseRotDeg;
        public double[] OrigFillRgb;   // 目标形状原本底色（若无则为 null），用于强调动画底色联动
    }

    /// <summary>位于液态玻璃下方、且本身带有 PPT 动画的底层背景形状轨道（用于逐帧动态底图合成）。</summary>
    internal sealed class BgAnimTrack
    {
        public dynamic Shape;
        public int ShapeId;
        public int ZOrder;
        public string DisplayName;
        public double BaseCx, BaseCy, BaseW, BaseH, BaseRotDeg;
        public double[] OrigFillRgb;
    }

    /// <summary>全局时间轴中的一个动画事件（明确绑定到具体哪一块玻璃轨道，或哪一个底层动态背景轨道）。</summary>
    internal sealed class ScheduledEffect
    {
        public bool IsBg;              // false=液态玻璃轨道, true=底层动态背景轨道
        public int TrackIndex;
        public string TrackLabel;
        public PptEffectData Effect;
        public dynamic ComEffect;      // 原始 COM Effect 引用，用于无偏移精确定位 MainSequence 顺序
    }

    /// <summary>
    /// 一个独立的触发段落（Segment）：
    /// 段落内所有「与上一动画同时 / 上一动画之后」的玻璃与同段并发简单底层元素共享同一条绝对时间轴并联合渲染，
    /// 段落间按真实 PowerPoint 点击节奏由临时视频 + 透明静态接棒图无缝接力，每段按前序完结态原生拍底。
    /// </summary>
    internal sealed class ChoreoSegment
    {
        public int SegmentIndex;
        public int TriggerType = 1;       // 1=单击, 2=与上一动画同时, 3=上一动画之后
        public double FirstDelay;         // 保留兼容（等同于 VideoDelay）
        public double VideoDelay;         // 视频相对 FirstComEffect 所在并行组起点的精确启动延时
        public dynamic FirstComEffect;    // 该段锚点 COM Effect 引用（实时查 .Index 免疫偏移）
        public bool FirstIsTargetAnim;
        public bool AnchorBelongsToDeletedGlass; // 当锚点本身在原玻璃上且不保留原玻璃时，视频首节点继承 TriggerType
        public double Duration;
        public bool HasGlassEvents;
        public bool HasBgEvents;
        public bool KeepEndVisible;       // 本段结束时是否仍有任意玻璃可见（决定是否需要透明 PNG 接棒）
        public readonly HashSet<int> PreHiddenShapeIds = new HashSet<int>(); // 本段开始前未进场/已退场的底层非玻璃形状
        public readonly List<ScheduledEffect> Events = new List<ScheduledEffect>();

        /// <summary>本段开始前各玻璃轨道的初始姿态（第 0 段按首动画是否进入决定；后续段无缝继承上一段终点）。</summary>
        public AnimFramePose[] InitialPoses;
        /// <summary>本段结束后各玻璃轨道的终点姿态（供下一段继承与生成透明接棒图）。</summary>
        public AnimFramePose[] EndPoses;
        /// <summary>本段开始前各同段并发底层动态背景轨道的初始姿态。</summary>
        public AnimFramePose[] BgInitialPoses;
        /// <summary>本段结束后各同段并发底层动态背景轨道的终点姿态。</summary>
        public AnimFramePose[] BgEndPoses;
    }

    /// <summary>整页或多块液态玻璃的全局 PowerPoint 动画编排（支持按段前序终态拍底 + 临时视频 + 透明接棒）。</summary>
    internal sealed class SlideChoreography
    {
        public readonly List<GlassTrack> Tracks = new List<GlassTrack>();
        public readonly List<BgAnimTrack> BgTracks = new List<BgAnimTrack>();
        public readonly List<ChoreoSegment> Segments = new List<ChoreoSegment>();
        public int TotalEffects;
        public int TotalBgEffects;
        public double TotalDuration;
        /// <summary>首个视频段开始前是否应先隐藏（临时衔接架构下所有视频段都在开播前隐藏、播完即退场）。</summary>
        public bool FirstSegmentNeedsAppear = true;

        public bool HasAnimations { get { return (TotalEffects > 0 || TotalBgEffects > 0) && Segments.Count > 0; } }

        public string BuildSummary()
        {
            if (!HasAnimations) return "未检测到 PowerPoint 动画";
            var sb = new StringBuilder();
            bool multiTrack = Tracks.Count > 1 || BgTracks.Count > 0;
            bool multiSeg = Segments.Count > 1;
            int clickNo = 0;

            for (int s = 0; s < Segments.Count; s++)
            {
                var seg = Segments[s];
                if (seg.TriggerType == 1) clickNo++;
                if (multiSeg)
                {
                    string segHead = seg.TriggerType == 2
                        ? "自动同时开始"
                        : (seg.TriggerType == 3 ? "自动接续播放" : ("第 " + Math.Max(1, clickNo) + " 次点击"));
                    sb.AppendFormat("【{0} · 共 {1:0.##} 秒】\r\n", segHead, seg.Duration);
                }
                for (int i = 0; i < seg.Events.Count; i++)
                {
                    var ev = seg.Events[i];
                    var e = ev.Effect;
                    string trig = e.TriggerType == 2 ? "同时开始" : (e.TriggerType == 3 ? "接在后面" : "点击开始");
                    string prefix = ev.IsBg
                        ? ("[底图:" + ev.TrackLabel + "] ")
                        : (multiTrack ? ("[" + ev.TrackLabel + "] ") : "");
                    sb.AppendFormat("{0}. {1}{2}（{3}，{4:0.##} 秒", i + 1, prefix, e.FriendlyName, e.KindLabel, e.Duration);
                    if (e.Delay > 0.001) sb.AppendFormat("，延迟 {0:0.##} 秒", e.Delay);
                    if (i > 0 || !multiSeg) sb.Append("，" + trig);
                    sb.AppendLine("）");
                }
            }
            return sb.ToString().TrimEnd();
        }

        /// <summary>计算第 segIndex 段在 localTimeSec 时刻，所有玻璃轨道的精确姿态。</summary>
        public AnimFramePose[] EvaluateSegment(int segIndex, double localTimeSec, double slideW, double slideH)
        {
            return EvaluateGlassForSegment(Segments[segIndex], localTimeSec, slideW, slideH);
        }

        internal AnimFramePose[] EvaluateGlassForSegment(ChoreoSegment seg, double localTimeSec, double slideW, double slideH)
        {
            int n = Tracks.Count;
            var poses = new AnimFramePose[n];
            for (int t = 0; t < n; t++)
            {
                poses[t] = seg.InitialPoses[t];
                poses[t].SpecMul = seg.InitialPoses[t].SpecMul > 0.01 ? seg.InitialPoses[t].SpecMul : 1.0;
            }

            for (int t = 0; t < n; t++)
            {
                var tr = Tracks[t];
                var pose = poses[t];
                bool revealed = pose.Opacity > 0.001;
                double baseW = Math.Max(1.0, tr.BaseW), baseH = Math.Max(1.0, tr.BaseH);
                for (int eIdx = 0; eIdx < seg.Events.Count; eIdx++)
                {
                    var ev = seg.Events[eIdx];
                    if (ev.IsBg || ev.TrackIndex != t) continue;
                    ApplyEffectAtTime(ref pose, ref revealed, ev.Effect, localTimeSec, tr.BaseRotDeg, baseW, baseH, tr.OrigFillRgb, slideW, slideH);
                }
                poses[t] = pose;
            }
            return poses;
        }

        /// <summary>计算第 segIndex 段在 localTimeSec 时刻，所有同段并发底层动态背景轨道的精确姿态。</summary>
        public AnimFramePose[] EvaluateBgSegment(int segIndex, double localTimeSec, double slideW, double slideH)
        {
            return EvaluateBgForSegment(Segments[segIndex], BgTracks, localTimeSec, slideW, slideH);
        }

        internal static AnimFramePose[] EvaluateBgForSegment(ChoreoSegment seg, List<BgAnimTrack> bgTracks, double localTimeSec, double slideW, double slideH)
        {
            int n = bgTracks.Count;
            var poses = new AnimFramePose[n];
            if (n == 0 || seg.BgInitialPoses == null) return poses;

            for (int t = 0; t < n; t++)
            {
                poses[t] = seg.BgInitialPoses[t];
                poses[t].SpecMul = seg.BgInitialPoses[t].SpecMul > 0.01 ? seg.BgInitialPoses[t].SpecMul : 1.0;
            }

            for (int t = 0; t < n; t++)
            {
                var tr = bgTracks[t];
                var pose = poses[t];
                bool revealed = pose.Opacity > 0.001;
                double baseW = Math.Max(1.0, tr.BaseW), baseH = Math.Max(1.0, tr.BaseH);
                for (int eIdx = 0; eIdx < seg.Events.Count; eIdx++)
                {
                    var ev = seg.Events[eIdx];
                    if (!ev.IsBg || ev.TrackIndex != t) continue;
                    ApplyEffectAtTime(ref pose, ref revealed, ev.Effect, localTimeSec, tr.BaseRotDeg, baseW, baseH, tr.OrigFillRgb, slideW, slideH);
                }
                poses[t] = pose;
            }
            return poses;
        }

        internal static void ApplyEffectAtTime(ref AnimFramePose pose, ref bool revealed, PptEffectData ef, double timeSec,
            double baseRotDeg, double origW, double origH, double[] origFillRgb, double slideW, double slideH)
        {
            double rel = timeSec - ef.StartTime;
            if (rel < -1e-6) return;

            double singleDur = Math.Max(0.001, ef.Duration);
            double cycleDur = ef.AutoReverse ? singleDur * 2.0 : singleDur;
            int reps = Math.Max(1, ef.RepeatCount);
            double totalEfDur = cycleDur * reps;

            bool finished = rel >= totalEfDur - 1e-6;
            double localTime;
            bool reverseHalf = false;
            if (finished)
            {
                localTime = ef.AutoReverse ? 0.0 : singleDur;
            }
            else
            {
                double inCycle = rel % cycleDur;
                if (ef.AutoReverse && inCycle > singleDur)
                {
                    reverseHalf = true;
                    localTime = Math.Max(0.0, singleDur * 2.0 - inCycle);
                }
                else
                {
                    localTime = Math.Min(singleDur, inCycle);
                }
            }

            // 仅当轨道在此刻之前尚未显示时由进入动画点亮（防止同块玻璃叠挂 淡入+飞入 时第 0 帧满不透明度闪烁！）
            if (ef.IsEntrance && !revealed)
            {
                pose.Opacity = 1.0;
                revealed = true;
            }

            double uEfRaw = Math.Max(0.0, Math.Min(1.0, localTime / singleDur));
            double uEf = PptEasing.Apply(uEfRaw, ef.Accelerate, ef.Decelerate, ef.BounceEnd);

            // 两套基准：
            // origX/Y/W/H/R -> 带 # 的 #ppt_x/#ppt_y/#ppt_w/#ppt_h（效果起始基准）
            // curX/Y/W/H/R  -> 不带 # 的 ppt_x/ppt_y/ppt_w/ppt_h（前序已结束子 Behavior 的实时累加基准！）
            double origX = pose.Cx / slideW;
            double origY = pose.Cy / slideH;
            double origWn = Math.Max(1e-4, pose.W / slideW);
            double origHn = Math.Max(1e-4, pose.H / slideH);
            double origR = pose.RotDeg;

            double curX = origX, curY = origY, curWn = origWn, curHn = origHn, curR = origR;
            double addDx = 0, addDy = 0, addRot = 0;
            double scaleX = 1.0, scaleY = 1.0;
            double opacityMul = 1.0;
            bool hasFilterActive = false;
            double filterOpacity = 1.0;
            bool appliedAny = false;

            // 先检查延迟启动的进入 FilterEffect（防止 [0, bh.Delay) 首帧满不透明度闪现）
            if (ef.IsEntrance)
            {
                for (int b = 0; b < ef.Behaviors.Count; b++)
                {
                    var bh0 = ef.Behaviors[b];
                    if (bh0.Type == 7 && bh0.FilterReveal && bh0.Delay > 1e-4 && localTime < bh0.Delay - 1e-6)
                    {
                        hasFilterActive = true;
                        filterOpacity = 0.0;
                        appliedAny = true;
                    }
                }
            }

            // 子 Behavior 已在 ParseEffect 中按 Delay 稳定升序排列，顺次推进 curX/curY/curWn/curHn！
            for (int b = 0; b < ef.Behaviors.Count; b++)
            {
                var bh = ef.Behaviors[b];
                double bhStart = bh.Delay;
                double bhSingleDur = bh.Duration > 0.0005 ? bh.Duration : singleDur;
                double bhCycleDur = bh.AutoReverse ? bhSingleDur * 2.0 : bhSingleDur;
                int bhReps = Math.Max(1, bh.RepeatCount);
                double bhTotalDur = bhCycleDur * bhReps;
                double bt = localTime - bhStart;
                if (bt < -1e-6) continue;

                bool bhDone = bt >= bhTotalDur - 1e-6;
                double bhLocalT;
                if (bhDone)
                {
                    bhLocalT = bh.AutoReverse ? 0.0 : bhSingleDur;
                }
                else
                {
                    double inC = bt % bhCycleDur;
                    bhLocalT = (bh.AutoReverse && inC > bhSingleDur)
                        ? Math.Max(0.0, bhSingleDur * 2.0 - inC)
                        : Math.Min(bhSingleDur, inC);
                }

                double uRaw = Math.Max(0.0, Math.Min(1.0, bhLocalT / Math.Max(0.0005, bhSingleDur)));
                double u;
                if (bh.Accelerate > 1e-4 || bh.Decelerate > 1e-4 || bh.BounceEnd)
                    u = PptEasing.Apply(uRaw, bh.Accelerate, bh.Decelerate, bh.BounceEnd);
                else if (Math.Abs(bhStart) < 1e-4 && Math.Abs(bhSingleDur - singleDur) < 1e-3 && !bh.AutoReverse)
                    u = uEf;
                else
                    u = uRaw;

                if (bh.Type == 1 && bh.MotionPath != null)
                {
                    double px, py;
                    bh.MotionPath.Sample(u, out px, out py);
                    addDx += px;
                    addDy += py;
                    appliedAny = true;
                }
                else if (bh.Type == 3)
                {
                    if (ef.EffectType == 75) // 脉冲：平滑呼吸放大再回弹
                    {
                        double pulse = Math.Sin(Math.PI * uEfRaw);
                        double byX = (bh.HasScaleByX && Math.Abs(bh.ScaleByX - 100.0) > 0.1) ? bh.ScaleByX : 107.0;
                        double byY = (bh.HasScaleByY && Math.Abs(bh.ScaleByY - 100.0) > 0.1) ? bh.ScaleByY : 107.0;
                        scaleX *= 1.0 + (byX / 100.0 - 1.0) * pulse;
                        scaleY *= 1.0 + (byY / 100.0 - 1.0) * pulse;
                        appliedAny = true;
                    }
                    else if (bh.HasScaleToX || bh.HasScaleToY)
                    {
                        // PowerPoint COM 中 ScaleTo 优先于 ScaleBy；
                        // 对于弹跳（id=26）等落地挤压子行为，COM 返回 from=(0,0) 表示"从当前实时缩放开始"而非缩成 0！
                        bool zeroFromMeansCurrent = !(ef.IsEntrance && (ef.EffectType == 23 || ef.EffectType == 31 || ef.EffectType == 33 || ef.EffectType == 53));
                        double fx = bh.HasScaleFromX
                            ? ((zeroFromMeansCurrent && Math.Abs(bh.ScaleFromX) < 0.05) ? scaleX : bh.ScaleFromX / 100.0)
                            : scaleX;
                        double fy = bh.HasScaleFromY
                            ? ((zeroFromMeansCurrent && Math.Abs(bh.ScaleFromY) < 0.05) ? scaleY : bh.ScaleFromY / 100.0)
                            : scaleY;
                        double tx = bh.HasScaleToX ? Math.Max(0.0, bh.ScaleToX / 100.0) : fx;
                        double ty = bh.HasScaleToY ? Math.Max(0.0, bh.ScaleToY / 100.0) : fy;
                        scaleX = fx + (tx - fx) * u;
                        scaleY = fy + (ty - fy) * u;
                        appliedAny = true;
                    }
                    else if ((bh.HasScaleByX && Math.Abs(bh.ScaleByX - 100.0) > 0.1) ||
                             (bh.HasScaleByY && Math.Abs(bh.ScaleByY - 100.0) > 0.1))
                    {
                        double byX = bh.HasScaleByX ? bh.ScaleByX : 100.0;
                        double byY = bh.HasScaleByY ? bh.ScaleByY : 100.0;
                        scaleX *= 1.0 + (byX / 100.0 - 1.0) * u;
                        scaleY *= 1.0 + (byY / 100.0 - 1.0) * u;
                        appliedAny = true;
                    }
                }
                else if (bh.Type == 4)
                {
                    if (bh.HasRotTo)
                    {
                        double rFrom = bh.HasRotFrom ? bh.RotFrom : (curR - origR);
                        curR = origR + rFrom + (bh.RotTo - rFrom) * u;
                        appliedAny = true;
                    }
                    else if (bh.HasRotBy && Math.Abs(bh.RotBy) > 1e-4)
                    {
                        addRot += bh.RotBy * u;
                        appliedAny = true;
                    }
                }
                else if (bh.Type == 5 && bh.Property > 0)
                {
                    double val;
                    if (bh.EvalProperty(u, curX, curY, curWn, curHn, curR, origX, origY, origWn, origHn, origR, out val))
                    {
                        bool isAddSum = (bh.Additive == 2);
                        switch (bh.Property)
                        {
                            case 1:
                                if (isAddSum) addDx += val;
                                else curX = val;
                                appliedAny = true;
                                break;
                            case 2:
                                if (isAddSum) addDy += val;
                                else curY = val;
                                appliedAny = true;
                                break;
                            case 3:
                                // Swivel/Flip 3D 翻面公式会产生负宽，取绝对值避免背面半圈消失闪烁
                                if (isAddSum) curWn = Math.Max(0.0, curWn + val);
                                else curWn = Math.Abs(val);
                                appliedAny = true;
                                break;
                            case 4:
                                if (isAddSum) curHn = Math.Max(0.0, curHn + val);
                                else curHn = Math.Abs(val);
                                appliedAny = true;
                                break;
                            case 5: // msoAnimOpacity = 5（修复旧版误写为 7 的 Bug）
                                opacityMul *= Math.Max(0.0, Math.Min(1.0, val));
                                appliedAny = true;
                                break;
                            case 6:
                                if (isAddSum) addRot += val;
                                else curR = origR + val;
                                appliedAny = true;
                                break;
                            case 8: // msoAnimVisibility = 8
                                if (val <= 0.001) opacityMul = 0.0;
                                appliedAny = true;
                                break;
                        }
                    }
                }
                else if (bh.Type == 7)
                {
                    if (ef.EffectType == 62) // 透明强调由 ApplyEmphasisOptics 统一计算，避免双重叠加
                    {
                        appliedAny = true;
                    }
                    else if (ef.IsEmphasis) // 脉冲(75)或其它强调附带的 Filter 不应导致淡出消失
                    {
                        appliedAny = true;
                    }
                    else if (ef.IsExit || !bh.FilterReveal)
                    {
                        hasFilterActive = true;
                        filterOpacity = 1.0 - u;
                        appliedAny = true;
                    }
                    else
                    {
                        hasFilterActive = true;
                        filterOpacity = u;
                        appliedAny = true;
                    }
                }
                else if (bh.Type == 8) // SetEffect（精确隐显切换）
                {
                    if (bh.SetVisibilityHidden)
                    {
                        opacityMul = 0.0;
                        appliedAny = true;
                    }
                    else if (bh.SetVisibilityVisible)
                    {
                        if (!revealed) { pose.Opacity = 1.0; revealed = true; }
                        appliedAny = true;
                    }
                }
            }

            if (hasFilterActive) opacityMul *= Math.Max(0.0, Math.Min(1.0, filterOpacity));

            // === 强调动画专属玻璃底 & 光学动态（让颜色/明暗/去饱和/脉冲/透明在液态玻璃上清晰惊艳！） ===
            if (ef.IsEmphasis)
            {
                appliedAny |= ApplyEmphasisOptics(ref pose, ef, uEf, uEfRaw, origFillRgb, ref opacityMul);
            }

            // === 退出动画收尾优化（如基本缩放放大退出 id=23 没有自带淡出，末尾 30% 平滑淡出更高级） ===
            if (ef.IsExit && ef.EffectType == 23 && uEfRaw > 0.70)
            {
                opacityMul *= Math.Max(0.0, 1.0 - (uEfRaw - 0.70) / 0.30);
            }

            if (!appliedAny)
            {
                if (ef.EffectType == 1)
                    opacityMul = ef.IsExit ? 0.0 : 1.0;
                else if (ef.IsExit)
                    opacityMul *= (1.0 - uEf);
                else if (ef.IsEntrance)
                    opacityMul *= uEf;
            }

            pose.Cx = (curX + addDx) * slideW;
            pose.Cy = (curY + addDy) * slideH;
            pose.W = curWn * slideW * Math.Max(0.0, scaleX);
            pose.H = curHn * slideH * Math.Max(0.0, scaleY);
            pose.RotDeg = curR + addRot;
            pose.Opacity = Math.Max(0.0, Math.Min(1.0, pose.Opacity * opacityMul));

            if (ef.IsExit && finished && !ef.AutoReverse && !reverseHalf)
            {
                pose.Opacity = 0.0;
                revealed = false;
            }
        }

        /// <summary>
        /// 把 PowerPoint 颜色/明暗/去饱和/脉冲/透明类「强调」动画映射到玻璃底层与光学通道，
        /// 相当于“先对液态玻璃的底应用强调效果，再把液态玻璃折射与高光套上去”。
        /// </summary>
        private static bool ApplyEmphasisOptics(ref AnimFramePose pose, PptEffectData ef, double u, double uRaw,
            double[] origFillRgb, ref double opacityMul)
        {
            double pulse = Math.Sin(Math.PI * Math.Max(0.0, Math.Min(1.0, uRaw)));
            double[] targetRgb = PickEmphasisColor(ef, origFillRgb);

            switch (ef.EffectType)
            {
                case 73: // 加深 (Darken)
                    pose.BgDarken = 0.82 * u;
                    pose.BgLighten *= (1.0 - u);
                    if (u > 1e-4)
                    {
                        pose.HasTintOverride = true;
                        pose.TintR = 0.06; pose.TintG = 0.08; pose.TintB = 0.14;
                        pose.TintBoost = Math.Max(pose.TintBoost * (1.0 - u), 0.30 * u);
                    }
                    return true;

                case 78: // 变淡 (Lighten)
                    pose.BgLighten = 0.78 * u;
                    pose.BgDarken *= (1.0 - u);
                    if (u > 1e-4)
                    {
                        pose.HasTintOverride = true;
                        pose.TintR = 1.0; pose.TintG = 1.0; pose.TintB = 1.0;
                        pose.TintBoost = Math.Max(pose.TintBoost * (1.0 - u), 0.24 * u);
                        pose.SpecMul = Math.Max(pose.SpecMul, 1.0 + 0.40 * u);
                    }
                    return true;

                case 74: // 去饱和 (Desaturate)
                    pose.Desaturate = Math.Max(pose.Desaturate, 1.0 * u);
                    pose.BgDarken = Math.Max(pose.BgDarken, 0.12 * u);
                    return true;

                case 75: // 脉冲 (Pulse)：玻璃底流光提亮 + 边缘高光呼吸爆闪
                    if (pulse > 1e-4)
                    {
                        pose.BgLighten = Math.Max(pose.BgLighten, 0.45 * pulse);
                        pose.SpecMul = Math.Max(pose.SpecMul, 1.0 + 0.90 * pulse);
                    }
                    return true;

                case 76: // 彩色脉冲 (ColorPulse)
                case 63: // 闪烁/彩色闪光
                    if (pulse > 1e-4)
                    {
                        pose.HasTintOverride = true;
                        pose.TintR = targetRgb[0]; pose.TintG = targetRgb[1]; pose.TintB = targetRgb[2];
                        pose.TintBoost = Math.Max(pose.TintBoost, 0.52 * pulse);
                        pose.BgLighten = Math.Max(pose.BgLighten, 0.22 * pulse);
                        pose.SpecMul = Math.Max(pose.SpecMul, 1.0 + 0.75 * pulse);
                    }
                    return true;

                case 54: // 对象颜色 / 填充变色 (ChangeFillColor)
                case 60: // 线条颜色 (ChangeLineColor)
                case 70: // 补色 1 (ComplementaryColor)
                case 71: // 补色 2 (ComplementaryColor2)
                case 72: // 对比色 (ContrastingColor)
                case 77: // 变色强调 (BrushOnColor)
                    if (u > 1e-4)
                    {
                        pose.HasTintOverride = true;
                        pose.TintR = targetRgb[0]; pose.TintG = targetRgb[1]; pose.TintB = targetRgb[2];
                        pose.TintBoost = Math.Max(pose.TintBoost, 0.46 * u);
                        pose.SpecMul = Math.Max(pose.SpecMul, 1.0 + 0.25 * u);
                    }
                    return true;

                case 62: // 透明强调 (Transparency)
                    double amt = ef.Amount > 0.001 && ef.Amount <= 1.0 ? ef.Amount : 0.55;
                    opacityMul *= (1.0 - amt * u);
                    return true;
            }

            // 其它带 ColorEffect 的强调动画（如 56 字体颜色/64 等）：仅在脉冲有效时做流光
            if (ef.HasColorEffect)
            {
                if (pulse > 1e-4)
                {
                    pose.HasTintOverride = true;
                    pose.TintR = targetRgb[0]; pose.TintG = targetRgb[1]; pose.TintB = targetRgb[2];
                    pose.TintBoost = Math.Max(pose.TintBoost, 0.44 * pulse);
                    pose.SpecMul = Math.Max(pose.SpecMul, 1.0 + 0.50 * pulse);
                }
                return true;
            }
            return false;
        }

        private static double[] PickEmphasisColor(PptEffectData ef, double[] origFillRgb)
        {
            if (ef.TargetColorRgb != null) return ef.TargetColorRgb;
            // 若是补色/对比色且原形状有底色，取原底色的真实光学补色
            if (origFillRgb != null && (ef.EffectType == 60 || ef.EffectType == 70 || ef.EffectType == 71 || ef.EffectType == 72))
            {
                double r = 1.0 - origFillRgb[0], g = 1.0 - origFillRgb[1], b = 1.0 - origFillRgb[2];
                if (Math.Max(r, Math.Max(g, b)) - Math.Min(r, Math.Min(g, b)) > 0.15)
                    return new double[] { r, g, b };
            }
            // 原形状有鲜明底色时，优先把原底色作为强调流光色（完美还原用户"对底做效果再套玻璃"）
            if (origFillRgb != null)
            {
                double sat = Math.Max(origFillRgb[0], Math.Max(origFillRgb[1], origFillRgb[2]))
                           - Math.Min(origFillRgb[0], Math.Min(origFillRgb[1], origFillRgb[2]));
                if (sat > 0.15) return origFillRgb;
            }
            // 按不同强调类型给高辨识度宝石色调
            switch (ef.EffectType)
            {
                case 60: case 70: return new double[] { 0.98, 0.56, 0.22 }; // 暖琥珀橙
                case 71: return new double[] { 0.24, 0.80, 0.68 };          // 翡翠青
                case 72: return new double[] { 0.94, 0.36, 0.58 };          // 绯红粉
                case 64: case 76: return new double[] { 0.28, 0.72, 1.00 }; // 冰川流光蓝
                default: return new double[] { 0.42, 0.66, 1.00 };          // 宝石蓝
            }
        }
    }

    internal sealed class PptEffectData
    {
        public int EffectType;
        public string FriendlyName;
        public string KindLabel;
        public bool IsEntrance;
        public bool IsEmphasis;
        public bool IsExit;
        public bool HasColorEffect;
        public double[] TargetColorRgb;
        public int TriggerType;      // 1=OnClick, 2=WithPrevious, 3=AfterPrevious
        public double StartTime;
        public double Delay;
        public double Duration;
        public double Accelerate;
        public double Decelerate;
        public bool BounceEnd;
        public bool AutoReverse;
        public int RepeatCount = 1;
        public double Amount;
        public readonly List<PptBehaviorData> Behaviors = new List<PptBehaviorData>();
    }

    internal sealed class PptPropPoint
    {
        public double Time;
        public string Value;
        public string Formula;
    }

    internal sealed class PptBehaviorData
    {
        public int Type;             // 1=Motion, 2=Color, 3=Scale, 4=Rotation, 5=Property, 7=Filter, 8=Set
        public double Delay;
        public double Duration;
        public double Accelerate;
        public double Decelerate;
        public bool BounceEnd;
        public bool AutoReverse;
        public int RepeatCount = 1;
        public int Additive = 1;     // 1=AddBase, 2=AddSum
        public VmlPath MotionPath;
        public double ScaleByX = 100, ScaleByY = 100;
        public bool HasScaleByX, HasScaleByY;
        public double ScaleFromX, ScaleFromY, ScaleToX, ScaleToY;
        public bool HasScaleFromX, HasScaleFromY, HasScaleToX, HasScaleToY;
        public double RotBy, RotFrom, RotTo;
        public bool HasRotBy, HasRotFrom, HasRotTo;
        public int Property;         // 1=x, 2=y, 3=w, 4=h, 5=opacity, 6=rot, 8=visibility
        public string PropFrom, PropTo;
        public readonly List<PptPropPoint> Points = new List<PptPropPoint>();
        public bool FilterReveal = true;
        public int FilterType;
        public bool SetVisibilityVisible;
        public bool SetVisibilityHidden;

        public bool EvalProperty(double u, double curX, double curY, double curW, double curH, double curR,
            double origX, double origY, double origW, double origH, double origR, out double result)
        {
            result = 0;
            if (Points.Count == 1)
            {
                var p0 = Points[0];
                if (!string.IsNullOrEmpty(p0.Formula))
                {
                    double v0 = PptExpr.TryEval(p0.Value, 0, curX, curY, curW, curH, curR, origX, origY, origW, origH, origR, 0.0);
                    return PptExpr.Eval(p0.Formula, v0, curX, curY, curW, curH, curR, origX, origY, origW, origH, origR, out result);
                }
                return PptExpr.Eval(p0.Value, 0, curX, curY, curW, curH, curR, origX, origY, origW, origH, origR, out result);
            }
            if (Points.Count >= 2)
            {
                PptPropPoint p0, p1;
                if (u <= Points[0].Time + 1e-6)
                {
                    p0 = Points[0]; p1 = Points[1];
                }
                else if (u >= Points[Points.Count - 1].Time - 1e-6)
                {
                    p0 = Points[Points.Count - 2]; p1 = Points[Points.Count - 1];
                }
                else
                {
                    p0 = Points[0]; p1 = Points[1];
                    for (int i = 0; i < Points.Count - 1; i++)
                    {
                        if (u >= Points[i].Time - 1e-6 && u <= Points[i + 1].Time + 1e-6)
                        {
                            p0 = Points[i];
                            p1 = Points[i + 1];
                            break;
                        }
                    }
                }
                double span = Math.Max(1e-6, p1.Time - p0.Time);
                double segT = Math.Max(0.0, Math.Min(1.0, (u - p0.Time) / span));

                if (!string.IsNullOrEmpty(p0.Formula))
                {
                    double v0 = PptExpr.TryEval(p0.Value, 0, curX, curY, curW, curH, curR, origX, origY, origW, origH, origR, 0.0);
                    double v1 = PptExpr.TryEval(p1.Value, 1, curX, curY, curW, curH, curR, origX, origY, origW, origH, origR, 1.0);
                    double dollar = v0 + (v1 - v0) * segT;
                    return PptExpr.Eval(p0.Formula, dollar, curX, curY, curW, curH, curR, origX, origY, origW, origH, origR, out result);
                }

                double a, b;
                if (PptExpr.Eval(p0.Value, segT, curX, curY, curW, curH, curR, origX, origY, origW, origH, origR, out a) &&
                    PptExpr.Eval(p1.Value, segT, curX, curY, curW, curH, curR, origX, origY, origW, origH, origR, out b))
                {
                    result = a + (b - a) * segT;
                    return true;
                }
                return false;
            }
            if (!string.IsNullOrEmpty(PropFrom) || !string.IsNullOrEmpty(PropTo))
            {
                double defVal = Property == 1 ? curX : (Property == 2 ? curY : (Property == 3 ? curW : (Property == 4 ? curH : (Property == 5 ? 1.0 : 0.0))));
                double a = PptExpr.TryEval(PropFrom, 0, curX, curY, curW, curH, curR, origX, origY, origW, origH, origR, defVal);
                double b = PptExpr.TryEval(PropTo, 1, curX, curY, curW, curH, curR, origX, origY, origW, origH, origR, defVal);
                result = a + (b - a) * u;
                return true;
            }
            return false;
        }
    }

    /// <summary>PowerPoint 原生梯形加减速 + 连续弹跳结束缓动曲线。</summary>
    internal static class PptEasing
    {
        public static double Apply(double t, double acc, double dec, bool bounceEnd)
        {
            t = Math.Max(0.0, Math.Min(1.0, t));
            double a = Math.Max(0.0, Math.Min(1.0, acc));
            double d = Math.Max(0.0, Math.Min(1.0, dec));
            if (a + d > 1.0) { double s = a + d; a /= s; d /= s; }
            double p;
            if (a < 1e-4 && d < 1e-4) p = t;
            else
            {
                double c = 1.0 - a - d;
                double v = 1.0 / (c + 0.5 * a + 0.5 * d);
                if (a > 1e-4 && t < a) p = 0.5 * v * t * t / a;
                else if (d > 1e-4 && t > 1.0 - d) { double rem = 1.0 - t; p = 1.0 - 0.5 * v * rem * rem / d; }
                else p = 0.5 * v * a + v * (t - a);
            }
            if (bounceEnd)
            {
                // 平滑加速落点在 p=0.72 抵达 1.0，再接 2 次衰减弹跳，消除 0.72 断崖瞬移！
                if (p <= 0.72)
                {
                    double u = p / 0.72;
                    return u * u;
                }
                double bt = (p - 0.72) / 0.28;
                double b = 1.0 - Math.Abs(Math.Sin(bt * Math.PI * 2.0)) * (1.0 - bt) * 0.16;
                return Math.Max(0.0, Math.Min(1.02, b));
            }
            return Math.Max(0.0, Math.Min(1.0, p));
        }
    }

    /// <summary>VML / SVG 动作路径等弧长采样器（支持 M/m, L/l, H/h, V/v, C/c, Q/q, Z/z, E/e）。</summary>
    internal sealed class VmlPath
    {
        private readonly List<double> _xs = new List<double>();
        private readonly List<double> _ys = new List<double>();
        private readonly List<double> _lens = new List<double>();
        private double _totalLen;

        public static VmlPath Parse(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return null;
            var vp = new VmlPath();
            var tokens = Tokenize(raw);
            int idx = 0;
            double cx = 0, cy = 0, sx = 0, sy = 0;
            char cmd = 'M';
            bool started = false;

            while (idx < tokens.Count)
            {
                string tk = tokens[idx];
                if (tk.Length == 1 && char.IsLetter(tk[0]))
                {
                    cmd = tk[0]; idx++;
                    if (cmd == 'Z' || cmd == 'z')
                    {
                        if (started) { vp.AddLine(cx, cy, sx, sy); cx = sx; cy = sy; }
                        continue;
                    }
                    if (cmd == 'E' || cmd == 'e') break;
                    continue;
                }

                double n1, n2, n3, n4, n5, n6;
                switch (cmd)
                {
                    case 'M': case 'm':
                        if (!Read2(tokens, ref idx, out n1, out n2)) return vp.FinalizePath();
                        if (cmd == 'm' && started) { cx += n1; cy += n2; } else { cx = n1; cy = n2; }
                        sx = cx; sy = cy; vp.AddPoint(cx, cy); started = true;
                        cmd = (cmd == 'm') ? 'l' : 'L';
                        break;
                    case 'L': case 'l':
                        if (!Read2(tokens, ref idx, out n1, out n2)) return vp.FinalizePath();
                        double tx = cmd == 'l' ? cx + n1 : n1, ty = cmd == 'l' ? cy + n2 : n2;
                        if (!started) { vp.AddPoint(cx, cy); started = true; }
                        vp.AddLine(cx, cy, tx, ty); cx = tx; cy = ty;
                        break;
                    case 'H': case 'h':
                        if (!Read1(tokens, ref idx, out n1)) return vp.FinalizePath();
                        double hx = cmd == 'h' ? cx + n1 : n1;
                        if (!started) { vp.AddPoint(cx, cy); started = true; }
                        vp.AddLine(cx, cy, hx, cy); cx = hx;
                        break;
                    case 'V': case 'v':
                        if (!Read1(tokens, ref idx, out n1)) return vp.FinalizePath();
                        double vy = cmd == 'v' ? cy + n1 : n1;
                        if (!started) { vp.AddPoint(cx, cy); started = true; }
                        vp.AddLine(cx, cy, cx, vy); cy = vy;
                        break;
                    case 'C': case 'c':
                        if (!Read6(tokens, ref idx, out n1, out n2, out n3, out n4, out n5, out n6)) return vp.FinalizePath();
                        double x1 = cmd == 'c' ? cx + n1 : n1, y1 = cmd == 'c' ? cy + n2 : n2;
                        double x2 = cmd == 'c' ? cx + n3 : n3, y2 = cmd == 'c' ? cy + n4 : n4;
                        double x3 = cmd == 'c' ? cx + n5 : n5, y3 = cmd == 'c' ? cy + n6 : n6;
                        if (!started) { vp.AddPoint(cx, cy); started = true; }
                        vp.AddCubic(cx, cy, x1, y1, x2, y2, x3, y3); cx = x3; cy = y3;
                        break;
                    case 'Q': case 'q':
                        if (!Read4(tokens, ref idx, out n1, out n2, out n3, out n4)) return vp.FinalizePath();
                        double qx1 = cmd == 'q' ? cx + n1 : n1, qy1 = cmd == 'q' ? cy + n2 : n2;
                        double qx2 = cmd == 'q' ? cx + n3 : n3, qy2 = cmd == 'q' ? cy + n4 : n4;
                        if (!started) { vp.AddPoint(cx, cy); started = true; }
                        vp.AddQuad(cx, cy, qx1, qy1, qx2, qy2); cx = qx2; cy = qy2;
                        break;
                    default: idx++; break;
                }
            }
            return vp.FinalizePath();
        }

        private VmlPath FinalizePath()
        {
            if (_xs.Count == 0) return null;
            _totalLen = _lens[_lens.Count - 1];
            return this;
        }

        public void Sample(double u, out double x, out double y)
        {
            u = Math.Max(0.0, Math.Min(1.0, u));
            if (_xs.Count == 1 || _totalLen < 1e-8) { x = _xs[0]; y = _ys[0]; return; }
            double target = u * _totalLen;
            int lo = 0, hi = _lens.Count - 1;
            while (lo + 1 < hi) { int mid = (lo + hi) >> 1; if (_lens[mid] <= target) lo = mid; else hi = mid; }
            double span = _lens[hi] - _lens[lo];
            double f = span > 1e-9 ? (target - _lens[lo]) / span : 0.0;
            x = _xs[lo] + (_xs[hi] - _xs[lo]) * f;
            y = _ys[lo] + (_ys[hi] - _ys[lo]) * f;
        }

        private void AddPoint(double x, double y)
        {
            double acc = _lens.Count == 0 ? 0.0 : _lens[_lens.Count - 1];
            if (_xs.Count > 0) { double dx = x - _xs[_xs.Count - 1], dy = y - _ys[_ys.Count - 1]; acc += Math.Sqrt(dx * dx + dy * dy); }
            _xs.Add(x); _ys.Add(y); _lens.Add(acc);
        }
        private void AddLine(double x0, double y0, double x1, double y1) { if (_xs.Count == 0) AddPoint(x0, y0); AddPoint(x1, y1); }
        private void AddCubic(double x0, double y0, double x1, double y1, double x2, double y2, double x3, double y3)
        {
            const int N = 28;
            for (int i = 1; i <= N; i++)
            {
                double t = (double)i / N, mt = 1.0 - t, mt2 = mt * mt, t2 = t * t;
                AddPoint(mt2 * mt * x0 + 3 * mt2 * t * x1 + 3 * mt * t2 * x2 + t2 * t * x3,
                         mt2 * mt * y0 + 3 * mt2 * t * y1 + 3 * mt * t2 * y2 + t2 * t * y3);
            }
        }
        private void AddQuad(double x0, double y0, double x1, double y1, double x2, double y2)
        {
            const int N = 24;
            for (int i = 1; i <= N; i++)
            {
                double t = (double)i / N, mt = 1.0 - t;
                AddPoint(mt * mt * x0 + 2 * mt * t * x1 + t * t * x2, mt * mt * y0 + 2 * mt * t * y1 + t * t * y2);
            }
        }
        private static List<string> Tokenize(string s)
        {
            var list = new List<string>();
            int i = 0, n = s.Length;
            while (i < n)
            {
                char ch = s[i];
                if (char.IsWhiteSpace(ch) || ch == ',') { i++; continue; }
                if (char.IsLetter(ch)) { list.Add(ch.ToString()); i++; continue; }
                int start = i;
                if (ch == '+' || ch == '-') i++;
                bool hasDot = false;
                while (i < n && (char.IsDigit(s[i]) || (s[i] == '.' && !hasDot))) { if (s[i] == '.') hasDot = true; i++; }
                if (i < n && (s[i] == 'e' || s[i] == 'E') && i + 1 < n && (char.IsDigit(s[i + 1]) || s[i + 1] == '+' || s[i + 1] == '-'))
                {
                    i++; if (s[i] == '+' || s[i] == '-') i++;
                    while (i < n && char.IsDigit(s[i])) i++;
                }
                if (i > start) list.Add(s.Substring(start, i - start)); else i++;
            }
            return list;
        }
        private static bool Read1(List<string> t, ref int i, out double a) { a = 0; if (i >= t.Count || !double.TryParse(t[i], NumberStyles.Float, CultureInfo.InvariantCulture, out a)) return false; i++; return true; }
        private static bool Read2(List<string> t, ref int i, out double a, out double b) { b = 0; return Read1(t, ref i, out a) && Read1(t, ref i, out b); }
        private static bool Read4(List<string> t, ref int i, out double a, out double b, out double c, out double d) { c = d = 0; return Read2(t, ref i, out a, out b) && Read2(t, ref i, out c, out d); }
        private static bool Read6(List<string> t, ref int i, out double a, out double b, out double c, out double d, out double e, out double f) { e = f = 0; return Read4(t, ref i, out a, out b, out c, out d) && Read2(t, ref i, out e, out f); }
    }

    /// <summary>
    /// PowerPoint 动画属性公式求值器：
    /// 同时兼容带 # 的进入动画变量 (#ppt_x/#ppt_y/#ppt_w/#ppt_h) 与不带 # 的退出动画变量 (ppt_x/ppt_y/ppt_w/ppt_h)！
    /// </summary>
    internal static class PptExpr
    {
        public static double TryEval(string expr, double dollar,
            double curX, double curY, double curW, double curH, double curR,
            double origX, double origY, double origW, double origH, double origR,
            double fallback)
        {
            double v;
            return Eval(expr, dollar, curX, curY, curW, curH, curR, origX, origY, origW, origH, origR, out v) ? v : fallback;
        }

        public static bool Eval(string expr, double dollar,
            double curX, double curY, double curW, double curH, double curR,
            double origX, double origY, double origW, double origH, double origR,
            out double val)
        {
            val = 0;
            if (string.IsNullOrWhiteSpace(expr)) return false;
            try
            {
                var p = new Parser(expr.Trim(), dollar, curX, curY, curW, curH, curR, origX, origY, origW, origH, origR);
                double r = p.ParseAddSub();
                p.Skip();
                if (!p.AtEnd) return false; // 严格禁止未消费字符静默截断！
                if (double.IsNaN(r) || double.IsInfinity(r)) return false;
                val = r;
                return true;
            }
            catch { return false; }
        }

        private sealed class Parser
        {
            private readonly string _s;
            private int _i;
            private readonly double _dollar;
            private readonly double _cx, _cy, _cw, _ch, _cr;
            private readonly double _ox, _oy, _ow, _oh, _or;

            public Parser(string s, double dollar,
                double cx, double cy, double cw, double ch, double cr,
                double ox, double oy, double ow, double oh, double or_)
            {
                _s = s; _dollar = dollar;
                _cx = cx; _cy = cy; _cw = cw; _ch = ch; _cr = cr;
                _ox = ox; _oy = oy; _ow = ow; _oh = oh; _or = or_;
            }

            public bool AtEnd { get { return _i >= _s.Length; } }
            public void Skip() { while (_i < _s.Length && char.IsWhiteSpace(_s[_i])) _i++; }

            public double ParseAddSub()
            {
                double left = ParseMulDiv();
                while (true)
                {
                    Skip();
                    if (_i >= _s.Length) break;
                    char c = _s[_i];
                    if (c == '+') { _i++; left += ParseMulDiv(); }
                    else if (c == '-') { _i++; left -= ParseMulDiv(); }
                    else break;
                }
                return left;
            }

            private double ParseMulDiv()
            {
                double left = ParsePow();
                while (true)
                {
                    Skip();
                    if (_i >= _s.Length) break;
                    char c = _s[_i];
                    if (c == '*') { _i++; left *= ParsePow(); }
                    else if (c == '/') { _i++; double r = ParsePow(); left = Math.Abs(r) > 1e-12 ? left / r : 0.0; }
                    else if (c == '%') { _i++; double r = ParsePow(); left = Math.Abs(r) > 1e-12 ? left % r : 0.0; }
                    else break;
                }
                return left;
            }

            private double ParsePow()
            {
                double left = ParseUnary();
                Skip();
                if (_i < _s.Length && _s[_i] == '^')
                {
                    _i++;
                    double right = ParsePow(); // 右结合
                    return Math.Pow(left, right);
                }
                return left;
            }

            private double ParseUnary()
            {
                Skip();
                if (_i < _s.Length)
                {
                    if (_s[_i] == '+') { _i++; return ParseUnary(); }
                    if (_s[_i] == '-') { _i++; return -ParseUnary(); }
                }
                return ParseAtom();
            }

            private double ParseAtom()
            {
                Skip();
                if (_i >= _s.Length) throw new FormatException();

                char c = _s[_i];
                if (c == '(')
                {
                    _i++;
                    double v = ParseAddSub();
                    Skip();
                    if (_i >= _s.Length || _s[_i] != ')') throw new FormatException();
                    _i++;
                    return v;
                }
                if (c == '$') { _i++; return _dollar; }

                if (c == '#')
                {
                    _i++;
                    return ReadIdentVar(isOriginal: true);
                }

                if (char.IsLetter(c) || c == '_')
                {
                    int start = _i;
                    while (_i < _s.Length && (char.IsLetterOrDigit(_s[_i]) || _s[_i] == '_')) _i++;
                    string name = _s.Substring(start, _i - start).ToLowerInvariant();
                    Skip();
                    if (_i < _s.Length && _s[_i] == '(')
                    {
                        _i++;
                        var args = new List<double>();
                        Skip();
                        if (_i < _s.Length && _s[_i] != ')')
                        {
                            args.Add(ParseAddSub());
                            while (true)
                            {
                                Skip();
                                if (_i < _s.Length && _s[_i] == ',') { _i++; args.Add(ParseAddSub()); }
                                else break;
                            }
                        }
                        Skip();
                        if (_i >= _s.Length || _s[_i] != ')') throw new FormatException();
                        _i++;
                        return EvalFunc(name, args);
                    }
                    switch (name)
                    {
                        case "pi": return Math.PI;
                        case "e": return Math.E;
                        case "ppt_x": return _cx;
                        case "ppt_y": return _cy;
                        case "ppt_w": return _cw;
                        case "ppt_h": return _ch;
                        case "ppt_r": return _cr;
                        case "ppt_a": return 1.0;
                        default: throw new FormatException("Unknown var: " + name);
                    }
                }

                int nStart = _i;
                bool hasDot = false;
                while (_i < _s.Length && (char.IsDigit(_s[_i]) || (_s[_i] == '.' && !hasDot)))
                {
                    if (_s[_i] == '.') hasDot = true;
                    _i++;
                }
                if (_i == nStart) throw new FormatException();
                if (_i < _s.Length && (_s[_i] == 'e' || _s[_i] == 'E'))
                {
                    int ePos = _i;
                    _i++;
                    if (_i < _s.Length && (_s[_i] == '+' || _s[_i] == '-')) _i++;
                    int dStart = _i;
                    while (_i < _s.Length && char.IsDigit(_s[_i])) _i++;
                    if (_i == dStart) _i = ePos;
                }
                return double.Parse(_s.Substring(nStart, _i - nStart), NumberStyles.Float, CultureInfo.InvariantCulture);
            }

            private double ReadIdentVar(bool isOriginal)
            {
                int start = _i;
                while (_i < _s.Length && (char.IsLetterOrDigit(_s[_i]) || _s[_i] == '_')) _i++;
                string id = _s.Substring(start, _i - start).ToLowerInvariant();
                switch (id)
                {
                    case "ppt_x": return isOriginal ? _ox : _cx;
                    case "ppt_y": return isOriginal ? _oy : _cy;
                    case "ppt_w": return isOriginal ? _ow : _cw;
                    case "ppt_h": return isOriginal ? _oh : _ch;
                    case "ppt_r": return isOriginal ? _or : _cr;
                    case "ppt_a": return 1.0;
                    default: throw new FormatException("Unknown #var: " + id);
                }
            }

            private static double EvalFunc(string name, List<double> args)
            {
                if (args.Count == 0) throw new FormatException();
                double a1 = args[0];
                double a2 = args.Count > 1 ? args[1] : 0.0;
                double a3 = args.Count > 2 ? args[2] : 0.0;
                switch (name)
                {
                    case "sin": return Math.Sin(a1);
                    case "cos": return Math.Cos(a1);
                    case "tan": return Math.Tan(a1);
                    case "asin": return Math.Asin(Math.Max(-1.0, Math.Min(1.0, a1)));
                    case "acos": return Math.Acos(Math.Max(-1.0, Math.Min(1.0, a1)));
                    case "atan": return Math.Atan(a1);
                    case "atan2": return args.Count >= 2 ? Math.Atan2(a1, a2) : Math.Atan(a1);
                    case "abs": return Math.Abs(a1);
                    case "sqrt": return a1 > 0 ? Math.Sqrt(a1) : 0.0;
                    case "pow": return args.Count >= 2 ? Math.Pow(a1, a2) : a1;
                    case "exp": return Math.Exp(a1);
                    case "ln": return a1 > 1e-12 ? Math.Log(a1) : 0.0;
                    case "log": return a1 > 1e-12 ? Math.Log10(a1) : 0.0;
                    case "min": return args.Count >= 2 ? Math.Min(a1, a2) : a1;
                    case "max": return args.Count >= 2 ? Math.Max(a1, a2) : a1;
                    case "ceil": return Math.Ceiling(a1);
                    case "floor": return Math.Floor(a1);
                    case "if": return args.Count >= 3 ? (a1 > 0 ? a2 : a3) : a1;
                    default: throw new FormatException("Unknown func: " + name);
                }
            }
        }
    }

    /// <summary>从 PowerPoint 幻灯片 TimeLine 读取单块或多块液态玻璃的全局动画编排。</summary>
    internal static class PptAnimReader
    {
        public static SlideChoreography ReadChoreography(dynamic slide, List<dynamic> glasses, double slideW, double slideH)
        {
            var ch = new SlideChoreography();
            if (slide == null || glasses == null || glasses.Count == 0) return ch;

            // 1. 收集并按 Z 序从底到顶排序全部参与玻璃，确保多卡同画布叠加的遮挡/折射层级 100% 正确
            var shapeIdToTrack = new Dictionary<int, int>();
            var trackList = new List<GlassTrack>();
            var seenGlassIds = new HashSet<int>();

            foreach (var g in glasses)
            {
                if (g == null) continue;
                int gid = 0; try { gid = (int)g.Id; } catch { }
                if (gid == 0 || !seenGlassIds.Add(gid)) continue;
                var info = Connect.ReadInfo(g);
                if (info == null) continue;

                dynamic target = info.TargetId != 0 ? Connect.FindShapeById(slide, info.TargetId) : null;
                double L = info.Left, T = info.Top, W = info.Width, H = info.Height, rot = 0;
                bool hasText = false;
                string label = "";
                if (target != null)
                {
                    try
                    {
                        L = (double)target.Left; T = (double)target.Top;
                        W = (double)target.Width; H = (double)target.Height;
                        rot = (double)target.Rotation;
                    }
                    catch { }
                    try
                    {
                        if ((int)target.HasTextFrame == -1 && (int)target.TextFrame.HasText == -1)
                        {
                            string txt = Convert.ToString(target.TextFrame.TextRange.Text).Trim();
                            if (!string.IsNullOrEmpty(txt))
                            {
                                hasText = true;
                                txt = txt.Replace("\r", " ").Replace("\n", " ");
                                label = txt.Length > 6 ? txt.Substring(0, 6) : txt;
                            }
                        }
                    }
                    catch { }
                }

                int z = 0; try { z = (int)g.ZOrderPosition; } catch { }
                if (z <= 0 && target != null) { try { z = (int)target.ZOrderPosition; } catch { } }

                var tr = new GlassTrack
                {
                    GlassShape = g,
                    TargetShape = target,
                    Info = info,
                    GlassId = gid,
                    TargetId = info.TargetId,
                    ZOrder = z,
                    DisplayName = label,
                    TargetHasText = hasText,
                    BaseCx = L + W * 0.5,
                    BaseCy = T + H * 0.5,
                    BaseW = W,
                    BaseH = H,
                    BaseRotDeg = rot,
                    OrigFillRgb = ReadOrigFillRgb(target)
                };
                trackList.Add(tr);
            }

            trackList.Sort((a, b) => a.ZOrder.CompareTo(b.ZOrder));
            int maxGlassZ = 0;
            for (int i = 0; i < trackList.Count; i++)
            {
                if (string.IsNullOrEmpty(trackList[i].DisplayName))
                    trackList[i].DisplayName = "玻璃 " + (i + 1);
                ch.Tracks.Add(trackList[i]);
                shapeIdToTrack[trackList[i].GlassId] = i;
                if (trackList[i].TargetId != 0) shapeIdToTrack[trackList[i].TargetId] = i;
                if (trackList[i].ZOrder > maxGlassZ) maxGlassZ = trackList[i].ZOrder;
            }

            // 2. 扫描 MainSequence，构建全局点击组（含普通元素精确时钟 + 全页底层形状显隐历史 + 同段并发简单底层元素）
            dynamic seq = null;
            int seqCount = 0;
            try { seq = slide.TimeLine.MainSequence; seqCount = (int)seq.Count; }
            catch { return ch; }

            // 预收集底层形状的初始可见性（首次显隐动画若是进入，则开场隐藏）以及候选同段并发简单底层轨道
            var allNonGlassVis = new Dictionary<int, bool>();        // shapeId -> 当前是否可见
            var nonGlassDecided = new HashSet<int>();
            var bgCandidates = new List<BgAnimTrack>();
            var bgCandMap = new Dictionary<int, int>();

            // 先解析一遍序列收集所有有效条目（忽略插件生成的 anim / anim_hold 产物）
            var seqItems = new List<RawSeqItem>();
            for (int i = 1; i <= seqCount; i++)
            {
                dynamic ef = null, efShape = null;
                int sid = 0;
                try { ef = seq.Item(i); efShape = ef.Shape; sid = (int)efShape.Id; }
                catch { continue; }
                if (sid == 0 || Connect.IsAnimArtifact(efShape)) continue;

                int trig = 1;
                double delay = 0;
                try { trig = (int)ef.Timing.TriggerType; } catch { }
                try { delay = Math.Max(0.0, Convert.ToDouble(ef.Timing.TriggerDelayTime)); } catch { }

                int trackIdx = -1;
                bool isGlass = shapeIdToTrack.TryGetValue(sid, out trackIdx);
                PptEffectData effData = ParseEffect(ef);

                int z = 0;
                try { z = (int)efShape.ZOrderPosition; } catch { }
                bool isBelowGlass = !isGlass && (maxGlassZ <= 0 || z < maxGlassZ);

                if (!isGlass && !nonGlassDecided.Contains(sid))
                {
                    if (effData.IsEntrance) { allNonGlassVis[sid] = false; nonGlassDecided.Add(sid); }
                    else if (effData.IsExit) { allNonGlassVis[sid] = true; nonGlassDecided.Add(sid); }
                }

                // 仅当底层形状为简单可仿射动画（排除图表/SmartArt/按段落文字/擦除百叶窗等复杂遮罩）时，才作为同段并发折射候选
                bool canBeConcurrentBg = isBelowGlass && !bgCandMap.ContainsKey(sid) && IsSimpleBgAnimCandidate(ef, efShape, effData);
                if (canBeConcurrentBg)
                {
                    bool hidden = false;
                    try { hidden = (int)efShape.Visible == 0; } catch { }
                    if (!hidden)
                    {
                        double bL = 0, bT = 0, bW = 0, bH = 0, bRot = 0;
                        bool geoOk = false;
                        try
                        {
                            bL = (double)efShape.Left; bT = (double)efShape.Top;
                            bW = (double)efShape.Width; bH = (double)efShape.Height;
                            bRot = (double)efShape.Rotation;
                            geoOk = bW >= 0.5 && bH >= 0.5;
                        }
                        catch { }
                        if (geoOk)
                        {
                            string bName = "";
                            try
                            {
                                if ((int)efShape.HasTextFrame == -1 && (int)efShape.TextFrame.HasText == -1)
                                {
                                    string txt = Convert.ToString(efShape.TextFrame.TextRange.Text).Trim().Replace("\r", " ").Replace("\n", " ");
                                    if (!string.IsNullOrEmpty(txt)) bName = txt.Length > 6 ? txt.Substring(0, 6) : txt;
                                }
                            }
                            catch { }
                            if (string.IsNullOrEmpty(bName))
                            {
                                try { bName = Convert.ToString(efShape.Name); } catch { }
                                if (!string.IsNullOrEmpty(bName) && bName.Length > 8) bName = bName.Substring(0, 8);
                            }
                            if (string.IsNullOrEmpty(bName)) bName = "背景 " + (bgCandidates.Count + 1);
                            bgCandMap[sid] = bgCandidates.Count;
                            bgCandidates.Add(new BgAnimTrack
                            {
                                Shape = efShape,
                                ShapeId = sid,
                                ZOrder = z,
                                DisplayName = bName,
                                BaseCx = bL + bW * 0.5,
                                BaseCy = bT + bH * 0.5,
                                BaseW = bW,
                                BaseH = bH,
                                BaseRotDeg = bRot,
                                OrigFillRgb = ReadOrigFillRgb(efShape)
                            });
                        }
                    }
                }

                seqItems.Add(new RawSeqItem
                {
                    ComEffect = ef,
                    Shape = efShape,
                    ShapeId = sid,
                    ZOrder = z,
                    TriggerType = trig,
                    Delay = delay,
                    IsGlass = isGlass,
                    GlassTrackIndex = trackIdx,
                    IsBelowGlass = isBelowGlass,
                    Effect = effData,
                    IsSimpleBgEffect = isBelowGlass && IsSimpleBgAnimCandidate(ef, efShape, effData)
                });
            }

            if (seqItems.Count == 0) return ch;

            // 按 Z 序排序并发底层候选并重建索引映射
            bgCandidates.Sort((a, b) => a.ZOrder.CompareTo(b.ZOrder));
            bgCandMap.Clear();
            for (int i = 0; i < bgCandidates.Count; i++) bgCandMap[bgCandidates[i].ShapeId] = i;

            // 3. 严格按 PowerPoint 全局点击组时钟分桶（绝不丢弃前置非玻璃时长，绝不重复叠加 WithPrevious 延迟！）
            var clickGroups = new List<RawClickGroup>();
            RawClickGroup curGroup = null;
            double withBase = 0.0;
            double withEnd = 0.0;

            for (int i = 0; i < seqItems.Count; i++)
            {
                var it = seqItems[i];
                if (curGroup == null || it.TriggerType == 1)
                {
                    curGroup = new RawClickGroup { GroupTriggerType = it.TriggerType };
                    // 快照该点击组开始前所有底层非玻璃形状的可见性（未进场 / 已退场 -> 放进 PreHiddenSnapshot！）
                    foreach (var kv in allNonGlassVis)
                    {
                        if (!kv.Value) curGroup.PreHiddenIds.Add(kv.Key);
                    }
                    clickGroups.Add(curGroup);
                    withBase = 0.0;
                    withEnd = 0.0;
                    it.GroupBaseTime = 0.0;
                    it.AbsStart = it.Delay;
                }
                else if (it.TriggerType == 2) // 与上一动画同时：相对当前并行组起点 withBase！
                {
                    it.GroupBaseTime = withBase;
                    it.AbsStart = withBase + it.Delay;
                }
                else // 上一动画之后 (3)：新并行组起点为 withEnd（不含自身 delay！），自身在 withEnd + delay 启动！
                {
                    withBase = withEnd;
                    it.GroupBaseTime = withBase;
                    it.AbsStart = withBase + it.Delay;
                }

                double span = it.Effect.EffectType == 1
                    ? 0.0
                    : (it.Effect.AutoReverse ? it.Effect.Duration * 2.0 : it.Effect.Duration) * Math.Max(1, it.Effect.RepeatCount);
                it.AbsEnd = it.AbsStart + Math.Max(0.0, span);
                if (it.AbsEnd > withEnd) withEnd = it.AbsEnd;

                curGroup.Items.Add(it);

                // 更新全页底层非玻璃形状在本条动画结束后的最新可见性（供后续点击段拍出 100% 真实前序终态底图！）
                if (!it.IsGlass)
                {
                    if (it.Effect.IsEntrance) allNonGlassVis[it.ShapeId] = true;
                    else if (it.Effect.IsExit && !it.Effect.AutoReverse) allNonGlassVis[it.ShapeId] = false;
                }
            }

            // 4. 按点击组构造候选段落：
            //    - 凡包含玻璃动画的点击组，一定建段（且带上本组内并发的简单底层动画，用于同点击实时折射）；
            //    - 若整页没有任何玻璃动画（纯静止玻璃 + 底层简单移动物体），也允许为含简单底层动画的组建段！
            bool anyGlassAnimOnSlide = false;
            foreach (var it in seqItems) if (it.IsGlass) { anyGlassAnimOnSlide = true; break; }

            var rawSegments = new List<ChoreoSegment>();
            foreach (var grp in clickGroups)
            {
                bool grpHasGlass = false;
                bool grpHasSimpleBg = false;
                foreach (var it in grp.Items)
                {
                    if (it.IsGlass) grpHasGlass = true;
                    else if (it.IsSimpleBgEffect && bgCandMap.ContainsKey(it.ShapeId)) grpHasSimpleBg = true;
                }

                // 若页上已有玻璃动画，纯底层动画点击组彻底交由 PPT 原生播放（临时视频播完已退场，绝不阻挡复杂底图动画！）
                if (!grpHasGlass && (anyGlassAnimOnSlide || !grpHasSimpleBg)) continue;

                // 选出本点击组内归入本段的全部事件（玻璃事件 + 本组并发简单底层事件）
                var segItems = new List<RawSeqItem>();
                foreach (var it in grp.Items)
                {
                    if (it.IsGlass) segItems.Add(it);
                    else if (it.IsSimpleBgEffect && bgCandMap.ContainsKey(it.ShapeId)) segItems.Add(it);
                }
                if (segItems.Count == 0) continue;

                // 锚点选用本段内第 1 个保留事件（或若它与同组前置事件同时，挂在它自身最稳妥）
                var firstIt = segItems[0];
                double minAbsStart = double.MaxValue, maxAbsEnd = 0.0;
                foreach (var it in segItems)
                {
                    if (it.AbsStart < minAbsStart) minAbsStart = it.AbsStart;
                    if (it.AbsEnd > maxAbsEnd) maxAbsEnd = it.AbsEnd;
                }

                // 精确计算相对 firstIt 所在并行组起点的 VideoDelay（彻底消除 WithPrevious 延迟双重叠加与顺序颠倒！）
                double videoDelay = Math.Max(0.0, minAbsStart - firstIt.GroupBaseTime);
                double segDur = Math.Max(0.05, Math.Min(60.0, maxAbsEnd - minAbsStart));

                var seg = new ChoreoSegment
                {
                    SegmentIndex = rawSegments.Count,
                    TriggerType = firstIt.TriggerType,
                    FirstDelay = videoDelay,
                    VideoDelay = videoDelay,
                    FirstComEffect = firstIt.ComEffect,
                    FirstIsTargetAnim = firstIt.IsGlass && (firstIt.ShapeId == ch.Tracks[firstIt.GlassTrackIndex].TargetId),
                    AnchorBelongsToDeletedGlass = firstIt.IsGlass && (firstIt.ShapeId == ch.Tracks[firstIt.GlassTrackIndex].GlassId),
                    Duration = segDur
                };
                foreach (int hid in grp.PreHiddenIds) seg.PreHiddenShapeIds.Add(hid);

                foreach (var it in segItems)
                {
                    // 归一化到本段视频局部时间轴 [0 .. segDur]，彻底杜绝延迟算两遍！
                    it.Effect.StartTime = Math.Max(0.0, it.AbsStart - minAbsStart);
                    if (it.IsGlass)
                    {
                        seg.HasGlassEvents = true;
                        seg.Events.Add(new ScheduledEffect
                        {
                            IsBg = false,
                            TrackIndex = it.GlassTrackIndex,
                            TrackLabel = ch.Tracks[it.GlassTrackIndex].DisplayName,
                            Effect = it.Effect,
                            ComEffect = it.ComEffect
                        });
                    }
                    else
                    {
                        int bIdx = bgCandMap[it.ShapeId];
                        seg.HasBgEvents = true;
                        seg.Events.Add(new ScheduledEffect
                        {
                            IsBg = true,
                            TrackIndex = bIdx,
                            TrackLabel = bgCandidates[bIdx].DisplayName,
                            Effect = it.Effect,
                            ComEffect = it.ComEffect
                        });
                    }
                }
                rawSegments.Add(seg);
            }

            if (rawSegments.Count == 0) return ch;

            // 5. 跨段递推玻璃与并发底层轨道的 InitialPoses -> EndPoses
            int nTracks = ch.Tracks.Count;
            var runGlass = new AnimFramePose[nTracks];
            for (int t = 0; t < nTracks; t++)
            {
                var tr = ch.Tracks[t];
                bool startsHidden = false;
                for (int s = 0; s < rawSegments.Count; s++)
                {
                    bool decided = false;
                    foreach (var ev in rawSegments[s].Events)
                    {
                        if (ev.IsBg || ev.TrackIndex != t) continue;
                        if (ev.Effect.IsEntrance) { startsHidden = true; decided = true; break; }
                        if (ev.Effect.IsExit) { decided = true; break; }
                    }
                    if (decided) break;
                }
                runGlass[t] = AnimFramePose.CreateBase(tr.BaseCx, tr.BaseCy, tr.BaseW, tr.BaseH, tr.BaseRotDeg, startsHidden ? 0.0 : 1.0);
            }

            int nBgCand = bgCandidates.Count;
            var runBg = new AnimFramePose[nBgCand];
            for (int b = 0; b < nBgCand; b++)
            {
                var tr = bgCandidates[b];
                bool startsHidden = false;
                for (int s = 0; s < rawSegments.Count; s++)
                {
                    bool decided = false;
                    foreach (var ev in rawSegments[s].Events)
                    {
                        if (!ev.IsBg || ev.TrackIndex != b) continue;
                        if (ev.Effect.IsEntrance) { startsHidden = true; decided = true; break; }
                        if (ev.Effect.IsExit) { decided = true; break; }
                    }
                    if (decided) break;
                }
                runBg[b] = AnimFramePose.CreateBase(tr.BaseCx, tr.BaseCy, tr.BaseW, tr.BaseH, tr.BaseRotDeg, startsHidden ? 0.0 : 1.0);
            }

            for (int s = 0; s < rawSegments.Count; s++)
            {
                var seg = rawSegments[s];
                seg.InitialPoses = (AnimFramePose[])runGlass.Clone();
                seg.EndPoses = ch.EvaluateGlassForSegment(seg, seg.Duration, slideW, slideH);
                runGlass = (AnimFramePose[])seg.EndPoses.Clone();

                // 底层并发轨道在本段前的可见性以 PreHiddenShapeIds 为准（前序跨点击段原生动画的结果！）
                var bgInit = (AnimFramePose[])runBg.Clone();
                for (int b = 0; b < nBgCand; b++)
                {
                    bgInit[b].Opacity = seg.PreHiddenShapeIds.Contains(bgCandidates[b].ShapeId) ? 0.0 : 1.0;
                }
                seg.BgInitialPoses = bgInit;
                seg.BgEndPoses = SlideChoreography.EvaluateBgForSegment(seg, bgCandidates, seg.Duration, slideW, slideH);
                runBg = (AnimFramePose[])seg.BgEndPoses.Clone();
            }

            // 6. 空间相关性裁剪：只保留在某玻璃段内并发运动且真正与玻璃联合视野相交的底层轨道
            double gMinX = double.MaxValue, gMaxX = double.MinValue;
            double gMinY = double.MaxValue, gMaxY = double.MinValue;
            const double padPt = 48.0;
            for (int t = 0; t < nTracks; t++)
            {
                var tr = ch.Tracks[t];
                ExpandPoseBox(AnimFramePose.CreateBase(tr.BaseCx, tr.BaseCy, tr.BaseW, tr.BaseH, tr.BaseRotDeg, 1.0), padPt, ref gMinX, ref gMaxX, ref gMinY, ref gMaxY);
            }
            for (int s = 0; s < rawSegments.Count; s++)
            {
                var seg = rawSegments[s];
                if (!seg.HasGlassEvents) continue;
                const int samples = 12;
                for (int k = 0; k <= samples; k++)
                {
                    double tSec = seg.Duration * k / samples;
                    var gp = ch.EvaluateGlassForSegment(seg, tSec, slideW, slideH);
                    for (int t = 0; t < nTracks; t++)
                    {
                        if (gp[t].Opacity <= 0.002) continue;
                        ExpandPoseBox(gp[t], padPt, ref gMinX, ref gMaxX, ref gMinY, ref gMaxY);
                    }
                }
            }

            var keepBgOldToNew = new Dictionary<int, int>();
            for (int b = 0; b < nBgCand; b++)
            {
                // 只关心在某个输出段里真的有并发事件的底层轨道
                bool hasEvInRaw = false;
                for (int s = 0; s < rawSegments.Count && !hasEvInRaw; s++)
                    foreach (var ev in rawSegments[s].Events)
                        if (ev.IsBg && ev.TrackIndex == b) { hasEvInRaw = true; break; }
                if (!hasEvInRaw) continue;

                bool intersects = false;
                var tr = bgCandidates[b];
                if (PoseIntersectsBox(AnimFramePose.CreateBase(tr.BaseCx, tr.BaseCy, tr.BaseW, tr.BaseH, tr.BaseRotDeg, 1.0), gMinX, gMaxX, gMinY, gMaxY))
                {
                    intersects = true;
                }
                else
                {
                    for (int s = 0; s < rawSegments.Count && !intersects; s++)
                    {
                        var seg = rawSegments[s];
                        const int samples = 10;
                        for (int k = 0; k <= samples; k++)
                        {
                            double tSec = seg.Duration * k / samples;
                            var bp = SlideChoreography.EvaluateBgForSegment(seg, bgCandidates, tSec, slideW, slideH)[b];
                            if (bp.Opacity > 0.002 && PoseIntersectsBox(bp, gMinX, gMaxX, gMinY, gMaxY))
                            {
                                intersects = true;
                                break;
                            }
                        }
                    }
                }
                if (intersects)
                {
                    keepBgOldToNew[b] = ch.BgTracks.Count;
                    ch.BgTracks.Add(tr);
                }
            }

            // 7. 生成最终输出段（并重算真实段时长、标记 KeepEndVisible；临时衔接架构下 FirstSegmentNeedsAppear 恒为 true）
            int newBgCount = ch.BgTracks.Count;
            double sumDur = 0;
            for (int s = 0; s < rawSegments.Count; s++)
            {
                var raw = rawSegments[s];
                var filteredEvents = new List<ScheduledEffect>();
                bool hasGlass = false, hasRelevantBg = false;
                double realMaxEnd = 0.0;
                for (int e = 0; e < raw.Events.Count; e++)
                {
                    var ev = raw.Events[e];
                    if (!ev.IsBg)
                    {
                        filteredEvents.Add(ev);
                        hasGlass = true;
                    }
                    else
                    {
                        int newIdx;
                        if (keepBgOldToNew.TryGetValue(ev.TrackIndex, out newIdx))
                        {
                            ev.TrackIndex = newIdx;
                            filteredEvents.Add(ev);
                            hasRelevantBg = true;
                        }
                        else continue;
                    }
                    double sp = (ev.Effect.AutoReverse ? ev.Effect.Duration * 2.0 : ev.Effect.Duration) * Math.Max(1, ev.Effect.RepeatCount);
                    if (ev.Effect.StartTime + sp > realMaxEnd) realMaxEnd = ev.Effect.StartTime + sp;
                }

                if (!hasGlass && !hasRelevantBg) continue;

                var newBgInit = new AnimFramePose[newBgCount];
                var newBgEnd = new AnimFramePose[newBgCount];
                foreach (var kv in keepBgOldToNew)
                {
                    newBgInit[kv.Value] = raw.BgInitialPoses[kv.Key];
                    newBgEnd[kv.Value] = raw.BgEndPoses[kv.Key];
                }

                double finalDur = Math.Max(0.05, Math.Min(60.0, realMaxEnd > 0.01 ? realMaxEnd : raw.Duration));
                bool endVis = false;
                for (int t = 0; t < nTracks; t++)
                {
                    if (raw.EndPoses[t].Opacity > 0.002) { endVis = true; break; }
                }

                var outSeg = new ChoreoSegment
                {
                    SegmentIndex = ch.Segments.Count,
                    TriggerType = raw.TriggerType,
                    FirstDelay = raw.VideoDelay,
                    VideoDelay = raw.VideoDelay,
                    FirstComEffect = raw.FirstComEffect,
                    FirstIsTargetAnim = raw.FirstIsTargetAnim,
                    AnchorBelongsToDeletedGlass = raw.AnchorBelongsToDeletedGlass,
                    Duration = finalDur,
                    HasGlassEvents = hasGlass,
                    HasBgEvents = hasRelevantBg,
                    KeepEndVisible = endVis,
                    InitialPoses = raw.InitialPoses,
                    EndPoses = raw.EndPoses,
                    BgInitialPoses = newBgInit,
                    BgEndPoses = newBgEnd
                };
                foreach (int hid in raw.PreHiddenShapeIds) outSeg.PreHiddenShapeIds.Add(hid);
                outSeg.Events.AddRange(filteredEvents);
                foreach (var ev in filteredEvents)
                {
                    if (ev.IsBg) ch.TotalBgEffects++;
                    else ch.TotalEffects++;
                }

                ch.Segments.Add(outSeg);
                sumDur += outSeg.Duration;
            }

            // 临时视频衔接架构：所有视频段在播放前都隐形、到点现身播放、播完退场（初始可见玻璃由透明 PNG 接棒层显示）
            ch.FirstSegmentNeedsAppear = true;
            ch.TotalDuration = sumDur;
            return ch;
        }

        private sealed class RawSeqItem
        {
            public dynamic ComEffect;
            public dynamic Shape;
            public int ShapeId;
            public int ZOrder;
            public int TriggerType;
            public double Delay;
            public double GroupBaseTime;
            public double AbsStart;
            public double AbsEnd;
            public bool IsGlass;
            public int GlassTrackIndex;
            public bool IsBelowGlass;
            public bool IsSimpleBgEffect;
            public PptEffectData Effect;
        }

        private sealed class RawClickGroup
        {
            public int GroupTriggerType;
            public readonly HashSet<int> PreHiddenIds = new HashSet<int>();
            public readonly List<RawSeqItem> Items = new List<RawSeqItem>();
        }

        /// <summary>
        /// 判断一个底层动画是否适合做同段并发透明精灵合成（简单刚体/淡入淡出/缩放/旋转/动作路径）；
        /// 复杂的图表、SmartArt、按段落/按字文本动画、擦除/百叶窗/劈裂/轮子等滤镜遮罩动画交由 PPT 原生播放！
        /// </summary>
        private static bool IsSimpleBgAnimCandidate(dynamic ef, dynamic efShape, PptEffectData effData)
        {
            try
            {
                if ((int)efShape.HasChart == -1) return false;
            }
            catch { }
            try
            {
                if ((int)efShape.HasSmartArt == -1) return false;
            }
            catch { }
            try
            {
                // 按字/按字母动画不适合整块精灵模拟
                int tue = (int)ef.EffectInformation.TextUnitEffect;
                if (tue == 1 || tue == 2) return false;
            }
            catch { }
            try
            {
                // 按段落拆分的动画（Paragraph > 0）不适合整块精灵模拟
                if ((int)ef.Paragraph > 0) return false;
            }
            catch { }

            // 擦除(22)、劈裂(16)、百叶窗(3)、棋盘(5)、盒状(4)、轮子(21)、阶梯(17)、溶解(9)、百叶/形状/百叶窗等遮罩类不强行降级为淡入
            int et = effData.EffectType;
            if (et == 3 || et == 4 || et == 5 || et == 6 || et == 7 || et == 8 || et == 9 ||
                et == 11 || et == 12 || et == 14 || et == 16 || et == 17 || et == 18 || et == 19 ||
                et == 20 || et == 21 || et == 22 || et == 37 || et == 40)
            {
                return false;
            }
            return true;
        }

        private static void ExpandPoseBox(AnimFramePose ps, double padPt, ref double minX, ref double maxX, ref double minY, ref double maxY)
        {
            double ang = ps.RotDeg * Math.PI / 180.0;
            double ca = Math.Abs(Math.Cos(ang)), sa = Math.Abs(Math.Sin(ang));
            double hx = ps.W * 0.5 * ca + ps.H * 0.5 * sa + padPt;
            double hy = ps.W * 0.5 * sa + ps.H * 0.5 * ca + padPt;
            if (ps.Cx - hx < minX) minX = ps.Cx - hx;
            if (ps.Cx + hx > maxX) maxX = ps.Cx + hx;
            if (ps.Cy - hy < minY) minY = ps.Cy - hy;
            if (ps.Cy + hy > maxY) maxY = ps.Cy + hy;
        }

        private static bool PoseIntersectsBox(AnimFramePose ps, double minX, double maxX, double minY, double maxY)
        {
            double ang = ps.RotDeg * Math.PI / 180.0;
            double ca = Math.Abs(Math.Cos(ang)), sa = Math.Abs(Math.Sin(ang));
            double hx = ps.W * 0.5 * ca + ps.H * 0.5 * sa + 16.0;
            double hy = ps.W * 0.5 * sa + ps.H * 0.5 * ca + 16.0;
            return (ps.Cx + hx >= minX) && (ps.Cx - hx <= maxX) && (ps.Cy + hy >= minY) && (ps.Cy - hy <= maxY);
        }

        private static PptEffectData ParseEffect(dynamic ef)
        {
            int efType = 0; try { efType = (int)ef.EffectType; } catch { }
            bool isExit = false; try { isExit = (int)ef.Exit != 0; } catch { }
            dynamic timing = ef.Timing;
            int trig = 1; try { trig = (int)timing.TriggerType; } catch { }
            double delay = 0; try { delay = Math.Max(0.0, Convert.ToDouble(timing.TriggerDelayTime)); } catch { }
            double dur = 0.5;
            try
            {
                double rawDur = Convert.ToDouble(timing.Duration);
                if (!double.IsNaN(rawDur) && !double.IsInfinity(rawDur) && rawDur > 0.0005 && rawDur < 120.0)
                    dur = rawDur;
                else if (efType == 1) dur = 0.02;
                else if (efType == 62) dur = 0.65; // 透明强调默认 dur=Infinity → 给 0.65s 丝滑渐变
                else dur = 1.0;
            }
            catch { }

            double acc = 0, dec = 0;
            try { acc = Math.Max(0.0, Math.Min(1.0, Convert.ToDouble(timing.Accelerate))); } catch { }
            try { dec = Math.Max(0.0, Math.Min(1.0, Convert.ToDouble(timing.Decelerate))); } catch { }
            if (acc < 1e-4) { try { if ((int)timing.SmoothStart != 0) acc = 0.5; } catch { } }
            if (dec < 1e-4) { try { if ((int)timing.SmoothEnd != 0) dec = 0.5; } catch { } }

            bool bounce = false;
            try { bounce = Math.Abs(Convert.ToDouble(timing.BounceEnd)) > 1e-4; } catch { }
            bool autoRev = false; try { autoRev = (int)timing.AutoReverse != 0; } catch { }
            int rep = 1;
            try
            {
                double r = Convert.ToDouble(timing.RepeatCount);
                if (!double.IsNaN(r) && !double.IsInfinity(r) && r >= 1 && r <= 10) rep = (int)Math.Round(r);
            }
            catch { }

            double amt = 0;
            try { amt = Convert.ToDouble(ef.EffectParameters.Amount); } catch { }

            double[] targetRgb = null;
            try
            {
                int rgb = (int)ef.EffectParameters.Color2.RGB;
                if (rgb > 0) targetRgb = BgrIntToRgb(rgb);
            }
            catch { }

            var item = new PptEffectData
            {
                EffectType = efType,
                IsExit = isExit,
                TriggerType = trig,
                Delay = delay,
                Duration = dur,
                Accelerate = acc,
                Decelerate = dec,
                BounceEnd = bounce,
                AutoReverse = autoRev,
                RepeatCount = rep,
                Amount = amt,
                TargetColorRgb = targetRgb
            };

            bool hasMotion = false, hasFilter = false, hasSet = false;
            double maxBhEnd = 0.0;
            try
            {
                int bCnt = (int)ef.Behaviors.Count;
                for (int b = 1; b <= bCnt; b++)
                {
                    dynamic bh = ef.Behaviors.Item(b);
                    int bt = 0; try { bt = (int)bh.Type; } catch { continue; }
                    var bData = new PptBehaviorData { Type = bt };
                    try { bData.Delay = Math.Max(0.0, Convert.ToDouble(bh.Timing.TriggerDelayTime)); } catch { }
                    try
                    {
                        double bd = Convert.ToDouble(bh.Timing.Duration);
                        if (!double.IsNaN(bd) && !double.IsInfinity(bd) && bd > 0.0005 && bd < 120.0) bData.Duration = bd;
                    }
                    catch { }
                    try { bData.Accelerate = Math.Max(0.0, Math.Min(1.0, Convert.ToDouble(bh.Timing.Accelerate))); } catch { }
                    try { bData.Decelerate = Math.Max(0.0, Math.Min(1.0, Convert.ToDouble(bh.Timing.Decelerate))); } catch { }
                    try { bData.BounceEnd = Math.Abs(Convert.ToDouble(bh.Timing.BounceEnd)) > 1e-4; } catch { }
                    try { bData.AutoReverse = (int)bh.Timing.AutoReverse != 0; } catch { }
                    try
                    {
                        double br = Convert.ToDouble(bh.Timing.RepeatCount);
                        if (!double.IsNaN(br) && !double.IsInfinity(br) && br >= 1 && br <= 10) bData.RepeatCount = (int)Math.Round(br);
                    }
                    catch { }
                    try
                    {
                        int addv = (int)bh.Additive;
                        if (addv == 1 || addv == 2) bData.Additive = addv;
                    }
                    catch { }

                    double bhSpan = (bData.Duration > 0.0005 ? bData.Duration : 0.0) * (bData.AutoReverse ? 2.0 : 1.0) * Math.Max(1, bData.RepeatCount);
                    if (bData.Delay + bhSpan > maxBhEnd && bData.Delay + bhSpan < 60.0)
                        maxBhEnd = bData.Delay + bhSpan;

                    if (bt == 1)
                    {
                        string pathStr = "";
                        try { pathStr = Convert.ToString(bh.MotionEffect.Path); } catch { }
                        bData.MotionPath = VmlPath.Parse(pathStr);
                        if (bData.MotionPath == null)
                        {
                            double bx, by;
                            if (TryReadComDouble(() => bh.MotionEffect.ByX, out bx) | TryReadComDouble(() => bh.MotionEffect.ByY, out by))
                            {
                                double dx = bx / 100.0, dy = by / 100.0;
                                if (Math.Abs(dx) > 1e-5 || Math.Abs(dy) > 1e-5)
                                    bData.MotionPath = VmlPath.Parse(string.Format(CultureInfo.InvariantCulture, "M 0 0 L {0} {1} E", dx, dy));
                            }
                            if (bData.MotionPath == null)
                            {
                                double fx, fy, tx, ty;
                                if (TryReadComDouble(() => bh.MotionEffect.FromX, out fx) &&
                                    TryReadComDouble(() => bh.MotionEffect.FromY, out fy) &&
                                    TryReadComDouble(() => bh.MotionEffect.ToX, out tx) &&
                                    TryReadComDouble(() => bh.MotionEffect.ToY, out ty))
                                {
                                    bData.MotionPath = VmlPath.Parse(string.Format(CultureInfo.InvariantCulture, "M {0} {1} L {2} {3} E",
                                        fx / 100.0, fy / 100.0, tx / 100.0, ty / 100.0));
                                }
                            }
                        }
                        if (bData.MotionPath != null) hasMotion = true;
                    }
                    else if (bt == 2) // ColorEffect
                    {
                        item.HasColorEffect = true;
                        if (item.TargetColorRgb == null)
                        {
                            try
                            {
                                int rgb = (int)bh.ColorEffect.To.RGB;
                                if (rgb > 0) item.TargetColorRgb = BgrIntToRgb(rgb);
                            }
                            catch { }
                        }
                    }
                    else if (bt == 3)
                    {
                        double v;
                        if (TryReadComDouble(() => bh.ScaleEffect.ByX, out v)) { bData.ScaleByX = v; bData.HasScaleByX = true; }
                        if (TryReadComDouble(() => bh.ScaleEffect.ByY, out v)) { bData.ScaleByY = v; bData.HasScaleByY = true; }
                        if (TryReadComDouble(() => bh.ScaleEffect.FromX, out v)) { bData.ScaleFromX = v; bData.HasScaleFromX = true; }
                        if (TryReadComDouble(() => bh.ScaleEffect.FromY, out v)) { bData.ScaleFromY = v; bData.HasScaleFromY = true; }
                        if (TryReadComDouble(() => bh.ScaleEffect.ToX, out v)) { bData.ScaleToX = v; bData.HasScaleToX = true; }
                        if (TryReadComDouble(() => bh.ScaleEffect.ToY, out v)) { bData.ScaleToY = v; bData.HasScaleToY = true; }
                    }
                    else if (bt == 4)
                    {
                        double v;
                        if (TryReadComDouble(() => bh.RotationEffect.By, out v)) { bData.RotBy = v; bData.HasRotBy = true; }
                        if (TryReadComDouble(() => bh.RotationEffect.From, out v)) { bData.RotFrom = v; bData.HasRotFrom = true; }
                        if (TryReadComDouble(() => bh.RotationEffect.To, out v)) { bData.RotTo = v; bData.HasRotTo = true; }
                    }
                    else if (bt == 5)
                    {
                        try { bData.Property = (int)bh.PropertyEffect.Property; } catch { }
                        try { bData.PropFrom = Convert.ToString(bh.PropertyEffect.From, CultureInfo.InvariantCulture); } catch { }
                        try { bData.PropTo = Convert.ToString(bh.PropertyEffect.To, CultureInfo.InvariantCulture); } catch { }
                        try
                        {
                            int pc = (int)bh.PropertyEffect.Points.Count;
                            bool anyNegTime = false;
                            for (int p = 1; p <= pc; p++)
                            {
                                dynamic pt = bh.PropertyEffect.Points.Item(p);
                                double ptT = -1;
                                try { ptT = Convert.ToDouble(pt.Time); } catch { }
                                if (ptT < 0) anyNegTime = true;
                                bData.Points.Add(new PptPropPoint
                                {
                                    Time = ptT,
                                    Value = Convert.ToString(pt.Value, CultureInfo.InvariantCulture),
                                    Formula = Convert.ToString(pt.Formula, CultureInfo.InvariantCulture)
                                });
                            }
                            if (anyNegTime && bData.Points.Count > 1)
                            {
                                for (int p = 0; p < bData.Points.Count; p++)
                                    if (bData.Points[p].Time < 0) bData.Points[p].Time = (double)p / (bData.Points.Count - 1);
                            }
                            if (bData.Points.Count > 1)
                                bData.Points.Sort((a, c) => a.Time.CompareTo(c.Time));
                        }
                        catch { }
                    }
                    else if (bt == 7)
                    {
                        hasFilter = true;
                        try { bData.FilterReveal = (int)bh.FilterEffect.Reveal != 0; } catch { }
                        try { bData.FilterType = (int)bh.FilterEffect.Type; } catch { }
                    }
                    else if (bt == 8)
                    {
                        hasSet = true;
                        try
                        {
                            int sp = (int)bh.SetEffect.Property;
                            string sto = Convert.ToString(bh.SetEffect.To, CultureInfo.InvariantCulture) ?? "";
                            if (sp == 8)
                            {
                                if (sto.Equals("hidden", StringComparison.OrdinalIgnoreCase) || sto == "0") bData.SetVisibilityHidden = true;
                                else if (sto.Equals("visible", StringComparison.OrdinalIgnoreCase) || sto == "1") bData.SetVisibilityVisible = true;
                            }
                        }
                        catch { }
                    }

                    item.Behaviors.Add(bData);
                }
            }
            catch { }

            // 校准复合动画总时长（防止弹跳等多段 Behavior 动画被截断）
            if (maxBhEnd > item.Duration + 0.02 && maxBhEnd < 60.0)
                item.Duration = maxBhEnd;

            // 子 Behavior 按 Delay 稳定升序排序，保证多段接力 PropertyEffect（如弹跳退出 5 段 Y 曲线）顺次推进 curX/curY！
            if (item.Behaviors.Count > 1)
            {
                var indexed = new List<KeyValuePair<int, PptBehaviorData>>(item.Behaviors.Count);
                for (int k = 0; k < item.Behaviors.Count; k++) indexed.Add(new KeyValuePair<int, PptBehaviorData>(k, item.Behaviors[k]));
                indexed.Sort((a, b) =>
                {
                    int c = a.Value.Delay.CompareTo(b.Value.Delay);
                    return c != 0 ? c : a.Key.CompareTo(b.Key);
                });
                item.Behaviors.Clear();
                foreach (var kv in indexed) item.Behaviors.Add(kv.Value);
            }

            bool isEmphasis = (efType >= 54 && efType <= 82) && !isExit;
            item.IsEmphasis = isEmphasis;
            item.IsEntrance = !isExit && !hasMotion && !isEmphasis && (hasSet || hasFilter || (efType >= 1 && efType <= 53));
            item.KindLabel = hasMotion ? "动作路径" : (isExit ? "退出" : (isEmphasis ? "强调" : "进入"));
            item.FriendlyName = FriendlyEffectName(efType, hasMotion, isExit);
            return item;
        }

        private static bool TryReadComDouble(Func<object> getter, out double val)
        {
            val = 0;
            try
            {
                object raw = getter();
                if (raw == null || raw is DBNull) return false;
                double d = Convert.ToDouble(raw, CultureInfo.InvariantCulture);
                if (double.IsNaN(d) || double.IsInfinity(d) || Math.Abs(d) > 1e6) return false; // 过滤 ±3.4e38 哨兵值
                val = d;
                return true;
            }
            catch { return false; }
        }

        private static double[] BgrIntToRgb(int bgr)
        {
            int r = bgr & 0xFF;
            int g = (bgr >> 8) & 0xFF;
            int b = (bgr >> 16) & 0xFF;
            return new double[] { r / 255.0, g / 255.0, b / 255.0 };
        }

        private static double[] ReadOrigFillRgb(dynamic target)
        {
            if (target == null) return null;
            try
            {
                string raw = Convert.ToString(target.Tags["LG_Fill"]);
                if (string.IsNullOrEmpty(raw)) return null;
                var d = Json.Read(raw) as Dictionary<string, object>;
                if (d != null && d.ContainsKey("rgb"))
                {
                    int rgb = (int)GlassParams.ToD(d["rgb"], -1);
                    if (rgb >= 0) return BgrIntToRgb(rgb);
                }
            }
            catch { }
            return null;
        }

        private static string FriendlyEffectName(int t, bool hasMotion, bool isExit)
        {
            if (hasMotion)
            {
                if (t == 149) return "直线向右";
                if (t == 148) return "直线向上";
                if (t == 150) return "直线向下";
                if (t == 147) return "阶梯路径";
                if (t == 86) return "圆形路径";
                if (t == 116 || t == 115) return "弧线路径";
                return "动作路径";
            }
            switch (t)
            {
                case 1: return isExit ? "消失" : "出现";
                case 2: return isExit ? "飞出" : "飞入";
                case 10: return isExit ? "淡出" : "淡入";
                case 12: return isExit ? "切出" : "切入";
                case 15: return isExit ? "螺旋飞出" : "螺旋飞入";
                case 23: return isExit ? "缩放退出" : "基本缩放";
                case 26: return isExit ? "弹跳退出" : "弹跳";
                case 33: return isExit ? "旋转缩小退出" : "放大并旋转";
                case 39: return isExit ? "下浮退出" : "浮入";
                case 40: return "回旋";
                case 42: return isExit ? "浮出" : "下降进入";
                case 53: return isExit ? "滑出" : "缩放滑入";
                case 54: return "对象变色";
                case 56: return "颜色变淡";
                case 58: return "颜色加深";
                case 59: return "放大/缩小";
                case 60: return "补色强调";
                case 61: return "陀螺旋";
                case 62: return "透明变化";
                case 64: return "彩色脉冲";
                case 70: case 71: return "补色流光";
                case 72: return "对比色流光";
                case 73: return "玻璃加深";
                case 74: return "玻璃去色";
                case 75: return "呼吸脉冲";
                case 76: return "流光闪烁";
                case 78: return "玻璃变淡";
                case 80: return "跷跷板";
                case 81: return "波浪强调";
                case 82: return "摆动";
                default: return isExit ? "退出动画" : "动画效果";
            }
        }
    }
}
