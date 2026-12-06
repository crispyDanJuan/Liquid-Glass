using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Threading;
using System.Windows.Forms;
using LiquidGlass.Media;

namespace LiquidGlassAddin
{
    /// <summary>一次录制的运动描述（P1：直线/旋转 + 缓动）。</summary>
    internal class AnimSpec
    {
        public string Move = "right";   // right / left / up / down / spin
        public double DistPct = 55;     // 位移量，按幻灯片宽/高的百分比
        public double RotDeg = 0;       // 起止旋转差（度）
        public double Dur = 3.0;        // 秒（= 速度：位移 / 时长）
        public int Fps = 30;
        public string Ease = "inout";   // linear / in / out / inout
        public double EaseStrength = 1.0;   // 0 = 接近匀速，1 = 标准曲线
        public bool KeepOriginal = true;
    }

    /// <summary>录制所需的全部纯数据（不含 COM 对象，可以交给后台线程）。</summary>
    internal class AnimPlan
    {
        public string BgFull, BgCrop, Mp4;
        public double PxPerPt, Vx, Vy, Vw, Vh;
        public int PxW, PxH, Cw, Ch, Fps, Frames;
        public List<Dictionary<string, object>> Cards;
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
                    // 视频是嵌进 pptx 的，磁盘上的原件只用到"存盘"那一刻；留 7 天足够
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

        public void OnAnimHelp(object control)
        {
            SafeRun("动画说明", delegate
            {
                Msg("「录制动画」把选中的玻璃做成一段视频：\r\n\r\n"
                    + "1. 选中一块液态玻璃（或它下面的形状），点「录制动画」。\r\n"
                    + "2. 选方向、位移、旋转、时长，点「开始录制」。\r\n"
                    + "3. 录制完成后视频会贴在原位置，原玻璃自动隐藏。\r\n\r\n"
                    + "为什么是视频：玻璃的折射要逐帧重算，PowerPoint 自带的动画只能挪动一张静态图，"
                    + "折射会僵在原地。所以这里把每一帧都渲染出来再合成视频。\r\n\r\n"
                    + "注意：视频不透明，会盖住录制区域里原有的形状；放映时才播放，编辑视图是封面。");
            });
        }

        /* ---------------- 主流程 ---------------- */

        private static void RecordAnimation()
        {
            dynamic slide = CurrentSlide();
            if (slide == null) { Msg("先打开一页幻灯片。"); return; }

            dynamic glass = FirstSelectedGlass();
            if (glass == null)
            {
                // 选区里没有玻璃：自动重渲染是"删旧图插新图"，换图那一瞬间选区会被清掉。
                // 本页只有一块玻璃就直接用它，省得用户为了点个按钮还得重新点一次。
                var all = GlassShapes(slide, false);
                if (all.Count == 1) { glass = all[0]; Log("record: 无选区 → 用本页唯一那块玻璃"); }
                else if (all.Count > 1)
                {
                    Msg("本页有 " + all.Count + " 块玻璃。先选中要录的那一块，再点「录制动画」。");
                    return;
                }
                else
                {
                    Msg("先选中一块液态玻璃（或它下面的形状），再点「录制动画」。");
                    return;
                }
            }
            var info = ReadInfo(glass);
            if (info == null) { Msg("这块玻璃的数据不完整，先点「更新」重做一次。"); return; }

            dynamic pres = _app.ActivePresentation;
            double sw = (double)pres.PageSetup.SlideWidth;
            double sh = (double)pres.PageSetup.SlideHeight;

            var spec = AnimForm.Ask();
            if (spec == null) return;

            AnimPlan plan = BuildPlan(slide, glass, info, spec, sw, sh);
            RunWithProgress(plan, delegate { RenderPlan(plan); });
            ApplyPlan(slide, glass, plan, spec, false);
        }

        /// <summary>算好一切、导出背景（必须在 UI 线程，要碰 COM）。</summary>
        private static AnimPlan BuildPlan(dynamic slide, dynamic glass, GlassInfo info,
                                          AnimSpec spec, double sw, double sh)
        {
            var plan = new AnimPlan();
            plan.Fps = Math.Max(5, Math.Min(60, spec.Fps));

            int pxW, pxH;
            double pxPerPt = PixelScale(sw, sh, out pxW, out pxH);
            // 静态玻璃要 2880 才够清晰，视频用不着：限制到 1080p，编码快、体积小
            double cap = Math.Min(1920.0 / sw, 1080.0 / sh);
            if (pxPerPt > cap)
            {
                pxPerPt = cap;
                pxW = (int)Math.Round(sw * pxPerPt);
                pxH = (int)Math.Round(sh * pxPerPt);
            }
            plan.PxPerPt = pxPerPt; plan.PxW = pxW; plan.PxH = pxH;

            double L = info.Left, T = info.Top, W = info.Width, H = info.Height;
            dynamic target = FindShapeById(slide, info.TargetId);
            if (target != null)
            {
                try
                {
                    L = (double)target.Left; T = (double)target.Top;
                    W = (double)target.Width; H = (double)target.Height;
                }
                catch { }
            }
            if (W < 8 || H < 8) throw new Exception("玻璃尺寸异常，先点「更新」重做一次。");

            double dx = 0, dy = 0;
            switch (spec.Move)
            {
                case "right": dx = sw * spec.DistPct / 100.0; break;
                case "left": dx = -sw * spec.DistPct / 100.0; break;
                case "down": dy = sh * spec.DistPct / 100.0; break;
                case "up": dy = -sh * spec.DistPct / 100.0; break;
            }
            double rot = spec.RotDeg * Math.PI / 180.0;

            // 扫过的范围 = 起止两个旋转矩形的并集（位移单调，取两端就够）
            double c0x = L + W / 2, c0y = T + H / 2;
            double hx0 = W / 2, hy0 = H / 2;
            double hx1 = Math.Abs(W / 2 * Math.Cos(rot)) + Math.Abs(H / 2 * Math.Sin(rot));
            double hy1 = Math.Abs(W / 2 * Math.Sin(rot)) + Math.Abs(H / 2 * Math.Cos(rot));
            double mPt = MarginPx(info.Params, pxPerPt / 2.0) / pxPerPt;

            double minX = Math.Min(c0x - hx0, c0x + dx - hx1) - mPt;
            double maxX = Math.Max(c0x + hx0, c0x + dx + hx1) + mPt;
            double minY = Math.Min(c0y - hy0, c0y + dy - hy1) - mPt;
            double maxY = Math.Max(c0y + hy0, c0y + dy + hy1) + mPt;

            int x0 = Math.Max(0, (int)Math.Floor(minX * pxPerPt));
            int y0 = Math.Max(0, (int)Math.Floor(minY * pxPerPt));
            int x1 = Math.Min(pxW, (int)Math.Ceiling(maxX * pxPerPt));
            int y1 = Math.Min(pxH, (int)Math.Ceiling(maxY * pxPerPt));
            int cw = (x1 - x0) & ~1, ch = (y1 - y0) & ~1;   // H.264 要求偶数
            if (cw < 16 || ch < 16) throw new Exception("录制区域太小，先把玻璃挪进页面内。");
            plan.Cw = cw; plan.Ch = ch;
            plan.Vx = (double)x0 / pxPerPt; plan.Vy = (double)y0 / pxPerPt;
            plan.Vw = (double)cw / pxPerPt; plan.Vh = (double)ch / pxPerPt;

            /* 藏这块玻璃 + 它的目标形状：和静态管线一致 —— 目标形状（文字）要留在玻璃上面，
               不能被折进玻璃里，否则玻璃一动就拖着一团"糊掉的文字"跑。 */
            plan.BgFull = Path.Combine(WorkDir, "anim_bg_" + Guid.NewGuid().ToString("N") + ".jpg");
            var hidden = new List<KeyValuePair<dynamic, int>>();
            foreach (var hs in new dynamic[] { glass, target })
            {
                if (hs == null) continue;
                try
                {
                    int v = (int)hs.Visible;
                    hs.Visible = 0;
                    hidden.Add(new KeyValuePair<dynamic, int>(hs, v));
                }
                catch { }
            }
            try
            {
                slide.Export(plan.BgFull, "JPG", pxW, pxH);
            }
            finally
            {
                foreach (var kv in hidden) { try { kv.Key.Visible = kv.Value; } catch { } }
            }

            plan.BgCrop = Path.Combine(WorkDir, "anim_crop_" + Guid.NewGuid().ToString("N") + ".jpg");
            using (var bmp = new Bitmap(plan.BgFull))
            using (var crop = bmp.Clone(new Rectangle(x0, y0, cw, ch), PixelFormat.Format32bppArgb))
                SaveJpeg(crop, plan.BgCrop, 95);

            plan.Frames = Math.Max(2, (int)Math.Round(spec.Dur * plan.Fps));
            double k = pxPerPt / 2.0;
            double radiusPx = info.RadiusPt < 0 ? -1 : info.RadiusPt * pxPerPt;
            plan.Cards = new List<Dictionary<string, object>>(plan.Frames);
            for (int i = 0; i < plan.Frames; i++)
            {
                double t = (double)i / (plan.Frames - 1);
                double e = EaseAt(t, spec.Ease, spec.EaseStrength);
                double cx = (c0x + dx * e) * pxPerPt - x0;
                double cy = (c0y + dy * e) * pxPerPt - y0;
                var card = BuildCardDict(info.Params, k, cx, cy, W * pxPerPt, H * pxPerPt, radiusPx, info.ShapeCode);
                card["rot"] = rot * e;
                plan.Cards.Add(card);
            }

            plan.Mp4 = Path.Combine(AnimDir, "anim_" + DateTime.Now.ToString("yyyyMMdd_HHmmss_fff") + ".mp4");
            return plan;
        }

        /// <summary>
        /// 缓动曲线。t∈[0,1]，s∈[0,1] 是"强度"：0 就是匀速，1 是标准曲线。
        /// in  = 开头慢、末尾全速；out = 开头全速、末尾慢；inout = 两头都慢。
        /// </summary>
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

        /// <summary>逐帧渲染 + 编码（纯后台，不碰 COM）。</summary>
        private static void RenderPlan(AnimPlan plan)
        {
            var jpegs = Browser.ShotSequence(plan.BgCrop, plan.Cw, plan.Ch, plan.Cards, 0.92);
            if (jpegs.Count != plan.Cards.Count)
                throw new Exception("帧数不匹配：" + jpegs.Count + "/" + plan.Cards.Count);

            int bitrate = Math.Max(2000000, plan.Cw * plan.Ch * 6);
            using (var w = new Mp4Writer(plan.Mp4, plan.Cw, plan.Ch, plan.Fps, bitrate))
            {
                using (var bmp = new Bitmap(plan.Cw, plan.Ch, PixelFormat.Format32bppRgb))
                using (var g = Graphics.FromImage(bmp))
                {
                    foreach (var bytes in jpegs)
                    {
                        using (var ms = new MemoryStream(bytes))
                        using (var src = Image.FromStream(ms))
                            g.DrawImageUnscaled(src, 0, 0);
                        var data = bmp.LockBits(new Rectangle(0, 0, plan.Cw, plan.Ch),
                                                ImageLockMode.ReadOnly, PixelFormat.Format32bppRgb);
                        try { w.WriteFrame(data.Scan0, data.Stride); }
                        finally { bmp.UnlockBits(data); }
                    }
                }
            }
            if (!File.Exists(plan.Mp4)) throw new Exception("视频没有生成：" + plan.Mp4);
        }

        /// <summary>把视频贴回幻灯片（UI 线程）。</summary>
        private static void ApplyPlan(dynamic slide, dynamic glass, AnimPlan plan, AnimSpec spec, bool silent)
        {
            int oldZ = 0;
            try { oldZ = ZOf(glass); } catch { }

            dynamic video = slide.Shapes.AddMediaObject2(plan.Mp4, 0, -1, plan.Vx, plan.Vy, plan.Vw, plan.Vh);
            try { video.Name = "LiquidGlassAnim"; } catch { }
            try { video.AnimationSettings.PlaySettings.PlayOnEntry = -1; } catch { }
            try { if (oldZ > 0) SetZ(video, oldZ); } catch { }

            if (spec.KeepOriginal) { try { glass.Visible = 0; } catch { } }
            else { try { glass.Delete(); } catch { } }

            try { File.Delete(plan.BgFull); } catch { }
            try { File.Delete(plan.BgCrop); } catch { }

            Log("record ok frames=" + plan.Frames + " size=" + plan.Cw + "x" + plan.Ch + " -> " + plan.Mp4);
            if (silent) return;

            Msg("已生成 " + plan.Frames + " 帧 / " + (plan.Frames / (double)plan.Fps).ToString("0.0") + " 秒的动画视频。\r\n\r\n"
                + (spec.KeepOriginal ? "原玻璃已隐藏（在选择窗格里能恢复）。" : "原玻璃已删除。")
                + "\r\n视频只在放映时播放，编辑视图显示的是封面。");
        }

        /* ---------------- 进度窗口 + 后台线程 ---------------- */

        private class OwnerWindow : IWin32Window
        {
            public IntPtr Handle { get; set; }
        }

        private static void RunWithProgress(AnimPlan plan, Action work)
        {
            Exception err = null;
            using (var f = new AnimProgress(plan.Frames, plan.Cw, plan.Ch))
            {
                f.Shown += delegate
                {
                    var th = new Thread(delegate ()
                    {
                        try { work(); }
                        catch (Exception ex) { err = ex; Log("record " + ex); }
                        finally
                        {
                            try { f.BeginInvoke(new Action(f.Close)); } catch { }
                        }
                    });
                    th.IsBackground = true;
                    th.Start();
                };
                var owner = new OwnerWindow { Handle = PaneForm.PptHwnd() };
                if (owner.Handle != IntPtr.Zero) f.ShowDialog(owner);
                else f.ShowDialog();
            }
            if (err != null) throw new Exception(err.Message, err);
        }

        /* ---------------- 测试入口（无对话框、无提示框） ---------------- */

        /// <summary>诊断用：本进程里 Media Foundation 能不能建 SinkWriter。</summary>
        public string MfDiag()
        {
            try
            {
                int hr1 = LiquidGlass.Media.Mf.MFStartup(LiquidGlass.Media.Mf.MF_VERSION, 0);
                string tmp = Path.Combine(Path.GetTempPath(), "mfdiag_" + Guid.NewGuid().ToString("N") + ".mp4");
                LiquidGlass.Media.IMFSinkWriter w;
                int hr2 = LiquidGlass.Media.Mf.MFCreateSinkWriterFromURL(tmp, IntPtr.Zero, IntPtr.Zero, out w);
                try { if (w != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(w); } catch { }
                try { File.Delete(tmp); } catch { }
                return "startup=0x" + hr1.ToString("X8") + " sink=0x" + hr2.ToString("X8");
            }
            catch (Exception ex) { return "EX " + ex.Message; }
        }

        public string RecordAnimWithApp(object app, string move, double distPct, double rotDeg,
                                        double dur, string ease, double easeStrength, bool keep)
        {
            _app = app;
            try
            {
                dynamic slide = CurrentSlide();
                if (slide == null) return "ERR 没有幻灯片";
                dynamic glass = FirstSelectedGlass();
                if (glass == null) return "ERR 没有选中玻璃";
                var info = ReadInfo(glass);
                if (info == null) return "ERR 玻璃数据不完整";

                dynamic pres = _app.ActivePresentation;
                double sw = (double)pres.PageSetup.SlideWidth;
                double sh = (double)pres.PageSetup.SlideHeight;

                var spec = new AnimSpec
                {
                    Move = string.IsNullOrEmpty(move) ? "right" : move,
                    DistPct = distPct, RotDeg = rotDeg, Dur = dur,
                    Ease = string.IsNullOrEmpty(ease) ? "linear" : ease,
                    EaseStrength = easeStrength, KeepOriginal = keep
                };
                AnimPlan plan = BuildPlan(slide, glass, info, spec, sw, sh);
                RenderPlan(plan);
                ApplyPlan(slide, glass, plan, spec, true);
                return "ok frames=" + plan.Frames + " px=" + plan.Cw + "x" + plan.Ch
                       + " pt=" + plan.Vw.ToString("0.0") + "x" + plan.Vh.ToString("0.0")
                       + " file=" + plan.Mp4;
            }
            catch (Exception ex)
            {
                Log("record test " + ex);
                return "ERR " + ex.Message;
            }
        }
    }
}
