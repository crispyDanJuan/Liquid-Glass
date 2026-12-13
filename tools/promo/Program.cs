using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
using System.Globalization;
using System.IO;
using LiquidGlass.Media;
using LiquidGlassAddin;

namespace LiquidGlassAddin
{
    internal static class GlassParams
    {
        internal static double ToD(object o, double def)
        {
            if (o == null) return def;
            try { return Convert.ToDouble(o, CultureInfo.InvariantCulture); }
            catch { return def; }
        }
    }
}

namespace LiquidGlassPromo
{
    internal static class Program
    {
        private const int W = 1920;
        private const int H = 1080;
        private const int FPS = 60;
        private const int V_BITRATE = 16000000;
        private const int A_BITRATE_BPS = 24000; // 192 kbps AAC

        private const string DefaultBgm = @"F:\我的文件\歌曲\高级歌曲\Intro - The xx.flac";
        private const double TargetDurationSec = 79.0;

        // 11 幕精准时间轴（与 Intro - The xx 鼓点 22s / 合成器 38s / 高潮 66-78s 对齐）
        private static readonly double[] SceneStarts = {
            0.0,   // 1: Kinetic Opener (v5.1)
            4.2,   // 2: 教学 01 · 一键应用玻璃
            9.8,   // 3: 教学 02 · 拖动、Ctrl+C/V 复制 & 打字不打断/不丢选区
            16.0,  // 4: 教学 02 · 16 项光影参数面板
            22.0,  // 5: 九种材质 Bento (22s 鼓点切入)
            29.5,  // 6: 教学 03 · 录制 PPT 动画 & 多段零重影接棒
            38.0,  // 7: v5.1 新功能 · 改动画窗格点「更新视频」(38s 音轨推进)
            46.5,  // 8: v5.1 新功能 · 点「删除视频」无损恢复原玻璃
            54.0,  // 9: 教学 04 · 页面切换 Morph + 节奏三连拍
            65.0,  // 10: 跨机免插件放映 + v5.1 双版本对比 & 安装教学
            73.0   // 11: Keynote Finale (v5.1)
        };

        private static readonly double[] KeyframeTimes = {
            2.1, 7.3, 13.5, 19.6,
            26.2, 34.5, 42.6, 50.8,
            58.2, 62.5, 70.2, 75.5
        };

        // 共享 v5.1 原生 Ribbon 10 键坐标，确保鼠标点击严丝合缝
        private static readonly float[] RibbonBtnXs = {
            76f, 166f, 256f,    // 玻璃：应用玻璃、刷新背景、移除玻璃
            368f,               // 预设样式：样式预设
            482f, 574f,         // 参数与层级：参数面板、上/下移
            692f, 784f, 876f, 968f // 动画与切换：录制动画、更新视频(new)、页面切换、删除视频(new)
        };
        private const float RibbonBtnY = 160f;

        private static string _root;
        private static string _outDir;
        private static PrivateFontCollection _pfc;
        private static FontFamily _ffSemi, _ffMed, _ffReg, _ffLight;
        private static Bitmap _photoBg;
        private static double _totalDur;

        private static int Main(string[] args)
        {
            _root = Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, @"..\..\.."));
            if (!Directory.Exists(Path.Combine(_root, "studio")))
                _root = @"G:\AI\WBD_LiquidGlass";
            _outDir = Path.Combine(_root, "out");
            Directory.CreateDirectory(_outDir);

            if (args.Length >= 2 && args[0] == "--probe")
            {
                for (int ai = 1; ai < args.Length; ai++)
                {
                    if (!File.Exists(args[ai])) continue;
                    var ad = AudioMf.DecodeAudio(args[ai], FPS);
                    Console.WriteLine("=== " + Path.GetFileName(args[ai]) + " (" + ad.DurationSec.ToString("0.00") + "s) ===");
                    int secs = (int)Math.Floor(ad.DurationSec);
                    var line = new System.Text.StringBuilder();
                    for (int s = 0; s < secs; s += 2)
                    {
                        double sumE = 0, maxP = 0; int cnt = 0;
                        for (int f = s * FPS; f < Math.Min(ad.Energy.Length, (s + 2) * FPS); f++)
                        {
                            sumE += ad.Energy[f];
                            if (ad.Punch[f] > maxP) maxP = ad.Punch[f];
                            cnt++;
                        }
                        double avgE = cnt > 0 ? sumE / cnt : 0;
                        line.AppendFormat("{0,3}s:{1:0.00}/{2:0.00} ", s, avgE, maxP);
                        if (((s / 2) + 1) % 8 == 0) { Console.WriteLine(line.ToString()); line.Clear(); }
                    }
                    if (line.Length > 0) Console.WriteLine(line.ToString());
                }
                try { Mf.MFShutdown(); } catch { }
                return 0;
            }

            string bgmPath = args.Length > 0 && File.Exists(args[0]) ? args[0] : DefaultBgm;
            if (!File.Exists(bgmPath))
            {
                Console.Error.WriteLine("Audio file not found: " + bgmPath);
                return 2;
            }

            LoadFonts();
            string photoPath = Path.Combine(_root, @"studio\assets\bg-photo.jpg");
            if (File.Exists(photoPath))
            {
                using (var rawPhoto = new Bitmap(photoPath))
                {
                    _photoBg = new Bitmap(W, H, PixelFormat.Format32bppArgb);
                    using (var g = CreateGraphics(_photoBg))
                        g.DrawImage(rawPhoto, 0, 0, W, H);
                }
            }

            Console.WriteLine("Decoding audio: " + bgmPath);
            var audio = AudioMf.DecodeAudio(bgmPath, FPS, startSec: 0.0, maxDurSec: TargetDurationSec, fadeInSec: 0.20, fadeOutSec: 2.50);
            _totalDur = audio.DurationSec;
            int totalFrames = Math.Max(1, (int)Math.Round(_totalDur * FPS));
            Console.WriteLine(string.Format("Audio: {0:0.00}s, {1} Hz, {2} ch, {3} frames @ {4}fps",
                _totalDur, audio.SampleRate, audio.Channels, totalFrames, FPS));

            var bg1Bmp = BuildAct1Background(); var bg1 = NativeGlassEngine.BgraSurface.FromBitmap(bg1Bmp);
            var bg5Bmp = BuildNineMaterialsBg(); var bg5 = NativeGlassEngine.BgraSurface.FromBitmap(bg5Bmp);
            var bg6Bmp = BuildAct6ChoreographyBg(); var bg6 = NativeGlassEngine.BgraSurface.FromBitmap(bg6Bmp);
            var bg9Bmp = BuildFinaleBg(); var bg9 = NativeGlassEngine.BgraSurface.FromBitmap(bg9Bmp);

            var sess = new NativeGlassEngine.Session(bg1);
            var frameBmp = new Bitmap(W, H, PixelFormat.Format32bppArgb);
            var prevBmp = new Bitmap(W, H, PixelFormat.Format32bppArgb);
            var keyframes = new List<Bitmap>();
            int nextKf = 0;

            string mp4Path = Path.Combine(_outDir, "LiquidGlass_v5.1_Promo.mp4");
            if (File.Exists(mp4Path)) File.Delete(mp4Path);

            var sw = Stopwatch.StartNew();
            int audioOffset = 0;
            int chunkBytes = 1024 * audio.Channels * 2;

            try
            {
                using (var writer = new AvMp4Writer(mp4Path, W, H, FPS, V_BITRATE, audio.SampleRate, audio.Channels, A_BITRATE_BPS))
                {
                    for (int f = 0; f < totalFrames; f++)
                    {
                        double t = (double)f / FPS;
                        float energy = f < audio.Energy.Length ? audio.Energy[f] : 0f;
                        float punch = f < audio.Punch.Length ? audio.Punch[f] : 0f;

                        int sc = SceneIndex(t);
                        double scStart = SceneStarts[sc];
                        double scEnd = sc < SceneStarts.Length - 1 ? SceneStarts[sc + 1] : _totalDur;
                        double u = Clamp01((t - scStart) / Math.Max(0.01, scEnd - scStart));

                        RenderScene(sc, u, t, energy, punch, sess, bg1, bg5, bg6, bg9, frameBmp);

                        double fadeWin = sc == 8 ? 0.18 : 0.26;
                        double intoSc = t - scStart;
                        if (sc > 0 && intoSc < fadeWin)
                        {
                            double alpha = EaseInOutCubic(intoSc / fadeWin);
                            double pStart = SceneStarts[sc - 1];
                            double pU = Clamp01((t - pStart) / Math.Max(0.01, scStart - pStart));
                            RenderScene(sc - 1, pU, t, energy, punch, sess, bg1, bg5, bg6, bg9, prevBmp);
                            BlendBitmaps(prevBmp, frameBmp, (float)alpha);
                        }

                        if (t < 0.25)
                            ApplyGlobalBrightness(frameBmp, (float)EaseOutCubic(t / 0.25));
                        else if (t > _totalDur - 1.0)
                            ApplyGlobalBrightness(frameBmp, (float)EaseOutCubic((_totalDur - t) / 1.0));

                        if (nextKf < KeyframeTimes.Length && t >= KeyframeTimes[nextKf])
                        {
                            keyframes.Add((Bitmap)frameBmp.Clone());
                            nextKf++;
                        }

                        var data = frameBmp.LockBits(new Rectangle(0, 0, W, H), ImageLockMode.ReadOnly, PixelFormat.Format32bppRgb);
                        try { writer.WriteVideoFrame(data.Scan0, data.Stride); }
                        finally { frameBmp.UnlockBits(data); }

                        while (audioOffset < audio.PcmBytes.Length && writer.AudioTime100ns <= writer.VideoTime100ns)
                        {
                            int n = Math.Min(chunkBytes, audio.PcmBytes.Length - audioOffset);
                            writer.WriteAudioChunk(audio.PcmBytes, audioOffset, n);
                            audioOffset += n;
                        }

                        if (f % 180 == 0 || f == totalFrames - 1)
                            Console.WriteLine(string.Format("  [{0,4}/{1}] t={2:0.0}s scene={3} E={4:0.00} P={5:0.00} elapsed={6:0.0}s",
                                f + 1, totalFrames, t, sc + 1, energy, punch, sw.Elapsed.TotalSeconds));
                    }

                    while (audioOffset < audio.PcmBytes.Length)
                    {
                        int n = Math.Min(chunkBytes, audio.PcmBytes.Length - audioOffset);
                        writer.WriteAudioChunk(audio.PcmBytes, audioOffset, n);
                        audioOffset += n;
                    }
                    writer.Finish();
                }
            }
            finally
            {
                try { Mf.MFShutdown(); } catch { }
            }

            if (keyframes.Count > 0)
            {
                string montagePath = Path.Combine(_outDir, "promo_v51_montage.png");
                SaveMontage4x3(keyframes, montagePath);
                foreach (var k in keyframes) k.Dispose();
                Console.WriteLine("Saved montage: " + montagePath);
            }

            frameBmp.Dispose(); prevBmp.Dispose();
            bg1Bmp.Dispose(); bg5Bmp.Dispose(); bg6Bmp.Dispose(); bg9Bmp.Dispose();
            if (_photoBg != null) _photoBg.Dispose();
            if (_pfc != null) _pfc.Dispose();

            var fi = new FileInfo(mp4Path);
            Console.WriteLine("DONE: " + mp4Path + " (" + (fi.Length / (1024.0 * 1024.0)).ToString("0.00") + " MB) in " + sw.Elapsed.TotalSeconds.ToString("0.1") + "s");
            return 0;
        }

        private static int SceneIndex(double t)
        {
            for (int i = SceneStarts.Length - 1; i >= 0; i--)
                if (t >= SceneStarts[i]) return i;
            return 0;
        }

        private static void RenderScene(
            int sc, double u, double globalT, float energy, float punch,
            NativeGlassEngine.Session sess,
            NativeGlassEngine.BgraSurface bg1,
            NativeGlassEngine.BgraSurface bg5,
            NativeGlassEngine.BgraSurface bg6,
            NativeGlassEngine.BgraSurface bg9,
            Bitmap dst)
        {
            switch (sc)
            {
                case 0: RenderScene1Opener(u, energy, punch, sess, bg1, dst); break;
                case 1: RenderScene2ApplyClick(u, punch, sess, dst); break;
                case 2: RenderScene3DragCopyStability(u, punch, sess, dst); break;
                case 3: RenderScene4ParamPanel(u, energy, punch, sess, dst); break;
                case 4: RenderScene5NineMaterials(u, energy, punch, sess, bg5, dst); break;
                case 5: RenderScene6AnimChoreo(u, energy, punch, sess, bg6, dst); break;
                case 6: RenderScene7UpdateVideo(u, energy, punch, sess, dst); break;
                case 7: RenderScene8DeleteRestore(u, energy, punch, sess, dst); break;
                case 8: RenderScene9TransitionAndRhythm(u, globalT, energy, punch, sess, dst); break;
                case 9: RenderScene10PortableAndEditions(u, punch, sess, dst); break;
                default: RenderScene11Finale(u, energy, punch, sess, bg9, dst); break;
            }
        }

        /* ================================================================
           Scene 1 (0.0 - 4.2s): Kinetic Opener (v5.1)
           ================================================================ */
        private static void RenderScene1Opener(double u, float energy, float punch,
            NativeGlassEngine.Session sess, NativeGlassEngine.BgraSurface bg, Bitmap dst)
        {
            sess.SetBackground(bg);
            double e = EaseAppleMorph(u);
            double cx = 250.0 + (1670.0 - 250.0) * e;
            double cy = H / 2.0 - 20.0 + Math.Sin(u * Math.PI * 2.0) * 16.0;
            double d = 390.0 + punch * 26.0;

            var card = StandardGlass(cx, cy, d, d, d * 0.5, 2.0, 1, -80.0 + u * 160.0);
            card["mag"] = 0.055 + punch * 0.03;
            card["bezel"] = 26.0;
            card["thickness"] = 60.0;
            card["dispersion"] = 0.30 + punch * 0.22;
            card["spec"] = 1.35 + energy * 0.45;
            card["opacity"] = SmoothStep(0.0, 0.08, u);

            CopyPixelsToBitmap(sess.RenderOpaqueFrame(card), dst);

            using (var g = CreateGraphics(dst))
            {
                double a = SmoothStep(0.10, 0.35, u);
                DrawBadgePill(g, "全新发布 · v5.1", W / 2f, 240f, Color.FromArgb(0, 122, 255), a);
                DrawText(g, "PowerPoint，从此通透。", _ffMed, 38f, Color.FromArgb((int)(a * 200), 68, 72, 82),
                    W / 2f, H / 2f + 178f, StringAlignment.Center);
            }
        }

        /* ================================================================
           Scene 2 (4.2 - 9.8s): 教学 01 · 选中形状 → 点「应用玻璃」
           ================================================================ */
        private static void RenderScene2ApplyClick(double u, float punch,
            NativeGlassEngine.Session sess, Bitmap dst)
        {
            bool clicked = u >= 0.42;
            double press = (u >= 0.36 && u <= 0.48) ? Math.Sin((u - 0.36) / 0.12 * Math.PI) : 0.0;
            double burst = clicked ? SpringOut(Clamp01((u - 0.42) / 0.30)) : 0.0;

            float slideX = 285f, slideY = 262f, slideW = 1580f, slideH = 740f;
            float cardCx = slideX + slideW * 0.5f, cardCy = slideY + slideH * 0.5f;

            using (var bgBmp = new Bitmap(W, H, PixelFormat.Format32bppArgb))
            {
                using (var g = CreateGraphics(bgBmp))
                {
                    DrawNativePowerPointShell(g, activeBtnIndex: 0, pressAmount: press, slideThumbIndex: 1);
                    DrawNativeSlideCanvas(g, slideX, slideY, slideW, slideH, showPhoto: true);
                    if (!clicked)
                    {
                        using (var br = new SolidBrush(Color.FromArgb(245, 22, 54, 128)))
                            FillRoundedRect(g, br, cardCx - 350f, cardCy - 165f, 700f, 330f, 44f);
                        DrawText(g, "Liquid Glass", _ffSemi, 76f, Color.White, cardCx, cardCy, StringAlignment.Center);
                    }
                }
                sess.SetBackground(NativeGlassEngine.BgraSurface.FromBitmap(bgBmp));
            }

            if (clicked)
            {
                double scale = 0.94 + 0.06 * burst;
                var card = StandardGlass(cardCx, cardCy, 700.0 * scale, 330.0 * scale, 48.0, 4.0, 0, -55.0 + (u - 0.42) * 90.0);
                card["bezel"] = 24.0; card["thickness"] = 58.0; card["spec"] = 1.45; card["opacity"] = Clamp01(burst * 1.3);
                CopyPixelsToBitmap(sess.RenderOpaqueFrame(card), dst);
            }
            else
            {
                CopyPixelsToBitmap(sess.Bg.Pixels, dst);
            }

            using (var g = CreateGraphics(dst))
            {
                if (clicked)
                {
                    double ta = SmoothStep(0.42, 0.58, u);
                    DrawText(g, "Liquid Glass", _ffSemi, 76f, Color.FromArgb((int)(ta * 250), 255, 255, 255),
                        cardCx, cardCy, StringAlignment.Center);
                }

                // 教学提示胶囊（顶部右对齐，不遮挡 Ribbon 按钮）
                DrawTitlePill(g, "一点，就通透。", 1660f, 156f, 360f);
                DrawTutorialBar(g, "教学 01",
                    clicked ? "文字留在玻璃上方 · 双击可照常修改" : "选中任意形状（圆角矩形 / 圆形 / 文本框）→ 点「应用玻璃」",
                    slideX + slideW * 0.5f, 945f, 1.0);

                float bx = RibbonBtnXs[0], by = RibbonBtnY;
                double curT = EaseOutCubic(Clamp01(u / 0.36));
                float mx = (float)Lerp(cardCx, bx, curT);
                float my = (float)Lerp(cardCy, by, curT);
                if (u > 0.58)
                {
                    double outT = EaseInOutCubic(Clamp01((u - 0.58) / 0.35));
                    mx = (float)Lerp(bx, cardCx, outT);
                    my = (float)Lerp(by, cardCy, outT);
                }
                if (u >= 0.40 && u <= 0.65)
                {
                    double rip = (u - 0.40) / 0.25;
                    float rr = (float)(18 + rip * 54);
                    using (var pen = new Pen(Color.FromArgb((int)((1.0 - rip) * 200), 196, 62, 28), 4f))
                        g.DrawEllipse(pen, bx - rr, by - rr, rr * 2, rr * 2);
                }
                DrawCursor(g, mx, my, press > 0.25);
            }
        }

        /* ================================================================
           Scene 3 (9.8 - 16.0s): 教学 02 · 拖动、复制与编辑/选区稳定性升级
           ================================================================ */
        private static void RenderScene3DragCopyStability(double u, float punch,
            NativeGlassEngine.Session sess, Bitmap dst)
        {
            using (var bgBmp = new Bitmap(W, H, PixelFormat.Format32bppArgb))
            {
                using (var g = CreateGraphics(bgBmp))
                {
                    if (_photoBg != null) g.DrawImage(_photoBg, 0, 0, W, H);
                    using (var br = new SolidBrush(Color.FromArgb(46, 0, 0, 0)))
                        g.FillRectangle(br, 0, 0, W, H);

                    using (var b2 = new SolidBrush(Color.FromArgb(228, 10, 118, 255)))
                        FillRoundedRect(g, b2, 1110f, 195f, 650f, 680f, 52f);
                    DrawText(g, "Gemini 4", _ffSemi, 116f, Color.White, 1435f, 445f, StringAlignment.Center);
                    DrawText(g, "DeepSeek V4.1", _ffMed, 48f, Color.FromArgb(235, 225, 240, 255), 1435f, 575f, StringAlignment.Center);
                    DrawText(g, "Kimi K3.1 Pro", _ffMed, 48f, Color.FromArgb(235, 225, 240, 255), 1435f, 650f, StringAlignment.Center);
                }
                sess.SetBackground(NativeGlassEngine.BgraSurface.FromBitmap(bgBmp));
            }

            double dragT = EaseInOutCubic(Clamp01(u / 0.42));
            double x1 = Lerp(420, 720, dragT);
            double y1 = Lerp(580, 495, dragT);
            var c1 = StandardGlass(x1, y1, 530, 320, 56, 4.0, 0, -55 + u * 40);
            c1["bezel"] = 24.0; c1["spec"] = 1.35;

            var list = new List<Dictionary<string, object>> { c1 };
            bool pasted = u >= 0.48;
            double pop = pasted ? SpringOut(Clamp01((u - 0.48) / 0.28)) : 0.0;
            double x2 = Lerp(x1 + 30, 1390, EaseOutExpo(Clamp01((u - 0.50) / 0.32)));
            double y2 = Lerp(y1 + 30, 550, EaseOutExpo(Clamp01((u - 0.50) / 0.32)));
            if (pasted)
            {
                var c2 = StandardGlass(x2, y2, 520 * (0.9 + 0.1 * pop), 320 * (0.9 + 0.1 * pop), 56, 4.0, 0, -45 + u * 60);
                c2["bezel"] = 24.0; c2["spec"] = 1.45; c2["opacity"] = Clamp01(pop * 1.4);
                list.Add(c2);
            }

            CopyPixelsToBitmap(sess.RenderCardsOpaqueFrame(list), dst);

            using (var g = CreateGraphics(dst))
            {
                string headline = pasted ? "复制，连光影一起。" : "拖到哪，折射到哪。";
                DrawText(g, headline, _ffSemi, 68f, Color.FromArgb(110, 0, 0, 0), W / 2f, 108f, StringAlignment.Center);
                DrawText(g, headline, _ffSemi, 68f, Color.White, W / 2f, 104f, StringAlignment.Center);

                // 若在复制落定后，展示 v5.1 选区锁定框与打字光标
                if (pasted && u > 0.72)
                {
                    float bx = (float)(x2 - 260), by = (float)(y2 - 160), bw = 520f, bh = 320f;
                    using (var sp = new Pen(Color.FromArgb(220, 255, 255, 255), 2f) { DashStyle = DashStyle.Dash })
                        g.DrawRectangle(sp, bx, by, bw, bh);
                    float[] hx = { bx, bx + bw * 0.5f, bx + bw };
                    float[] hy = { by, by + bh * 0.5f, by + bh };
                    for (int xi = 0; xi < 3; xi++)
                        for (int yi = 0; yi < 3; yi++)
                        {
                            if (xi == 1 && yi == 1) continue;
                            using (var hb = new SolidBrush(Color.White))
                                g.FillEllipse(hb, hx[xi] - 6f, hy[yi] - 6f, 12f, 12f);
                            using (var hp = new Pen(Color.FromArgb(10, 132, 255), 2f))
                                g.DrawEllipse(hp, hx[xi] - 6f, hy[yi] - 6f, 12f, 12f);
                        }
                }

                if (u < 0.46)
                    DrawCursor(g, (float)x1 + 115f, (float)y1 + 65f, u > 0.05 && u < 0.42);
                else
                    DrawCursor(g, (float)x2 + 115f, (float)y2 + 65f, false);

                if (u >= 0.44 && u <= 0.72)
                {
                    double ka = 1.0 - Math.Abs(u - 0.58) / 0.14;
                    DrawKeycapPill(g, "Ctrl + C   →   Ctrl + V", W / 2f, 895f, Clamp01(ka));
                }

                // 底部稳定教学 + v5.1 稳定性修复亮点
                string tag = u >= 0.62 ? "v5.1 稳定升级" : "日常操作";
                string tip = u >= 0.62
                    ? "打字编辑文字不打断 · 刷新重渲染后自动保留原选区"
                    : "直接拖动可实时预览位置 · 同页或跨页 Ctrl+C / Ctrl+V 自动刷新背景";
                DrawTutorialBar(g, tag, tip, W / 2f, 995f, 1.0);
            }
        }

        /* ================================================================
           Scene 4 (16.0 - 22.0s): 教学 02 · 原生右侧 16 项参数面板
           ================================================================ */
        private static void RenderScene4ParamPanel(double u, float energy, float punch,
            NativeGlassEngine.Session sess, Bitmap dst)
        {
            using (var bgBmp = new Bitmap(W, H, PixelFormat.Format32bppArgb))
            {
                using (var g = CreateGraphics(bgBmp))
                {
                    if (_photoBg != null) g.DrawImage(_photoBg, 0, 0, W, H);
                    using (var br = new SolidBrush(Color.FromArgb(62, 8, 12, 24)))
                        g.FillRectangle(br, 0, 0, W, H);
                }
                sess.SetBackground(NativeGlassEngine.BgraSurface.FromBitmap(bgBmp));
            }

            double blurNorm = SmoothStep(0.06, 0.36, u) * (1.0 - SmoothStep(0.42, 0.60, u));
            double dispNorm = SmoothStep(0.32, 0.68, u);
            double tintMix = SmoothStep(0.64, 0.88, u);

            double blurVal = blurNorm * 32.0;
            double dispVal = 0.20 + dispNorm * 0.75;
            double tintAmt = Lerp(0.04, 0.28, tintMix);
            double[] tintCol = { Lerp(1.0, 0.45, tintMix), Lerp(1.0, 0.80, tintMix), 1.0 };

            var hero = StandardGlass(720.0, 540.0, 790.0, 445.0, 64.0, 4.0, 0, -55 + u * 80);
            hero["blur"] = blurVal;
            hero["dispersion"] = dispVal;
            hero["dispDepth"] = 0.18 + dispVal * 0.38;
            hero["bezel"] = 24 + dispVal * 12;
            hero["thickness"] = 54 + dispVal * 30;
            hero["tint"] = tintAmt;
            hero["tintColor"] = tintCol;
            hero["spec"] = 1.35 + energy * 0.25;

            CopyPixelsToBitmap(sess.RenderOpaqueFrame(hero), dst);

            using (var g = CreateGraphics(dst))
            {
                DrawText(g, "16 项光影，随手一调。", _ffSemi, 68f, Color.FromArgb(110, 0, 0, 0), 720f, 134f, StringAlignment.Center);
                DrawText(g, "16 项光影，随手一调。", _ffSemi, 68f, Color.White, 720f, 130f, StringAlignment.Center);

                DrawText(g, "所调，即所见。", _ffSemi, 62f, Color.White, 720f, 515f, StringAlignment.Center);
                string stat = string.Format("模糊 {0:0}  ·  色散 {1:0.00}  ·  着色 {2:0}%", blurVal, dispVal, tintAmt * 100);
                DrawText(g, stat, _ffMed, 30f, Color.FromArgb(230, 238, 245, 255), 720f, 595f, StringAlignment.Center);

                DrawTutorialBar(g, "教学 02", "打开「参数面板」实时拉动滑块 · 双击参数名一键恢复默认", 720f, 965f, 1.0);

                double panelIn = EaseOutExpo(Clamp01(u / 0.18));
                float px = (float)Lerp(W + 20, W - 450, panelIn);
                float py = 65f, pw = 410f, ph = 950f;
                float sx = px + 32f, sw = pw - 64f;
                float trackY1 = py + 225f;
                float trackY2 = py + 360f;
                float trackY3 = py + 495f;
                float swatchY = py + 715f;
                float swatch2X = sx + 2f * 58f + 22f;
                float swatch2Cy = swatchY + 22f;

                DrawNativeParamPane(g, px, py, pw, ph, sx, sw, trackY1, trackY2, trackY3, swatchY,
                    blurNorm, dispNorm, tintMix);

                float k1x = sx + (float)(sw * blurNorm);
                float k2x = sx + (float)(sw * dispNorm);
                float mx, my;
                bool pressed;
                if (u < 0.36)
                {
                    mx = k1x; my = trackY1; pressed = u > 0.06;
                }
                else if (u < 0.64)
                {
                    double m = SmoothStep(0.36, 0.44, u);
                    mx = (float)Lerp(k1x, k2x, m);
                    my = (float)Lerp(trackY1, trackY2, m);
                    pressed = u > 0.44;
                }
                else
                {
                    double m = SmoothStep(0.64, 0.76, u);
                    mx = (float)Lerp(k2x, swatch2X, m);
                    my = (float)Lerp(trackY2, swatch2Cy, m);
                    pressed = u > 0.76 && u < 0.86;
                    if (u >= 0.76 && u <= 0.96)
                    {
                        double rip = (u - 0.76) / 0.20;
                        float rr = (float)(16 + rip * 42);
                        using (var pen = new Pen(Color.FromArgb((int)((1.0 - rip) * 220), 196, 62, 28), 3.5f))
                            g.DrawEllipse(pen, swatch2X - rr, swatch2Cy - rr, rr * 2, rr * 2);
                    }
                }
                DrawCursor(g, mx, my, pressed);
            }
        }

        /* ================================================================
           Scene 5 (22.0 - 29.5s): 9 套预设材质 Bento (鼓点切入!)
           ================================================================ */
        private static void RenderScene5NineMaterials(double u, float energy, float punch,
            NativeGlassEngine.Session sess, NativeGlassEngine.BgraSurface bg, Bitmap dst)
        {
            sess.SetBackground(bg);

            string[] names = {
                "标准玻璃", "磨砂玻璃", "水晶高透",
                "烟熏深色", "胶囊按钮", "白雾面板",
                "冰晶",     "液态金属", "玻璃砖"
            };

            var cards = new List<Dictionary<string, object>>(9);
            var cxs = new double[9];
            var cys = new double[9];
            double sweepIdx = (u - 0.38) / 0.54 * 8.0;

            for (int i = 0; i < 9; i++)
            {
                int col = i % 3;
                int row = i / 3;
                double appear = SpringOut(Clamp01((u - i * 0.038) / 0.20));
                double w = (i == 4) ? 430.0 : 475.0;
                double h = (i == 4) ? 148.0 : 204.0;
                double r = (i == 4) ? 74.0 : 38.0;
                double corner = (i == 4) ? 2.0 : 4.0;

                double cx = 420.0 + col * 540.0;
                double cy = 320.0 + row * 255.0 + (1.0 - appear) * 55.0;
                double focusBoost = u > 0.38 ? Math.Max(0.0, 1.0 - Math.Abs(sweepIdx - i) * 0.7) : 0.0;
                double sc = (0.86 + 0.14 * appear) * (1.0 + focusBoost * 0.045 + punch * 0.015);
                cxs[i] = cx; cys[i] = cy;

                var c = PresetCard(names[i], cx, cy, w * sc, h * sc, r * sc, corner, -60.0 + u * 120.0 + i * 18.0);
                c["spec"] = Convert.ToDouble(c["spec"]) * (1.0 + focusBoost * 0.45 + energy * 0.15);
                c["opacity"] = SmoothStep(0.0, 0.14, u - i * 0.038);
                cards.Add(c);
            }

            CopyPixelsToBitmap(sess.RenderCardsOpaqueFrame(cards), dst);

            using (var g = CreateGraphics(dst))
            {
                double hA = SmoothStep(0.0, 0.14, u);
                DrawText(g, "九种材质，一眼心动。", _ffSemi, 74f, Color.FromArgb((int)(hA * 250), 255, 255, 255),
                    W / 2f, 118f, StringAlignment.Center);

                for (int i = 0; i < 9; i++)
                {
                    double ta = SmoothStep(0.04, 0.22, u - i * 0.038);
                    if (ta < 0.02) continue;
                    float px = (float)cxs[i], py = (float)cys[i];
                    using (var pbr = new SolidBrush(Color.FromArgb((int)(ta * 172), 10, 12, 20)))
                        FillRoundedRect(g, pbr, px - 108f, py - 30f, 216f, 60f, 30f);
                    using (var ppen = new Pen(Color.FromArgb((int)(ta * 95), 255, 255, 255), 1.5f))
                        DrawRoundedRectPath(g, ppen, px - 108f, py - 30f, 216f, 60f, 30f);
                    DrawText(g, names[i], _ffSemi, 34f, Color.FromArgb((int)(ta * 255), 255, 255, 255),
                        px, py, StringAlignment.Center);
                }

                DrawTutorialBar(g, "快速换肤", "功能区点「样式预设」一键切换 9 套材质", W / 2f, 995f, hA);
            }
        }

        /* ================================================================
           Scene 6 (29.5 - 38.0s): 教学 03 · 录制动画 & 多段零重影接棒
           ================================================================ */
        private static void RenderScene6AnimChoreo(double u, float energy, float punch,
            NativeGlassEngine.Session sess, NativeGlassEngine.BgraSurface bg, Bitmap dst)
        {
            if (u < 0.28)
            {
                double sub = u / 0.28;
                double press = (sub >= 0.45 && sub <= 0.72) ? Math.Sin((sub - 0.45) / 0.27 * Math.PI) : 0.0;
                float slideX = 285f, slideY = 262f, slideW = 1580f, slideH = 740f;
                float cardCx = slideX + slideW * 0.5f, cardCy = slideY + slideH * 0.5f;

                using (var bgBmp = new Bitmap(W, H, PixelFormat.Format32bppArgb))
                {
                    using (var g = CreateGraphics(bgBmp))
                    {
                        DrawNativePowerPointShell(g, activeBtnIndex: 6, pressAmount: press, slideThumbIndex: 2);
                        DrawNativeSlideCanvas(g, slideX, slideY, slideW, slideH, showPhoto: false);
                        using (var b1 = new SolidBrush(Color.FromArgb(0, 122, 255)))
                            FillRoundedRect(g, b1, slideX + 260f, slideY + 180f, 380f, 380f, 44f);
                        using (var b2 = new SolidBrush(Color.FromArgb(255, 55, 95)))
                            g.FillEllipse(b2, slideX + 660f, slideY + 170f, 390f, 390f);
                        using (var b3 = new SolidBrush(Color.FromArgb(48, 209, 88)))
                            FillRoundedRect(g, b3, slideX + 1010f, slideY + 210f, 330f, 330f, 44f);
                    }
                    sess.SetBackground(NativeGlassEngine.BgraSurface.FromBitmap(bgBmp));
                }

                var preview = StandardGlass(cardCx, cardCy, 860, 310, 58, 4.0, 0, -55);
                preview["opacity"] = 0.94;
                CopyPixelsToBitmap(sess.RenderOpaqueFrame(preview), dst);

                using (var g = CreateGraphics(dst))
                {
                    DrawText(g, "动起来，光影也跟着动。", _ffSemi, 54f, Color.FromArgb(29, 29, 31),
                        cardCx, cardCy, StringAlignment.Center);

                    DrawTutorialBar(g, "教学 03", "先在 PPT 设好进入 / 强调 / 路径动画 → 点「录制动画」", cardCx, 945f, 1.0);

                    float bx = RibbonBtnXs[6], by = RibbonBtnY;
                    float mx = (float)Lerp(cardCx, bx, EaseOutCubic(Clamp01(sub / 0.45)));
                    float my = (float)Lerp(cardCy, by, EaseOutCubic(Clamp01(sub / 0.45)));
                    if (sub >= 0.55)
                    {
                        double rip = (sub - 0.55) / 0.45;
                        float rr = (float)(18 + rip * 58);
                        using (var pen = new Pen(Color.FromArgb((int)((1.0 - rip) * 210), 196, 62, 28), 4f))
                            g.DrawEllipse(pen, bx - rr, by - rr, rr * 2, rr * 2);
                    }
                    DrawCursor(g, mx, my, press > 0.25);
                }
                return;
            }

            double k = (u - 0.28) / 0.72;
            sess.SetBackground(bg);

            double bounce1 = SpringOut(Clamp01(k / 0.35));
            double pop2 = EaseOutExpo(Clamp01((k - 0.06) / 0.30));
            double path3 = EaseAppleMorph(Clamp01((k - 0.10) / 0.80));
            double zoom4 = EaseOutExpo(Clamp01((k - 0.14) / 0.40));

            var c1 = PresetCard("标准玻璃", 360 + k * 270, 440 + (1.0 - bounce1) * 160, 340, 230, 48, 4.0, -50 + k * 80);
            c1["opacity"] = Clamp01(bounce1 * 1.5);

            double pulse2 = 1.0 + punch * 0.09 + Math.Sin(k * Math.PI * 3.0) * 0.05;
            var c2 = PresetCard("水晶高透", 940, 550, 320 * pulse2, 320 * pulse2, 160, 2.0, -45 + k * 180);
            c2["rot"] = k * Math.PI * 0.85;
            c2["opacity"] = pop2;

            double sx3 = Lerp(1540, 1120, path3);
            double sy3 = 380 + Math.Sin(path3 * Math.PI * 2.0) * 110.0;
            var c3 = PresetCard("烟熏深色", sx3, sy3, 390, 136, 68, 2.0, -60 + k * 90);
            c3["rot"] = Math.Cos(path3 * Math.PI * 2.0) * 0.20;
            c3["opacity"] = SmoothStep(0.06, 0.20, k);

            double sc4 = 0.65 + 0.45 * zoom4;
            var c4 = PresetCard("冰晶", 1420, 735 - zoom4 * 45, 280 * sc4, 250 * sc4, 24, 2.0, -35 + k * 90);
            c4["shape"] = 2.0;
            c4["rot"] = (-12 + k * 24) * Math.PI / 180.0;
            c4["opacity"] = zoom4;

            CopyPixelsToBitmap(sess.RenderCardsOpaqueFrame(new List<Dictionary<string, object>> { c1, c2, c3, c4 }), dst);

            using (var g = CreateGraphics(dst))
            {
                double ta = SmoothStep(0.0, 0.16, k);
                DrawText(g, "动起来，光影也跟着动。", _ffSemi, 72f, Color.FromArgb((int)(ta * 245), 29, 29, 31),
                    W / 2f, 120f, StringAlignment.Center);

                DrawTutorialBar(g, "v5.1 接棒优化", "多段触发不抢跑 · 0.25s 尾帧缓冲防回卷 · Z 序严丝合缝", W / 2f, 995f, ta);
            }
        }

        /* ================================================================
           Scene 7 (38.0 - 46.5s): ★ v5.1 新功能 · 改动画窗格点「更新视频」
           ================================================================ */
        private static void RenderScene7UpdateVideo(double u, float energy, float punch,
            NativeGlassEngine.Session sess, Bitmap dst)
        {
            // Phase 1 (0.00..0.28): 动画窗格顺序调整
            // Phase 2 (0.28..0.58): 鼠标点功能区全新「更新视频」按钮
            // Phase 3 (0.58..1.00): 极速重渲光束扫过 + 多段动画按新顺序零重影接棒播放
            bool adjusted = u >= 0.16;
            bool clicked = u >= 0.46;
            bool rerendered = u >= 0.60;
            double press = (u >= 0.41 && u <= 0.51) ? Math.Sin((u - 0.41) / 0.10 * Math.PI) : 0.0;

            float slideX = 260f, slideY = 262f, slideW = 1200f, slideH = 740f;
            float paneX = 1488f, paneY = 262f, paneW = 408f, paneH = 740f;

            using (var bgBmp = new Bitmap(W, H, PixelFormat.Format32bppArgb))
            {
                using (var g = CreateGraphics(bgBmp))
                {
                    DrawNativePowerPointShell(g, activeBtnIndex: 7, pressAmount: press, slideThumbIndex: 2);
                    DrawNativeSlideCanvas(g, slideX, slideY, slideW, slideH, showPhoto: false);

                    // 幻灯片里的纯净彩色底块
                    using (var b1 = new SolidBrush(Color.FromArgb(0, 122, 255)))
                        FillRoundedRect(g, b1, slideX + 120f, slideY + 170f, 340f, 390f, 40f);
                    using (var b2 = new SolidBrush(Color.FromArgb(191, 90, 242)))
                        g.FillEllipse(b2, slideX + 470f, slideY + 175f, 350f, 350f);
                    using (var b3 = new SolidBrush(Color.FromArgb(255, 159, 10)))
                        FillRoundedRect(g, b3, slideX + 790f, slideY + 215f, 300f, 300f, 40f);
                }
                sess.SetBackground(NativeGlassEngine.BgraSurface.FromBitmap(bgBmp));
            }

            // 玻璃卡片动画（点击更新后按新顺序分段依次登场）
            double k = rerendered ? Clamp01((u - 0.60) / 0.36) : 0.0;
            double p1 = rerendered ? SpringOut(Clamp01(k / 0.45)) : 1.0;
            double p2 = rerendered ? SpringOut(Clamp01((k - 0.25) / 0.45)) : 1.0;
            double p3 = rerendered ? SpringOut(Clamp01((k - 0.50) / 0.45)) : 1.0;

            var cards = new List<Dictionary<string, object>>();
            var cA = PresetCard("标准玻璃", slideX + 290, slideY + 365 - (1.0 - p1) * 50, 320, 220, 40, 4.0, -55 + u * 80);
            cA["opacity"] = rerendered ? Clamp01(p1 * 1.4) : 0.92;
            var cB = PresetCard("水晶高透", slideX + 645, slideY + 350 + (1.0 - p2) * 50, 290 * (0.9 + 0.1 * p2), 290 * (0.9 + 0.1 * p2), 145, 2.0, -40 + u * 90);
            cB["opacity"] = rerendered ? Clamp01(p2 * 1.4) : 0.92;
            var cC = PresetCard("烟熏深色", slideX + 940, slideY + 365, 280, 120, 60, 2.0, -50 + u * 70);
            cC["opacity"] = rerendered ? Clamp01(p3 * 1.4) : 0.92;
            cards.Add(cA); cards.Add(cB); cards.Add(cC);

            CopyPixelsToBitmap(sess.RenderCardsOpaqueFrame(cards), dst);

            using (var g = CreateGraphics(dst))
            {
                // 若正在重渲，画一道科技光影扫描线
                if (u >= 0.50 && u <= 0.68)
                {
                    double sp = (u - 0.50) / 0.18;
                    float sx = (float)Lerp(slideX, slideX + slideW, sp);
                    using (var lg = new LinearGradientBrush(new RectangleF(sx - 60f, slideY, 120f, slideH),
                        Color.FromArgb(0, 10, 132, 255), Color.FromArgb(140, 10, 132, 255), 0f))
                        g.FillRectangle(lg, sx - 60f, slideY, 60f, slideH);
                    using (var pen = new Pen(Color.FromArgb(220, 255, 255, 255), 3f))
                        g.DrawLine(pen, sx, slideY, sx, slideY + slideH);
                }

                // 卡片文字
                DrawText(g, "01", _ffSemi, 42f, Color.White, slideX + 290f, slideY + 365f, StringAlignment.Center);
                DrawText(g, "02", _ffSemi, 42f, Color.White, slideX + 645f, slideY + 350f, StringAlignment.Center);
                DrawText(g, "03", _ffSemi, 36f, Color.White, slideX + 940f, slideY + 365f, StringAlignment.Center);

                // 右侧 PowerPoint 原生「动画窗格」
                DrawAnimPane(g, paneX, paneY, paneW, paneH,
                    orderSwapped: adjusted,
                    cleaned: rerendered,
                    swapProg: Clamp01((u - 0.08) / 0.16));

                // 顶部提示标语 + v5.1 亮点徽标
                DrawTitlePill(g, "v5.1 · 一键更新视频", 1645f, 156f, 400f);
                string desc = rerendered
                    ? "已按最新动画窗格重渲 · 旧视频与接棒图自动清理，无重影！"
                    : (adjusted ? "已调整顺序/参数 → 点功能区「更新视频」" : "在动画窗格调整触发顺序或参数…");
                DrawTutorialBar(g, "v5.1 新功能", desc, slideX + slideW * 0.5f, 945f, 1.0);

                // 鼠标路径：从动画窗格拖动顺序 → 移动点击功能区「更新视频」按钮
                float bx = RibbonBtnXs[7], by = RibbonBtnY;
                float paneRowX = paneX + 180f, paneRowY = paneY + 170f;
                float mx, my;
                bool mouseDown = false;
                if (u < 0.25)
                {
                    double dt = SmoothStep(0.06, 0.20, u);
                    mx = paneRowX;
                    my = (float)Lerp(paneRowY + 62f, paneRowY, dt);
                    mouseDown = u >= 0.06 && u <= 0.20;
                }
                else if (u < 0.45)
                {
                    double mt = EaseOutCubic(Clamp01((u - 0.25) / 0.16));
                    mx = (float)Lerp(paneRowX, bx, mt);
                    my = (float)Lerp(paneRowY, by, mt);
                    mouseDown = press > 0.25;
                }
                else
                {
                    double bt = EaseInOutCubic(Clamp01((u - 0.52) / 0.20));
                    mx = (float)Lerp(bx, slideX + slideW * 0.5f, bt);
                    my = (float)Lerp(by, slideY + slideH * 0.78f, bt);
                    mouseDown = press > 0.25;
                }

                if (u >= 0.44 && u <= 0.64)
                {
                    double rip = (u - 0.44) / 0.20;
                    float rr = (float)(18 + rip * 54);
                    using (var pen = new Pen(Color.FromArgb((int)((1.0 - rip) * 210), 196, 62, 28), 4f))
                        g.DrawEllipse(pen, bx - rr, by - rr, rr * 2, rr * 2);
                }
                DrawCursor(g, mx, my, mouseDown);
            }
        }

        /* ================================================================
           Scene 8 (46.5 - 54.0s): ★ v5.1 新功能 · 点「删除视频」无损恢复原玻璃
           ================================================================ */
        private static void RenderScene8DeleteRestore(double u, float energy, float punch,
            NativeGlassEngine.Session sess, Bitmap dst)
        {
            bool clicked = u >= 0.46;
            double press = (u >= 0.40 && u <= 0.52) ? Math.Sin((u - 0.40) / 0.12 * Math.PI) : 0.0;
            double restorePop = clicked ? SpringOut(Clamp01((u - 0.48) / 0.30)) : 0.0;

            float slideX = 285f, slideY = 262f, slideW = 1580f, slideH = 740f;
            float cx = slideX + slideW * 0.5f, cy = slideY + slideH * 0.5f;

            using (var bgBmp = new Bitmap(W, H, PixelFormat.Format32bppArgb))
            {
                using (var g = CreateGraphics(bgBmp))
                {
                    DrawNativePowerPointShell(g, activeBtnIndex: 9, pressAmount: press, slideThumbIndex: 2);
                    DrawNativeSlideCanvas(g, slideX, slideY, slideW, slideH, showPhoto: true);
                }
                sess.SetBackground(NativeGlassEngine.BgraSurface.FromBitmap(bgBmp));
            }

            // 删除视频后，原玻璃恢复并可立即拖动调整位置！
            double moveX = (u >= 0.72) ? EaseInOutCubic(Clamp01((u - 0.72) / 0.24)) * 180.0 : 0.0;
            var card = StandardGlass(cx + moveX, cy, 740, 340, 54, 4.0, 0, -55 + u * 70);
            card["bezel"] = 26.0; card["thickness"] = 58.0; card["spec"] = 1.40;
            card["opacity"] = clicked ? Clamp01(0.4 + 0.6 * restorePop) : 0.96;

            CopyPixelsToBitmap(sess.RenderOpaqueFrame(card), dst);

            using (var g = CreateGraphics(dst))
            {
                if (!clicked)
                {
                    // 视频占位框与右上角「MP4 视频」标签
                    float vx = (float)(cx - 385f), vy = (float)(cy - 185f), vw = 770f, vh = 370f;
                    using (var pen = new Pen(Color.FromArgb(220, 255, 69, 58), 3f) { DashStyle = DashStyle.Dash })
                        DrawRoundedRectPath(g, pen, vx, vy, vw, vh, 24f);
                    DrawBadgePill(g, "已录制动画视频（占位）", cx, vy - 28f, Color.FromArgb(215, 58, 55), 1.0);
                    DrawText(g, "Liquid Glass", _ffSemi, 70f, Color.White, cx, cy, StringAlignment.Center);
                }
                else
                {
                    // 恢复后显示蓝色选中框 + 玻璃重现
                    float rx = (float)(cx + moveX - 370f), ry = (float)(cy - 170f), rw = 740f, rh = 340f;
                    using (var pen = new Pen(Color.FromArgb(220, 48, 209, 88), 3f))
                        DrawRoundedRectPath(g, pen, rx, ry, rw, rh, 54f);
                    DrawBadgePill(g, "原液态玻璃已恢复 · 可直接拖动改位置", (float)(cx + moveX), ry - 32f, Color.FromArgb(30, 165, 80), restorePop);
                    DrawText(g, "Liquid Glass", _ffSemi, 70f, Color.White, (float)(cx + moveX), cy, StringAlignment.Center);
                }

                DrawTitlePill(g, "v5.1 · 一键删除视频", 1645f, 156f, 400f);
                DrawTutorialBar(g, "v5.1 新功能",
                    clicked ? "视频与接棒图已清理 · 原玻璃 100% 无损还原！" : "想临时挪动玻璃位置？点功能区「删除视频」一键还原",
                    cx, 945f, 1.0);

                float bx = RibbonBtnXs[9], by = RibbonBtnY;
                float mx, my;
                bool mouseDown = false;
                if (u < 0.40)
                {
                    double mt = EaseOutCubic(Clamp01(u / 0.36));
                    mx = (float)Lerp(cx, bx, mt);
                    my = (float)Lerp(cy, by, mt);
                }
                else if (u < 0.68)
                {
                    double bt = EaseInOutCubic(Clamp01((u - 0.52) / 0.16));
                    mx = (float)Lerp(bx, cx + 100f, bt);
                    my = (float)Lerp(by, cy + 40f, bt);
                    mouseDown = press > 0.25;
                }
                else
                {
                    mx = (float)(cx + 100f + moveX);
                    my = cy + 40f;
                    mouseDown = u >= 0.72 && u <= 0.96;
                }

                if (u >= 0.44 && u <= 0.64)
                {
                    double rip = (u - 0.44) / 0.20;
                    float rr = (float)(18 + rip * 54);
                    using (var pen = new Pen(Color.FromArgb((int)((1.0 - rip) * 210), 196, 62, 28), 4f))
                        g.DrawEllipse(pen, bx - rr, by - rr, rr * 2, rr * 2);
                }
                DrawCursor(g, mx, my, mouseDown);
            }
        }

        /* ================================================================
           Scene 9 (54.0 - 65.0s): 教学 04 · 页面切换 Morph + 节奏三连拍
           ================================================================ */
        private static void RenderScene9TransitionAndRhythm(double u, double globalT, float energy, float punch,
            NativeGlassEngine.Session sess, Bitmap dst)
        {
            if (u < 0.58)
            {
                // Part A (0..0.58): 页面切换 Morph
                double mu = u / 0.58;
                if (mu < 0.24)
                {
                    double sub = mu / 0.24;
                    double press = (sub >= 0.45 && sub <= 0.72) ? Math.Sin((sub - 0.45) / 0.27 * Math.PI) : 0.0;
                    float slideX = 285f, slideY = 262f, slideW = 1580f, slideH = 740f;
                    float cardCx = slideX + slideW * 0.5f, cardCy = slideY + slideH * 0.5f;

                    using (var bgBmp = new Bitmap(W, H, PixelFormat.Format32bppArgb))
                    {
                        using (var g = CreateGraphics(bgBmp))
                        {
                            DrawNativePowerPointShell(g, activeBtnIndex: 8, pressAmount: press, slideThumbIndex: 3);
                            DrawNativeSlideCanvas(g, slideX, slideY, slideW, slideH, showPhoto: true);
                        }
                        sess.SetBackground(NativeGlassEngine.BgraSurface.FromBitmap(bgBmp));
                    }
                    var pv = StandardGlass(cardCx, cardCy, 340, 340, 170, 2.0, 0, -55);
                    CopyPixelsToBitmap(sess.RenderOpaqueFrame(pv), dst);

                    using (var g = CreateGraphics(dst))
                    {
                        DrawTutorialBar(g, "教学 04", "给下一页设好「平滑」或推进切换 → 点「页面切换」消除重影", cardCx, 945f, 1.0);
                        float bx = RibbonBtnXs[8], by = RibbonBtnY;
                        float mx = (float)Lerp(cardCx, bx, EaseOutCubic(Clamp01(sub / 0.45)));
                        float my = (float)Lerp(cardCy, by, EaseOutCubic(Clamp01(sub / 0.45)));
                        if (sub >= 0.55)
                        {
                            double rip = (sub - 0.55) / 0.45;
                            float rr = (float)(18 + rip * 58);
                            using (var pen = new Pen(Color.FromArgb((int)((1.0 - rip) * 210), 196, 62, 28), 4f))
                                g.DrawEllipse(pen, bx - rr, by - rr, rr * 2, rr * 2);
                        }
                        DrawCursor(g, mx, my, press > 0.25);
                    }
                    return;
                }

                double k = (mu - 0.24) / 0.76;
                using (var bgBmp = new Bitmap(W, H, PixelFormat.Format32bppArgb))
                {
                    using (var g = CreateGraphics(bgBmp))
                    {
                        if (k < 0.5)
                        {
                            double p = EaseAppleMorph(Clamp01((k - 0.06) / 0.36));
                            float off = (float)(p * W);
                            DrawGradientSlide(g, -off, 0, Color.FromArgb(10, 110, 255), Color.FromArgb(40, 200, 255), "01");
                            DrawGradientSlide(g, W - off, 0, Color.FromArgb(130, 60, 235), Color.FromArgb(255, 65, 110), "02");
                        }
                        else
                        {
                            double p = EaseAppleMorph(Clamp01((k - 0.56) / 0.36));
                            float off = (float)(p * W);
                            DrawGradientSlide(g, -off, 0, Color.FromArgb(130, 60, 235), Color.FromArgb(255, 65, 110), "02");
                            if (_photoBg != null) g.DrawImage(_photoBg, W - off, 0, W, H);
                        }
                    }
                    sess.SetBackground(NativeGlassEngine.BgraSurface.FromBitmap(bgBmp));
                }

                double gw, gh, gr, gCorner, gx;
                if (k < 0.5)
                {
                    double p = EaseAppleMorph(Clamp01((k - 0.06) / 0.36));
                    gw = Lerp(340, 740, p); gh = Lerp(340, 320, p);
                    gr = Lerp(170, 60, p); gCorner = Lerp(2.0, 4.0, p);
                    gx = Lerp(620, 960, p);
                }
                else
                {
                    double p = EaseAppleMorph(Clamp01((k - 0.56) / 0.36));
                    gw = Lerp(740, 560, p); gh = Lerp(320, 150, p);
                    gr = Lerp(60, 75, p); gCorner = Lerp(4.0, 2.0, p);
                    gx = Lerp(960, 1220, p);
                }

                var morphCard = StandardGlass(gx, H / 2.0, gw * (1.0 + punch * 0.03), gh * (1.0 + punch * 0.03), gr, gCorner, 0, -60 + k * 140);
                morphCard["bezel"] = 26.0; morphCard["thickness"] = 62.0; morphCard["dispersion"] = 0.36; morphCard["spec"] = 1.45;
                CopyPixelsToBitmap(sess.RenderOpaqueFrame(morphCard), dst);

                using (var g = CreateGraphics(dst))
                {
                    DrawText(g, "平滑切换，丝滑如初。", _ffSemi, 72f, Color.FromArgb(100, 0, 0, 0), W / 2f, 134f, StringAlignment.Center);
                    DrawText(g, "平滑切换，丝滑如初。", _ffSemi, 72f, Color.White, W / 2f, 130f, StringAlignment.Center);
                    DrawTutorialBar(g, "跨页无缝变形", "支持本页开场 & 自动过渡页双模式 · 删掉产物自动还原原切换", W / 2f, 990f, 1.0);
                }
                return;
            }

            // Part B (0.58..1.00): 3 个强节奏高光镜头 (SQUIRCLE / LAYERED / 60 FPS)
            double ru = (u - 0.58) / 0.42;
            int beat = Math.Min(2, (int)(ru * 3.0));
            double bu = Clamp01(ru * 3.0 - beat);
            double pop = SpringOut(Clamp01(bu / 0.45));
            bool dark = (beat == 1);

            using (var bgBmp = new Bitmap(W, H, PixelFormat.Format32bppArgb))
            {
                using (var g = CreateGraphics(bgBmp))
                {
                    if (dark)
                    {
                        g.Clear(Color.FromArgb(10, 12, 18));
                        DrawGlowBlob(g, W * 0.3f, H * 0.4f, 700, Color.FromArgb(150, 10, 132, 255));
                        DrawGlowBlob(g, W * 0.72f, H * 0.65f, 700, Color.FromArgb(140, 255, 55, 95));
                    }
                    else
                    {
                        g.Clear(Color.FromArgb(248, 249, 252));
                        DrawGlowBlob(g, W * 0.25f, H * 0.35f, 680, Color.FromArgb(75, 0, 122, 255));
                        DrawGlowBlob(g, W * 0.75f, H * 0.70f, 680, Color.FromArgb(70, 191, 90, 242));
                    }

                    string bigWord = beat == 0 ? "SQUIRCLE" : (beat == 1 ? "LAYERED" : "60 FPS");
                    Color wc = dark ? Color.FromArgb(90, 255, 255, 255) : Color.FromArgb(45, 29, 29, 31);
                    DrawText(g, bigWord, _ffSemi, 250f, wc, W / 2f, H / 2f, StringAlignment.Center);
                }
                sess.SetBackground(NativeGlassEngine.BgraSurface.FromBitmap(bgBmp));
            }

            var cards = new List<Dictionary<string, object>>();
            if (beat == 1)
            {
                cards.Add(PresetCard("标准玻璃", 740, 470, 480 * pop, 320 * pop, 56, 4.0, -55 + bu * 60));
                cards.Add(PresetCard("冰晶", 960, 540, 480 * pop, 320 * pop, 56, 4.0, -35 + bu * 80));
                cards.Add(PresetCard("水晶高透", 1180, 610, 480 * pop, 320 * pop, 56, 4.0, -15 + bu * 90));
            }
            else
            {
                double sc = (0.88 + 0.12 * pop) * (1.0 + punch * 0.05);
                var hero = PresetCard(beat == 2 ? "水晶高透" : "标准玻璃", W / 2.0, H / 2.0, 680 * sc, 360 * sc, 72, 4.0, -70 + bu * 140);
                hero["rot"] = ((beat == 0 ? -6 : 6) * (1.0 - bu)) * Math.PI / 180.0;
                cards.Add(hero);
            }

            CopyPixelsToBitmap(sess.RenderCardsOpaqueFrame(cards), dst);

            using (var g = CreateGraphics(dst))
            {
                string cn = beat == 0 ? "圆角，滑到心坎里。" : (beat == 1 ? "层层叠叠，层层通透。" : "原生引擎，快得离谱。");
                Color tc = dark ? Color.White : Color.FromArgb(29, 29, 31);
                DrawText(g, cn, _ffSemi, 72f, tc, W / 2f, 150f, StringAlignment.Center);
            }
        }

        /* ================================================================
           Scene 10 (65.0 - 73.0s): 跨机免插件放映 & v5.1 双版本发行与安装教学
           ================================================================ */
        private static void RenderScene10PortableAndEditions(double u, float punch,
            NativeGlassEngine.Session sess, Bitmap dst)
        {
            if (u < 0.45)
            {
                // Part A: 跨电脑 .pptx 拖拽分享
                double bu = u / 0.45;
                double drag = EaseAppleMorph(Clamp01((bu - 0.10) / 0.58));
                bool landed = bu >= 0.66;
                double pop = landed ? SpringOut(Clamp01((bu - 0.66) / 0.28)) : 0.0;

                float dScreenX = 240f, dScreenY = 270f, dScreenW = 620f, dScreenH = 390f;
                float lScreenX = 1090f, lScreenY = 335f, lScreenW = 590f, lScreenH = 370f;

                using (var bgBmp = new Bitmap(W, H, PixelFormat.Format32bppArgb))
                {
                    using (var g = CreateGraphics(bgBmp))
                    {
                        using (var lg = new LinearGradientBrush(new Rectangle(0, 0, W, H), Color.FromArgb(247, 248, 252), Color.FromArgb(236, 239, 246), 35f))
                            g.FillRectangle(lg, 0, 0, W, H);
                        DrawDesktopMonitor(g, dScreenX, dScreenY, dScreenW, dScreenH, _photoBg);
                        DrawText(g, "我的电脑 · 已装插件", _ffMed, 30f, Color.FromArgb(88, 92, 100), dScreenX + dScreenW * 0.5f, 835f, StringAlignment.Center);
                        DrawLaptopDevice(g, lScreenX, lScreenY, lScreenW, lScreenH, _photoBg);
                        DrawText(g, "另一台电脑 / WPS / Mac · 无需插件", _ffMed, 30f, Color.FromArgb(88, 92, 100), lScreenX + lScreenW * 0.5f, 835f, StringAlignment.Center);
                    }
                    sess.SetBackground(NativeGlassEngine.BgraSurface.FromBitmap(bgBmp));
                }

                var cards = new List<Dictionary<string, object>>();
                cards.Add(StandardGlass(dScreenX + dScreenW * 0.5, dScreenY + dScreenH * 0.5, 340, 190, 36, 4.0, 0, -55));
                if (landed)
                {
                    var rCard = StandardGlass(lScreenX + lScreenW * 0.5, lScreenY + lScreenH * 0.5, 340 * pop, 190 * pop, 36 * pop, 4.0, 0, -55 + bu * 60);
                    rCard["opacity"] = Clamp01(pop * 1.4);
                    cards.Add(rCard);
                }
                CopyPixelsToBitmap(sess.RenderCardsOpaqueFrame(cards), dst);

                using (var g = CreateGraphics(dst))
                {
                    DrawText(g, "换台电脑，依然通透。", _ffSemi, 72f, Color.FromArgb(29, 29, 31), W / 2f, 130f, StringAlignment.Center);
                    if (!landed)
                    {
                        float fx = (float)Lerp(dScreenX + dScreenW * 0.5f, lScreenX + lScreenW * 0.5f, drag);
                        float fy = (float)Lerp(dScreenY + dScreenH * 0.5f, lScreenY + lScreenH * 0.5f, drag) - (float)(Math.Sin(drag * Math.PI) * 70f);
                        DrawPptxFileChip(g, fx, fy);
                        DrawCursor(g, fx + 26f, fy + 22f, bu > 0.10 && bu < 0.66);
                    }
                    else
                    {
                        DrawCursor(g, lScreenX + lScreenW * 0.5f + 26f, lScreenY + lScreenH * 0.5f + 22f, false);
                    }
                }
                return;
            }

            // Part B (0.45..1.00): ★ v5.1 双版本发行展示 + 3 步安装教学
            double eu = (u - 0.45) / 0.55;
            double pL = SpringOut(Clamp01(eu / 0.40));
            double pR = SpringOut(Clamp01((eu - 0.10) / 0.40));

            using (var bgBmp = new Bitmap(W, H, PixelFormat.Format32bppArgb))
            {
                using (var g = CreateGraphics(bgBmp))
                {
                    g.Clear(Color.FromArgb(12, 14, 22));
                    DrawGlowBlob(g, W * 0.28f, H * 0.45f, 720f, Color.FromArgb(145, 10, 132, 255));
                    DrawGlowBlob(g, W * 0.72f, H * 0.50f, 720f, Color.FromArgb(135, 48, 209, 88));
                    DrawGlowBlob(g, W * 0.50f, H * 0.85f, 520f, Color.FromArgb(95, 191, 90, 242));
                }
                sess.SetBackground(NativeGlassEngine.BgraSurface.FromBitmap(bgBmp));
            }

            var edCards = new List<Dictionary<string, object>>();
            var leftCard = PresetCard("标准玻璃", 570, 505, 680 * (0.9 + 0.1 * pL), 400 * (0.9 + 0.1 * pL), 52, 4.0, -55 + eu * 80);
            leftCard["opacity"] = Clamp01(pL * 1.4);
            leftCard["tint"] = 0.14; leftCard["tintColor"] = new double[] { 0.35, 0.65, 1.0 };
            var rightCard = PresetCard("水晶高透", 1350, 505, 680 * (0.9 + 0.1 * pR), 400 * (0.9 + 0.1 * pR), 52, 4.0, -35 + eu * 80);
            rightCard["opacity"] = Clamp01(pR * 1.4);
            rightCard["tint"] = 0.12; rightCard["tintColor"] = new double[] { 0.40, 0.90, 0.65 };
            edCards.Add(leftCard); edCards.Add(rightCard);

            CopyPixelsToBitmap(sess.RenderCardsOpaqueFrame(edCards), dst);

            using (var g = CreateGraphics(dst))
            {
                DrawText(g, "v5.1 双版本发行，按需选择。", _ffSemi, 72f, Color.White, W / 2f, 135f, StringAlignment.Center);

                if (pL > 0.2)
                {
                    DrawBadgePill(g, "完整版 · 252.5 KB", 570f, 365f, Color.FromArgb(10, 132, 255), pL);
                    DrawText(g, "LiquidGlassv5.1.zip", _ffSemi, 42f, Color.White, 570f, 450f, StringAlignment.Center);
                    DrawText(g, "静态液态玻璃 + 动画录制 + 更新/删除视频", _ffMed, 26f, Color.FromArgb(230, 230, 238, 255), 570f, 520f, StringAlignment.Center);
                    DrawText(g, "含跨页平滑切换引擎", _ffReg, 24f, Color.FromArgb(200, 210, 220, 240), 570f, 572f, StringAlignment.Center);
                }
                if (pR > 0.2)
                {
                    DrawBadgePill(g, "纯静态精简版 · 149.2 KB", 1350f, 365f, Color.FromArgb(40, 180, 95), pR);
                    DrawText(g, "LiquidGlassStaticv5.1.zip", _ffSemi, 42f, Color.White, 1350f, 450f, StringAlignment.Center);
                    DrawText(g, "零视频编解码模块 · 体积减半更纯粹", _ffMed, 26f, Color.FromArgb(230, 230, 255, 240), 1350f, 520f, StringAlignment.Center);
                    DrawText(g, "专注高效静态液态玻璃排版", _ffReg, 24f, Color.FromArgb(200, 210, 240, 225), 1350f, 572f, StringAlignment.Center);
                }

                DrawTutorialBar(g, "安装教程", "关闭 PowerPoint  →  解压双击「安装.bat」 →  重开 PPT 见「液态玻璃」选项卡", W / 2f, 940f, Clamp01(eu * 2.0));
            }
        }

        /* ================================================================
           Scene 11 (73.0 - 79.0s): Keynote Finale (v5.1)
           ================================================================ */
        private static void RenderScene11Finale(double u, float energy, float punch,
            NativeGlassEngine.Session sess, NativeGlassEngine.BgraSurface bg, Bitmap dst)
        {
            sess.SetBackground(bg);

            double enter = EaseOutExpo(Clamp01(u / 0.35));
            double scale = 0.88 + 0.12 * enter;
            var hero = StandardGlass(W / 2.0, H / 2.0 - 20.0, 920 * scale, 350 * scale, 72 * scale, 4.0, 0, -75 + u * 130);
            hero["bezel"] = 28.0; hero["thickness"] = 60.0; hero["dispersion"] = 0.28; hero["spec"] = 1.45 + energy * 0.25;
            hero["tint"] = 0.06; hero["opacity"] = SmoothStep(0.0, 0.14, u);

            CopyPixelsToBitmap(sess.RenderOpaqueFrame(hero), dst);

            using (var g = CreateGraphics(dst))
            {
                double ta = SmoothStep(0.08, 0.35, u);
                double sa = SmoothStep(0.22, 0.50, u);
                DrawText(g, "Liquid Glass", _ffSemi, 102f, Color.FromArgb((int)(ta * 245), 29, 29, 31), W / 2f, H / 2f - 54f, StringAlignment.Center);
                DrawText(g, "v5.1  ·  for PowerPoint", _ffMed, 34f, Color.FromArgb((int)(sa * 205), 68, 72, 82), W / 2f, H / 2f + 46f, StringAlignment.Center);
                DrawText(g, "现已开源，开箱即用  ·  github.com/crispyDanJuan/Liquid-Glass", _ffMed, 30f, Color.FromArgb((int)(sa * 185), 88, 92, 104), W / 2f, H / 2f + 238f, StringAlignment.Center);
            }
        }

        /* ================================================================
           原生 PowerPoint UI & 教学组件绘制（v5.1 十键功能区 + 动画窗格）
           ================================================================ */
        private static void DrawNativePowerPointShell(Graphics g, int activeBtnIndex, double pressAmount, int slideThumbIndex)
        {
            g.Clear(Color.FromArgb(243, 243, 243));

            // 顶部标题栏 (y: 0..48)
            using (var pIcon = new SolidBrush(Color.FromArgb(196, 62, 28)))
                FillRoundedRect(g, pIcon, 24f, 11f, 26f, 26f, 5f);
            DrawText(g, "P", _ffSemi, 16f, Color.White, 37f, 24f, StringAlignment.Center);
            DrawText(g, "演示文稿1  -  PowerPoint", _ffReg, 16f, Color.FromArgb(50, 50, 54), W / 2f, 24f, StringAlignment.Center);

            // 顶部菜单选项卡 (y: 48..88)
            string[] tabs = { "文件", "开始", "插入", "设计", "切换", "动画", "幻灯片放映", "审阅", "视图", "帮助", "液态玻璃" };
            float tx = 36f;
            for (int i = 0; i < tabs.Length; i++)
            {
                bool cur = (i == tabs.Length - 1);
                DrawText(g, tabs[i], cur ? _ffSemi : _ffReg, 17f,
                    cur ? Color.FromArgb(196, 62, 28) : Color.FromArgb(48, 50, 54), tx, 68f, StringAlignment.Near);
                float wEst = tabs[i].Length * 18f + 26f;
                if (cur)
                {
                    using (var pen = new Pen(Color.FromArgb(196, 62, 28), 3f))
                        g.DrawLine(pen, tx, 86f, tx + wEst - 18f, 86f);
                }
                tx += wEst;
            }

            // 现代 Office 悬浮圆角白卡功能区 (y: 94..228)
            using (var rsh = new SolidBrush(Color.FromArgb(14, 0, 0, 0)))
                FillRoundedRect(g, rsh, 18f, 96f, W - 36f, 134f, 12f);
            using (var rbg = new SolidBrush(Color.White))
                FillRoundedRect(g, rbg, 16f, 94f, W - 36f, 132f, 12f);
            using (var rpen = new Pen(Color.FromArgb(224, 224, 228), 1.5f))
                DrawRoundedRectPath(g, rpen, 16f, 94f, W - 36f, 132f, 12f);

            // 分组竖线（4 组：玻璃 | 预设样式 | 参数与层级 | 动画与切换）
            float[] divXs = { 312f, 424f, 632f, 1028f };
            using (var dpen = new Pen(Color.FromArgb(230, 232, 236), 1.5f))
                foreach (float dx in divXs) g.DrawLine(dpen, dx, 108f, dx, 212f);

            DrawText(g, "玻璃", _ffReg, 14f, Color.FromArgb(115, 118, 124), 166f, 212f, StringAlignment.Center);
            DrawText(g, "预设样式", _ffReg, 14f, Color.FromArgb(115, 118, 124), 368f, 212f, StringAlignment.Center);
            DrawText(g, "参数与层级", _ffReg, 14f, Color.FromArgb(115, 118, 124), 528f, 212f, StringAlignment.Center);
            DrawText(g, "动画与切换 (v5.1)", _ffReg, 14f, Color.FromArgb(115, 118, 124), 830f, 212f, StringAlignment.Center);

            string[] btns = {
                "应用玻璃", "刷新背景", "移除玻璃",
                "样式预设",
                "参数面板", "上/下移",
                "录制动画", "更新视频", "页面切换", "删除视频"
            };
            for (int i = 0; i < btns.Length; i++)
            {
                bool active = (i == activeBtnIndex);
                bool isNewV51 = (i == 7 || i == 9);
                float sc = active ? (float)(1.0 - pressAmount * 0.08) : 1.0f;
                float bw = 80f * sc, bh = 92f * sc;
                float bx = RibbonBtnXs[i] - bw * 0.5f, by = RibbonBtnY - bh * 0.5f - 6f;

                if (active)
                {
                    using (var hbr = new SolidBrush(Color.FromArgb((int)(24 + pressAmount * 40), 196, 62, 28)))
                        FillRoundedRect(g, hbr, bx, by, bw, bh, 8f);
                    using (var hpen = new Pen(Color.FromArgb(170, 196, 62, 28), 2f))
                        DrawRoundedRectPath(g, hpen, bx, by, bw, bh, 8f);
                }
                else if (isNewV51)
                {
                    using (var nbr = new SolidBrush(Color.FromArgb(14, 0, 120, 212)))
                        FillRoundedRect(g, nbr, bx, by, bw, bh, 8f);
                }

                DrawFluentButtonGlyph(g, i, RibbonBtnXs[i], by + 30f, sc);
                DrawText(g, btns[i], active ? _ffMed : _ffReg, 14f, Color.FromArgb(38, 40, 44),
                    RibbonBtnXs[i], by + 72f, StringAlignment.Center);
            }

            // 左侧缩略图栏
            using (var sdiv = new Pen(Color.FromArgb(222, 224, 228), 1.5f))
                g.DrawLine(sdiv, 220f, 236f, 220f, H - 34f);

            for (int t = 1; t <= 4; t++)
            {
                float ty = 264f + (t - 1) * 126f;
                DrawText(g, t.ToString(), _ffReg, 14f, Color.FromArgb(100, 102, 108), 22f, ty + 48f, StringAlignment.Center);
                using (var tb = new SolidBrush(Color.White))
                    FillRoundedRect(g, tb, 40f, ty, 156f, 92f, 4f);
                using (var tpen = new Pen(t == slideThumbIndex ? Color.FromArgb(196, 62, 28) : Color.FromArgb(210, 212, 218), t == slideThumbIndex ? 3f : 1.2f))
                    DrawRoundedRectPath(g, tpen, 40f, ty, 156f, 92f, 4f);
            }

            // 中央画布区灰底
            using (var ws = new SolidBrush(Color.FromArgb(232, 232, 235)))
                g.FillRectangle(ws, 221f, 236f, W - 221f, H - 270f);

            // 底部状态栏
            using (var sb = new SolidBrush(Color.FromArgb(243, 243, 243)))
                g.FillRectangle(sb, 0f, H - 34f, W, 34f);
            DrawText(g, "幻灯片 第 " + slideThumbIndex + " 页，共 4 页", _ffReg, 14f, Color.FromArgb(95, 98, 104), 24f, H - 17f, StringAlignment.Near);
        }

        private static void DrawFluentButtonGlyph(Graphics g, int idx, float cx, float cy, float sc)
        {
            float s = 19f * sc;
            using (var penBlue = new Pen(Color.FromArgb(0, 120, 212), 2.4f))
            using (var penDark = new Pen(Color.FromArgb(62, 66, 74), 2.2f))
            {
                switch (idx)
                {
                    case 0: // 应用玻璃
                        g.DrawRectangle(penDark, cx - s, cy - s * 0.8f, s * 1.2f, s * 1.1f);
                        using (var br = new SolidBrush(Color.FromArgb(200, 225, 248)))
                            g.FillRectangle(br, cx - s * 0.35f, cy - s * 0.25f, s * 1.25f, s * 1.1f);
                        g.DrawRectangle(penBlue, cx - s * 0.35f, cy - s * 0.25f, s * 1.25f, s * 1.1f);
                        break;
                    case 1: // 刷新背景
                        using (var p = new Pen(Color.FromArgb(33, 163, 102), 2.5f))
                            g.DrawArc(p, cx - s * 0.7f, cy - s * 0.7f, s * 1.4f, s * 1.4f, 30, 290);
                        break;
                    case 2: // 移除玻璃
                        using (var p = new Pen(Color.FromArgb(209, 52, 56), 2.6f))
                        {
                            g.DrawLine(p, cx - s * 0.6f, cy - s * 0.6f, cx + s * 0.6f, cy + s * 0.6f);
                            g.DrawLine(p, cx + s * 0.6f, cy - s * 0.6f, cx - s * 0.6f, cy + s * 0.6f);
                        }
                        break;
                    case 6: // 录制动画
                        using (var p = new Pen(Color.FromArgb(196, 62, 28), 2.5f))
                        {
                            g.DrawEllipse(p, cx - s * 0.75f, cy - s * 0.75f, s * 1.5f, s * 1.5f);
                            using (var br = new SolidBrush(Color.FromArgb(196, 62, 28)))
                                g.FillPolygon(br, new[] { new PointF(cx - 4, cy - 8), new PointF(cx + 10, cy), new PointF(cx - 4, cy + 8) });
                        }
                        break;
                    case 7: // 更新视频 (v5.1)
                        using (var p = new Pen(Color.FromArgb(0, 120, 212), 2.6f))
                        {
                            g.DrawArc(p, cx - s * 0.72f, cy - s * 0.72f, s * 1.44f, s * 1.44f, -45, 290);
                            using (var br = new SolidBrush(Color.FromArgb(0, 120, 212)))
                                g.FillPolygon(br, new[] { new PointF(cx + s * 0.55f, cy - s * 0.75f), new PointF(cx + s * 0.85f, cy - s * 0.25f), new PointF(cx + s * 0.25f, cy - s * 0.25f) });
                        }
                        break;
                    case 8: // 页面切换
                        g.DrawRectangle(penDark, cx - s * 0.85f, cy - s * 0.55f, s * 0.9f, s * 1.1f);
                        g.DrawRectangle(penBlue, cx - s * 0.05f, cy - s * 0.55f, s * 0.9f, s * 1.1f);
                        break;
                    case 9: // 删除视频 (v5.1)
                        using (var p = new Pen(Color.FromArgb(209, 52, 56), 2.4f))
                        {
                            g.DrawRectangle(p, cx - s * 0.55f, cy - s * 0.45f, s * 1.1f, s * 1.1f);
                            g.DrawLine(p, cx - s * 0.75f, cy - s * 0.45f, cx + s * 0.75f, cy - s * 0.45f);
                            g.DrawLine(p, cx - s * 0.2f, cy - s * 0.72f, cx + s * 0.2f, cy - s * 0.72f);
                        }
                        break;
                    default:
                        g.DrawRectangle(penDark, cx - s * 0.65f, cy - s * 0.65f, s * 1.3f, s * 1.3f);
                        break;
                }
            }
        }

        private static void DrawAnimPane(Graphics g, float x, float y, float w, float h, bool orderSwapped, bool cleaned, double swapProg)
        {
            using (var sh = new SolidBrush(Color.FromArgb(30, 0, 0, 0)))
                FillRoundedRect(g, sh, x + 3, y + 4, w, h, 10f);
            using (var bg = new SolidBrush(Color.FromArgb(250, 250, 252)))
                FillRoundedRect(g, bg, x, y, w, h, 10f);
            using (var pen = new Pen(Color.FromArgb(216, 218, 224), 1.5f))
                DrawRoundedRectPath(g, pen, x, y, w, h, 10f);

            DrawText(g, "动画窗格", _ffSemi, 22f, Color.FromArgb(36, 38, 44), x + 22f, y + 36f, StringAlignment.Near);
            using (var hline = new Pen(Color.FromArgb(230, 232, 238), 1.2f))
                g.DrawLine(hline, x + 16f, y + 66f, x + w - 16f, y + 66f);

            string[] titles = { "1  圆角玻璃 01（飞入）", "2  水晶圆环 02（陀螺旋）", "3  烟熏胶囊 03（路径）" };
            Color[] bars = { Color.FromArgb(40, 180, 95), Color.FromArgb(245, 166, 35), Color.FromArgb(10, 132, 255) };
            float[] barW = { 130f, 150f, 140f };
            float[] barX = { 110f, 175f, 220f };

            // 模拟第 1/2 项交换动画顺序
            float y0 = (float)Lerp(y + 92f, y + 158f, swapProg);
            float y1 = (float)Lerp(y + 158f, y + 92f, swapProg);
            float y2 = y + 224f;
            float[] ys = { y0, y1, y2 };

            for (int i = 0; i < 3; i++)
            {
                bool hl = (i == 1 && !cleaned);
                if (hl)
                {
                    using (var hb = new SolidBrush(Color.FromArgb(24, 10, 132, 255)))
                        FillRoundedRect(g, hb, x + 14f, ys[i] - 4f, w - 28f, 56f, 6f);
                }
                DrawText(g, titles[i], _ffReg, 15f, Color.FromArgb(44, 46, 52), x + 24f, ys[i] + 12f, StringAlignment.Near);
                using (var bb = new SolidBrush(bars[i]))
                    FillRoundedRect(g, bb, x + barX[i], ys[i] + 28f, barW[i], 14f, 4f);
            }

            // 底部临时视频同步状态指示
            float sy = y + 312f;
            using (var box = new SolidBrush(cleaned ? Color.FromArgb(235, 250, 240) : Color.FromArgb(255, 244, 232)))
                FillRoundedRect(g, box, x + 18f, sy, w - 36f, 88f, 8f);
            using (var bp = new Pen(cleaned ? Color.FromArgb(52, 199, 89) : Color.FromArgb(255, 149, 0), 1.5f))
                DrawRoundedRectPath(g, bp, x + 18f, sy, w - 36f, 88f, 8f);

            string stTitle = cleaned ? "✓ 视频已与最新窗格同步" : (orderSwapped ? "! 顺序已改，等待点「更新视频」" : "已录制 3 段临时视频");
            string stSub = cleaned ? "已自动清理无用旧视频与接棒图" : "点击功能区「更新视频」一键重渲";
            DrawText(g, stTitle, _ffSemi, 16f, cleaned ? Color.FromArgb(24, 135, 62) : Color.FromArgb(196, 85, 10),
                x + 34f, sy + 28f, StringAlignment.Near);
            DrawText(g, stSub, _ffReg, 14f, Color.FromArgb(80, 84, 92), x + 34f, sy + 60f, StringAlignment.Near);
        }

        private static void DrawNativeSlideCanvas(Graphics g, float x, float y, float w, float h, bool showPhoto)
        {
            using (var sh = new SolidBrush(Color.FromArgb(24, 0, 0, 0)))
                g.FillRectangle(sh, x + 4, y + 6, w, h);
            if (showPhoto && _photoBg != null)
                g.DrawImage(_photoBg, x, y, w, h);
            else
            {
                using (var br = new SolidBrush(Color.White))
                    g.FillRectangle(br, x, y, w, h);
            }
        }

        private static void DrawNativeParamPane(Graphics g, float x, float y, float w, float h,
            float sx, float sw, float ty1, float ty2, float ty3, float swatchY,
            double v1, double v2, double v3)
        {
            using (var sh = new SolidBrush(Color.FromArgb(45, 0, 0, 0)))
                FillRoundedRect(g, sh, x + 4, y + 6, w, h, 14);
            using (var br = new SolidBrush(Color.FromArgb(248, 248, 249, 250)))
                FillRoundedRect(g, br, x, y, w, h, 14);
            using (var pen = new Pen(Color.FromArgb(215, 218, 224), 1.5f))
                DrawRoundedRectPath(g, pen, x, y, w, h, 14);

            DrawText(g, "设置液态玻璃", _ffSemi, 24f, Color.FromArgb(32, 34, 38), sx, y + 42f, StringAlignment.Near);
            using (var box = new SolidBrush(Color.White))
                FillRoundedRect(g, box, sx, y + 82f, sw, 42f, 6f);
            using (var bpen = new Pen(Color.FromArgb(210, 214, 220), 1.2f))
                DrawRoundedRectPath(g, bpen, sx, y + 82f, sw, 42f, 6f);
            DrawText(g, "标准玻璃", _ffReg, 17f, Color.FromArgb(45, 48, 54), sx + 14f, y + 103f, StringAlignment.Near);

            DrawOfficeSlider(g, sx, ty1, sw, "背景模糊", string.Format("{0:0} px", v1 * 32), v1);
            DrawOfficeSlider(g, sx, ty2, sw, "彩虹色边", string.Format("{0:0}%", 20 + v2 * 75), v2);
            DrawOfficeSlider(g, sx, ty3, sw, "着色浓度", string.Format("{0:0}%", 4 + v3 * 24), v3 * 0.72);

            DrawText(g, "玻璃颜色", _ffMed, 18f, Color.FromArgb(60, 62, 68), sx, swatchY - 34f, StringAlignment.Near);
            Color[] swatches = {
                Color.White, Color.FromArgb(10,132,255), Color.FromArgb(115,208,255),
                Color.FromArgb(191,90,242), Color.FromArgb(255,55,95), Color.FromArgb(48,209,88)
            };
            for (int i = 0; i < swatches.Length; i++)
            {
                float cx = sx + i * 58f;
                using (var sb = new SolidBrush(swatches[i]))
                    FillRoundedRect(g, sb, cx, swatchY, 44f, 44f, 8f);
                if (i == 2 && v3 > 0.15)
                {
                    using (var sp = new Pen(Color.FromArgb(196, 62, 28), 3f))
                        DrawRoundedRectPath(g, sp, cx - 3f, swatchY - 3f, 50f, 50f, 10f);
                }
            }
        }

        private static void DrawOfficeSlider(Graphics g, float sx, float ty, float sw, string label, string valTxt, double val)
        {
            val = Clamp01(val);
            DrawText(g, label, _ffReg, 18f, Color.FromArgb(52, 54, 60), sx, ty - 34f, StringAlignment.Near);
            using (var vbg = new SolidBrush(Color.White))
                FillRoundedRect(g, vbg, sx + sw - 74f, ty - 48f, 74f, 28f, 5f);
            using (var vpen = new Pen(Color.FromArgb(215, 218, 224), 1f))
                DrawRoundedRectPath(g, vpen, sx + sw - 74f, ty - 48f, 74f, 28f, 5f);
            DrawText(g, valTxt, _ffReg, 14f, Color.FromArgb(48, 50, 56), sx + sw - 37f, ty - 34f, StringAlignment.Center);

            using (var tr = new SolidBrush(Color.FromArgb(224, 226, 232)))
                FillRoundedRect(g, tr, sx, ty - 3f, sw, 6f, 3f);
            float fw = (float)(sw * val);
            if (fw > 3f)
            {
                using (var fb = new SolidBrush(Color.FromArgb(196, 62, 28)))
                    FillRoundedRect(g, fb, sx, ty - 3f, fw, 6f, 3f);
            }
            float kx = sx + fw;
            using (var kb = new SolidBrush(Color.White))
                g.FillEllipse(kb, kx - 11f, ty - 11f, 22f, 22f);
            using (var kp = new Pen(Color.FromArgb(196, 62, 28), 3f))
                g.DrawEllipse(kp, kx - 11f, ty - 11f, 22f, 22f);
        }

        private static void DrawDesktopMonitor(Graphics g, float sx, float sy, float sw, float sh, Bitmap screenImg)
        {
            using (var stand = new SolidBrush(Color.FromArgb(198, 202, 210)))
            {
                g.FillRectangle(stand, sx + sw * 0.5f - 48f, sy + sh + 26f, 96f, 82f);
                FillRoundedRect(g, stand, sx + sw * 0.5f - 115f, sy + sh + 102f, 230f, 14f, 7f);
            }
            using (var bezel = new SolidBrush(Color.FromArgb(28, 30, 36)))
                FillRoundedRect(g, bezel, sx - 16f, sy - 16f, sw + 32f, sh + 52f, 20f);
            if (screenImg != null)
                g.DrawImage(screenImg, sx, sy, sw, sh);
        }

        private static void DrawLaptopDevice(Graphics g, float sx, float sy, float sw, float sh, Bitmap screenImg)
        {
            using (var bezel = new SolidBrush(Color.FromArgb(28, 30, 36)))
                FillRoundedRect(g, bezel, sx - 14f, sy - 14f, sw + 28f, sh + 28f, 16f);
            if (screenImg != null)
                g.DrawImage(screenImg, sx, sy, sw, sh);
            using (var baseBr = new SolidBrush(Color.FromArgb(196, 200, 208)))
                FillRoundedRect(g, baseBr, sx - 58f, sy + sh + 14f, sw + 116f, 22f, 10f);
            using (var notch = new SolidBrush(Color.FromArgb(150, 155, 165)))
                FillRoundedRect(g, notch, sx + sw * 0.5f - 48f, sy + sh + 14f, 96f, 8f, 4f);
        }

        private static void DrawPptxFileChip(Graphics g, float cx, float cy)
        {
            using (var sh = new SolidBrush(Color.FromArgb(55, 0, 0, 0)))
                FillRoundedRect(g, sh, cx - 78f, cy - 46f, 160f, 96f, 16f);
            using (var br = new SolidBrush(Color.FromArgb(196, 62, 28)))
                FillRoundedRect(g, br, cx - 80f, cy - 48f, 160f, 96f, 16f);
            using (var pen = new Pen(Color.FromArgb(210, 255, 255, 255), 2.5f))
                DrawRoundedRectPath(g, pen, cx - 80f, cy - 48f, 160f, 96f, 16f);
            DrawText(g, ".pptx", _ffSemi, 32f, Color.White, cx, cy, StringAlignment.Center);
        }

        private static void DrawTitlePill(Graphics g, string text, float cx, float cy, float w = 440f)
        {
            using (var br = new SolidBrush(Color.FromArgb(228, 28, 30, 36)))
                FillRoundedRect(g, br, cx - w * 0.5f, cy - 34f, w, 68f, 34f);
            DrawText(g, text, _ffSemi, 32f, Color.White, cx, cy, StringAlignment.Center);
        }

        private static void DrawBadgePill(Graphics g, string text, float cx, float cy, Color accent, double alpha)
        {
            alpha = Clamp01(alpha);
            if (alpha <= 0.02) return;
            float w;
            using (var f = new Font(_ffSemi, 21f, FontStyle.Regular, GraphicsUnit.Pixel))
                w = Math.Max(200f, g.MeasureString(text, f).Width + 56f);
            using (var br = new SolidBrush(Color.FromArgb((int)(alpha * 228), accent.R, accent.G, accent.B)))
                FillRoundedRect(g, br, cx - w * 0.5f, cy - 23f, w, 46f, 23f);
            using (var pen = new Pen(Color.FromArgb((int)(alpha * 110), 255, 255, 255), 1.5f))
                DrawRoundedRectPath(g, pen, cx - w * 0.5f, cy - 23f, w, 46f, 23f);
            DrawText(g, text, _ffSemi, 21f, Color.FromArgb((int)(alpha * 255), 255, 255, 255), cx, cy, StringAlignment.Center);
        }

        private static void DrawTutorialBar(Graphics g, string tag, string desc, float cx, float cy, double alpha)
        {
            alpha = Clamp01(alpha);
            if (alpha <= 0.02) return;
            float tagTextW, descTextW;
            using (var ft = new Font(_ffSemi, 18f, FontStyle.Regular, GraphicsUnit.Pixel))
                tagTextW = g.MeasureString(tag, ft).Width;
            using (var fd = new Font(_ffMed, 22f, FontStyle.Regular, GraphicsUnit.Pixel))
                descTextW = g.MeasureString(desc, fd).Width;
            float tagW = Math.Max(110f, tagTextW + 34f);
            float totalW = Math.Min(1720f, tagW + descTextW + 58f);
            float x0 = cx - totalW * 0.5f;

            using (var sh = new SolidBrush(Color.FromArgb((int)(alpha * 48), 0, 0, 0)))
                FillRoundedRect(g, sh, x0 + 2f, cy - 28f, totalW, 60f, 30f);
            using (var br = new SolidBrush(Color.FromArgb((int)(alpha * 226), 18, 20, 28)))
                FillRoundedRect(g, br, x0, cy - 30f, totalW, 60f, 30f);
            using (var pen = new Pen(Color.FromArgb((int)(alpha * 90), 255, 255, 255), 1.5f))
                DrawRoundedRectPath(g, pen, x0, cy - 30f, totalW, 60f, 30f);

            using (var tbr = new SolidBrush(Color.FromArgb((int)(alpha * 245), 10, 132, 255)))
                FillRoundedRect(g, tbr, x0 + 10f, cy - 20f, tagW, 40f, 20f);
            DrawText(g, tag, _ffSemi, 18f, Color.FromArgb((int)(alpha * 255), 255, 255, 255),
                x0 + 10f + tagW * 0.5f, cy, StringAlignment.Center);
            DrawText(g, desc, _ffMed, 22f, Color.FromArgb((int)(alpha * 245), 240, 244, 252),
                x0 + 24f + tagW, cy, StringAlignment.Near);
        }

        private static void DrawCursor(Graphics g, float x, float y, bool pressed)
        {
            float s = pressed ? 0.88f : 1.0f;
            PointF[] pts = {
                new PointF(x, y),
                new PointF(x, y + 34 * s),
                new PointF(x + 9 * s, y + 26 * s),
                new PointF(x + 17 * s, y + 40 * s),
                new PointF(x + 23 * s, y + 37 * s),
                new PointF(x + 15 * s, y + 23 * s),
                new PointF(x + 26 * s, y + 23 * s)
            };
            using (var br = new SolidBrush(Color.FromArgb(255, 24, 24, 28)))
                g.FillPolygon(br, pts);
            using (var pen = new Pen(Color.White, 2.5f) { LineJoin = LineJoin.Round })
                g.DrawPolygon(pen, pts);
        }

        private static void DrawKeycapPill(Graphics g, string text, float cx, float cy, double alpha)
        {
            if (alpha <= 0.01) return;
            using (var br = new SolidBrush(Color.FromArgb((int)(alpha * 220), 20, 22, 28)))
                FillRoundedRect(g, br, cx - 240f, cy - 34f, 480f, 68f, 34f);
            using (var pen = new Pen(Color.FromArgb((int)(alpha * 140), 255, 255, 255), 2f))
                DrawRoundedRectPath(g, pen, cx - 240f, cy - 34f, 480f, 68f, 34f);
            DrawText(g, text, _ffSemi, 30f, Color.FromArgb((int)(alpha * 255), 255, 255, 255), cx, cy, StringAlignment.Center);
        }

        private static void DrawGradientSlide(Graphics g, float x, float y, Color c1, Color c2, string label)
        {
            using (var lg = new LinearGradientBrush(new RectangleF(x, y, W, H), c1, c2, 35f))
                g.FillRectangle(lg, x, y, W, H);
            DrawText(g, label, _ffSemi, 260f, Color.FromArgb(55, 255, 255, 255), x + W * 0.5f, H * 0.5f, StringAlignment.Center);
        }

        private static Bitmap BuildAct1Background()
        {
            var bmp = new Bitmap(W, H, PixelFormat.Format32bppArgb);
            using (var g = CreateGraphics(bmp))
            {
                using (var lg = new LinearGradientBrush(new Rectangle(0, 0, W, H), Color.White, Color.FromArgb(242, 242, 247), 35f))
                    g.FillRectangle(lg, 0, 0, W, H);
                DrawGlowBlob(g, W * 0.80f, H * 0.22f, 760f, Color.FromArgb(56, 0, 122, 255));
                DrawGlowBlob(g, W * 0.18f, H * 0.80f, 820f, Color.FromArgb(50, 191, 90, 242));
                DrawGlowBlob(g, W * 0.90f, H * 0.85f, 640f, Color.FromArgb(38, 255, 159, 10));
                DrawText(g, "Liquid Glass", _ffSemi, 240f, Color.FromArgb(29, 29, 31), W / 2f, H / 2f - 16f, StringAlignment.Center);
            }
            return bmp;
        }

        private static Bitmap BuildNineMaterialsBg()
        {
            var bmp = new Bitmap(W, H, PixelFormat.Format32bppArgb);
            using (var g = CreateGraphics(bmp))
            {
                g.Clear(Color.FromArgb(7, 9, 15));
                DrawGlowBlob(g, W * 0.16f, H * 0.30f, 820f, Color.FromArgb(145, 10, 132, 255));
                DrawGlowBlob(g, W * 0.50f, H * 0.60f, 920f, Color.FromArgb(135, 94, 92, 230));
                DrawGlowBlob(g, W * 0.84f, H * 0.40f, 820f, Color.FromArgb(135, 191, 90, 242));
                DrawGlowBlob(g, W * 0.78f, H * 0.85f, 740f, Color.FromArgb(120, 255, 55, 95));

                float[] rowYs = { 320f, 575f, 830f };
                Color[] leftCols = { Color.FromArgb(220, 50, 215, 255), Color.FromArgb(220, 191, 90, 242), Color.FromArgb(220, 48, 209, 88) };
                Color[] rightCols = { Color.FromArgb(220, 255, 110, 180), Color.FromArgb(220, 255, 159, 10), Color.FromArgb(220, 10, 132, 255) };
                for (int r = 0; r < 3; r++)
                {
                    using (var lg = new LinearGradientBrush(new PointF(0, rowYs[r]), new PointF(W, rowYs[r]), leftCols[r], rightCols[r]))
                    using (var pen = new Pen(lg, 13f))
                        g.DrawBezier(pen, new PointF(-40, rowYs[r] + 38), new PointF(620, rowYs[r] - 58), new PointF(1300, rowYs[r] + 58), new PointF(W + 40, rowYs[r] - 32));
                }
            }
            return bmp;
        }

        private static Bitmap BuildAct6ChoreographyBg()
        {
            var bmp = new Bitmap(W, H, PixelFormat.Format32bppArgb);
            using (var g = CreateGraphics(bmp))
            {
                g.Clear(Color.FromArgb(246, 247, 251));
                using (var b1 = new SolidBrush(Color.FromArgb(0, 122, 255)))
                    FillRoundedRect(g, b1, 180, 250, 440, 580, 46);
                using (var b2 = new SolidBrush(Color.FromArgb(255, 55, 95)))
                    g.FillEllipse(b2, 740, 320, 440, 440);
                using (var b3 = new SolidBrush(Color.FromArgb(48, 209, 88)))
                    FillRoundedRect(g, b3, 1240, 260, 480, 260, 46);
                using (var b4 = new SolidBrush(Color.FromArgb(255, 159, 10)))
                    FillRoundedRect(g, b4, 1240, 560, 480, 270, 46);
                DrawText(g, "TIMELINE", _ffSemi, 185f, Color.FromArgb(44, 29, 29, 31), W / 2f, H / 2f + 10f, StringAlignment.Center);
            }
            return bmp;
        }

        private static Bitmap BuildFinaleBg()
        {
            var bmp = new Bitmap(W, H, PixelFormat.Format32bppArgb);
            using (var g = CreateGraphics(bmp))
            {
                using (var lg = new LinearGradientBrush(new Rectangle(0, 0, W, H), Color.FromArgb(252, 252, 254), Color.FromArgb(238, 240, 246), 45f))
                    g.FillRectangle(lg, 0, 0, W, H);
                DrawGlowBlob(g, W * 0.25f, H * 0.32f, 680f, Color.FromArgb(68, 10, 132, 255));
                DrawGlowBlob(g, W * 0.74f, H * 0.65f, 700f, Color.FromArgb(62, 191, 90, 242));
                DrawGlowBlob(g, W * 0.50f, H * 0.48f, 540f, Color.FromArgb(48, 255, 159, 10));
            }
            return bmp;
        }

        private static Dictionary<string, object> StandardGlass(double x, double y, double w, double h,
            double r, double corner, int shape, double lightDeg)
        {
            double rad = lightDeg * Math.PI / 180.0;
            return new Dictionary<string, object>
            {
                {"x", x}, {"y", y}, {"w", w}, {"h", h}, {"r", r}, {"corner", corner}, {"shape", (double)shape}, {"rot", 0.0},
                {"bezel", 22.0}, {"thickness", 54.0}, {"ior", 1.52}, {"blur", 0.0},
                {"edgeBend", 0.82}, {"edgeAngle", 1.25}, {"refract", 0.95}, {"mag", 0.025},
                {"dispersion", 0.22}, {"dispDepth", 0.18}, {"glowWidth", 3.4},
                {"grainAngle", 0.0}, {"grainScale", 1.31}, {"grain", 0.0},
                {"tint", 0.04}, {"tintColor", new double[]{1, 1, 1}}, {"spec", 1.25},
                {"shadow", 0.36}, {"shadowY", 12.0}, {"inner", 0.10}, {"opacity", 1.0},
                {"light", new double[]{Math.Cos(rad), Math.Sin(rad)}}
            };
        }

        private static Dictionary<string, object> PresetCard(string name, double x, double y, double w, double h,
            double r, double corner, double lightDeg)
        {
            var c = StandardGlass(x, y, w, h, r, corner, 0, lightDeg);
            switch (name)
            {
                case "磨砂玻璃":
                    c["bezel"] = 16.0; c["thickness"] = 28.0; c["ior"] = 1.38; c["blur"] = 34.0;
                    c["edgeBend"] = 0.45; c["edgeAngle"] = 1.40; c["refract"] = 0.38; c["mag"] = 0.008;
                    c["dispersion"] = 0.08; c["tint"] = 0.20; c["spec"] = 0.75; c["grain"] = 0.32; c["inner"] = 0.25;
                    break;
                case "水晶高透":
                    c["bezel"] = 38.0; c["thickness"] = 88.0; c["ior"] = 1.68; c["edgeBend"] = 1.15;
                    c["edgeAngle"] = 1.05; c["refract"] = 1.35; c["mag"] = 0.055;
                    c["dispersion"] = 0.95; c["dispDepth"] = 0.52; c["tint"] = 0.0; c["spec"] = 1.55;
                    break;
                case "烟熏深色":
                    c["bezel"] = 22.0; c["thickness"] = 52.0; c["ior"] = 1.50; c["blur"] = 12.0;
                    c["edgeBend"] = 0.78; c["refract"] = 0.85; c["mag"] = 0.020; c["dispersion"] = 0.20;
                    c["tint"] = 0.46; c["tintColor"] = new double[] { 0.07, 0.09, 0.14 }; c["spec"] = 1.15; c["inner"] = 0.28; c["grain"] = 0.08;
                    break;
                case "胶囊按钮":
                    c["bezel"] = 16.0; c["thickness"] = 42.0; c["ior"] = 1.50; c["blur"] = 2.0;
                    c["edgeBend"] = 0.75; c["refract"] = 0.82; c["mag"] = 0.020;
                    c["dispersion"] = 0.18; c["tint"] = 0.08; c["spec"] = 1.35;
                    break;
                case "白雾面板":
                    c["bezel"] = 14.0; c["thickness"] = 22.0; c["ior"] = 1.32; c["blur"] = 28.0;
                    c["edgeBend"] = 0.35; c["edgeAngle"] = 1.50; c["refract"] = 0.25; c["mag"] = 0.0;
                    c["dispersion"] = 0.0; c["tint"] = 0.52; c["spec"] = 0.65; c["grain"] = 0.14;
                    break;
                case "冰晶":
                    c["bezel"] = 32.0; c["thickness"] = 72.0; c["ior"] = 1.60; c["blur"] = 2.0;
                    c["edgeBend"] = 1.00; c["refract"] = 1.15; c["mag"] = 0.04;
                    c["dispersion"] = 0.82; c["dispDepth"] = 0.48; c["tint"] = 0.24;
                    c["tintColor"] = new double[] { 0.48, 0.82, 1.0 }; c["spec"] = 1.50; c["grain"] = 0.22; c["grainScale"] = 2.2;
                    break;
                case "液态金属":
                    c["bezel"] = 34.0; c["thickness"] = 78.0; c["ior"] = 1.65; c["edgeBend"] = 1.15;
                    c["edgeAngle"] = 1.0; c["refract"] = 1.40; c["mag"] = 0.075;
                    c["dispersion"] = 0.12; c["tint"] = 0.54;
                    c["tintColor"] = new double[] { 0.70, 0.75, 0.82 }; c["spec"] = 1.95; c["inner"] = 0.38; c["grain"] = 0.04;
                    break;
                case "玻璃砖":
                    c["bezel"] = 52.0; c["thickness"] = 104.0; c["ior"] = 1.58; c["blur"] = 14.0;
                    c["edgeBend"] = 1.15; c["edgeAngle"] = 0.88; c["refract"] = 1.18; c["mag"] = 0.030;
                    c["dispersion"] = 0.35; c["dispDepth"] = 0.35; c["tint"] = 0.12;
                    c["tintColor"] = new double[] { 0.86, 0.96, 0.94 }; c["spec"] = 1.05; c["inner"] = 0.68; c["grain"] = 0.52;
                    c["grainAngle"] = 90.0 * Math.PI / 180.0; c["grainScale"] = 2.8;
                    break;
            }
            return c;
        }

        private static unsafe void CopyPixelsToBitmap(byte[] bgra, Bitmap bmp)
        {
            var data = bmp.LockBits(new Rectangle(0, 0, W, H), ImageLockMode.WriteOnly, PixelFormat.Format32bppArgb);
            try
            {
                int rowBytes = W * 4;
                fixed (byte* sBase = bgra)
                {
                    byte* dBase = (byte*)data.Scan0;
                    int stride = data.Stride;
                    for (int y = 0; y < H; y++)
                        Buffer.MemoryCopy(sBase + (long)y * rowBytes, dBase + (long)y * stride, rowBytes, rowBytes);
                }
            }
            finally { bmp.UnlockBits(data); }
        }

        private static unsafe void BlendBitmaps(Bitmap fromBmp, Bitmap toBmp, float alpha)
        {
            int a256 = Math.Max(0, Math.Min(256, (int)Math.Round(alpha * 256f)));
            int inv = 256 - a256;
            var dFrom = fromBmp.LockBits(new Rectangle(0, 0, W, H), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
            var dTo = toBmp.LockBits(new Rectangle(0, 0, W, H), ImageLockMode.ReadWrite, PixelFormat.Format32bppArgb);
            try
            {
                byte* pF = (byte*)dFrom.Scan0;
                byte* pT = (byte*)dTo.Scan0;
                int total = W * H * 4;
                for (int i = 0; i < total; i += 4)
                {
                    pT[i] = (byte)((pF[i] * inv + pT[i] * a256) >> 8);
                    pT[i + 1] = (byte)((pF[i + 1] * inv + pT[i + 1] * a256) >> 8);
                    pT[i + 2] = (byte)((pF[i + 2] * inv + pT[i + 2] * a256) >> 8);
                    pT[i + 3] = 255;
                }
            }
            finally { fromBmp.UnlockBits(dFrom); toBmp.UnlockBits(dTo); }
        }

        private static unsafe void ApplyGlobalBrightness(Bitmap bmp, float mul)
        {
            int m256 = Math.Max(0, Math.Min(256, (int)Math.Round(mul * 256f)));
            var data = bmp.LockBits(new Rectangle(0, 0, W, H), ImageLockMode.ReadWrite, PixelFormat.Format32bppArgb);
            try
            {
                byte* p = (byte*)data.Scan0;
                int total = W * H * 4;
                for (int i = 0; i < total; i += 4)
                {
                    p[i] = (byte)((p[i] * m256) >> 8);
                    p[i + 1] = (byte)((p[i + 1] * m256) >> 8);
                    p[i + 2] = (byte)((p[i + 2] * m256) >> 8);
                }
            }
            finally { bmp.UnlockBits(data); }
        }

        private static void SaveMontage4x3(List<Bitmap> frames, string path)
        {
            int cols = 4, rows = 3, tw = 640, th = 360;
            using (var m = new Bitmap(cols * tw, rows * th, PixelFormat.Format32bppArgb))
            {
                using (var g = Graphics.FromImage(m))
                {
                    g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                    g.Clear(Color.Black);
                    for (int i = 0; i < frames.Count && i < 12; i++)
                        g.DrawImage(frames[i], (i % cols) * tw, (i / cols) * th, tw, th);
                }
                m.Save(path, ImageFormat.Png);
            }
        }

        private static Graphics CreateGraphics(Bitmap bmp)
        {
            var g = Graphics.FromImage(bmp);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
            return g;
        }

        private static void DrawText(Graphics g, string text, FontFamily ff, float emSize, Color color,
            float x, float y, StringAlignment align)
        {
            using (var f = new Font(ff, emSize, FontStyle.Regular, GraphicsUnit.Pixel))
            using (var br = new SolidBrush(color))
            using (var sf = new StringFormat { Alignment = align, LineAlignment = StringAlignment.Center })
                g.DrawString(text, f, br, x, y, sf);
        }

        private static void DrawGlowBlob(Graphics g, float cx, float cy, float r, Color centerColor)
        {
            using (var path = new GraphicsPath())
            {
                path.AddEllipse(cx - r, cy - r, r * 2f, r * 2f);
                using (var pgb = new PathGradientBrush(path))
                {
                    pgb.CenterColor = centerColor;
                    pgb.SurroundColors = new[] { Color.FromArgb(0, centerColor.R, centerColor.G, centerColor.B) };
                    g.FillEllipse(pgb, cx - r, cy - r, r * 2f, r * 2f);
                }
            }
        }

        private static GraphicsPath CreateRoundedPath(float x, float y, float w, float h, float r)
        {
            var path = new GraphicsPath();
            float d = Math.Min(Math.Min(Math.Max(2f, w), Math.Max(2f, h)), Math.Max(2f, r * 2f));
            path.AddArc(x, y, d, d, 180, 90);
            path.AddArc(x + w - d, y, d, d, 270, 90);
            path.AddArc(x + w - d, y + h - d, d, d, 0, 90);
            path.AddArc(x, y + h - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        private static void FillRoundedRect(Graphics g, Brush br, float x, float y, float w, float h, float r)
        {
            using (var p = CreateRoundedPath(x, y, w, h, r)) g.FillPath(br, p);
        }

        private static void DrawRoundedRectPath(Graphics g, Pen pen, float x, float y, float w, float h, float r)
        {
            using (var p = CreateRoundedPath(x, y, w, h, r)) g.DrawPath(pen, p);
        }

        private static void LoadFonts()
        {
            _pfc = new PrivateFontCollection();
            _ffSemi = LoadFontFamily("PingFangSC-Semibold.ttf") ?? new FontFamily("Microsoft YaHei UI");
            _ffMed = LoadFontFamily("PingFangSC-Medium.ttf") ?? _ffSemi;
            _ffReg = LoadFontFamily("PingFangSC-Regular.ttf") ?? _ffMed;
            _ffLight = LoadFontFamily("PingFangSC-Light.ttf") ?? _ffReg;
        }

        private static FontFamily LoadFontFamily(string fileName)
        {
            string[] dirs = {
                @"C:\Windows\Fonts",
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), @"Microsoft\Windows\Fonts")
            };
            foreach (string d in dirs)
            {
                string p = Path.Combine(d, fileName);
                if (File.Exists(p))
                {
                    int before = _pfc.Families.Length;
                    _pfc.AddFontFile(p);
                    if (_pfc.Families.Length > before)
                        return _pfc.Families[_pfc.Families.Length - 1];
                }
            }
            return null;
        }

        private static double Clamp01(double v) => v < 0 ? 0 : (v > 1 ? 1 : v);
        private static double Lerp(double a, double b, double t) => a + (b - a) * t;
        private static double SmoothStep(double a, double b, double x) { double t = Clamp01((x - a) / (b - a)); return t * t * (3.0 - 2.0 * t); }
        private static double EaseOutCubic(double t) { t = Clamp01(t); return 1.0 - Math.Pow(1.0 - t, 3.0); }
        private static double EaseInOutCubic(double t) { t = Clamp01(t); return t < 0.5 ? 4 * t * t * t : 1 - Math.Pow(-2 * t + 2, 3) / 2; }
        private static double EaseOutExpo(double t) { t = Clamp01(t); return t >= 1.0 ? 1.0 : 1.0 - Math.Pow(2.0, -10.0 * t); }
        private static double SpringOut(double t)
        {
            t = Clamp01(t);
            if (t == 0 || t == 1) return t;
            return Math.Pow(2.0, -9.0 * t) * Math.Sin((t * 10.0 - 0.75) * (2.0 * Math.PI / 3.0)) + 1.0;
        }
        private static double EaseAppleMorph(double x)
        {
            x = Clamp01(x);
            double lo = 0, hi = 1;
            for (int i = 0; i < 16; i++)
            {
                double mid = (lo + hi) * 0.5, u = 1.0 - mid;
                double cx = 3 * u * u * mid * 0.22 + 3 * u * mid * mid * 0.35 + mid * mid * mid;
                if (cx < x) lo = mid; else hi = mid;
            }
            double t = (lo + hi) * 0.5, ut = 1.0 - t;
            return 3 * ut * ut * t * 0.02 + 3 * ut * t * t * 1.0 + t * t * t;
        }
    }
}
