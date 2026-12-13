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
        private const int W = 3840;
        private const int H = 2160;
        private const float LW = 1920f;
        private const float LH = 1080f;
        private const float S = 2f; // 逻辑 1920x1080 -> 原生 4K 3840x2160
        private const int FPS = 60;
        private const int V_BITRATE = 45000000; // 45 Mbps 4K60 H.264
        private const int A_BITRATE_BPS = 24000; // 192 kbps AAC

        private const string DefaultBgm = @"F:\我的文件\歌曲\高级歌曲\River (Original Mix) - Axero.flac";
        private const double TargetDurationSec = 84.0;

        // 8 个全新章节：与 River (Axero) 0-16s 轻快前奏 / 16-46s 教学律动 / 48-76s 副歌高潮 / 78-84s 收尾自然契合
        private static readonly double[] SceneStarts = {
            0.0,   // Ch1: 全新开场 (Layered Depth Stack)
            6.5,   // Ch2: 特写教学 01 · 一键变玻璃 + 双击改字特写
            16.0,  // Ch3: 特写教学 02 · 16 项光影、键盘输数、双击恢复、材质速览
            26.5,  // Ch4: 特写教学 03 · 拖动快照跟手 → 松手重算 + 复制不丢选区
            36.5,  // Ch5: v5.1 重磅特写 · 录制动画 & 改窗格时间条缩进联动 + 一键「更新视频」
            48.0,  // Ch6: v5.1 重磅特写 · 一键「删除视频」无损还原原玻璃 (48s 副歌切入)
            58.0,  // Ch7: 教学 04 · 双页胶片平滑变形切换 & 免插件 .pptx 分享
            69.5   // Ch8: v5.1 双版本对比 + 3 步安装图解 + Finale (78-84s 自然收尾)
        };

        private static readonly double[] KeyframeTimes = {
            3.2, 9.2, 13.8, 19.8,
            29.2, 34.2, 38.6, 41.8,
            46.2, 55.2, 63.5, 74.0
        };

        // v5.1 十键 Ribbon 中心 X 坐标（逻辑 1920x1080 空间）
        private static readonly float[] RibbonBtnXs = {
            76f, 166f, 256f,
            368f,
            482f, 574f,
            692f, 784f, 876f, 968f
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

            LoadFonts();
            string photoPath = Path.Combine(_root, @"studio\assets\bg-photo.jpg");
            if (File.Exists(photoPath))
                _photoBg = new Bitmap(photoPath); // 保留原生 2400x1601 高分辨率，直绘至 4K 画布不降采样

            if (args.Length >= 1 && args[0] == "--cover")
            {
                RenderBilibiliCover();
                if (_photoBg != null) _photoBg.Dispose();
                if (_pfc != null) _pfc.Dispose();
                return 0;
            }

            if (args.Length >= 1 && args[0] == "--test4k")
            {
                string testPath = Path.Combine(_outDir, "_test4k_probe.mp4");
                try
                {
                    using (var bmp = new Bitmap(W, H, PixelFormat.Format32bppArgb))
                    using (var g = CreateGraphics(bmp))
                    {
                        g.Clear(Color.FromArgb(14, 18, 30));
                        DrawText(g, "4K60 Test", _ffSemi, 120f, Color.White, LW / 2f, LH / 2f, StringAlignment.Center);
                        using (var writer = new AvMp4Writer(testPath, W, H, FPS, V_BITRATE, 44100, 2, A_BITRATE_BPS))
                        {
                            byte[] silence = new byte[1024 * 4];
                            for (int i = 0; i < 10; i++)
                            {
                                var data = bmp.LockBits(new Rectangle(0, 0, W, H), ImageLockMode.ReadOnly, PixelFormat.Format32bppRgb);
                                try { writer.WriteVideoFrame(data.Scan0, data.Stride); }
                                finally { bmp.UnlockBits(data); }
                                writer.WriteAudioChunk(silence, 0, silence.Length);
                            }
                            writer.Finish();
                        }
                    }
                    var tfi = new FileInfo(testPath);
                    Console.WriteLine("4K60 probe OK: " + tfi.Length + " bytes");
                    try { File.Delete(testPath); } catch { }
                    return 0;
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("4K60 probe failed: " + ex.GetType().Name + ": " + ex.Message);
                    return 3;
                }
                finally
                {
                    try { Mf.MFShutdown(); } catch { }
                    if (_photoBg != null) _photoBg.Dispose();
                    if (_pfc != null) _pfc.Dispose();
                }
            }

            string bgmPath = args.Length > 0 && File.Exists(args[0]) ? args[0] : DefaultBgm;
            if (!File.Exists(bgmPath))
            {
                Console.Error.WriteLine("Audio file not found: " + bgmPath);
                return 2;
            }

            // 同步输出 B 站 16:9（中部 4:3 安全区）封面
            RenderBilibiliCover();

            Console.WriteLine("Decoding audio: " + bgmPath);
            var audio = AudioMf.DecodeAudio(bgmPath, FPS, startSec: 0.0, maxDurSec: TargetDurationSec, fadeInSec: 0.25, fadeOutSec: 2.80);
            _totalDur = audio.DurationSec;
            int totalFrames = Math.Max(1, (int)Math.Round(_totalDur * FPS));
            Console.WriteLine(string.Format("Audio: {0:0.00}s, {1} Hz, {2} ch, {3} frames @ {4}x{5} {6}fps",
                _totalDur, audio.SampleRate, audio.Channels, totalFrames, W, H, FPS));

            var bgOpenBmp = BuildOpenerStudioBg(); var bgOpen = NativeGlassEngine.BgraSurface.FromBitmap(bgOpenBmp);
            var bgEndBmp = BuildFinaleStudioBg(); var bgEnd = NativeGlassEngine.BgraSurface.FromBitmap(bgEndBmp);

            var sess = new NativeGlassEngine.Session(bgOpen);
            var frameBmp = new Bitmap(W, H, PixelFormat.Format32bppArgb);
            var prevBmp = new Bitmap(W, H, PixelFormat.Format32bppArgb);
            var keyframes = new List<Bitmap>();
            int nextKf = 0;

            string mp4Path = Path.Combine(_outDir, "LiquidGlass_v5.1_Promo_4K.mp4");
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

                        RenderChapter(sc, u, t, energy, punch, sess, bgOpen, bgEnd, frameBmp);

                        double fadeWin = 0.30;
                        double intoSc = t - scStart;
                        if (sc > 0 && intoSc < fadeWin)
                        {
                            double alpha = EaseInOutCubic(intoSc / fadeWin);
                            double pStart = SceneStarts[sc - 1];
                            double pU = Clamp01((t - pStart) / Math.Max(0.01, scStart - pStart));
                            RenderChapter(sc - 1, pU, t, energy, punch, sess, bgOpen, bgEnd, prevBmp);
                            BlendBitmaps(prevBmp, frameBmp, (float)alpha);
                        }

                        if (t < 0.30)
                            ApplyGlobalBrightness(frameBmp, (float)EaseOutCubic(t / 0.30));
                        else if (t > _totalDur - 1.2)
                            ApplyGlobalBrightness(frameBmp, (float)EaseOutCubic((_totalDur - t) / 1.2));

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
                            Console.WriteLine(string.Format("  [{0,4}/{1}] t={2:0.0}s ch={3} E={4:0.00} P={5:0.00} elapsed={6:0.0}s",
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
            catch (Exception ex)
            {
                Console.Error.WriteLine("FATAL: " + ex.GetType().Name + ": " + ex.Message + "\n" + ex.StackTrace);
                return 1;
            }
            finally
            {
                try { Mf.MFShutdown(); } catch { }
            }

            if (keyframes.Count > 0)
            {
                string montagePath = Path.Combine(_outDir, "promo_v51_4k_montage.png");
                SaveMontage4x3(keyframes, montagePath);
                foreach (var k in keyframes) k.Dispose();
                Console.WriteLine("Saved montage: " + montagePath);
            }

            frameBmp.Dispose(); prevBmp.Dispose();
            bgOpenBmp.Dispose(); bgEndBmp.Dispose();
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

        private static void RenderChapter(
            int ch, double u, double globalT, float energy, float punch,
            NativeGlassEngine.Session sess,
            NativeGlassEngine.BgraSurface bgOpen,
            NativeGlassEngine.BgraSurface bgEnd,
            Bitmap dst)
        {
            switch (ch)
            {
                case 0: RenderCh1Opener(u, energy, punch, sess, bgOpen, dst); break;
                case 1: RenderCh2ApplyAndTypeMacro(u, punch, sess, dst); break;
                case 2: RenderCh3ParamAndPresetsMacro(u, energy, punch, sess, dst); break;
                case 3: RenderCh4DragLoupeAndCopy(u, punch, sess, dst); break;
                case 4: RenderCh5UpdateVideoMacro(u, energy, punch, sess, dst); break;
                case 5: RenderCh6DeleteRestoreMacro(u, energy, punch, sess, dst); break;
                case 6: RenderCh7FilmstripMorphAndShare(u, energy, punch, sess, dst); break;
                default: RenderCh8EditionsInstallFinale(u, energy, punch, sess, bgEnd, dst); break;
            }
        }

        /* ================================================================
           B 站封面生成：16:9 画幅，全部关键文字/主玻璃严守中部 4:3 (x: 240..1680) 安全区
           ================================================================ */
        private static void RenderBilibiliCover()
        {
            using (var bgBmp = new Bitmap(W, H, PixelFormat.Format32bppArgb))
            using (var coverBmp = new Bitmap(W, H, PixelFormat.Format32bppArgb))
            {
                using (var g = CreateGraphics(bgBmp))
                {
                    g.Clear(Color.FromArgb(10, 14, 26));
                    if (_photoBg != null)
                    {
                        // 16:9 铺满高对比柔光摄影底图 + 暗角遮罩，让两侧 16:9 延展自然饱满
                        g.DrawImage(_photoBg, 0f, 0f, LW, LH);
                        using (var dim = new SolidBrush(Color.FromArgb(155, 10, 14, 26)))
                            g.FillRectangle(dim, 0f, 0f, LW, LH);
                    }
                    DrawGlowBlob(g, LW * 0.30f, LH * 0.32f, 700f, Color.FromArgb(145, 10, 132, 255));
                    DrawGlowBlob(g, LW * 0.72f, LH * 0.68f, 700f, Color.FromArgb(135, 191, 90, 242));
                    DrawGlowBlob(g, LW * 0.50f, LH * 0.85f, 520f, Color.FromArgb(90, 48, 209, 88));

                    // 16:9 外翼柔化纯色装饰弧光（无任何重要信息，被 4:3 裁掉也零损失）
                    using (var pen = new Pen(Color.FromArgb(35, 255, 255, 255), 2f))
                    {
                        g.DrawEllipse(pen, -180f, 220f, 440f, 440f);
                        g.DrawEllipse(pen, LW - 260f, 420f, 440f, 440f);
                    }
                }

                var sess = new NativeGlassEngine.Session(NativeGlassEngine.BgraSurface.FromBitmap(bgBmp));
                // 中部 4:3 安全区 (240..1680) 内的主液态玻璃卡 + 叠层棱镜 + 底部三个小胶囊
                var cPrism = PresetCard("冰晶", 1420, 320, 280, 280, 140, 2.0, -45);
                var cHero = StandardGlass(960, 515, 1220, 520, 68, 4.0, 0, -58);
                cHero["bezel"] = 30.0; cHero["thickness"] = 68.0; cHero["dispersion"] = 0.42; cHero["spec"] = 1.65; cHero["tint"] = 0.08;

                var cTag1 = PresetCard("胶囊按钮", 500, 895, 360, 96, 48, 2.0, -50);
                cTag1["tint"] = 0.16; cTag1["tintColor"] = new double[] { 0.25, 0.65, 1.0 };
                var cTag2 = PresetCard("胶囊按钮", 960, 895, 380, 96, 48, 2.0, -50);
                cTag2["tint"] = 0.16; cTag2["tintColor"] = new double[] { 0.65, 0.40, 1.0 };
                var cTag3 = PresetCard("胶囊按钮", 1420, 895, 360, 96, 48, 2.0, -50);
                cTag3["tint"] = 0.16; cTag3["tintColor"] = new double[] { 0.20, 0.82, 0.55 };

                RenderGlassCards(sess, new List<Dictionary<string, object>> { cPrism, cHero, cTag1, cTag2, cTag3 }, coverBmp);

                using (var g = CreateGraphics(coverBmp))
                {
                    // 全部关键视觉元素严格居中在 x = 320 .. 1600（远离 4:3 边界 240..1680 至少 80px！）
                    DrawBadgePill(g, "v5.1 全新发布  ·  PowerPoint 液态玻璃插件", LW / 2f, 165f, Color.FromArgb(10, 132, 255), 1.0);

                    DrawText(g, "Liquid Glass", _ffSemi, 142f, Color.FromArgb(80, 0, 0, 0), LW / 2f, 444f, StringAlignment.Center);
                    DrawText(g, "Liquid Glass", _ffSemi, 142f, Color.White, LW / 2f, 438f, StringAlignment.Center);

                    DrawText(g, "iOS 26 质感一键上页  ·  新版演示 & 零基础教程", _ffSemi, 44f, Color.FromArgb(245, 240, 246, 255),
                        LW / 2f, 575f, StringAlignment.Center);

                    DrawText(g, "5.1", _ffSemi, 72f, Color.FromArgb(245, 255, 255, 255), 1420f, 320f, StringAlignment.Center);

                    DrawText(g, "新增：更新 / 删除视频", _ffSemi, 29f, Color.White, 500f, 895f, StringAlignment.Center);
                    DrawText(g, "16 项光影 · 9 套材质", _ffSemi, 29f, Color.White, 960f, 895f, StringAlignment.Center);
                    DrawText(g, "新增：纯静态精简版", _ffSemi, 29f, Color.White, 1420f, 895f, StringAlignment.Center);
                }

                string cover4k = Path.Combine(_outDir, "LiquidGlass_v5.1_Cover_4K.png");
                coverBmp.Save(cover4k, ImageFormat.Png);

                // B 站推荐尺寸 1920x1080 高清 JPG（体积小且极清）
                string coverJpg = Path.Combine(_outDir, "LiquidGlass_v5.1_Cover_Bilibili.jpg");
                using (var c1080 = new Bitmap(1920, 1080, PixelFormat.Format32bppArgb))
                {
                    using (var g = Graphics.FromImage(c1080))
                    {
                        g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                        g.DrawImage(coverBmp, 0, 0, 1920, 1080);
                    }
                    SaveJpeg(c1080, coverJpg, 95L);
                }

                // 生成 16:9 安全区标线 + 4:3 裁切实效对比预览图，方便肉眼核验
                string checkPath = Path.Combine(_outDir, "LiquidGlass_v5.1_Cover_Check.png");
                using (var chk = new Bitmap(1920, 540, PixelFormat.Format32bppArgb))
                using (var g = Graphics.FromImage(chk))
                {
                    g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                    g.Clear(Color.FromArgb(18, 20, 28));
                    // 左：16:9 完整视图 + 4:3 安全线框 (x: 120..840 on 960x540)
                    g.DrawImage(coverBmp, 0, 0, 960, 540);
                    using (var p = new Pen(Color.FromArgb(220, 255, 214, 10), 3f) { DashStyle = DashStyle.Dash })
                        g.DrawRectangle(p, 120f, 2f, 720f, 536f);
                    // 右：B 站 4:3 实际裁切预览 (960..1680 -> 720x540)
                    g.DrawImage(coverBmp, new RectangleF(1080f, 0f, 720f, 540f),
                        new RectangleF(W * 0.125f, 0f, W * 0.75f, H), GraphicsUnit.Pixel);
                    chk.Save(checkPath, ImageFormat.Png);
                }
                Console.WriteLine("Saved Bilibili cover: " + cover4k + " & " + coverJpg);
            }
        }

        private static void SaveJpeg(Bitmap bmp, string path, long quality)
        {
            ImageCodecInfo jpgEncoder = null;
            foreach (var c in ImageCodecInfo.GetImageEncoders())
                if (c.FormatID == ImageFormat.Jpeg.Guid) { jpgEncoder = c; break; }
            if (jpgEncoder == null) { bmp.Save(path, ImageFormat.Jpeg); return; }
            using (var ep = new EncoderParameters(1))
            using (var p = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, quality))
            {
                ep.Param[0] = p;
                bmp.Save(path, jpgEncoder, ep);
            }
        }

        /* ================================================================
           Chapter 1 (0.0 - 6.5s): 全新开场 — 视差叠层玻璃卡片 + 柔光桌面舞台
           ================================================================ */
        private static void RenderCh1Opener(double u, float energy, float punch,
            NativeGlassEngine.Session sess, NativeGlassEngine.BgraSurface bg, Bitmap dst)
        {
            sess.SetBackground(bg);

            double e1 = EaseOutExpo(Clamp01(u / 0.45));
            double e2 = EaseOutExpo(Clamp01((u - 0.12) / 0.48));
            double e3 = EaseOutExpo(Clamp01((u - 0.24) / 0.50));
            double drift = Math.Sin(u * Math.PI * 1.5);

            var cBack = PresetCard("冰晶", 1210 + drift * 22, 410 + (1.0 - e1) * 90, 420, 420, 210, 2.0, -50 + u * 90);
            cBack["opacity"] = Clamp01(e1 * 1.4);

            var cMain = StandardGlass(1290 - drift * 18, 550 + (1.0 - e2) * 80, 620, 360, 56, 4.0, 0, -65 + u * 110);
            cMain["bezel"] = 26.0; cMain["thickness"] = 62.0; cMain["dispersion"] = 0.34 + punch * 0.12;
            cMain["spec"] = 1.45 + energy * 0.25;
            cMain["opacity"] = Clamp01(e2 * 1.5);

            var cPill = PresetCard("胶囊按钮", 1450 + drift * 28, 725 + (1.0 - e3) * 60, 350, 118, 59, 2.0, -40 + u * 100);
            cPill["tint"] = 0.16; cPill["tintColor"] = new double[] { 0.30, 0.72, 1.0 };
            cPill["opacity"] = Clamp01(e3 * 1.6);

            RenderGlassCards(sess, new List<Dictionary<string, object>> { cBack, cMain, cPill }, dst);

            using (var g = CreateGraphics(dst))
            {
                double ta = SmoothStep(0.06, 0.32, u);
                double sa = SmoothStep(0.20, 0.48, u);

                DrawPillChip(g, "NEW RELEASE  ·  v5.1", 150f, 315f, Color.FromArgb(10, 132, 255), ta, alignLeft: true);
                DrawText(g, "Liquid Glass", _ffSemi, 118f, Color.FromArgb((int)(ta * 245), 255, 255, 255),
                    146f, 445f, StringAlignment.Near);
                DrawText(g, "for PowerPoint", _ffLight, 54f, Color.FromArgb((int)(sa * 210), 195, 212, 238),
                    152f, 545f, StringAlignment.Near);
                DrawText(g, "从快速上手到动画进阶，一镜看懂新版全部功能。", _ffReg, 30f, Color.FromArgb((int)(sa * 200), 175, 190, 215),
                    152f, 645f, StringAlignment.Near);

                if (e2 > 0.3)
                    DrawText(g, "5.1", _ffSemi, 108f, Color.FromArgb((int)(Clamp01(e2) * 235), 255, 255, 255),
                        (float)(1290 - drift * 18), (float)(550 + (1.0 - e2) * 80), StringAlignment.Center);
                if (e3 > 0.3)
                    DrawText(g, "实时折射 · 原生流畅", _ffMed, 26f, Color.FromArgb((int)(Clamp01(e3) * 245), 255, 255, 255),
                        (float)(1450 + drift * 28), (float)(725 + (1.0 - e3) * 60), StringAlignment.Center);
            }
        }

        /* ================================================================
           Chapter 2 (6.5 - 16.0s): 特写教学 01 — 放大看点「应用玻璃」+ 玻璃上直接打字
           ================================================================ */
        private static void RenderCh2ApplyAndTypeMacro(double u, float punch,
            NativeGlassEngine.Session sess, Bitmap dst)
        {
            if (u < 0.44)
            {
                double sub = u / 0.44;
                double press = (sub >= 0.45 && sub <= 0.72) ? Math.Sin((sub - 0.45) / 0.27 * Math.PI) : 0.0;
                bool clicked = sub >= 0.56;

                using (var full = new Bitmap(W, H, PixelFormat.Format32bppArgb))
                {
                    using (var g = CreateGraphics(full))
                    {
                        DrawNativePowerPointShell(g, activeBtnIndex: 0, pressAmount: press, slideThumbIndex: 1);
                        DrawNativeSlideCanvas(g, 285f, 262f, 1580f, 740f, showPhoto: true);
                        using (var br = new SolidBrush(Color.FromArgb(245, 22, 54, 128)))
                            FillRoundedRect(g, br, 680f, 430f, 700f, 320f, 44f);
                        DrawText(g, "年度产品规划", _ffSemi, 64f, Color.White, 1030f, 590f, StringAlignment.Center);
                    }

                    double camZ = EaseInOutCubic(Clamp01(sub / 0.42));
                    float zoom = (float)Lerp(1.25, 2.25, camZ);
                    float focusX = (float)Lerp(420f, 340f, camZ);
                    float focusY = (float)Lerp(270f, 210f, camZ);
                    DrawCameraCrop(full, dst, focusX, focusY, zoom);
                }

                using (var g = CreateGraphics(dst))
                {
                    double camZ = EaseInOutCubic(Clamp01(sub / 0.42));
                    float zoom = (float)Lerp(1.25, 2.25, camZ);
                    float focusX = (float)Lerp(420f, 340f, camZ);
                    float focusY = (float)Lerp(270f, 210f, camZ);

                    PointF btnScreen = WorldToCamera(RibbonBtnXs[0], RibbonBtnY, focusX, focusY, zoom);
                    float mx = (float)Lerp(btnScreen.X + 260f, btnScreen.X, EaseOutCubic(Clamp01(sub / 0.44)));
                    float my = (float)Lerp(btnScreen.Y + 260f, btnScreen.Y, EaseOutCubic(Clamp01(sub / 0.44)));

                    if (clicked)
                    {
                        double rip = Clamp01((sub - 0.56) / 0.35);
                        float rr = (float)(24 + rip * 76);
                        using (var pen = new Pen(Color.FromArgb((int)((1.0 - rip) * 220), 196, 62, 28), 4.5f))
                            g.DrawEllipse(pen, btnScreen.X - rr, btnScreen.Y - rr, rr * 2, rr * 2);
                    }
                    DrawCursor(g, mx, my, press > 0.25, scale: 1.35f);

                    DrawStepCardOverlay(g, "STEP 01 · 生成玻璃",
                        "选中任意形状或文本框",
                        "点击顶部「液态玻璃」→「应用玻璃」",
                        1360f, 760f, 1.0);
                }
                return;
            }

            double bu = (u - 0.44) / 0.56;
            double pop = SpringOut(Clamp01(bu / 0.28));

            using (var bgBmp = new Bitmap(W, H, PixelFormat.Format32bppArgb))
            {
                using (var g = CreateGraphics(bgBmp))
                {
                    if (_photoBg != null) g.DrawImage(_photoBg, 0f, 0f, LW, LH);
                    using (var br = new SolidBrush(Color.FromArgb(48, 10, 14, 24)))
                        g.FillRectangle(br, 0f, 0f, LW, LH);
                }
                sess.SetBackground(NativeGlassEngine.BgraSurface.FromBitmap(bgBmp));
            }

            double cardCx = 1190.0, cardCy = 540.0;
            var card = StandardGlass(cardCx, cardCy, 920 * (0.94 + 0.06 * pop), 440 * (0.94 + 0.06 * pop), 68, 4.0, 0, -55 + bu * 70);
            card["bezel"] = 30.0; card["thickness"] = 66.0; card["dispersion"] = 0.28; card["spec"] = 1.45;
            card["opacity"] = Clamp01(pop * 1.4);

            RenderGlass(sess, card, dst);

            using (var g = CreateGraphics(dst))
            {
                DrawTutorialSidePanel(g, "01", "文字保留在上方\n随时双击修改",
                    "生成玻璃后，原本的文字不会变成死图。\n\n• 仍是一个独立的透明可编辑文本框\n• v5.1 修复：打字编辑期间绝不打断选区",
                    110f, 245f, 520f, 1.0);

                float bx = (float)(cardCx - 430), by = (float)(cardCy - 185), bw = 860f, bh = 370f;
                if (bu > 0.18)
                {
                    using (var pen = new Pen(Color.FromArgb(200, 255, 255, 255), 2.5f) { DashStyle = DashStyle.Dash })
                        DrawRoundedRectPath(g, pen, bx, by, bw, bh, 52f);
                }

                string fullText = "2026 Liquid Glass";
                int typedLen = bu < 0.25 ? 0 : (int)Math.Min(fullText.Length, Math.Floor((bu - 0.25) / 0.55 * (fullText.Length + 1)));
                string shown = typedLen == 0 ? "双击直接输入文字" : fullText.Substring(0, typedLen);
                Color tc = typedLen == 0 ? Color.FromArgb(190, 235, 242, 255) : Color.White;

                DrawText(g, shown, _ffSemi, 74f, tc, (float)cardCx, (float)cardCy, StringAlignment.Center);

                if (bu >= 0.22)
                {
                    bool blink = ((int)(bu * 14.0) % 2) == 0;
                    if (blink)
                    {
                        float tw;
                        using (var f = new Font(_ffSemi, 74f, FontStyle.Regular, GraphicsUnit.Pixel))
                            tw = typedLen == 0 ? 0f : g.MeasureString(shown, f).Width;
                        float caretX = (float)cardCx + tw * 0.5f + 6f;
                        using (var cpen = new Pen(Color.FromArgb(255, 10, 132, 255), 4.5f))
                            g.DrawLine(cpen, caretX, (float)cardCy - 44f, caretX, (float)cardCy + 44f);
                    }
                }

                DrawBadgePill(g, "v5.1 · 文字编辑中自动暂停后台重截，打字不卡顿", (float)cardCx, 855f, Color.FromArgb(10, 132, 255), SmoothStep(0.30, 0.50, bu));
            }
        }

        /* ================================================================
           Chapter 3 (16.0 - 26.5s): 特写教学 02 — 单控件精准调参 & 材质对比
           ================================================================ */
        private static void RenderCh3ParamAndPresetsMacro(double u, float energy, float punch,
            NativeGlassEngine.Session sess, Bitmap dst)
        {
            using (var bgBmp = new Bitmap(W, H, PixelFormat.Format32bppArgb))
            {
                using (var g = CreateGraphics(bgBmp))
                {
                    if (_photoBg != null) g.DrawImage(_photoBg, 0f, 0f, LW, LH);
                    using (var br = new SolidBrush(Color.FromArgb(56, 8, 12, 24)))
                        g.FillRectangle(br, 0f, 0f, LW, LH);
                }
                sess.SetBackground(NativeGlassEngine.BgraSurface.FromBitmap(bgBmp));
            }

            if (u < 0.66)
            {
                double pu = u / 0.66;
                double blurNorm;
                if (pu < 0.38)
                {
                    double t1 = EaseInOutCubic(Clamp01((pu - 0.04) / 0.30));
                    blurNorm = t1 * 0.75; // 0 -> 24 px
                }
                else if (pu < 0.68)
                {
                    double t2 = EaseInOutCubic(Clamp01((pu - 0.50) / 0.12));
                    blurNorm = Lerp(0.75, 0.25, t2); // 24 -> 8 px
                }
                else
                {
                    double t3 = EaseInOutCubic(Clamp01((pu - 0.80) / 0.12));
                    blurNorm = Lerp(0.25, 0.0, t3); // 8 -> 0 px
                }

                double dispVal = 0.22;
                double blurVal = blurNorm * 32.0;

                var preview = StandardGlass(560, 560, 740, 440, 64, 4.0, 0, -55 + u * 80);
                preview["blur"] = blurVal;
                preview["dispersion"] = dispVal;
                preview["dispDepth"] = 0.18;
                preview["bezel"] = 24.0;
                preview["thickness"] = 56.0;
                preview["tint"] = 0.04;
                preview["tintColor"] = new double[] { 1.0, 1.0, 1.0 };
                preview["spec"] = 1.40 + energy * 0.20;

                RenderGlass(sess, preview, dst);

                using (var g = CreateGraphics(dst))
                {
                    float px = 1280f, py = 75f, pw = 560f, ph = 930f;
                    float sx = px + 42f, sw = pw - 84f;
                    float ty1 = py + 235f, ty2 = py + 390f, ty3 = py + 545f, swatchY = py + 760f;

                    DrawMacroParamPane(g, px, py, pw, ph, sx, sw, ty1, ty2, ty3, swatchY,
                        blurNorm, dispVal, 0.0,
                        typingBox: (pu >= 0.44 && pu < 0.65),
                        resetFlash: (pu >= 0.78 && pu <= 0.94));

                    string subTip = pu < 0.38
                        ? "① 拖动滑块：约 90ms 防抖刷新，所调即所见"
                        : (pu < 0.68 ? "② 点进右边数字框，可直接键盘输入精准数值" : "③ 双击参数名称（如「背景模糊」），立刻恢复默认");
                    DrawTutorialSidePanel(g, "02", "16 项光影参数微调特写", subTip, 120f, 100f, 880f, 1.0, compact: true);

                    DrawText(g, string.Format("背景模糊  {0:0} px", blurVal),
                        _ffMed, 34f, Color.FromArgb(240, 244, 248, 255), 560f, 560f, StringAlignment.Center);

                    float mx, my; bool pressed = false;
                    if (pu < 0.38)
                    {
                        mx = sx + (float)(sw * blurNorm); my = ty1; pressed = pu >= 0.04 && pu <= 0.34;
                    }
                    else if (pu < 0.68)
                    {
                        float boxX = sx + sw - 46f, boxY = ty1 - 38f;
                        double mt = EaseOutCubic(Clamp01((pu - 0.38) / 0.09));
                        mx = (float)Lerp(sx + sw * 0.75f, boxX, mt);
                        my = (float)Lerp(ty1, boxY, mt);
                        pressed = pu >= 0.46 && pu <= 0.52;
                    }
                    else
                    {
                        float lblX = sx + 55f, lblY = ty1 - 38f;
                        double mt = EaseOutCubic(Clamp01((pu - 0.68) / 0.10));
                        mx = (float)Lerp(sx + sw - 46f, lblX, mt);
                        my = lblY;
                        pressed = (pu >= 0.78 && pu <= 0.84);
                        if (pu >= 0.78 && pu <= 0.94)
                        {
                            double rip = Clamp01((pu - 0.78) / 0.16);
                            float rr = (float)(16 + rip * 44);
                            using (var pen = new Pen(Color.FromArgb((int)((1.0 - rip) * 230), 196, 62, 28), 3.5f))
                                g.DrawEllipse(pen, lblX - rr, lblY - rr, rr * 2, rr * 2);
                        }
                    }
                    DrawCursor(g, mx, my, pressed, scale: 1.25f);
                }
                return;
            }

            double mu = (u - 0.66) / 0.34;
            string[] mats = { "标准玻璃", "磨砂玻璃", "水晶高透", "液态金属" };
            string[] subs = { "0 模糊 · 清澈通透", "细腻柔雾 · 压得住字", "高折射 · 彩虹色边", "强高光 · 金属质感" };

            var cards = new List<Dictionary<string, object>>();
            for (int i = 0; i < 4; i++)
            {
                double pop = SpringOut(Clamp01((mu - i * 0.08) / 0.35));
                double cx = 270.0 + i * 460.0;
                double cy = 570.0 + (1.0 - pop) * 70.0;
                var c = PresetCard(mats[i], cx, cy, 410 * (0.9 + 0.1 * pop), 440 * (0.9 + 0.1 * pop), 52, 4.0, -60 + mu * 120 + i * 22);
                c["opacity"] = Clamp01(pop * 1.4);
                cards.Add(c);
            }
            RenderGlassCards(sess, cards, dst);

            using (var g = CreateGraphics(dst))
            {
                DrawText(g, "9 套材质预设，一键切换风格", _ffSemi, 68f, Color.White, LW / 2f, 135f, StringAlignment.Center);
                DrawText(g, "点功能区「样式预设」或面板下拉框即可套用（另含 烟熏深色 / 胶囊 / 白雾 / 冰晶 / 玻璃砖）",
                    _ffReg, 28f, Color.FromArgb(220, 232, 240, 255), LW / 2f, 205f, StringAlignment.Center);

                for (int i = 0; i < 4; i++)
                {
                    double ta = SmoothStep(0.05, 0.30, mu - i * 0.08);
                    float cx = 270f + i * 460f;
                    DrawBadgePill(g, mats[i], cx, 535f, Color.FromArgb(20, 24, 34), ta);
                    DrawText(g, subs[i], _ffMed, 22f, Color.FromArgb((int)(ta * 245), 255, 255, 255), cx, 615f, StringAlignment.Center);
                }
            }
        }

        /* ================================================================
           Chapter 4 (26.5 - 36.5s): 特写教学 03 — 拖动与复制均遵守「先跟手快照、松手再重算」
           ================================================================ */
        private static void RenderCh4DragLoupeAndCopy(double u, float punch,
            NativeGlassEngine.Session sess, Bitmap dst)
        {
            using (var bgBmp = new Bitmap(W, H, PixelFormat.Format32bppArgb))
            {
                using (var g = CreateGraphics(bgBmp))
                {
                    g.Clear(Color.FromArgb(245, 247, 252));
                    using (var b1 = new SolidBrush(Color.FromArgb(0, 122, 255)))
                        FillRoundedRect(g, b1, 140f, 340f, 440f, 520f, 46f);
                    using (var b2 = new SolidBrush(Color.FromArgb(255, 55, 95)))
                        g.FillEllipse(b2, 520f, 410f, 420f, 420f);
                    using (var b3 = new SolidBrush(Color.FromArgb(48, 209, 88)))
                        FillRoundedRect(g, b3, 1080f, 330f, 360f, 260f, 40f);
                    using (var b4 = new SolidBrush(Color.FromArgb(255, 159, 10)))
                        FillRoundedRect(g, b4, 1220f, 560f, 520f, 320f, 44f);
                    if (_photoBg != null)
                    {
                        using (var clip = CreateRoundedPath(1060f, 320f, 700f, 580f, 40f))
                        {
                            g.SetClip(clip);
                            g.DrawImage(_photoBg, 1060f, 320f, 700f, 580f);
                            g.ResetClip();
                        }
                    }
                }
                sess.SetBackground(NativeGlassEngine.BgraSurface.FromBitmap(bgBmp));
            }

            double originX = 360.0, originY = 560.0;
            double destX = 760.0, destY = 530.0;
            double dragT = EaseInOutCubic(Clamp01((u - 0.04) / 0.36));
            double x1 = Lerp(originX, destX, dragT);
            double y1 = Lerp(originY, destY, dragT);
            bool releasedAndRefreshed = u >= 0.48;
            bool copied = u >= 0.64;

            if (!releasedAndRefreshed)
            {
                // 第一段拖动：只携带起点蓝色方块的冻结快照平移，不实时重算红圆底图
                var origCard = StandardGlass(originX, originY, 460, 290, 52, 4.0, 0, -55);
                origCard["bezel"] = 28.0; origCard["thickness"] = 66.0; origCard["dispersion"] = 0.45; origCard["spec"] = 1.45;
                CopyPixelsToBitmap(sess.Bg.Pixels, dst);
                DrawFrozenGlassSnapshotMove(sess, origCard, originX, originY, x1, y1, 460, 290, 52, 1.0, dst);
            }
            else if (!copied)
            {
                // 松手后已刷新红圆背景
                var c1 = StandardGlass(x1, y1, 460, 290, 52, 4.0, 0, -55 + u * 60);
                c1["bezel"] = 28.0; c1["thickness"] = 66.0; c1["dispersion"] = 0.45; c1["spec"] = 1.45;
                RenderGlass(sess, c1, dst);
            }
            else
            {
                // 第二段（0:33 附近）：Ctrl+C/V 复制出来的 c2 移动到右侧时，在落地松手 (u=0.86) 前也只携带 c1 的红圆快照，落地停稳后再刷新花朵背景！
                var c1 = StandardGlass(destX, destY, 460, 290, 52, 4.0, 0, -55 + u * 60);
                c1["bezel"] = 28.0; c1["thickness"] = 66.0; c1["dispersion"] = 0.45; c1["spec"] = 1.45;

                double slideT = EaseOutExpo(Clamp01((u - 0.66) / 0.18));
                double x2 = Lerp(destX + 36.0, 1410.0, slideT);
                double y2 = Lerp(destY + 24.0, 610.0, slideT);
                bool c2Refreshed = u >= 0.86;

                if (!c2Refreshed)
                {
                    RenderGlass(sess, c1, dst);
                    // c2 移动期间使用 c1 的冻结快照，底图保持红圆不动！
                    DrawFrozenGlassSnapshotMove(sess, c1, destX, destY, x2, y2, 460, 290, 52,
                        SmoothStep(0.64, 0.70, u), dst);
                }
                else
                {
                    var c2 = StandardGlass(x2, y2, 460, 290, 52, 4.0, 0, -45 + u * 70);
                    c2["bezel"] = 28.0; c2["thickness"] = 66.0; c2["dispersion"] = 0.45; c2["spec"] = 1.45;
                    RenderGlassCards(sess, new List<Dictionary<string, object>> { c1, c2 }, dst);
                }
            }

            if (u >= 0.50 && u < 0.64)
            {
                float loupeSrcX = (float)(x1 + 215), loupeSrcY = (float)(y1 - 95);
                DrawCircularLoupe(dst, loupeSrcX, loupeSrcY, loupeSrcX + 215f, loupeSrcY - 115f, 150f, 2.30f,
                    "松手停稳后 · 已重抓红圆背景刷新");
            }

            using (var g = CreateGraphics(dst))
            {
                string title, sub;
                if (u < 0.42)
                {
                    title = "拖动中：先用当前画面跟手预览";
                    sub = "拖动时不实时重算新背景，保证拖拽跟手流畅；显示的是起点蓝色方块快照";
                }
                else if (u < 0.64)
                {
                    title = "松手停稳 ~0.6s 后：自动重抓新背景";
                    sub = "插件在后台自动重新截取下方红圆背景并回贴高清折射（非拖动中即时重绘）";
                }
                else if (u < 0.86)
                {
                    title = "Ctrl+C / Ctrl+V 复制并拖到右侧新位置";
                    sub = "移动过程中同样先带旧底图快照预览，到位松手后才重截下方新背景";
                }
                else
                {
                    title = "新位置停稳刷新，且选区完整保留";
                    sub = "v5.1 选区修复：重渲染替换图片后，依然完整保留你的原有单选/多选状态";
                }

                DrawTutorialSidePanel(g, "03", title, sub, 110f, 68f, 1180f, 1.0, compact: true);

                if (u >= 0.47 && u <= 0.54)
                {
                    double sp = (u - 0.47) / 0.07;
                    float sx = (float)Lerp(x1 - 230, x1 + 230, sp);
                    using (var pen = new Pen(Color.FromArgb(220, 10, 132, 255), 4f))
                        g.DrawLine(pen, sx, (float)(y1 - 145), sx, (float)(y1 + 145));
                }

                if (u >= 0.41 && u < 0.48)
                    DrawBadgePill(g, "已松手 · 停稳 0.6s 后自动重截背景…", (float)x1, (float)(y1 - 180), Color.FromArgb(230, 130, 20), 1.0);

                if (copied)
                {
                    double slideT = EaseOutExpo(Clamp01((u - 0.66) / 0.18));
                    double x2 = Lerp(destX + 36.0, 1410.0, slideT);
                    double y2 = Lerp(destY + 24.0, 610.0, slideT);

                    if (u >= 0.85 && u <= 0.90)
                    {
                        double sp = (u - 0.85) / 0.05;
                        float sx = (float)Lerp(x2 - 230, x2 + 230, sp);
                        using (var pen = new Pen(Color.FromArgb(220, 10, 132, 255), 4f))
                            g.DrawLine(pen, sx, (float)(y2 - 145), sx, (float)(y2 + 145));
                    }

                    if (u >= 0.88)
                    {
                        float bx = (float)(x2 - 230), by = (float)(y2 - 145);
                        using (var pen = new Pen(Color.FromArgb(220, 10, 132, 255), 3f))
                            g.DrawRectangle(pen, bx, by, 460f, 290f);
                        DrawSelectionHandles(g, bx, by, 460f, 290f);
                        DrawBadgePill(g, "v5.1 · 停稳刷新且选区不丢失", (float)x2, by - 36f, Color.FromArgb(10, 132, 255), SmoothStep(0.88, 0.95, u));
                    }
                    if (u <= 0.80)
                        DrawKeycapPill(g, "Ctrl + C   →   Ctrl + V", LW / 2f, 975f, SmoothStep(0.64, 0.70, u));
                    DrawCursor(g, (float)x2 + 60f, (float)y2 + 50f, u >= 0.66 && u < 0.84, scale: 1.25f);
                }
                else
                {
                    DrawCursor(g, (float)x1 + 60f, (float)y1 + 50f, u >= 0.04 && u < 0.41, scale: 1.25f);
                }
            }
        }

        /* ================================================================
           Chapter 5 (36.5 - 48.0s): ★ v5.1 重磅特写 — 录制动画 + 改窗格时间条缩进联动 + 更新视频
           ================================================================ */
        private static void RenderCh5UpdateVideoMacro(double u, float energy, float punch,
            NativeGlassEngine.Session sess, Bitmap dst)
        {
            if (u >= 0.36 && u < 0.66)
            {
                double su = (u - 0.36) / 0.30;
                double press = (su >= 0.45 && su <= 0.72) ? Math.Sin((su - 0.45) / 0.27 * Math.PI) : 0.0;

                using (var full = new Bitmap(W, H, PixelFormat.Format32bppArgb))
                {
                    using (var g = CreateGraphics(full))
                    {
                        DrawNativePowerPointShell(g, activeBtnIndex: 7, pressAmount: press, slideThumbIndex: 2);
                        DrawNativeSlideCanvas(g, 260f, 262f, 1200f, 740f, showPhoto: false);
                        DrawAnimPane(g, 1488f, 262f, 408f, 740f, orderSwapped: true, cleaned: false, swapProg: 1.0);
                    }
                    double camZ = EaseInOutCubic(Clamp01(su / 0.38));
                    float zoom = (float)Lerp(1.30, 2.35, camZ);
                    float fx = (float)Lerp(1020f, 820f, camZ);
                    float fy = (float)Lerp(240f, 190f, camZ);
                    DrawCameraCrop(full, dst, fx, fy, zoom);
                }

                using (var g = CreateGraphics(dst))
                {
                    double camZ = EaseInOutCubic(Clamp01(su / 0.38));
                    float zoom = (float)Lerp(1.30, 2.35, camZ);
                    float fx = (float)Lerp(1020f, 820f, camZ);
                    float fy = (float)Lerp(240f, 190f, camZ);
                    PointF btnScr = WorldToCamera(RibbonBtnXs[7], RibbonBtnY, fx, fy, zoom);

                    float mx = (float)Lerp(btnScr.X + 220f, btnScr.X, EaseOutCubic(Clamp01(su / 0.42)));
                    float my = (float)Lerp(btnScr.Y + 260f, btnScr.Y, EaseOutCubic(Clamp01(su / 0.42)));
                    if (su >= 0.56)
                    {
                        double rip = Clamp01((su - 0.56) / 0.36);
                        float rr = (float)(22 + rip * 72);
                        using (var pen = new Pen(Color.FromArgb((int)((1.0 - rip) * 230), 0, 120, 212), 4.5f))
                            g.DrawEllipse(pen, btnScr.X - rr, btnScr.Y - rr, rr * 2, rr * 2);
                    }
                    DrawCursor(g, mx, my, press > 0.25, scale: 1.35f);

                    DrawStepCardOverlay(g, "v5.1 新增 · 一键更新视频",
                        "改了动画顺序、增删动画或调了玻璃参数",
                        "直接点「更新视频」自动重渲并清掉旧视频",
                        1310f, 750f, 1.0);
                }
                return;
            }

            bool isAfter = u >= 0.66;
            double swapProg = isAfter ? 1.0 : SmoothStep(0.10, 0.30, u);
            float slideX = 240f, slideY = 230f, slideW = 1160f, slideH = 660f;
            float paneX = 1435f, paneY = 230f, paneW = 420f, paneH = 660f;

            using (var bgBmp = new Bitmap(W, H, PixelFormat.Format32bppArgb))
            {
                using (var g = CreateGraphics(bgBmp))
                {
                    g.Clear(Color.FromArgb(242, 244, 249));
                    DrawNativeSlideCanvas(g, slideX, slideY, slideW, slideH, showPhoto: false);
                    using (var b1 = new SolidBrush(Color.FromArgb(0, 122, 255)))
                        FillRoundedRect(g, b1, slideX + 110f, slideY + 145f, 320f, 370f, 40f);
                    using (var b2 = new SolidBrush(Color.FromArgb(191, 90, 242)))
                        g.FillEllipse(b2, slideX + 440f, slideY + 150f, 330f, 330f);
                    using (var b3 = new SolidBrush(Color.FromArgb(255, 159, 10)))
                        FillRoundedRect(g, b3, slideX + 750f, slideY + 185f, 290f, 290f, 40f);
                }
                sess.SetBackground(NativeGlassEngine.BgraSurface.FromBitmap(bgBmp));
            }

            double k = isAfter ? Clamp01((u - 0.66) / 0.30) : 0.0;
            double p2 = isAfter ? SpringOut(Clamp01(k / 0.40)) : 1.0;
            double p1 = isAfter ? SpringOut(Clamp01((k - 0.25) / 0.40)) : 1.0;
            double p3 = isAfter ? SpringOut(Clamp01((k - 0.50) / 0.40)) : 1.0;

            var c1 = PresetCard("标准玻璃", slideX + 270, slideY + 330 - (1.0 - p1) * 70, 300, 210, 40, 4.0, -55 + u * 80);
            c1["opacity"] = isAfter ? Clamp01(p1 * 1.4) : 0.92;
            var c2 = PresetCard("水晶高透", slideX + 605, slideY + 315, 275 * (0.85 + 0.15 * p2), 275 * (0.85 + 0.15 * p2), 138, 2.0, -40 + u * 120);
            c2["rot"] = isAfter ? (1.0 - p2) * -1.2 : 0.0;
            c2["opacity"] = isAfter ? Clamp01(p2 * 1.4) : 0.92;
            var c3 = PresetCard("烟熏深色", slideX + 895 + (1.0 - p3) * 60, slideY + 330, 270, 120, 60, 2.0, -50 + u * 80);
            c3["opacity"] = isAfter ? Clamp01(p3 * 1.4) : 0.92;

            RenderGlassCards(sess, new List<Dictionary<string, object>> { c1, c2, c3 }, dst);

            using (var g = CreateGraphics(dst))
            {
                if (isAfter && k < 0.22)
                {
                    double sp = k / 0.22;
                    float sx = (float)Lerp(slideX, slideX + slideW, sp);
                    using (var lg = new LinearGradientBrush(new RectangleF(sx - 70f, slideY, 140f, slideH),
                        Color.FromArgb(0, 10, 132, 255), Color.FromArgb(145, 10, 132, 255), 0f))
                        g.FillRectangle(lg, sx - 70f, slideY, 70f, slideH);
                }

                DrawText(g, "01", _ffSemi, 40f, Color.White, slideX + 270f, slideY + 330f, StringAlignment.Center);
                DrawText(g, "02", _ffSemi, 40f, Color.White, slideX + 605f, slideY + 315f, StringAlignment.Center);
                DrawText(g, "03", _ffSemi, 36f, Color.White, slideX + 895f, slideY + 330f, StringAlignment.Center);

                DrawAnimPane(g, paneX, paneY, paneW, paneH, orderSwapped: swapProg > 0.5, cleaned: isAfter, swapProg: swapProg);

                DrawTutorialSidePanel(g, "04",
                    isAfter ? "新顺序多段动画，无缝接棒" : "动画窗格改了顺序？",
                    isAfter ? "v5.1 末尾补足 0.25s 静止缓冲并校准 Z 序：杜绝回卷闪首帧与双层叠影" : "拖动把「水晶圆环 02」调到第 1 位（时间条同步左移），再点「更新视频」",
                    240f, 52f, 1615f, 1.0, compact: true);

                DrawTimelineStrip(g, slideX, 935f, slideW, isAfter ? k : 0.0, isAfter);

                if (!isAfter)
                {
                    float mx = paneX + 190f;
                    float my = (float)Lerp(paneY + 170f, paneY + 104f, swapProg);
                    DrawCursor(g, mx, my, u >= 0.10 && u <= 0.30, scale: 1.25f);
                }
            }
        }

        /* ================================================================
           Chapter 6 (48.0 - 58.0s): ★ v5.1 重磅特写 — 一键「删除视频」还原，拖动同样跟手快照再松手重算
           ================================================================ */
        private static void RenderCh6DeleteRestoreMacro(double u, float energy, float punch,
            NativeGlassEngine.Session sess, Bitmap dst)
        {
            if (u >= 0.34 && u < 0.64)
            {
                double su = (u - 0.34) / 0.30;
                double press = (su >= 0.45 && su <= 0.72) ? Math.Sin((su - 0.45) / 0.27 * Math.PI) : 0.0;

                using (var full = new Bitmap(W, H, PixelFormat.Format32bppArgb))
                {
                    using (var g = CreateGraphics(full))
                    {
                        DrawNativePowerPointShell(g, activeBtnIndex: 9, pressAmount: press, slideThumbIndex: 2);
                        DrawNativeSlideCanvas(g, 285f, 262f, 1580f, 740f, showPhoto: true);
                    }
                    double camZ = EaseInOutCubic(Clamp01(su / 0.38));
                    float zoom = (float)Lerp(1.30, 2.35, camZ);
                    float fx = (float)Lerp(1080f, 940f, camZ);
                    float fy = (float)Lerp(240f, 190f, camZ);
                    DrawCameraCrop(full, dst, fx, fy, zoom);
                }

                using (var g = CreateGraphics(dst))
                {
                    double camZ = EaseInOutCubic(Clamp01(su / 0.38));
                    float zoom = (float)Lerp(1.30, 2.35, camZ);
                    float fx = (float)Lerp(1080f, 940f, camZ);
                    float fy = (float)Lerp(240f, 190f, camZ);
                    PointF btnScr = WorldToCamera(RibbonBtnXs[9], RibbonBtnY, fx, fy, zoom);

                    float mx = (float)Lerp(btnScr.X - 240f, btnScr.X, EaseOutCubic(Clamp01(su / 0.42)));
                    float my = (float)Lerp(btnScr.Y + 250f, btnScr.Y, EaseOutCubic(Clamp01(su / 0.42)));
                    if (su >= 0.56)
                    {
                        double rip = Clamp01((su - 0.56) / 0.36);
                        float rr = (float)(22 + rip * 72);
                        using (var pen = new Pen(Color.FromArgb((int)((1.0 - rip) * 230), 209, 52, 56), 4.5f))
                            g.DrawEllipse(pen, btnScr.X - rr, btnScr.Y - rr, rr * 2, rr * 2);
                    }
                    DrawCursor(g, mx, my, press > 0.25, scale: 1.35f);

                    DrawStepCardOverlay(g, "v5.1 新增 · 一键删除视频",
                        "想在录完动画后重新挪动玻璃位置？",
                        "点「删除视频」即可删掉全部产物并恢复原玻璃",
                        1310f, 750f, 1.0);
                }
                return;
            }

            bool restored = u >= 0.64;
            double ru = restored ? Clamp01((u - 0.64) / 0.36) : 0.0;
            double move = restored ? EaseInOutCubic(Clamp01((ru - 0.24) / 0.52)) : 0.0;
            double origCx = 960.0, origCy = 560.0;
            double cx = origCx + move * 260.0, cy = origCy - move * 35.0;
            bool dragSettled = !restored || ru < 0.24 || ru >= 0.84;

            using (var bgBmp = new Bitmap(W, H, PixelFormat.Format32bppArgb))
            {
                using (var g = CreateGraphics(bgBmp))
                {
                    if (_photoBg != null) g.DrawImage(_photoBg, 0f, 0f, LW, LH);
                    using (var br = new SolidBrush(Color.FromArgb(42, 8, 12, 22)))
                        g.FillRectangle(br, 0f, 0f, LW, LH);
                }
                sess.SetBackground(NativeGlassEngine.BgraSurface.FromBitmap(bgBmp));
            }

            if (dragSettled)
            {
                var card = StandardGlass(cx, cy, 780, 360, 56, 4.0, 0, -55 + u * 80);
                card["bezel"] = 26.0; card["thickness"] = 60.0; card["spec"] = 1.45;
                RenderGlass(sess, card, dst);
            }
            else
            {
                // 拖动期间只移动起点快照，松手后才重算新位置折射！
                var origCard = StandardGlass(origCx, origCy, 780, 360, 56, 4.0, 0, -55);
                origCard["bezel"] = 26.0; origCard["thickness"] = 60.0; origCard["spec"] = 1.45;
                CopyPixelsToBitmap(sess.Bg.Pixels, dst);
                DrawFrozenGlassSnapshotMove(sess, origCard, origCx, origCy, cx, cy, 780, 360, 56, 1.0, dst);
            }

            using (var g = CreateGraphics(dst))
            {
                if (!restored)
                {
                    float vx = (float)(cx - 410f), vy = (float)(cy - 200f);
                    using (var pen = new Pen(Color.FromArgb(230, 255, 69, 58), 3.5f) { DashStyle = DashStyle.Dash })
                        DrawRoundedRectPath(g, pen, vx, vy, 820f, 400f, 26f);
                    DrawBadgePill(g, "已录制 MP4 视频占位（动画播放用）", (float)cx, vy - 32f, Color.FromArgb(215, 58, 55), 1.0);
                    DrawText(g, "Liquid Glass", _ffSemi, 74f, Color.White, (float)cx, (float)cy, StringAlignment.Center);
                    DrawTutorialSidePanel(g, "05", "录完视频想重新排版？",
                        "录制后原玻璃会自动隐藏并用视频占位；只需点一下「删除视频」即可无损恢复",
                        120f, 68f, 1680f, 1.0, compact: true);
                }
                else
                {
                    float rx = (float)(cx - 390f), ry = (float)(cy - 180f);
                    using (var pen = new Pen(Color.FromArgb(230, 48, 209, 88), 3f))
                        g.DrawRectangle(pen, rx, ry, 780f, 360f);
                    DrawSelectionHandles(g, rx, ry, 780f, 360f);
                    string badgeTxt = ru >= 0.84 ? "✓ 原玻璃已恢复 · 松手自动刷新折射" : "✓ 原玻璃已无损恢复 · 自由拖动中（松手再重算）";
                    DrawBadgePill(g, badgeTxt, (float)cx, ry - 36f, Color.FromArgb(30, 165, 80), SmoothStep(0.0, 0.25, ru));
                    DrawText(g, "Liquid Glass", _ffSemi, 74f, Color.White, (float)cx, (float)cy, StringAlignment.Center);
                    DrawTutorialSidePanel(g, "05", "删掉视频，原玻璃立刻归位",
                        "拖动新位置后松手自动刷新背景，调整满意再点「录制动画」即可",
                        120f, 68f, 1680f, 1.0, compact: true);
                    DrawCursor(g, (float)cx + 120f, (float)cy + 60f, ru >= 0.24 && ru <= 0.78, scale: 1.3f);
                }
            }
        }

        /* ================================================================
           Chapter 7 (58.0 - 69.5s): 教学 04 — 双页胶片平滑切换 Morph & 跨机分享
           ================================================================ */
        private static void RenderCh7FilmstripMorphAndShare(double u, float energy, float punch,
            NativeGlassEngine.Session sess, Bitmap dst)
        {
            if (u < 0.62)
            {
                double mu = u / 0.62;
                double p = EaseAppleMorph(Clamp01((mu - 0.14) / 0.72));

                using (var bgBmp = new Bitmap(W, H, PixelFormat.Format32bppArgb))
                {
                    using (var g = CreateGraphics(bgBmp))
                    {
                        g.Clear(Color.FromArgb(14, 16, 24));
                        DrawGlowBlob(g, LW * 0.25f, LH * 0.55f, 700, Color.FromArgb(95, 10, 132, 255));
                        DrawGlowBlob(g, LW * 0.78f, LH * 0.50f, 700, Color.FromArgb(95, 191, 90, 242));

                        float p1x = 120f, p1y = 260f, pw = 790f, ph = 520f;
                        float p2x = 1010f, p2y = 260f;
                        using (var br1 = new LinearGradientBrush(new RectangleF(p1x, p1y, pw, ph),
                            Color.FromArgb(14, 104, 245), Color.FromArgb(56, 195, 255), 35f))
                        using (var path1 = CreateRoundedPath(p1x, p1y, pw, ph, 24f))
                            g.FillPath(br1, path1);

                        using (var path2 = CreateRoundedPath(p2x, p2y, pw, ph, 24f))
                        {
                            g.SetClip(path2);
                            if (_photoBg != null) g.DrawImage(_photoBg, p2x, p2y, pw, ph);
                            g.ResetClip();
                        }

                        using (var pen = new Pen(Color.FromArgb(90, 255, 255, 255), 2f))
                        {
                            DrawRoundedRectPath(g, pen, p1x, p1y, pw, ph, 24f);
                            DrawRoundedRectPath(g, pen, p2x, p2y, pw, ph, 24f);
                        }
                        DrawText(g, "PAGE 01", _ffSemi, 24f, Color.FromArgb(190, 255, 255, 255), p1x + 70f, p1y + 38f, StringAlignment.Near);
                        DrawText(g, "PAGE 02", _ffSemi, 24f, Color.FromArgb(220, 255, 255, 255), p2x + 70f, p2y + 38f, StringAlignment.Near);

                        DrawText(g, "→", _ffSemi, 54f, Color.FromArgb(200, 255, 255, 255), LW / 2f, 520f, StringAlignment.Center);
                    }
                    sess.SetBackground(NativeGlassEngine.BgraSurface.FromBitmap(bgBmp));
                }

                double gx = Lerp(515.0, 1405.0, p);
                double gy = 520.0;
                double gw = Lerp(280.0, 480.0, p);
                double gh = Lerp(280.0, 240.0, p);
                double gr = Lerp(140.0, 56.0, p);
                double gCorner = Lerp(2.0, 4.0, p);

                var morph = StandardGlass(gx, gy, gw, gh, gr, gCorner, 0, -60 + mu * 130);
                morph["bezel"] = 26.0; morph["thickness"] = 60.0; morph["dispersion"] = 0.34; morph["spec"] = 1.50;
                RenderGlass(sess, morph, dst);

                using (var g = CreateGraphics(dst))
                {
                    DrawTutorialSidePanel(g, "06", "跨页「平滑」切换，告别双层重影",
                        "给下一页设好 PowerPoint「平滑 / 推进」后点「页面切换」→ 自动配对两页玻璃并逐帧变形合成",
                        120f, 52f, 1680f, 1.0, compact: true);
                    DrawBadgePill(g, "支持本页开场 & 自动过渡页 · 删掉产物即自动还原原切换", LW / 2f, 920f, Color.FromArgb(10, 132, 255), 1.0);
                }
                return;
            }

            double su = (u - 0.62) / 0.38;
            double drag = EaseAppleMorph(Clamp01((su - 0.08) / 0.56));
            bool landed = su >= 0.64;
            double pop = landed ? SpringOut(Clamp01((su - 0.64) / 0.30)) : 0.0;

            float dScreenX = 240f, dScreenY = 270f, dScreenW = 620f, dScreenH = 390f;
            float lScreenX = 1090f, lScreenY = 335f, lScreenW = 590f, lScreenH = 370f;

            using (var bgBmp = new Bitmap(W, H, PixelFormat.Format32bppArgb))
            {
                using (var g = CreateGraphics(bgBmp))
                {
                    using (var lg = new LinearGradientBrush(new RectangleF(0, 0, LW, LH), Color.FromArgb(247, 248, 252), Color.FromArgb(236, 239, 246), 35f))
                        g.FillRectangle(lg, 0f, 0f, LW, LH);
                    DrawDesktopMonitor(g, dScreenX, dScreenY, dScreenW, dScreenH, _photoBg);
                    DrawText(g, "我的电脑 · 已装插件", _ffMed, 30f, Color.FromArgb(88, 92, 100), dScreenX + dScreenW * 0.5f, 835f, StringAlignment.Center);
                    DrawLaptopDevice(g, lScreenX, lScreenY, lScreenW, lScreenH, _photoBg);
                    DrawText(g, "他人电脑 / WPS / Mac · 无需插件", _ffMed, 30f, Color.FromArgb(88, 92, 100), lScreenX + lScreenW * 0.5f, 835f, StringAlignment.Center);
                }
                sess.SetBackground(NativeGlassEngine.BgraSurface.FromBitmap(bgBmp));
            }

            var dCards = new List<Dictionary<string, object>>();
            dCards.Add(StandardGlass(dScreenX + dScreenW * 0.5, dScreenY + dScreenH * 0.5, 340, 190, 36, 4.0, 0, -55));
            if (landed)
            {
                var rCard = StandardGlass(lScreenX + lScreenW * 0.5, lScreenY + lScreenH * 0.5, 340 * pop, 190 * pop, 36 * pop, 4.0, 0, -55 + su * 60);
                rCard["opacity"] = Clamp01(pop * 1.4);
                dCards.Add(rCard);
            }
            RenderGlassCards(sess, dCards, dst);

            using (var g = CreateGraphics(dst))
            {
                DrawText(g, "保存为 .pptx，发给谁都能直接放。", _ffSemi, 68f, Color.FromArgb(29, 29, 31), LW / 2f, 130f, StringAlignment.Center);
                if (!landed)
                {
                    float fx = (float)Lerp(dScreenX + dScreenW * 0.5f, lScreenX + lScreenW * 0.5f, drag);
                    float fy = (float)Lerp(dScreenY + dScreenH * 0.5f, lScreenY + lScreenH * 0.5f, drag) - (float)(Math.Sin(drag * Math.PI) * 70f);
                    DrawPptxFileChip(g, fx, fy);
                    DrawCursor(g, fx + 26f, fy + 22f, su > 0.08 && su < 0.64, scale: 1.25f);
                }
                else
                {
                    DrawCursor(g, lScreenX + lScreenW * 0.5f + 26f, lScreenY + lScreenH * 0.5f + 22f, false, scale: 1.25f);
                }
            }
        }

        /* ================================================================
           Chapter 8 (69.5 - 84.0s): ★ v5.1 双版本对比 + 3步安装图解 + Finale
           ================================================================ */
        private static void RenderCh8EditionsInstallFinale(double u, float energy, float punch,
            NativeGlassEngine.Session sess, NativeGlassEngine.BgraSurface bg, Bitmap dst)
        {
            sess.SetBackground(bg);

            if (u < 0.60)
            {
                double eu = u / 0.60;
                double pL = SpringOut(Clamp01(eu / 0.35));
                double pR = SpringOut(Clamp01((eu - 0.10) / 0.35));

                var cL = StandardGlass(565, 455, 670 * (0.92 + 0.08 * pL), 360 * (0.92 + 0.08 * pL), 48, 4.0, 0, -55 + eu * 80);
                cL["tint"] = 0.14; cL["tintColor"] = new double[] { 0.35, 0.65, 1.0 }; cL["opacity"] = Clamp01(pL * 1.4);
                var cR = PresetCard("水晶高透", 1355, 455, 670 * (0.92 + 0.08 * pR), 360 * (0.92 + 0.08 * pR), 48, 4.0, -35 + eu * 80);
                cR["tint"] = 0.14; cR["tintColor"] = new double[] { 0.35, 0.88, 0.60 }; cR["opacity"] = Clamp01(pR * 1.4);

                RenderGlassCards(sess, new List<Dictionary<string, object>> { cL, cR }, dst);

                using (var g = CreateGraphics(dst))
                {
                    DrawText(g, "v5.1 双版本发行，三步即用。", _ffSemi, 68f, Color.FromArgb(29, 29, 31), LW / 2f, 125f, StringAlignment.Center);

                    if (pL > 0.2)
                    {
                        DrawBadgePill(g, "完整版 · 252.5 KB", 565f, 330f, Color.FromArgb(10, 132, 255), pL);
                        DrawText(g, "LiquidGlassv5.1.zip", _ffSemi, 42f, Color.FromArgb(24, 28, 36), 565f, 415f, StringAlignment.Center);
                        DrawText(g, "静态玻璃 + 动画录制 + 更新/删除视频", _ffMed, 25f, Color.FromArgb(52, 58, 70), 565f, 480f, StringAlignment.Center);
                        DrawText(g, "含跨页「平滑」页面切换引擎", _ffReg, 23f, Color.FromArgb(75, 82, 96), 565f, 526f, StringAlignment.Center);
                    }
                    if (pR > 0.2)
                    {
                        DrawBadgePill(g, "纯静态精简版 · 149.2 KB", 1355f, 330f, Color.FromArgb(35, 165, 85), pR);
                        DrawText(g, "LiquidGlassStaticv5.1.zip", _ffSemi, 42f, Color.FromArgb(24, 28, 36), 1355f, 415f, StringAlignment.Center);
                        DrawText(g, "零录制与视频编码模块 · 体积减半", _ffMed, 25f, Color.FromArgb(52, 58, 70), 1355f, 480f, StringAlignment.Center);
                        DrawText(g, "专注极致轻快的静态液态玻璃排版", _ffReg, 23f, Color.FromArgb(75, 82, 96), 1355f, 526f, StringAlignment.Center);
                    }

                    double stA = SmoothStep(0.18, 0.42, eu);
                    DrawInstallStepsStrip(g, 795f, stA);
                }
                return;
            }

            double fu = (u - 0.60) / 0.40;
            double enter = EaseOutExpo(Clamp01(fu / 0.40));
            double scale = 0.90 + 0.10 * enter;
            var hero = StandardGlass(LW / 2.0, LH / 2.0 - 20.0, 920 * scale, 350 * scale, 72 * scale, 4.0, 0, -75 + fu * 120);
            hero["bezel"] = 28.0; hero["thickness"] = 60.0; hero["dispersion"] = 0.28; hero["spec"] = 1.45 + energy * 0.25;
            hero["tint"] = 0.06; hero["opacity"] = SmoothStep(0.0, 0.16, fu);

            RenderGlass(sess, hero, dst);

            using (var g = CreateGraphics(dst))
            {
                double ta = SmoothStep(0.08, 0.35, fu);
                double sa = SmoothStep(0.22, 0.50, fu);
                DrawText(g, "Liquid Glass", _ffSemi, 102f, Color.FromArgb((int)(ta * 245), 29, 29, 31), LW / 2f, LH / 2f - 54f, StringAlignment.Center);
                DrawText(g, "v5.1  ·  for PowerPoint", _ffMed, 34f, Color.FromArgb((int)(sa * 205), 68, 72, 82), LW / 2f, LH / 2f + 46f, StringAlignment.Center);
                DrawText(g, "现已开源，欢迎下载体验  ·  github.com/crispyDanJuan/Liquid-Glass", _ffMed, 28f,
                    Color.FromArgb((int)(sa * 185), 88, 92, 104), LW / 2f, LH / 2f + 238f, StringAlignment.Center);
            }
        }

        /* ================================================================
           原生 4K 玻璃渲染缩放器 & 冻结快照拖动辅助
           ================================================================ */
        private static Dictionary<string, object> To4KCard(Dictionary<string, object> logicalCard)
        {
            var c = new Dictionary<string, object>(logicalCard);
            string[] scaleKeys = { "x", "y", "w", "h", "r", "bezel", "thickness", "glowWidth", "shadowY", "blur" };
            foreach (string k in scaleKeys)
            {
                if (c.ContainsKey(k))
                    c[k] = Convert.ToDouble(c[k], CultureInfo.InvariantCulture) * S;
            }
            return c;
        }

        private static void RenderGlass(NativeGlassEngine.Session sess, Dictionary<string, object> logicalCard, Bitmap dst)
        {
            CopyPixelsToBitmap(sess.RenderOpaqueFrame(To4KCard(logicalCard)), dst);
        }

        private static void RenderGlassCards(NativeGlassEngine.Session sess, List<Dictionary<string, object>> logicalCards, Bitmap dst)
        {
            var scaled = new List<Dictionary<string, object>>(logicalCards.Count);
            foreach (var lc in logicalCards) scaled.Add(To4KCard(lc));
            CopyPixelsToBitmap(sess.RenderCardsOpaqueFrame(scaled), dst);
        }

        private static void DrawFrozenGlassSnapshotMove(NativeGlassEngine.Session sess,
            Dictionary<string, object> frozenCard,
            double origX, double origY, double curX, double curY,
            double w, double h, double r, double opacity, Bitmap dst)
        {
            using (var origBmp = new Bitmap(W, H, PixelFormat.Format32bppArgb))
            {
                RenderGlass(sess, frozenCard, origBmp);
                using (var g = CreateGraphics(dst))
                using (var path = CreateRoundedPath((float)(curX - w * 0.5), (float)(curY - h * 0.5), (float)w, (float)h, (float)r))
                {
                    g.SetClip(path);
                    g.DrawImage(origBmp,
                        new RectangleF((float)(curX - w * 0.5), (float)(curY - h * 0.5), (float)w, (float)h),
                        new RectangleF((float)(origX - w * 0.5) * S, (float)(origY - h * 0.5) * S, (float)w * S, (float)h * S),
                        GraphicsUnit.Pixel);
                    g.ResetClip();
                    using (var p = new Pen(Color.FromArgb((int)(Clamp01(opacity) * 200), 255, 255, 255), 2f))
                        g.DrawPath(p, path);
                }
            }
        }

        /* ================================================================
           宏距摄影机 / 圆形放大镜 / 特写教学 UI 组件（原生 4K 坐标映射）
           ================================================================ */
        private static void DrawCameraCrop(Bitmap src, Bitmap dst, float focusWorldX, float focusWorldY, float zoom)
        {
            float cw = W / zoom;
            float ch = H / zoom;
            float x0 = Math.Max(0f, Math.Min(W - cw, focusWorldX * S - cw * 0.5f));
            float y0 = Math.Max(0f, Math.Min(H - ch, focusWorldY * S - ch * 0.5f));
            using (var g = CreateRawGraphics(dst))
                g.DrawImage(src, new RectangleF(0, 0, W, H), new RectangleF(x0, y0, cw, ch), GraphicsUnit.Pixel);
        }

        private static PointF WorldToCamera(float wx, float wy, float focusWorldX, float focusWorldY, float zoom)
        {
            float cw = LW / zoom;
            float ch = LH / zoom;
            float x0 = Math.Max(0f, Math.Min(LW - cw, focusWorldX - cw * 0.5f));
            float y0 = Math.Max(0f, Math.Min(LH - ch, focusWorldY - ch * 0.5f));
            return new PointF((wx - x0) * zoom, (wy - y0) * zoom);
        }

        private static void DrawCircularLoupe(Bitmap canvas, float srcX, float srcY, float cx, float cy, float r, float zoom, string label)
        {
            float pxSrcX = srcX * S, pxSrcY = srcY * S;
            float pxCx = cx * S, pxCy = cy * S, pxR = r * S;
            float pxSw = (pxR * 2f) / zoom;

            using (var snap = (Bitmap)canvas.Clone())
            using (var rg = CreateRawGraphics(canvas))
            {
                using (var sh = new SolidBrush(Color.FromArgb(75, 0, 0, 0)))
                    rg.FillEllipse(sh, pxCx - pxR + 6f * S, pxCy - pxR + 10f * S, pxR * 2f, pxR * 2f);

                using (var path = new GraphicsPath())
                {
                    path.AddEllipse(pxCx - pxR, pxCy - pxR, pxR * 2f, pxR * 2f);
                    rg.SetClip(path);
                    rg.DrawImage(snap, new RectangleF(pxCx - pxR, pxCy - pxR, pxR * 2f, pxR * 2f),
                        new RectangleF(pxSrcX - pxSw * 0.5f, pxSrcY - pxSw * 0.5f, pxSw, pxSw), GraphicsUnit.Pixel);
                    rg.ResetClip();
                }

                using (var pen = new Pen(Color.White, 5f * S))
                    rg.DrawEllipse(pen, pxCx - pxR, pxCy - pxR, pxR * 2f, pxR * 2f);
                using (var pen2 = new Pen(Color.FromArgb(160, 10, 132, 255), 2f * S))
                    rg.DrawEllipse(pen2, pxCx - pxR - 3f * S, pxCy - pxR - 3f * S, pxR * 2f + 6f * S, pxR * 2f + 6f * S);

                using (var lpen = new Pen(Color.FromArgb(200, 10, 132, 255), 2.5f * S) { DashStyle = DashStyle.Dot })
                    rg.DrawLine(lpen, pxSrcX, pxSrcY, pxCx - pxR * 0.65f, pxCy + pxR * 0.65f);
            }

            using (var g = CreateGraphics(canvas))
                DrawBadgePill(g, label, cx, cy + r + 32f, Color.FromArgb(18, 22, 32), 1.0);
        }

        private static void DrawStepCardOverlay(Graphics g, string stepTitle, string line1, string line2, float cx, float cy, double alpha)
        {
            alpha = Clamp01(alpha);
            float w = 680f, h = 185f;
            float x0 = cx - w * 0.5f, y0 = cy - h * 0.5f;
            using (var sh = new SolidBrush(Color.FromArgb((int)(alpha * 65), 0, 0, 0)))
                FillRoundedRect(g, sh, x0 + 4f, y0 + 8f, w, h, 24f);
            using (var br = new SolidBrush(Color.FromArgb((int)(alpha * 235), 18, 22, 32)))
                FillRoundedRect(g, br, x0, y0, w, h, 24f);
            using (var pen = new Pen(Color.FromArgb((int)(alpha * 110), 255, 255, 255), 1.8f))
                DrawRoundedRectPath(g, pen, x0, y0, w, h, 24f);

            DrawText(g, stepTitle, _ffSemi, 28f, Color.FromArgb(95, 180, 255), x0 + 36f, y0 + 44f, StringAlignment.Near);
            DrawText(g, line1, _ffSemi, 27f, Color.White, x0 + 36f, y0 + 96f, StringAlignment.Near);
            DrawText(g, line2, _ffMed, 24f, Color.FromArgb(215, 225, 240), x0 + 36f, y0 + 140f, StringAlignment.Near);
        }

        private static void DrawTutorialSidePanel(Graphics g, string num, string title, string body,
            float x, float y, float w, double alpha, bool compact = false)
        {
            alpha = Clamp01(alpha);
            float h = compact ? 132f : 430f;
            using (var sh = new SolidBrush(Color.FromArgb((int)(alpha * 50), 0, 0, 0)))
                FillRoundedRect(g, sh, x + 4f, y + 6f, w, h, 22f);
            using (var br = new SolidBrush(Color.FromArgb((int)(alpha * 228), 16, 20, 30)))
                FillRoundedRect(g, br, x, y, w, h, 22f);
            using (var pen = new Pen(Color.FromArgb((int)(alpha * 85), 255, 255, 255), 1.5f))
                DrawRoundedRectPath(g, pen, x, y, w, h, 22f);

            using (var nbg = new SolidBrush(Color.FromArgb(10, 132, 255)))
                FillRoundedRect(g, nbg, x + 28f, y + 26f, 54f, 40f, 12f);
            DrawText(g, num, _ffSemi, 22f, Color.White, x + 55f, y + 46f, StringAlignment.Center);

            if (compact)
            {
                DrawText(g, title, _ffSemi, 34f, Color.White, x + 100f, y + 46f, StringAlignment.Near);
                DrawText(g, body, _ffReg, 22f, Color.FromArgb(218, 228, 244), x + 28f, y + 96f, StringAlignment.Near);
            }
            else
            {
                using (var f = new Font(_ffSemi, 42f, FontStyle.Regular, GraphicsUnit.Pixel))
                using (var b = new SolidBrush(Color.White))
                    g.DrawString(title, f, b, new RectangleF(x + 28f, y + 88f, w - 56f, 135f));

                using (var f2 = new Font(_ffReg, 23f, FontStyle.Regular, GraphicsUnit.Pixel))
                using (var b2 = new SolidBrush(Color.FromArgb(215, 225, 240)))
                    g.DrawString(body, f2, b2, new RectangleF(x + 28f, y + 225f, w - 56f, 190f));
            }
        }

        private static void DrawMacroParamPane(Graphics g, float x, float y, float w, float h,
            float sx, float sw, float ty1, float ty2, float ty3, float swatchY,
            double v1, double v2, double v3, bool typingBox, bool resetFlash)
        {
            using (var sh = new SolidBrush(Color.FromArgb(55, 0, 0, 0)))
                FillRoundedRect(g, sh, x + 5, y + 8, w, h, 18);
            using (var br = new SolidBrush(Color.FromArgb(250, 248, 249, 251)))
                FillRoundedRect(g, br, x, y, w, h, 18);
            using (var pen = new Pen(Color.FromArgb(215, 218, 224), 1.5f))
                DrawRoundedRectPath(g, pen, x, y, w, h, 18);

            DrawText(g, "设置液态玻璃", _ffSemi, 30f, Color.FromArgb(28, 30, 36), sx, y + 48f, StringAlignment.Near);
            using (var box = new SolidBrush(Color.White))
                FillRoundedRect(g, box, sx, y + 96f, sw, 48f, 8f);
            using (var bpen = new Pen(Color.FromArgb(210, 214, 220), 1.4f))
                DrawRoundedRectPath(g, bpen, sx, y + 96f, sw, 48f, 8f);
            DrawText(g, "标准玻璃", _ffReg, 20f, Color.FromArgb(45, 48, 54), sx + 18f, y + 120f, StringAlignment.Near);
            DrawText(g, "▾", _ffReg, 20f, Color.FromArgb(110, 114, 122), sx + sw - 22f, y + 120f, StringAlignment.Center);

            DrawMacroSlider(g, sx, ty1, sw, "背景模糊", string.Format("{0:0} px", v1 * 32), v1, typingBox, resetFlash);
            DrawMacroSlider(g, sx, ty2, sw, "彩虹色边", string.Format("{0:0}%", v2 * 100), v2, false, false);
            DrawMacroSlider(g, sx, ty3, sw, "着色浓度", string.Format("{0:0}%", 4 + v3 * 22), v3 * 0.72, false, false);

            DrawText(g, "玻璃颜色", _ffMed, 22f, Color.FromArgb(54, 58, 66), sx, swatchY - 40f, StringAlignment.Near);
            Color[] swatches = {
                Color.White, Color.FromArgb(10,132,255), Color.FromArgb(115,208,255),
                Color.FromArgb(191,90,242), Color.FromArgb(255,55,95), Color.FromArgb(48,209,88)
            };
            for (int i = 0; i < swatches.Length; i++)
            {
                float cx = sx + i * 76f;
                using (var sb = new SolidBrush(swatches[i]))
                    FillRoundedRect(g, sb, cx, swatchY, 56f, 56f, 10f);
                if (i == 2 && v3 > 0.15)
                {
                    using (var sp = new Pen(Color.FromArgb(196, 62, 28), 3.5f))
                        DrawRoundedRectPath(g, sp, cx - 4f, swatchY - 4f, 64f, 64f, 12f);
                }
            }
        }

        private static void DrawMacroSlider(Graphics g, float sx, float ty, float sw, string label, string valTxt,
            double val, bool typingHighlight, bool resetHighlight)
        {
            val = Clamp01(val);
            if (resetHighlight)
            {
                using (var rbr = new SolidBrush(Color.FromArgb(35, 10, 132, 255)))
                    FillRoundedRect(g, rbr, sx - 6f, ty - 56f, 130f, 34f, 8f);
            }
            DrawText(g, label, resetHighlight ? _ffSemi : _ffReg, 22f,
                resetHighlight ? Color.FromArgb(10, 132, 255) : Color.FromArgb(46, 50, 58),
                sx, ty - 39f, StringAlignment.Near);

            using (var vbg = new SolidBrush(typingHighlight ? Color.FromArgb(236, 244, 255) : Color.White))
                FillRoundedRect(g, vbg, sx + sw - 96f, ty - 56f, 96f, 34f, 6f);
            using (var vpen = new Pen(typingHighlight ? Color.FromArgb(10, 132, 255) : Color.FromArgb(215, 218, 224), 1.4f))
                DrawRoundedRectPath(g, vpen, sx + sw - 96f, ty - 56f, 96f, 34f, 6f);
            if (typingHighlight)
            {
                using (var apen = new Pen(Color.FromArgb(10, 132, 255), 3f))
                    g.DrawLine(apen, sx + sw - 92f, ty - 23f, sx + sw - 4f, ty - 23f);
            }
            DrawText(g, valTxt, _ffMed, 17f, Color.FromArgb(38, 42, 48), sx + sw - 48f, ty - 39f, StringAlignment.Center);

            using (var tr = new SolidBrush(Color.FromArgb(224, 226, 232)))
                FillRoundedRect(g, tr, sx, ty - 4f, sw, 8f, 4f);
            float fw = (float)(sw * val);
            if (fw > 4f)
            {
                using (var fb = new SolidBrush(Color.FromArgb(196, 62, 28)))
                    FillRoundedRect(g, fb, sx, ty - 4f, fw, 8f, 4f);
            }
            float kx = sx + fw;
            using (var sh = new SolidBrush(Color.FromArgb(30, 0, 0, 0)))
                g.FillEllipse(sh, kx - 14f, ty - 12f, 28f, 28f);
            using (var kb = new SolidBrush(Color.White))
                g.FillEllipse(kb, kx - 13f, ty - 13f, 26f, 26f);
            using (var kp = new Pen(Color.FromArgb(190, 195, 205), 1.6f))
                g.DrawEllipse(kp, kx - 13f, ty - 13f, 26f, 26f);
            using (var kin = new SolidBrush(Color.FromArgb(196, 62, 28)))
                g.FillEllipse(kin, kx - 6.5f, ty - 6.5f, 13f, 13f);
        }

        private static void DrawSelectionHandles(Graphics g, float x, float y, float w, float h)
        {
            float[] hx = { x, x + w * 0.5f, x + w };
            float[] hy = { y, y + h * 0.5f, y + h };
            for (int xi = 0; xi < 3; xi++)
                for (int yi = 0; yi < 3; yi++)
                {
                    if (xi == 1 && yi == 1) continue;
                    using (var hb = new SolidBrush(Color.White))
                        g.FillEllipse(hb, hx[xi] - 7f, hy[yi] - 7f, 14f, 14f);
                    using (var hp = new Pen(Color.FromArgb(10, 132, 255), 2.5f))
                        g.DrawEllipse(hp, hx[xi] - 7f, hy[yi] - 7f, 14f, 14f);
                }
        }

        private static void DrawTimelineStrip(Graphics g, float x, float y, float w, double prog, bool active)
        {
            using (var bg = new SolidBrush(Color.FromArgb(230, 18, 22, 32)))
                FillRoundedRect(g, bg, x, y, w, 72f, 16f);
            string[] segs = { "02 水晶圆环（接棒中）", "01 蓝色方卡（0.25s 尾帧缓冲）", "03 烟熏胶囊（Z 序已校准）" };
            float segW = (w - 40f) / 3f;
            for (int i = 0; i < 3; i++)
            {
                float sx = x + 16f + i * (segW + 4f);
                bool lit = active && prog >= i * 0.25;
                using (var sb = new SolidBrush(lit ? Color.FromArgb(10, 132, 255) : Color.FromArgb(52, 58, 72)))
                    FillRoundedRect(g, sb, sx, y + 14f, segW, 44f, 10f);
                DrawText(g, segs[i], _ffMed, 19f, Color.White, sx + segW * 0.5f, y + 36f, StringAlignment.Center);
            }
        }

        private static void DrawInstallStepsStrip(Graphics g, float cy, double alpha)
        {
            alpha = Clamp01(alpha);
            if (alpha <= 0.02) return;
            string[] nums = { "1", "2", "3" };
            string[] titles = { "关闭 PowerPoint", "解压双击「安装.bat」", "重开见「液态玻璃」" };
            string[] subs = { "避免文件被占用", "仅写入当前用户，无需管理员", "功能区最右侧出现专属选项卡" };
            float cardW = 460f, gap = 40f;
            float totalW = cardW * 3f + gap * 2f;
            float x0 = LW * 0.5f - totalW * 0.5f;

            for (int i = 0; i < 3; i++)
            {
                float cx = x0 + i * (cardW + gap);
                using (var br = new SolidBrush(Color.FromArgb((int)(alpha * 225), 255, 255, 255)))
                    FillRoundedRect(g, br, cx, cy - 64f, cardW, 128f, 20f);
                using (var pen = new Pen(Color.FromArgb((int)(alpha * 180), 210, 218, 230), 1.5f))
                    DrawRoundedRectPath(g, pen, cx, cy - 64f, cardW, 128f, 20f);
                using (var nb = new SolidBrush(Color.FromArgb((int)(alpha * 245), 10, 132, 255)))
                    g.FillEllipse(nb, cx + 24f, cy - 22f, 44f, 44f);
                DrawText(g, nums[i], _ffSemi, 22f, Color.FromArgb((int)(alpha * 255), 255, 255, 255), cx + 46f, cy, StringAlignment.Center);
                DrawText(g, titles[i], _ffSemi, 25f, Color.FromArgb((int)(alpha * 255), 28, 32, 40), cx + 86f, cy - 14f, StringAlignment.Near);
                DrawText(g, subs[i], _ffReg, 18f, Color.FromArgb((int)(alpha * 220), 92, 98, 110), cx + 86f, cy + 18f, StringAlignment.Near);
            }
        }

        private static void DrawNativePowerPointShell(Graphics g, int activeBtnIndex, double pressAmount, int slideThumbIndex)
        {
            g.Clear(Color.FromArgb(243, 243, 243));

            using (var pIcon = new SolidBrush(Color.FromArgb(196, 62, 28)))
                FillRoundedRect(g, pIcon, 24f, 11f, 26f, 26f, 5f);
            DrawText(g, "P", _ffSemi, 16f, Color.White, 37f, 24f, StringAlignment.Center);
            DrawText(g, "演示文稿1  -  PowerPoint", _ffReg, 16f, Color.FromArgb(50, 50, 54), LW / 2f, 24f, StringAlignment.Center);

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

            using (var rsh = new SolidBrush(Color.FromArgb(14, 0, 0, 0)))
                FillRoundedRect(g, rsh, 18f, 96f, LW - 36f, 134f, 12f);
            using (var rbg = new SolidBrush(Color.White))
                FillRoundedRect(g, rbg, 16f, 94f, LW - 36f, 132f, 12f);
            using (var rpen = new Pen(Color.FromArgb(224, 224, 228), 1.5f))
                DrawRoundedRectPath(g, rpen, 16f, 94f, LW - 36f, 132f, 12f);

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

            using (var sdiv = new Pen(Color.FromArgb(222, 224, 228), 1.5f))
                g.DrawLine(sdiv, 220f, 236f, 220f, LH - 34f);

            for (int t = 1; t <= 4; t++)
            {
                float ty = 264f + (t - 1) * 126f;
                DrawText(g, t.ToString(), _ffReg, 14f, Color.FromArgb(100, 102, 108), 22f, ty + 48f, StringAlignment.Center);
                using (var tb = new SolidBrush(Color.White))
                    FillRoundedRect(g, tb, 40f, ty, 156f, 92f, 4f);
                using (var tpen = new Pen(t == slideThumbIndex ? Color.FromArgb(196, 62, 28) : Color.FromArgb(210, 212, 218), t == slideThumbIndex ? 3f : 1.2f))
                    DrawRoundedRectPath(g, tpen, 40f, ty, 156f, 92f, 4f);
            }

            using (var ws = new SolidBrush(Color.FromArgb(232, 232, 235)))
                g.FillRectangle(ws, 221f, 236f, LW - 221f, LH - 270f);
            using (var sb = new SolidBrush(Color.FromArgb(243, 243, 243)))
                g.FillRectangle(sb, 0f, LH - 34f, LW, 34f);
            DrawText(g, "幻灯片 第 " + slideThumbIndex + " 页，共 4 页", _ffReg, 14f, Color.FromArgb(95, 98, 104), 24f, LH - 17f, StringAlignment.Near);
        }

        private static void DrawFluentButtonGlyph(Graphics g, int idx, float cx, float cy, float sc)
        {
            float s = 19f * sc;
            using (var penBlue = new Pen(Color.FromArgb(0, 120, 212), 2.4f))
            using (var penDark = new Pen(Color.FromArgb(62, 66, 74), 2.2f))
            {
                switch (idx)
                {
                    case 0:
                        g.DrawRectangle(penDark, cx - s, cy - s * 0.8f, s * 1.2f, s * 1.1f);
                        using (var br = new SolidBrush(Color.FromArgb(200, 225, 248)))
                            g.FillRectangle(br, cx - s * 0.35f, cy - s * 0.25f, s * 1.25f, s * 1.1f);
                        g.DrawRectangle(penBlue, cx - s * 0.35f, cy - s * 0.25f, s * 1.25f, s * 1.1f);
                        break;
                    case 1:
                        using (var p = new Pen(Color.FromArgb(33, 163, 102), 2.5f))
                            g.DrawArc(p, cx - s * 0.7f, cy - s * 0.7f, s * 1.4f, s * 1.4f, 30, 290);
                        break;
                    case 2:
                        using (var p = new Pen(Color.FromArgb(209, 52, 56), 2.6f))
                        {
                            g.DrawLine(p, cx - s * 0.6f, cy - s * 0.6f, cx + s * 0.6f, cy + s * 0.6f);
                            g.DrawLine(p, cx + s * 0.6f, cy - s * 0.6f, cx - s * 0.6f, cy + s * 0.6f);
                        }
                        break;
                    case 6:
                        using (var p = new Pen(Color.FromArgb(196, 62, 28), 2.5f))
                        {
                            g.DrawEllipse(p, cx - s * 0.75f, cy - s * 0.75f, s * 1.5f, s * 1.5f);
                            using (var br = new SolidBrush(Color.FromArgb(196, 62, 28)))
                                g.FillPolygon(br, new[] { new PointF(cx - 4, cy - 8), new PointF(cx + 10, cy), new PointF(cx - 4, cy + 8) });
                        }
                        break;
                    case 7:
                        using (var p = new Pen(Color.FromArgb(0, 120, 212), 2.6f))
                        {
                            g.DrawArc(p, cx - s * 0.72f, cy - s * 0.72f, s * 1.44f, s * 1.44f, -45, 290);
                            using (var br = new SolidBrush(Color.FromArgb(0, 120, 212)))
                                g.FillPolygon(br, new[] { new PointF(cx + s * 0.55f, cy - s * 0.75f), new PointF(cx + s * 0.85f, cy - s * 0.25f), new PointF(cx + s * 0.25f, cy - s * 0.25f) });
                        }
                        break;
                    case 8:
                        g.DrawRectangle(penDark, cx - s * 0.85f, cy - s * 0.55f, s * 0.9f, s * 1.1f);
                        g.DrawRectangle(penBlue, cx - s * 0.05f, cy - s * 0.55f, s * 0.9f, s * 1.1f);
                        break;
                    case 9:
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

            // 动画排序对调时：序号（1<->2）和底部时间条水平缩进（barX: 110 <-> 170）同步跟着变！
            string n0 = swapProg > 0.5 ? "2  " : "1  ";
            string n1 = swapProg > 0.5 ? "1  " : "2  ";
            string[] titles = { n0 + "圆角玻璃 01（飞入）", n1 + "水晶圆环 02（陀螺旋）", "3  烟熏胶囊 03（路径）" };
            Color[] bars = { Color.FromArgb(40, 180, 95), Color.FromArgb(245, 166, 35), Color.FromArgb(10, 132, 255) };
            float[] barW = { 120f, 135f, 140f };
            float[] barX = {
                (float)Lerp(95f, 165f, swapProg),   // 01 被移到第 2 位，时间条缩进向右推
                (float)Lerp(165f, 95f, swapProg),   // 02 被拖到第 1 位，时间条缩进向左顶格
                225f                                // 03 留在第 3 位
            };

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

        private static void DrawPillChip(Graphics g, string text, float x, float y, Color accent, double alpha, bool alignLeft = false)
        {
            alpha = Clamp01(alpha);
            if (alpha <= 0.02) return;
            float w;
            using (var f = new Font(_ffSemi, 20f, FontStyle.Regular, GraphicsUnit.Pixel))
                w = Math.Max(180f, g.MeasureString(text, f).Width + 46f);
            float x0 = alignLeft ? x : (x - w * 0.5f);
            using (var br = new SolidBrush(Color.FromArgb((int)(alpha * 228), accent.R, accent.G, accent.B)))
                FillRoundedRect(g, br, x0, y - 22f, w, 44f, 22f);
            DrawText(g, text, _ffSemi, 20f, Color.FromArgb((int)(alpha * 255), 255, 255, 255), x0 + w * 0.5f, y, StringAlignment.Center);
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

        private static void DrawCursor(Graphics g, float x, float y, bool pressed, float scale = 1.0f)
        {
            float s = (pressed ? 0.88f : 1.0f) * scale;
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
            alpha = Clamp01(alpha);
            if (alpha <= 0.01) return;
            using (var br = new SolidBrush(Color.FromArgb((int)(alpha * 220), 20, 22, 28)))
                FillRoundedRect(g, br, cx - 240f, cy - 34f, 480f, 68f, 34f);
            using (var pen = new Pen(Color.FromArgb((int)(alpha * 140), 255, 255, 255), 2f))
                DrawRoundedRectPath(g, pen, cx - 240f, cy - 34f, 480f, 68f, 34f);
            DrawText(g, text, _ffSemi, 30f, Color.FromArgb((int)(alpha * 255), 255, 255, 255), cx, cy, StringAlignment.Center);
        }

        private static Bitmap BuildOpenerStudioBg()
        {
            var bmp = new Bitmap(W, H, PixelFormat.Format32bppArgb);
            using (var g = CreateGraphics(bmp))
            {
                g.Clear(Color.FromArgb(11, 14, 24));
                DrawGlowBlob(g, LW * 0.72f, LH * 0.35f, 880f, Color.FromArgb(160, 10, 132, 255));
                DrawGlowBlob(g, LW * 0.85f, LH * 0.72f, 760f, Color.FromArgb(145, 191, 90, 242));
                DrawGlowBlob(g, LW * 0.56f, LH * 0.78f, 680f, Color.FromArgb(115, 48, 209, 88));
                DrawGlowBlob(g, LW * 0.16f, LH * 0.24f, 640f, Color.FromArgb(55, 94, 92, 230));
            }
            return bmp;
        }

        private static Bitmap BuildFinaleStudioBg()
        {
            var bmp = new Bitmap(W, H, PixelFormat.Format32bppArgb);
            using (var g = CreateGraphics(bmp))
            {
                using (var lg = new LinearGradientBrush(new RectangleF(0, 0, LW, LH), Color.FromArgb(248, 250, 254), Color.FromArgb(234, 239, 248), 45f))
                    g.FillRectangle(lg, 0f, 0f, LW, LH);
                DrawGlowBlob(g, LW * 0.25f, LH * 0.32f, 700f, Color.FromArgb(72, 10, 132, 255));
                DrawGlowBlob(g, LW * 0.76f, LH * 0.64f, 720f, Color.FromArgb(65, 48, 209, 88));
                DrawGlowBlob(g, LW * 0.50f, LH * 0.48f, 560f, Color.FromArgb(48, 191, 90, 242));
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

        private static Graphics CreateRawGraphics(Bitmap bmp)
        {
            var g = Graphics.FromImage(bmp);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
            return g;
        }

        private static Graphics CreateGraphics(Bitmap bmp)
        {
            var g = CreateRawGraphics(bmp);
            g.ScaleTransform(S, S);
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
